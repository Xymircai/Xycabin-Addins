"""Version 1 of the shelf of branching stories. Pure transitions plus account storage."""
from collections import Counter
from uuid import UUID
import json
import secrets

from cryptography.fernet import InvalidToken
from django.core.exceptions import ValidationError
from django.db import transaction

from .daily import vault
from .life_scenes import ARCS, WISHES, CHAPTERS, CHANCES, SCENES
from .models import LifeAction, LifeRoute, User

MODES = {'short': ('人生速览', 6, '2～3'), 'normal': ('完整人生', 12, '5～10'),
         'deep': ('深度人生', 30, '15～30')}
TRAITS = ('探索', '陪伴', '创造', '积累')
CATALOG = {'modes': MODES, 'wishes': [w[0] for w in WISHES], 'traits': TRAITS}


def start(data, seed):
    mode, wishes, note = data.get('mode'), data.get('wishes'), data.get('note', '')
    if not isinstance(mode, str) or mode not in MODES:
        raise ValidationError('请选择旅程长度')
    if (not isinstance(wishes, list) or not 1 <= len(wishes) <= len(WISHES)
            or any(type(i) is not int or not 0 <= i < len(WISHES) for i in wishes)
            or len(set(wishes)) != len(wishes)):
        raise ValidationError('请至少选择一个心愿，并确认顺序')
    if not isinstance(note, str) or len(note) > 300:
        raise ValidationError('寄语请写在 300 字以内')
    arcs = list(dict.fromkeys(WISHES[i][1] for i in wishes))
    if len(arcs) == 1:
        arcs.append((arcs[0] + 1 + seed % 5) % 6)
    story = dict(version=1, mode=mode, total=MODES[mode][1], wishes=wishes,
                 note=note, seed=seed, track=ARCS[arcs[0]][0], arcs=arcs, steps=[])
    story['now'] = scene(story)
    return story


def scene(story):
    steps = story['steps']
    width = story['total'] // 6
    chapter, slot = divmod(len(steps), width)
    first = slot in (0, 2)
    wishes, arcs = story['wishes'], story['arcs']
    # A long story follows one recurring companion thread from meeting to farewell.
    # Other wishes enter as optional detours, without introducing strangers mid-arc.
    part = 0 if slot < 2 else 1
    arc = arcs[part]
    title, intro, left, right, result_a, result_b, more_a, more_b = SCENES[arc][chapter]
    base = dict(chapter=CHAPTERS[chapter], track=ARCS[arc][0], arc=arc,
                actor=ARCS[arc][1], stage=chapter, callback='', weight=2 if not part else 1)
    if slot == 4:
        event = (story['seed'] >> (chapter+3)) % 2
        title, text, a, b = CHANCES[chapter][event].split('|')
        return dict(base, key=f'event.{chapter}.{event}', track='偶遇', actor='', title=title,
                    text=text, options=[a, b], effects=[0, 1], outcomes=['', ''])
    key = f'{arc}.{chapter}'
    if not first:
        last = steps[-1]
        return dict(base, key=key+'.next', title=title+' · 回响', text=last['result'],
                    options=[more_a, more_b], effects=[0, 1], outcomes=['', ''])
    options, effects, outcomes = [left, right], [0, 1], [result_a, result_b]
    active = next((w for w in wishes if WISHES[w][1] == arc), None)
    if chapter == 0 and active is not None:
        _, _, side, extra = WISHES[active]
        options.append(extra)
        effects.append(side)
        outcomes.append(outcomes[side])
    if not part and 0 < chapter < len(wishes):
        # Revisit secondary wishes in priority order, with a real third action.
        w = wishes[chapter]
        options.append('另约一天，' + WISHES[w][3])
        effects.append(WISHES[w][2])
        outcomes.append('你为「'+WISHES[w][0]+'」留出了时间。'+outcomes[effects[-1]])
    previous = [s for s in steps if s['arc'] == arc and s['actor']]
    if previous:
        memory = previous[0] if chapter in (2, 4) else previous[-1]
        who = base['actor']
        base['callback'] = f'那次你选择「{memory["picked"]}」。{who}还记得。'
        if chapter in (2, 4):
            # Keep each opportunity tied to a person who was actually introduced.
            side = memory['effect']
            options[side] += ('，和' if not side else '，邀')+who+('搭档' if not side else '同行')
        if arc == 0 and chapter == 4 and width == 1:
            intro = '一位年轻的读者抱着图鉴来找你。她想把书送到更远的地方，问你愿不愿意一起试试。'
        if arc == 0 and chapter == 4 and width != 1:
            lent = previous[1]['effect'] == 0
            intro = ('女孩带回了当年你借给她的图鉴，扉页夹着一张走读地图。' if lent else
                     '女孩带着当年共读会的签到簿回来了，第一页是你的笔迹。') + '她想和你合伙。'
            options[0 if lent else 1] = '沿着她的地图开一趟书车' if lent else '一起重启图鉴共读会'
        if chapter == 5:
            prior = previous[-1]
            base['callback'] = f'「{prior["picked"]}」之后，{who}把这段往事写进了告别信。'
    return dict(base, key=key, title=title, text=intro, options=options,
                effects=effects, outcomes=outcomes)


def scores(steps):
    counts = Counter()
    for step in steps:
        effect = step['effect']
        counts[effect] += 2
        counts[2 + ((step['stage'] + step['arc'] + effect) % 2)] += 1
    return [counts[i] for i in range(4)]


def ending(story):
    steps = story['steps']
    primary = story['arcs'][0]
    direction = sum((2*s['effect'] - 1)*s['weight'] for s in steps)
    side = int(direction > 0) if direction else steps[-1]['effect']
    title, epilogue = ARCS[primary][2+side].split('|')
    letter = (f'还记得「{steps[0]["title"]}」那天吗？你选择了「{steps[0]["picked"]}」。'
              f'后来，在「{steps[-1]["title"]}」里，你又决定「{steps[-1]["picked"]}」。'
              f'{epilogue} 谢谢你，给了我这样的一生。')
    return {'title': title, 'text': epilogue, 'letter': letter}


def choose(source, index, pick):
    if source.get('version') != 1:
        raise ValidationError('此版本暂时只能回看')
    if type(index) is not int or index < 0 or index >= source['total'] or index > len(source['steps']):
        raise ValidationError('请重新载入当前进度')
    fork = index < len(source['steps'])
    node = source['steps'][index] if fork else source['now']
    if type(pick) is not int or not 0 <= pick < len(node['options']):
        raise ValidationError('请重新选择')
    if fork and node['choice'] == pick:
        return source, False
    changed = {k:v for k,v in source.items() if k not in ('end','now','steps')}
    changed['steps'] = source['steps'][:index] + [
        dict(node, choice=pick, picked=node['options'][pick], effect=node['effects'][pick],
             result=node['outcomes'][pick])]
    if index+1 == source['total']:
        changed['end'] = ending(changed)
    else:
        changed['now'] = scene(changed)
    return changed, fork


def ident(value):
    try:
        return UUID(str(value))
    except ValueError:
        raise ValidationError('无效的旅程标识')


def decode(user, row):
    try:
        return json.loads(vault(user).decrypt(row.payload.encode()))
    except InvalidToken:
        raise ValidationError('暂时无法读取存档，请联系站点管理员核对配置')


def present(user, row, full=True):
    data = decode(user, row)
    result = dict(id=row.id.hex, updated=row.updated.isoformat(), track=data['track'], mode=data['mode'],
                  total=data['total'], count=len(data['steps']), title=data.get('end', {}).get('title'))
    if full:
        result.update(data, scores=scores(data['steps']))
        for node in data['steps'] + ([data['now']] if 'now' in data else []):
            node.pop('outcomes', None)
            node.pop('effects', None)
    return result


def find(user, value):
    try:
        return LifeRoute.objects.get(owner=user, id=ident(value))
    except LifeRoute.DoesNotExist:
        raise ValidationError('这条路线已删除或不可用，请返回档案馆')


def read(user, params):
    if params.get('id'):
        return present(user, find(user, params['id']))
    try:
        page = max(0, int(params.get('page', 0)))
    except ValueError:
        raise ValidationError('页码无效')
    rows = LifeRoute.objects.filter(owner=user).order_by('-updated', 'id')
    total = rows.count()
    page = min(page, max(0, (total-1)//6))
    return dict(CATALOG, page=page, count=total,
                routes=[present(user,r,False) for r in rows[page*6:page*6+6]])


@transaction.atomic
def write(user, body, delete=False):
    # Serialize this account's operations. SQLite needs a write before the first read.
    from django.db import connection
    if connection.vendor == 'sqlite':
        from django.db.models import F
        LifeAction.objects.filter(owner=user, pk=-1).update(route_id=F('route_id'))
    else:
        User.objects.select_for_update().get(pk=user.pk)
    if delete:
        if body.get('all') is True:
            LifeRoute.objects.filter(owner=user).delete()
        else:
            find(user,body.get('id')).delete()
        return {'deleted': True}
    action, created = LifeAction.objects.get_or_create(owner=user, token=ident(body.get('token')))
    if not created:
        if not action.route_id:
            raise ValidationError('记录已删除，请开始新的旅程')
        return present(user,action.route)
    if body.get('op') == 'start':
        story = start(body,secrets.randbits(30))
        row = LifeRoute(owner=user)
    elif body.get('op') == 'choose':
        row = find(user,body.get('id'))
        story, fork = choose(decode(user,row),body.get('index'),body.get('pick'))
        if fork:
            row = LifeRoute(owner=user)
    else:
        raise ValidationError('未知的旅程操作')
    row.payload = vault(user).encrypt(json.dumps(story,ensure_ascii=False).encode()).decode()
    row.save()
    action.route = row
    action.save(update_fields=['route'])
    return present(user,row)
