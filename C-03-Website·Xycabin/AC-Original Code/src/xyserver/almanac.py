"""Calendar content for the daybook. General readings never decrypt a profile."""
import calendar
from datetime import date, timedelta
from django.core.exceptions import ValidationError
from django.db import transaction
from . import daily
from .models import SiteSettings

ADVICE = (
    ('找位搭档，交换彼此手里的线索。', '让同伴先说完想法，再一起选出第一步。', '把好用的模板分享给刚上手的同事。',
     '找两个人分别试一次你的新流程。', '把进展写在一张纸上，邀请搭档补一笔。', '给曾经帮过你的人捎一句近况。'),
    ('把最想说的一件事，用三句话写下来。', '给一位朋友寄一张有手写字的照片。', '开会前画张小图，代替一长段解释。',
     '找一个生活里的例子讲讲新发现。', '尝试把复杂的建议改写成一个问题。', '给今天遇到的一件趣事起个标题。'),
    ('先交付最接近完成的那一件事。', '找出一个悬而未决的问题，约好确认时间。', '把散在桌面的资料放回它们的目录。',
     '把做过两次的事整理成一份清单。', '回头看看昨天的成果，补上最后一处说明。', '结束工作前，把明早要用的东西备好。'),
    ('留一段安静的时间，先拆开最难的那一步。', '把手头的任务缩成十五分钟能做完的一节。', '关掉干扰，读完一篇收藏很久的文章。',
     '先验证一个最关键的假设，再铺开后续工作。', '给自己一个只做一件事的上午。', '把下一步写在便签上，视线只留给眼前。'),
    ('重新翻一遍旧笔记，选个想法试试。', '向擅长这件事的人请教一个具体问题。', '换条路线散步，留意一处没见过的细节。',
     '拿一张白纸，默写今天学到的三个关键词。', '找一份旧作品，给过去的自己写条批注。', '翻一页平时不会读的书，记下一句话。'),
)

WEEK = (
    ('久别重逢','从一首老歌聊起，给熟悉的人发个消息。'),('一鼓作气','把攒下的点子做成能让朋友试用的小样。'),
    ('轻装前行','只给最重要的两件事安排时间。'),('相映成趣','听听意见不同的人如何描述同一件事。'),
    ('向光而生','把喜欢的事放进日程最亮的那一格。'),('慢火煮茶','给尚未成熟的想法多一次打磨机会。'),
    ('沿途拾趣','换个熟悉的习惯，看看会遇见谁。'),('好事成双','试着让两个小目标共用一次出发。'),
    ('初露锋芒','拿出一件被你低估的作品与人分享。'),('有序收获','把已经做好的部分一一交付。'),
    ('心有回音','认真回应一次曾经错过的邀约。'),('留一扇窗','让日程空出一角，迎接计划外的惊喜。'),
)
MONTH = (
    ('旧友新篇','想起，联系，再相聚。给一段关系留出重新生长的空间。'),('萌芽时节','一个小试验可以慢慢长成能分享的作品。'),
    ('繁简之间','重新安排手里的东西，也给心里的事分个先后。'),('彼此照亮','从独自准备，到有人同行，再到互相成就。'),
    ('远方有信','看一张地图，问一位朋友，安排一次真正的出行。'),('细水长流','把小习惯种进日常，月底再看看它的模样。'),
    ('好奇心地图','探索一个新领域，试一次，再把心得教给别人。'),('拾级而上','先站稳一个台阶，再看下一段路。'),
    ('自在表达','让自己的声音从纸上走到人群里。'),('满载而归','整理积累，完成交付，也留一点时间庆祝。'),
    ('留声纪念','把这个月的片段做成一份能回看的纪念。'),('风吹新页','给旧事一个结尾，再为下段旅程写开头。'),
)
SMALL = ('给朋友发首歌','把一个想法画下来','整理一处桌角','邀请搭档交换意见','给自己带束花','写一张手写便签',
         '去附近没走过的小路','约一场散步','分享一张照片','完成搁置的小事','打个问候电话','留一段没有安排的时光')
SIGNS = {
    '事业': ('先做一个可展示的小样','请同伴试用你的新方法','把最难的部分拆成三步','约一次短而明确的沟通','把自己的成果讲给新人听','整理一份可以复用的模板'),
    '财富': ('记下最满意的一笔支出','整理闲置的小物件','核对不常用的订阅','给爱好留一份小预算','尝试一次物品交换','列出愿望清单再决定取舍'),
    '感情': ('认真听完对方的近况','约一次不用赶时间的晚餐','分享一首你最近常听的歌','把感谢说得具体一点','给彼此留一点独处时间','把一次想念写成短笺'),
    '人际': ('约一位老朋友叙旧','给新伙伴介绍一位同好','主动回应一次邀请','听听不同角度的想法','请一位前辈讲讲起点','把善意转交给下一个人'),
    '活力': ('午后去有树的地方走走','给忙碌的晚上留一段空白','把窗边收拾成阅读角','找个伴一起迎接清晨','在阳光下伸展片刻','挑一天缓缓吃完早餐'),
    '幸运': ('看看旧相册里的风景','留心路过的书店','去听街边传来的音乐','为自己挑一张明信片','重访一条喜欢的老街','试着在日落前出发'),
}
RHYTHM = ('先从能独自完成的小事开始', '适合把计划带进生活', '和别人分享能带来新的视角',
          '给细节多一点耐心', '大胆试一次不同的做法', '让前面的努力有个回音')


def build(today, period, shift=0):
    week = period == 'week'
    if week:
        begin = today - timedelta(days=today.weekday())
        end = begin + timedelta(days=6)
        serial = begin.toordinal() // 7
        labels = ['周'+d for d in '一二三四五六日']
        current = today.weekday()
    elif period == 'month':
        begin = today.replace(day=1)
        end = today.replace(day=calendar.monthrange(today.year, today.month)[1])
        serial = 12*today.year+today.month
        labels = ['上旬', '中旬', '下旬']
        current = min(2, (today.day-1)//10)
    else:
        raise ValidationError('请选择本周或本月')
    seed = serial + shift
    title, intro = (WEEK if week else MONTH)[seed % 12]
    points = []
    for i,label in enumerate(labels):
        first = begin + timedelta(days=i*(1 if week else 10))
        last = first if week else (end if i==2 else first+timedelta(days=9))
        score = 62 + (seed*13 + i*23 + i*i*3) % 35
        action = SMALL[(seed + i*5) % 12]
        if not week:
            action = ('先为自己定一个小目标，','主动创造一次机会，','留出时间回顾，再')[i]+action
        points.append(dict(label=label, start=first, end=last, score=score, action=action+'。'))
    best = max(points,key=lambda p:p['score'])
    signs = []
    for i,(name, options) in enumerate(SIGNS.items()):
        n = (seed + i) % 6
        tip = options[n]
        text = (f"这周，{RHYTHM[n]}。试试在{best['label']}{tip}。" if week else
                f"这个月，{RHYTHM[(n+2)%6]}。{best['label']}可以{tip}，月末看看有什么变化。")
        signs.append(dict(name=name,title=('启程','舒展','相遇','静心','新意','回响')[n],text=text))
    return dict(start=begin,end=end,current=current,title=title,intro=intro,points=points,
                best=best['label'],signs=signs,period=period)


def period(user, params, changes=None):
    today = daily.local_day(params.get('offset', 0))
    if params.get('period') not in ('week', 'month'):
        raise ValidationError('请选择本周或本月')
    rows = SiteSettings.objects.filter(key=daily.key(user))
    if changes is not None:
        enabled = changes.get('personal')
        if type(enabled) is not bool:
            raise ValidationError('请确认个性化设置')
        with transaction.atomic():
            record = rows.select_for_update().first()
            if not record and enabled:
                raise ValidationError('请先在今日填写生日或八字')
            if record:
                record.data = dict(record.data, periods=enabled)
                record.save(update_fields=['data'])
    # Only read the consent flag before authorization. Do not load the encrypted token.
    flag = rows.values_list('data__periods', flat=True).first()
    configured = flag is not None or rows.exists()
    shift = 0
    if flag is True:
        profile = daily.reading(user, params.get('offset', 0), edit=True).get('profile')
        if profile:
            value = profile['pillars'] or (daily.calculate(date.fromisoformat(profile['birthday']),profile['time'])
                                           if profile['time'] else profile['birthday'])
            shift = 1+sum((i+3)*ord(v) for i,v in enumerate(value)) % 11
        else:
            configured = False
    return dict(build(today,params.get('period'),shift), personal=bool(shift),configured=configured)
