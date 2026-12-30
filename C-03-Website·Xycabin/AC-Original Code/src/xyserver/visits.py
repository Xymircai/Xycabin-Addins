"""Collect member and guest website entries and aggregate distinct visiting browsers."""
import logging
import re
from datetime import timedelta
from ipaddress import ip_address

from django.conf import settings
from django.core.exceptions import ValidationError
from django.db import DatabaseError, transaction, connection
from django.db.models import Count
from django.db.models.functions import TruncHour, TruncMonth, TruncWeek
from django.utils import timezone
from django.utils.crypto import salted_hmac
from django.utils.dateparse import parse_date

from .models import SiteVisit, VisitMark, VisitDay, User

COOKIE = 'xycabin_browser'
COOKIE_AGE = 365 * 24 * 60 * 60
logger = logging.getLogger(__name__)


def device_label(agent):
    android = re.search(r'Android[^;)]*;\s*([^;)]+?)(?:\s+Build/[^;)]*)?[;)]', agent)
    if 'iPad' in agent or ('Macintosh' in agent and 'Mobile/' in agent):
        system = 'iPad'
    elif 'iPhone' in agent:
        system = 'iPhone'
    elif 'Android' in agent:
        model = android[1].strip() if android else ''
        system = f'Android · {model}' if model and model != 'K' else 'Android'
    else:
        systems = {'Windows': 'Windows', 'Macintosh': 'macOS', 'CrOS': 'ChromeOS', 'Linux': 'Linux'}
        system = next((name for marker, name in systems.items() if marker in agent), '未知设备')
    browsers = [
        ('MicroMessenger/', '微信'), ('Edg', 'Edge'), ('SamsungBrowser/', 'Samsung Internet'),
        ('OPR/', 'Opera'), ('Firefox/', 'Firefox'), ('FxiOS/', 'Firefox'), ('CriOS/', 'Chrome'),
        ('Chrome/', 'Chrome'), ('Safari/', 'Safari'),
    ]
    browser = next((name for marker, name in browsers if marker in agent), '未知浏览器')
    return f'{system} · {browser}'[:120]


def record_visit(now, session_key, browser_key, **details):
    # Repeat navigations need no write transaction. Recheck misses under the
    # rollover lock so two tabs cannot both increment the session or day.
    bucket = int((now or timezone.now()).timestamp()) // 1800
    if VisitMark.objects.filter(key='s:' + session_key, expires__gt=bucket).exists():
        return False
    return _record_new_visit(now, session_key, browser_key, details)


def _claim_mark(key, bucket, expires):
    # The cleanup thread removes expired marks. Renew ours even if it hasn't run.
    mark, created = VisitMark.objects.get_or_create(key=key, defaults={'expires': expires})
    if created:
        return True
    if mark.expires > bucket:
        return False
    VisitMark.objects.update_or_create(key=key, defaults={'expires': expires})
    return True


@transaction.atomic
def _record_new_visit(now, session_key, browser_key, details):
    # Serialize the rollover with increments, including on SQLite (no row locks).
    if connection.vendor == 'sqlite':
        VisitMark.objects.filter(pk=-1).update(expires=0)
    else:
        with connection.cursor() as cur:
            cur.execute('SELECT pg_advisory_xact_lock(73510921)')
    now = now or timezone.now()
    day, bucket = timezone.localdate(now), int(now.timestamp()) // 1800
    if not _claim_mark('s:' + session_key, bucket, bucket + 1):
        return False
    midnight = bucket + 48 - (bucket + 16) % 48  # UTC+8
    fresh = _claim_mark('b:' + browser_key, bucket, midnight)
    SiteVisit.objects.create(day=day, interval=bucket, session_key=session_key, browser_key=browser_key,
                             entered_at=now, **details)
    counts, _ = VisitDay.objects.get_or_create(day=day)
    counts.visits += 1
    counts.browsers += int(fresh)
    counts.save()
    # Stable tie break. At steady state just one record crosses the boundary.
    overflow = list(SiteVisit.objects.order_by('-entered_at', '-id').values_list('id', 'day')[15000:])
    if overflow:
        VisitDay.objects.filter(day__in={d for pk, d in overflow}, trimmed=False).update(trimmed=True)
        SiteVisit.objects.filter(pk__in=[pk for pk, d in overflow]).delete()
    return True


def record_entry(request, response):
    if (request.method != 'GET' or not (request.user.is_authenticated or request.session.get('guest'))
            or request.headers.get('Sec-Fetch-Dest') == 'iframe'
            or any('prefetch' in request.headers.get(key, '').lower() for key in ('Purpose', 'Sec-Purpose'))):
        return
    session = request.session.session_key
    if not session:
        return
    stored_key = request.get_signed_cookie(COOKIE, default='', salt=COOKIE, max_age=COOKIE_AGE)
    browser_key = stored_key or salted_hmac('visit-browser', session, algorithm='sha256').hexdigest()
    now = timezone.now()
    agent = request.headers.get('User-Agent', '')[:384]
    try:
        address = str(ip_address(request.META.get('REMOTE_ADDR', '')))
    except ValueError:
        address = None
    try:
        record_visit(None, salted_hmac('visit-session', session, algorithm='sha256').hexdigest(), browser_key,
                     username=request.user.username if request.user.is_authenticated else '游客', account_id=request.user.pk, ip=address,
                     device=device_label(agent), user_agent=agent)
    except DatabaseError:
        logger.warning('Could not record a website visit', exc_info=True)
    if not stored_key:
        response.set_signed_cookie(COOKIE, browser_key, salt=COOKIE, max_age=COOKIE_AGE,
                                   secure=settings.SESSION_COOKIE_SECURE, httponly=True, samesite='Lax')


def date_bounds(query, *, preset='day'):
    today = timezone.localdate()
    period = query.get('period', preset)
    starts = {'day': today, 'week': today - timedelta(days=today.weekday()),
              'month': today.replace(day=1), 'year': today.replace(month=1, day=1)}
    if period in starts:
        return starts[period], today
    if period != 'custom':
        raise ValidationError('请选择有效的统计周期')
    try:
        start, end = (parse_date(query.get(key, '')) for key in ('start', 'end'))
    except ValueError:
        start = end = None
    if not start or not end or not start <= end <= today or start.year < 2000:
        raise ValidationError('请选择有效的起止日期，结束日期不能晚于今天')
    return start, end


def summary(query):
    start, end = date_bounds(query)
    visits = SiteVisit.objects.filter(day__range=(start, end))
    span = (end - start).days
    daily = VisitDay.objects.filter(day__range=(start, end))
    if daily.filter(trimmed=True).exists():
        values = {d.day: d for d in daily}
        earliest = VisitDay.objects.order_by('day').values_list('day', flat=True).first()
        first = max(start, earliest)
        days = (end - first).days + 1
        points = {}
        for idx in range(days):
            date = first + timedelta(days=idx)
            label = date.isoformat()[:7 if days > 180 else 10]
            points[label] = points.get(label, 0) + (values[date].visits if date in values else 0)
        return {'start': first.isoformat(), 'end': end.isoformat(), 'mode': 'aggregate',
                'partial': first > start, 'unit': 'month' if days > 180 else 'day',
                'total': sum(points.values()), 'daily_avg': round(sum(d.browsers for d in values.values()) / days, 2),
                'peak': max(d.browsers for d in values.values()),
                'points': [{'label': key, 'count': n} for key, n in points.items()]}
    total = visits.values('browser_key').distinct().count()
    if span == 0:
        rows = visits.annotate(bucket=TruncHour('entered_at')).values('bucket').annotate(count=Count('browser_key', distinct=True))
        by_hour = {r['bucket'].hour: r['count'] for r in rows}
        points = [(f'{hour:02d}:00', by_hour.get(hour, 0)) for hour in range(24)]
        unit = 'hour'
    elif span < 62:
        rows = visits.values('day').annotate(count=Count('browser_key', distinct=True))
        counts = {r['day']: r['count'] for r in rows}
        days = (start + timedelta(days=i) for i in range(span + 1))
        points = [(day.isoformat(), counts.get(day, 0)) for day in days]
        unit = 'day'
    elif span < 180:
        first = start - timedelta(days=start.weekday())
        rows = visits.annotate(bucket=TruncWeek('day')).values('bucket').annotate(count=Count('browser_key', distinct=True))
        counts = {r['bucket']: r['count'] for r in rows}
        weeks = (first + timedelta(weeks=i) for i in range((end - first).days // 7 + 1))
        points = [(day.isoformat(), counts.get(day, 0)) for day in weeks]
        unit = 'week'
    else:
        rows = visits.annotate(bucket=TruncMonth('day')).values('bucket').annotate(count=Count('browser_key', distinct=True))
        counts = {(r['bucket'].year, r['bucket'].month): r['count'] for r in rows}
        indexes = range(start.year * 12 + start.month - 1, end.year * 12 + end.month)
        months = ((i // 12, i % 12 + 1) for i in indexes)
        points = [(f'{year:04d}-{month:02d}', counts.get((year, month), 0)) for year, month in months]
        unit = 'month'
    return {'start': start.isoformat(), 'end': end.isoformat(), 'total': total, 'unit': unit,
            'points': [{'label': label, 'count': count} for label, count in points]}


ROLE_LABELS = {
    'superadmin': '超级管理员',
    'admin': '管理员',
    'user': '普通用户',
    'removed': '已移除', 'guest': '游客',
}


def _user_role(user_row):
    if not user_row or user_row['removed_at'] is not None:
        return 'removed'
    if user_row['is_superuser']:
        return 'superadmin'
    if user_row['is_staff']:
        return 'admin'
    return 'user'


def visible_entries(viewer):
    rows = SiteVisit.objects.all()
    if viewer.is_superuser:
        return rows
    owners = User.objects.filter(is_superuser=True)
    # Match the account model's Unicode casefold, including on SQLite.
    keys = {name.casefold() for name in owners.values_list('username', flat=True)}
    legacy = rows.filter(account_id=None).values_list('username', flat=True).distinct()
    hidden = [name for name in legacy if name.casefold() in keys]
    return rows.exclude(account_id__in=owners.values('pk')).exclude(account_id=None, username__in=hidden)


def activity_maps(scope, account_ids=None, legacy_names=None):
    if account_ids is None:
        id_qs = scope.filter(account_id__isnull=False)
    elif account_ids:
        id_qs = scope.filter(account_id__in=account_ids)
    else:
        id_qs = None
    by_id = {
        r['account_id']: (r['visits'], r['devices'])
        for r in (id_qs.values('account_id').annotate(
            visits=Count('id'), devices=Count('browser_key', distinct=True)
        ) if id_qs is not None else ())
    }
    if legacy_names is None:
        name_qs = scope.filter(account_id__isnull=True)
    elif legacy_names:
        name_qs = scope.filter(account_id__isnull=True, username__in=legacy_names)
    else:
        name_qs = None
    by_name = {
        r['username']: (r['visits'], r['devices'])
        for r in (name_qs.values('username').annotate(
            visits=Count('id'), devices=Count('browser_key', distinct=True)
        ) if name_qs is not None else ())
    }
    return by_id, by_name


def enrich_entries(entries, *, scope, by_id=None, by_name=None):
    rows = list(entries)
    if not rows:
        return []
    acc_ids = {r.account_id for r in rows if r.account_id is not None}
    leg_names = {r.username for r in rows if r.account_id is None}
    if by_id is None or by_name is None:
        by_id, by_name = activity_maps(scope, acc_ids, leg_names)
    user_map = {
        u['id']: u
        for u in (User.objects.filter(pk__in=acc_ids).values('id', 'is_superuser', 'is_staff', 'removed_at')
                  if acc_ids else ())
    }
    items = []
    for entry in rows:
        role = _user_role(user_map.get(entry.account_id)) if entry.account_id is not None else 'removed'
        v_cnt, d_cnt = (by_id.get(entry.account_id, (1, 1)) if entry.account_id is not None
                        else by_name.get(entry.username, (1, 1)))
        if entry.account_id is None and entry.username == '游客':
            role, v_cnt, d_cnt = 'guest', 1, 1
        items.append(entry_data(entry, role=role, visit_count=v_cnt, device_count=d_cnt))
    return items


def entry_data(entry, *, role='removed', visit_count=1, device_count=1):
    return {'account_id': entry.account_id, 'username': entry.username, 'ip': entry.ip, 'device': entry.device,
            'user_agent': entry.user_agent, 'browser': entry.browser_key[:12], 'session': entry.session_key[:12],
            'entered_at': entry.entered_at.isoformat(), 'role': role, 'role_label': ROLE_LABELS.get(role, '已移除'),
            'visit_count': visit_count, 'device_count': device_count, 'multi_device': device_count >= 2}
