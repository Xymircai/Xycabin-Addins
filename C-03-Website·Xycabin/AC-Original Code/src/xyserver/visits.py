"""Collect authenticated website entries and aggregate distinct visiting browsers."""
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

from .models import SiteVisit, VisitMark, VisitDay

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


@transaction.atomic
def record_visit(now, session_key, browser_key, **details):
    # Serialize the rollover with increments, including on SQLite (no row locks).
    if connection.vendor == 'sqlite':
        VisitMark.objects.filter(pk=-1).update(expires=0)
    else:
        with connection.cursor() as cur:
            cur.execute('SELECT pg_advisory_xact_lock(73510921)')
    now = now or timezone.now()
    day, bucket = timezone.localdate(now), int(now.timestamp()) // 1800
    VisitMark.objects.filter(expires__lte=bucket).delete()
    if not VisitMark.objects.get_or_create(key='s:' + session_key, defaults={'expires': bucket+1})[1]:
        return False
    midnight = bucket + 48 - (bucket + 16) % 48  # UTC+8
    fresh = VisitMark.objects.get_or_create(key='b:' + browser_key, defaults={'expires': midnight})[1]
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
    if (request.method != 'GET' or not request.user.is_authenticated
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
                     username=request.user.username, account_id=request.user.pk, ip=address,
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


def entry_data(entry):
    return {'account_id': entry.account_id, 'username': entry.username, 'ip': entry.ip, 'device': entry.device, 'user_agent': entry.user_agent,
            'browser': entry.browser_key[:12], 'session': entry.session_key[:12],
            'entered_at': entry.entered_at.isoformat()}
