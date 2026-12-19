"""Read domain expiration from Alibaba Cloud without exposing the registration record."""
import logging
import os
import re
from datetime import datetime, timezone
from hashlib import sha256

from django.core.cache import cache

HOST = 'domain.aliyuncs.com'
REFRESH_SECONDS = 900
RETRY_SECONDS = 60
LAST_SUCCESS_SECONDS = 86400
logger = logging.getLogger(__name__)
DOMAIN = re.compile(r'(?:[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?\.)+[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?')


def query_expiry(domain, access_id, access_secret):
    from alibabacloud_domain20180129.client import Client
    from alibabacloud_domain20180129.models import QueryDomainByDomainNameRequest
    from alibabacloud_tea_openapi.models import Config

    client = Client(Config(access_key_id=access_id, access_key_secret=access_secret,
                           endpoint=HOST, protocol='https', connect_timeout=2500, read_timeout=3000))
    response = client.query_domain_by_domain_name(QueryDomainByDomainNameRequest(domain_name=domain))
    timestamp = response.body.expiration_date_long
    if type(timestamp) is not int or timestamp <= 0:
        raise ValueError('Invalid domain expiration')
    return datetime.fromtimestamp(timestamp / 1000, tz=timezone.utc).isoformat()


def expiry_status():
    domain = os.environ.get('XYCABIN_ALIYUN_DOMAIN', '').strip().lower().removesuffix('.')
    access_id = os.environ.get('ALIBABA_CLOUD_ACCESS_KEY_ID', '').strip()
    access_secret = os.environ.get('ALIBABA_CLOUD_ACCESS_KEY_SECRET', '').strip()
    if not all((domain, access_id, access_secret)):
        return {'state': 'not_configured'}
    if len(domain) > 253 or not DOMAIN.fullmatch(domain):
        return {'state': 'unavailable'}

    fingerprint = sha256(f'{domain}/{access_id}'.encode()).hexdigest()
    key = f'aliyun-domain:expiry:{fingerprint}'
    if recent := cache.get(key):
        return recent
    previous = cache.get(f'{key}:last-success')
    lock = f'{key}:loading'
    if not cache.add(lock, True, 30):
        return {**previous, 'state': 'stale'} if previous else {'state': 'loading', 'domain': domain}
    try:
        expiry = query_expiry(domain, access_id, access_secret)
    except Exception as error:
        # SDK errors may contain request details. Keep only the exception type.
        logger.warning('Alibaba Cloud domain expiry query failed (%s)', type(error).__name__)
        result = ({**previous, 'state': 'stale'} if previous
                  else {'state': 'unavailable', 'domain': domain})
        cache.set(key, result, RETRY_SECONDS)
    else:
        result = {'state': 'current', 'value': expiry, 'domain': domain,
                  'updated_at': datetime.now(timezone.utc).isoformat()}
        cache.set(f'{key}:last-success', result, LAST_SUCCESS_SECONDS)
        cache.set(key, result, REFRESH_SECONDS)
    finally:
        cache.delete(lock)
    return result
