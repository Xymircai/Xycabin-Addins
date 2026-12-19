"""Read-only Tencent Cloud Lighthouse monitoring."""
import hmac
import json
import logging
import os
import re
from datetime import datetime, timezone
from hashlib import sha256
from http.client import HTTPException, HTTPSConnection

from django.core.cache import cache

HOST = 'lighthouse.tencentcloudapi.com'
VERSION = '2020-03-24'
logger = logging.getLogger(__name__)


class LighthouseError(ValueError):
    pass


def utc_date(value):
    try:
        stamp = datetime.fromisoformat(value.replace('Z', '+00:00'))
    except (AttributeError, ValueError):
        return None
    return stamp if stamp.tzinfo is not None else None


def signed_headers(action, region, payload, secret_id, secret_key, now):
    algorithm = 'TC3-HMAC-SHA256'
    date = now.strftime('%Y-%m-%d')
    timestamp = str(int(now.timestamp()))
    scope = f'{date}/lighthouse/tc3_request'
    content_type = 'application/json; charset=utf-8'
    signed = 'content-type;host;x-tc-action'
    canonical_headers = f'content-type:{content_type}\nhost:{HOST}\nx-tc-action:{action.lower()}\n'
    canonical = '\n'.join(('POST', '/', '', canonical_headers, signed, sha256(payload).hexdigest()))
    message = '\n'.join((algorithm, timestamp, scope, sha256(canonical.encode()).hexdigest()))
    key = ('TC3' + secret_key).encode()
    for part in (date, 'lighthouse', 'tc3_request'):
        key = hmac.digest(key, part.encode(), 'sha256')
    signature = hmac.digest(key, message.encode(), 'sha256').hex()
    return {
        'Host': HOST,
        'Content-Type': content_type,
        'X-TC-Action': action,
        'X-TC-Version': VERSION,
        'X-TC-Region': region,
        'X-TC-Timestamp': timestamp,
        'Authorization': f'{algorithm} Credential={secret_id}/{scope}, SignedHeaders={signed}, Signature={signature}',
    }


def request(action, region, instance_id, secret_id, secret_key):
    payload = json.dumps({'InstanceIds': [instance_id]}, separators=(',', ':')).encode()
    headers = signed_headers(action, region, payload, secret_id, secret_key, datetime.now(timezone.utc))
    if token := os.environ.get('TENCENTCLOUD_SESSION_TOKEN', '').strip():
        headers['X-TC-Token'] = token
    connection = HTTPSConnection(HOST, timeout=3)
    try:
        connection.request('POST', '/', body=payload, headers=headers)
        response = connection.getresponse()
        if response.status != 200:
            raise LighthouseError(f'HTTP {response.status}')
        result = json.loads(response.read(256 * 1024))['Response']
        if error := result.get('Error'):
            code = error.get('Code', '')
            raise LighthouseError(code if re.fullmatch(r'[a-zA-Z0-9_.-]{1,100}', code) else 'API error')
        return result
    finally:
        connection.close()


def matching_instance(rows, instance_id):
    for row in rows:
        if row['InstanceId'] == instance_id:
            return row
    raise LighthouseError('Instance missing')


def traffic_package(payload, instance_id):
    instance = matching_instance(payload['InstanceTrafficPackageSet'], instance_id)
    now = datetime.now(timezone.utc)
    active = []
    for package in instance['TrafficPackageSet'] or []:
        start = utc_date(package.get('StartTime'))
        end = utc_date(package.get('EndTime'))
        if start and end and start <= now < end and package['TrafficPackageTotal'] > 0:
            active.append((end, package))
    if not active:
        return None
    return {
        'used': sum(package['TrafficUsed'] for _, package in active),
        'total': sum(package['TrafficPackageTotal'] for _, package in active),
        'available': sum(package['TrafficPackageRemaining'] for _, package in active),
        'period_end': min(end for end, _ in active).isoformat(),
    }


def instance_expiry(payload, instance_id):
    instance = matching_instance(payload['InstanceSet'], instance_id)
    expiry = utc_date(instance.get('ExpiredTime'))
    return expiry.isoformat() if expiry else None


def read_status(action, parse, interval):
    region = os.environ.get('XYCABIN_TENCENT_REGION', '').strip()
    instance_id = os.environ.get('XYCABIN_TENCENT_INSTANCE_ID', '').strip()
    secret_id = os.environ.get('TENCENTCLOUD_SECRET_ID', '').strip()
    secret_key = os.environ.get('TENCENTCLOUD_SECRET_KEY', '').strip()
    if not all((region, instance_id, secret_id, secret_key)):
        return {'state': 'not_configured'}

    fingerprint = sha256(f'{region}/{instance_id}/{secret_id}'.encode()).hexdigest()
    key = f'lighthouse:{action}:{fingerprint}'
    if recent := cache.get(key):
        return recent
    previous = cache.get(f'{key}:last-success')
    if not cache.add(f'{key}:loading', True, interval):
        return previous or {'state': 'loading'}
    try:
        value = parse(request(action, region, instance_id, secret_id, secret_key), instance_id)
    except (OSError, HTTPException, AttributeError, KeyError, TypeError, ValueError) as error:
        detail = str(error) if isinstance(error, LighthouseError) else type(error).__name__
        logger.warning('Tencent Lighthouse %s failed (%s)', action, detail)
        if previous and previous['value'] is not None:
            result = {**previous, 'state': 'stale'}
        else:
            result = {'state': 'unavailable'}
    else:
        result = {'state': 'current' if value is not None else 'empty', 'value': value,
                  'updated_at': datetime.now(timezone.utc).isoformat()}
        cache.set(f'{key}:last-success', result, 86400)
    cache.set(key, result, interval)
    return result


def traffic_status():
    return read_status('DescribeInstancesTrafficPackages', traffic_package, 60)


def server_expiry_status():
    return read_status('DescribeInstances', instance_expiry, 900)
