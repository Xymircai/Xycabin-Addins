"""Website service entry: setup, serve, check, or test. No WPS installation."""
import argparse
import os
import sys

sys.dont_write_bytecode = True
os.environ.setdefault('DJANGO_SETTINGS_MODULE', 'xyserver.settings')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('command', choices=['setup', 'serve', 'check', 'test', 'makemigrations'])
    parser.add_argument('--host', default='127.0.0.1')
    parser.add_argument('--port', type=int, default=8770)
    parser.add_argument('--accounts-stdin', action='store_true', help='Read initial account definitions from stdin; never overwrite an existing account')
    parser.add_argument('--update-superadmins', action='store_true',
                        help='With setup --accounts-stdin, explicitly set the role and password of named superadmins')
    args = parser.parse_args()
    import django
    django.setup()
    from django.core.management import call_command
    if args.command == 'setup':
        call_command('migrate', interactive=False)
        call_command('bootstrap_site', accounts_stdin=args.accounts_stdin, update_superadmins=args.update_superadmins)
        from site_core import load, generate
        from django.conf import settings
        generate(vars(load(settings.SITE_ROOT / 'AA-Program/C3-XycabinSite_Configure.py')), settings.SITE_ROOT)
    elif args.command == 'serve':
        from django.conf import settings
        from django.core.wsgi import get_wsgi_application
        from waitress import serve
        from xyserver.recycle import start_cleanup
        proxy_ip = os.environ.get('XYCABIN_PROXY_IP', '127.0.0.1')
        proxy = {'trusted_proxy': proxy_ip, 'trusted_proxy_count': 1,
                 'trusted_proxy_headers': {'x-forwarded-for', 'x-forwarded-proto'}} if settings.SECURE_PROXY_SSL_HEADER else {}
        print('AuditCabin: http://%s:%s/ (persistent database; Ctrl+C stops the service)' % (args.host, args.port), flush=True)
        stop_cleanup = start_cleanup()
        try:
            # Allow all request sizes representable by the storage system.
            serve(get_wsgi_application(), host=args.host, port=args.port, threads=4,
                  max_request_body_size=(1 << 63) - 1, **proxy)
        finally:
            stop_cleanup.set()
    elif args.command == 'test':
        call_command('test', 'xyserver', verbosity=2, interactive=False)
    elif args.command == 'makemigrations':
        call_command('makemigrations', 'xycabin')
    else:
        call_command('check')


if __name__ == '__main__':
    main()
