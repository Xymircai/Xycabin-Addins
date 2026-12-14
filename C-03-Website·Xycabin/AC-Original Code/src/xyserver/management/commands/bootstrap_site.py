import copy
import json
import sys
from django.core.management.base import BaseCommand, CommandError
from django.db import transaction
from xyserver.models import AuditEvent, Category, Resource, SiteSettings, User
from xyserver.services import defaults


class Command(BaseCommand):
    help = 'Initialize public content; read requested accounts from private stdin only. Existing accounts are not reset.'

    def add_arguments(self, parser):
        parser.add_argument('--accounts-stdin', action='store_true')
        parser.add_argument('--update-superadmins', action='store_true')

    @transaction.atomic
    def handle(self, *args, **options):
        data = defaults()
        deleted_categories = set(AuditEvent.objects.filter(action='category.delete').values_list('target', flat=True))
        for i, item in enumerate(data['categories']):
            if item['id'] not in deleted_categories:
                Category.objects.get_or_create(slug=item['id'], defaults={'name': item['name'], 'caption': item['caption'], 'icon': item.get('icon', item['id']), 'position': i, 'protected': item['id'] == 'addins'})
        categories = Category.objects.in_bulk(field_name='slug')
        retired = set(AuditEvent.objects.filter(action='resource.purge').values_list('target', flat=True))
        for i, p in enumerate(data['products'] + data['catalog']):
            if p['id'] in retired:
                continue
            value = copy.deepcopy(p)
            builtin = value['id'] in ('word', 'excel')
            category = categories.get('addins' if builtin else value['category'])
            if category is None:
                continue
            if builtin:
                value['summary'] = value['tagline']
                value['filename'] = ''
                value['download_url'] = data['downloads'][value['id']].get('baidu', '')
            Resource.objects.get_or_create(slug=value['id'], defaults={'category': category, 'data': value, 'position': i, 'builtin': builtin})
        SiteSettings.objects.get_or_create(key='main')
        created = updated = 0
        if options['update_superadmins'] and not options['accounts_stdin']:
            raise CommandError('--update-superadmins requires --accounts-stdin')
        if options['accounts_stdin']:
            records = json.load(sys.stdin)
            if not isinstance(records, list):
                raise CommandError('初始账号须为 JSON 列表')
            for record in records:
                username = record['username'].strip()
                role = record.get('role')
                password = record.get('password')
                if role not in ('admin', 'user', 'superadmin') or not isinstance(password, str) or not password:
                    raise CommandError('初始账号定义无效')
                existing = User.objects.filter(username_key=username.casefold()).first()
                if existing is None:
                    User.objects.create_user(username=username, password=password, email=record.get('email', ''),
                                             is_staff=role != 'user', is_superuser=role == 'superadmin')
                    created += 1
                elif role == 'superadmin' and options['update_superadmins']:
                    existing.username = username
                    existing.is_staff = existing.is_superuser = existing.is_active = True
                    existing.registration_status = User.RegistrationStatus.APPROVED
                    if not existing.check_password(password):
                        existing.set_password(password)
                    existing.save()
                    updated += 1
        self.stdout.write(f'Public content initialized; {created} requested accounts created, {updated} superadmins set.')
