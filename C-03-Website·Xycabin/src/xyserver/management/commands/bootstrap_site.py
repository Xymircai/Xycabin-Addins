import copy
import json
import sys
from django.core.management.base import BaseCommand, CommandError
from django.db import transaction
from xyserver.models import Category, Resource, SiteSettings, User
from xyserver.services import defaults


class Command(BaseCommand):
    help = 'Initialize public content; read requested accounts from private stdin only. Existing accounts are not reset.'

    def add_arguments(self, parser):
        parser.add_argument('--accounts-stdin', action='store_true')

    @transaction.atomic
    def handle(self, *args, **options):
        data = defaults()
        for i, item in enumerate(data['categories']):
            Category.objects.get_or_create(slug=item['id'], defaults={'name': item['name'], 'caption': item['caption'], 'icon': item.get('icon', item['id']), 'position': i, 'protected': item['id'] == 'addins'})
        for i, p in enumerate(data['products'] + data['catalog']):
            value = copy.deepcopy(p)
            builtin = value['id'] in ('word', 'excel')
            category = Category.objects.get(slug='addins' if builtin else value['category'])
            if builtin:
                value['summary'] = value['tagline']
                value['filename'] = ''
                value['download_url'] = data['downloads'][value['id']].get('baidu', '')
            Resource.objects.get_or_create(slug=value['id'], defaults={'category': category, 'data': value, 'position': i, 'builtin': builtin})
        SiteSettings.objects.get_or_create(key='main')
        created = 0
        if options['accounts_stdin']:
            records = json.load(sys.stdin)
            if not isinstance(records, list):
                raise CommandError('初始账号须为 JSON 列表')
            for record in records:
                username = record['username'].strip()
                if User.objects.filter(username_key=username.casefold()).exists():
                    continue
                if record.get('role') not in ('admin', 'user') or not isinstance(record.get('password'), str) or not record['password']:
                    raise CommandError('初始账号定义无效')
                User.objects.create_user(username=username, password=record['password'], email=record.get('email', ''), is_staff=record['role'] == 'admin')
                created += 1
        self.stdout.write('Public content initialized; %s requested accounts created. Existing data preserved.' % created)
