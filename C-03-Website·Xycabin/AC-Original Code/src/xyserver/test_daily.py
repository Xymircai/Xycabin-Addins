"""Regression checks for the opt-in daybook and memory panel."""
from datetime import date
from unittest.mock import patch
from django.test import Client, TestCase
from . import daily, operations
from .models import SiteSettings, User


class DaybookTests(TestCase):
    endpoint = '/api/daybook/reading/'
    weather = '/api/daybook/weather/'

    def setUp(self):
        self.user = User.objects.create_user('reader')
        self.client.force_login(self.user)
        daily.WEATHER.clear()

    def post(self, obj):
        return self.client.post(self.endpoint, obj, content_type='application/json')

    @patch('xyserver.views.consume_captcha')
    def test_registration_uses_optional_birthday_and_time(self, captcha):
        SiteSettings.objects.create(key='main', data={'email_verification_enabled': False})
        password = 'Seasonal*Sample+72'
        client = Client()
        cases = [
            ('withdatetime', '1992-02-29', '04:25', {'birthday': '1992-02-29', 'pillars': '', 'time': '04:25'}),
            ('withdateonly', '1995-09-01', '', {'birthday': '1995-09-01', 'pillars': '', 'time': ''}),
            ('nodate', '', '04:25', None),
        ]
        for name, birthday, birth_time, expected in cases:
            result = client.post('/api/auth/register/', {
                'username': name, 'email': name+'@example.org', 'password': password, 'confirm': password,
                'birthday': birthday, 'time': birth_time, 'pillars': '甲辰丙寅甲子甲子'
            }, content_type='application/json')
            self.assertEqual(result.status_code, 201, result.content)
            member = User.objects.get(username=name)
            self.assertFalse(member.is_active)
            saved = daily.reading(member, 480, True)
            self.assertEqual(saved['configured'], expected is not None)
            if expected is not None:
                self.assertEqual(saved['profile'], expected)
        bad_time = client.post('/api/auth/register/', {
            'username': 'badtime', 'email': 'badtime@example.org', 'password': password, 'confirm': password,
            'birthday': '1992-02-29', 'time': '26:00'
        }, content_type='application/json')
        self.assertEqual(bad_time.status_code, 400)

    def test_account_isolation_edit_delete_and_no_plaintext(self):
        self.assertEqual(self.client.get(self.endpoint).json(), {'configured': False})
        self.assertEqual(Client().get(self.endpoint+'?edit=1').status_code, 401)
        self.assertEqual(Client().post(self.weather).status_code, 401)
        strict = Client(enforce_csrf_checks=True)
        strict.force_login(self.user)
        self.assertEqual(strict.delete(self.endpoint).status_code, 403)
        saved = self.post({'birthday': '1995-09-01'})
        self.assertEqual(saved.json()['mode'], '生日')
        self.assertIn('no-store', saved.headers['Cache-Control'])
        self.assertNotIn(b'1995-09-01', saved.content)
        self.assertNotIn('1995-09-01', str(SiteSettings.objects.get(key=daily.key(self.user)).data))
        self.assertEqual(self.client.get(self.endpoint+'?edit=1').json()['profile']['birthday'], '1995-09-01')
        other = Client()
        other.force_login(User.objects.create_user('admin_day', is_staff=True))
        self.assertFalse(other.get(self.endpoint+'?edit=1').json()['configured'])
        other.delete(self.endpoint)
        self.assertTrue(self.client.get(self.endpoint).json()['configured'])
        self.assertFalse(self.client.delete(self.endpoint).json()['configured'])
        self.assertFalse(SiteSettings.objects.filter(key=daily.key(self.user)).exists())

    def test_same_date_predictions_and_optional_details(self):
        saved = self.post({'birthday': '2000-01-07', 'time': '00:00'}).json()
        self.assertEqual(saved['mode'], '四柱')
        self.assertEqual(self.client.get(self.endpoint).json(), saved)
        self.assertEqual(daily.calculate(date(2000, 1, 7), '00:00'), '己卯丁丑甲子甲子')
        self.assertEqual(self.post({'pillars': '己卯 丁丑 甲子 甲子'}).json(), saved)
        key = daily.key(self.user)
        self.user.delete()
        self.assertFalse(SiteSettings.objects.filter(key=key).exists())

    def test_bad_inputs_leave_profile_unchanged(self):
        self.post({'birthday': '2000-02-29'})
        for obj in [{}, {'birthday': '2001-02-29'}, {'birthday': '2900-01-01'}, {'time': '02:07'},
                    {'pillars': '甲丑乙寅戊辰庚辰'}, {'pillars': 123}, {'time': '26:00', 'birthday': '2000-01-07'},
                    {'time': '20:00', 'birthday': '2000-01-07', 'pillars': '甲辰丙寅甲子甲子'}]:
            self.assertEqual(self.post(obj).status_code, 400)
        self.assertEqual(self.client.get(self.endpoint+'?edit=1').json()['profile']['birthday'], '2000-02-29')

    @patch('xyserver.daily.fetch')
    def test_weather_requires_choice_and_caches_rounded_forecasts(self, fetch):
        def query(data):
            return self.client.post(self.weather, data, content_type='application/json')
        for obj in [{'mode': 'ip'}, {'mode': 'device', 'lat': 91, 'lon': 21}, {'mode': 'unknown'}]:
            self.assertEqual(query(obj).status_code, 400)
        fetch.assert_not_called()
        fetch.return_value = {'timezone': 'Asia/Shanghai', 'current': {'time': '2026-06-10T10:00',
            'temperature_2m': 25, 'apparent_temperature': 26, 'weather_code': 3, 'wind_speed_10m': 6},
            'daily': {'time': ['2026-06-10', '2026-06-11', '2026-06-12'], 'weather_code': [3, 1, 3],
                      'temperature_2m_min': [17]*3, 'temperature_2m_max': [26]*3, 'precipitation_probability_max': [50]*3}}
        pair = {'mode': 'device', 'lat': 31.815678, 'lon': 117.22345}
        self.assertEqual(len(query(pair).json()['days']), 3)
        self.assertEqual(query(pair).status_code, 200)
        self.assertEqual(fetch.call_count, 1)
        self.assertEqual(fetch.call_args[0][1]['latitude'], 31.82)
        fetch.return_value = {'success': True, 'city': '合肥', 'latitude': 31.82, 'longitude': 117.22}
        self.assertEqual(daily.forecast({'mode': 'ip'}, '8.8.8.8')['location'], '合肥')
        fetch.side_effect = TimeoutError
        self.assertEqual(query({'mode': 'city', 'city': '合肥'}).status_code, 400)

    @patch('xyserver.daily.fetch')
    def test_next_hours_cross_midnight_and_week_uses_local_dates(self, fetch):
        dates = [f'2026-06-{i}' for i in range(10, 17)]
        stamps = ['2026-06-10T23:00'] + [f'2026-06-11T{i:02}:00' for i in range(15)]
        fetch.return_value = {
            'timezone': 'Asia/Shanghai',
            'current': {'time': '2026-06-10T23:45', 'temperature_2m': 18, 'is_day': 0,
                        'apparent_temperature': 17, 'weather_code': 61, 'wind_speed_10m': 6},
            'hourly': {'time': stamps, 'temperature_2m': list(range(16)),
                       'weather_code': [71]*16, 'is_day': [0]*7+[1]*9,
                       'precipitation_probability': [None, 0, 80]+[0]*13},
            'daily': {'time': dates, 'temperature_2m_min': [14]*7, 'temperature_2m_max': [25]*7,
                      'weather_code': [1, 2, 3, 71, 61, 80, 95], 'precipitation_probability_max': [0]*7}}
        result = daily.forecast({'mode': 'device', 'lat': 31.9, 'lon': 117.29}, '127.0.0.1')
        self.assertEqual(fetch.call_args.args[1]['forecast_days'], 7)
        self.assertFalse(result['daylight'])
        self.assertEqual([d['date'] for d in result['days']], dates)
        self.assertEqual([h['time'] for h in result['hours']], stamps[1:13])
        self.assertEqual(result['hours'][0]['rain'], 0)
        self.assertEqual(result['hours'][1]['rain'], 80)
        self.assertTrue(result['hours'][-1]['daylight'])

    def test_dish_and_weather_images_are_private_and_complete(self):
        prefix = '/media/daily-v1/'
        self.assertEqual(Client().get(prefix+'dish-000.webp').status_code, 401)
        for invalid in ('dish-200.webp', 'dish-23.webp', 'snow.jpg', 'credits.json', 'x.webp'):
            self.assertEqual(self.client.get(prefix+invalid).status_code, 404)
        names = [f'dish-{i:03d}' for i in range(200)] + ['sun', 'snow', 'rain', 'cloud', 'night']
        for name in names:
            with self.subTest(name=name):
                response = self.client.get(prefix+name+'.webp')
                self.assertEqual(response.status_code, 200)
                self.assertIn('private', response.headers['Cache-Control'])
                self.assertEqual(response.headers['Content-Type'], 'image/webp')
                self.assertEqual(response.content[8:12], b'WEBP')
                self.assertEqual(int(response.headers['Content-Length']), len(response.content))
        head = self.client.head(prefix+'night.webp')
        self.assertEqual(head.content, b'')
        self.assertEqual(head.headers['Content-Length'], response.headers['Content-Length'])

    def test_weather_scenery_requires_login_and_matches_resolution(self):
        from io import BytesIO
        from PIL import Image
        prefix = '/media/weather-v2/'
        self.assertEqual(Client().get(prefix+'rain-uhd.webp').status_code, 401)
        for invalid in ('cloud.webp', 'storm-full.webp', 'dish-000.webp', 'credits.json', 'sky-hd.webp'):
            self.assertEqual(self.client.get(prefix+invalid).status_code, 404)
        sizes = {'hd': (1920, 1080), 'qhd': (2560, 1440), 'uhd': (3840, 2160), 'mobile': (1080, 2160)}
        for scene in ('sun', 'cloud', 'fog', 'rain', 'storm', 'snow', 'night'):
            for variant, size in sizes.items():
                path = f'{prefix}{scene}-{variant}.webp'
                with self.subTest(path=path):
                    response = self.client.get(path)
                    self.assertEqual(response.status_code, 200)
                    self.assertIn('private', response.headers['Cache-Control'])
                    self.assertEqual(response.headers['Content-Type'], 'image/webp')
                    with Image.open(BytesIO(response.content)) as im:
                        self.assertEqual(im.size, size)
                        self.assertEqual(im.format, 'WEBP')
                    head = self.client.head(path)
                    self.assertEqual(head.content, b'')
                    self.assertEqual(int(head.headers['Content-Length']), len(response.content))


    def test_atlas_downloads_are_local_and_require_sign_in(self):
        prefix = '/media/atlas-v1/'
        self.assertEqual(Client().get(prefix+'00-0.jpg').status_code, 401)
        for invalid in ('sources.txt', '40-0.jpg', '00-2.jpg', '00-map.jpg', '01-map.webp.zip'):
            self.assertEqual(self.client.get(prefix+invalid).status_code, 404)
        credits = self.client.get(prefix+'credits.json').json()
        self.assertEqual(len(credits), 40)
        for i, pair in enumerate(credits):
            self.assertEqual(len(pair), 2)
            for author, license_name, license_url, link in pair:
                self.assertTrue(author and license_name)
                self.assertTrue(link.startswith('https://commons.wikimedia.org/'))
                if license_url:
                    self.assertTrue(license_url.startswith('https://creativecommons.org/'))
            for suffix, mime, magic in (('0.jpg', 'image/jpeg', b'\xff\xd8'), ('1.jpg', 'image/jpeg', b'\xff\xd8'),
                                        ('map.webp', 'image/webp', b'RIFF')):
                response = self.client.get(f'{prefix}{i:02d}-{suffix}')
                self.assertEqual(response.status_code, 200)
                self.assertEqual(response.headers['Content-Type'], mime)
                self.assertIn('private', response.headers['Cache-Control'])
                self.assertTrue(response.content.startswith(magic))
        self.assertEqual(self.client.head(prefix+'00-map.webp').content, b'')

    @patch('xyserver.daily.fetch')
    def test_period_reverse_geocode_and_ip_fallback(self, fetch):
        self.assertEqual(daily.time_period('2026-12-21T07:10', '2026-12-21T07:05', '2026-12-21T17:15', True), 'dawn')
        self.assertEqual(daily.time_period('2026-12-21T12:00', '2026-12-21T07:05', '2026-12-21T17:15', True), 'day')
        self.assertEqual(daily.time_period('2026-12-21T16:50', '2026-12-21T07:05', '2026-12-21T17:15', True), 'dusk')
        self.assertEqual(daily.time_period('2026-12-21T21:30', '2026-12-21T07:05', '2026-12-21T17:15', False), 'night')
        self.assertEqual(daily.time_period('2026-12-21T18:10', '', '', True), 'dusk')
        self.assertEqual(daily.time_period('2026-12-21T06:20', '', '', True), 'dawn')

        forecast_payload = {
            'timezone': 'Asia/Shanghai',
            'current': {'time': '2026-12-21T16:45', 'temperature_2m': 11.4, 'is_day': 1,
                        'apparent_temperature': 9.8, 'weather_code': 61, 'wind_speed_10m': 12},
            'hourly': {'time': ['2026-12-21T17:00'], 'temperature_2m': [10.5],
                       'weather_code': [61], 'is_day': [1], 'precipitation_probability': [70]},
            'daily': {'time': ['2026-12-21'], 'weather_code': [61], 'temperature_2m_min': [6],
                      'temperature_2m_max': [13], 'precipitation_probability_max': [80],
                      'sunrise': ['2026-12-21T07:05'], 'sunset': ['2026-12-21T17:15']}
        }
        # Device mode with resolve=True performs cached reverse-geocoding and falls back cleanly.
        fetch.side_effect = [
            {'city': '合肥市', 'locality': '蜀山区', 'principalSubdivision': '安徽省'},
            forecast_payload,
        ]
        res = self.client.post(self.weather, {'mode': 'device', 'lat': 31.82, 'lon': 117.22, 'resolve': True},
                               content_type='application/json')
        self.assertEqual(res.status_code, 200)
        body = res.json()
        self.assertEqual(body['location'], '合肥市 · 蜀山区')
        self.assertEqual(body['period'], 'dusk')
        self.assertEqual(body['source'], 'device')
        self.assertEqual(body['sunrise'], '2026-12-21T07:05')
        self.assertEqual(body['sunset'], '2026-12-21T17:15')

        # IP fallback when primary ipwho.is fails + ASCII city localization to Chinese.
        daily.WEATHER.clear()
        fetch.side_effect = [
            {'success': False},
            {'city': 'Hefei', 'region': 'Anhui', 'latitude': '31.82', 'longitude': '117.22'},
            {'results': [{'name': '合肥', 'latitude': 31.82, 'longitude': 117.22}]},
            forecast_payload,
        ]
        ip_res = daily.forecast({'mode': 'ip'}, '8.8.4.4')
        self.assertEqual(ip_res['location'], '合肥')
        self.assertEqual(ip_res['source'], 'ip')

    def test_weather_v3_anime_bundle_requires_login_and_serves_all_combinations(self):
        from io import BytesIO
        from pathlib import Path
        from django.conf import settings
        from django.test import override_settings
        from PIL import Image
        prefix = '/media/weather-v3/'
        self.assertEqual(Client().get(prefix + 'dusk-clear-hd.webp').status_code, 401)
        for invalid in ('sun-hd.webp', 'day-clear.webp', 'noon-clear-hd.webp', 'day-clear-uhd.webp', 'manifest.json'):
            self.assertEqual(self.client.get(prefix + invalid).status_code, 404)
        bundle = next((p for p in (
            settings.SITE_ROOT / 'AB-Resource' / 'D1-Graphic' / 'weather-v3.zip',
            settings.SITE_ROOT / 'AB-Graphic' / 'weather-v3.zip',
        ) if p.exists()), settings.SITE_ROOT / 'AB-Resource' / 'D1-Graphic' / 'weather-v3.zip')
        staged = settings.SITE_ROOT / 'AD-Temporary Space' / 'build' / 'weather-release' / 'weather-v3.zip'
        if not bundle.exists() and not staged.exists():
            self.skipTest('weather-v3.zip not present in this checkout')
        if bundle.exists():
            ctx = override_settings()
        else:
            import tempfile, shutil
            tmp = tempfile.TemporaryDirectory()
            self.addCleanup(tmp.cleanup)
            art = Path(tmp.name) / 'AB-Resource' / 'D1-Graphic'
            art.mkdir(parents=True)
            shutil.copy2(staged, art / 'weather-v3.zip')
            ctx = override_settings(SITE_ROOT=Path(tmp.name))
        sizes = {'hd': (1920, 1080), 'mobile': (900, 1600)}
        with ctx:
            for period in ('dawn', 'day', 'dusk', 'night'):
                for weather_kind in ('clear', 'cloudy', 'overcast', 'fog', 'rain', 'storm', 'snow'):
                    for variant, size in sizes.items():
                        path = f'{prefix}{period}-{weather_kind}-{variant}.webp'
                        with self.subTest(path=path):
                            response = self.client.get(path)
                            self.assertEqual(response.status_code, 200)
                            self.assertIn('private', response.headers['Cache-Control'])
                            self.assertEqual(response.headers['Content-Type'], 'image/webp')
                            with Image.open(BytesIO(response.content)) as im:
                                self.assertEqual(im.size, size)
                                self.assertEqual(im.format, 'WEBP')
                            head = self.client.head(path)
                            self.assertEqual(head.content, b'')
                            self.assertEqual(int(head.headers['Content-Length']), len(response.content))

    def test_memory_keeps_raw_breakdown_and_reports_available(self):
        meminfo = 'MemTotal: 4096 kB\nMemFree: 256 kB\nMemAvailable: 3072 kB\nCached: 2500 kB\n'
        with patch.object(operations, 'Path') as path, patch.object(operations, 'os') as os_api:
            os_api.name = 'posix'
            path.return_value.read_text.side_effect = [meminfo, 'VmRSS: 160 kB\n']
            data = operations.memory_status()
        self.assertEqual(data['working'], 1024 * 1024)
        self.assertEqual(data['process_rss'], 160 * 1024)
        self.assertEqual(data['used'], (4096 - 256) * 1024)
        self.assertEqual(sum(data['breakdown'].values()), data['total'])
