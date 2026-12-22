"""Private birthdays and opt-in forecasts. No background jobs or location history."""
import base64
from datetime import date, datetime, timedelta, timezone
from hashlib import sha256
from ipaddress import ip_address
import json
import math
import re
from threading import BoundedSemaphore
from urllib.parse import urlencode
from urllib.request import urlopen

from cryptography.fernet import Fernet, InvalidToken
from django.conf import settings
from django.core.cache.backends.locmem import LocMemCache
from django.core.exceptions import ValidationError
from django.db.models.signals import post_delete
from django.dispatch import receiver

from .models import SiteSettings, User

STEMS = '甲乙丙丁戊己庚辛壬癸'
BRANCHES = '子丑寅卯辰巳午未申酉戌亥'
ELEMENTS = '木火土金水'
WEATHER = LocMemCache('daily-forecast', {'MAX_ENTRIES': 256, 'TIMEOUT': 900})
SLOTS = BoundedSemaphore(4)


def birthday(value):
    try:
        if not isinstance(value, str) or not re.fullmatch(r'[0-9]{4}-[0-9]{2}-[0-9]{2}', value):
            raise ValueError
        day = date.fromisoformat(value)
        if day > datetime.now(timezone(timedelta(hours=14))).date():
            raise ValueError
        return day
    except ValueError:
        raise ValidationError('请填写有效的公历生日，不能选择未来日期')


def key(user):
    return f'daybook:{user.pk}'


def vault(user):
    # Bind ciphertext to the original account even if a user ID is later reused.
    context = f'daybook:v1:{user.pk}:{user.date_joined.timestamp():.6f}'
    return Fernet(base64.urlsafe_b64encode(sha256((settings.SECRET_KEY + context).encode()).digest()))


@receiver(post_delete, sender=User, dispatch_uid='daybook.forget')
def forget(sender, instance, **kwargs):
    SiteSettings.objects.filter(key=key(instance)).delete()


# Month boundaries in China standard time, in minutes since the first of each month.
# Computed from 6tail/lunar-python 1.5.0 (MIT), years 1900–2100, one hex word per jie.
TERMS = '1c9c14201e1619c11dfc1f17272f29732a052d86287826a81dfa157c1f731b211f5f207d28942ad72b672ee729db280d1f6016e320d81c8220bb21d429e72c272cb7303a2b32296a20c0184422371dde221623302b452d882e1b319e2c962acc222219a51df8199f1dd71ef12708294c29de2d602855268a1de015641f5a1b031f3b205228642aa52b362eb829ae27e31f3a16c020b91c64209d21b529c82c082c99301b2b13294a20a0182322181dbf21f6230d2b202d602df331772c712aa821fe19801dd219781daf1ec826dc291f29b12d33282b26601db615391f2d1ad61f0f202a28402a832b132e94298a27bf1f16169c20911c37206c218129922bd22c632fe62ade2915206d17f321e71d8d21c122d62ae92d2d2dc231472c3f2a7421c8194a1d9d19451d7c1e9426a928ee29822d0727ff26331d8615071ef91aa01ed71fee27ff2a402ad32e582952278a1edf166220541bfa20312148295c2b9e2c312fb72ab428ee204517c621b51d562187229d2ab02cf42d8a31112c0e2a4821a019221d7219121d421e56266a28af29452ccc27c725ff1d5614da1ecd1a721ea61fbc27cf2a132aa82e2f292927611eb9163e20311bd62007211729252b642bf82f812a7f28bb20141798218a1d2d215e22712a812cc32d5830e22be02a1a217118f31d4418e71d1c1e332647288b291f2ca627a125db1d3214b51ea61a491e7d1f9227a329e42a762dfb28f627301e89160f20021ba61fd920ef29022b462bdb2f622a5e28971fee177121611d02213322472a5b2ca12d3a30c42bc129f9214e18ce1d1d18be1cee1e022616285d28f62c81277e25b51d0a14891e781a1b1e4e1f65277929c02a592de428e3271d1e7315f31fe01b7f1fad20be28ce2b112ba82f352a3828771fd11753213f1cdb210622152a262c6c2d0630942b9529d3212c18ad1cfa18971cc41dd625e9283028ca2c56275625921ceb146d1e5c19fc1e291f37274429852a1c2da828a826e51e3f15c41fb51b561f83209328a02ae12b792f062a0928471fa01721210f1cad20da21ea29fa2c3d2cd630632b6629a520fe187e1cca18671c941da425b527f8288f2c1a271a25571cb014321e2019bf1dee1f022715295a29f22d7c287b26b81e1115941f831b201f4b205a28692aac2b452ed129d328111f6b16ed20db1c7720a121ae29be2c042ca130302b32296d20c318421c8e182b1c591d6b257f27c828652bf526f725331c8814061df1198e1dbb1ecb26da291e29b82d47284c268b1de415631f4e1ae91f14202328342a792b152ea629ad27ee1f4816c720af1c46206e217c298f2bd82c7730092b10295120ac182c1c74180b1c311d3d254d279428322bc326c725061c6013e21dcf19691d921ea026b028f629942d27282d266c1dc715491f361ad01ef72001280c2a4f2aeb2e7e298827cb1f2716a920931c2c2052215b29672bab2c482fdb2ae32925208017ff1c4917e21c0c1d1b252d277328102ba126a724e81c4313c41dae19481d711e7e268b28ce29672cf627fb263c1d99151c1f091aa31eca1fd527e32a282ac42e55295c279d1ef7167720601bf9201f212c293c2b852c262fba2ac12901205917d61c1e17b61bdd1ce924f8273f27dd2b71267724b61c0e138b1d74190c1d351e432654289b293b2cd027d8261a1d7314f11ed81a6d1e911f9b27aa29f02a8e2e24293027761ed3165220371bc91fea20f128fe2b462be72f7d2a8728cb202617a51bec17801ba31cad24bd270727aa2b41264a248c1be713661d4f18e51d091e11261b285f28fd2c93279d25e11d3e14bf1ea91a401e631f69277429b82a562dee28fb27411e9c161a1fff1b931fb620c028ce2b172bb82f512a5e28a31fff177c1bc117541b761c80248e26d527732b08261224571bb313331d1b18af1cd31ddd25ed283528d52c6a277525b81d1514961e7d1a111e321f392746298e2a2f2dc828d4271a1e7715f71fdd1b701f8f209528a02ae92b8c2f262a3328761fcf174c1b9117241b471c51246126ac27522aed25fb243e1b9713131cf7188b1cae1db625c3280928aa2c432753259a1cf714761e5a19eb1e0a1f10271c29622a042d9e28af26f91e5715d41fb61b431f60206728762ac22b682f052a15285d1fbb17391b7c170b1b281c2c2439268127242abe25cc24121b6e12ef1cd518671c861d8b259627dd28802c1c272b25721ccf144e1e3419c51de31ee626ef293529d92d75288826d21e3115af1f921b211f3e2041284a2a8f2b322ece29de28261f8317001b4216d11af01bf82406265026f42a8f259e23e51b4112bf1ca318331c521d58256427ab284c2be526f4253c1c9a141a1dff198e1daa1ead26b728ff29a22d3e284e26961df2156e1f4f1adc1ef91ffd280c2a592b032ea329b527fc1f5616d11b11169d1aba1bbe23cb261526bc2a5a256c23b31b0e12891c6917f61c131d172524276d28142bb426c825131c7013ed1dcc19551d6e1e70267c28c6296e2d0f282626751dd615541f321aba1ed01fcf27d82a212aca2e6b297f27cb1f2a16a81ae916731a8b1b8c239725e3268d2a2f2543238d1aec126a1c4d17da1bf41cf524fc274327e82b88269e24eb1c4c13cb1daf193c1d551e542659289e29432ce327fb26491da815251f041a8e1ea81faa27b529ff2aa82e4b296127ae1f0d168a1ac916531a6d1b70237c25c5266a2a08251b23661ac512441c2617b21bcb1ccd24d8272227c82b66267924c41c2313a21d83190d1d241e24262f287a29242cc727dd26291d8715041ee41a6d1e831f82278c29d62a812e24293927821edd16571a95161f1a371b3923462592263e29e324fa23451aa012181bf5177e1b971c9824a326ed27962b39265224a11c01137c1d5918df1cf31df125f9284228eb2c8f27a925f91d5914d41eae1a311e421f3f274b299a2a492df0290a27591eb816331a6f15f41a061b03230d2559260429a924c1230f1a6e11ec1bcb17521b661c62246826b0275a2b00261a24691bca13461d2418a91cbc1db725bd280628b22c5a277825cb1d2d14a91e851a091e1b1f17271d29662a102db628d027201e8115fd1a3915be19d11acf22d9252425cf2974248e22dd1a3d11ba1b97171e1b321c3024392682272c2ad125ea243a1b9d131b1cfa18801c931d8d259427dd28882c2e274825971cf714711e4d19d11de31edf26e9293829e92d9428b026ff1e5c15d41a0e159319a71aa522b024fd25ab2953246f22be1a1d11961b7116f51b081c05240e265927052aae25cb241d1b7f12f91cd218511c601d5a256327b028602c0c272d25821ce614621e3a19b91dc51ebe26c5291329c22d6d288a26dc1e3d15b919f3157419831a7b228224cf2580292b2449229a19fa11751b5116d51ae51bde23e3262d26db2a8625a523f91b5c12d91cb418371c461d3d2541278828342bde26fe25531cb4142e1e0519851d931e8c269428e129912d3d285e26b21e13158d19c4154419531a4e225824a4255128fa2417226919cb11481b2216a31ab11baa23b125fc26a92a52256f23c11b2312a01c7917f81c031cf92500274d28002bae26cf25231c8513ff1dd619551d611e58265e28ac295e2d0c282d267f1ddd1555198b150a19181a1022172465251728c523e7223b199b11121ae816661a731b6c237225be266e2a1d254123991afd12781c4f17cb1bd51cca24cf271a27c92b77269b24f31c5713d11da619201d281e1c2622287229272cd827fb26511db4152f196614e218ec19e221e9243724ea289823ba220f197210ee1ac716471a531b48234b2595264529f32516236d1ad1124c1c23179f1ba81c9c249f26eb279e2b50267724d11c3513af1d8419001d091dff2605285229042cb327d7262e1d91150b194014bc18c619bd21c4241224c42872239421ea194c10c71a9d161a1a241b19231f256d261f29cf24f223491aad12291c01177d1b861c7a247e26cb277e2b2f265424aa1c0b13831d5618d01cd71dcb25d1282228d92c8e27b5260b1d6b14e01911148b1894198b219323e32499284c237221ca192c10a31a7615f019f81aed22f2253e25f129a424cb23261a8b12031bd417491b4a1c3a243f268e27452afb262624831be913631d3518aa1cab1d9b259f27ef28a72c5c278425dd1d4214bc18ef1467186b195a215d23aa24602814233d219618f910731a4815c119c61ab522b5250025b4296a249522f11a5811d31ba717201b251c152415265f27122ac625f1244d1bb2132b1cfc18721c761d66256a27b7286d2c22274b25a61d0b148418b5142c18311924212b237a242f27e12308216118c610411a16158f19941a86228b24d8258c293f246522be1a23119d1b7016e61ae71bd523d8262826e12a9a25c524201b8412fb1ccc18411c441d342539278b28472bff272a25831ce51459188913fe180218f420f92349240227bb22e7214218a5101a19e9155d195e1a4e225124a025592912244222a11a0911821b5116c31ac21baf23b2260226ba2a7425a224011b6812e01cae181e1c1b1d07250a275b28172bd22700255e1cc4143c186c13df17de18cc20ce231d23d7279122bf211d18830ffc19cf154519461a3322342480253628ee241d227c19e3115c1b2c169e1a9c1b86238525d2268b2a46257723d91b4112b91c8817f81bf71ce424e7273727f12baa26d725361c9c1414184413b617b618a520a822f723af2766229220ef18550fce199e1511190f19fa21fb2449250228bb23ea224819b011291afa166d1a6b1b57235825a726622a1d254c23aa1b0e12831c5017c11bbf1cab24ac26fd27bb2b7826a825061c6913dd1808137817761865206822b923752732226320c218270f9d196a14da18d819c621c9241824d2288d23be2220198911001aca16361a2d1b1523152566262429e32517237a1ae3125b1c2617911b891c71247326c627872b46267824d81c3e13b517e31352174d183720372287234527032235209517fb0f72194014af18a91990218d23db24962856238b21ef195810d01a9d160c1a071aef22ee253d25f929b924ee23521abb12311bfb17661b601c49244a269a27582b17264b24ad1c15138c17b61322171b18062009225a231726d42206206817d10f4a191814871882196c216e23bf247b2839236b21cc193510ad1a7815e419da1ac022be251025d0299324c9232c1a9312081bd2173d1b341c1c241e267227342af8262d248f1bf41368179112fd16f717e11fe3223522f426b621ec204f17b70f2b18f4145d185319392137238624452807233f21a71913108b1a5415bd19b11a95229424e625a7296a24a223081a7211e91bb117191b0d1bf123ef264127032ac725fe24621bca1341176b12d416c917ae1fac21fc22bb267e21b5201a17830efa18c61433182b1911210f235d241b27dd2314217b18e5105c1a24158c19801a63225f24ad256d2931246b22d31a3e11b41b7b16e11ad51bba23ba260d26ce2a9125c9242d1b96130b1734129d1693177b1f7c21cf228f265121861fea17520ec8189213fa17ee18d120cd231e23de27a222db214118ab102219eb155219451a2822262479253e2905244022a51a0c117e1b4316a91a9d1b82238225d6269b2a63259f24051b6c12de170112661659173e1f3d21902252261a21561fbf17290e9d186313c817bb18a0209f22f323b5277c22b821231890100619cb152c191919f921f52447250c28d62414227f19ec11631b29168b1a781b56235325a8266e2a38257523dd1b4712bd16e5124c163e17201f1e2170223425fc21381fa1170b0e81184913b017a0187f207722c52386274e228d20f918670fde19a5150a18fa19da21d5242624e928b223f0225b19c6113b1b0016631a541b3723362589264c2a14255023b91b24129816bd1221161116f31ef12143220525cb21061f6e16d90e501817137d176f1851204f22a32368272f226b20d3183d0fb2197614d918c619a521a123f524bc288823c82231199a110c1acd162e1a1b1afa22f8254e261729e42524238d1af41264168611e715d716ba1eba211021d725a320e31f4e16b90e2a17eb134a17341812200c225e232326ef223120a0180f0f85194714a4188b1967216223b6247f284e239121fe196b10df1aa115ff19e81ac422c0251525df29ae24f0235c1ac8123b165e11bd15a716831e7c20cd2193256020a21f10167d0df217b71319170617e31fdd222e22f426c12204207417e20f5719181476185f193b21352386244d281c236021d0193f10b41a7415d119b91a95229024e525ad297a24bc23291a96120b162e118d157916591e5620ac2174254120811eed165a0dcf179312f316dc17b71fb0220122c9269621d9204717b50f2b18ee144d1835190f2109235d242827fa233f21ac191610871a4715a519901a6e226b24c2258e296024a523131a7d11ed160b11671551162e1e29207c2145251420591eca16380dab176b12c716af178b1f8721dc22a6267621bc202e179d0f1218d01429180c18e420de2334240127d4231b218d18fc10701a2e1587196a1a412239248f255c292f247522e41a5011c315e41140152816031dfd2052211d24f020361ea616130d86174712a3168917601f5621a5226d263f21881ffc176d0ee118a113fa17dd18b420ab22fd23c7279a22e3215518c4103619f3154c19321a0c2208245f252b28fd244322b41a2211951b5316ac1a911b6b236425b726802a5025952405'


def calculate(day, birth_time):
    if not 1900 <= day.year <= 2100 or not re.fullmatch(r'(?:[01][0-9]|2[0-3]):[0-5][0-9]', birth_time):
        raise ValidationError('按出生时间换算时，请填写 1900 年以后的生日和有效时间')
    hour, minute = map(int, birth_time.split(':'))
    index = ((day.year - 1900) * 12 + day.month - 1) * 4
    month = day.month - int((day.day - 1) * 1440 + hour * 60 + minute < int(TERMS[index:index + 4], 16))
    year = day.year - 1984
    days = (day - date(2000, 1, 7)).days
    slot = (hour + 1) // 2 % 12

    def pair(stem, branch):
        return STEMS[stem % 10] + BRANCHES[branch % 12]

    solar_year = year - int(month < 2)
    return (pair(solar_year, solar_year) + pair(year * 2 + month, month) + pair(days, days) +
            pair(2 * (days + int(hour == 23)) + slot, slot))


def profile(data):
    birth = birthday(data['birthday']) if data.get('birthday') not in ('', None) else None
    time, manual = data.get('time', ''), data.get('pillars', '')
    if not isinstance(time, str) or not isinstance(manual, str) or len(manual) > 32:
        raise ValidationError('请核对补充资料')
    manual = ''.join(manual.split())
    if time:
        if not birth or manual:
            raise ValidationError('用出生时间换算时需要生日，请勿同时填写八字')
        calculate(birth, time)
    if manual:
        if len(manual) != 8 or any(a not in STEMS or b not in BRANCHES or STEMS.index(a) % 2 != BRANCHES.index(b) % 2
                                   for a, b in zip(manual[::2], manual[1::2])):
            raise ValidationError('请检查年、月、日、时四组干支')
    if not birth and not manual:
        raise ValidationError('请填写公历生日，或在补充信息中直接填写八字')
    return {'birthday': birth.isoformat() if birth else '', 'time': time, 'pillars': manual}


def save(user, value):
    token = vault(user).encrypt(json.dumps(value).encode()).decode('ascii')
    row, created = SiteSettings.objects.select_for_update().get_or_create(
        key=key(user), defaults={'data': {'token': token}})
    if not created:
        row.data = dict(row.data, token=token)
        row.save(update_fields=['data'])


def local_day(offset):
    try:
        minutes = int(offset)
        if not -720 <= minutes <= 840:
            raise ValueError
    except (TypeError, ValueError):
        raise ValidationError('时区无效')
    return datetime.now(timezone(timedelta(minutes=minutes))).date()


def reading(user, offset, edit=False):
    from .almanac import ADVICE
    today = local_day(offset)
    stored = SiteSettings.objects.filter(key=key(user)).values_list('data', flat=True).first()
    if not stored:
        return {'configured': False}
    try:
        info = json.loads(vault(user).decrypt(stored['token'].encode('ascii')))
    except (KeyError, InvalidToken, UnicodeError):
        return {'configured': False, 'reset': True}
    day = (today - date(2000, 1, 7)).days
    if edit:
        return {'configured': True, 'profile': info}
    born = date.fromisoformat(info['birthday']) if info['birthday'] else None
    full = calculate(born, info['time']) if info['time'] else info['pillars']
    master = STEMS.index(full[4]) // 2 if full else (born - date(2000, 1, 7)).days % 10 // 2
    relation = (day % 10 // 2 - master) % 5
    title, focus = [('同气相应', '协作'), ('灵感舒展', '表达'), ('有序收获', '收尾'),
                    ('稳中有进', '专注'), ('静中蓄力', '学习')][relation]
    suggestion = ADVICE[relation][(2*(day//10)+day%2) % 6]
    seed = (sum((i + 1) * (STEMS + BRANCHES).index(ch) for i, ch in enumerate(full))
            if full else born.toordinal()) + day
    if born and (born.month, born.day) == (today.month, today.day):
        title, focus, suggestion = '生日快乐', '庆祝', '选一样你真正喜欢的事，给今天留一段只属于自己的时间。'
    return {'configured': True, 'mode': '四柱' if full else '生日', 'date': today.isoformat(), 'day': STEMS[day % 10] + BRANCHES[day % 12],
            'element': ELEMENTS[master], 'title': title, 'focus': focus, 'advice': suggestion,
            'color': ['竹青', '琥珀', '雾蓝', '月白', '绛红', '松绿', '暮紫'][seed % 7],
            'small': ['绕一条有树荫的路', '为自己泡一杯好茶', '把书桌留出一角', '向老朋友问个好',
                      '记下今天的小确幸', '听一首没听过的歌', '去窗边看一次日落', '拍一张喜欢的照片'][seed % 8]}


def fetch(url, params=None):
    target = url + '?' + urlencode(params) if params else url
    with urlopen(target, timeout=3.5) as response:
        return json.loads(response.read(65536))


def coordinate(value, limit):
    if isinstance(value, bool) or not isinstance(value, (int, float)) or not -limit <= value <= limit:
        raise ValidationError('定位坐标无效')
    return round(value, 2)


def _minutes(stamp):
    if not isinstance(stamp, str) or 'T' not in stamp:
        return None
    parts = stamp.split('T', 1)[1][:5].split(':')
    if len(parts) != 2:
        return None
    try:
        hh, mm = int(parts[0]), int(parts[1])
    except ValueError:
        return None
    if not (0 <= hh <= 23 and 0 <= mm <= 59):
        return None
    return hh * 60 + mm


def time_period(current_time, sunrise='', sunset='', daylight=True):
    now_m = _minutes(current_time)
    rise_m = _minutes(sunrise)
    set_m = _minutes(sunset)
    if now_m is not None and rise_m is not None and set_m is not None and rise_m < set_m:
        mid = (rise_m + set_m) // 2
        if rise_m - 35 <= now_m < min(rise_m + 75, mid):
            return 'dawn'
        if max(set_m - 75, mid) <= now_m <= set_m + 40:
            return 'dusk'
        return 'day' if rise_m <= now_m <= set_m else 'night'
    if now_m is not None:
        if 5 * 60 <= now_m < 8 * 60:
            return 'dawn'
        if 8 * 60 <= now_m < 17 * 60:
            return 'day' if daylight else 'night'
        if 17 * 60 <= now_m < 20 * 60:
            return 'dusk'
        return 'night'
    return 'day' if daylight else 'night'


def reverse_geocode(lat, lon):
    cache_key = f'place:{lat}:{lon}'
    cached = WEATHER.get(cache_key)
    if cached is not None:
        return cached or None
    label = ''
    try:
        raw = fetch('https://api.bigdatacloud.net/data/reverse-geocode-client',
                    {'latitude': lat, 'longitude': lon, 'localityLanguage': 'zh'})
        if isinstance(raw, dict):
            city = (raw.get('city') or '').strip()
            locality = (raw.get('locality') or '').strip()
            sub = (raw.get('principalSubdivision') or '').strip()
            if city and locality and locality != city and len(locality) <= 12 and locality not in city and city not in locality:
                label = f'{city} · {locality}'
            else:
                label = city or locality or sub
    except Exception:
        return None
    label = label[:60]
    WEATHER.set(cache_key, label, 86400)
    return label or None


def _localize_city(name, lat, lon):
    if not name or not name.isascii():
        return name
    try:
        matches = fetch('https://geocoding-api.open-meteo.com/v1/search',
                        {'name': name, 'language': 'zh', 'count': 3}).get('results') or []
        for item in matches:
            cand = (item.get('name') or '').strip()
            if cand and abs(float(item.get('latitude', 999)) - lat) <= 1.8 and abs(float(item.get('longitude', 999)) - lon) <= 1.8:
                return cand
    except Exception:
        pass
    return name


def _ip_lookup(address):
    cache_key = f'ip:{address}'
    cached = WEATHER.get(cache_key)
    if cached is not None:
        return cached
    record = None
    try:
        raw = fetch('https://ipwho.is/' + str(address),
                    {'lang': 'zh-CN', 'fields': 'success,city,region,latitude,longitude'})
        if isinstance(raw, dict) and raw.get('success'):
            record = {
                'city': (raw.get('city') or '').strip(),
                'region': (raw.get('region') or '').strip(),
                'latitude': float(raw['latitude']),
                'longitude': float(raw['longitude']),
            }
    except Exception:
        record = None
    if record is None:
        try:
            raw = fetch(f'https://get.geojs.io/v1/ip/geo/{address}.json', {})
            if isinstance(raw, dict) and raw.get('latitude') is not None and raw.get('longitude') is not None:
                record = {
                    'city': (raw.get('city') or '').strip(),
                    'region': (raw.get('region') or '').strip(),
                    'latitude': float(raw['latitude']),
                    'longitude': float(raw['longitude']),
                }
        except Exception:
            record = None
    if record is None:
        raise ValidationError('IP 定位暂不可用，请手动输入城市')
    lat = coordinate(record['latitude'], 90)
    lon = coordinate(record['longitude'], 180)
    raw_name = record['city'] or record['region']
    name = (_localize_city(raw_name, lat, lon) if raw_name else '') or 'IP 估计位置'
    resolved = (name[:60], lat, lon)
    WEATHER.set(cache_key, resolved, 1800)
    return resolved


def locate(data, remote):
    mode = data.get('mode')
    if mode == 'device':
        lat, lon = coordinate(data.get('lat'), 90), coordinate(data.get('lon'), 180)
        name = (reverse_geocode(lat, lon) if data.get('resolve') else None) or '当前位置'
        return name[:60], lat, lon
    if mode == 'ip':
        try:
            address = ip_address(remote)
            if not address.is_global or address.is_multicast:
                raise ValueError
        except ValueError:
            raise ValidationError('当前网络无法按 IP 定位，请手动选城市或使用设备定位')
        return _ip_lookup(address)
    if mode == 'city':
        query = data.get('city')
        if not isinstance(query, str) or not re.fullmatch(r"[\w .·'-]{2,45}", query.strip()):
            raise ValidationError('请填写城市名，如合肥、上海或 Paris')
        matches = fetch('https://geocoding-api.open-meteo.com/v1/search',
                        {'name': query.strip().removesuffix('市'), 'language': 'zh', 'count': 5}).get('results')
        if not matches:
            raise ValidationError('没找到这座城市，试试不带“市”的名称或拼音')
        record = matches[0]
        name = record['name']
        if record.get('admin1') and record['admin1'] != name:
            name += ' · ' + record['admin1']
        return name[:60], coordinate(record['latitude'], 90), coordinate(record['longitude'], 180)
    raise ValidationError('请选择定位方式')


def forecast(data, remote):
    if not SLOTS.acquire(blocking=False):
        raise ValidationError('天气查询较多，请稍后重试')
    try:
        name, lat, lon = locate(data, remote)
        key = f'forecast:{lat}:{lon}'
        result = WEATHER.get(key)
        if result is None:
            raw = fetch('https://api.open-meteo.com/v1/forecast', {
                'latitude': lat, 'longitude': lon, 'timezone': 'auto', 'forecast_days': 7,
                'current': 'temperature_2m,apparent_temperature,weather_code,wind_speed_10m,is_day',
                'hourly': 'temperature_2m,weather_code,precipitation_probability,is_day',
                'daily': 'weather_code,temperature_2m_max,temperature_2m_min,precipitation_probability_max,sunrise,sunset'})
            now, days = raw['current'], raw['daily']
            def number(value):
                if not math.isfinite(value):
                    raise ValueError
                return round(value, 1)
            # Compare the provider's local timestamps, including hours after midnight.
            hourly = raw.get('hourly') or {}
            upcoming = [i for i, stamp in enumerate(hourly.get('time', ())) if stamp > now['time']][:12]
            hours = [{'time': hourly['time'][i], 'temp': number(hourly['temperature_2m'][i]),
                      'daylight': bool(hourly['is_day'][i]), 'code': int(hourly['weather_code'][i]),
                      'rain': hourly['precipitation_probability'][i]} for i in upcoming
                     if hourly['temperature_2m'][i] is not None and hourly['weather_code'][i] is not None]
            daylight = bool(now.get('is_day', 1))
            sunrise = (days.get('sunrise') or [''])[0]
            sunset = (days.get('sunset') or [''])[0]
            period = time_period(now['time'], sunrise, sunset, daylight)
            result = {'hours': hours, 'daylight': daylight, 'period': period, 'sunrise': sunrise, 'sunset': sunset,
                      'timezone': raw['timezone'], 'asof': now['time'], 'temp': number(now['temperature_2m']),
                      'feels': number(now['apparent_temperature']), 'code': int(now['weather_code']),
                      'wind': number(now['wind_speed_10m']), 'days': [
                          {'date': days['time'][i], 'code': int(days['weather_code'][i]),
                           'high': number(days['temperature_2m_max'][i]), 'low': number(days['temperature_2m_min'][i]),
                           'rain': days['precipitation_probability_max'][i]} for i in range(min(7, len(days['time'])))]}
            if not result['days']:
                raise ValueError
            # A cached overnight forecast must not label yesterday as today.
            asof = datetime.fromisoformat(now['time'])
            left = 3600 - asof.minute * 60 - asof.second
            WEATHER.set(key, result, min(900, left))
        return {**result, 'location': name, 'source': data.get('mode', '')}
    except (OSError, ValueError, KeyError, IndexError, TypeError, AttributeError, OverflowError):
        raise ValidationError('天气服务暂时无法连接，请稍后重试或更换城市')
    finally:
        SLOTS.release()
