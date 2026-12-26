"""What Excel holds for a country that no regional setting states.

``country_row`` gives a country's row and ``own_names`` a locale's names where they follow no rule.
The data below the mark is written by ``capture/country_fit.py`` from
``tests/captures/countries.layout.tsv.gz``, its Windows twin and ``windows_locales.json.gz``
(CAPTURING.md section 2 item 169); do not edit it by hand. A country is a region on the Mac
(``DE``) and Windows' country code there; one whose languages differ has a row for each
(``41:de``).
"""

from __future__ import annotations

from functools import cache
from typing import NamedTuple


class Country(NamedTuple):
    """A country's row.

    Attributes:
        letters: Year, month, day, hour, minute and second.
        general_name: What ``General`` is called.
        slash: What the built-in ids 15 to 17 show for a short date's slash.
        spaced: Whether they set the month's name between spaces beside another separator.
        currency_pattern: The Mac's own, as the next; Windows states them.
        negative_currency_pattern: The Mac's own.
        list_separator: The Mac's, where the decimal separator is no comma: with one it is ``;``.
    """

    letters: str
    general_name: str
    slash: str
    spaced: bool
    currency_pattern: str
    negative_currency_pattern: str
    list_separator: str


_Kinds = dict[Country, str]
_Names = tuple[str, str, str, str]


@cache
def _table(platform: str) -> dict[str, dict[str, Country]]:
    out: dict[str, dict[str, Country]] = {}
    for row, countries in (_MAC if platform == "mac" else _WINDOWS).items():
        for item in countries.split():
            country, _, language = item.partition(":")
            out.setdefault(country, {})[language] = row
    return out


@cache
def _windows_codes() -> dict[str, str]:
    return {item[:2]: item[2:] for item in _WINDOWS_CODES.split()}


def country_row(platform: str, region: str, code: int | None = None) -> Country:
    """The row of a region's country; ``LookupError`` where it is not captured.

    ``code`` is Windows' country code, by default the one Windows gives the region.
    """
    language, _, territory = region.rpartition("-")
    country = territory
    if platform != "mac":
        country = _windows_codes().get(territory, "") if code is None else str(code)
    rows = _table(platform).get(country, {})
    row = rows.get("") or rows.get(language) or rows.get(language.partition("-")[0])
    if row is None:
        what = f"country code {code}" if code is not None else f"region {region!r}"
        msg = (
            "no captured format letters, General name or form of the built-in formats 15 to 17 "
            f"for {what} in Excel for {'Mac' if platform == 'mac' else 'Windows'}"
        )
        raise LookupError(msg)
    return row


def own_names(platform: str, region: str) -> _Names | None:
    """A locale's months, short months, days and short days where no rule gives them."""
    return (_MAC_NAMES if platform == "mac" else _WINDOWS_NAMES).get(region)


def mac_problem(region: str) -> str | None:
    """Why the settings of a Mac's locale are not known, or ``None``.

    A locale must be captured, but for English, which Excel shows alike in every country; some
    captured ones show other dates, names or symbols than macOS states.
    """
    if region in _MAC_UNMATCHED.split():
        return f"Excel for Mac shows {region} otherwise than macOS states it"
    if not region.startswith("en-") and region not in _MAC_CAPTURED.split():
        return f"what Excel for Mac shows for {region} is not captured"
    return None


def windows_half_days(region: str) -> tuple[str, str] | None:
    """The half days Excel for Windows shows in a region whatever the user's are, or ``None``.

    Ten locales have them; everywhere else the user's are shown (CAPTURING.md section 2 item 174).
    """
    return _WINDOWS_HALF_DAYS.get(region)


@cache
def english_half_days() -> frozenset[str]:
    """The locales whose half days Excel for Mac shows as AM and PM, whatever macOS calls them."""
    return frozenset(_MAC_ENGLISH_HALF_DAYS.split())


# fmt: off
# generated below
_MAC: _Kinds = {
    Country('ymdhms', 'General', '-', False, 'n $', '-n $', ';'): (
        'AD AM AZ BA BH BY CV CY:el EG ER GE GL HR IL:ar IQ IS JO KG KW LB LT LU:de LU:lb LV '
        'MD:ru MD:en ME MK OM PS QA SA SD SM SO SS TM UA US:ru US:de VN YE'
    ),
    Country('ymdhms', 'General', '-', False, 'n$', '(n$)', ';'): (
        'AE DZ:ar LY MA:ar TN:ar'
    ),
    Country('ymdhms', 'General', '-', False, '$ n', '($ n)', '\u061b'): (
        'AF:fa IR'
    ),
    Country('ymdhms', 'General', '-', False, '$n', '($n)', ';'): (
        'AF:ps BN CH:rm CY:tr DO ET GB:cy IE:ga IN:te IN:ml KP LK MY:ms PH:fil PK:ur UZ XK ZA'
    ),
    Country('ymdhms', 'General', '-', False, '$n', '-$n', ';'): (
        'AG BB BM BS BT BZ CR CU DM GD GQ GT GY HN ID KN KY LC MT:mt NI PA PR SV TC TT VC VG '
        'VI'
    ),
    Country('ymdhms', 'General', '-', False, '$n', '($n)', ','): (
        'AI AS AU BW CA:en CC CK CX FJ FK FM GB:en GG GH GI GM GU HK:zh HK:en IE:en IL:en IM '
        'IN:en IN:bn IN:ta IN:mr IN:gu IN:kn IO JE JM KE:en KI LR LS MH MO MP MS MT:en MW '
        'MY:en NA NF NG NR NU NZ:en PG PH:en PK:en PN PW SB SG SH SL SZ TH TK TO TV TZ UG '
        'US:en US:ko US:ja US:vi WS ZM ZW'
    ),
    Country('ymdhms', 'General', '-', False, 'n $', '(n $)', ';'): (
        'AL AO BF BG BI BJ BL CD CF CG CI CM DJ DZ:fr EE FO GA GF GN GP GW HT KM LU:fr LU:pt '
        'MA:fr MC MD:ro MF MG ML MQ MR MU MZ NC NE PF PM RE RO RS RW SC SI SK SN ST SY TD TG '
        'TL TN:fr US:fr VU WF YT'
    ),
    Country('ymdhms', 'General', '-', False, '$ n', '($ n)', ';'): (
        'AR AW BO BQ CW SR SX UY'
    ),
    Country('JMThms', 'Standard', '-', False, '$ n', '-$ n', ';'): (
        'AT:de'
    ),
    Country('JMThms', 'Standard', '-', False, '$ n', '$ -n', ';'): (
        'AT:en'
    ),
    Country('vkptms', 'Yleinen', '-', False, 'n $', '-n $', ';'): (
        'AX FI'
    ),
    Country('ymdhms', 'General', '-', False, 'n$', '(n$)', ','): (
        'BD KH'
    ),
    Country('ymdhms', 'General', '-', False, '$ n', '$ -n', ';'): (
        'BE:en PY'
    ),
    Country('jmdums', 'Standaard', '/', False, '$ n', '($ n)', ';'): (
        'BE:nl NL:nl'
    ),
    Country('amjhms', 'Standard', '-', False, 'n $', '(n $)', ';'): (
        'BE:fr CA:fr FR:fr'
    ),
    Country('JMThms', 'Standard', '-', True, 'n $', '-n $', ';'): (
        'BE:de DE'
    ),
    Country('amdhms', 'Geral', '/', False, '$ n', '-$ n', ';'): (
        'BR'
    ),
    Country('amjhms', 'Standard', '-', False, '$ n', '$ -n', ';'): (
        'CH:fr'
    ),
    Country('amghms', 'Standard', '-', False, '$ n', '$ -n', ';'): (
        'CH:it'
    ),
    Country('ymdhms', 'General', '-', False, '$ n', '$ -n', ','): (
        'CH:en'
    ),
    Country('JMThms', 'Standard', '-', True, '$ n', '$ -n', ';'): (
        'CH:de'
    ),
    Country('amdhms', 'Estandar', '/', False, 'n $', '(n $)', ';'): (
        'CH:pt PT'
    ),
    Country('ymdhms', 'General', '-', False, '$n', '$-n', ';'): (
        'CL EC LA VE'
    ),
    Country('ymdhms', 'G/\u901a\u7528\u683c\u5f0f', '-', False, '$n', '($n)', ','): (
        'CN TW US:zh-Hant'
    ),
    Country('ymdhms', 'General', '-', False, '$ n', '-$ n', ';'): (
        'CO KE:sw LI MM MN PE US:pt'
    ),
    Country('rmdhms', 'V\u0161eobecn\xfd', '-', False, 'n $', '-n $', ';'): (
        'CZ'
    ),
    Country('\xe5mdtms', 'Standard', '/', False, 'n $', '-n $', ';'): (
        'DK'
    ),
    Country('amdhms', 'Est\xe1ndar', '-', False, 'n $', '-n $', ';'): (
        'EA ES:es ES:en ES:ast ES:oc IC'
    ),
    Country('amdhms', 'Est\xe1ndar', '-', False, 'n $', '(n $)', ';'): (
        'ES:ca ES:gl ES:eu'
    ),
    Country('amjhms', 'Standard', '-', False, '$n', '-$n', ';'): (
        'FR:en FR:ca'
    ),
    Country('\u03b5\u03bc\u03b7\u03c9\u03bb\u03b4', '\u0393\u03b5\u03bd\u03b9\u03ba\u03cc\u03c2 \u03c4\u03cd\u03c0\u03bf\u03c2', '-', False, 'n $', '-n $', ';'): (
        'GR'
    ),
    Country('ymdhms', 'G/\u901a\u7528\u683c\u5f0f', '-', False, '', '', ','): (
        'HK:zh-Hans MY:zh-Hans US:zh-Hans'
    ),
    Country('\xe9hn\xf3pm', 'Norm\xe1l', '-', False, 'n $', '-n $', ';'): (
        'HU'
    ),
    Country('ymdhms', 'General', '-', False, 'n$', '-n$', ','): (
        'IL:he'
    ),
    Country('ymdhms', 'General', '-', False, '$n', '-$n', ','): (
        'IN:hi US:es'
    ),
    Country('ymdhms', 'General', '-', False, '$ n', '-$ n', ','): (
        'IN:pa MV NZ:mi'
    ),
    Country('amghms', 'Standard', '-', False, 'n $', '-n $', ';'): (
        'IT VA'
    ),
    Country('ymdhms', 'G/\u6a19\u6e96', '-', False, '$n', '$-n', ','): (
        'JP:ja'
    ),
    Country('ymdhms', 'G/\u6a19\u6e96', '-', False, '$n', '($n)', ','): (
        'JP:en'
    ),
    Country('ymdhms', 'G/\ud45c\uc900', '-', False, '$n', '($n)', ','): (
        'KR'
    ),
    Country('\u0413\u041c\u0414\u0447\u043c\u0441', '\u041e\u0441\u043d\u043e\u0432\u043d\u043e\u0439', '-', False, 'n $', '-n $', ';'): (
        'KZ RU'
    ),
    Country('amdhms', 'Est\xe1ndar', '-', False, '$n', '-$n', ','): (
        'MX:es'
    ),
    Country('amdhms', 'Est\xe1ndar', '-', False, '$n', '($n)', ','): (
        'MX:en'
    ),
    Country('jmdums', 'Standaard', '/', False, '$ n', '$ -n', ';'): (
        'NL:en'
    ),
    Country('\xe5mdtms', 'Standard', '-', False, '$ n', '($ n)', ';'): (
        'NO SJ'
    ),
    Country('ymdhms', 'General', '-', False, '', '', ','): (
        'NP'
    ),
    Country('rmdgms', 'Standardowy', '-', False, 'n $', '(n $)', ';'): (
        'PL'
    ),
    Country('\xc5MDtms', 'Standard', '/', False, 'n $', '-n $', ';'): (
        'SE'
    ),
    Country('ymdhms', 'General', '-', False, '', '', ''): (
        'TJ'
    ),
    Country('yagsdn', 'Genel', '-', False, '$n', '-$n', ';'): (
        'TR'
    ),
}
_MAC_NAMES: dict[str, _Names] = {
    'ast-ES': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'az-AZ': (
        'yanvar|fevral|mart|aprel|may|iyun|iyul|avqust|sentyabr|oktyabr|noyabr|dekabr',
        'yan|fev|mar|apr|may|iyn|iyl|avq|sen|okt|noy|dek',
        'bazar|bazar ert\u0259si|\xe7\u0259r\u015f\u0259nb\u0259 ax\u015fam\u0131|\xe7\u0259r\u015f\u0259nb\u0259|c\xfcm\u0259 ax\u015fam\u0131|c\xfcm\u0259|\u015f\u0259nb\u0259',
        'B|B.E|\xc7.A|\xc7|C.A|C|\u015e',
    ),
    'ca-AD': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'ca-FR': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'el-CY': (
        '\u0399\u03b1\u03bd\u03bf\u03c5\u03b1\u03c1\u03af\u03bf\u03c5|\u03a6\u03b5\u03b2\u03c1\u03bf\u03c5\u03b1\u03c1\u03af\u03bf\u03c5|\u039c\u03b1\u03c1\u03c4\u03af\u03bf\u03c5|\u0391\u03c0\u03c1\u03b9\u03bb\u03af\u03bf\u03c5|\u039c\u03b1\u0390\u03bf\u03c5|\u0399\u03bf\u03c5\u03bd\u03af\u03bf\u03c5|\u0399\u03bf\u03c5\u03bb\u03af\u03bf\u03c5|\u0391\u03c5\u03b3\u03bf\u03cd\u03c3\u03c4\u03bf\u03c5|\u03a3\u03b5\u03c0\u03c4\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5|\u039f\u03ba\u03c4\u03c9\u03b2\u03c1\u03af\u03bf\u03c5|\u039d\u03bf\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5|\u0394\u03b5\u03ba\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5',
        '\u0399\u03b1\u03bd|\u03a6\u03b5\u03b2|\u039c\u03ac\u03c1|\u0391\u03c0\u03c1|\u039c\u03ac\u03b9|\u0399\u03bf\u03cd\u03bd|\u0399\u03bf\u03cd\u03bb|\u0391\u03cd\u03b3|\u03a3\u03b5\u03c0|\u039f\u03ba\u03c4|\u039d\u03bf\u03ad|\u0394\u03b5\u03ba',
        '\u039a\u03c5\u03c1\u03b9\u03b1\u03ba\u03ae|\u0394\u03b5\u03c5\u03c4\u03ad\u03c1\u03b1|\u03a4\u03c1\u03af\u03c4\u03b7|\u03a4\u03b5\u03c4\u03ac\u03c1\u03c4\u03b7|\u03a0\u03ad\u03bc\u03c0\u03c4\u03b7|\u03a0\u03b1\u03c1\u03b1\u03c3\u03ba\u03b5\u03c5\u03ae|\u03a3\u03ac\u03b2\u03b2\u03b1\u03c4\u03bf',
        '\u039a\u03c5\u03c1|\u0394\u03b5\u03c5|\u03a4\u03c1\u03af|\u03a4\u03b5\u03c4|\u03a0\u03ad\u03bc|\u03a0\u03b1\u03c1|\u03a3\u03ac\u03b2',
    ),
    'el-GR': (
        '\u0399\u03b1\u03bd\u03bf\u03c5\u03b1\u03c1\u03af\u03bf\u03c5|\u03a6\u03b5\u03b2\u03c1\u03bf\u03c5\u03b1\u03c1\u03af\u03bf\u03c5|\u039c\u03b1\u03c1\u03c4\u03af\u03bf\u03c5|\u0391\u03c0\u03c1\u03b9\u03bb\u03af\u03bf\u03c5|\u039c\u03b1\u0390\u03bf\u03c5|\u0399\u03bf\u03c5\u03bd\u03af\u03bf\u03c5|\u0399\u03bf\u03c5\u03bb\u03af\u03bf\u03c5|\u0391\u03c5\u03b3\u03bf\u03cd\u03c3\u03c4\u03bf\u03c5|\u03a3\u03b5\u03c0\u03c4\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5|\u039f\u03ba\u03c4\u03c9\u03b2\u03c1\u03af\u03bf\u03c5|\u039d\u03bf\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5|\u0394\u03b5\u03ba\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5',
        '\u0399\u03b1\u03bd|\u03a6\u03b5\u03b2|\u039c\u03ac\u03c1|\u0391\u03c0\u03c1|\u039c\u03ac\u03b9|\u0399\u03bf\u03cd\u03bd|\u0399\u03bf\u03cd\u03bb|\u0391\u03cd\u03b3|\u03a3\u03b5\u03c0|\u039f\u03ba\u03c4|\u039d\u03bf\u03ad|\u0394\u03b5\u03ba',
        '\u039a\u03c5\u03c1\u03b9\u03b1\u03ba\u03ae|\u0394\u03b5\u03c5\u03c4\u03ad\u03c1\u03b1|\u03a4\u03c1\u03af\u03c4\u03b7|\u03a4\u03b5\u03c4\u03ac\u03c1\u03c4\u03b7|\u03a0\u03ad\u03bc\u03c0\u03c4\u03b7|\u03a0\u03b1\u03c1\u03b1\u03c3\u03ba\u03b5\u03c5\u03ae|\u03a3\u03ac\u03b2\u03b2\u03b1\u03c4\u03bf',
        '\u039a\u03c5\u03c1|\u0394\u03b5\u03c5|\u03a4\u03c1\u03af|\u03a4\u03b5\u03c4|\u03a0\u03ad\u03bc|\u03a0\u03b1\u03c1|\u03a3\u03ac\u03b2',
    ),
    'ja-JP': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'ja-US': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'ko-KP': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'ko-KR': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'ko-US': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'lo-LA': (
        '\u0ea1\u0eb1\u0e87\u0e81\u0ead\u0e99|\u0e81\u0eb8\u0ea1\u0e9e\u0eb2|\u0ea1\u0eb5\u0e99\u0eb2|\u0ec0\u0ea1\u0eaa\u0eb2|\u0e9e\u0eb6\u0e94\u0eaa\u0eb0\u0e9e\u0eb2|\u0ea1\u0eb4\u0e96\u0eb8\u0e99\u0eb2|\u0e81\u0ecd\u0ea5\u0eb0\u0e81\u0ebb\u0e94|\u0eaa\u0eb4\u0e87\u0eab\u0eb2|\u0e81\u0eb1\u0e99\u0e8d\u0eb2|\u0e95\u0eb8\u0ea5\u0eb2|\u0e9e\u0eb0\u0e88\u0eb4\u0e81|\u0e97\u0eb1\u0e99\u0ea7\u0eb2',
        '\u0ea1.\u0e81|\u0e81.\u0e9e|\u0ea1.\u0e99|\u0ea1.\u0eaa|\u0e9e.\u0e9e|\u0ea1\u0eb4.\u0e96|\u0e81.\u0ea5|\u0eaa.\u0eab|\u0e81.\u0e8d|\u0e95.\u0ea5|\u0e9e.\u0e88|\u0e97.\u0ea7',
        '\u0ea7\u0eb1\u0e99\u0ead\u0eb2\u0e97\u0eb4\u0e94|\u0ea7\u0eb1\u0e99\u0e88\u0eb1\u0e99|\u0ea7\u0eb1\u0e99\u0ead\u0eb1\u0e87\u0e84\u0eb2\u0e99|\u0ea7\u0eb1\u0e99\u0e9e\u0eb8\u0e94|\u0ea7\u0eb1\u0e99\u0e9e\u0eb0\u0eab\u0eb1\u0e94|\u0ea7\u0eb1\u0e99\u0eaa\u0eb8\u0e81|\u0ea7\u0eb1\u0e99\u0ec0\u0eaa\u0ebb\u0eb2',
        '\u0ead\u0eb2\u0e97\u0eb4\u0e94|\u0e88\u0eb1\u0e99|\u0ead\u0eb1\u0e87\u0e84\u0eb2\u0e99|\u0e9e\u0eb8\u0e94|\u0e9e\u0eb0\u0eab\u0eb1\u0e94|\u0eaa\u0eb8\u0e81|\u0ec0\u0eaa\u0ebb\u0eb2',
    ),
    'mn-MN': (
        '\u041d\u044d\u0433\u0434\u04af\u0433\u044d\u044d\u0440 \u0441\u0430\u0440|\u0425\u043e\u0451\u0440\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0413\u0443\u0440\u0430\u0432\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0414\u04e9\u0440\u04e9\u0432\u0434\u04af\u0433\u044d\u044d\u0440 \u0441\u0430\u0440|\u0422\u0430\u0432\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0417\u0443\u0440\u0433\u0430\u0430\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0414\u043e\u043b\u043e\u043e\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u041d\u0430\u0439\u043c\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0415\u0441\u0434\u04af\u0433\u044d\u044d\u0440 \u0441\u0430\u0440|\u0410\u0440\u0430\u0432\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0410\u0440\u0432\u0430\u043d \u043d\u044d\u0433\u0434\u04af\u0433\u044d\u044d\u0440 \u0441\u0430\u0440|\u0410\u0440\u0432\u0430\u043d \u0445\u043e\u0451\u0440\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430',
        '1-\u0440 \u0441\u0430\u0440|2-\u0440 \u0441\u0430\u0440|3-\u0440 \u0441\u0430\u0440|4-\u0440 \u0441\u0430\u0440|5-\u0440 \u0441\u0430\u0440|6-\u0440 \u0441\u0430\u0440|7-\u0440 \u0441\u0430\u0440|8-\u0440 \u0441\u0430\u0440|9-\u0440 \u0441\u0430\u0440|10-\u0440 \u0441\u0430\u0440|11-\u0440 \u0441\u0430\u0440|12-\u0440 \u0441\u0430\u0440',
        '\u041d\u044f\u043c|\u0414\u0430\u0432\u0430\u0430|\u041c\u044f\u0433\u043c\u0430\u0440|\u041b\u0445\u0430\u0433\u0432\u0430|\u041f\u04af\u0440\u044d\u0432|\u0411\u0430\u0430\u0441\u0430\u043d|\u0411\u044f\u043c\u0431\u0430',
        '\u041d\u044f|\u0414\u0430|\u041c\u044f|\u041b\u0445|\u041f\u04af|\u0411\u0430|\u0411\u044f',
    ),
    'oc-ES': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'sq-MK': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'sq-XK': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'sr-ME': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'sw-TZ': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'tg-TJ': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'vi-US': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'zh-CN': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'zh-HK': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'zh-Hans-HK': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'zh-Hans-MY': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'zh-Hans-US': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'zh-Hant-TW': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'zh-Hant-US': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'zh-MO': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'zh-SG': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
    'zh-TW': (
        'January|February|March|April|May|June|July|August|September|October|November|December',
        'Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec',
        'Sunday|Monday|Tuesday|Wednesday|Thursday|Friday|Saturday',
        'Sun|Mon|Tue|Wed|Thu|Fri|Sat',
    ),
}
_MAC_ENGLISH_HALF_DAYS = (
    'ca-AD ca-FR ja-JP ko-KR sq-MK sq-XK sr-ME vi-US zh-CN zh-Hans-HK zh-Hans-MY '
    'zh-Hans-US zh-Hant-TW zh-Hant-US zh-TW'
)
_MAC_CAPTURED = (
    'af-ZA am-ET ar-AE ar-BH ar-DZ ar-EG ar-ER ar-IL ar-IQ ar-JO ar-KW ar-LB ar-LY ar-MA '
    'ar-OM ar-PS ar-QA ar-SA ar-SD ar-SO ar-SS ar-TN ar-YE ast-ES az-AZ be-BY bg-BG bn-BD '
    'bn-IN bs-BA ca-AD ca-ES ca-FR cs-CZ cy-GB da-DK da-GL de-AT de-BE de-CH de-DE de-IT '
    'de-LI de-LU de-US dz-BT el-CY el-GR es-AG es-AR es-BB es-BM es-BO es-BQ es-BS es-BZ '
    'es-CL es-CO es-CR es-CU es-CW es-DM es-DO es-EA es-EC es-ES es-GD es-GQ es-GT es-GY '
    'es-HN es-HT es-IC es-KN es-KY es-LC es-MX es-NI es-PA es-PE es-PR es-PY es-SV es-TC '
    'es-TT es-US es-UY es-VC es-VE es-VG es-VI et-EE eu-ES fa-AF fa-IR fi-FI fil-PH fo-FO '
    'fr-BE fr-BF fr-BI fr-BJ fr-BL fr-CA fr-CD fr-CF fr-CG fr-CH fr-CI fr-CM fr-DJ fr-DZ '
    'fr-FR fr-GA fr-GF fr-GN fr-GP fr-HT fr-KM fr-LU fr-MA fr-MC fr-MF fr-MG fr-ML fr-MQ '
    'fr-MR fr-MU fr-NC fr-NE fr-PF fr-PM fr-RE fr-RW fr-SC fr-SN fr-SY fr-TD fr-TG fr-TN '
    'fr-US fr-VU fr-WF fr-YT ga-IE gl-ES gu-IN he-IL hi-IN hr-BA hr-HR hu-HU hy-AM id-ID '
    'is-IS it-CH it-IT it-SM it-VA ja-JP ja-US ka-GE kk-KZ km-KH kn-IN ko-KP ko-KR ko-US '
    'ky-KG lb-LU lo-LA lt-LT lv-LV mi-NZ mk-MK ml-IN mn-MN mr-IN ms-BN ms-MY mt-MT my-MM '
    'nb-NO nb-SJ ne-NP nl-AW nl-BE nl-NL nl-SR nl-SX nn-NO oc-ES pa-IN pl-PL ps-AF pt-AO '
    'pt-BR pt-CH pt-CV pt-GW pt-LU pt-MZ pt-PT pt-ST pt-TL pt-US rm-CH ro-MD ro-RO ru-BY '
    'ru-KG ru-KZ ru-MD ru-RU ru-UA ru-US si-LK sk-SK sl-SI sq-AL sq-MK sq-XK sr-Latn-RS '
    'sr-ME sr-RS sv-AX sv-FI sv-SE sw-KE sw-TZ ta-IN ta-LK te-IN tg-TJ th-TH tk-TM tr-CY '
    'tr-TR uk-UA ur-PK uz-UZ vi-US vi-VN zh-CN zh-HK zh-Hans-HK zh-Hans-MY zh-Hans-US '
    'zh-Hant-TW zh-Hant-US zh-MO zh-SG zh-TW'
)
_MAC_UNMATCHED = (
    'ast-ES ca-AD ca-FR dz-BT ja-JP ne-NP oc-ES sq-MK tg-TJ vi-VN zh-Hans-HK zh-Hans-MY '
    'zh-Hans-US zh-Hant-TW zh-Hant-US zh-TW'
)
_WINDOWS: _Kinds = {
    Country('ymdhms', 'General', '-', False, '', '', ''): (
        '1:en 1:es 20 211 212 213 216 218 220 221 222 223 224 225 226 227 228 229 230 231 232 '
        '233 234 235 236 237 238 239 240 241 242 243 244 245 246 248 249 250 251 252 253 254 '
        '255 256 257 258 260 261 262 263 264 265 266 267 268 269 27 290 291 297 298 299 32:en '
        '350 352 353 354 355 356 357 359 370 371 372 373 374 375 376 377 378 380 381 382 385 '
        '386 387 389 40 41:en 41:rm 421 423 44 500 501 502 503 504 505 506 507 508 51 53 54 '
        '56 57 58 590 591 593 594 595 596 597 598 60 61 62 63 64 65 66 670 672 673 674 675 '
        '676 677 678 679 680 681 682 683 685 686 687 688 689 690 691 692 84 850 852 853 855 '
        '856 880 91 92 94 95 960 961 962 963 964 965 967 968 971 972 973 974 975 976 977 993 '
        '994 995 996 998'
    ),
    Country('amjhms', 'Standard', '-', False, '', '', ''): (
        '1:fr 32:fr 33 41:fr'
    ),
    Country('\u03b5\u03bc\u03b7\u03c9\u03bb\u03b4', '\u0393\u03b5\u03bd\u03b9\u03ba\u03cc\u03c2 \u03c4\u03cd\u03c0\u03bf\u03c2', '-', False, '', '', ''): (
        '30'
    ),
    Country('jmdums', 'Standaard', '/', False, '', '', ''): (
        '31 32:nl'
    ),
    Country('JMThms', 'Standard', '-', True, '', '', ''): (
        '32:de 41:de 49'
    ),
    Country('amdhms', 'Est\xe1ndar', '-', False, '', '', ''): (
        '34 52'
    ),
    Country('amdhms', 'Estandar', '/', False, '', '', ''): (
        '351'
    ),
    Country('vkptms', 'Yleinen', '-', False, '', '', ''): (
        '358'
    ),
    Country('\xe9hn\xf3pm', 'Norm\xe1l', '-', False, '', '', ''): (
        '36'
    ),
    Country('amghms', 'Standard', '-', False, '', '', ''): (
        '39 41:it'
    ),
    Country('rmdhms', 'V\u0161eobecn\xfd', '-', False, '', '', ''): (
        '420'
    ),
    Country('JMThms', 'Standard', '-', False, '', '', ''): (
        '43'
    ),
    Country('\xe5mdtms', 'Standard', '/', False, '', '', ''): (
        '45'
    ),
    Country('\xc5MDtms', 'Standard', '/', False, '', '', ''): (
        '46'
    ),
    Country('\xe5mdtms', 'Standard', '-', False, '', '', ''): (
        '47'
    ),
    Country('rmdgms', 'Standardowy', '-', False, '', '', ''): (
        '48'
    ),
    Country('amdhms', 'Geral', '/', False, '', '', ''): (
        '55'
    ),
    Country('\u0413\u041c\u0414\u0447\u043c\u0441', '\u041e\u0441\u043d\u043e\u0432\u043d\u043e\u0439', '-', False, '', '', ''): (
        '7'
    ),
    Country('ymdhms', 'G/\u6a19\u6e96', '-', False, '', '', ''): (
        '81'
    ),
    Country('ymdhms', 'G/\ud45c\uc900', '-', False, '', '', ''): (
        '82'
    ),
    Country('ymdhms', 'G/\u901a\u7528\u683c\u5f0f', '-', False, '', '', ''): (
        '86 886'
    ),
    Country('yagsdn', 'Genel', '-', False, '', '', ''): (
        '90'
    ),
}
_WINDOWS_NAMES: dict[str, _Names] = {
    'dz-BT': (
        '\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f51\u0f44\u0f54\u0f0b|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f42\u0f49\u0f72\u0f66\u0f0b\u0f54\u0f0b|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f42\u0f66\u0f74\u0f58\u0f0b\u0f54\u0f0b|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f56\u0f5e\u0f72\u0f0b\u0f54|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f63\u0f94\u0f0b\u0f54\u0f0b|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f51\u0fb2\u0f74\u0f42\u0f0b\u0f54|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f56\u0f51\u0f74\u0f53\u0f0b\u0f54\u0f0b|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f56\u0f62\u0f92\u0fb1\u0f51\u0f0b\u0f54\u0f0b|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f51\u0f42\u0f74\u0f0b\u0f54\u0f0b|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f56\u0f45\u0f74\u0f0b\u0f54\u0f0d|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f56\u0f45\u0f74\u0f0b\u0f42\u0f45\u0f72\u0f42\u0f0b\u0f54\u0f0b|\u0f66\u0fa4\u0fb1\u0f72\u0f0b\u0f5f\u0fb3\u0f0b\u0f56\u0f45\u0f74\u0f0b\u0f42\u0f49\u0f72\u0f66\u0f0b\u0f54\u0f0b',
        '\u0f5f\u0fb3\u0f0b\u0f21|\u0f5f\u0fb3\u0f0b\u0f22|\u0f5f\u0fb3\u0f0b\u0f23|\u0f5f\u0fb3\u0f0b\u0f24|\u0f5f\u0fb3\u0f0b\u0f25|\u0f5f\u0fb3\u0f0b\u0f26|\u0f5f\u0fb3\u0f0b\u0f27|\u0f5f\u0fb3\u0f0b\u0f28|\u0f5f\u0fb3\u0f0b\u0f29|\u0f5f\u0fb3\u0f0b\u0f21\u0f20|\u0f5f\u0fb3\u0f0b\u0f21\u0f21|\u0f5f\u0fb3\u0f0b\u0f21\u0f22',
        '\u0f42\u0f5f\u0f60\u0f0b\u0f5f\u0fb3\u0f0b\u0f56\u0f0b|\u0f42\u0f5f\u0f60\u0f0b\u0f58\u0f72\u0f42\u0f0b\u0f51\u0f58\u0f62\u0f0b|\u0f42\u0f5f\u0f60\u0f0b\u0f63\u0fb7\u0f42\u0f0b\u0f54\u0f0b|\u0f42\u0f5f\u0f60\u0f0b\u0f55\u0f74\u0f62\u0f0b\u0f56\u0f74\u0f0b|\u0f42\u0f5f\u0f60\u0f0b\u0f54\u0f0b\u0f66\u0f44\u0f66\u0f0b|\u0f42\u0f5f\u0f60\u0f0b\u0f66\u0fa4\u0f7a\u0f53\u0f0b\u0f54\u0f0b|\u0f42\u0f5f\u0f60\u0f0b\u0f49\u0f72\u0f0b\u0f58\u0f0b',
        '\u0f5f\u0fb3\u0f0b|\u0f58\u0f72\u0f62\u0f0b|\u0f63\u0fb7\u0f42\u0f0b|\u0f55\u0f74\u0f62\u0f0b|\u0f66\u0f44\u0f66\u0f0b|\u0f66\u0fa4\u0f7a\u0f53\u0f0b|\u0f49\u0f72\u0f0b',
    ),
    'el-CY': (
        '\u0399\u03b1\u03bd\u03bf\u03c5\u03b1\u03c1\u03af\u03bf\u03c5|\u03a6\u03b5\u03b2\u03c1\u03bf\u03c5\u03b1\u03c1\u03af\u03bf\u03c5|\u039c\u03b1\u03c1\u03c4\u03af\u03bf\u03c5|\u0391\u03c0\u03c1\u03b9\u03bb\u03af\u03bf\u03c5|\u039c\u03b1\u0390\u03bf\u03c5|\u0399\u03bf\u03c5\u03bd\u03af\u03bf\u03c5|\u0399\u03bf\u03c5\u03bb\u03af\u03bf\u03c5|\u0391\u03c5\u03b3\u03bf\u03cd\u03c3\u03c4\u03bf\u03c5|\u03a3\u03b5\u03c0\u03c4\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5|\u039f\u03ba\u03c4\u03c9\u03b2\u03c1\u03af\u03bf\u03c5|\u039d\u03bf\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5|\u0394\u03b5\u03ba\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5',
        '\u0399\u03b1\u03bd|\u03a6\u03b5\u03b2|\u039c\u03ac\u03c1|\u0391\u03c0\u03c1|\u039c\u03ac\u03b9|\u0399\u03bf\u03cd\u03bd|\u0399\u03bf\u03cd\u03bb|\u0391\u03cd\u03b3|\u03a3\u03b5\u03c0|\u039f\u03ba\u03c4|\u039d\u03bf\u03ad|\u0394\u03b5\u03ba',
        '\u039a\u03c5\u03c1\u03b9\u03b1\u03ba\u03ae|\u0394\u03b5\u03c5\u03c4\u03ad\u03c1\u03b1|\u03a4\u03c1\u03af\u03c4\u03b7|\u03a4\u03b5\u03c4\u03ac\u03c1\u03c4\u03b7|\u03a0\u03ad\u03bc\u03c0\u03c4\u03b7|\u03a0\u03b1\u03c1\u03b1\u03c3\u03ba\u03b5\u03c5\u03ae|\u03a3\u03ac\u03b2\u03b2\u03b1\u03c4\u03bf',
        '\u039a\u03c5\u03c1|\u0394\u03b5\u03c5|\u03a4\u03c1\u03af|\u03a4\u03b5\u03c4|\u03a0\u03ad\u03bc|\u03a0\u03b1\u03c1|\u03a3\u03ac\u03b2',
    ),
    'el-GR': (
        '\u0399\u03b1\u03bd\u03bf\u03c5\u03b1\u03c1\u03af\u03bf\u03c5|\u03a6\u03b5\u03b2\u03c1\u03bf\u03c5\u03b1\u03c1\u03af\u03bf\u03c5|\u039c\u03b1\u03c1\u03c4\u03af\u03bf\u03c5|\u0391\u03c0\u03c1\u03b9\u03bb\u03af\u03bf\u03c5|\u039c\u03b1\u0390\u03bf\u03c5|\u0399\u03bf\u03c5\u03bd\u03af\u03bf\u03c5|\u0399\u03bf\u03c5\u03bb\u03af\u03bf\u03c5|\u0391\u03c5\u03b3\u03bf\u03cd\u03c3\u03c4\u03bf\u03c5|\u03a3\u03b5\u03c0\u03c4\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5|\u039f\u03ba\u03c4\u03c9\u03b2\u03c1\u03af\u03bf\u03c5|\u039d\u03bf\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5|\u0394\u03b5\u03ba\u03b5\u03bc\u03b2\u03c1\u03af\u03bf\u03c5',
        '\u0399\u03b1\u03bd|\u03a6\u03b5\u03b2|\u039c\u03b1\u03c1|\u0391\u03c0\u03c1|\u039c\u03b1\u03ca|\u0399\u03bf\u03c5\u03bd|\u0399\u03bf\u03c5\u03bb|\u0391\u03c5\u03b3|\u03a3\u03b5\u03c0|\u039f\u03ba\u03c4|\u039d\u03bf\u03b5|\u0394\u03b5\u03ba',
        '\u039a\u03c5\u03c1\u03b9\u03b1\u03ba\u03ae|\u0394\u03b5\u03c5\u03c4\u03ad\u03c1\u03b1|\u03a4\u03c1\u03af\u03c4\u03b7|\u03a4\u03b5\u03c4\u03ac\u03c1\u03c4\u03b7|\u03a0\u03ad\u03bc\u03c0\u03c4\u03b7|\u03a0\u03b1\u03c1\u03b1\u03c3\u03ba\u03b5\u03c5\u03ae|\u03a3\u03ac\u03b2\u03b2\u03b1\u03c4\u03bf',
        '\u039a\u03c5\u03c1|\u0394\u03b5\u03c5|\u03a4\u03c1\u03b9|\u03a4\u03b5\u03c4|\u03a0\u03b5\u03bc|\u03a0\u03b1\u03c1|\u03a3\u03b1\u03b2',
    ),
    'es-UY': (
        'Enero|Febrero|Marzo|Abril|Mayo|Junio|Julio|Agosto|Setiembre|Octubre|Noviembre|Diciembre',
        'Ene|Feb|Mar|Abr|May|Jun|Jul|Ago|set|Oct|Nov|Dic',
        'domingo|lunes|martes|mi\xe9rcoles|jueves|viernes|s\xe1bado',
        'dom|lun|mar|mi\xe9|jue|vie|s\xe1b',
    ),
    'hi-IN': (
        '\u091c\u0928\u0935\u0930\u0940|\u092b\u0930\u0935\u0930\u0940|\u092e\u093e\u0930\u094d\u091a|\u0905\u092a\u094d\u0930\u0948\u0932|\u092e\u0908|\u091c\u0942\u0928|\u091c\u0941\u0932\u093e\u0908|\u0905\u0917\u0938\u094d\u0924|\u0938\u093f\u0924\u092e\u094d\u092c\u0930|\u0905\u0915\u094d\u0924\u0942\u092c\u0930|\u0928\u0935\u092e\u094d\u092c\u0930|\u0926\u093f\u0938\u092e\u094d\u092c\u0930',
        '\u091c\u0928\u0935\u0930\u0940|\u092b\u0930\u0935\u0930\u0940|\u092e\u093e\u0930\u094d\u091a|\u0905\u092a\u094d\u0930\u0948\u0932|\u092e\u0908|\u091c\u0942\u0928|\u091c\u0941\u0932\u093e\u0908|\u0905\u0917\u0938\u094d\u0924|\u0938\u093f\u0924\u092e\u094d\u092c\u0930|\u0905\u0915\u094d\u0924\u0942\u092c\u0930|\u0928\u0935\u092e\u094d\u092c\u0930|\u0926\u093f\u0938\u092e\u094d\u092c\u0930',
        '\u0930\u0935\u093f\u0935\u093e\u0930|\u0938\u094b\u092e\u0935\u093e\u0930|\u092e\u0902\u0917\u0932\u0935\u093e\u0930|\u092c\u0941\u0927\u0935\u093e\u0930|\u0917\u0941\u0930\u0941\u0935\u093e\u0930|\u0936\u0941\u0915\u094d\u0930\u0935\u093e\u0930|\u0936\u0928\u093f\u0935\u093e\u0930',
        '\u0930\u0935\u093f.|\u0938\u094b\u092e.|\u092e\u0902\u0917\u0932.|\u092c\u0941\u0927.|\u0917\u0941\u0930\u0941.|\u0936\u0941\u0915\u094d\u0930.|\u0936\u0928\u093f.',
    ),
    'mn-MN': (
        '\u041d\u044d\u0433\u0434\u04af\u0433\u044d\u044d\u0440 \u0441\u0430\u0440|\u0425\u043e\u0451\u0440\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0413\u0443\u0440\u0430\u0432\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0414\u04e9\u0440\u04e9\u0432\u0434\u04af\u0433\u044d\u044d\u0440 \u0441\u0430\u0440|\u0422\u0430\u0432\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0417\u0443\u0440\u0433\u0430\u0430\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0414\u043e\u043b\u043e\u043e\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u041d\u0430\u0439\u043c\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0415\u0441\u0434\u04af\u0433\u044d\u044d\u0440 \u0441\u0430\u0440|\u0410\u0440\u0430\u0432\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430\u0440|\u0410\u0440\u0432\u0430\u043d \u043d\u044d\u0433\u0434\u04af\u0433\u044d\u044d\u0440 \u0441\u0430\u0440|\u0410\u0440\u0432\u0430\u043d \u0445\u043e\u0451\u0440\u0434\u0443\u0433\u0430\u0430\u0440 \u0441\u0430',
        '1-\u0440 \u0441\u0430\u0440|2-\u0440 \u0441\u0430\u0440|3-\u0440 \u0441\u0430\u0440|4-\u0440 \u0441\u0430\u0440|5-\u0440 \u0441\u0430\u0440|6-\u0440 \u0441\u0430\u0440|7-\u0440 \u0441\u0430\u0440|8-\u0440 \u0441\u0430\u0440|9-\u0440 \u0441\u0430\u0440|10-\u0440 \u0441\u0430\u0440|11-\u0440 \u0441\u0430\u0440|12-\u0440 \u0441\u0430\u0440',
        '\u043d\u044f\u043c|\u0434\u0430\u0432\u0430\u0430|\u043c\u044f\u0433\u043c\u0430\u0440|\u043b\u0445\u0430\u0433\u0432\u0430|\u043f\u04af\u0440\u044d\u0432|\u0431\u0430\u0430\u0441\u0430\u043d|\u0431\u044f\u043c\u0431\u0430',
        '\u041d\u044f|\u0414\u0430|\u041c\u044f|\u041b\u0445\u0430|\u041f\u04af|\u0411\u0430|\u0411\u044f',
    ),
    'ro-MD': (
        'ianuarie|februarie|martie|aprilie|mai|iunie|iulie|august|septembrie|octombrie|noiembrie|decembrie',
        'ian|feb|mar|apr|mai|iun|iul|aug|sept|oct|nov|dec',
        'duminic\u0103|luni|mar\u021bi|miercuri|joi|vineri|s\xe2mb\u0103t\u0103',
        'Du|Lu|Mar|Mie|Jo|Vi|S\xe2',
    ),
    'th-TH': (
        '\u0e21\u0e01\u0e23\u0e32\u0e04\u0e21|\u0e01\u0e38\u0e21\u0e20\u0e32\u0e1e\u0e31\u0e19\u0e18\u0e4c|\u0e21\u0e35\u0e19\u0e32\u0e04\u0e21|\u0e40\u0e21\u0e29\u0e32\u0e22\u0e19|\u0e1e\u0e24\u0e29\u0e20\u0e32\u0e04\u0e21|\u0e21\u0e34\u0e16\u0e38\u0e19\u0e32\u0e22\u0e19|\u0e01\u0e23\u0e01\u0e0e\u0e32\u0e04\u0e21|\u0e2a\u0e34\u0e07\u0e2b\u0e32\u0e04\u0e21|\u0e01\u0e31\u0e19\u0e22\u0e32\u0e22\u0e19|\u0e15\u0e38\u0e25\u0e32\u0e04\u0e21|\u0e1e\u0e24\u0e28\u0e08\u0e34\u0e01\u0e32\u0e22\u0e19|\u0e18\u0e31\u0e19\u0e27\u0e32\u0e04\u0e21',
        '\u0e21.\u0e04.|\u0e01.\u0e1e.|\u0e21\u0e35.\u0e04.|\u0e40\u0e21.\u0e22.|\u0e1e.\u0e04.|\u0e21\u0e34.\u0e22.|\u0e01.\u0e04.|\u0e2a.\u0e04.|\u0e01.\u0e22.|\u0e15.\u0e04.|\u0e1e.\u0e22.|\u0e18.\u0e04.',
        '\u0e2d\u0e32\u0e17\u0e34\u0e15\u0e22\u0e4c|\u0e08\u0e31\u0e19\u0e17\u0e23\u0e4c|\u0e2d\u0e31\u0e07\u0e04\u0e32\u0e23|\u0e1e\u0e38\u0e18|\u0e1e\u0e24\u0e2b\u0e31\u0e2a\u0e1a\u0e14\u0e35|\u0e28\u0e38\u0e01\u0e23\u0e4c|\u0e40\u0e2a\u0e32\u0e23\u0e4c',
        '\u0e2d\u0e32.|\u0e08.|\u0e2d.|\u0e1e.|\u0e1e\u0e24.|\u0e28.|\u0e2a.',
    ),
}
_WINDOWS_HALF_DAYS: dict[str, tuple[str, str]] = {
    'en-IE': ('am', 'pm'),
    'es-CL': ('a.\xa0m.', 'p.\xa0m.'),
    'es-CO': ('a.\xa0m.', 'p.\xa0m.'),
    'es-DO': ('a.\xa0m.', 'p.\xa0m.'),
    'es-GT': ('a.\xa0m.', 'p.\xa0m.'),
    'es-MX': ('a. m.', 'p. m.'),
    'es-PA': ('a.\xa0m.', 'p.\xa0m.'),
    'es-UY': ('a.\xa0m.', 'p.\xa0m.'),
    'ne-NP': ('\u092a\u0942\u0930\u094d\u0935\u093e\u0939\u094d\u0928', '\u0905\u092a\u0930\u093e\u0939\u094d\u0928'),
    'ro-RO': ('a.m.', 'p.m.'),
}
_WINDOWS_CODES = (
    'AD376 AE971 AF93 AG1 AI1 AL355 AM374 AO244 AR54 AS1 AT43 AU61 AW297 AX358 AZ994 '
    'BA387 BB1 BD880 BE32 BF226 BG359 BH973 BI257 BJ229 BL590 BM1 BN673 BO591 BQ599 BR55 '
    'BS1 BT975 BW267 BY375 BZ501 CA1 CC61 CD243 CF236 CG242 CH41 CI225 CK682 CL56 CM237 '
    'CN86 CO57 CR506 CU53 CV238 CW599 CX61 CY357 CZ420 DE49 DJ253 DK45 DM1 DO1 DZ213 '
    'EC593 EE372 EG20 ER291 ES34 ET251 FI358 FJ679 FK500 FM691 FO298 FR33 GA241 GB44 GD1 '
    'GE995 GF594 GG44 GH233 GI350 GL299 GM220 GN224 GP590 GQ240 GR30 GT502 GU1 GW245 '
    'GY592 HK852 HN504 HR385 HT509 HU36 ID62 IE353 IL972 IM44 IN91 IO246 IQ964 IR98 IS354 '
    'IT39 JE44 JM1 JO962 JP81 KE254 KG996 KH855 KI686 KM269 KN1 KP850 KR82 KW965 KY1 KZ7 '
    'LA856 LB961 LC1 LI423 LK94 LR231 LS266 LT370 LU352 LV371 LY218 MA212 MC377 MD373 '
    'ME382 MF590 MG261 MH692 MK389 ML223 MM95 MN976 MO853 MP1 MQ596 MR222 MS1 MT356 MU230 '
    'MV960 MW265 MX52 MY60 MZ258 NA264 NC687 NE227 NF672 NG234 NI505 NL31 NO47 NP977 '
    'NR674 NU683 NZ64 OM968 PA507 PE51 PF689 PG675 PH63 PK92 PL48 PM508 PN870 PR1 PS972 '
    'PT351 PW680 PY595 QA974 RE262 RO40 RS381 RU7 RW250 SA966 SB677 SC248 SD249 SE46 SG65 '
    'SH290 SI386 SJ47 SK421 SL232 SM378 SN221 SO252 SR597 SS211 ST239 SV503 SX1 SY963 '
    'SZ268 TC1 TD235 TG228 TH66 TJ992 TK690 TL670 TM993 TN216 TO676 TR90 TT1 TV688 TW886 '
    'TZ255 UA380 UG256 UM1 US1 UY598 UZ998 VA39 VC1 VE58 VG1 VI1 VN84 VU678 WF681 WS685 '
    'XK377 YE967 YT262 ZA27 ZM260 ZW263'
)
