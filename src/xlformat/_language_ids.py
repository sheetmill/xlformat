"""Windows' language ids of each region, as a format's tag writes them (``[$-407]``).

From Microsoft's own list, [MS-LCID] *Windows Language Code Identifier (LCID) Reference*, as its
page stood on 2026-12-26, by ``capture/language_ids.py``; do not edit the part below the mark by
hand. Spain has two, one for its traditional sorting. Four regions stand without their script too,
as macOS writes them (``uz-UZ``). Not from Python's ``locale.windows_locale``, whose entries change
between its releases.
"""

from __future__ import annotations

from functools import cache


@cache
def _by_region() -> dict[str, tuple[str, ...]]:
    pairs = (item.split(":") for item in _IDS.split())
    return {region: tuple(ids.split(",")) for region, ids in pairs}


def language_ids(region: str) -> tuple[str, ...]:
    """The ids of a region, in hexadecimal and lower case; none where Windows gives it none."""
    return _by_region().get(region.lower(), ())


# generated below
_IDS = (
    "af-za:436 am-et:45e ar-ae:3801 ar-bh:3c01 ar-dz:1401 ar-eg:c01 ar-iq:801 ar-jo:2c01 "
    "ar-kw:3401 ar-lb:3001 ar-ly:1001 ar-ma:1801 ar-om:2001 ar-qa:4001 ar-sa:401 ar-sy:2801 "
    "ar-tn:1c01 ar-ye:2401 arn-cl:47a as-in:44d az-az:42c az-cyrl:742c az-cyrl-az:82c "
    "az-latn:782c az-latn-az:42c ba-ru:46d be-by:423 bg-bg:402 bn-bd:845 bn-in:445 bo-cn:451 "
    "br-fr:47e bs-ba:141a bs-cyrl:641a bs-cyrl-ba:201a bs-latn:681a bs-latn-ba:141a ca-es:403 "
    "ca-es-valencia:803 chr-cher:7c5c chr-cher-us:45c co-fr:483 cs-cz:405 cy-gb:452 da-dk:406 "
    "de-at:c07 de-ch:807 de-de:407 de-li:1407 de-lu:1007 dsb-de:82e dv-mv:465 dz-bt:c51 "
    "el-gr:408 en-029:2409 en-ae:4c09 en-au:c09 en-bz:2809 en-ca:1009 en-gb:809 en-hk:3c09 "
    "en-ie:1809 en-in:4009 en-jm:2009 en-my:4409 en-nz:1409 en-ph:3409 en-sg:4809 en-tt:2c09 "
    "en-us:409 en-za:1c09 en-zw:3009 es-419:580a es-ar:2c0a es-bo:400a es-cl:340a es-co:240a "
    "es-cr:140a es-cu:5c0a es-do:1c0a es-ec:300a es-es:40a,c0a es-gt:100a es-hn:480a es-mx:80a "
    "es-ni:4c0a es-pa:180a es-pe:280a es-pr:500a es-py:3c0a es-sv:440a es-us:540a es-uy:380a "
    "es-ve:200a et-ee:425 eu-es:42d fa-ir:429 ff-latn:7c67 ff-latn-ng:467 ff-latn-sn:867 "
    "ff-ng:467 fi-fi:40b fil-ph:464 fo-fo:438 fr-029:1c0c fr-be:80c fr-ca:c0c fr-cd:240c "
    "fr-ch:100c fr-ci:300c fr-cm:2c0c fr-fr:40c fr-ht:3c0c fr-lu:140c fr-ma:380c fr-mc:180c "
    "fr-ml:340c fr-re:200c fr-sn:280c fy-nl:462 ga-ie:83c gd-gb:491 gl-es:456 gn-py:474 "
    "gsw-fr:484 gu-in:447 ha-latn:7c68 ha-latn-ng:468 haw-us:475 he-il:40d hi-in:439 hr-ba:101a "
    "hr-hr:41a hsb-de:42e hu-hu:40e hy-am:42b id-id:421 ig-ng:470 ii-cn:478 is-is:40f it-ch:810 "
    "it-it:410 iu-cans:785d iu-cans-ca:45d iu-latn:7c5d iu-latn-ca:85d ja-jp:411 ka-ge:437 "
    "kk-kz:43f kl-gl:46f km-kh:453 kn-in:44b ko-kr:412 kok-in:457 kr-latn-ng:471 ks-arab:460 "
    "ks-deva-in:860 ku-arab:7c92 ku-arab-iq:492 ky-kg:440 la-va:476 lb-lu:46e lo-la:454 "
    "lt-lt:427 lv-lv:426 mi-nz:481 mk-mk:42f ml-in:44c mn-cyrl:7850 mn-mn:450 mn-mong:7c50 "
    "mn-mong-cn:850 mn-mong-mn:c50 moh-ca:47c mr-in:44e ms-bn:83e ms-my:43e mt-mt:43a my-mm:455 "
    "nb-no:414 ne-in:861 ne-np:461 nl-be:813 nl-nl:413 nn-no:814 nso-za:46c oc-fr:482 om-et:472 "
    "or-in:448 pa-arab:7c46 pa-arab-pk:846 pa-in:446 pl-pl:415 prs-af:48c ps-af:463 pt-br:416 "
    "pt-pt:816 qps-ploc:501 qps-ploca:5fe qps-plocm:9ff quc-latn-gt:486 quz-bo:46b quz-ec:86b "
    "quz-pe:c6b rm-ch:417 ro-md:818 ro-ro:418 ru-md:819 ru-ru:419 rw-rw:487 sa-in:44f "
    "sah-ru:485 sd-arab:7c59 sd-arab-pk:859 se-fi:c3b se-no:43b se-se:83b si-lk:45b sk-sk:41b "
    "sl-si:424 sma-no:183b sma-se:1c3b smj-no:103b smj-se:143b smn-fi:243b sms-fi:203b "
    "so-so:477 sq-al:41c sr-cyrl:6c1a sr-cyrl-ba:1c1a sr-cyrl-cs:c1a sr-cyrl-me:301a "
    "sr-cyrl-rs:281a sr-latn:701a sr-latn-ba:181a sr-latn-cs:81a sr-latn-me:2c1a "
    "sr-latn-rs:241a st-za:430 sv-fi:81d sv-se:41d sw-ke:441 syr-sy:45a ta-in:449 ta-lk:849 "
    "te-in:44a tg-cyrl:7c28 tg-cyrl-tj:428 tg-tj:428 th-th:41e ti-er:873 ti-et:473 tk-tm:442 "
    "tn-bw:832 tn-za:432 tr-tr:41f ts-za:431 tt-ru:444 tzm-arab-ma:45f tzm-latn:7c5f "
    "tzm-latn-dz:85f ug-cn:480 uk-ua:422 ur-in:820 ur-pk:420 uz-cyrl:7843 uz-cyrl-uz:843 "
    "uz-latn:7c43 uz-latn-uz:443 uz-uz:443 ve-za:433 vi-vn:42a wo-sn:488 xh-za:434 yi-001:43d "
    "yo-ng:46a zh-cn:804 zh-hans:4 zh-hant:7c04 zh-hk:c04 zh-mo:1404 zh-sg:1004 zh-tw:404 "
    "zu-za:435"
)
