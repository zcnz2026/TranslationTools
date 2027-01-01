# -*- coding: utf-8 -*-
"""
第三列掺杂外文检查：读取定稿三语稿（中文 / 英文 / 外文），找出第三列里不属于该语种的文字。

纯本地、纯标准库。检查分五步，前面命中的文字后面不再重复报：
  1. 其他文字系统的字（中文、英文字母、西里尔字母……），以及单词里混进的形近字母；
  2. 整句/半句像另一种语言（按各语种常用虚词判断）；
  3. 与同一行英文列连续相同的词（漏译）；
  4. 夹在外文里的英文常用词；
  5. 含有该语种字母表以外字母的词。
原稿不改动；输出 Excel 清单，并给有问题的稿件另存一份标底色的副本。
"""
from __future__ import annotations

import copy
import re
import unicodedata
import xml.etree.ElementTree as ET
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Dict, List, Optional, Sequence, Set, Tuple, Union

import consistency_checker as _cc
import docx_xml_utils
from docx_xml_utils import NS, W_URI
from lang_punct_rules import detect_effective_lang_code, normalize_lang_code

W = f"{{{W_URI}}}"
SURE = "确定"
MAYBE = "待确认"
MARK_FILL = "FFB3B3"
MARKED_SUFFIX = "_掺杂外文标注"
REPORT_STEM = "第三列掺杂外文检查"

LANG_NAMES: Dict[str, str] = {
    "EN": "英文", "FR": "法语", "ES": "西班牙语", "PT": "葡萄牙语", "IT": "意大利语", "DE": "德语",
    "NL": "荷兰语", "RO": "罗马尼亚语", "PL": "波兰语", "CS": "捷克语", "SK": "斯洛伐克语",
    "HR": "克罗地亚语", "SL": "斯洛文尼亚语", "HU": "匈牙利语", "SV": "瑞典语", "LT": "立陶宛语",
    "TR": "土耳其语", "VI": "越南语", "ID": "印尼语", "MS": "马来语", "TL": "菲律宾语",
    "SW": "斯瓦希里语", "HT": "克里奥尔语", "HMN": "苗语", "RU": "俄语", "UK": "乌克兰语",
    "BG": "保加利亚语", "SR": "塞尔维亚语", "MN": "蒙古语", "AR": "阿拉伯语", "FA": "波斯语",
    "UR": "乌尔都语", "HE": "希伯来语", "HI": "印地语", "MR": "马拉地语", "NE": "尼泊尔语",
    "BN": "孟加拉语", "TA": "泰米尔语", "TE": "泰卢固语", "PA": "旁遮普语", "TH": "泰语",
    "LO": "老挝语", "KM": "高棉语", "MY": "缅甸语", "KO": "韩语", "JA": "日语", "GR": "希腊语",
    "HY": "亚美尼亚语", "KA": "格鲁吉亚语", "AM": "阿姆哈拉语",
}

SCRIPT_NAMES: Dict[str, str] = {
    "CJK": "中文", "LATIN": "拉丁字母", "CYRILLIC": "西里尔字母（俄文/乌克兰文等）", "GREEK": "希腊字母",
    "ARABIC": "阿拉伯字母", "HEBREW": "希伯来文", "DEVANAGARI": "天城文（印地语等）", "BENGALI": "孟加拉文",
    "TAMIL": "泰米尔文", "TELUGU": "泰卢固文", "GURMUKHI": "旁遮普文", "THAI": "泰文", "LAO": "老挝文",
    "KHMER": "高棉文", "MYANMAR": "缅文", "HANGUL": "韩文", "KANA": "日文假名", "ARMENIAN": "亚美尼亚文",
    "GEORGIAN": "格鲁吉亚文", "ETHIOPIC": "阿姆哈拉文",
}

_LANG_SCRIPTS: Dict[str, Tuple[str, ...]] = {
    "RU": ("CYRILLIC",), "UK": ("CYRILLIC",), "BG": ("CYRILLIC",), "MN": ("CYRILLIC",), "SR": ("CYRILLIC",),
    "AR": ("ARABIC",), "FA": ("ARABIC",), "UR": ("ARABIC",), "HE": ("HEBREW",),
    "HI": ("DEVANAGARI",), "MR": ("DEVANAGARI",), "NE": ("DEVANAGARI",), "BN": ("BENGALI",),
    "TA": ("TAMIL",), "TE": ("TELUGU",), "PA": ("GURMUKHI",), "TH": ("THAI",), "LO": ("LAO",),
    "KM": ("KHMER",), "MY": ("MYANMAR",), "KO": ("HANGUL",), "JA": ("KANA", "CJK"), "GR": ("GREEK",),
    "HY": ("ARMENIAN",), "KA": ("GEORGIAN",), "AM": ("ETHIOPIC",),
}
_SCRIPT_DEFAULT_LANG = {
    "BENGALI": "BN", "TAMIL": "TA", "TELUGU": "TE", "GURMUKHI": "PA", "THAI": "TH", "LAO": "LO",
    "KHMER": "KM", "MYANMAR": "MY", "HANGUL": "KO", "KANA": "JA", "GREEK": "GR", "ARMENIAN": "HY",
    "GEORGIAN": "KA", "ETHIOPIC": "AM", "HEBREW": "HE",
}

# 各语种常用虚词：只用来判断“这一段像哪种语言”，不求全。
_COMMON: Dict[str, Set[str]] = {k: set(v.split()) for k, v in {
    "EN": "the and of to in is that it for with as are this be not have from they you we by on he she his her "
          "their them these those which who what when where was were has had been would could should will can "
          "all but or if so do does did about into than then there because only also our your my an at",
    "FR": "le la les de des du et est que qui dans pour pas ne une un sur avec ce cette ces il elle ils elles nous "
          "vous je au aux par plus mais ou où son sa ses leur leurs être sont était comme tout tous si on se lui "
          "dieu fait sans quand même cela",
    "ES": "el la los las de del y que en es no un una por para con se su sus lo como más pero al ha son está "
          "este esta estos eso ser hay yo tú él ella nosotros ustedes cuando todo todos también porque sin muy dios "
          "fue si ya qué les nos",
    "PT": "o a os as de do da dos das e que em é não um uma por para com se seu sua no na nos nas como mais mas ao "
          "são está este esta isso ser há eu você ele ela eles nós quando todo todos também porque sem muito deus "
          "foi pelo pela à já lhe",
    "IT": "il lo la i gli le di del della dei delle e che in è non un una per con si suo sua come più ma al alla "
          "sono questo questa questi essere ha io tu lui lei noi voi loro quando tutto tutti anche perché senza "
          "molto dio nel nella da dal ciò cosa hanno se ci",
    "DE": "der die das und ist nicht ein eine einer den dem des zu in mit von sich für auf es sie er wir ihr ich "
          "auch als wie dass wenn aber oder nur noch sind war haben hat werden kann gott durch bei nach alle "
          "diese dieser dieses aus im am um so",
    "NL": "de het een en van is niet dat die in te op met voor zijn aan er ook als maar om bij of door naar uit "
          "hij zij ze we wij jullie je ik dit deze heeft hebben worden kan zal god hun wat wie waar omdat geen "
          "over nog",
    "RO": "și în de la nu este că o un cu pe pentru din care mai se ce sunt au a fi lui ei el ea noi voi eu dar "
          "sau când toate toți dacă această acest aceasta prin fost dumnezeu îl îi le lor ale al ca său sa",
    "PL": "i w na nie że się z do jest to o jak ale po co tak za od przez dla są być może ich jego jej który która "
          "które czy tylko kiedy wszystko wszyscy ty ja on ona my wy bóg boga bardzo także ponieważ gdy oraz ten ta",
    "CS": "a v na se je že to s z do o jak ale po co tak za od pro jsou být může jejich jeho její který která které "
          "nebo jen když všechno všichni ty já on ona my vy bůh boha velmi také protože aby byl jsem jste jsme ve není",
    "SK": "a v na sa je že to s z do o ako ale po čo tak za od pre sú byť môže ich jeho jej ktorý ktorá ktoré alebo "
          "len keď všetko všetci ty ja on ona my vy boh boha veľmi tiež pretože aby bol som ste sme vo nie",
    "HR": "i u na se je da to s za od kao ali po što su biti može njihov njegov njen koji koja koje ili samo kada "
          "sve svi ti ja on ona mi vi bog boga vrlo također jer bio sam ste smo nije ne iz ako ovo",
    "SL": "in v na se je da to s z za od kot ali po kaj so biti lahko njihov njegov njen ki kateri ampak samo ko "
          "vse vsi ti jaz on ona mi vi bog boga zelo tudi ker bil sem ste smo ni ne iz če pa",
    "HU": "a az és hogy nem is egy ez van de meg csak ha mint vagy ezt azt volt már el még én te ő mi ti ők isten "
          "minden mert amikor ami aki nagyon lehet kell nincs között szerint által",
    "SV": "och att det i är en som på för av med den till inte har om ett men de var jag du han hon vi ni sig från "
          "så kan när alla också eftersom gud mycket detta denna dessa eller ska skulle vara blir utan",
    "LT": "ir yra kad į ne tai su iš kaip bet ar jis ji jie aš tu mes jūs savo buvo jų jo jos per dėl prie nuo "
          "kai visi viskas taip pat nes dievas dievo labai gali būti kuris kuri kurie šis ši tik nėra apie",
    "TR": "ve bir bu da de için ile ne o ben sen biz siz onlar gibi daha çok ama veya değil var yok olarak olan "
          "her şey tanrı kadar sonra önce eğer çünkü ki mi mı diye onun kendi ise en",
    "VI": "và là của có không được trong một cho với những các này đó người khi đã thì mà ở như từ ra để nhưng "
          "hay hoặc cũng nếu vì chúng ta tôi bạn họ đức chúa trời rất sẽ phải nào gì điều",
    "ID": "yang dan di itu dengan untuk tidak ini dari dalam akan pada juga saya ke karena ada mereka kita kami "
          "adalah oleh sebagai atau tetapi jika ketika semua tuhan orang bisa dapat telah sudah hanya seperti lebih",
    "MS": "yang dan di itu dengan untuk tidak ini dari dalam akan pada juga saya ke kerana ada mereka kita kami "
          "ialah oleh sebagai atau tetapi jika apabila semua tuhan orang boleh dapat telah sudah hanya seperti lebih",
    "TL": "ang ng sa na mga at ay hindi ito para kung ako ikaw siya kami tayo sila niya nila namin natin ko mo "
          "may mayroon wala lahat diyos dahil kapag pero o din rin lang ba kaya nang isang tao iyon kanyang",
    "SW": "na ya wa kwa ni katika za la kuwa si hii hiyo huo hilo watu mungu wake yake wao sisi wewe mimi yeye lakini "
          "au kama ili hakuna pia kwamba sana wote yote mtu hivyo cha vya kutoka",
    "HT": "nan ak pou yo li se pa ki yon mwen ou nou sa te ap gen tout men lè si konsa paske bondye moun fè "
          "pral kapab tou oswa avèk sou kòm anpil epi",
    "HMN": "lub tus cov thiab yog tsis nyob rau ntawm tau los yuav uas nej peb lawv kuv koj nws muaj txhua vajtswv "
           "tib neeg ua li cas vim hais tias mus kom xwb kev lawm",
    "RU": "и в не на что с он как это по но они мы вы его из у за от так же для бы если когда только их то все "
          "был была было были есть нет бог бога который которая которые или чтобы потому также этого человек люди "
          "её себя быть может ещё",
    "UK": "і в не на що з він як це по але вони ми ви його із у за від так же для б якщо коли тільки їх то всі "
          "був була було були є немає бог бога який яка які або щоб тому також цього людина люди її себе бути може "
          "ще та й до ти я чи",
    "BG": "и в не на че с той как това по но те ние вие му от за така са да се ако когато само ги то всички беше "
          "бяха има няма бог който която които или защото също този човек хора я си бъде може още е ще ти аз към",
    "SR": "и у не на да с он као то по али они ми ви га из за од тако су се ако када само их сви био била било били "
          "има нема бог бога који која које или јер такође овај човек људи је себе бити може још ће ја што",
    "MN": "нь бол байна энэ тэр гэж юм ба болон дээр тул хүн бурхан бурханы хүмүүс бөгөөд ч гэсэн байсан та бид "
          "тэд чи би өөрийн бүх маш хэрэв учир байдаг болох үгүй вэ бус",
    "AR": "في من على أن إلى هذا هذه الذي التي لا ما هو هي كان عن مع كل الله لم قد إن ذلك بعد عند لكن أو ثم هم "
          "نحن أنتم أنت كما إذا الناس لأن ليس كانت يكون الإنسان",
    "FA": "در به از که این را با است برای آن یک خود تا کرد بر هم نیز شده می شما ما آنها او من تو خدا هر اگر اما "
          "یا باید نمی بود شد چه همه انسان زیرا وقتی هستند",
    "UR": "کے میں کی ہے اور سے کا کو اس کہ یہ نے پر ہیں کر جو تھا تھے تم ہم وہ خدا نہیں بھی ایک ہو لوگ اگر لیے ساتھ "
          "کیا جب یا تو ان گیا",
    "HI": "के में की है और से का को इस कि यह ने पर हैं कर जो था थे तुम हम वह परमेश्वर नहीं भी एक हो लोग अगर लिए साथ "
          "क्या जब या तो उन गया",
    "MR": "आणि आहे च्या मध्ये ते हे ती या की नाही तर पण आहेत होते होता एक देव देवाच्या तुम्ही आम्ही त्यांना त्या "
          "मी तू जर जेव्हा लोक करून सर्व झाले असे",
    "NE": "र छ को मा यो हो लाई ले छन् भने पनि एक परमेश्वर तिमीहरू हामी उनी तिनीहरू होइन गर्न यदि जब मानिस "
          "मानिसहरू छैन थियो थिए सबै तर बाट सँग",
}.items()}

# 太接近，靠虚词分不清的语种对，不互相报。
_TOO_CLOSE = ({"ID", "MS"}, {"HR", "SR"}, {"HR", "SL"})

_LATIN_EXTRA: Dict[str, str] = {
    "FR": "àâæçéèêëîïôœùûüÿ", "ES": "áéíñóúü", "PT": "áâãàçéêíóôõúü", "IT": "àèéìíîòóùú", "DE": "äöüßéà",
    "NL": "éëïóöüèêáíúàâôûç", "RO": "ăâîșțşţ", "PL": "ąćęłńóśźż", "CS": "áčďéěíňóřšťúůýž",
    "SK": "áäčďéíĺľňóôŕšťúýž", "HR": "čćđšž", "SR": "čćđšž", "SL": "čšž", "HU": "áéíóöőúüű", "SV": "åäöéà",
    "LT": "ąčęėįšųūž", "TR": "çğıöşüâîû", "ID": "é", "MS": "é", "TL": "ñáéíóúàèìòùâêîôû", "SW": "",
    "HT": "àèòéô", "HMN": "",
}
_VI_MARKS = frozenset("\u0300\u0301\u0303\u0309\u0323\u0302\u0306\u031b")

_CYR_BASE = "абвгдежзийклмнопрстуфхцчшщъыьэюя"
_CYRILLIC_ALPHABET: Dict[str, str] = {
    "RU": _CYR_BASE + "ё", "MN": _CYR_BASE + "ёөү", "BG": "абвгдежзийклмнопрстуфхцчшщъьюяѝ",
    "UK": "абвгґдеєжзиіїйклмнопрстуфхцчшщьюя", "SR": "абвгдђежзијклљмнњопрстћуфхцчџш",
}
# 外形与阿拉伯语字母几乎一样、但编码属于波斯/乌尔都语的字母（反之亦然）
_ARABIC_LOOKALIKE = {"AR": "کیہھےۓںەۀ", "FA": "كي", "UR": "كي"}
_ARABIC_OTHER = {"AR": "پچژگٹڈڑڤ", "FA": "ٹڈڑںےہھ", "UR": ""}

# 单独出现就很可能是英文的词；后面按语种扣除本身就是该语种词的。
_EN_SINGLE = set(
    "the and of with that this these those which who whom whose what when where why how because from into would "
    "could should have has been were they them their there your you his her our not but also about after before "
    "through only then than every being does did said says people world life truth words word heart faith believe "
    "church god lord spirit work works judgment salvation chapter part".split()
)
_EN_NOT_IN: Dict[str, Set[str]] = {k: set(v.split()) for k, v in {
    "NL": "of been her god word part lord were", "DE": "also her these part has", "FR": "but part lord",
    "TR": "her of has not", "HU": "has part her", "SV": "god not her", "PL": "but not part has", "RO": "part has her",
    "HMN": "them has his her than then", "VI": "than then them how", "ES": "part has", "PT": "part",
    "CS": "not part", "SK": "not part", "HR": "not part", "SL": "not part her", "TL": "part church lord",
    "ID": "part not", "MS": "part not", "SW": "part", "HT": "part", "LT": "not part", "IT": "part",
}.items()}

_LOOKALIKE = {
    "LATIN": {
        "CYRILLIC": set("aAcCeEoOpPxXyYiIjJsSHKMTB"), "GREEK": set("oOvABEZHIKMNTYXu"),
        "ARMENIAN": set("oOhnuUSL"),
    },
    "CYRILLIC": {"LATIN": set("аАсСеЕоОрРхХуУіІјЈѕЅНКМТВ"), "GREEK": set("оОАВЕНКМТХ")},
    "GREEK": {"LATIN": set("οΟνΑΒΕΖΗΙΚΜΝΤΥΧ"), "CYRILLIC": set("οΟΑΒΕΗΚΜΤΧ")},
}

_ROMAN_RE = re.compile(r"^(?=[IVXLCM]+$)M{0,3}(CM|CD|D?C{0,3})(XC|XL|L?X{0,3})(IX|IV|V?I{0,3})$")
_SKIP_RE = re.compile(r"(?:https?://|www\.)\S+|[\w.+-]+@[\w-]+\.[\w.-]+|\b[\w-]+\.(?:com|org|net|docx?|xlsx?|pdf|mp3|mp4)\b", re.I)
_SENT_SPLIT_RE = re.compile(r"[.!?;:\n\r…。！？；：“”„«»\"()\[\]（）।॥؟؛]+")


# --------------------------------------------------------------------------- text helpers

_script_cache: Dict[str, str] = {}


def _script(ch: str) -> str:
    """文字系统名；数字、标点、通用组合符号返回空串。"""
    got = _script_cache.get(ch)
    if got is not None:
        return got
    out = ""
    if unicodedata.category(ch)[0] in "LM":
        parts = unicodedata.name(ch, "").split()
        first = parts[0] if parts else ""
        if first in ("FULLWIDTH", "HALFWIDTH") and len(parts) > 1:
            first = parts[1]
        if first in ("HIRAGANA", "KATAKANA", "KATAKANA-HIRAGANA"):
            out = "KANA"
        elif first == "IDEOGRAPHIC":
            out = "CJK"
        elif first in SCRIPT_NAMES:
            out = first
    _script_cache[ch] = out
    return out


def _is_word_char(ch: str) -> bool:
    return unicodedata.category(ch)[0] in "LM" or ch in "\u200c\u200d"


@dataclass
class _Word:
    start: int
    end: int
    text: str
    low: str


def _words(text: str) -> List[_Word]:
    out: List[_Word] = []
    n = len(text)
    i = 0
    while i < n:
        if not _is_word_char(text[i]):
            i += 1
            continue
        j = i + 1
        while j < n and _is_word_char(text[j]):
            j += 1
        seg = text[i:j]
        out.append(_Word(i, j, seg, unicodedata.normalize("NFC", seg).lower()))
        i = j
    return out


def _lang_label(code: str) -> str:
    return LANG_NAMES.get(code, code or "未识别")


def _expected_scripts(code: str) -> Tuple[str, ...]:
    return _LANG_SCRIPTS.get(code, ("LATIN",))


@dataclass
class Finding:
    start: int
    end: int
    kind: str
    level: str
    note: str
    text: str = ""


# --------------------------------------------------------------------------- language detection

def _guess_by_words(texts: Sequence[str], script: str) -> Tuple[str, float]:
    """按虚词投票猜语种，返回 (语种, 领先第二名的倍数)。"""
    cnt: Counter = Counter()
    for t in texts:
        cnt.update(w.low for w in _words(t))
        if sum(cnt.values()) > 6000:
            break
    total = sum(cnt.values())
    if not total:
        return "", 0.0
    score = {}
    for code, vocab in _COMMON.items():
        if script not in _expected_scripts(code) and not (code == "SR" and script == "LATIN"):
            continue
        score[code] = sum(cnt[w] for w in vocab) / total
    ranked = sorted(score.items(), key=lambda kv: -kv[1])
    if not ranked or ranked[0][1] < 0.08:
        return "", 0.0
    top = ranked[0][0]
    second = next((v for c, v in ranked[1:] if not any({c, top} <= p for p in _TOO_CLOSE)), 0.0)
    return ranked[0][0], ranked[0][1] / max(second, 0.001)


def resolve_column_language(lang_code: str, path: Path, texts: Sequence[str]) -> Tuple[str, Tuple[str, ...], str]:
    """返回 (按哪种语言检查, 该列正常的文字系统, 需要提醒用户的话)。"""
    scripts = Counter(s for t in texts for s in map(_script, t) if s)
    if not scripts:
        return "", (), "第三列没有文字"
    main = scripts.most_common(1)[0][0]
    if main == "CJK" and scripts.get("KANA", 0) > scripts["CJK"] * 0.1:
        main = "KANA"
    claimed = normalize_lang_code(lang_code)
    if claimed in ("", "AUTO"):
        # 只看文件名和上一级文件夹，避免更上层目录名误导
        claimed = detect_effective_lang_code("", [path.name, path.parent.name], ())
    if claimed not in LANG_NAMES:
        claimed = ""
    guess, lead = _guess_by_words(texts, main)
    body = guess if guess and lead >= 1.25 else _SCRIPT_DEFAULT_LANG.get(main, "")

    if claimed:
        ok_script = main in _expected_scripts(claimed) or (claimed == "SR" and main == "LATIN")
        close = any({claimed, guess} <= pair for pair in _TOO_CLOSE)
        # 德语/法语等都用拉丁字母：只有正文明显是另一种语言才推翻选择
        if ok_script and not (guess and guess != claimed and lead >= 1.6 and not close):
            return claimed, ((main,) if claimed == "SR" else _expected_scripts(claimed)), ""
        actual = body or guess
        warn = (
            f"选择或文件名是{_lang_label(claimed)}，但第三列整体像"
            f"{_lang_label(actual) if actual else SCRIPT_NAMES.get(main, main)}，请核对是否放错稿件"
        )
        return actual, (_expected_scripts(actual) if actual else (main,)), warn
    if body:
        return body, ((main,) if body == "SR" else _expected_scripts(body)), ""
    return "", (main,), "没认出具体语种，只检查了其他文字系统的字；请手动选择语种后再查一次"


# --------------------------------------------------------------------------- the check itself

def _split_by_script(text: str, w: _Word) -> List[Tuple[int, int, str]]:
    runs: List[Tuple[int, int, str]] = []
    for i in range(w.start, w.end):
        s = _script(text[i])
        if not s:
            if runs:
                runs[-1] = (runs[-1][0], i + 1, runs[-1][2])
            continue
        if runs and runs[-1][2] == s:
            runs[-1] = (runs[-1][0], i + 1, s)
        else:
            runs.append((i, i + 1, s))
    return runs


def _only_gap(text: str, a: int, b: int) -> bool:
    """两处之间只有空格、标点、数字，且不跨段。"""
    gap = text[a:b]
    return len(gap) <= 6 and "\n" not in gap and not any(_script(c) for c in gap)


def _check_scripts(text: str, words: List[_Word], code: str, allowed: Tuple[str, ...], en_vocab: Set[str]) -> List[Finding]:
    main = allowed[0]
    raw: List[Tuple[int, int, str, str]] = []  # start, end, script, mode(word|look|part)
    for wi, w in enumerate(words):
        runs = _split_by_script(text, w)
        bad = [r for r in runs if r[2] not in allowed]
        if not bad:
            continue
        good = [r for r in runs if r[2] in allowed]
        for s, e, scr in bad:
            seg = text[s:e]
            look = _LOOKALIKE.get(scr, {}).get(main, set())
            bare = [c for c in unicodedata.normalize("NFD", seg) if not unicodedata.combining(c)]
            is_look = bool(look) and all(c in look for c in bare)
            if good:
                raw.append((s, e, scr, "look" if is_look else "part"))
                continue
            if scr == "LATIN" and _ROMAN_RE.match(seg):
                nxt = words[wi + 1] if wi + 1 < len(words) else None
                if nxt and text[w.end:nxt.start] in ("'", "’") and _script(nxt.text[0]) == "LATIN":
                    raw.append((s, e, scr, "word"))  # I’m / I’ll
                    continue
                # 乌克兰语的连词 І 常被误打成拉丁 I；其余按罗马数字放过
                if not (seg == "I" and code == "UK" and nxt and nxt.text[:1].islower()
                        and text[w.end:nxt.start] == " "):
                    continue
                raw.append((s, e, scr, "look?"))
                continue
            if scr == "LATIN" and len(seg) == 1 and text[e:e + 1] in (".", ")") and (s == 0 or text[s - 1] in "\n("):
                raw.append((s, e, scr, "look?" if is_look else "item"))  # A. / a) 这类编号
                continue
            raw.append((s, e, scr, "look" if is_look and len(seg) <= 2 else "word"))

    out: List[Finding] = []
    for s, e, scr, mode in raw:
        if mode.startswith("look"):
            ws = next(w for w in words if w.start <= s < w.end)
            out.append(Finding(
                ws.start, ws.end, "形近字母", MAYBE if mode == "look?" else SURE,
                f"“{text[s:e]}”是{SCRIPT_NAMES[scr]}，不是{SCRIPT_NAMES[main]}，外形相同但不是同一个字",
            ))
            continue
        prev = out[-1] if out else None
        if prev is not None and prev.kind == SCRIPT_NAMES[scr] and _only_gap(text, prev.end, s):
            prev.end = e
            continue
        out.append(Finding(s, e, SCRIPT_NAMES[scr], SURE, "") if mode != "item"
                   else Finding(s, e, SCRIPT_NAMES[scr], MAYBE, "可能是编号"))

    merged: List[Finding] = []
    for f in out:
        if merged and f.kind == "形近字母" and merged[-1].kind == f.kind and merged[-1].start == f.start:
            continue
        if f.kind == SCRIPT_NAMES["LATIN"]:
            toks = re.findall(r"[^\W\d_]+", text[f.start:f.end])
            lows = [t.lower() for t in toks]
            if any(t in en_vocab or t in _EN_SINGLE for t in lows) or re.search(r"\w['’](?:m|s|t|ll|re|ve|d)\b", text[f.start:f.end]):
                f.kind = "英文"
            if set(unicodedata.normalize("NFC", text[f.start:f.end]).lower()) & set("āēīōūǎěǐǒǔǖǘǚǜ"):
                f.kind = "汉语拼音"
            if all(t.isupper() and len(t) <= 6 for t in toks):
                f.level, f.note = MAYBE, "可能是缩写或编号"
            elif all(t[:1].isupper() for t in toks) and not any(t in _EN_SINGLE for t in lows):
                f.level, f.note = MAYBE, "可能是人名或专有名词"
        elif f.kind == "中文" and code == "KO":
            f.level, f.note = MAYBE, "韩语有时会加注汉字"
        merged.append(f)
    return merged


def _check_japanese(text: str) -> List[Finding]:
    """日语本来就用汉字：只报日文字库里没有的字（简体字），以及整句没有假名的长句。"""
    out: List[Finding] = []
    for m in _iter_segments(text):
        s, e = m
        seg = text[s:e]
        han = [i for i, c in enumerate(seg) if _script(c) == "CJK"]
        if len(han) >= 8 and not any(_script(c) == "KANA" for c in seg):
            out.append(Finding(s, e, "中文", MAYBE, "整句没有假名，像中文"))
            continue
        for i in han:
            try:
                seg[i].encode("euc_jis_2004")
            except UnicodeEncodeError:
                p = s + i
                if out and out[-1].end == p and out[-1].note.startswith("日文不用"):
                    out[-1].end = p + 1
                else:
                    out.append(Finding(p, p + 1, "中文", SURE, "日文不用这个字，是简体中文"))
    return out


def _iter_segments(text: str):
    pos = 0
    for m in _SENT_SPLIT_RE.finditer(text):
        if m.start() > pos:
            yield pos, m.start()
        pos = m.end()
    if pos < len(text):
        yield pos, len(text)


def _check_passages(text: str, words: List[_Word], code: str, allowed: Tuple[str, ...]) -> List[Finding]:
    own = _COMMON.get(code)
    if not own:
        return []
    rivals = {
        c: v - own for c, v in _COMMON.items()
        if c != code and (set(_expected_scripts(c)) & set(allowed) or (c == "SR" and allowed == ("LATIN",)))
        and not any({c, code} <= p for p in _TOO_CLOSE)
    }
    if not rivals:
        return []
    out: List[Finding] = []
    k = 0
    for s, e in _iter_segments(text):
        seg: List[_Word] = []
        while k < len(words) and words[k].start < e:
            if words[k].start >= s:
                seg.append(words[k])
            k += 1
        if len(seg) < 4:
            continue
        size = min(10, len(seg))
        flagged: Dict[int, str] = {}
        for i in range(len(seg) - size + 1):
            win = seg[i:i + size]
            lows = [w.low for w in win]
            best, best_n, best_v = "", 0, set()
            for c, v in rivals.items():
                hit = {x for x in lows if x in v}
                if len(hit) > best_n:
                    best, best_n, best_v = c, len(hit), v
            if best_n < 3:
                continue
            own_only = {x for x in lows if x in own and x not in _COMMON[best]}
            if len(own_only) * 3 > best_n:
                continue
            idx = [i + n for n, x in enumerate(lows) if x in best_v]
            for n in range(idx[0], idx[-1] + 1):
                flagged.setdefault(n, best)
        if not flagged:
            continue
        ids = sorted(flagged)
        groups: List[List[int]] = [[ids[0]]]
        for n in ids[1:]:
            (groups[-1].append(n) if n - groups[-1][-1] <= 2 else groups.append([n]))
        for g in groups:
            a, b = g[0], g[-1]
            if (b - a + 1) >= 0.6 * len(seg):
                a, b = 0, len(seg) - 1
            lang = Counter(flagged[n] for n in g).most_common(1)[0][0]
            out.append(Finding(seg[a].start, seg[b].end, _lang_label(lang), SURE if len(g) >= 6 else MAYBE,
                               f"这一段像{_lang_label(lang)}"))
    return out


def _check_copied_english(text: str, words: List[_Word], en_words: List[_Word]) -> List[Finding]:
    if not en_words or not words:
        return []
    en = [w.low for w in en_words]
    lows = [w.low for w in words]
    if lows == en and any(len(x) >= 4 for x in lows):
        return [Finding(words[0].start, words[-1].end, "英文", SURE if len(lows) >= 3 else MAYBE, "整格与英文列相同，可能漏译")]
    tri: Dict[Tuple[str, ...], List[int]] = {}
    for i in range(len(en) - 2):
        tri.setdefault(tuple(en[i:i + 3]), []).append(i)
    out: List[Finding] = []
    i = 0
    while i < len(lows) - 2:
        best = 0
        for j in tri.get(tuple(lows[i:i + 3]), ()):
            n = 3
            while i + n < len(lows) and j + n < len(en) and lows[i + n] == en[j + n]:
                n += 1
            best = max(best, n)
        if not best:
            i += 1
            continue
        grp = words[i:i + best]
        names = all(w.text[:1].isupper() for w in grp)
        if max(len(w.low) for w in grp) >= 3:
            out.append(Finding(grp[0].start, grp[-1].end, "英文", MAYBE if names else SURE,
                               "可能是人名或专有名词" if names else "与英文列相同，可能漏译"))
        i += best
    return out


def _check_english_words(text: str, words: List[_Word], code: str) -> List[Finding]:
    vocab = _EN_SINGLE - _EN_NOT_IN.get(code, set()) - _COMMON.get(code, set())
    out: List[Finding] = []
    last_i = -9
    for i, w in enumerate(words):
        if w.low not in vocab or (w.text.isupper() and len(w.text) <= 4):
            continue
        prev = out[-1] if out else None
        if prev is not None and i - last_i <= 2 and "\n" not in text[prev.end:w.start]:
            prev.end, prev.level = w.end, SURE
        else:
            out.append(Finding(w.start, w.end, "英文", MAYBE, "英文常用词"))
        last_i = i
    return out


def _odd_letters(w: _Word, code: str, script: str) -> Tuple[str, str]:
    """返回 (字母表外的字母, 类别)。"""
    if script == "CYRILLIC":
        alpha = _CYRILLIC_ALPHABET.get(code)
        if not alpha:
            return "", ""
        low = w.low.replace("\u0301", "")
        return "".join(dict.fromkeys(c for c in low if _script(c) == "CYRILLIC" and c not in alpha)), "letter"
    if script == "ARABIC":
        look = "".join(dict.fromkeys(c for c in w.low if c in _ARABIC_LOOKALIKE.get(code, "")))
        if look:
            return look, "look"
        return "".join(dict.fromkeys(c for c in w.low if c in _ARABIC_OTHER.get(code, ""))), "letter"
    if script == "LATIN":
        if code == "VI":
            odd = []
            for c in w.low:
                base, *marks = unicodedata.normalize("NFD", c)
                if (ord(base) > 127 and base != "đ") or any(m not in _VI_MARKS for m in marks):
                    odd.append(c)
            return "".join(dict.fromkeys(odd)), "letter"
        extra = _LATIN_EXTRA.get(code)
        if extra is None:
            return "", ""
        return "".join(dict.fromkeys(
            c for c in w.low if ord(c) > 127 and _script(c) == "LATIN" and c not in extra and c not in "ªº"
        )), "letter"
    return "", ""


def _who_uses(letters: str, script: str, code: str) -> str:
    table = _CYRILLIC_ALPHABET if script == "CYRILLIC" else _LATIN_EXTRA if script == "LATIN" else {}
    hits = [_lang_label(c) for c, a in table.items() if c != code and all(x in a for x in letters)]
    return "、".join(hits[:4])


def _check_letters(words: List[_Word], code: str, allowed: Tuple[str, ...]) -> List[Finding]:
    script = allowed[0]
    out: List[Finding] = []
    last_i, last_odd = -9, ""
    for i, w in enumerate(words):
        odd, kind = _odd_letters(w, code, script)
        if not odd:
            continue
        if kind == "look":
            out.append(Finding(w.start, w.end, "形近字母", SURE, f"“{odd}”不是{_lang_label(code)}的字母，外形相近但不是同一个字"))
            continue
        # 相隔不超过一个词的连成一处报，免得一句外语拆成十几条
        prev = out[-1] if out else None
        joined = prev is not None and prev.kind == "其他语种字母" and i - last_i <= 2 and w.start - words[last_i].end <= 24
        if joined:
            odd = "".join(dict.fromkeys(last_odd + odd))
        last_i, last_odd = i, odd
        who = _who_uses(odd, script, code)
        note = f"{_lang_label(code)}没有字母“{odd}”" + (f"，见于{who}" if who else "")
        if joined:
            prev.end, prev.note, prev.level = w.end, note, SURE
        else:
            out.append(Finding(w.start, w.end, "其他语种字母", SURE if script == "CYRILLIC" else MAYBE, note))
    return out


def check_text(text: str, en_text: str, code: str, allowed: Tuple[str, ...], allow_words: Set[str] = frozenset(),
               en_vocab: Optional[Set[str]] = None, skip_spans: Sequence[Tuple[int, int]] = ()) -> List[Finding]:
    """检查一格第三列文字，返回按位置排列、互不重叠的问题。"""
    blocked = [False] * len(text)
    for m in _SKIP_RE.finditer(text):
        blocked[m.start():m.end()] = [True] * (m.end() - m.start())
    for a, b in skip_spans:
        blocked[a:b] = [True] * (b - a)
    low_text = text.lower()
    if len(low_text) == len(text):
        for aw in allow_words:
            for m in re.finditer(r"(?<!\w)" + re.escape(aw) + r"(?!\w)", low_text):
                blocked[m.start():m.end()] = [True] * (m.end() - m.start())

    all_words = _words(text)
    # 脚注标记紧跟在词尾（плідᵃ），把它从词里去掉，词本身照常检查
    for a, b in skip_spans:
        for w in all_words:
            if w.start < a and w.end == b:
                w.end, w.text = a, text[w.start:a]
                w.low = unicodedata.normalize("NFC", w.text).lower()
    en_words = _words(en_text)
    vocab = en_vocab if en_vocab is not None else {w.low for w in en_words}
    found: List[Finding] = []

    def free() -> List[_Word]:
        return [w for w in all_words if not any(blocked[w.start:w.end])]

    def take(items: List[Finding]) -> None:
        for f in items:
            if any(blocked[f.start:f.end]):
                continue
            blocked[f.start:f.end] = [True] * (f.end - f.start)
            f.text = text[f.start:f.end]
            found.append(f)

    take(_check_scripts(text, free(), code, allowed, vocab))
    if code == "JA":
        take(_check_japanese(text))
    take(_check_passages(text, free(), code, allowed))
    if "LATIN" in allowed:
        take(_check_copied_english(text, free(), en_words))
        if code:
            take(_check_english_words(text, free(), code))
    take(_check_letters(free(), code, allowed))
    found.sort(key=lambda f: f.start)
    return found


# --------------------------------------------------------------------------- docx reading / marking

_SKIP_CONTAINERS = frozenset({"del", "moveFrom", "pPr", "tbl"})


@dataclass
class _Cell:
    text: str
    runs: List[Tuple[ET.Element, ET.Element, int]] = field(default_factory=list)  # parent, run, start offset
    footnotes: List[Tuple[int, int]] = field(default_factory=list)  # 上标的脚注标记 a / b


_CHILD_TEXT = {"tab": "\t", "br": "\n", "cr": "\n", "noBreakHyphen": "-"}


def _child_text(ch: ET.Element) -> str:
    loc = ch.tag.rsplit("}", 1)[-1]
    if loc == "t":
        return ch.text or ""
    return _CHILD_TEXT.get(loc, "")


def _read_cell(tc: ET.Element) -> _Cell:
    cell = _Cell("")
    buf: List[str] = []
    pos = 0

    def walk(node: ET.Element) -> None:
        nonlocal pos
        for ch in list(node):
            loc = ch.tag.rsplit("}", 1)[-1] if isinstance(ch.tag, str) else ""
            if loc in _SKIP_CONTAINERS:
                continue
            if loc == "r":
                start = pos
                cell.runs.append((node, ch, pos))
                for sub in ch:
                    t = _child_text(sub)
                    buf.append(t)
                    pos += len(t)
                va = ch.find("w:rPr/w:vertAlign", NS)
                if va is not None and va.get(f"{W}val") == "superscript":
                    run_txt = "".join(_child_text(c) for c in ch)
                    for m in re.finditer(r"(?<![A-Za-z])[A-Za-z]{1,2}(?![A-Za-z])", run_txt):
                        cell.footnotes.append((start + m.start(), start + m.end()))
            else:
                walk(ch)

    for i, p in enumerate(tc.findall("w:p", NS)):
        if i:
            buf.append("\n")
            pos += 1
        walk(p)
    cell.text = "".join(buf)
    return cell


def _mark_cell(cell: _Cell, spans: Sequence[Tuple[int, int]]) -> None:
    """给指定位置加浅红底色。只拆分 run，不改动任何文字和其他内容。"""
    flags = [False] * len(cell.text)
    for s, e in spans:
        flags[s:e] = [True] * (e - s)
    for parent, run, start in cell.runs:
        length = sum(len(_child_text(c)) for c in run)
        if not any(flags[start:start + length]):
            continue
        rpr = run.find("w:rPr", NS)
        pieces: List[Tuple[bool, ET.Element]] = []
        pos = start
        for ch in list(run):
            if ch is rpr:
                continue
            txt = _child_text(ch)
            if ch.tag != f"{W}t" or not txt:
                pieces.append((False, ch))
                pos += len(txt)
                continue
            i = 0
            while i < len(txt):
                j = i
                while j < len(txt) and flags[pos + j] == flags[pos + i]:
                    j += 1
                t = ET.Element(f"{W}t")
                t.text = txt[i:j]
                t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
                pieces.append((flags[pos + i], t))
                i = j
            pos += len(txt)
        new_runs: List[ET.Element] = []
        last: Optional[bool] = None
        for flag, el in pieces:
            if flag != last:
                nr = ET.Element(run.tag, dict(run.attrib))
                if rpr is not None:
                    nr.append(copy.deepcopy(rpr))
                if flag:
                    nrpr = nr.find("w:rPr", NS)
                    if nrpr is None:
                        nrpr = ET.SubElement(nr, f"{W}rPr")
                    for old in nrpr.findall("w:highlight", NS):
                        nrpr.remove(old)
                    docx_xml_utils.insert_rpr_child_ordered(
                        nrpr, ET.Element(f"{W}shd", {f"{W}val": "clear", f"{W}color": "auto", f"{W}fill": MARK_FILL})
                    )
                new_runs.append(nr)
                last = flag
            new_runs[-1].append(el)
        at = list(parent).index(run)
        parent.remove(run)
        for off, nr in enumerate(new_runs):
            parent.insert(at + off, nr)


def _is_header(cn: str, en: str, tgt: str) -> bool:
    if _cc._is_pure_header_row(cn, en, tgt):
        return True
    c, e = cn.strip(), en.strip().lower()
    return len(c) <= 8 and c.startswith(("中文", "原文")) and len(e) <= 12 and (e.startswith("英") or e.startswith("english"))


@dataclass
class _Row:
    table_no: int
    row_no: int
    cn: str
    en: str
    cell: _Cell


def _load_rows(path: Path) -> Tuple[Any, Any, List[_Row], bool]:
    root, _, ns_pairs = docx_xml_utils.load_docx_xml(path)
    rows: List[_Row] = []
    has_col3 = False
    body = root.find("w:body", NS)
    for t_no, tbl in enumerate(body.findall("w:tbl", NS) if body is not None else [], start=1):
        for r_no, tr in enumerate(tbl.findall("w:tr", NS), start=1):
            tcs = tr.findall("w:tc", NS)
            if len(tcs) < 3:
                continue
            has_col3 = True
            cell = _read_cell(tcs[2])
            if not cell.text.strip() or cell.text.strip() == docx_xml_utils.SKIPPED_ROW_MARKER:
                continue
            cn, en = _read_cell(tcs[0]).text, _read_cell(tcs[1]).text
            if _is_header(cn, en, cell.text):
                continue
            rows.append(_Row(t_no, r_no, cn, en, cell))
    return root, ns_pairs, rows, has_col3


# --------------------------------------------------------------------------- pipeline

def parse_allow_words(raw: str) -> Set[str]:
    return {x.strip().lower() for x in re.split(r"[,，;；、\n]+", raw or "") if x.strip()}


def _context(text: str, f: Finding, width: int = 45) -> str:
    a, b = max(0, f.start - width), min(len(text), f.end + width)
    s = ("…" if a else "") + text[a:f.start] + "【" + text[f.start:f.end] + "】" + text[f.end:b] + ("…" if b < len(text) else "")
    return re.sub(r"\s*\n\s*", " / ", s)


def _clip(s: str, n: int) -> str:
    s = re.sub(r"\s+", " ", s).strip()
    return s if len(s) <= n else s[:n] + "…"


def _unique(path: Path) -> Path:
    n = 2
    out = path
    while out.exists():
        out = path.with_name(f"{path.stem}_{n}{path.suffix}")
        n += 1
    return out


def run_foreign_mix_check(
    inputs: Union[str, Path, Sequence[Union[str, Path]]],
    output_dir: Optional[Union[str, Path]] = None,
    lang_code: str = "",
    export_marked: bool = True,
    allow_words: Sequence[str] = (),
    log_fn: Optional[Callable[[str], None]] = None,
    progress_fn: Optional[Callable[[float, str], None]] = None,
) -> Dict[str, Any]:
    log = log_fn or (lambda _m: None)
    prog = progress_fn or (lambda _p, _t: None)
    files = [
        p for p in _cc._resolve_docx_files(inputs)
        if MARKED_SUFFIX not in p.stem and not p.name.startswith(REPORT_STEM)
    ]
    if not files:
        raise ValueError("没有找到可检查的 .docx 文档。")
    first = Path(str(inputs if isinstance(inputs, (str, Path)) else list(inputs)[0])).resolve()
    base = first if first.is_dir() else first.parent
    out_dir = Path(output_dir).resolve() if output_dir else base / f"{REPORT_STEM}结果"
    out_dir.mkdir(parents=True, exist_ok=True)
    allow = {str(x).strip().lower() for x in allow_words if str(x).strip()}

    detail: List[Tuple[Sequence[str], int]] = [(
        ["序号", "文件", "位置", "掺入的是", "判断", "掺入内容", "第三列上下文（【】内为问题处）", "说明", "对应中文"], 1)]
    summary: List[Tuple[Sequence[str], int]] = [(
        ["文件", "按哪种语言检查", "检查行数", "确定", "待确认", "备注"], 1)]
    n_sure = n_maybe = n_failed = n_skipped = n_warned = 0
    name_count = Counter(p.name for p in files)
    marked_paths: List[str] = []

    for i, path in enumerate(files):
        prog(100.0 * i / len(files), f"正在检查 {i + 1}/{len(files)}：{path.name}")
        shown = path.name if name_count[path.name] == 1 else f"{path.parent.name}/{path.name}"
        try:
            root, ns_pairs, rows, has_col3 = _load_rows(path)
            if not rows:
                note = "第三列是空的" if has_col3 else "没有第三列（不是三语稿）"
                n_skipped += 1
                summary.append(([shown, "", "0", "", "", f"未检查：{note}"], 3))
                log(f"⚠️ {shown}：{note}，未检查。")
                continue
            texts = [r.cell.text for r in rows]
            code, allowed, warn = resolve_column_language(lang_code, path, texts)
            if not allowed:
                n_skipped += 1
                summary.append(([shown, "", "0", "", "", f"未检查：{warn}"], 3))
                log(f"⚠️ {shown}：{warn}，未检查。")
                continue
            vocab = {w.low for r in rows for w in _words(r.en)}
            sure = maybe = 0
            for r in rows:
                hits = check_text(r.cell.text, r.en, code, allowed, allow, vocab, r.cell.footnotes)
                for f in hits:
                    sure += f.level == SURE
                    maybe += f.level == MAYBE
                    where = f"第 {r.row_no} 行" if all(x.table_no == 1 for x in rows) else f"第 {r.table_no} 个表 第 {r.row_no} 行"
                    detail.append((
                        [str(len(detail)), shown, where, f.kind, f.level, _clip(f.text, 300),
                         _context(r.cell.text, f), f.note, _clip(r.cn, 80)],
                        0 if f.level == SURE else 3,
                    ))
                if hits and export_marked:
                    _mark_cell(r.cell, [(f.start, f.end) for f in hits])
            if (sure or maybe) and export_marked:
                dst = _unique(out_dir / f"{path.stem}{MARKED_SUFFIX}.docx")
                docx_xml_utils.save_docx_xml(path, dst, root, ns_pairs)
                marked_paths.append(str(dst))
            n_sure += sure
            n_maybe += maybe
            label = _lang_label(code) if code else SCRIPT_NAMES.get(allowed[0], allowed[0])
            summary.append(([shown, label, str(len(rows)), str(sure), str(maybe), warn], 2 if warn else 0))
            n_warned += bool(warn)
            if warn:
                log(f"⚠️ {shown}：{warn}。")
            log(f"{'🔎' if sure or maybe else '⚠️' if warn else '✅'} {shown}（{label}）：确定 {sure} 处，待确认 {maybe} 处。")
        except Exception as ex:
            n_failed += 1
            summary.append(([shown, "", "", "", "", f"读取失败：{ex}"], 2))
            log(f"❌ {shown} 检查失败：{ex}")

    if n_failed == len(files):
        raise RuntimeError("所有文档都检查失败，请看运行日志。")
    if len(detail) == 1:
        detail.append((["", "没有发现掺杂的外文", "", "", "", "", "", "", ""], 0))
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    report = _cc.write_consistency_report_xlsx(
        _unique(out_dir / f"{REPORT_STEM}_{stamp}.xlsx"),
        [
            ("问题清单", detail, [6, 34, 16, 16, 9, 30, 62, 36, 40]),
            ("各文件汇总", summary, [48, 18, 10, 8, 9, 56]),
        ],
    )
    prog(100.0, "检查完成")
    log(f"📄 检查清单：{report}")
    return {
        "report_xlsx": str(report), "output_dir": str(out_dir), "files": len(files), "sure": n_sure,
        "maybe": n_maybe, "failed": n_failed, "skipped": n_skipped, "warned": n_warned, "marked": marked_paths,
    }


def self_test() -> None:
    """供程序自检：每种检查各一例，外加不该误报的例子。"""
    def kinds(text: str, en: str, code: str) -> List[str]:
        return [f"{f.kind}:{f.text}" for f in check_text(text, en, code, _expected_scripts(code))]

    cases = [
        ("พระเจ้าทรงรัก传道人มนุษย์", "", "TH", ["中文:传道人"]),
        ("Він каже, щоa це правда.", "", "UK", ["形近字母:щоa"]),
        ("Він каже это правда і ы.", "", "UK", ["其他语种字母:это", "其他语种字母:ы"]),
        ("Dio è amore and truth per tutti.", "", "IT", ["英文:and truth"]),
        ("Розділ II, стор. 5", "", "UK", []),
        ("Він каже: «I’m still alive».", "", "UK", ["英文:I’m still alive"]),
        ("Dio ama l’uomo e la verità.", "God loves man and the truth.", "IT", []),
        ("神は人を愛しています。", "", "JA", []),
    ]
    for text, en, code, want in cases:
        got = kinds(text, en, code)
        if got != want:
            raise RuntimeError(f"foreign_mix_checker self-test failed: {text!r} -> {got}, expected {want}")
