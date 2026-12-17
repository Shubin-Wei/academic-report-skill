"""Language checks for audit_report.py: register, punctuation and quotes, units, the four AI-style traits,
labels (repeated glosses, coined terms in quotes, words joined by dashes) and giveaways (text that shows at a
glance the writer did not write it)."""
import re

HAN = r"[\u4e00-\u9fff]"
YEAR = r"(?:19|20)\d{2}[a-z]?"
CITE_GROUP = re.compile(r"[（(][^()（）]*" + YEAR + r"[^()（）]*[)）]")
UNITS = r"(?:km|cm|mm|nm|μm|m|kg|mg|g|Hz|kHz|MHz|GHz|ms|s|min|Pa|kPa|MPa|GPa|K|°C|mL|L|W|kW|MW|V|mV|kV|A|mA|dB|km/s|m/s|J|kJ|MJ)"
ABSTRACT = {"摘要", "摘　要", "中文摘要", "abstract"}
CITED = re.compile(CITE_GROUP.pattern + r"|\[(?:\d[\d,，、\-–\s]*|cite)\]")
STATS = re.compile(r"[pP]\s*[<=≤]|检验|置信|统计|test|confidence|CI\b|t\(|F\(|χ|chi")

# Z2: register
ZH_REGISTER = [
    ("口语词", r"(?<![首成])都(?![市江])|只是|只能|只需|很(?![可难少])|把|再用|再将|可以|非常|挺|蛮|搞|弄|啥|咱们|其实|"
              r"一下(?![降])|这么|那么|好多|有点|大家|我觉得"),
    ("绝对化", r"最为|最重要|最主要|最集中|最佳|最好|最显著|最先进|最有效|首次|首创|填补.{0,4}空白|国际领先|国内领先|"
              r"(?<!不)完全|绝对|毫无疑问|(?<!不)必然|充分证明|彻底"),
    ("防御式", r"仅供参考|仅作参考|仅可作为|仍需谨慎|需谨慎对待|尚不能证实|不足以说明|有待商榷|仅为初步|难以定论"),
]
# Z4 / E2: the four traits of next-token prediction (language.md §4)
ZH_AI = [
    ("空洞安全词", r"具有(?:重要|深远|重大|一定)的?(?:意义|价值|作用)|"
                  r"提供了?(?:新的?|有益的?|重要的?)(?:视角|思路|参考|借鉴|依据)|"
                  r"奠定了?(?:坚实的?)?基础|至关重要|不可或缺|彰显|赋能|助力|扮演着?[^。]{0,10}角色|发挥着?(?:重要|关键|积极)作用|"
                  r"深入探讨|全面提升|有效(?:提升|提高|改善|解决)|一定程度上|多方面|多维度|综合考虑|广泛关注|"
                  r"随着[^。]{1,20}的(?:不断|快速|飞速)?发展|进行(?:了)?(?:分析|研究|讨论|计算|处理|对比|比较|统计)"),
    ("对称递进", r"不是[^。；]{1,30}而是|与其说[^。]{1,30}不如说|不仅[^。]{1,30}(?:而且|更|还)|一方面[^。]*另一方面|"
                r"并非(?:要)?(?:否定|意味着)[^。；]{1,30}而是|"
                r"从[^。，]{1,12}到[^。，]{1,12}再到|首先[^。]*。[^。]*其次"),
    ("过度顺滑", r"值得注意的是|值得一提的是|需要指出的是|与此同时|这正是[^。]{1,24}(?:关键|意义|价值)所在|——"),
    ("助手腔", r"本(?:节|章|文)将(?:从|围绕|分|首先)|下面(?:将|我们)|接下来|让我们|我们来看|"
              r"综上所述|总而言之|总的来说|由此可见|"
              r"不难看出|可以看出|希望本文|希望能为|相信|您|请注意|取得了(?:良好|显著|较好)的?(?:效果|成果)|系统(?:、|地)?全面地?"),
]
# Z5 / E3: labels (language.md §1 "不贴标签")
ZH_GLOSS = rf"(?<={HAN})（([A-Za-z][^（）]*)）"
EN_GLOSS = r"\(([A-Z][A-Za-z0-9\-]*[A-Z][A-Za-z0-9\-]*)\)"
ZH_QUOTED = r"“([^“”，。；：！？、,.;:!?]{1,10})”"
EN_QUOTED = r"[“\"]([^”\"\n.,;:!?]{1,40})[”\"]"
ZH_JOINED = rf"{HAN}(?:-{{1,3}}|[‐‑–—]){HAN}"
EN_JOINED = r"\b[A-Za-z]+(?:-(?!(?:to|by|and|or|of|the|in|on|for|a)-)[A-Za-z]+){2,}\b"
# G1: giveaways (language.md §5): traces of a chat, a generator or a template that no writer leaves in their own text
GIVEAWAY = [
    ("对话残留", r"根据(?:您|你)|按照?(?:您|你)的|(?:您|你)(?:提供|给出|上传|发来|要求)的?|"
                r"(?:根据|按照)(?:所|你|您)?提供的(?:资料|材料|文件|内容|信息)|以下是(?:修改|修订|润色|改写|整理|生成|撰写|完善|优化)后?的|"
                r"希望[^。]{0,8}对(?:你|您)有所?帮助|(?:可以|请|随时)告诉我|"
                r"作为(?:一个|一名)?(?:AI|人工智能|语言模型|大模型|助手)|知识截止|截至我(?:的|所)|"
                r"我(?:无法|不能)(?:访问|浏览|联网|查看原文)"),
    ("占位符", r"\[(?:此处|在此|插入|请|待|TODO|TBD)[^\]]{0,20}\]|【[^】]{0,20}(?:插入|此处|待补|待填|请填|替换)[^】]{0,20}】|"
              r"此处(?:可|应|需|请)?(?:插入|补充|添加|放置|填写|替换)|待(?:补充|填写)|"
              r"(?<![A-Za-z])(?:XXX?|xxx?|××+)(?:大学|学院|学校|公司|市|省|县|老师|同学|年|月|日)|某某|"
              r"(?:虚构|编造)的?数据"),
    ("conversation residue", r"(?i)\bas an AI\b|\bas a (?:large )?language model\b|\bknowledge cut-?off\b|"
                             r"\bas of my last (?:update|training)\b|\bI (?:cannot|can't|do not|don't) (?:access|browse)\b|"
                             r"\bhere(?: is|'s) (?:the|a|your) (?:revised|updated|rewritten|polished|improved|edited)\b|"
                             r"\b(?:based on|from) (?:the|your) (?:provided|uploaded|attached) (?:materials?|data|documents?|"
                             r"files?|information|text)\b|\byou (?:provided|uploaded|requested)\b|\blet me know\b|"
                             r"\bI hope (?:this|it) helps\b|\bfeel free to\b"),
    ("placeholder", r"(?i)\[(?:insert|add|placeholder|TODO|TBD|your|author name|citation needed)[^\]]{0,30}\]|"
                    r"\bTODO\b|\bTBD\b|lorem ipsum|\bYour Name\b|\b(?:University|Department) of XX?X?\b"),
    ("emoji", "[\U0001F300-\U0001FAFF\u2600-\u26FF\u2705\u274C\u2728\u2757\u2B50]"),
]
MD_RESIDUE = r"\*\*[^*\n]+\*\*|^#{1,6}\s|```"
ZH_LINKS = r"^(?:此外|另外|同时|与此同时|因此|然而|而且|并且|值得注意的是|需要指出的是|总之|综上)"
EN_REGISTER = [
    ("contraction", r"\b(?:don't|doesn't|can't|won't|isn't|aren't|it's|that's|we're|didn't|wasn't)\b"),
    ("stacked hedge", r"\b(?:may potentially|could possibly|might possibly|may perhaps|seems to suggest|appears to indicate)\b"),
    ("absolute claim", r"\b(?:prove[sd]?|for the first time|unprecedented|undoubtedly|clearly shows)\b"),
]
EN_AI = [
    ("empty safe word", r"\b(?:delve[sd]?|pivotal|crucial|underscores?|showcases?|intricate|tapestry|realm|"
                        r"meticulous(?:ly)?|"
                        r"seamless(?:ly)?|leverag(?:e|es|ed|ing)|harness(?:es|ed|ing)?|groundbreaking|game-changer|"
                        r"plays? an? (?:crucial|vital|pivotal|key|important) role|in the realm of|a testament to|"
                        r"valuable insights?|significant implications|a wide (?:range|variety) of|paves? the way)\b"),
    ("symmetric build-up", r"\bnot only\b[^.]{1,60}\bbut also\b|\bon the one hand\b|"
                           r"\bfrom [^.,]{1,25} to [^.,]{1,25},? and "
                           r"(?:even|ultimately|finally)\b|\bfirst(?:ly)?,[^.]*\. [^.]*\bsecond(?:ly)?,"),
    ("over-smooth", r"\bit is worth noting\b|\bit should be noted\b|\bnotably,|\bimportantly,|"
                    r"\bthis matters because\b|\blet that sink in\b|\bat its core\b|"
                    r",\s*(?:highlighting|underscoring|showcasing|emphasizing|reflecting|fostering|"
                    r"demonstrating|ensuring)\s+(?:the|its|their|a|an)\b"),
    ("assistant voice", r"\bin this section,? we will\b|\blet us\b|\bin summary\b|\bin conclusion\b|\boverall,|"
                        r"\bwe hope\b|\bthis highlights\b|\bit is important to note\b|\bas we can see\b"),
]
EN_LINKS = r"^(?:Moreover|Furthermore|Additionally|In addition|However|Therefore|Thus|Consequently|Notably|" \
           r"Importantly|" \
           r"Overall|Meanwhile)\b"


def mask_direct_quotes(text):
    """Blank out verbatim direct-quote interiors (preserving string length/offsets) so prose/AI-tell checks
    do not alter or flag quoted source sentences while short scare-quoted phrases remain visible to Z5/E3."""
    def _blank(m):
        s = m[0]
        return s[0] + (" " * (len(s) - 2)) + s[-1]
    masked = re.sub(r"“[^“”\n]{8,}”|“[^“”\n]*[，。；：！？][^“”\n]*”", _blank, text)
    return re.sub(r'"[^"\n]{12,}"|"[^"\n]*[,.;:!?][^"\n]*"', _blank, masked)


def ctx(text, m, n=14):
    return "…" + text[max(0, m.start() - n): m.end() + n].replace("\n", " ") + "…"


def check_language(items, lang, R, tex=False, md=False):
    for kind, t, w in items:
        if kind in ("p", "cap", "h"):
            check_giveaways(t, w, R, md)
        if kind == "h":
            if re.search(r"[?？]$", t) or re.search(r"[。.]$", t):
                R.add("FAIL", "H1", w, f"heading is a question or sentence: {t}")
            if re.search(r"[，,、；;：:！!]", t):
                R.add("WARN", "H1", w, f"punctuation in heading: {t}")
            if lang == "zh" and len(t) > 25 or lang == "en" and len(t.split()) > 15:
                R.add("WARN", "H1", w, f"long heading: {t}")
        if kind not in ("p", "cap", "h"):
            continue
        if lang == "zh":
            check_zh_quotes(t, w, R, tex)
        elif not re.search(HAN, t):
            for m in re.finditer(r"[，。；：！？（）「」]", t):
                R.add("WARN", "E1", w, f"full-width punctuation in English text {ctx(t, m, 8)}")
        if kind == "h":
            continue
        unquoted = mask_direct_quotes(t)
        if lang == "zh":
            bare = CITE_GROUP.sub(lambda m: "（" + "x" * (len(m[0]) - 2) + "）", t)
            bare = re.sub(r"(?<=式)\s*\([\w.\-]+\)", lambda m: "x" * len(m[0]), bare)  # 式(2.1) is the usual form
            for m in re.finditer(rf"{HAN}[,;:?!(]|[)]{HAN}", bare):
                R.add("WARN", "Z1", w, f"half-width punctuation {ctx(t, m, 6)}")
            for code, rules in (("Z2", ZH_REGISTER), ("Z4", ZH_AI)):
                for name, pat in rules:
                    for m in re.finditer(pat, unquoted):
                        R.add("WARN", code, w, f"{name}「{m[0]}」{ctx(t, m)}")
            if not tex:  # Word and Markdown: Word adds the CJK–Latin gap itself, a typed space doubles it
                for m in re.finditer(rf"{HAN} +[\dA-Za-z$]|[\dA-Za-z%$] +{HAN}", t):
                    R.add("WARN", "Z3", w, f"space between Chinese and Latin/digits {ctx(t, m, 6)}")
            for m in re.finditer(rf"(?<![A-Za-z0-9.])\d+(?:\.\d+)?({UNITS})(?![A-Za-z0-9])", t):
                R.add("WARN", "Z3", w, f"number and unit without a space {ctx(t, m, 6)}")
        else:
            for code, rules in (("E1", EN_REGISTER), ("E2", EN_AI)):
                for name, pat in rules:
                    for m in re.finditer(pat, unquoted, re.I):
                        R.add("WARN", code, w, f"{name} '{m[0]}' {ctx(t, m)}")
        for m in re.finditer(r"显著|significant(?:ly)?", unquoted):
            near = unquoted[max(0, m.start() - 120): m.end() + 120]
            if not STATS.search(near):
                R.add("WARN", "S1", w, f"「{m[0]}」without a statistical test nearby {ctx(t, m)}")
        if kind == "cap" and lang == "zh" and t.rstrip().endswith("。"):
            R.add("WARN", "F2", w, f"Chinese caption ends with 。: {t[:30]}")
        if kind == "p" and re.match(r"^(资料来源|数据来源|来源)[：:]", t):
            R.add("WARN", "F2", w, f"separate source line; put the citation in the caption: {t[:30]}")
    check_smoothness(items, lang, R)
    check_labels(items, lang, R)


def check_giveaways(t, w, R, md):
    """G1: text that shows at a glance the writer did not write it (language.md §5)."""
    for name, pat in GIVEAWAY:
        for m in re.finditer(pat, t):
            R.add("FAIL", "G1", w, f"{name}「{m[0]}」{ctx(t, m)}")
    if not md:  # in the build_docx.py source **bold** and # headings are markup; in Word or LaTeX they are left over
        for m in re.finditer(MD_RESIDUE, t, re.M):
            R.add("FAIL", "G1", w, f"Markdown left in the text「{m[0][:12]}」{ctx(t, m)}")


def check_zh_quotes(t, w, R, tex):
    """Chinese quotes: full-width curly “ ” outside and ‘ ’ inside, paired and facing the right way."""
    for m in re.finditer(rf"{HAN}[\"']|[\"']{HAN}", t):
        R.add("FAIL", "Z1", w, f"straight quote in Chinese text {ctx(t, m)} → “ ” ‘ ’")
    if tex:
        for m in re.finditer(rf"``[^`']{{0,40}}{HAN}[^`']{{0,40}}''", t):
            R.add("FAIL", "Z1", w, f"LaTeX English quotes around Chinese text {ctx(t, m, 4)} → “ ”")
    for m in re.finditer(r"[「」『』]", t):
        R.add("WARN", "Z1", w, f"corner bracket {ctx(t, m, 6)} → “ ” ‘ ’")
    depth = 0
    for m in re.finditer(r"[“”‘]", t):
        if m[0] == "‘":
            if depth == 0 and re.search(HAN, t[m.end(): m.end() + 4]):
                R.add("WARN", "Z1", w, f"single quotes outside {ctx(t, m, 8)}: “ ” outside, ‘ ’ inside")
            continue
        if (m[0] == "“") == (depth == 1):
            R.add("FAIL", "Z1", w, f"unpaired or reversed quote {ctx(t, m, 8)}: “ opens, ” closes")
            depth = 0
            continue
        depth ^= 1
    if depth:
        R.add("FAIL", "Z1", w, f"“ never closed: {t[:24]}…")


def check_smoothness(items, lang, R):
    """Over-smooth prose: paragraphs that open with linking words, sentence after sentence."""
    links, split = (ZH_LINKS, r"(?<=[。！？；])") if lang == "zh" else (EN_LINKS, r"(?<=[.!?;])\s+")
    paras = [(t, w) for k, t, w in items if k == "p" and len(t) > 40]
    opening = [w for t, w in paras if re.match(links, t)]
    if len(paras) >= 5 and len(opening) >= 0.3 * len(paras):
        R.add("WARN", "Z4" if lang == "zh" else "E2", "", f"过度顺滑: {len(opening)} of {len(paras)} paragraphs open "
              "with a linking word; let the content carry the logic")
    for t, w in paras:
        n = sum(bool(re.match(links, s.strip())) for s in re.split(split, t))
        if n >= 3:
            R.add("WARN", "Z4" if lang == "zh" else "E2", w, f"过度顺滑: {n} sentences open with a linking word: "
                  f"{t[:24]}…")


def check_labels(items, lang, R):
    """Z5 / E3 labels: a gloss repeated after the first use (FAIL), short phrases in quotes with no source in the
    paragraph or quoted again (WARN), words joined by dashes (WARN). The abstract and the body count apart."""
    zh = lang == "zh"
    code = "Z5" if zh else "E3"
    glosses, quoted, sourced = {}, {}, set()
    for kind, t, w in items:
        if kind != "p":
            continue
        scope = "abstract" if not w or w.strip().lower() in ABSTRACT else "body"
        for m in re.finditer(ZH_GLOSS if zh else EN_GLOSS, t):
            if re.search(YEAR, m[1]) or re.fullmatch(UNITS + r"|[a-z]", m[1]):
                continue
            for tok in re.split(r"\s*[，,；;]\s*", m[1]):
                glosses.setdefault((scope, tok.lower()), []).append(w)
        for m in re.finditer(ZH_QUOTED if zh else EN_QUOTED, t):
            if not zh and len(m[1].split()) > 4:
                continue
            key = m[1] if zh else m[1].lower().rstrip("s")
            quoted.setdefault((scope, key), []).append((t, w, m))
            if CITED.search(t):
                sourced.add(key)
        for m in re.finditer(ZH_JOINED if zh else EN_JOINED, t):
            R.add("WARN", code, w, f"words joined by a dash「{m[0]}」{ctx(t, m, 8)}: keep it only for ranges, "
                  "start and end points, model names or a compound the field uses; otherwise write the relation out")
    for (scope, tok), where in glosses.items():
        if len(where) > 1:
            R.add("FAIL", code, where[1], f"gloss「{tok}」given {len(where)} times in the {scope}: give the English "
                  "name or abbreviation once at first use, then write the short form alone")
    for (scope, key), hits in quoted.items():
        t, w, m = hits[0]
        if key not in sourced:
            R.add("WARN", code, w, f"phrase in quotes「{m[1]}」with no source in the paragraph {ctx(t, m)}: use the "
                  "term the literature uses and cite it, or describe the thing itself")
        for t, w, m in hits[1:]:
            R.add("WARN", code, w, f"「{m[1]}」quoted again {ctx(t, m)}: quote a term once, then write it plain")
