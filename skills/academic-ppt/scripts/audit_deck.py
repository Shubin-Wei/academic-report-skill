#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""audit_deck.py — 学术 PPT 质量审计(学术 PPT skill 自检用)

用法:
  python audit_deck.py deck.pptx
  python audit_deck.py deck.pptx --fonts 微软雅黑 Arial "Times New Roman"

退出码: 0=全部通过(允许 WARN), 1=存在 FAIL, 2=参数/文件错误
检查项(对应 SKILL.md 红线与 references/design-and-figures.md; 字号与第 3 节一致):
  F1  正文内部细线(<1pt 且长度>2in; 放行页眉分隔横线(学校模板常有)与图片边框)
  F2  左细竖条 + 右侧填充/描边矩形框(AI 卡片样式; FAIL)
  F3  同一卡片构图连续 3 页(同页 >=3 个近似同尺寸填充矩形, 排除带箭头的流程图; FAIL)
  F4  大数字 KPI 贴片(内容页 >=28pt 独立百分比/数量大数字; FAIL)
  F5  信息失衡(有图却既无标题论断也无任何文字 FAIL; 纯文字堆砌 WARN)
  F6  备注讲稿缺失或过短(FAIL)
  F7  字号下限: 页脚 <10 FAIL; 眉标与标题区 <12 FAIL; 表格 <12 FAIL, <16 WARN;
      正文 <12 FAIL, <20 WARN(图上 16-19 pt 的短标签和图题除外)
  F8  归一化字体族(<=3 种, 越界 FAIL / 不在白名单 WARN)
  F9  有效字数(中文 >200 FAIL / >120 WARN; 英文 120 / 70 词; 结论页放宽 1.5 倍)
  F10 几何与图像(图片拉伸 FAIL / 画布越界 FAIL / 残留占位符 FAIL / 非 16:9 WARN)
  F11 标题: 超过两行、过泛话题词、或连续 ≥4 页全为整句结论导致公式化(WARN)
  F12 页脚引用不是"作者 (年份)"、含 [1]/页码/图号、屏上写"作者认为/注："、中文句混用半角 ?/!(WARN)
  F13 AI 味与口语化: emoji(FAIL); 渐变、阴影、深色底(WARN); 空话套话(屏上与讲稿, WARN);
      "显著"而无统计检验语境(WARN); "短标签：长短相近的整句"对称排比 >=3 条(WARN);
      屏上口语化/讲稿腔("这条/这个/……了吗/我们可以看到/研究人员……", WARN);
      页底宽/居中 >=20 pt 粗体句、主体区过多粗体大字块、中圆点 · 高频拼接(豁免物理单位如 m·K)、静态重复顶栏、
      顶栏步骤条与校徽冲突、论文式 (a)/(b) 子图编号、默认小圆点 "•" 或千篇一律同行加粗短词分点、
      跨页同位重复内容块(每页或连续多页在相同位置反复出现同类型/同构内容, WARN)
  F14 文本框重叠、后置图片遮字风险、文字溢出、图文水平空沟(>1.4 in)、右栏下方死白(>=1.8 in)、
      跨页指向"对应上/下页框"、图下超长注脚(>48字)、底注紧贴页脚、表头单字折行(WARN)
  F15 引用: 页脚和图下小字(<=16 pt)里的"作者 (年份)"与参考文献页一一对应(按作者姓氏和年份匹配);
      et al/等人/外文作者混写"等" 等写法(WARN)
  F16 大字下方的小字说明，区分重复导语与必要读图标记 (WARN)
  F17 细长图投影风险: 主体区内横向较宽但高度不足的图片 (WARN，需人眼复核)
  F18 示例残留、假人名/内部协作元标签("成员A""（本部分）""衔接第×部分""课堂展示")、封面多日日期区间或信息留空(WARN)
  F19 非有限数值与未展开占位符: 屏上、表格或备注中的 NaN/±Inf(可用 --allow-nan 豁免)及未展开的 {var} 格式串(FAIL);
      以及当前页所用母版/版式组合对象里残留的"单击添加您的标题"等提示文字(FAIL)
  F20 露馅(屏上与讲稿, FAIL): 对话残留("根据您提供的资料""以下是修改后的""as an AI""let me know")、
      未填的占位("[此处插入图]""××大学""TODO")、讲稿里的时长和动作提示("（约 60 秒）""[停顿]""演讲者提示")、
      没转换的 Markdown 标记(** == #)

只覆盖上面这些格式和文字检查; 论证是否成立、数字是否有出处, 要靠出处核对和换一双眼睛的审阅。
"""
import argparse
import json
import re
import sys
from lxml import etree
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN

EMU_IN = 914400.0

FONT_ALIASES = {
    'microsoft yahei': '微软雅黑',
    'microsoft yahei ui': '微软雅黑',
    '微软雅黑': '微软雅黑',
    'simsun': '宋体',
    '宋体': '宋体',
    'nsimsun': '宋体',
    '新宋体': '宋体',
    'simhei': '黑体',
    '黑体': '黑体',
    'noto sans cjk sc': '思源黑体',
    'source han sans cn': '思源黑体',
    '思源黑体': '思源黑体',
    'arial': 'Arial',
    'times new roman': 'Times New Roman',
    'calibri': 'Calibri',
    'helvetica': 'Helvetica',
    'kaiti': '楷体',
    '楷体': '楷体',
    'stkaiti': '楷体',
    'cambria math': 'Cambria Math',
}

DEFAULT_FONTS = ['微软雅黑', 'Arial', 'Times New Roman', '宋体', '思源黑体', 'Calibri']
IGNORE_THEME_FONTS = {'+mn-ea', '+mn-lt', '+mn-cs', '+mj-ea', '+mj-lt', '+mj-cs', 'cambria math'}

CITE_BAD_RE = re.compile(r'(截取|转载|CC[ -]BY|Fig\.?\s*\d|图\s*\d|et al\.,\s*\d{4}\s*,|'
                         r'\[\d+\]|第\s*\d+\s*页|'
                         r'\d+\s*\(\d+\)\s*[:：]\s*\d+|doi[:.]|https?://)', re.I)
SCREEN_BAD_RE = re.compile(r'(作者认为|作者解释|^注[:：])')
CN_HALF_PUNCT_RE = re.compile(r'[\u4e00-\u9fff][?!]')
EMOJI_RE = re.compile('[\U0001F300-\U0001FAFF\u2600-\u26FF\u2B50\u2B55]')
SIGNIF_RE = re.compile(r'(显著|\bsignificant(ly)?\b)', re.I)
STATS_RE = re.compile(r'(p\s*[<=≤]|统计|检验|置信|显著性水平|方差分析|statistic|\btest\b|confidence|ANOVA|t-test)', re.I)
BUZZ_RE = re.compile(r'(赋能|破局|闭环|抓手|范式革新|深度融合|全方位|多维度|飞速发展|日新月异|'
                     r'展望未来|持续深耕|助力|底层逻辑|颠覆性|一站式|全链路|'
                     r'\bempower\w*|\bleverag\w*|\bsynerg\w*|cutting-edge|game-chang\w*|revolutioni[sz]\w*|'
                     r'paradigm shift|\bseamless\w*|\bunlock\w*|\bdelve\w*|\bholistic\w*)', re.I)
CITE_RE = re.compile(r"([A-Z][A-Za-z'’\-]+(?:\s+(?:et al\.|and|&)(?:\s+[A-Z][A-Za-z'’\-]+)?)?|[\u4e00-\u9fff]{2,8}?(?:等|和[\u4e00-\u9fff]{2,4})?)"
                     r"\s*\((\d{4}[a-z]?(?:\s*,\s*\d{4}[a-z]?)*)(?:\s*,\s*p\.\s*\d+)?\)")
RESIDUE_RE = re.compile(r'(示例甲|示例乙|Example et al\.|Shiyi et al\.|题名\[J\]|期刊名|Journal Name|Presenter Name|某某)')
ZH_CHROME_RE = re.compile(r'(?:汇报人|报告人|主讲人|汇报提纲|敬请批评指正|谢谢聆听|感谢聆听|单击此处添加|^(?:目录|参考文献)$)', re.M)
META_LABEL_RE = re.compile(
    r'(成员\s*[A-Za-z0-9甲乙丙丁]|[（(]\s*(?:本部分|本节|当前部分|第[一二三四五六七八九十\d]+部分主讲[^)）]*)\s*[)）]'
    r'|衔接第[一二三四五六七八九十\d]+部分|(?:期末|课程)?文献精读与课堂展示|课堂展示(?:汇报)?)'
)
DATE_RANGE_RE = re.compile(
    r'(\d{1,2}\s*[–—\-~～]\s*\d{1,2}\s*日|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2}\s*[–—\-]\s*\d{1,2}\b)',
    re.I,
)
EMPTY_COVER_FIELD_RE = re.compile(
    r'^(?:汇报人|报告人|主讲人|汇报小组|作者|单位|学院|日期|Presenter|Author|Affiliation|Date)\s*[:：]\s*$',
    re.I,
)
CROSS_SLIDE_REF_RE = re.compile(
    r'(对应[上下]页|见[上下]页|[上下]页.{0,6}(?:虚线框|红框|绿框|橙框|方框|位置)|示[上下]页.{0,6}(?:位置|对比))'
)
SUBFIG_LABEL_RE = re.compile(r'^\s*[（(][a-hA-H][）)](?:\s|$)')
COLLOQUIAL_SCREEN_RE = re.compile(
    r'(这条|这个|那个|这张图|这幅图|这里(?:可以|能)看到|我们可以看到|大家可以看'
    r'|了吗[？?]|呢[？?]|研究人员(?:对比|发现|采用|分析|通过|认为))'
)
ASSERTION_HEAD_RE = re.compile(
    r'(?:[，,].{4,}|(?:支持|表明|指示|显示|说明|导致|出现|仍有|保留|降低|约为|达到|更高|更低|更大|更弱|更快|更强|显著|主因|驱动|控制))'
)
UNIT_MIDDOT_RE = re.compile(r'(?<=[A-Za-z0-9°℃µΩ])·(?=[A-Za-z])')
CITE_STYLE_RE = re.compile(r"(et al(?!\.)|et\. al|等人|[A-Z][A-Za-z'’\-]+\s*等(?=\s*[\(（])|[A-Z][a-z]+ et al\.,\s*\d{4})")
LABEL_SENTENCE_RE = re.compile(r'^\s*[^:：\s]{2,8}[:：]\s*(\S.{14,})$')
A_NS = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
KPI_NUM_RE = re.compile(r'^[≈~<>±]?\s*\d[\d.,]*\s*[%+×xX万亿元人家个项倍]?$')
DIVIDER_KW_RE = re.compile(r'^(目录|汇报目录|汇报提纲|提纲|CONTENTS|Outline|谢谢.*|致谢|感谢.*|.*批评指正.*|Backup|The end!?|'
                           r'Thank you.*|Thanks!?|Questions\??)$', re.I)
BACKUP_NOTES_RE = re.compile(r'^\s*(\[≤ \d+:\d{2}\]\s*)?(备用|Backup)', re.I)
# F20 giveaways (script-and-citations.md 一.6): traces of a chat, a generator or a template on screen or in the notes
GIVEAWAY_RE = re.compile(
    r'(根据(?:您|你)|按照?(?:您|你)的|(?:您|你)(?:提供|给出|上传|发来|要求)的?|'
    r'(?:根据|按照)(?:所|你|您)?提供的(?:资料|材料|文件|内容|信息)|以下是(?:修改|修订|润色|改写|整理|生成|撰写|完善|优化)后?的|'
    r'希望[^。]{0,8}对(?:你|您)有所?帮助|(?:可以|请|随时)告诉我|作为(?:一个|一名)?(?:AI|人工智能|语言模型|大模型|助手)|'
    r'知识截止|截至我(?:的|所)|我(?:无法|不能)(?:访问|浏览|联网|查看原文)|'
    r'\[(?:此处|在此|插入|请|待|TODO|TBD)[^\]]{0,20}\]|【[^】]{0,20}(?:插入|此处|待补|待填|请填|替换)[^】]{0,20}】|'
    r'此处(?:可|应|需|请)?(?:插入|补充|添加|放置|填写|替换)|待(?:补充|填写)|'
    r'(?<![A-Za-z])(?:XXX?|xxx?|××+)(?:大学|学院|学校|公司|市|省|县|老师|同学|年|月|日)|'
    r'(?:虚构|编造)的?数据|'
    r'演讲者提示|讲稿[：:]|Speaker notes?:|'
    r'\[(?:停顿|指向|翻页|点击|pause|click)[^\]]{0,12}\]|'
    r'\*\*[^*\n]+\*\*|==[^=\n]+==|^#{1,6}\s|'
    r'\bas an AI\b|\bas a (?:large )?language model\b|\bknowledge cut-?off\b|\bas of my last (?:update|training)\b|'
    r'\bI (?:cannot|can\'t|do not|don\'t) (?:access|browse)\b|'
    r'\bhere(?: is|\'s) (?:the|a|your) (?:revised|updated|rewritten|polished|improved|edited)\b|'
    r'\b(?:based on|from) (?:the|your) (?:provided|uploaded|attached) (?:materials?|data|documents?|files?|information|text)\b|'
    r'\byou (?:provided|uploaded|requested)\b|\blet me know\b|\bI hope (?:this|it) helps\b|\bfeel free to\b|'
    r'\[(?:insert|add|placeholder|TODO|TBD|your|author name)[^\]]{0,30}\]|\bTODO\b|\bTBD\b|\bYour Name\b|'
    r'\b(?:University|Department) of XX?X?\b)',
    re.I | re.M,
)
TIMING_CUE_RE = re.compile(r'[(（]\s*(?:约|about|~)?\s*\d+\s*(?:秒|分钟|s|sec|min)\s*[)）]', re.I)  # notes only
PLACEHOLDER_RE = re.compile(r'(Title in here|Click to add|Lorem ipsum|单击此处添加|单击添加|点击此处添加|点击添加|输入标题)', re.I)
NONFINITE_RE = re.compile(r'(?<![A-Za-z])(?:[+-]?nan(?![A-Za-z])|[+-]inf(?![A-Za-z])|(?<=[=≈≤≥(\s])inf(?![A-Za-z]))', re.I)
UNEXPANDED_FMT_RE = re.compile(r'\{[A-Za-z_][A-Za-z0-9_]*(?::[^{}]+)?\}')
CJK_RE = re.compile(r'[\u4e00-\u9fff]')
EN_WORD_RE = re.compile(r'[A-Za-z0-9]+(?:[.\-/][A-Za-z0-9]+)*')


def safe_shape_type(sh):
    try:
        return sh.shape_type
    except Exception:
        return None


def iter_shapes(shapes):
    for sh in shapes:
        yield sh
        if safe_shape_type(sh) == MSO_SHAPE_TYPE.GROUP:
            yield from iter_shapes(sh.shapes)


def normalize_font(name):
    if not name:
        return None
    s = name.strip()
    if s.lower() in IGNORE_THEME_FONTS:
        return None
    s = re.sub(r'\s+(Bold|Italic|Regular|Light|Medium|Semibold|Demibold|Heavy|Black|Thin)(\s+(Italic|Regular))?$', '', s, flags=re.I)
    s = re.sub(r'\s+CN\s+(Regular|Bold|Medium|Light)$', '', s, flags=re.I)
    key = s.lower()
    return FONT_ALIASES.get(key, s)


def run_fonts(run):
    names = []
    f = run.font
    if f.name:
        nf = normalize_font(f.name)
        if nf:
            names.append(nf)
    rPr = run._r.find('{http://schemas.openxmlformats.org/drawingml/2006/main}rPr')
    if rPr is not None:
        for tag in ('latin', 'ea', 'cs'):
            el = rPr.find('{http://schemas.openxmlformats.org/drawingml/2006/main}' + tag)
            if el is not None and el.get('typeface'):
                nf = normalize_font(el.get('typeface'))
                if nf:
                    names.append(nf)
    return names


def effective_words(text):
    if not text:
        return 0
    cjk = len(CJK_RE.findall(text))
    no_cjk = CJK_RE.sub(' ', text)
    en = len(EN_WORD_RE.findall(no_cjk))
    return cjk + en


def is_line_on(sh):
    try:
        return sh.line.fill.type == 1
    except Exception:
        return False


def is_fill_on(sh):
    try:
        return sh.fill.type == 1
    except Exception:
        return False


def is_arrow_or_connector(sh):
    st = safe_shape_type(sh)
    if st == MSO_SHAPE_TYPE.LINE:
        return True
    nm = (sh.name or '').lower()
    if 'arrow' in nm or '箭头' in nm or 'connector' in nm or '连接' in nm:
        return True
    try:
        auto_t = str(sh.auto_shape_type)
        if 'ARROW' in auto_t:
            return True
    except Exception:
        pass
    return False


def y_overlap_ratio(top1, h1, top2, h2):
    ov = min(top1 + h1, top2 + h2) - max(top1, top2)
    if ov <= 0 or min(h1, h2) <= 0:
        return 0.0
    return ov / min(h1, h2)


def cluster_rects(rects, tol_in=0.08):
    clusters = []
    for w, h in rects:
        placed = False
        for cl in clusters:
            cw, ch, cnt = cl[0], cl[1], cl[2]
            if abs(w - cw) <= tol_in and abs(h - ch) <= tol_in:
                cl[2] = cnt + 1
                placed = True
                break
        if not placed:
            clusters.append([w, h, 1])
    return clusters


CJK_WIDE_RE = re.compile(r'[\u2E80-\u9FFF\uF900-\uFAFF\uFF00-\uFFEF\u3000-\u303F]')


def _text_width_pt(text, size):
    """Rough rendered width: CJK and full-width characters one em, other characters 0.55 em."""
    wide = len(CJK_WIDE_RE.findall(text))
    return (wide + 0.55 * (len(text) - wide)) * size


def overlap_and_overflow(slide, warn):
    """F14: text boxes that overlap each other, and text that needs more room than its box (an estimate)."""
    # Compare only siblings: grouped children may use another coordinate system.
    # Shapes in the XML are in back-to-front order. Labels on top of images are intentional.
    earlier_text = []
    for sh in slide.shapes:
        if sh.width is None or sh.height is None or sh.rotation:
            continue
        x, y, w, h = [(v or 0) / EMU_IN for v in (sh.left, sh.top, sh.width, sh.height)]
        if safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE:
            for tx, ty, tw, th, label in earlier_text:
                ix = min(x + w, tx + tw) - max(x, tx)
                iy = min(y + h, ty + th) - max(y, ty)
                if ix > 0 and iy > 0 and ix * iy >= 0.20 * tw * th:
                    warn(f'后置图片 {sh.name} 可能遮住文字“{label}”，检查渲染和图层顺序')
        elif sh.has_text_frame and sh.text.strip() and w > 0 and h > 0:
            earlier_text.append((x, y, w, h, sh.text.strip()[:16]))

    boxes = []
    for sh in iter_shapes(slide.shapes):
        if not sh.has_text_frame or not sh.text_frame.text.strip() or sh.width is None:
            continue
        x, y, w, h = [(v or 0) / EMU_IN for v in (sh.left, sh.top, sh.width, sh.height)]
        boxes.append((x, y, w, h, sh.text_frame.text.strip()[:16]))
        tf = sh.text_frame
        avail_w = w * 72 - ((tf.margin_left or 0) + (tf.margin_right or 0)) / 12700
        need_h = 0.0
        for p in tf.paragraphs:
            size = next((r.font.size.pt for r in p.runs if r.font.size), None) or (p.font.size.pt if p.font.size else 18)
            text = ''.join(r.text for r in p.runs)
            width = _text_width_pt(text, size)
            if tf.word_wrap is False:
                if width > avail_w * 1.05:
                    warn(f'文字比文本框宽(不换行): "{text[:16]}"')
                lines = 1
            else:
                lines = max(1, -(-width // max(avail_w, 1)))
            spacing = p.line_spacing if isinstance(p.line_spacing, float) else 1.0
            need_h += lines * size * 1.2 * spacing + (p.space_after.pt if p.space_after else 0)
        if need_h > h * 72 * 1.15 + 6:
            warn(f'文字可能溢出文本框(约需 {need_h / 72:.2f} in, 框高 {h:.2f} in): "{tf.text.strip()[:16]}"')
    for a in range(len(boxes)):
        for b in range(a + 1, len(boxes)):
            x1, y1, w1, h1, t1 = boxes[a]
            x2, y2, w2, h2, t2 = boxes[b]
            ix = min(x1 + w1, x2 + w2) - max(x1, x2)
            iy = min(y1 + h1, y2 + h2) - max(y1, y2)
            if ix > 0.05 and iy > 0.05 and ix * iy > 0.15 * min(w1 * h1, w2 * h2):
                warn(f'文本框重叠: "{t1}" 与 "{t2}"')


def _est_text_height_in(tf, w_in):
    avail_w = w_in * 72 - ((tf.margin_left or 0) + (tf.margin_right or 0)) / 12700
    need_h = 0.0
    for p in tf.paragraphs:
        size = next((r.font.size.pt for r in p.runs if r.font.size), None) or (p.font.size.pt if p.font.size else 18)
        text = ''.join(r.text for r in p.runs)
        width = _text_width_pt(text, size)
        lines = 1 if tf.word_wrap is False else max(1, -(-width // max(avail_w, 1)))
        spacing = p.line_spacing if isinstance(p.line_spacing, float) else 1.15
        need_h += lines * size * 1.2 * spacing + (p.space_after.pt if p.space_after else 0)
    return need_h / 72.0


def wide_pic_text_gap(slide, sh_in, warn, top_min=1.35):
    """F14: detect (1) an accidental wide horizontal gutter (>1.4 in) between a left picture and right-hand body text,
    and (2) large bottom dead space (>=1.8 in) under a top-aligned right-hand text column beside tall/stacked left figures."""
    pics, texts, all_boxes = [], [], []
    for sh in slide.shapes:
        if sh.width is None or sh.height is None:
            continue
        x, y, w, h = [(v or 0) / EMU_IN for v in (sh.left, sh.top, sh.width, sh.height)]
        if w <= 0.1 or h <= 0.1 or y < top_min or y >= sh_in - 0.85:
            continue
        st = safe_shape_type(sh)
        all_boxes.append((x, y, w, h))
        if st == MSO_SHAPE_TYPE.PICTURE and w >= 2.0 and h >= 1.2:
            pics.append((x, y, w, h))
        elif sh.has_text_frame and not getattr(sh, 'has_table', False) and not is_fill_on(sh):
            t = sh.text_frame.text.strip()
            if w >= 2.0 and effective_words(t) >= 18:
                texts.append((x, y, w, h, t[:18], sh.text_frame))
    for tx, ty, tw, th, label, tf in texts:
        left_pics = [(px, py, pw, ph) for px, py, pw, ph in pics
                     if px + pw < tx and min(py + ph, ty + th) - max(py, ty) >= 0.8]
        if not left_pics:
            continue
        nearest_right = max(px + pw for px, _, pw, _ in left_pics)
        gap = tx - nearest_right
        if gap > 1.4:
            mid_occupied = any(
                bx + bw > nearest_right + 0.15 and bx < tx - 0.15
                and min(by + bh, ty + th) - max(by, ty) >= 0.3
                for bx, by, bw, bh in all_boxes
                if not (abs(bx - tx) < 0.05 and abs(by - ty) < 0.05)
            )
            if not mid_occupied:
                warn(f'图与右侧文字水平空沟过大({gap:.2f} in, "{label}"): 右栏起点请用 add_picture_fit 返回的 fig[0]+fig[2]+0.4 对齐，或放大左侧图片')
                return
        # Check bottom dead space on top-aligned right text column beside tall/stacked left figures
        pic_top = min(py for _, py, _, _ in left_pics)
        pic_bot = max(py + ph for _, py, _, ph in left_pics)
        if pic_bot - pic_top >= 3.2 and ty <= pic_top + 0.8 and tf.vertical_anchor in (None, MSO_ANCHOR.TOP):
            est_bot = ty + _est_text_height_in(tf, tw)
            dead = pic_bot - est_bot
            below_occupied = any(
                bx >= tx - 0.3 and by >= est_bot - 0.1 and by < pic_bot + 0.2
                for bx, by, bw, bh in all_boxes
                if not (abs(bx - tx) < 0.05 and abs(by - ty) < 0.05)
            )
            if dead >= 1.8 and not below_occupied:
                warn(f'右栏文字下方留白过大(约 {dead:.1f} in, "{label}"): 短要点请垂直居中(anchor="m")，或左侧为上下双图时拆成两段分别与上下图对齐')
                return


def _box_text_info(sh):
    """(x, y, w, h, largest font size, paragraphs with text, has bullets) of a text box."""
    tf = sh.text_frame
    sizes = [r.font.size.pt for p in tf.paragraphs for r in p.runs if r.font.size]
    paras = [p for p in tf.paragraphs if p.text.strip()]
    bullets = any(p._p.find('.//' + A_NS + 'buChar') is not None for p in paras)
    x, y, w, h = [(v or 0) / EMU_IN for v in (sh.left, sh.top, sh.width, sh.height)]
    return x, y, w, h, max(sizes or [18]), paras, bullets


def thin_panels(slide, sw, sh_in):
    """F17: flag very shallow wide panels, ignoring header/footer art.
    Approximate display geometry only. A well-placed legend or time series can legitimately be this thin."""
    panels = []
    for sh in slide.shapes:
        if safe_shape_type(sh) != MSO_SHAPE_TYPE.PICTURE or not sh.width or not sh.height:
            continue
        top, w, h = [(v or 0) / EMU_IN for v in (sh.top, sh.width, sh.height)]
        if top < 0.14 * sh_in or top + h > 0.95 * sh_in:
            continue
        if w >= sw * 0.55 and h <= sh_in * 0.15 and w >= h * 7:
            panels.append((sh.name, h / sh_in))
    return panels


def small_line_under_big(slide, warn):
    """F16: a short line of smaller type right under a large line and aligned with it: a subtitle or lead-in under
    the headline, or a grey explanation under each outline entry or conclusion. Figure labels and qualifications may be necessary."""
    boxes = [_box_text_info(sh) for sh in iter_shapes(slide.shapes)
             if sh.has_text_frame and sh.text_frame.text.strip() and sh.width is not None]
    for x1, y1, w1, h1, s1, p1, _ in boxes:
        if s1 < 24:
            continue
        for x2, y2, w2, h2, s2, p2, bul in boxes:
            if bul or len(p2) != 1 or s2 > 0.85 * s1 or len(p2[0].text.strip()) > 60:
                continue
            aligned = abs(x1 - x2) < 0.3 or abs((x1 + w1 / 2) - (x2 + w2 / 2)) < 0.3
            if aligned and -0.1 <= y2 - (y1 + h1) <= 0.35 and w2 >= 0.5 * w1:
                warn(f'检查大字下方的短句("{p2[0].text.strip()[:20]}")，删重复导语，保留必要的读图标签或限制')
                return


def _detect_repeated_slots(slot_records, content_slide_ids, sw_in, sh_in):
    """F13: detect recurring same-position body text/box slots across content slides (strong AI-template look)."""
    n_content = len(content_slide_ids)
    if n_content < 3 or not slot_records:
        return []
    pos_map = {sid: idx for idx, sid in enumerate(content_slide_ids)}
    clusters = []
    for sid, sx, sy, sw_box, sh_box, filled, sz_tier, is_strip, sample in slot_records:
        placed = False
        for cl in clusters:
            if filled != cl['filled'] or sz_tier != cl['sz_tier'] or is_strip != cl['is_strip']:
                continue
            y_tol = 0.55 if (is_strip and sy >= sh_in - 2.0 and cl['y'] >= sh_in - 2.0) else 0.45
            w_ok = abs(sw_box - cl['w']) <= 1.10 or (sw_box >= sw_in * 0.65 and cl['w'] >= sw_in * 0.65)
            h_ok = abs(sh_box - cl['h']) <= (0.45 if is_strip else 1.00)
            if abs(sx - cl['x']) <= 0.50 and abs(sy - cl['y']) <= y_tol and w_ok and h_ok:
                cl['slides'].setdefault(sid, sample)
                placed = True
                break
        if not placed:
            clusters.append({
                'x': sx, 'y': sy, 'w': sw_box, 'h': sh_box,
                'filled': filled, 'sz_tier': sz_tier, 'is_strip': is_strip,
                'slides': {sid: sample},
            })

    out = []
    reported = set()
    for cl in sorted(clusters, key=lambda c: (-len(c['slides']), c['y'], c['x'])):
        slides = sorted(cl['slides'].keys())
        if len(slides) < 3:
            continue
        positions = [pos_map[sid] for sid in slides if sid in pos_map]
        max_streak = cur = 1 if positions else 0
        for prev_p, cur_p in zip(positions, positions[1:]):
            cur = cur + 1 if cur_p == prev_p + 1 else 1
            if cur > max_streak:
                max_streak = cur
        is_hit = (
            (len(slides) >= 4 and (max_streak >= 4 or len(slides) >= 0.5 * n_content))
            or (len(slides) == n_content)
        )
        if not is_hit:
            continue
        if cl['y'] >= sh_in - 2.0 and cl['is_strip']:
            region = '页底区'
        elif cl['x'] >= sw_in * 0.48:
            region = '右侧区'
        elif cl['x'] + cl['w'] <= sw_in * 0.52:
            region = '左侧区'
        else:
            region = '主体同位置'
        key = (region, tuple(slides))
        if key in reported:
            continue
        reported.add(key)
        pages_str = (
            f'{slides[0]}–{slides[-1]}'
            if slides[-1] - slides[0] + 1 == len(slides)
            else ','.join(map(str, slides))
        )
        sample = cl['slides'][slides[0]]
        out.append(
            f'[页{pages_str}] {len(slides)} 页在{region}({cl["x"]:.1f},{cl["y"]:.1f} in)反复出现同位同构内容块(如"{sample}")，'
            '易显 AI 模板味: 内容区构图与辅助内容应随本页证据变化，避免每页相同位置塞入同类内容（同坐标连续对照或逐步揭示除外）'
        )
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('pptx')
    ap.add_argument('--fonts', nargs='*', default=DEFAULT_FONTS)
    ap.add_argument('--allow-nan', action='store_true', help='豁免教学材料中有意出现的 NaN/Inf 文本')
    ap.add_argument('--json', action='store_true', help='以 JSON 格式输出审计结果')
    a = ap.parse_args()
    whitelist = {normalize_font(fn) or fn for fn in a.fonts}
    try:
        prs = Presentation(a.pptx)
    except Exception as e:
        print(f'无法打开文件: {e}')
        return 2

    sw_in = (prs.slide_width or 0) / EMU_IN
    sh_in = (prs.slide_height or 0) / EMU_IN

    fails, warns = [], []
    if sw_in > 0 and sh_in > 0 and abs((sw_in / sh_in) - (16.0 / 9.0)) > 0.05:
        warns.append(f'[全片] 画布比例为 {sw_in:.2f}×{sh_in:.2f} in ({sw_in/sh_in:.2f}), 建议使用 16:9 (13.33×7.5 in)')

    all_fonts = {}
    citations, ref_entries = {}, []
    deck_text = ' '.join(sh.text_frame.text for sl in prs.slides for sh in iter_shapes(sl.shapes) if sh.has_text_frame)
    en = len(CJK_RE.findall(deck_text)) < 0.5 * len(EN_WORD_RE.findall(CJK_RE.sub(' ', deck_text)))
    words_warn, words_fail, head_max, head_min = (70, 120, 22, 4) if en else (120, 200, 36, 8)
    unit = '词' if en else '字'
    card_pages = {}
    middot_total = 0
    bullet_slides = []
    dash_slides = []
    inline_bold_slides = []
    kicker_seq = []
    headline_seq = []
    content_slide_ids = []
    slot_records = []
    total_slides = len(prs.slides)
    last_talk_slide = 0  # with a numbered list it is the conclusion page, whatever its headline says
    for i, s in enumerate(prs.slides, 1):
        notes = s.notes_slide.notes_text_frame.text if s.has_notes_slide else ''
        texts = [sh.text_frame.text.strip() for sh in iter_shapes(s.shapes) if sh.has_text_frame]
        if s._element.get('show') != '0' and not BACKUP_NOTES_RE.match(notes) \
                and not any(t.startswith(('参考文献', 'References')) for t in texts):
            last_talk_slide = i

    for i, s in enumerate(prs.slides, 1):
        P = lambda msg: fails.append(f'[页{i}] {msg}')
        W = lambda msg: warns.append(f'[页{i}] {msg}')

        # Collect slide texts early to classify cover / divider / thanks / conclusion
        slide_texts = []
        for sh in iter_shapes(s.shapes):
            if sh.has_text_frame:
                t = sh.text_frame.text.strip()
                if t:
                    slide_texts.append(t)
        joined_text = ' '.join(slide_texts)
        # A full-width banner contains navigation, even when its type is larger than the assertion.
        banner_end = max(((obj.top + obj.height) / EMU_IN for obj in s.shapes
                          if safe_shape_type(obj) == MSO_SHAPE_TYPE.AUTO_SHAPE
                          and obj.top == 0 and (obj.width or 0) >= 0.98 * sw_in * EMU_IN
                          and 0.4 <= (obj.height or 0) / EMU_IN <= 0.8), default=0)
        # Excerpts can begin on a numbered content slide: a banner or a page number in the footer marks one.
        page_number = any(sh.has_text_frame and sh.text_frame.text.strip().isdigit()
                          and (sh.top or 0) / EMU_IN >= sh_in - 0.65 for sh in iter_shapes(s.shapes))
        is_cover = i == 1 and not banner_end and not page_number
        # In header_style="clean" there is no top banner and the headline starts around y = 0.30, evidence at 1.40.
        is_clean_header = (not banner_end) and any(
            sh.has_text_frame and sh.text_frame.text.strip()
            and 0.18 <= (sh.top or 0) / EMU_IN <= 0.50
            and max([r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size] or [0]) >= 22
            for sh in iter_shapes(s.shapes)
        )
        header_end = 1.35 if is_clean_header else 1.70
        body_start = 1.35 if is_clean_header else 1.65
        is_toc_or_thanks = (
            len(slide_texts) <= 14
            and any(DIVIDER_KW_RE.match(t.strip()) for t in slide_texts)
        )
        full_fill = any(safe_shape_type(sh) == MSO_SHAPE_TYPE.AUTO_SHAPE and is_fill_on(sh)
                        and (sh.width or 0) / EMU_IN > sw_in * 0.9 and (sh.height or 0) / EMU_IN > sh_in * 0.9
                        for sh in s.shapes)
        has_pic = any(safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE for sh in s.shapes)
        if full_fill and not has_pic and effective_words(joined_text) < 40:  # section divider or question page
            is_toc_or_thanks = True
        is_reference = any(t.strip().startswith(('参考文献', 'References')) for t in slide_texts)
        if is_reference:
            for sh in iter_shapes(s.shapes):
                if sh.has_text_frame and 1.35 <= (sh.top or 0) / EMU_IN < sh_in - 0.85:
                    ref_entries += [p.text.strip() for p in sh.text_frame.paragraphs if len(p.text.strip()) > 10]
        else:
            small_texts = [sh.text_frame.text.strip() for sh in iter_shapes(s.shapes) if sh.has_text_frame
                           and sh.text_frame.text.strip() and max([r.font.size.pt for p in sh.text_frame.paragraphs
                                                                   for r in p.runs if r.font.size] or [18]) <= 16]
            for t in small_texts:  # citations sit in the footer or under a figure, in small type
                for name, years in CITE_RE.findall(t):
                    key = re.split(r'\s+|等|和', re.sub(r'^(据|数据|照片|来自|引自)', '', name.strip()))[0]
                    for y in re.findall(r'\d{4}', years):
                        citations.setdefault((key, y), set()).add(i)
                if CITE_STYLE_RE.search(t):
                    W(f'引用写法: 外文作者用 "et al."(不写"等/等人")、中文用"等"、格式"作者 (年份)": "{t[:30]}"')
        head_texts = [sh.text_frame.text.strip() for sh in iter_shapes(s.shapes)
                      if sh.has_text_frame and (sh.top or 0) / EMU_IN < 1.7]
        numbered = sum(1 for sh in iter_shapes(s.shapes) if sh.has_text_frame
                       and re.fullmatch(r'[1-9]', sh.text_frame.text.strip()) and (sh.top or 0) / EMU_IN >= 1.3)
        is_conclusion = any(
            re.sub(r'^\d+[.、\s]+', '', t) in ('结论', '主要结论', '总结', '结论与展望', 'Conclusions', 'Conclusion', 'Summary')
            for t in head_texts
        ) or (i == last_talk_slide and numbered >= 2)

        # --- notes ---
        notes = ''
        if s.has_notes_slide and s.notes_slide.notes_text_frame is not None:
            notes = s.notes_slide.notes_text_frame.text.strip()
        is_backup = s._element.get('show') == '0' or bool(BACKUP_NOTES_RE.match(notes))
        min_notes = 8 if (is_cover or is_toc_or_thanks or is_backup) else 30
        if len(notes) < min_notes:
            P(f'备注缺失或过短({len(notes)}字 <{min_notes}):需要可以照着讲的讲稿')
        if not a.allow_nan and NONFINITE_RE.search(notes):
            P(f'备注出现非有限数值(NaN/Inf): "{NONFINITE_RE.search(notes).group(0)}"')
        if UNEXPANDED_FMT_RE.search(notes):
            P(f'备注有未展开的格式占位符: "{UNEXPANDED_FMT_RE.search(notes).group(0)}"')

        # Check non-placeholder shapes on the slide's active layout (e.g. grouped "单击添加您的标题")
        for lsh in iter_shapes(s.slide_layout.shapes):
            if getattr(lsh, 'is_placeholder', False) or not lsh.has_text_frame:
                continue
            lt = lsh.text_frame.text.strip()
            if lt and PLACEHOLDER_RE.search(lt):
                P(f'所用版式({s.slide_layout.name})残留提示文字: "{lt[:24]}"')
                break

        # --- per-slide scans ---
        body_words = 0
        non_header_words = 0
        big_title = False
        pics = 0
        tables = 0
        connectors = 0
        rects_for_grid = []
        narrow_vbars = []
        box_candidates = []
        small_body_sizes = {}
        header_titles = []
        oob_reported = False
        has_visual = any(safe_shape_type(x) == MSO_SHAPE_TYPE.PICTURE or getattr(x, 'has_table', False)
                         for x in iter_shapes(s.shapes))

        def scan_text_frame(tf, top_in, is_table=False):
            nonlocal body_words, non_header_words, big_title
            txt = tf.text.strip()
            if not txt:
                return
            if PLACEHOLDER_RE.search(txt):
                P(f'模板占位符未删除: "{txt[:24]}"')
            if not a.allow_nan and NONFINITE_RE.search(txt):
                P(f'屏上出现非有限数值(NaN/Inf): "{txt[:30]}"')
            if UNEXPANDED_FMT_RE.search(txt):
                P(f'屏上有未展开的格式占位符: "{UNEXPANDED_FMT_RE.search(txt).group(0)}"')
            if SCREEN_BAD_RE.search(txt):
                W(f'屏上不写"作者认为/作者解释/注：", 直接陈述: "{txt[:24]}"')

            is_footer_zone = (top_in >= sh_in - 0.85)
            is_nav_chrome = (banner_end > 0 and top_in < banner_end - 0.05) or (is_clean_header and top_in < 0.35 and ('›' in txt or len(txt) <= 8))
            is_header_zone = (top_in < header_end)

            w_cnt = effective_words(txt)
            if is_footer_zone and not is_table and CITE_BAD_RE.search(txt):
                W(f'页脚引用只写"作者 (年份)", 期刊/图号/改自/许可记在说明里: "{txt[:40]}"')
            if not is_footer_zone and not is_nav_chrome:
                body_words += w_cnt
            if not is_footer_zone and not is_header_zone:
                non_header_words += w_cnt

            for p in tf.paragraphs:
                p_sz = p.font.size.pt if p.font.size else None
                for r in p.runs:
                    r_txt = r.text.strip()
                    if not r_txt:
                        continue
                    for fn in run_fonts(r):
                        all_fonts[fn] = all_fonts.get(fn, 0) + 1
                    sz = r.font.size.pt if r.font.size else p_sz
                    if not sz:
                        continue
                    if sz >= 20 and banner_end <= top_in < header_end:
                        big_title = True
                        header_titles.append((sz, txt))

                    # AI KPI big-number check on content slides
                    if not is_cover and sz >= 28 and KPI_NUM_RE.match(r_txt):
                        is_section_idx = (
                            re.match(r'^0?[1-9]\d?$', r_txt)
                            and (is_toc_or_thanks or is_conclusion or top_in < 1.5)
                        )
                        if not is_section_idx:
                            P(f'禁用大数字 KPI 贴片 ({sz:.0f}pt): "{r_txt}" — 请将核心数字嵌入论点句、图表或三线表中')

                    # Zone-aware font size check
                    if is_footer_zone:
                        if sz < 10:
                            P(f'页脚字号过小 {sz:.1f}pt (<10pt): "{r_txt[:18]}"')
                    elif is_header_zone or is_table:
                        if sz < 12:
                            P(f'字号过小 {sz:.1f}pt (<12pt): "{r_txt[:18]}"')
                        elif is_table and sz < 16:
                            small_body_sizes[sz] = small_body_sizes.get(sz, 0) + 1
                    elif sz < 12:
                        P(f'正文字号过小 {sz:.1f}pt (<12pt): "{r_txt[:18]}"')
                    elif sz < 20:
                        # 16-19 pt is fine for short figure labels, captions, and concise reading/limitation notes
                        is_label_like = sz >= 16 and (len(r_txt) <= 20 or '图' in txt or 'Fig' in txt
                                                      or (has_visual and not r.font.bold and len(txt) <= 45))
                        if not is_label_like:
                            small_body_sizes[sz] = small_body_sizes.get(sz, 0) + 1

        for sh in iter_shapes(s.shapes):
            st = safe_shape_type(sh)
            left_in = (sh.left or 0) / EMU_IN
            top_in = (sh.top or 0) / EMU_IN
            w_in = (sh.width or 0) / EMU_IN
            h_in = (sh.height or 0) / EMU_IN

            # Out-of-bounds check (ignore full-bleed cover backgrounds)
            if not oob_reported and not (is_cover and w_in >= sw_in * 0.9 and h_in >= sh_in * 0.9):
                if (sh.has_text_frame or st == MSO_SHAPE_TYPE.PICTURE or sh.has_table):
                    if left_in < -0.02 or top_in < -0.02 or (left_in + w_in) > sw_in + 0.02 or (top_in + h_in) > sh_in + 0.02:
                        P(f'元素超出画布: {sh.name} ({left_in:.2f}, {top_in:.2f}, {w_in:.2f}×{h_in:.2f}in)')
                        oob_reported = True

            if st == MSO_SHAPE_TYPE.PICTURE:
                pics += 1
                try:
                    iw, ih = sh.image.size
                    cl = getattr(sh, 'crop_left', 0.0) or 0.0
                    cr = getattr(sh, 'crop_right', 0.0) or 0.0
                    ct = getattr(sh, 'crop_top', 0.0) or 0.0
                    cb = getattr(sh, 'crop_bottom', 0.0) or 0.0
                    eff_iw = iw * max(0.05, 1.0 - cl - cr)
                    eff_ih = ih * max(0.05, 1.0 - ct - cb)
                    if eff_iw > 0 and eff_ih > 0 and w_in > 0.2 and h_in > 0.2:
                        nat_ratio = eff_iw / eff_ih
                        box_ratio = w_in / h_in
                        distortion = abs(box_ratio - nat_ratio) / nat_ratio
                        if distortion > 0.08:
                            P(f'图片拉伸变形(比例误差 {distortion*100:.0f}%): {sh.name}')
                except Exception:
                    pass

            if sh.has_table:
                tables += 1
                tbl = sh.table
                for ri, row in enumerate(tbl.rows):
                    for ci, cell in enumerate(row.cells):
                        if cell.text_frame:
                            scan_text_frame(cell.text_frame, top_in, is_table=True)
                            if ri == 0 and ci < len(tbl.columns):
                                ht = cell.text_frame.text.strip()
                                if ht and '\n' not in ht and CJK_RE.search(ht):
                                    hsz = max([r.font.size.pt for p in cell.text_frame.paragraphs
                                               for r in p.runs if r.font.size] or [18])
                                    pad_pt = ((cell.margin_left or 0) + (cell.margin_right or 0)) / 12700 or 14.0
                                    col_pt = (tbl.columns[ci].width or 0) / EMU_IN * 72 - pad_pt
                                    tw = _text_width_pt(ht, hsz) * 1.04
                                    if col_pt > 0 and 0 < tw - col_pt <= 1.35 * hsz:
                                        W(f'表头("{ht}")可能单字折行: 调宽列宽或精简表头用词')

            if sh.has_text_frame:
                scan_text_frame(sh.text_frame, top_in, is_table=False)

            if is_arrow_or_connector(sh):
                connectors += 1

            # Geometry & AI style detection
            if st in (MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.LINE, MSO_SHAPE_TYPE.TEXT_BOX):
                line_on = is_line_on(sh)
                fill_on = is_fill_on(sh)
                lw = 0.0
                try:
                    lw = sh.line.width.pt if (sh.line and sh.line.width) else 0.0
                except Exception:
                    pass

                # F1: Body-splitting hairlines (exempt top header divider line)
                is_header_divider = (top_in < 1.35 and h_in < 0.08 and w_in > 2.0)
                if st in (MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.LINE) and not is_header_divider:
                    if line_on and 0 < lw < 1.0 and max(w_in, h_in) > 2.0:
                        P(f'禁用正文细线分割线(描边 {lw:.1f}pt, {max(w_in, h_in):.1f}in): {sh.name}')

                # Collect vertical bars & right-side boxes for F2
                if st in (MSO_SHAPE_TYPE.AUTO_SHAPE, MSO_SHAPE_TYPE.LINE) and not is_cover:
                    is_vbar = (
                        w_in < 0.25 and h_in > 0.5
                        and (fill_on or (line_on and lw >= 2.5))
                        and 'arrow' not in (sh.name or '').lower()
                        and '箭头' not in (sh.name or '')
                    )
                    if is_vbar:
                        narrow_vbars.append((left_in, top_in, w_in, h_in, sh.name))

                if (fill_on or line_on) and w_in > 1.2 and h_in > 0.5:
                    box_candidates.append((left_in, top_in, w_in, h_in, sh.name, fill_on))

                if st == MSO_SHAPE_TYPE.AUTO_SHAPE and fill_on and 1.0 < w_in < 7.0 and 0.8 < h_in < 4.5 and not is_arrow_or_connector(sh):
                    rects_for_grid.append((w_in, h_in))

        # F2: Check left thick bar + right box pairs
        f2_hit = False
        for bl, bt, bw, bh, bname in narrow_vbars:
            b_right = bl + bw
            for rl, rt, rw, rh, rname, _ in box_candidates:
                if rname == bname:
                    continue
                if -0.15 <= (rl - b_right) <= 0.25 and y_overlap_ratio(bt, bh, rt, rh) >= 0.6:
                    P(f'禁用"左粗实线/竖条 + 右矩形框"AI 卡片样式: {bname} + {rname}')
                    f2_hit = True
                    break
            if not f2_hit and bw < 0.20 and bh > 0.8:
                P(f'疑似"左粗竖条"装饰样式: {bname} ({bw:.2f}×{bh:.2f}in)')

        # F3: card layout on this page (flowcharts with >=2 connectors/arrows excluded); judged across pages below
        card_pages[i] = connectors < 2 and any(cnt >= 3 for _, _, cnt in cluster_rects(rects_for_grid, tol_in=0.08))

        # F11: headline rhythm (mix academic noun phrases & scoped assertions; avoid topic words or 4+ formulaic assertions in a row)
        if not is_cover and not is_toc_or_thanks and not is_reference and header_titles:
            head = max(header_titles, key=lambda t: t[0])[1]
            n = effective_words(head)
            if n > head_max:
                W(f'标题偏长({n}{unit})，查看渲染是否超过两行或孤字换行: "{head[:30]}"')
            elif n < head_min and not is_backup and head.strip().casefold() in {
                "研究结果", "结果", "讨论", "研究方法", "方法", "模型对比", "results", "discussion", "methods",
            }:
                W(f'标题过泛("{head}")，补具体对象、比较或发现')
            if not is_backup and not is_conclusion and not en:
                is_assert_head = (n >= 15 and bool(ASSERTION_HEAD_RE.search(head))) or head.endswith(('？', '?'))
                headline_seq.append((i, is_assert_head))

        # F13: AI look
        paras, labels, sentences = [], [], []
        for sh in iter_shapes(s.shapes):
            if not sh.has_text_frame or not sh.text_frame.text.strip():
                continue
            top = (sh.top or 0) / EMU_IN
            if top < 1.35 or top >= sh_in - 0.85:
                continue
            tf = sh.text_frame
            paras += [p.text.strip() for p in tf.paragraphs if p.text.strip()]
            t = tf.text.strip()
            n = effective_words(t)
            bold = any(r.font.bold for p in tf.paragraphs for r in p.runs)
            if n <= 8 and bold and not t.isdigit():
                labels.append(t)
            elif 15 <= n <= 45:
                sentences.append(n)
        screen = ' '.join(slide_texts)
        if is_cover and DATE_RANGE_RE.search(screen):
            W(f'封面日期是区间("{DATE_RANGE_RE.search(screen).group(0)}"): 单场汇报请写具体单日或年月（如 2026年12月）')
        if is_cover:
            for t in slide_texts:
                for ln in t.splitlines():
                    ln = ln.strip()
                    if EMPTY_COVER_FIELD_RE.match(ln):
                        W(f'封面信息留空("{ln}"): 请补全具体信息，或在生成前先向用户确认')
        if not (is_cover or is_toc_or_thanks or is_reference):
            if CROSS_SLIDE_REF_RE.search(screen):
                W(f'跨页指向("{CROSS_SLIDE_REF_RE.search(screen).group(0)}")需要听众记忆前/后页: 请在放大页角落同页配标框缩略母图')
            footer_tops = [(sh.top or 0) / EMU_IN for sh in iter_shapes(s.shapes)
                           if sh.has_text_frame and sh.text_frame.text.strip() and (sh.top or 0) / EMU_IN >= sh_in - 0.65]
            footer_top = min(footer_tops) if footer_tops else None
            inline_lead_cnt = 0
            for sh in iter_shapes(s.shapes):
                if not sh.has_text_frame or not sh.text_frame.text.strip() or getattr(sh, 'has_table', False):
                    continue
                sy = (sh.top or 0) / EMU_IN
                sh_h = (sh.height or 0) / EMU_IN
                if sy < body_start or sy >= sh_in - 0.65:
                    continue
                tf = sh.text_frame
                t = tf.text.strip()
                szs = [r.font.size.pt for p in tf.paragraphs for r in p.runs if r.font.size]
                max_sz = max(szs) if szs else 20
                if max_sz <= 18 and sy >= 4.5 and effective_words(t) > 48:
                    W(f'图下注脚过长({effective_words(t)}字): 压缩至 1 行(≤25字)，采样参数和次要说明移进讲稿')
                if footer_top is not None and sy < footer_top - 0.05 and (sy + sh_h) > footer_top - 0.12:
                    W(f'底部文字("{t[:18]}")过于贴近页脚，易与页脚粘连: 与页脚保持 ≥0.25 in 净距')
                for p in tf.paragraphs:
                    runs = [r for r in p.runs if r.text]
                    if len(runs) >= 2 and runs[0].font.bold and not runs[1].font.bold:
                        r0, r1 = runs[0].text.strip(), ''.join(r.text for r in runs[1:]).strip()
                        if 2 <= len(r0) <= 6 and len(r1) >= 12 and (runs[0].text.endswith((' ', '\u3000')) or runs[1].text.startswith((' ', '\u3000'))):
                            inline_lead_cnt += 1
            if inline_lead_cnt >= 2:
                inline_bold_slides.append(i)
        if not (is_cover or is_toc_or_thanks or is_reference or is_conclusion):
            if not is_backup:
                content_slide_ids.append(i)
                for sh in iter_shapes(s.shapes):
                    if not sh.has_text_frame or getattr(sh, 'has_table', False) or sh.width is None or sh.height is None:
                        continue
                    sy = (sh.top or 0) / EMU_IN
                    if sy < body_start or sy >= sh_in - 0.65:
                        continue
                    stxt = sh.text_frame.text.strip()
                    if not stxt or stxt.isdigit():
                        continue
                    filled = is_fill_on(sh)
                    if effective_words(stxt) < (2 if filled else 4):
                        continue
                    sx = (sh.left or 0) / EMU_IN
                    sw_box = (sh.width or 0) / EMU_IN
                    sh_box = (sh.height or 0) / EMU_IN
                    szs = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs if r.font.size]
                    sz_tier = 'small' if (max(szs) if szs else 18) <= 18 else 'body'
                    slot_records.append((i, sx, sy, sw_box, sh_box, filled, sz_tier, sh_box <= 1.2, stxt.splitlines()[0].strip()[:18]))
            has_round_bullets = any(
                sh.has_text_frame and (
                    any(
                        (bu := p._p.find('.//' + A_NS + 'buChar')) is not None
                        and (bu.get('char') or '•') in ('•', '●', '◦', '○', '·')
                        for p in sh.text_frame.paragraphs
                    )
                    or sum(1 for p in sh.text_frame.paragraphs if p.text.lstrip().startswith(('• ', '•'))) >= 2
                )
                for sh in iter_shapes(s.shapes)
            )
            if has_round_bullets:
                bullet_slides.append(i)
            dash_markers = sum(
                1 for sh in iter_shapes(s.shapes)
                if sh.has_text_frame and body_start <= (sh.top or 0) / EMU_IN < sh_in - 0.65
                and sh.text_frame.text.strip() in ('—', '–', '-')
            )
            if dash_markers >= 2:
                dash_slides.append(i)
            subfig_labels = [
                sh.text_frame.text.strip()
                for sh in iter_shapes(s.shapes)
                if sh.has_text_frame and body_start <= (sh.top or 0) / EMU_IN < sh_in - 0.65
                and SUBFIG_LABEL_RE.match(sh.text_frame.text.strip())
            ]
            if len(subfig_labels) >= 2:
                W(f'出现论文式子图编号({", ".join(t[:10] for t in subfig_labels[:3])}): PPT 不用文章的 (a)/(b) 标号，改用时期、模型、区域等有意义的短标题')
            colloq_hits = sorted(set(COLLOQUIAL_SCREEN_RE.findall(screen)))
            if colloq_hits:
                W(f'屏上文字偏口语化/讲稿腔({"、".join(colloq_hits[:3])}): PPT 屏上用书面学术表达，口语指代和旁白移进讲稿')
        if not is_reference:
            clean_screen = UNIT_MIDDOT_RE.sub('', screen)
            middot_total += clean_screen.count('·')
            for t in slide_texts:
                if UNIT_MIDDOT_RE.sub('', t).count('·') >= 2:
                    W(f'同一行多次用中圆点"·"拼接("{t[:26]}"): 易显 AI 味，删掉封面冗余副栏或改用提纲页')
                    break
        if not (is_cover or is_toc_or_thanks or is_reference or is_backup):
            left_kicker = ''
            has_stepbar = False
            has_top_logo = False
            for sh in list(iter_shapes(s.shapes)) + list(iter_shapes(s.slide_layout.shapes)):
                if safe_shape_type(sh) == MSO_SHAPE_TYPE.PICTURE and sh.top is not None and sh.left is not None:
                    if (sh.top / EMU_IN) < 0.90 and (sh.left / EMU_IN) > sw_in * 0.60:
                        has_top_logo = True
            for sh in iter_shapes(s.shapes):
                if not sh.has_text_frame or not sh.text_frame.text.strip():
                    continue
                lx, ly = (sh.left or 0) / EMU_IN, (sh.top or 0) / EMU_IN
                if ly < 0.90:
                    stxt = sh.text_frame.text.strip()
                    if lx < 2.0 and not left_kicker:
                        left_kicker = stxt
                    if '›' in stxt or (lx > sw_in * 0.45 and len(stxt) <= 16):
                        has_stepbar = True
            if has_stepbar and has_top_logo:
                W('顶栏同时放了步骤条与右上角校徽，显得拥挤: 建议二选一（校徽只留封面，内容页右侧专留给步骤条贴边对齐）')
            kicker_seq.append((i, left_kicker, has_stepbar))
        for where, txt in (('屏上', screen), ('讲稿', notes)):
            leaks = {m.group(0) for m in GIVEAWAY_RE.finditer(txt)}
            if where == '讲稿':  # "(30 s)" on screen can be a parameter; in the notes it is a timing cue
                leaks |= {m.group(0) for m in TIMING_CUE_RE.finditer(txt)}
            leaks = sorted(leaks)
            if leaks:
                P(f'{where}露馅(一眼看出不是讲者自己写的): {"、".join(leaks)}; 删掉对话残留、提示语和未填的占位, '
                  '缺的信息问用户')
        if EMOJI_RE.search(screen):
            P(f'屏上有 emoji/装饰符号: {"".join(sorted(set(EMOJI_RE.findall(screen))))}')
        if CN_HALF_PUNCT_RE.search(screen):
            W(f'中文句子混用半角标点("{CN_HALF_PUNCT_RE.search(screen).group(0)}"): 改为全角（？/！）')
        if not (is_cover or is_toc_or_thanks or is_reference or is_conclusion):
            body_bold_big = []
            for sh in iter_shapes(s.shapes):
                if not sh.has_text_frame or not sh.text_frame.text.strip() or sh.width is None:
                    continue
                if getattr(sh, 'has_table', False):
                    continue
                top = (sh.top or 0) / EMU_IN
                if top < body_start or top >= sh_in - 0.65:
                    continue
                tf = sh.text_frame
                t = tf.text.strip()
                n = effective_words(t)
                max_bold_sz = max(
                    [r.font.size.pt for p in tf.paragraphs for r in p.runs if r.font.bold and r.font.size]
                    + [p.font.size.pt for p in tf.paragraphs if p.font.bold and p.font.size]
                    or [0]
                )
                bold_chars = sum(len(r.text.strip()) for p in tf.paragraphs for r in p.runs if r.font.bold)
                total_chars = max(1, len(re.sub(r'\s+', '', t)))
                if max_bold_sz >= 20 and n >= 3 and not is_fill_on(sh) and (bold_chars / total_chars) >= 0.6:
                    body_bold_big.append(t[:14])
            if connectors < 2 and len(body_bold_big) >= 4:
                W(f'主体区 ≥20 pt 粗体文本块过多({len(body_bold_big)} 处): 全页只留顶部主标题一个视觉重音，分图短标和图注降级为 16–18 pt')
        if not (is_cover or is_reference or (is_toc_or_thanks and not is_conclusion)):
            for sh in iter_shapes(s.shapes):
                if not sh.has_text_frame or getattr(sh, 'has_table', False) or is_fill_on(sh):
                    continue
                w_sh = (sh.width or 0) / EMU_IN
                mid = ((sh.top or 0) + (sh.height or 0) / 2) / EMU_IN
                t = sh.text_frame.text.strip()
                if len(t) < 6 or not (sh_in - 1.90 <= mid < sh_in - 0.65):  # "敬请批评指正" counts
                    continue
                is_centered = any(p.alignment == PP_ALIGN.CENTER for p in sh.text_frame.paragraphs if p.text.strip())
                if w_sh < sw_in * 0.45 and not is_centered:
                    continue  # narrow left-aligned kv/stack labels from add_items are not bottom banners
                bold_sizes = [r.font.size.pt for p in sh.text_frame.paragraphs for r in p.runs
                              if r.font.bold and r.font.size and r.text.strip()]
                if bold_sizes and max(bold_sizes) >= 20:
                    W(f'页底大号粗体句("{t[:22]}")与顶部标题争抢焦点: 结论归入标题，问题放 question_slide，'
                      '统计量和限制改用 16–18 pt 常规体贴近对应图块，致谢只在讲稿里说')
                    break
        buzz = sorted(set(BUZZ_RE.findall(screen + ' ' + notes)))
        if buzz:
            W(f'空话套话(屏上或讲稿): {"、".join(buzz)}; 写具体对象、数字和关系')
        if SIGNIF_RE.search(screen + notes) and not STATS_RE.search(screen + notes):
            W('用了"显著"但本页没有统计检验(p 值、检验方法); 没做检验就写具体数字')
        overlap_and_overflow(s, W)
        if not (is_cover or is_toc_or_thanks or is_reference):
            wide_pic_text_gap(s, sh_in, W, top_min=body_start)
        if not is_cover and not is_reference:
            small_line_under_big(s, W)
        if not (is_toc_or_thanks or is_reference or is_conclusion or is_backup):
            panels = thin_panels(s, sw_in, sh_in)
            if panels:
                sizes = "、".join(f"{name} 高度占页高 {ratio:.0%}" for name, ratio in panels)
                W(f"F17 细长图投影复核（{sizes}）：缩看能否辨认关键差异？必要时保留全图并加同倍率局部。"
                  "若已有清晰局部或仅作定位、色标，可保留。")
        pattern = [LABEL_SENTENCE_RE.match(t).group(1) for t in paras if LABEL_SENTENCE_RE.match(t)]
        lengths = [effective_words(t) for t in pattern] or sentences
        symmetric = len(pattern) >= 3 or (len(labels) >= 3 and len(sentences) >= 3)
        if symmetric and max(lengths) <= 1.4 * min(lengths):
            W('要点是"短标签：长短相近的整句"对称排比, 像 AI 模板; 改成短词、数值对比、箭头关系')
        xml = s._element if not (is_cover or is_toc_or_thanks) else etree.Element('none')  # template pages exempt
        pic_tag = '{http://schemas.openxmlformats.org/presentationml/2006/main}pic'
        grads = [g for g in xml.iter(A_NS + 'gradFill') if not any(a.tag == pic_tag for a in g.iterancestors())]
        if grads:
            W(f'有渐变填充 {len(grads)} 处: 学术汇报用纯色')
        shadows = list(xml.iter(A_NS + 'outerShdw'))
        if shadows:
            W(f'有阴影 {len(shadows)} 处: 学术汇报不用阴影')
        if not is_cover and not is_toc_or_thanks:
            for sh in s.shapes:
                if safe_shape_type(sh) == MSO_SHAPE_TYPE.AUTO_SHAPE and (sh.width or 0) / EMU_IN > sw_in * 0.9 \
                        and (sh.height or 0) / EMU_IN > sh_in * 0.9 and is_fill_on(sh):
                    try:
                        c = sh.fill.fore_color.rgb
                    except Exception:
                        continue
                    if 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2] < 80:
                        W('内容页是深色底: 学术汇报用白底')
                    break

        # F5: Image-only vs Text-wall balance
        if not is_cover and not is_toc_or_thanks and not is_backup:
            if pics >= 1 and not big_title and non_header_words < 4:
                P('内容页只有图片, 没有标题论断也没有任何文字: 补一句说出结论的标题')
            elif pics == 0 and tables == 0 and connectors < 2 and non_header_words > 120 and not is_conclusion:
                W(f'纯文字堆砌风险(主体 {non_header_words} 词且无图/表), 建议图文结合或转为三线表/流程图')

        if is_reference:  # reference lists may use 12-13 pt and many words
            small_body_sizes.clear()
            body_words = 0
        for sz, n in sorted(small_body_sizes.items()):
            W(f'正文字号偏小 {sz:.1f}pt ×{n} 处(补充文字 24pt, 下限 20pt; 图上标签、表格下限 16pt)')

        if is_cover:  # title, presenter, affiliation, venue are not body text
            body_words = 0
        if is_conclusion:  # the conclusion page sums up the talk: half as many words again
            body_words = int(body_words / 1.5)
        if body_words > words_fail:
            P(f'文字过多({body_words}{unit} >{words_fail}): 删减、拆页或移进讲稿')
        elif body_words > words_warn:
            W(f'文字偏多({body_words}{unit} >{words_warn}): 标题论断以外只留约 3 条短语, 其余写进讲稿')

        if not big_title and not is_cover and body_words > 30:
            W('未在页眉区找到 ≥20pt 的页标题——确认标题是固定锚点且足够醒目')

    # F15: on-screen citations <-> reference list
    if citations and not ref_entries:
        warns.append('[全片] 屏上有引用, 但没有参考文献页')
    def cited_in(key, year, entry):
        """The author's name in the author part of the entry (before the year), as a whole word for Latin names."""
        if year not in entry:
            return False
        head = entry.split(year)[0]
        if re.match(r'[A-Za-z]', key):
            return re.search(r'(?<![A-Za-z])' + re.escape(key) + r'(?![A-Za-z])', head) is not None
        return key in head

    for (key, year), pages in sorted(citations.items(), key=lambda kv: min(kv[1])):
        if ref_entries and not any(cited_in(key, year, e) for e in ref_entries):
            warns.append(f'[页{",".join(map(str, sorted(pages)))}] 引用 {key} ({year}) 不在参考文献页里')
    for e in ref_entries:
        if citations and not any(cited_in(key, year, e) for key, year in citations):
            warns.append(f'[参考文献] 没有在屏上引用过: "{e[:40]}"')

    residue = sorted(set(RESIDUE_RE.findall(deck_text)))
    if residue:
        warns.append(f'[全片] 有示例脚本的占位内容: {"、".join(residue)}; 换成真实内容(示例本身可忽略)')
    cjk_total = len(CJK_RE.findall(deck_text))
    en_total = len(EN_WORD_RE.findall(CJK_RE.sub(' ', deck_text)))
    if en_total > 2 * max(cjk_total, 10):
        zh_chrome = sorted({m.group(0).strip() for m in ZH_CHROME_RE.finditer(deck_text)})
        if zh_chrome:
            warns.append(f'[全片] 英文汇报屏上残留中文模板词: {"、".join(zh_chrome)}; 请统一替换为英文')
    meta_labels = sorted(set(META_LABEL_RE.findall(deck_text)))
    if meta_labels:
        warns.append(f'[全片] 屏上有假人名或内部协作元标签: {"、".join(meta_labels)}; 换成真实姓名或删掉内部结构提示')
    if middot_total >= 5:
        warns.append(f'[全片] 中圆点"·"高频出现({middot_total} 处)，易显 AI 拼接味: 顶栏左侧只留"章号. 章名"，次级进度用右侧步骤条(add_stepbar)递进')
    if len(bullet_slides) >= 2:
        warns.append(f'[全片] {len(bullet_slides)} 页使用圆形小圆点"•"分点(页{",".join(map(str, bullet_slides))}): 改用 PPT 原生非圆项目符号(add_items style="square"/"diamond"/"arrow", 如 ■/◆/»)')
    if len(dash_slides) >= 2:
        warns.append(f'[全片] {len(dash_slides)} 页用裸短横线"—"分条(页{",".join(map(str, dash_slides))})，略显简陋: 改用 PPT 原生项目符号(add_items style="square"/"diamond"/"arrow", 主色 ■/◆/»)或序号/双层样式')
    if len(inline_bold_slides) >= 3:
        warns.append(f'[全片] {len(inline_bold_slides)} 页均用"加粗短词+空格+长句"同行分点(页{",".join(map(str, inline_bold_slides))})，版式偏单调且二行易折回短词下: 建议用 add_items 在 square/diamond/num/stack/kv 多种样式间交替选用')
    warns.extend(_detect_repeated_slots(slot_records, content_slide_ids, sw_in, sh_in))
    h_run = []
    for idx, is_assert in headline_seq + [(0, False)]:
        if is_assert and (not h_run or idx == h_run[-1] + 1):
            h_run.append(idx)
        else:
            if len(h_run) >= 4:
                warns.append(f'[页{h_run[0]}–{h_run[-1]}] 连续 {len(h_run)} 页顶部全为整句结论/设问标题，易显公式化: 定位、方法与原始对照页改用精炼学术短语，仅在关键发现或收束页写书面论断')
            h_run = [idx] if is_assert else []
    k_run, k_val = [], ''
    for idx, ktxt, has_sb in kicker_seq + [(0, '', True)]:
        if ktxt and not has_sb and any(sep in ktxt for sep in ('·', '｜', '|', '—')):
            if ktxt == k_val:
                k_run.append(idx)
            else:
                if len(k_run) >= 3:
                    warns.append(f'[页{k_run[0]}–{k_run[-1]}] 顶栏"{k_val[:24]}"连续 {len(k_run)} 页静态重复且无右侧步骤递进: 左侧简写为"章号. 章名"，右侧用 add_stepbar 逐页高亮当前小节')
                k_val, k_run = ktxt, [idx]
        else:
            if len(k_run) >= 3:
                warns.append(f'[页{k_run[0]}–{k_run[-1]}] 顶栏"{k_val[:24]}"连续 {len(k_run)} 页静态重复且无右侧步骤递进: 左侧简写为"章号. 章名"，右侧用 add_stepbar 逐页高亮当前小节')
            k_val, k_run = '', []

    run = []
    for i in range(1, total_slides + 2):
        if card_pages.get(i):
            run.append(i)
            continue
        if len(run) >= 3:
            fails.append(f'[页{run[0]}–{run[-1]}] 连续 {len(run)} 页都是卡片构图: 换成大图加标注、对比图、表格或流程图')
        run = []

    if len(all_fonts) > 3:
        top = sorted(all_fonts.items(), key=lambda x: -x[1])[:8]
        fails.append(f'[全片] 归一化字体族 {len(all_fonts)} 种(>3): {top}')
    for fn in sorted(all_fonts):
        if fn not in whitelist:
            warns.append(f'[全片] 字体不在白名单: {fn}')

    if a.json:
        payload = {
            'file': a.pptx,
            'slides': total_slides,
            'canvas_in': [round(sw_in, 2), round(sh_in, 2)],
            'fonts': sorted(all_fonts),
            'status': 'fail' if fails else ('warn' if warns else 'pass'),
            'fail_count': len(fails),
            'warn_count': len(warns),
            'fails': fails,
            'warns': warns,
        }
        print(json.dumps(payload, ensure_ascii=False, indent=2))
        return 1 if fails else 0

    print(f'== audit: {a.pptx}')
    print(f'页数: {total_slides}  画布: {sw_in:.2f}×{sh_in:.2f}in  归一化字体: {sorted(all_fonts)}')
    print(f'\n--- FAIL ({len(fails)})')
    for m in fails:
        print('  ✗', m)
    print(f'--- WARN ({len(warns)})')
    for m in warns[:40]:
        print('  ⚠', m)
    if len(warns) > 40:
        print(f'  ... 另有 {len(warns) - 40} 条 WARN 已省略')
    print('\n结论:', '未通过,修复 FAIL 后重跑' if fails else ('通过(注意 WARN)' if warns else '全部通过'))
    return 1 if fails else 0


if __name__ == '__main__':
    sys.exit(main())
