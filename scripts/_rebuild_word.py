# -*- coding: utf-8 -*-
"""Rebuild the EN manuscript .docx from markdown, styled after the group's
reference manuscript docx.

Format spec implemented (see ../references/word-format-spec.md within this skill):
- A4, margins L/R 1800 twips (3.17 cm), T/B 1440 twips (2.54 cm)
- Body: Times New Roman 10.5 pt, double-spaced, justified, first-line indent
  210 twips; headings before=240; title/H1 12 pt bold, H2 10.5 pt bold
- Figures centered; captions (Figure/Table N.) 9 pt plain, no indent, and the
  leading "Figure N."/"Table N." label bold
- Inline math inside captions forced to the caption size (9 pt)
- Display equations: equation centered via center tab, number "(n)" flush
  right via right tab (extracted from the in-math \\qquad\\text{(n)} form)
- Tables full 0.5 pt grid
- First occurrence of each figure reference in body text bolded (done at the
  markdown preprocessing stage)
- H5+ headings (##### …) are author-only writing hints — stripped entirely
  (text plus line) at the markdown preprocessing stage, leaving no blank line
- Chinese manuscripts (CJK detected): caption labels 图 N / 表 N. and SI labels
  (Fig. S1 / 图 S1) are recognised, the reference fence becomes「参考文献」,
  pandoc lang=zh-CN; the verification gate derives its expected counts from
  the md being built instead of a fixed snapshot

Usage: python _rebuild_word.py <in.md> <out.docx>   (script lives in word-standards skill scripts/; run from the manuscript dir)
"""
import os
import re
import subprocess
import sys
import zipfile

TNR = 'Times New Roman'
# 中文字体：英文稿沿用 TNR（零星中文由 Word 回落），中文稿用宋体
EA_FONT = {'en': TNR, 'zh-CN': 'SimSun'}


def _rf(ea):
    return ('<w:rFonts w:ascii="{t}" w:hAnsi="{t}" w:eastAsia="{e}" '
            'w:cs="{t}"/>').format(t=TNR, e=ea)


RF = _rf(TNR)

DOCPR = ('<w:docDefaults><w:rPrDefault><w:rPr>' + RF +
         '<w:kern w:val="2"/><w:sz w:val="21"/><w:szCs w:val="22"/>'
         '<w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/>'
         '</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>')

SECTPR = ('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>'
          '<w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" '
          'w:header="851" w:footer="992" w:gutter="0"/>'
          '<w:cols w:space="425"/><w:docGrid w:linePitch="312"/></w:sectPr>')

# 表格线（2026-12-06 用户裁定）：只保留横线（顶、底、行间），竖线全部去掉
GRID = ('<w:tblBorders>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:left w:val="nil"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:right w:val="nil"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="nil"/>'
        '</w:tblBorders>')
# 表内文字（含公式）统一小五 9 pt；表内段落单倍行距、无段前后距
TBL_SZ = '<w:sz w:val="18"/><w:szCs w:val="18"/>'
TBL_SPACING = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>'
# Gordon–Schowalter 方块（\\square）在 Word 里的字号：14 pt（半磅值 28）
SQ_SZ_PT2 = 28

EQ_TABS = ('<w:tabs><w:tab w:val="center" w:pos="4153"/>'
           '<w:tab w:val="right" w:pos="8306"/></w:tabs>')
EQ_NUM_RPR = '<w:rPr>' + RF + '<w:sz w:val="21"/><w:szCs w:val="22"/></w:rPr>'
CAP_SZ = '<w:sz w:val="18"/><w:szCs w:val="18"/>'
# 题注标签：英文 Figure/Fig./Figs./Table，中文 图/表，编号可带 SI 前缀 S（图 S1 / Table S1）
CAP_RE = r'(?:Figure|Table|Fig\.|Figs\.|图|表)\s*S?\d+'
CJK_RE = re.compile(r'[\u4e00-\u9fff]')
REF_HEADS = ('References', '参考文献')

# text width: A4 (11906 twips) - margins (1800+1800) = 8306 twips -> EMU
TEXT_W_EMU = 8306 * 635
# 横向整页图（md 里给图片加 {.landscape}）：页面转为横向 A4，边距随页面旋转
# （肖像的上下 1440 → 横向的左右，肖像的左右 1800 → 横向的上下），
# 图宽上限 = 横向文本宽 13958 twips，图高上限 = 文本高 8306 − 题注预留 1700 twips
SECTPR_LAND = ('<w:sectPr><w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>'
               '<w:pgMar w:top="1800" w:right="1440" w:bottom="1800" w:left="1440" '
               'w:header="851" w:footer="992" w:gutter="0"/>'
               '<w:cols w:space="425"/><w:docGrid w:linePitch="312"/></w:sectPr>')
LAND_W_EMU = 13958 * 635
LAND_H_EMU = (8306 - 1700) * 635


# ---------------------------------------------------------------- styles ---
def style(sid, name, ppr='', rpr='', extra='', based=None, nxt=None,
          typ='paragraph'):
    x = ['<w:style w:type="' + typ + '"']
    if sid == 'Normal':
        x.append(' w:default="1"')
    x.append(' w:styleId="' + sid + '"><w:name w:val="' + name + '"/>')
    if based:
        x.append('<w:basedOn w:val="' + based + '"/>')
    if nxt:
        x.append('<w:next w:val="' + nxt + '"/>')
    x.append('<w:qFormat/>' + extra)
    if ppr:
        x.append('<w:pPr>' + ppr + '</w:pPr>')
    if rpr:
        x.append('<w:rPr>' + rpr + '</w:rPr>')
    x.append('</w:style>')
    return ''.join(x)


BODY_PPR = ('<w:spacing w:line="480" w:lineRule="auto"/>'
            '<w:ind w:firstLineChars="100" w:firstLine="210"/>'
            '<w:jc w:val="both"/>')

def build_styles():
    """Styles that embed the run-font string are (re)built per language."""
    head_rpr = RF + '<w:b/><w:bCs/>{sz}'
    return {
    'Normal': style('Normal', 'Normal',
                    ppr='<w:widowControl w:val="0"/><w:jc w:val="both"/>'),
    'BodyText': style('BodyText', 'Body Text', ppr=BODY_PPR, based='Normal'),
    'FirstParagraph': style('FirstParagraph', 'First Paragraph',
                            ppr=BODY_PPR, based='Normal'),
    'Compact': style('Compact', 'Compact',
                     ppr='<w:spacing w:line="480" w:lineRule="auto"/>',
                     based='Normal'),
    'Heading1': style('Heading1', 'heading 1',
                      ppr=('<w:keepNext/><w:keepLines/>'
                           '<w:spacing w:before="240" w:after="120" '
                           'w:line="480" w:lineRule="auto"/>'
                           '<w:jc w:val="left"/><w:outlineLvl w:val="0"/>'),
                      rpr=head_rpr.format(sz='<w:sz w:val="24"/><w:szCs w:val="24"/>'),
                      based='Normal', nxt='BodyText'),
    'Heading2': style('Heading2', 'heading 2',
                      ppr=('<w:keepNext/><w:keepLines/>'
                           '<w:spacing w:before="240" w:after="120" '
                           'w:line="480" w:lineRule="auto"/>'
                           '<w:jc w:val="left"/><w:outlineLvl w:val="1"/>'),
                      rpr=head_rpr.format(sz='<w:sz w:val="24"/><w:szCs w:val="24"/>'),
                      based='Normal', nxt='BodyText'),
    'Heading3': style('Heading3', 'heading 3',
                      ppr=('<w:keepNext/><w:keepLines/>'
                           '<w:spacing w:before="240" w:after="120" '
                           'w:line="480" w:lineRule="auto"/>'
                           '<w:jc w:val="left"/><w:outlineLvl w:val="2"/>'),
                      rpr=head_rpr.format(sz='<w:sz w:val="21"/><w:szCs w:val="22"/>'),
                      based='Normal', nxt='BodyText'),
    # 四级标题（3.1.1 / 5.3.1 …）：参考稿无此层级，取 10.5 pt 粗斜体与三级区分
    'Heading4': style('Heading4', 'heading 4',
                      ppr=('<w:keepNext/><w:keepLines/>'
                           '<w:spacing w:before="240" w:after="120" '
                           'w:line="480" w:lineRule="auto"/>'
                           '<w:jc w:val="left"/><w:outlineLvl w:val="3"/>'),
                      rpr=(RF + '<w:b/><w:bCs/><w:i/><w:iCs/>'
                           '<w:sz w:val="21"/><w:szCs w:val="22"/>'),
                      based='Normal', nxt='BodyText'),
    'ImageCaption': style('ImageCaption', 'Image Caption',
                          ppr=('<w:spacing w:line="360" w:lineRule="auto"/>'
                               '<w:ind w:firstLine="0" w:firstLineChars="0"/>'
                               '<w:jc w:val="both"/>'),
                          rpr=CAP_SZ, based='Normal'),
    'TableCaption': style('TableCaption', 'Table Caption',
                          ppr=('<w:keepNext/><w:spacing w:line="360" '
                               'w:lineRule="auto"/>'
                               '<w:ind w:firstLine="0" w:firstLineChars="0"/>'
                               '<w:jc w:val="both"/>'),
                          rpr=CAP_SZ, based='Normal'),
    'Table': style('Table', 'Table',
                   extra='<w:tblPr>' + GRID +
                         '<w:tblCellMar><w:top w:w="30" w:type="dxa"/>'
                         '<w:left w:w="80" w:type="dxa"/>'
                         '<w:bottom w:w="30" w:type="dxa"/>'
                         '<w:right w:w="80" w:type="dxa"/></w:tblCellMar></w:tblPr>',
                   typ='table'),
    # 参考文献条目样式（提取自参考稿 styles.xml 的 EndNoteBibliography：
    # TNR 10pt、双倍行距、无首行缩进、两端对齐）
    'EndNoteBibliography': style(
        'EndNoteBibliography', 'EndNote Bibliography',
        ppr=('<w:spacing w:line="480" w:lineRule="auto"/>'
             '<w:ind w:firstLine="0" w:firstLineChars="0"/>'
             '<w:jc w:val="both"/>'),
        rpr=RF + '<w:sz w:val="20"/><w:szCs w:val="20"/>',
        based='Normal', nxt='EndNoteBibliography'),
    # 题名块的邮箱链接：黑色、无下划线（pandoc 默认 Hyperlink 为蓝色 accent1）
    'Hyperlink': style('Hyperlink', 'Hyperlink',
                       rpr='<w:color w:val="auto"/><w:u w:val="none"/>',
                       typ='character'),
    }


def use_lang(lang):
    """Rebuild every font-carrying fragment for the manuscript language
    (ascii/hAnsi stay TNR; eastAsia = SimSun for zh, TNR for en)."""
    global RF, DOCPR, EQ_NUM_RPR, STYLES
    RF = _rf(EA_FONT.get(lang, TNR))
    DOCPR = ('<w:docDefaults><w:rPrDefault><w:rPr>' + RF +
             '<w:kern w:val="2"/><w:sz w:val="21"/><w:szCs w:val="22"/>'
             '<w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/>'
             '</w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>')
    EQ_NUM_RPR = '<w:rPr>' + RF + '<w:sz w:val="21"/><w:szCs w:val="22"/></w:rPr>'
    STYLES = build_styles()


STYLES = build_styles()


def patch_styles(styles: str) -> str:
    styles = re.sub(r'<w:docDefaults>.*?</w:docDefaults>', DOCPR, styles,
                    flags=re.S)
    for sid, xml in STYLES.items():
        pat = r'<w:style [^>]*w:styleId="' + sid + r'"[^>]*>.*?</w:style>'
        if re.search(pat, styles, flags=re.S):
            styles = re.sub(pat, xml, styles, flags=re.S)
        else:
            styles = styles.replace('</w:styles>', xml + '</w:styles>')
    return styles


# --------------------------------------------------------- md preprocessing --
def bold_first_fig_refs(txt: str):
    """Wrap the first body-text reference to each figure in **bold**.
    Skips captions, images, tables, headings, display math, bold spans.
    Returns (new_txt, number_of_bolded_tokens)."""
    seen = set()
    nbold = [0]
    # 中文「图」前不能用 \b（CJK 属 \w，"如图 5" 里 图 前是汉字，\b 不成立），改用否定回顾
    pat = re.compile(r'(?<![A-Za-z])(Figure\s+S?\d+|Figs?\.\s*S?\d+|图\s*S?\d+)'
                     r'(\s*[–—-]\s*(?:图\s*)?(S?\d+))?')

    def mark_nums(m):
        # S 编号（SI 图）与正文编号是不同的图：键带 S/N 前缀区分，避免 Figs. S1 吞掉 Fig. 1 的首现
        a = re.search(r'S?\d+', m.group(1)).group()
        pre = 'S' if a.startswith('S') else 'N'
        ia = int(re.search(r'\d+', a).group())
        if m.group(3):
            ib = int(re.search(r'\d+', m.group(3)).group())
            return {pre + str(i) for i in range(ia, ib + 1)}
        return {pre + str(ia)}

    def repl(m):
        nums = mark_nums(m)
        if nums & seen:
            return m.group(0)
        seen.update(nums)
        nbold[0] += 1
        return '**' + m.group(0) + '**'

    out, in_math = [], False
    for ln in txt.split('\n'):
        s = ln.lstrip()
        if s.startswith('$$'):
            in_math = not in_math
        if (in_math or s.startswith(('![', '|', '#')) or
                re.match(r'^\*{1,3}\s*(Figure|Table|Fig\.|Figs\.|图|表)(?=\s|S?\d)', s) or
                re.match(r'^\*\*', s) or
                re.match(r'^(Figure|Table|Fig\.|Figs\.|图|表)\s*S?\d', s)):
            out.append(ln)
            continue
        out.append(pat.sub(repl, ln))
    return '\n'.join(out), nbold[0]


# ------------------------------------------------------------- xml helpers --
def refs_fence_to_paras(txt: str):
    """把 ```reference 围栏块转成 '## References' 标题 + 普通段落，
    避免 pandoc 将文献列表渲染成等宽代码块（参考稿为正文段落）。
    条目间插空行——否则 Markdown 相邻行会合并成一个段落。"""
    m = re.search(r'```reference\n(.*?)\n```', txt, flags=re.S)
    if not m:
        return txt, 0
    inner = m.group(1).strip()
    n = inner.count('\n') + 1
    inner = inner.replace('\n', '\n\n')
    # 标题随文稿语言：含 CJK 的中文稿用「参考文献」（只看正文，图片路径里的中文名不算）
    prose = re.sub(r'!\[[^\]]*\]\([^)]*\)', '', txt)
    head = REF_HEADS[1] if CJK_RE.search(prose) else REF_HEADS[0]
    return txt.replace(m.group(0), '## ' + head + '\n\n' + inner), n


def style_references(doc: str):
    """References 标题之后的 [N] 条目段套 EndNoteBibliography 样式
    （10pt/双倍行距/无首行缩进，提取自参考稿）。返回 (doc, 套用条数)。"""
    paras = re.findall(r'<w:p\b.*?</w:p>', doc, flags=re.S)
    idx = None
    for i, p in enumerate(paras):
        if _plain(p) in REF_HEADS:
            idx = i
    if idx is None:
        return doc, 0
    n = 0
    for p in paras[idx + 1:]:
        if not re.match(r'^\s*\[', _plain(p)):
            continue
        np = p
        if '<w:pStyle ' in np:
            np = re.sub(r'<w:pStyle w:val="[^"]*"\s*/>',
                        '<w:pStyle w:val="EndNoteBibliography"/>', np,
                        count=1)
        else:
            np = np.replace('<w:pPr>',
                            '<w:pPr><w:pStyle w:val="EndNoteBibliography"/>',
                            1)
        doc = doc.replace(p, np, 1)
        n += 1
    return doc, n


def _plain(x: str) -> str:
    return re.sub(r'\s+', ' ', re.sub(r'<[^>]+>', '', x)).strip()


def set_jc(p: str, val: str) -> str:
    pr = re.search(r'<w:pPr>(.*?)</w:pPr>', p, flags=re.S)
    if pr:
        inner = re.sub(r'<w:jc w:val="[^"]*"/>', '', pr.group(1))
        if '<w:rPr>' in inner:
            inner = inner.replace('<w:rPr>',
                                  '<w:jc w:val="' + val + '"/><w:rPr>', 1)
        else:
            inner += '<w:jc w:val="' + val + '"/>'
        return p[:pr.start(1)] + inner + p[pr.end(1):]
    return re.sub(r'(<w:p(?: [^>]*)?>)',
                  lambda m: m.group(1) +
                  '<w:pPr><w:jc w:val="' + val + '"/></w:pPr>', p, count=1)


def bold_caption_label(q: str) -> str:
    """Bold the leading 'Figure N.'/'Table N.'/'图 N'/'表 S1.' label of a caption
    paragraph. pandoc splits CJK/Latin mixed text into separate runs
    ('表' | ' S1. ' | '三套…'), so the label is located on the concatenated
    run text and the run where the label ends is split in two."""
    runs = list(re.finditer(
        r'<w:r>(?:<w:rPr>((?:(?!</w:rPr>).)*)</w:rPr>)?'
        r'<w:t([^>]*)>([^<]*)</w:t></w:r>', q, flags=re.S))
    if not runs:
        return q
    full = ''.join(m.group(3) for m in runs)
    lm = re.match(r'^((?:Figure|Table|Fig\.|Figs\.|图|表)\s*S?\d+)(\.?)', full)
    if not lm:
        return q
    lab = lm.group(1) + lm.group(2)
    out, pos, last = [], 0, None
    for m in runs:
        inner, tattr, t = m.group(1) or '', m.group(2), m.group(3)
        start, end = pos, pos + len(t)
        pos = end
        bold = '<w:r><w:rPr><w:b/><w:bCs/>' + inner + '</w:rPr>'
        plain = '<w:r><w:rPr>' + inner + '</w:rPr>'
        if start < len(lab) and end <= len(lab):
            out.append(bold + '<w:t xml:space="preserve">' + t + '</w:t></w:r>')
            last = m
        elif start < len(lab):
            cut = len(lab) - start
            out.append(bold + '<w:t xml:space="preserve">' + t[:cut] + '</w:t></w:r>')
            if t[cut:]:
                out.append(plain + '<w:t xml:space="preserve">' + t[cut:] + '</w:t></w:r>')
            last = m
            break
        else:
            break   # 标签到此 run 之前已结束：此 run 及其后内容（含公式）原样保留
    # 只替换 runs[0].start()..last.end() 这一段；标签之后的 run 与 <m:oMath> 不动。
    # （2026-12-06 修复：此前按首 run 到末 run 整段重建，把 run 之间的题注公式全丢了）
    return q[:runs[0].start()] + ''.join(out) + q[last.end():]


def size_caption_math(q: str) -> str:
    """Give every math run in a caption the caption size (9 pt). OMML m:r uses
    m:rPr for math styling; the word-level w:rPr (which controls size) may be
    absent -> insert it right after <m:r> (schema: w:rPr precedes m:rPr)."""
    q = re.sub(r'(<m:r>)(?!<w:rPr>|<m:rPr>)',
               r'\1<w:rPr>' + CAP_SZ + '</w:rPr>', q)
    q = re.sub(r'(<m:r>)(<m:rPr>)',
               r'\1<w:rPr>' + CAP_SZ + r'</w:rPr>\2', q)
    return q


def captionize(p: str) -> str:
    q = re.sub(r'<w:(b|bCs|i|iCs)\s*/>', '', p)
    q = re.sub(r'<w:sz w:val="\d+"\s*/>', '', q)
    q = re.sub(r'<w:szCs w:val="\d+"\s*/>', '', q)

    def add_sz(mm):
        inner = mm.group(1)
        if '<w:lang' in inner:
            return '<w:rPr>' + inner.replace(
                '<w:lang', CAP_SZ + '<w:lang', 1) + '</w:rPr>'
        return '<w:rPr>' + inner + CAP_SZ + '</w:rPr>'
    q = re.sub(r'<w:rPr>(.*?)</w:rPr>', add_sz, q, flags=re.S)
    q = re.sub(r'(<w:r>)(?!<w:rPr>)',
               r'\1<w:rPr>' + CAP_SZ + '</w:rPr>', q)
    q = set_jc(q, 'both')
    pr = re.search(r'<w:pPr>(.*?)</w:pPr>', q, flags=re.S)
    if pr:
        inner = re.sub(r'<w:ind [^>]*/>', '', pr.group(1))
        inner += '<w:ind w:firstLine="0" w:firstLineChars="0"/>'
        q = q[:pr.start(1)] + inner + q[pr.end(1):]
    q = size_caption_math(q)
    q = bold_caption_label(q)
    return q


def captions_sub(doc: str):
    """Style Figure/Table captions: 9 pt plain, no indent, bold label. A
    caption is a paragraph starting with 'Figure/Table N' immediately
    preceded by an image paragraph or followed by a table."""
    blocks = [(m.start(), m.end(), m.group(0))
              for m in re.finditer(
                  r'<w:p(?: [^>]*)?>.*?</w:p>|<w:tbl>.*?</w:tbl>', doc,
                  flags=re.S)]
    styled = []
    for i, (s, e, x) in enumerate(blocks):
        if not x.startswith('<w:p'):
            continue
        if not re.match(r'^' + CAP_RE, _plain(x)):
            continue
        is_fig = False
        j = i - 1
        while j >= 0:
            y = blocks[j][2]
            if y.startswith('<w:tbl'):
                break
            if '<w:drawing' in y:
                is_fig = not _plain(y)
                break
            if _plain(y):
                break
            j -= 1
        is_tbl = False
        k = i + 1
        while k < len(blocks):
            y = blocks[k][2]
            if y.startswith('<w:tbl'):
                is_tbl = True
                break
            if _plain(y):
                break
            k += 1
        if is_fig or is_tbl:
            new = captionize(x)
            # 题注不跨页（keepLines）；表题注还必须与表格同页（keepNext）。
            # 两者都紧跟 pStyle 之后，符合 pPr 子元素顺序（keepNext 在 keepLines 之前）
            new = re.sub(r'(<w:pPr>(?:<w:pStyle [^>]*/>)?)',
                         r'\1' + ('<w:keepNext/>' if is_tbl else '') +
                         '<w:keepLines/>', new, count=1)
            styled.append(((s, e), new))
    for (s, e), new in reversed(styled):
        doc = doc[:s] + new + doc[e:]
    return doc, len(styled)


def equations_sub(doc: str):
    """Display equations: extract the trailing in-math '(n)' number, strip the
    oMathPara wrapper (-> bare inline oMath, as in the reference manuscript),
    then rebuild the paragraph as  [tab->center] equation [tab->right] (n)."""
    stats = {'eq': 0, 'num': 0}

    def repl(m):
        p = m.group(0)
        if '<m:oMathPara' not in p:
            return p
        stats['eq'] += 1
        num = None
        for pat in (r'<m:r><m:t[^>]*>[^<]*</m:t></m:r>'
                    r'<m:r><m:rPr><m:nor\s*/><m:sty m:val="p"\s*/></m:rPr>'
                    r'<m:t[^>]*>\((S?\d+)\)</m:t></m:r></m:oMath>',
                    r'<m:r><m:rPr><m:nor\s*/><m:sty m:val="p"\s*/></m:rPr>'
                    r'<m:t[^>]*>\((S?\d+)\)</m:t></m:r></m:oMath>'):
            mm = re.search(pat, p)
            if mm:
                num = mm.group(1)
                p = p[:mm.start()] + '</m:oMath>' + p[mm.end():]
                stats['num'] += 1
                break
        p = re.sub(r'<m:oMathPara>(?:<m:oMathParaPr>.*?</m:oMathParaPr>)?'
                   r'(.*?)</m:oMathPara>', r'\1', p, flags=re.S)
        p = re.sub(r'<w:pPr>.*?</w:pPr>',
                   '<w:pPr><w:pStyle w:val="BodyText"/>' + EQ_TABS +
                   '<w:jc w:val="left"/></w:pPr>', p, count=1, flags=re.S)
        p = re.sub(r'(</w:pPr>)', r'\1<w:r><w:tab/></w:r>', p, count=1)
        if num:
            p = p.replace(
                '</m:oMath>',
                '</m:oMath><w:r>' + EQ_NUM_RPR + '<w:tab/>'
                '<w:t xml:space="preserve">(' + num + ')</w:t></w:r>', 1)
        return p
    doc = re.sub(r'<w:p(?: [^>]*)?>.*?</w:p>', repl, doc, flags=re.S)
    return doc, stats


def _set_spacing(p: str, spacing: str) -> str:
    """替换/插入段落 spacing（pPr 子元素顺序：…keepNext, keepLines, …, spacing, ind, jc…）。"""
    pr = re.search(r'<w:pPr>(.*?)</w:pPr>', p, flags=re.S)
    if not pr:
        return re.sub(r'(<w:p(?: [^>]*)?>)', r'\1<w:pPr>' + spacing + '</w:pPr>', p, count=1)
    inner = re.sub(r'<w:spacing [^>]*/>', '', pr.group(1))
    m = re.search(r'<w:(ind|jc|rPr|sectPr)\b', inner)
    if m:
        inner = inner[:m.start()] + spacing + inner[m.start():]
    else:
        inner += spacing
    return p[:pr.start(1)] + inner + p[pr.end(1):]


def center_images(doc: str) -> str:
    def repl(m):
        p = m.group(0)
        if '<w:drawing' not in p:
            return p
        p = set_jc(p, 'center')
        # 图与图题同页：图片段 keepNext
        p = re.sub(r'(<w:pPr>(?:<w:pStyle [^>]*/>)?)',
                   r'\1<w:keepNext/>', p, count=1)
        # 图片段不用双倍行距（否则行高 = 2 × 图高，图题被挤到下一页）
        return _set_spacing(p, '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>')
    return re.sub(r'<w:p(?: [^>]*)?>.*?</w:p>', repl, doc, flags=re.S)


def square_accent_sub(doc: str) -> tuple:
    """Gordon–Schowalter 导数头上的方格：pandoc 把 \\square 译成 U+25AB（小白方块），
    Word 里显得很小。改为 U+25A1（白方块）并把该 run 字号提到 SQ_SZ（14 pt）。
    返回 (doc, 处理数)。"""
    n = [0]

    def lim_repl(m):
        blk = m.group(0)
        if '\u25ab' not in blk:
            return blk

        def run_repl(r):
            r0 = r.group(0)
            if '\u25ab' not in r0:
                return r0
            n[0] += 1
            r0 = r0.replace('\u25ab', '\u25a1')
            if '<w:rPr>' in r0:
                return re.sub(r'<w:sz w:val="\d+"\s*/>', '<w:sz w:val="%d"/>' % SQ_SZ_PT2, r0, count=1)
            return r0.replace('<m:r>', '<m:r><w:rPr><w:sz w:val="%d"/><w:szCs w:val="%d"/></w:rPr>' % (SQ_SZ_PT2, SQ_SZ_PT2), 1)
        return re.sub(r'<m:r>.*?</m:r>', run_repl, blk, flags=re.S)
    return re.sub(r'<m:limUpp>.*?</m:limUpp>', lim_repl, doc, flags=re.S), n[0]


def title_block_sub(doc: str):
    """题名块：标题（Heading1）之后、第一个二级标题之前的段落（作者行、单位行、
    通讯作者行）去掉正文首行缩进并左对齐，避免折行后第二行顶格错位。返回 (doc, 段数)。"""
    blocks = [(m.start(), m.end(), m.group(0)) for m in re.finditer(
        r'<w:p(?: [^>]*)?>.*?</w:p>', doc, flags=re.S)]
    i0 = next((i for i, (s, e, x) in enumerate(blocks)
               if 'w:val="Heading1"' in x), None)
    if i0 is None:
        return doc, 0
    i1 = next((i for i in range(i0 + 1, len(blocks))
               if 'w:val="Heading2"' in blocks[i][2]), len(blocks))
    edits = []
    for s, e, x in blocks[i0 + 1:i1]:
        y = x
        pr = re.search(r'<w:pPr>(.*?)</w:pPr>', y, flags=re.S)
        fix = '<w:ind w:firstLine="0" w:firstLineChars="0"/><w:jc w:val="left"/>'
        if pr:
            inner = re.sub(r'<w:ind [^>]*/>', '', pr.group(1))
            inner = re.sub(r'<w:jc w:val="[^"]*"/>', '', inner)
            y = y[:pr.start(1)] + inner + fix + y[pr.end(1):]
        else:
            y = re.sub(r'(<w:p(?: [^>]*)?>)', r'\1<w:pPr>' + fix + '</w:pPr>',
                       y, count=1)
        edits.append((s, e, y))
    for s, e, y in reversed(edits):
        doc = doc[:s] + y + doc[e:]
    return doc, len(edits)


def _break_para(sect: str) -> str:
    """承载分节符的空段落：1 pt 字高、零行距。分节符不能挂在正文段上——Word 会把带
    分节符的段落的末行当作非末行而两端对齐拉满（2026-12-06 用户报告）。"""
    return ('<w:p><w:pPr><w:spacing w:before="0" w:after="0" '
            'w:line="240" w:lineRule="auto"/>'
            '<w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>'
            + sect + '</w:pPr></w:p>')


def rotate_media_ccw(data: bytes, name: str):
    """把媒体文件逆时针旋转 90°（无损 PNG，保留 DPI）。Pillow 不可用时返回 (data, False)。"""
    try:
        import io
        from PIL import Image
    except ImportError:
        return data, False
    im = Image.open(io.BytesIO(data))
    dpi = im.info.get('dpi', (None, None))[0]
    im = im.transpose(Image.ROTATE_90)
    buf = io.BytesIO()
    kw = {'dpi': (round(dpi), round(dpi))} if dpi else {}
    im.save(buf, format='PNG', **kw)
    return buf.getvalue(), True


def landscape_sections(doc: str, landscape_rids: set):
    """横向整页图：图片段的前一段落带上肖像节 sectPr（结束肖像节），
    图题段带上横向节 sectPr（结束横向节），中间恰好是 [图片段, 图题段] 独占一页横向 A4。
    若图片段前一块是表格，则插入一个空段落承载节属性。返回 (doc, 处理数)。"""
    n = 0
    while True:
        blocks = [(m.start(), m.end(), m.group(0)) for m in re.finditer(
            r'<w:p(?: [^>]*)?>.*?</w:p>|<w:tbl>.*?</w:tbl>', doc, flags=re.S)]
        hit = None
        for i, (s, e, x) in enumerate(blocks):
            if (x.startswith('<w:p') and '<w:drawing' in x
                    and i + 1 < len(blocks)
                    and not (i > 0 and '<w:sectPr>' in blocks[i - 1][2])):
                rid = re.search(r'r:embed="(rId\d+)"', x)
                if rid and rid.group(1) in landscape_rids:
                    hit = i
                    break
        if hit is None:
            return doc, n
        s, e, x = blocks[hit]
        cap_s, cap_e = blocks[hit + 1][0], blocks[hit + 1][1]
        # 图题后插空段落结束横向节；图前插空段落结束竖版节（先处理后面的，偏移不乱）
        doc = doc[:cap_e] + _break_para(SECTPR_LAND) + doc[cap_e:]
        doc = doc[:s] + _break_para(SECTPR) + doc[s:]
        n += 1


def _em_width(s: str) -> float:
    """粗估字符串在 9 pt 下的宽度（em 为单位）：CJK 1.0，数字/大写 0.62，小写 0.5，标点 0.3。"""
    w = 0.0
    for ch in s:
        o = ord(ch)
        if ch == '\u200b':
            continue
        if o >= 0x2E80 or 0x1100 <= o <= 0x11FF or 0xAC00 <= o <= 0xD7AF:
            w += 1.0
        elif ch in ' .,;:|\'’`()[]{}-–—/':
            w += 0.3
        elif ch.isdigit() or ch.isupper():
            w += 0.62
        elif ch.islower():
            w += 0.5
        else:
            w += 0.6
    return w


def fit_table_widths(doc: str):
    """按内容分配列宽（用户要求 2026-12-06：列与列分布均匀）。
    每列取 max(最长不可断词, min(内容总宽, CAP))（表头允许折行，数据格不折），
    加单元格边距后按比例缩放到版心宽 8306 twips，写入 tblW/gridCol/tcW，固定布局。"""
    EM_CM = 9 * 2.54 / 72          # 9 pt 的 1 em
    CAP_CM = 3.2                   # 单列内容宽上限（超过则折行）
    MARGIN_CM = 80 * 2 / 567.0     # 左右单元格边距 80 twips × 2
    TEXT_W = 8306
    n_tbl = [0]

    def tbl_repl(m):
        x = m.group(0)
        rows = re.findall(r'<w:tr>.*?</w:tr>', x, flags=re.S)
        if not rows:
            return x
        ncol = len(re.findall(r'<w:gridCol ', x))
        if ncol == 0:
            return x
        # 每列的内容估宽：hard = 最长不可断词（数据格不能折行），soft = 内容总宽超出 hard 的部分（上限 CAP）
        hard = [0.0] * ncol
        want = [0.0] * ncol
        for r in rows:
            cells = re.findall(r'<w:tc>.*?</w:tc>', r, flags=re.S)
            if len(cells) != ncol:
                return x          # 有 gridSpan 等复杂结构，放弃该表
            for j, c in enumerate(cells):
                txt = ''.join(re.findall(r'<(?:w|m):t[^>]*>([^<]*)</(?:w|m):t>', c))
                txt = txt.replace('\u200b', ' ')
                tokens = [t for t in re.split(r'\s+', txt) if t]
                if not tokens:
                    continue
                longest = max(_em_width(t) for t in tokens) * EM_CM
                total = min(_em_width(txt), CAP_CM / EM_CM) * EM_CM
                hard[j] = max(hard[j], longest + MARGIN_CM)
                want[j] = max(want[j], total + MARGIN_CM)
        soft = [max(0.0, w - h) for w, h in zip(want, hard)]
        TEXT_CM = TEXT_W / 567.0
        if sum(want) <= TEXT_CM:
            # 有富余时把余量均分给各列（而不是按比例放大），列宽趋于均匀
            widths = [w + (TEXT_CM - sum(want)) / ncol for w in want]
        else:
            avail = TEXT_CM - sum(hard)
            if avail <= 0:
                k = TEXT_CM / sum(hard)
                widths = [h * k for h in hard]
            else:
                f = min(1.0, avail / sum(soft)) if sum(soft) > 0 else 0.0
                widths = [h + s * f for h, s in zip(hard, soft)]
        widths = [max(w, MARGIN_CM + 0.3) for w in widths]
        total = sum(widths)
        tw = [int(round(w / total * TEXT_W)) for w in widths]
        floor = 400                       # 列宽下限（约 0.7 cm），再把取整/下限误差从最宽的列扣除或补加
        tw = [max(floor, v) for v in tw]
        diff = TEXT_W - sum(tw)
        while diff != 0:
            j = tw.index(max(tw))
            if diff > 0:
                tw[j] += diff
                break
            take = min(-diff, tw[j] - floor)
            if take <= 0:
                break
            tw[j] -= take
            diff += take
        n_tbl[0] += 1
        # tblW / tblLayout
        x = re.sub(r'<w:tblW [^>]*/>', '<w:tblW w:w="%d" w:type="dxa"/>' % TEXT_W, x, count=1)
        x = re.sub(r'<w:tblLayout [^>]*/>', '<w:tblLayout w:type="fixed"/>', x, count=1)
        if '<w:tblLayout' not in x:
            x = x.replace('</w:tblPr>', '<w:tblLayout w:type="fixed"/></w:tblPr>', 1)
        # gridCol
        gi = [0]
        def grid_repl(mm):
            w = tw[gi[0]] if gi[0] < ncol else tw[-1]
            gi[0] += 1
            return '<w:gridCol w:w="%d"/>' % w
        x = re.sub(r'<w:gridCol [^>]*/>', grid_repl, x)
        # tcW
        def row_repl(rm):
            r = rm.group(0); jj = [0]
            def cell_repl(cm):
                c = cm.group(0); w = tw[jj[0]] if jj[0] < ncol else tw[-1]; jj[0] += 1
                tcw = '<w:tcW w:w="%d" w:type="dxa"/>' % w
                if '<w:tcPr/>' in c or '<w:tcPr />' in c:      # pandoc 的自闭合 tcPr
                    return re.sub(r'<w:tcPr ?/>', '<w:tcPr>' + tcw + '</w:tcPr>', c, count=1)
                if '<w:tcPr>' in c:
                    c2 = re.sub(r'<w:tcW [^>]*/>', '', c, count=1)
                    return c2.replace('<w:tcPr>', '<w:tcPr>' + tcw, 1)
                return c.replace('<w:tc>', '<w:tc><w:tcPr>' + tcw + '</w:tcPr>', 1)
            return re.sub(r'<w:tc>.*?</w:tc>', cell_repl, r, flags=re.S)
        return re.sub(r'<w:tr>.*?</w:tr>', row_repl, x, flags=re.S)
    doc = re.sub(r'<w:tbl>.*?</w:tbl>', tbl_repl, doc, flags=re.S)
    return doc, n_tbl[0]


# 表格与正文的间距（用户要求 2026-12-06：表格和文本段之间太窄；随后裁定表题的段前/段后不动）：
# 只给表格后的第一段加段前距 200 twips
TBL_GAP_AFTER = 200


def table_spacing(doc: str):
    """表格后的第一段（非标题）加段前距；表题段不动（用户裁定）。返回 (doc, 处理数)。"""
    blocks = [(m.start(), m.end(), m.group(0)) for m in re.finditer(
        r'<w:p(?: [^>]*)?>.*?</w:p>|<w:tbl>.*?</w:tbl>', doc, flags=re.S)]
    edits = {}
    for i, (s, e, x) in enumerate(blocks):
        if not x.startswith('<w:tbl'):
            continue
        if i + 1 < len(blocks):
            nb = blocks[i + 1][2]
            if nb.startswith('<w:p') and 'w:val="Heading' not in nb and '<w:sectPr>' not in nb:
                edits[i + 1] = ('<w:spacing w:before="%d" w:after="0" w:line="480" w:lineRule="auto"/>'
                                % TBL_GAP_AFTER)
    for i in sorted(edits, reverse=True):
        s, e, x = blocks[i]
        doc = doc[:s] + _set_spacing(x, edits[i]) + doc[e:]
    return doc, len(edits)


def grid_tables(doc: str) -> str:
    """表格三件事：只留横线；单元格内所有 run（含 OMML 的 m:r）统一 9 pt；
    单元格段落单倍行距、无段前后距。返回处理后的 doc。"""
    def rpr_fix(mm):
        inner = mm.group(1)
        if '<w:sz ' in inner:
            return mm.group(0)
        return '<w:rPr>' + TBL_SZ + inner + '</w:rPr>'

    def tbl_repl(m):
        x = m.group(0)
        x = re.sub(r'<w:tblBorders>.*?</w:tblBorders>', '', x, flags=re.S)
        x = x.replace('</w:tblPr>', GRID + '</w:tblPr>')
        # 段落：单倍行距、无段前后距
        def ppr(pm):
            inner = re.sub(r'<w:spacing [^>]*/>', '', pm.group(1))
            return '<w:pPr>' + inner + TBL_SPACING + '</w:pPr>'
        x = re.sub(r'<w:pPr>(.*?)</w:pPr>', ppr, x, flags=re.S)
        x = re.sub(r'(<w:p(?: [^>]*)?>)(?!<w:pPr>)',
                   r'\1<w:pPr>' + TBL_SPACING + '</w:pPr>', x)
        # 字号：已有 sz 一律改 18；没有 rPr 的 run 补一个；有 rPr 但没 sz 的补 sz
        x = re.sub(r'<w:sz w:val="\d+"\s*/>', '<w:sz w:val="18"/>', x)
        x = re.sub(r'<w:szCs w:val="\d+"\s*/>', '<w:szCs w:val="18"/>', x)
        x = re.sub(r'<w:rPr>((?:(?!</w:rPr>).)*)</w:rPr>', rpr_fix, x,
                   flags=re.S)
        x = re.sub(r'(<(?:w|m):r>)(?!<w:rPr>)',
                   r'\1<w:rPr>' + TBL_SZ + '</w:rPr>', x)
        # 表格不跨页：每行 cantSplit；除末行外所有段落 keepNext（把整张表钉在同一页）
        def tr_fix(t):
            t0 = t.group(0)
            if '<w:trPr>' in t0:
                return t0.replace('<w:trPr>', '<w:trPr><w:cantSplit/>', 1)
            return t0.replace('<w:tr>', '<w:tr><w:trPr><w:cantSplit/></w:trPr>', 1)
        x = re.sub(r'<w:tr>.*?</w:tr>', tr_fix, x, flags=re.S)
        rows = list(re.finditer(r'<w:tr>.*?</w:tr>', x, flags=re.S))
        for r in reversed(rows[:-1]):
            row2 = re.sub(r'(<w:pPr>(?:<w:pStyle [^>]*/>)?)',
                          r'\1<w:keepNext/>', r.group(0))
            x = x[:r.start()] + row2 + x[r.end():]
        return x
    return re.sub(r'<w:tbl>.*?</w:tbl>', tbl_repl, doc, flags=re.S)


# --------------------------------------------------- dpi-aware image sizing --
def _img_dpi(data: bytes, name: str):
    """Return (w_px, h_px, dpi) from PNG pHYs / JPEG JFIF density metadata.
    Returns dpi=None when the file carries no usable physical-size info."""
    import struct

    if name.lower().endswith('.png'):
        w = h = dpi = None
        pos = 8
        while pos < len(data) - 8:
            ln = struct.unpack('>I', data[pos:pos + 4])[0]
            typ = data[pos + 4:pos + 8]
            body = data[pos + 8:pos + 8 + ln]
            if typ == b'IHDR':
                w, h = struct.unpack('>II', body[:8])
            if typ == b'pHYs' and len(body) >= 9:
                x = struct.unpack('>I', body[:4])[0]
                unit = body[8]
                if unit == 1 and x:
                    dpi = x * 0.0254          # px/m -> dpi
            pos += 12 + ln
        return w, h, dpi

    # jpeg: scan JFIF APP0 density + SOFn dims
    w = h = dpi = None
    pos = 2
    while pos < len(data) - 1:
        if data[pos] != 0xFF:
            pos += 1
            continue
        marker = data[pos + 1]
        if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
            pos += 2
            continue
        ln = struct.unpack('>H', data[pos + 2:pos + 4])[0]
        seg = data[pos + 4:pos + 2 + ln]
        if (marker == 0xE0 and seg[:5] == b'JFIF\x00'
                and len(seg) >= 10):
            units = seg[7]
            xd = struct.unpack('>H', seg[8:10])[0]
            if xd and units == 1:
                dpi = float(xd)              # dots/inch
            elif xd and units == 2:
                dpi = xd * 2.54              # dots/cm -> dpi
        if marker in (0xC0, 0xC1, 0xC2, 0xC3):
            h = struct.unpack('>H', seg[1:3])[0]
            w = struct.unpack('>H', seg[3:5])[0]
        if marker == 0xDA:
            break
        pos += 2 + ln
    return w, h, dpi


def size_images(doc: str, media_by_rid: dict, landscape=frozenset()):
    """Set each inline image to its DPI-intrinsic physical size, capped at
    the text width. Images without DPI metadata keep pandoc's own sizing
    (96 dpi assumption + page-width cap). Images whose media name is in
    `landscape` are sized for a landscape page (LAND_W_EMU x LAND_H_EMU)."""
    stats = {'dpi': 0, 'capped': 0, 'default': 0, 'landscape': 0}
    sizes = []

    def repl(m):
        block = m.group(0)
        rid = re.search(r'r:embed="(rId\d+)"', block)
        if not rid:
            return block
        name, data = media_by_rid.get(rid.group(1), (None, None))
        if not data:
            return block
        descr = re.search(r'pic:cNvPr descr="([^"]+)"', block)
        label = (descr.group(1).split('/')[-1] if descr and descr.group(1)
                 else name or '?')
        w, h, dpi = _img_dpi(data, name or '')
        is_land = (name or '') in landscape or (descr and
                   descr.group(1).split('/')[-1] in landscape)
        if not (w and h and dpi):
            stats['default'] += 1
            cx = re.search(r'<wp:extent cx="(\d+)"', block)
            sizes.append((label, round(int(cx.group(1)) / 360000, 1)
                          if cx else '?', 'no-dpi (pandoc default)'))
            return block
        cx = w / dpi * 914400.0
        cy = h / dpi * 914400.0
        if is_land:
            # 横向页上的图：媒体文件已在 main() 里逆时针旋转 90°（源文件是横版图顺时针转 90°
            # 存成的竖图），这里只需按横向页的宽高上限缩放，不需要旋转属性
            k = min(1.0, LAND_W_EMU / cx, LAND_H_EMU / cy)
            cx, cy = cx * k, cy * k
            stats['landscape'] += 1
            note = 'dpi, landscape page (media rotated CCW)'
        elif cx > TEXT_W_EMU:
            cy *= TEXT_W_EMU / cx
            cx = float(TEXT_W_EMU)
            stats['capped'] += 1
            note = 'dpi, capped to text width'
        else:
            stats['dpi'] += 1
            note = 'dpi'
        sizes.append((label, round(cx / 360000, 1), note))
        block = re.sub(r'(<wp:extent cx=")\d+(" cy=")\d+("\s*/>)',
                       lambda mm: mm.group(1) + str(int(cx)) + mm.group(2)
                       + str(int(cy)) + mm.group(3), block, count=1)
        block = re.sub(r'(<a:ext cx=")\d+(" cy=")\d+("\s*/>)',
                       lambda mm: mm.group(1) + str(int(cx)) + mm.group(2)
                       + str(int(cy)) + mm.group(3), block, count=1)
        return block

    doc = re.sub(r'<w:drawing>.*?</w:drawing>', repl, doc, flags=re.S)
    return doc, stats, sizes


# ------------------------------------------------------------------- main ---
def main(md_path, out_path):
    raw = open(md_path, encoding='utf-8').read()
    txt = re.sub(r'\s*\\tag\{([^}]+)\}', r'\\qquad\\text{(\1)}', raw)
    # 横向整页图标记：![alt](path){.landscape} —— 记下文件名，标记本身剥掉
    land_names = set(os.path.basename(p) for p in re.findall(
        r'!\[[^\]]*\]\(([^)]+)\)\{\.\s*landscape\s*\}', txt))
    txt, n_land = re.subn(r'\{\.\s*landscape\s*\}', '', txt)
    # 语言判定只看正文：图片路径里的中文文件名不算（EN 稿的 figures/ 就是中文名）
    prose = re.sub(r'!\[[^\]]*\]\([^)]*\)', '', raw)
    lang = 'zh-CN' if CJK_RE.search(prose) else 'en'
    use_lang(lang)
    # ##### 及更深的标题仅是作者写作提示：整行剥离（含换行），不显示也不留空行
    txt, n_hint = re.subn(r'^#{5,}[^\n]*\n?', '', txt, flags=re.M)
    txt, n_refparas = refs_fence_to_paras(txt)
    txt, n_refs = bold_first_fig_refs(txt)
    tmp_md = '_tmp_build.md'
    open(tmp_md, 'w', encoding='utf-8').write(txt)
    print('reference fence -> paragraphs:', n_refparas)
    print('author-hint headings (#####) stripped:', n_hint)
    print('first-occurrence figure refs bolded in body:', n_refs)

    ref = subprocess.run(
        ['pandoc', '--print-default-data-file', 'reference.docx'],
        capture_output=True, check=True).stdout
    tmp_ref = '_tmp_ref.docx'
    open(tmp_ref, 'wb').write(ref)
    with zipfile.ZipFile(tmp_ref) as zin:
        entries = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        infos = zin.infolist()
    entries['word/styles.xml'] = patch_styles(
        entries['word/styles.xml'].decode('utf-8')).encode('utf-8')
    d = entries['word/document.xml'].decode('utf-8')
    d = re.sub(r'<w:sectPr.*?</w:sectPr>', SECTPR, d, flags=re.S)
    entries['word/document.xml'] = d.encode('utf-8')
    with zipfile.ZipFile(tmp_ref, 'w', zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            zout.writestr(info.filename, entries[info.filename])

    tmp_out = '_tmp_out.docx'
    subprocess.run(['pandoc', '-f', 'markdown-implicit_figures',
                    tmp_md, '-o', tmp_out,
                    '--reference-doc=' + tmp_ref,
                    '--resource-path=.', '--metadata', 'lang=' + lang],
                   check=True)

    with zipfile.ZipFile(tmp_out) as zin:
        entries = {i.filename: zin.read(i.filename) for i in zin.infolist()}
        infos = zin.infolist()
    doc = entries['word/document.xml'].decode('utf-8')
    n_math = doc.count('Cambria Math')
    doc, n_caps = captions_sub(doc)
    doc = center_images(doc)
    rels = entries['word/_rels/document.xml.rels'].decode('utf-8')
    media_by_rid = {}
    for rid, tgt in re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels):
        if 'media/' in tgt:
            key = 'word/' + tgt.lstrip('/')
            if key in entries:
                media_by_rid[rid] = (tgt.split('/')[-1], entries[key])
    # pandoc 把媒体复制成 media/rIdNN.png，文件名丢失；横向图按 drawing 的 descr（原路径）匹配
    land_rids = set(rid for rid, (nm, _) in media_by_rid.items() if nm in land_names)
    for blk in re.findall(r'<w:drawing>.*?</w:drawing>', doc, flags=re.S):
        rid = re.search(r'r:embed="(rId\d+)"', blk)
        descr = re.search(r'pic:cNvPr descr="([^"]+)"', blk)
        if rid and descr and os.path.basename(descr.group(1)) in land_names:
            land_rids.add(rid.group(1))
    print('landscape figures:', sorted(land_names), '-> rIds', sorted(land_rids))
    # 横向图：媒体文件本体逆时针旋转 90°（比 a:xfrm rot 更稳，LibreOffice 等也能渲染）
    for rid in land_rids:
        nm, data = media_by_rid[rid]
        target = next(t for r_, t in re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels) if r_ == rid)
        new, ok = rotate_media_ccw(data, nm)
        if ok:
            entries['word/' + target.lstrip('/')] = new
            media_by_rid[rid] = (nm, new)
        print('  media rotated CCW:', nm, 'ok' if ok else 'FAILED (Pillow missing)')
    doc, img_stats, img_sizes = size_images(doc, media_by_rid, land_names)
    doc, eq = equations_sub(doc)
    doc, n_sq = square_accent_sub(doc)
    print('Gordon–Schowalter squares enlarged:', n_sq)
    doc = grid_tables(doc)
    doc, n_fit = fit_table_widths(doc)
    print('tables fitted to content:', n_fit)
    doc, n_gap = table_spacing(doc)
    print('table gap paragraphs adjusted:', n_gap)
    doc, n_refstyled = style_references(doc)
    print('reference paragraphs styled:', n_refstyled)
    doc, n_titleblock = title_block_sub(doc)
    print('title-block paragraphs un-indented:', n_titleblock)
    doc, n_landsec = landscape_sections(doc, land_rids)
    print('landscape sections inserted:', n_landsec)
    entries['word/document.xml'] = doc.encode('utf-8')
    with zipfile.ZipFile(tmp_out, 'w', zipfile.ZIP_DEFLATED) as zout:
        for info in infos:
            zout.writestr(info.filename, entries[info.filename])

    # ---- verify ----
    import xml.dom.minidom
    with zipfile.ZipFile(tmp_out) as z:
        d = z.read('word/document.xml').decode('utf-8')
        s = z.read('word/styles.xml').decode('utf-8')
    xml.dom.minidom.parseString(d.encode('utf-8'))
    xml.dom.minidom.parseString(s.encode('utf-8'))
    print('XML well-formed: True')
    paras = re.findall(r'<w:p(?: [^>]*)?>.*?</w:p>', d, flags=re.S)
    imgs = [p for p in paras if '<w:drawing' in p]
    imgs_c = sum('<w:jc w:val="center"/>' in p for p in imgs)
    tbls = len(re.findall(r'<w:tbl>', d))
    tbls_b = len(re.findall(r'<w:tblBorders>', d))
    tbl_blocks = re.findall(r'<w:tbl>.*?</w:tbl>', d, flags=re.S)
    tbl_rules_ok = all(
        'w:insideV w:val="nil"' in b and 'w:left w:val="nil"' in b
        and b.count('w:val="single"') == 3 for b in tbl_blocks)
    tbl_sz_ok = all(
        not re.search(r'<w:sz w:val="(?!18")\d+"', b)
        and len(re.findall(r'<(?:w|m):r>', b)) == len(re.findall(
            r'<(?:w|m):r><w:rPr>(?:(?!</w:rPr>).)*<w:sz w:val="18"',
            b, flags=re.S)) for b in tbl_blocks)
    caps = [p for p in paras
            if re.match(r'^' + CAP_RE, _plain(p))
            and CAP_SZ in p]
    caps_b = sum(bool(re.search(r'<w:r><w:rPr><w:b/><w:bCs/>', p))
                 for p in caps)
    capmath_ok = all(
        len(re.findall(r'<m:r>', p)) ==
        len(re.findall(r'<m:r><w:rPr>' + CAP_SZ, p)) for p in caps)
    eq_paras = [p for p in paras if '<w:tab/></w:r><m:oMath' in p]
    eq_num = sum(bool(re.search(
        r'<w:tab/><w:t xml:space="preserve">\(S?\d+\)</w:t></w:r>', p))
        for p in eq_paras)
    # 诊断：公式段里除编号外是否还拖着正文（md 中 $$ 闭合行后缺空行时 pandoc 会并入同段）
    eq_dirty = 0
    for p in eq_paras:
        q = re.sub(r'<m:oMath>.*?</m:oMath>', '', p, flags=re.S)
        q = re.sub(r'<w:tab/><w:t xml:space="preserve">\(S?\d+\)</w:t></w:r>',
                   '', q)
        if re.search(r'<w:t(?: [^>]*)?>[^<]*\S', q):
            eq_dirty += 1
    omathpara_left = d.count('<m:oMathPara')
    math_ok = d.count('Cambria Math') == n_math
    marg_ok = 'w:left="1800"' in d and 'w:top="1440"' in d
    # 按 run（即首现 token）计数而非按段：一段里可能有两个首现（如 "Fig. 3(b) … Fig. S3"）
    bold_refs = sum(len(re.findall(
        r'<w:r><w:rPr>(?:(?!</w:rPr>).)*<w:b\s*/>(?:(?!</w:rPr>).)*</w:rPr>'
        r'<w:t[^>]*>\s*(?:Figure|Fig\.|Figs\.|图)', p, flags=re.S))
        for p in paras if not re.match(r'^' + CAP_RE, _plain(p)))
    print('images: {} total, {} centered'.format(len(imgs), imgs_c))
    print('image sizing: {} by dpi, {} dpi-capped, {} no-dpi default, {} landscape'
          .format(img_stats['dpi'], img_stats['capped'],
                  img_stats['default'], img_stats.get('landscape', 0)))
    for name, cm, note in img_sizes:
        print('  {:<32} {:>6} cm  ({})'.format(name, cm, note))
    print('tables: {} total, {} bordered, rules horizontal-only: {}, '
          'text 9pt: {}'.format(tbls, tbls_b, tbl_rules_ok, tbl_sz_ok))
    print('captions: {} styled, {} bold-label, math-sized ok: {}'
          .format(len(caps), caps_b, capmath_ok))
    print('display eqs: {} total, {} numbered-right, oMathPara left: {}'
          .format(len(eq_paras), eq_num, omathpara_left))
    print('body bold fig-ref tokens:', bold_refs,
          '(expected {} bolded tokens)'.format(n_refs))
    print('Cambria Math preserved:', math_ok, '| margins ok:', marg_ok)
    # 期望值从本次 md 自身推算（原先写死某一份手稿的快照计数，换稿即误判）
    n_caps_exp = (len(re.findall(
        r'(?m)^\*\*(?:Figure|Fig\.|Figs\.|图|表)\s*S?\d+\*\*(?=\s|$)', txt))
        + len(re.findall(r'(?m)^(?:Table|表)\s*S?\d+\.\s', txt)))
    n_eq_exp = txt.count('$$') // 2
    n_eqnum_exp = raw.count('\\tag{')
    # 题注行里的行内公式总数（与 docx 题注段里的 <m:oMath> 数对账）
    cap_lines = [ln for ln in txt.split('\n')
                 if re.match(r'^\*\*(?:Figure|Fig\.|Figs\.|图|表)\s*S?\d+\*\*(?=\s|$)', ln)
                 or re.match(r'^(?:Table|表)\s*S?\d+\.\s', ln)]
    n_capmath_exp = sum(len(re.findall(r'(?<!\$)\$(?!\$)([^$\n]+?)\$(?!\$)', ln))
                        for ln in cap_lines)
    # 题名块段落：Heading1 之后到第一个 Heading2 之间，应全部无缩进、左对齐
    i0 = next((i for i, p in enumerate(paras) if 'w:val="Heading1"' in p), None)
    i1 = next((i for i in range((i0 or 0) + 1, len(paras))
               if 'w:val="Heading2"' in paras[i]), len(paras)) if i0 is not None else 0
    tb = paras[(i0 or 0) + 1:i1] if i0 is not None else []
    n_tb_total = len(tb)
    n_tb_ok = sum('w:firstLine="0"' in p and '<w:jc w:val="left"/>' in p for p in tb)
    print('expected from md: captions {}, display eqs {}, numbered {}'
          .format(n_caps_exp, n_eq_exp, n_eqnum_exp))
    checks = [
        ('images centered', imgs_c == len(imgs)),
        ('tables bordered', tbls_b == tbls),
        ('table rules horizontal-only', tbl_rules_ok),
        ('table text 9 pt', tbl_sz_ok),
        # 列宽按内容分配：gridCol 之和 = 版心宽，每个单元格 tcW = 所在列 gridCol
        ('table widths fitted', all(
            (lambda g: sum(g) == 8306 and all(
                int(re.search(r'<w:tcW w:w="(\d+)"', tc).group(1)) in g
                for tc in re.findall(r'<w:tc>.*?</w:tc>', b, flags=re.S)))(
                [int(v) for v in re.findall(r'<w:gridCol w:w="(-?\d+)"', b)])
            for b in tbl_blocks)),
        ('table gaps', ('w:before="%d"' % TBL_GAP_AFTER) in d and n_gap >= 1),
        # 同页/不跨页规则
        ('figures keep with caption',
         all('<w:keepNext/>' in p for p in imgs)),
        ('captions keep lines', all('<w:keepLines/>' in p for p in caps)),
        ('tables unsplittable', all(
            (lambda rows: b.count('<w:cantSplit/>') == len(rows)
             and all('<w:keepNext/>' in r for r in rows[:-1]))(
                re.findall(r'<w:tr>.*?</w:tr>', b, flags=re.S))
            for b in tbl_blocks)),
        ('landscape sections', d.count('w:orient="landscape"') == n_land
         and img_stats.get('landscape', 0) == n_land
         # 分节符只挂在空段落上（正文段带分节符会使其末行被两端对齐拉满）
         and all('<w:t' not in p and '<w:drawing' not in p
                 for p in paras if '<w:sectPr>' in p)),
        ('captions styled', len(caps) == n_caps_exp),
        ('caption labels bold', caps_b == len(caps)),
        ('caption math sized', capmath_ok),
        ('display eqs laid out', len(eq_paras) == n_eq_exp),
        ('eq numbers right', eq_num == n_eqnum_exp),
        ('oMathPara stripped', omathpara_left == 0),
        ('first fig refs bolded', bold_refs >= n_refs),
        ('Cambria Math preserved', math_ok),
        ('margins', marg_ok),
        ('eq paragraphs clean', eq_dirty == 0),
        ('eastAsia font by lang', 'w:eastAsia="%s"' % EA_FONT.get(lang, TNR) in s),
        ('heading4 styled', 'Heading4' in s or not re.search(r'(?m)^#### ', raw)),
        # 题注里的行内公式必须一个不少（2026-12-06：标签加粗曾把 run 之间的公式整段丢掉）
        ('caption math preserved', sum(p.count('<m:oMath>') for p in caps) == n_capmath_exp),
        ('title block un-indented', n_tb_ok == n_tb_total),
        ('hyperlinks plain', 'w:color w:val="auto"' in re.search(
            r'<w:style [^>]*w:styleId="Hyperlink".*?</w:style>', s, flags=re.S).group(0)
         if re.search(r'w:styleId="Hyperlink"', s) else True)]
    if eq_dirty:
        print('WARNING: {} equation paragraph(s) carry body text beside the '
              'equation/number -> insert a blank line after the closing $$ '
              'in the md'.format(eq_dirty))
    print('checks: ' + ', '.join('{}={}'.format(k, 'ok' if v else 'FAIL')
                                  for k, v in checks))
    ok = all(v for _, v in checks)
    if not ok:
        for f in (tmp_md, tmp_ref):
            if os.path.exists(f):
                os.remove(f)
        print('VERIFICATION FAILED; inspect _tmp_out.docx')
        sys.exit(1)

    try:
        os.replace(tmp_out, out_path)
        print('OK, rebuilt:', out_path)
    except PermissionError:
        alt = out_path.replace('.docx', '-new.docx')
        os.replace(tmp_out, alt)
        print('TARGET LOCKED (close Word?). Wrote instead:', alt)
    finally:
        for f in (tmp_md, tmp_ref):
            if os.path.exists(f):
                os.remove(f)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])
