"""按 YAML 规则检查一篇 .docx，输出 Markdown 报告。

解析全部交给 docmodel（一次解析、统一口径），段落类型判定交给 classifier
（位置感知）。本模块只负责「比对规则」和「写报告」。

用法:
    python check_docx.py input.docx --rules rules/xxx.yaml --report report.md
"""

import argparse
import re
import sys
import zipfile
from collections import Counter

import yaml
from lxml import etree

from classifier import NUM_PATTERNS, classify, cover_kind
from docmodel import W, has_drawing, has_inline_drawing, load, stage
from textfix import caption_gap_pos, punct_fixes


# --------------------------------------------------------------------------
# 异常 → 人能看懂的中文
# --------------------------------------------------------------------------
# 界面和两个命令行入口共用这一份。放在这里而不是 gui_worker，是因为
# gui_worker 依赖 Qt（QThread），核心层不能反过来引它——而命令行也要说人话。
# 翻译逻辑只有一份，就不会出现"界面说得好好的、命令行甩 traceback"。
#
# 顺序重要：先匹配子类/更具体的。KeyError 放在最后面之前，
# 因为 zipfile 读不到部件时抛的就是 KeyError。
ERROR_MESSAGES = [
    (zipfile.BadZipFile, "这不是有效的 .docx 文件（可能是 .doc，或者文件已损坏）"),
    (FileNotFoundError, "找不到文件，可能已被移动或删除"),
    (PermissionError, "文件被 WPS / Word 占用，请先关掉再试"),
    (etree.XMLSyntaxError, "文档内部的 XML 损坏，解析不了"),
    (yaml.YAMLError, "规则文件格式有误"),
    (KeyError, "文档里缺少必要的部件（如 word/document.xml），可能不是 Word 生成的文档"),
    (ValueError, "参数不对——最常见的是输出路径和原文件相同"),
    (TypeError, "规则文件内容类型不符（比如该是数字的地方写了文字）"),
    (MemoryError, "文件太大，内存不够"),
]


class OutputPathError(Exception):
    """输出路径本身有问题（目录不存在、没权限之类）。

    单独一类是因为默认的 ValueError 提示语是"输出路径和原文件相同"，
    套在别的路径问题上会把人带偏。
    """


def friendly_error(exc):
    """把异常翻成中文。返回 (异常类名, 提示语)。"""
    if isinstance(exc, OutputPathError):
        return type(exc).__name__, str(exc)
    for cls, msg in ERROR_MESSAGES:
        if isinstance(exc, cls):
            return type(exc).__name__, msg
    return type(exc).__name__, f"出错了：{exc}"


def known_error(exc):
    """这个异常认得吗？

    命令行靠它决定要不要把 traceback 亮出来：认得的翻成中文，不认得的原样抛
    ——那才是真出了 bug，把 traceback 藏掉反而没法排查。
    """
    return isinstance(exc, OutputPathError) or any(
        isinstance(exc, cls) for cls, _ in ERROR_MESSAGES)


def cli_guard(fn):
    """命令行入口的收尾。用法：`cli_guard(main)`。"""
    try:
        return fn()
    except Exception as exc:                       # noqa: BLE001
        if not known_error(exc):
            raise
        sys.exit(f"错误：{friendly_error(exc)[1]}")


# --------------------------------------------------------------------------
# 报告
# --------------------------------------------------------------------------


class Report:
    def __init__(self):
        self.items = []

    def add(self, level, category, msg, loc="", key=None, ok=None, total=None,
            skip_fix=False, group="format"):
        self.items.append({"level": level, "category": category, "msg": msg,
                           "loc": loc, "key": key, "ok": ok, "total": total,
                           "skip_fix": skip_fix, "group": group})

    def count(self, level, group=None):
        return sum(1 for i in self.items if i["level"] == level
                   and (group is None or i.get("group") == group))

    def content_count(self):
        return sum(1 for i in self.items if i.get("group") == "content")

    def priority(self):
        """挑出最值得先看的条目。

        判断依据不是"规则多重要"，而是"人眼看不看得见"：
          - 错误：一律置顶
          - 整体不符规范（0 段符合）：属于系统性错误
          - 章节标题类：在页面上最显眼
        其余（如某类型里 2 段字号异常）留在完整清单里，不往上顶。
        """
        out = []
        for i in self.items:
            if i.get("group") == "content":
                continue        # 内容/结构要求在单独一栏，不混进格式重点区
            if i["level"] == "error":
                out.append(i)
            elif i["level"] == "warn" and i.get("ok") == 0:
                out.append(i)
            elif i["level"] == "warn" and i.get("key") in TITLE_KEYS:
                out.append(i)
        return out


# 章节标题类：在页面上最显眼，出问题优先报
TITLE_KEYS = {"heading1", "heading2", "heading3", "heading4",
              "abstract_title", "abstract_en_title", "abstract_keywords",
              "abstract_en_keywords", "reference_title", "ack_title",
              "appendix_title", "toc_title"}


# --------------------------------------------------------------------------
# 哪些问题格式化器能自己修、修到哪一层
# --------------------------------------------------------------------------
# 写成显式映射，而不是让人从报告里猜。报告和界面共用这一份。
# 没登记的按"需人工修改"处理——宁可说保守，也别让人以为会自动修。
#
# 这个映射是被一次审查逼出来的：脚注编号检查器报 warn，格式化器里却根本没有
# 写 footnotePr 的代码（"脚注" 这个词只在 docmodel 的读取侧出现）。报告里看不出来，
# 看的人会以为它会自己修好。
FIX_KIND = {
    # 改 w:sectPr
    "页边距": "文档级",
    "页面尺寸": "文档级",
    "页码": "文档级",
    "页眉页脚": "文档级",
    # 改 word/styles.xml 与段落的 pStyle
    "字号": "样式级",
    "中文字体": "样式级",
    "西文字体": "样式级",
    "行距": "样式级",
    "段前": "样式级",
    "段后": "样式级",
    "首行缩进": "样式级",
    "左缩进": "样式级",
    "对齐": "样式级",
    # 改样式里的 keepNext / keepLines（规范未明写，老师的常见要求）
    "跨页保护": "样式级",
    "封面缩进": "样式级",
    "封面字体": "样式级",
    # 改 w:t 里的字
    "图题格式": "文本级",
    "表题格式": "文本级",
    "标点": "文本级",
    "异常字符": "文本级",
    "字符混用": "文本级",
    # 内容问题，改了等于替作者做决定，一律不自动修
    "脚注": None,
    "标题与正文同段": None,
    "缺失章节": None,
    "中英题注不符": None,
    "编号顺序": None,
    "关键词": None,
    "字数": None,
    # 表格跨页：涉及“哪一行算表头”，不替用户判断，只给位置和提示
    "表格跨页": None,
    # 图注跨页：用户明确要求只提示，手动在 WPS 里改
    "图注跨页": None,
    # 声明页与图表题注：内容/版式问题，不自动改
    "原创性声明": None,
    "图表缺题注": None,
    # 内容/结构类检查：只报告，不改
    "标题序号": None,
    "关键词格式": None,
    "参考文献格式": None,
    "分页": None,
    "图片表格格式": None,
    "题注格式": None,
    "标题字距": None,
    "摘要字数": None,
    "结论字数": None,
    "正文字数": None,
    "参考文献数量": None,
    "外文文献占比": None,
    "目录层级": None,
    # 说明性条目：告诉用户"有几处没能判定"，不是格式问题本身
    "可读性": None,
}


FIXABLE_LABEL = "支持自动排版"
MANUAL_LABEL = "建议手动修改"

# 规则键级别的例外：分类上"能自动修"，落在这些章节上也不行。
# 目录条目由 TOC 域生成，改 pStyle 会在刷新目录时被 Word 覆盖，
# 所以格式化器只报不改（见 formatter 里跳过它们的说明）。
#
# 为什么不能只按分类判：分类的粒度是「字号」「对齐」，同是「字号」，
# 正文标题修得了、目录条目修不了。只看分类会标成"支持自动排版"，
# 用户点了自动排版却发现目录纹丝不动——报告等于在承诺工具不会做的事。
# 格式化器直接引用这个集合，两边不可能各说各话。
SKIP_FIX_KEYS = {"toc_entry_front", "toc_entry_1", "toc_entry_2", "toc_entry_3"}


def fix_kind(category, key=None, skip_fix=False):
    """内部层次（文档级/样式级/文本级），给悬停提示用；不自动修返回 None。

    key 是该条问题对应的规则键（如 toc_entry_2）。同一个分类落在不同章节上，
    能不能自动修未必一样，所以要看键，不能只看分类。

    skip_fix：这一条涉及的段落里有含引用域/工具会跳过的段，格式化器
    动不了它，必须按“建议手动修改”显示，不能承诺自动排。
    """
    if skip_fix or key in SKIP_FIX_KEYS:
        return None
    return FIX_KIND.get(category)


def fix_hint(category, key=None, skip_fix=False):
    """报告里那条问题后面跟的标记。

    给用户看的只有两种说法：工具会不会自己处理。
    FIX_KIND 里那个"文档级/样式级/文本级"是内部实现分层，对用户没意义，
    所以只放进界面的悬停提示（见 fix_kind），不印在报告上。
    """
    return (f"　`{FIXABLE_LABEL}`"
            if fix_kind(category, key, skip_fix) else f"　`{MANUAL_LABEL}`")


def para_loc(p, n=28):
    """问题的位置：先给段落开头几个字，段号缩进括号里。

    段号是给开发者定位用的，对用户毫无意义；段落开头那几个字才是可操作的
    ——在 WPS 里 Ctrl+F 一搜就到。段号留在后面，我调试时还看得到。
    """
    t = " ".join(p.text.split())
    if not t:
        return f"段{p.index}"
    return f"{t[:n]}{'…' if len(t) > n else ''}（段{p.index}）"


def _show(kind, val):
    return {"lines": f"{val}行", "pt": f"{val}磅"}.get(kind, str(val))


def _src_text(src):
    """把"不符的那些段，格式值是从哪层来的"翻成人话。

    同一段字号不对，如果值写在 run 上，说明有人手工改过；
    如果来自样式链，说明样式定义本身有问题。修法完全不同，
    所以报告要能把这两种情况区分开。
    """
    if not src:
        return ""
    names = {"run": "直接格式", "style": "样式", "theme": "主题字体",
             "default": "文档默认", "para": "段落直接设置", None: "未解析"}
    parts = [f"{names.get(k, k)} {n} 段"
             for k, n in sorted(src.items(), key=lambda x: -x[1])]
    return "；来源：" + "、".join(parts)


def check_dist(rep, tag, desc, dist, want, fmt, loc, level="warn", key=None,
               src=None, skip_fix=False):
    """按『分布』而非单个代表值比对：符合多少段、不符多少段。"""
    if not dist:
        return
    bad = {v: n for v, n in dist.items() if v != want}
    if not bad:
        return
    ok = sum(n for v, n in dist.items() if v == want)
    detail = "，".join(f"{fmt(v)}×{n}"
                      for v, n in sorted(bad.items(), key=lambda x: -x[1])[:4])
    rep.add(level, tag, f"{desc}：规范要求 {fmt(want)}；符合 {ok} 段，"
                        f"不符 {sum(bad.values())} 段（{detail}）"
                        + _src_text(src), loc,
            key=key, ok=ok, total=sum(dist.values()), skip_fix=skip_fix)


def expect_line_spacing(rule):
    t = rule.get("type")
    if t == "single":
        return ("multiple", 1.0)
    if t == "multiple":
        return ("multiple", float(rule["value"]))
    return (t, float(rule.get("value", 0)))


# --------------------------------------------------------------------------
# 页面与节
# --------------------------------------------------------------------------
def check_page(doc, rules, rep):
    want = rules["page"]["margins_cm"]
    bad_sections, ok_count = [], 0
    for sec in doc.sections:
        got = sec.margins_cm
        if any(abs((got.get(k) or -1) - want[k]) > 0.01 for k in want):
            bad_sections.append((sec.index, got))
        else:
            ok_count += 1
    if bad_sections:
        i, got = bad_sections[0]
        rep.add("error", "页边距",
                f"{len(bad_sections)}/{len(doc.sections)} 个节的页边距不符"
                f"（合规 {ok_count} 个）。首个偏差：节 {i} 上{got['top']} 下{got['bottom']} "
                f"左{got['left']} 右{got['right']}；规范要求 上{want['top']} 下{want['bottom']} "
                f"左{want['left']} 右{want['right']}",
                loc=f"节 {[b[0] for b in bad_sections]}")

    w, h = rules["page"]["width_mm"], rules["page"]["height_mm"]
    off = [s.index for s in doc.sections
           if s.page_w_cm and abs(s.page_w_cm * 10 - w) > 1]
    if off:
        rep.add("error", "页面尺寸", f"节 {off} 非 A4（{w}×{h}mm）", loc=str(off))

    for label, key, attr in (("页眉", "header_margin_cm", "header_margin_cm"),
                             ("页脚", "footer_margin_cm", "footer_margin_cm")):
        want = rules["page"].get(key)
        if want is None:
            continue
        bad = [s.index for s in doc.sections
               if getattr(s, attr) is None
               or abs(getattr(s, attr) - float(want)) > 0.01]
        if bad:
            rep.add("warn", "页眉页脚",
                    f"{len(bad)}/{len(doc.sections)} 个节的{label}边距不符"
                    f"（规范 {want}cm）",
                    loc=f"节 {bad}")


NUMFMT_CN = {
    "decimal": "阿拉伯数字", "upperRoman": "大写罗马数字",
    "lowerRoman": "小写罗马数字", "decimalEnclosedCircle": "①②③",
}


def check_page_numbering(doc, rules, rep):
    groups = {}
    for sec in doc.sections:
        groups.setdefault((sec.pg_num_fmt, sec.pg_num_start), []).append(sec.index)
    for (fmt, start), secs in sorted(groups.items(), key=lambda x: min(x[1])):
        rep.add("info", "页码",
                f"节 {sorted(secs)}：{NUMFMT_CN.get(fmt, fmt or '默认')}"
                + (f"，起始 {start}" if start else ""))
    kinds = {f for f, _ in groups}
    if "upperRoman" not in kinds:
        rep.add("warn", "页码", "未检测到大写罗马数字页码"
                "（规范：摘要到目录用 I,II,III）")

    fn = rules["styles"]["footnote"].get("marker_style")
    any_sec = doc.sections[0] if doc.sections else None
    fmt = next((s.footnote_fmt for s in doc.sections if s.footnote_fmt), None)
    rst = next((s.footnote_restart for s in doc.sections if s.footnote_restart), None)
    if fn == "circled":
        if fmt != "decimalEnclosedCircle":
            rep.add("warn", "脚注", f"规范要求脚注用 ①②③ 编号，实际 numFmt={fmt or '未设置'}")
        if rst != "eachPage":
            rep.add("warn", "脚注", f"规范要求脚注每页重新编号，实际 numRestart={rst or '未设置'}")


# --------------------------------------------------------------------------
# 结构
# --------------------------------------------------------------------------
def norm(s):
    return re.sub(r"\s+", "", s)


def missing_sections(doc, rules):
    """没检测到的必备章节名。检查器和排版器共用这一份判据。

    排版器也要它：在缺摘要、缺参考文献的稿子上排版，改动清单看起来一切正常，
    用户会以为文档没问题。得明说"缺这些"，而且缺得越多、定位越不准。
    """
    found = set()
    for t in doc.all_text(include_tables=True).split("\n"):
        t = norm(t)
        if not t or len(t) > 40:
            continue
        for s in rules["required_sections"]:
            if norm(s["label"]) in t:
                found.add(s["label"])
    return [s["label"] for s in rules["required_sections"]
            if s["key"] != "body_chapters" and s["label"] not in found]


def check_sections(doc, rules, rep):
    for label in missing_sections(doc, rules):
        rep.add("warn", "缺失章节", f"未检测到“{label}”", loc=label)


PAT_FIG = re.compile(r"^\s*图\s*(\d+)[.\-–](\d+)")
PAT_TAB = re.compile(r"^\s*表\s*(\d+)[.\-–](\d+)")
PAT_FIG_EN = re.compile(r"^\s*Fig(?:ure)?\.?\s*(\d+)[.\-–](\d+)", re.I)
PAT_TAB_EN = re.compile(r"^\s*Tab(?:le)?\.?\s*(\d+)[.\-–](\d+)", re.I)


NEWLINE = chr(10)      # 软回车（w:br）在段落文本里就是一个换行符


def _looks_like_numbered_heading(line):
    """这一行像不像带编号的标题（如 "3.2.3 xxx"）。

    复用分类器的编号模式，不另写一套——两处判据分叉过一次就够了。
    """
    return any(pat.match(line) for pat, lvl in NUM_PATTERNS if lvl >= 2)


def check_merged_headings(rows, rep):
    """标题和正文挤在同一个段落里（中间是软回车，不是回车）。

    这种段落整段超过标题长度上限（classifier.HEADING_MAX_LEN），分类器只能
    当正文处理——于是"标题的字体字号套不上"，用户会以为工具漏了。
    工具不该替作者拆段落（那是改结构），但必须说出来，否则就是默默不干活。
    """
    bad = []
    for r in rows:
        p = r.para
        if NEWLINE not in p.text or r.key.startswith("heading"):
            continue
        first = p.text.split(NEWLINE, 1)[0].strip()
        if len(first) > 45 or not _looks_like_numbered_heading(first):
            continue
        bad.append((p.index, first))
    if not bad:
        return
    where = "、".join("段" + str(i) for i, _ in bad[:4])
    rep.add("warn", "标题与正文同段",
            str(len(bad)) + " 处的第 1 行是标题，正文紧跟在同一个段落里（中间是软回车）。"
            "这种段落整段只能按正文排，标题的字体字号套不上——"
            "在 WPS 里把光标放到标题末尾按回车就能分开。"
            "例：" + repr(bad[0][1][:26]),
            loc=where + (" 等" if len(bad) > 4 else ""))


def _table_anchor(tbl):
    """给表格找个能在 WPS 里搜到的位置：优先中文表题，其次英文表题，
    再次紧邻的上一段文字，最后首行首格。"""
    prev = tbl.getprevious()
    near, en = [], None
    steps = 0
    while prev is not None and steps < 4:
        if etree.QName(prev).localname != "p":
            break
        txt = " ".join(
            "".join(t.text or "" for t in prev.iter(f"{W}t")).split())
        if txt:
            if PAT_TAB.match(txt):
                return txt            # 中文表题最理想
            if PAT_TAB_EN.match(txt):
                en = en or txt        # 英文表题先记着，中文可能还在上一段
            else:
                near.append(txt)
        prev = prev.getprevious()
        steps += 1
    if en:
        return en
    if near:
        return near[0]
    tr = tbl.find(f"{W}tr")
    tc = tr.find(f"{W}tc") if tr is not None else None
    if tc is not None:
        return " ".join("".join(t.text or "" for t in tc.iter(f"{W}t")).split())
    return ""


def check_pagination(doc, rows, rules, rep):
    """跨页相关的结构检查。

    docx 里没有“第几页”，自动分页要渲染后才知道。这里查的是可控的结构属性：
    标题有没有设「与下段同页 / 段中不分页」，表格行有没有禁止跨页断行、
    首行有没有设重复表头。缺了这些，跨页时就会出问题。
    """
    guard = rules.get("pagination_guard") or {}
    if guard.get("heading_keep", True):
        per = {}
        for r in rows:
            if r.key not in ("heading1", "heading2", "heading3", "heading4"):
                continue
            p = r.para
            if not p.text.strip():
                continue
            rec = per.setdefault(r.key, {"n": 0, "ok": 0, "first": p})
            rec["n"] += 1
            if p.pformat.get("keep_next") and p.pformat.get("keep_lines"):
                rec["ok"] += 1
        for key in ("heading1", "heading2", "heading3", "heading4"):
            rec = per.get(key)
            if not rec or rec["ok"] == rec["n"]:
                continue
            desc = (rules.get("styles", {}).get(key) or {}).get("desc", key)
            rep.add("warn", "跨页保护",
                    f"{desc}：{rec['n']} 段里有 {rec['n'] - rec['ok']} 段没设"
                    "「与下段同页 + 段中不分页」，可能被排到页底、和下文分开"
                    "（规范未明写，老师通常会要求；自动排版会补上）",
                    loc=f"首个：{para_loc(rec['first'])}", key=key,
                    ok=rec["ok"], total=rec["n"])

    # 图题、图注、表题、表注通常是一组。段与段之间没设「与下段同页」，
    # 分页时就会从中间断开（用户实测：图注和图题分到了两页）。
    # 长图注自己也需要「段中不分页」，否则会被切成两半。
    # 两项合并成一条提示，避免每张图报三四条。
    fig_keys = {"figure_caption", "figure_note", "table_caption", "table_note"}
    run = []

    def flush_fig_run(items):
        if not items:
            return
        missing_next = sum(
            1 for a, b in zip(items, items[1:])
            if not a.para.pformat.get("keep_next")) if len(items) > 1 else 0
        # 短注释（如“注：标记*的为定量离子”）不可能跨页，不报。
        notes = [r for r in items
                 if r.key in ("figure_note", "table_note")
                 and (len(r.para.text.strip()) >= 30
                      or "；" in r.para.text or ";" in r.para.text)]
        missing_lines = [r for r in notes
                         if not r.para.pformat.get("keep_lines")]
        if not missing_next and not missing_lines:
            return
        parts = []
        if missing_next:
            parts.append(f"{missing_next} 处没设「与下段同页」")
        if missing_lines:
            parts.append(f"{len(missing_lines)} 段图注/表注没设「段中不分页」")
        rep.add("info", "图注跨页",
                "这组图题/图注有 " + "、".join(parts) +
                "，跨页时可能被拆开。在 WPS 里选中前一段勾「与下段同页」，"
                "图注再勾「段中不分页」。",
                loc=para_loc(items[0].para))

    for r in rows:
        if r.key in fig_keys and r.para.text.strip():
            run.append(r)
        else:
            flush_fig_run(run)
            run = []
    flush_fig_run(run)

    if doc.root is None:
        return
    para_key = {r.para.element: r.key for r in rows}
    for idx, tbl in enumerate(doc.root.iter(f"{W}tbl"), 1):
        trs = tbl.findall(f"{W}tr")
        if not trs:
            continue
        # 封面信息表不参与：它不会跨页，报了只是噪声。
        keys = [para_key.get(p) for p in tbl.iter(f"{W}p")]
        keys = [k for k in keys if k]
        if keys and sum(1 for k in keys if k == "cover") >= len(keys) / 2:
            continue
        no_split = sum(1 for tr in trs
                       if tr.find(f"{W}trPr/{W}cantSplit") is not None)
        header = trs[0].find(f"{W}trPr/{W}tblHeader") is not None
        problems = []
        if no_split < len(trs):
            problems.append(f"{len(trs) - no_split} 行没禁止跨页断行，"
                            "跨页时一行可能被切成两半")
        if not header:
            problems.append("首行没设「重复标题行」，跨页后下一页不会重复表头")
        if not problems:
            continue
        anchor = _table_anchor(tbl)
        loc = f"表格{idx}" + (f"（{anchor[:28]}）" if anchor else "")
        rep.add("warn", "表格跨页",
                "；".join(problems) + "。规范要求续表重复表头，"
                "请在 WPS 的表格属性里手动设置。", loc=loc)


def check_missing_captions(doc, rows, rep):
    """表格/图片有没有题注。工具只报告，不替作者编号写题名。"""
    if doc.root is None:
        return

    para_key = {r.para.element: r.key for r in rows}
    for idx, tbl in enumerate(doc.root.iter(f"{W}tbl"), 1):
        trs = tbl.findall(f"{W}tr")
        if not trs:
            continue
        keys = [para_key.get(p) for p in tbl.iter(f"{W}p")]
        keys = [k for k in keys if k]
        if keys and sum(1 for k in keys if k == "cover") >= len(keys) / 2:
            continue
        prev = tbl.getprevious()
        cap = None
        for _ in range(4):
            if prev is None or etree.QName(prev).localname != "p":
                break
            t = " ".join(
                "".join(x.text or "" for x in prev.iter(f"{W}t")).split())
            if t:
                cap = t
                break
            prev = prev.getprevious()
        anchor = _table_anchor(tbl)
        loc = f"表格{idx}" + (f"（{anchor[:28]}）" if anchor else "")
        if cap is None or not (PAT_TAB.match(cap) or PAT_TAB_EN.match(cap)):
            rep.add("warn", "图表缺题注",
                    "表格没有题注（规范要求“表N.N 表名”放在表格上方）",
                    loc=loc)
        elif not PAT_TAB.match(cap):
            rep.add("warn", "图表缺题注",
                    f"表格只有英文题注（{cap[:28]}），缺中文表题“表N.N 表名”",
                    loc=loc)

    for i, r in enumerate(rows):
        p = r.para
        if r.key in ("cover", "table_content") or p.in_table:
            continue
        if not has_drawing(p.element):
            continue
        t = p.text.strip()
        if t and (PAT_FIG.match(t) or PAT_FIG_EN.match(t)):
            continue
        ok = False
        for q in rows[i + 1:i + 4]:
            if q.para.text.strip():
                ok = q.key == "figure_caption"
                break
        if not ok:
            rep.add("warn", "图表缺题注",
                    "图片缺少题注（规范要求“图N.N 图名”放在图片下方）",
                    loc=para_loc(p))


def check_image_table_layout(doc, rows, rep):
    not_inline, not_center = [], []
    for r in rows:
        p = r.para
        if r.key in ("cover", "table_content") or p.in_table:
            continue
        if not has_drawing(p.element):
            continue
        if not has_inline_drawing(p.element):
            not_inline.append(p)
        if (p.align or "") != "center":
            not_center.append(p)
    if not_inline:
        rep.add("warn", "图片表格格式",
                f"{len(not_inline)} 张图片不是嵌入式插入"
                "（规范要求嵌入式，环绕型不受行高控制）",
                loc=para_loc(not_inline[0]))
    if not_center:
        rep.add("warn", "图片表格格式",
                f"{len(not_center)} 张图片未居中",
                loc=para_loc(not_center[0]))

    if doc.root is None:
        return
    para_key = {r.para.element: r.key for r in rows}
    bad = []
    for idx, tbl in enumerate(doc.root.iter(f"{W}tbl"), 1):
        trs = tbl.findall(f"{W}tr")
        if not trs:
            continue
        keys = [para_key.get(p) for p in tbl.iter(f"{W}p")]
        keys = [k for k in keys if k]
        if keys and sum(1 for k in keys if k == "cover") >= len(keys) / 2:
            continue
        jc = tbl.find(f"{W}tblPr/{W}jc")
        if jc is None or jc.get(f"{W}val") != "center":
            bad.append((idx, tbl))
    if bad:
        idx, tbl = bad[0]
        anchor = _table_anchor(tbl)
        loc = f"表格{idx}" + (f"（{anchor[:28]}）" if anchor else "")
        rep.add("warn", "图片表格格式",
                f"{len(bad)} 张表格未居中（规范要求表格居中对齐）", loc=loc)


PUNCT_NAME = re.compile(r"[，。；：、！？]")


def check_caption_punct(rows, rep):
    bad = []
    for r in rows:
        if r.key not in ("figure_caption", "table_caption"):
            continue
        t = r.para.text.strip()
        pat = PAT_FIG if r.key == "figure_caption" else PAT_TAB
        m = pat.match(t)
        if not m:
            continue
        name = t[m.end():].strip()
        if name and (PUNCT_NAME.search(name)
                     or name[-1] in "。.，,；;：:！!？?"):
            bad.append(r.para)
    if bad:
        rep.add("warn", "题注格式",
                f"{len(bad)} 个中文图题/表题的图名含标点或末尾带标点"
                "（规范要求图名中不用标点、末尾不加标点）",
                loc=para_loc(bad[0]))


def check_title_gap(rows, rules, rep):
    styles = rules.get("styles") or {}
    for key, label in (("abstract_title", "摘要"),
                       ("toc_title", "目录"),
                       ("ack_title", "致谢")):
        want = int((styles.get(key) or {}).get("character_gap") or 0)
        if not want:
            continue
        for r in rows:
            if r.key != key:
                continue
            raw = r.para.text.strip()
            if "".join(raw.split()) != label:
                continue
            inner = raw[1:-1]
            n = max((len(m.group(0)) for m in re.finditer(r"\s+", inner)),
                    default=0)
            if n != want:
                rep.add("warn", "标题字距",
                        f"“{label}”两字之间应空 {want} 格，实际 {n} 格",
                        loc=para_loc(r.para), key=key)
            break


def check_numbering(rows, rep):
    figs, tabs = [], []
    seq = [r.para for r in rows]

    def bilingual(m, en_pat, zh_label, en_label, para):
        """中/英文题注必须同号。英文题注若不存在则不判。"""
        idx = para.index
        if idx + 1 >= len(seq):
            return
        e = en_pat.match(seq[idx + 1].text.strip())
        if e is None:
            return
        zh = f"{m.group(1)}.{m.group(2)}"
        en = f"{e.group(1)}.{e.group(2)}"
        if zh != en:
            rep.add("error", "中英题注不符",
                    f"中文“{zh_label}{zh}”对应英文“{en_label}{en}”",
                    loc=para_loc(para))

    for r in rows:
        p = r.para
        if r.key not in ("figure_caption", "table_caption"):
            continue
        t = p.text.strip()
        is_fig = r.key == "figure_caption"
        m = (PAT_FIG if is_fig else PAT_TAB).match(t)
        if not m:
            continue
        num = f"{m.group(1)}.{m.group(2)}"
        (figs if is_fig else tabs).append((num, p.index, t))
        label = "图" if is_fig else "表"
        if caption_gap_pos(t, label) is not None:
            rep.add("warn", f"{label}题格式",
                    f"{label}号后缺空格（规范：{label}序与{label}名之间空 1 个空格）",
                    loc=para_loc(p))
        bilingual(m, PAT_FIG_EN if is_fig else PAT_TAB_EN,
                  label, "Fig " if is_fig else "Table ", p)

    caption_text = {idx: t for _, idx, t in figs + tabs}

    def text_of(idx, n=28):
        t = caption_text.get(idx, "")
        return t[:n] + ("…" if len(t) > n else "")

    for name, lst in (("图", figs), ("表", tabs)):
        last = {}
        for num, idx, _ in lst:
            ch, sub = (int(x) for x in num.split("."))
            if ch in last and sub <= last[ch][0]:
                rep.add("error", "编号顺序",
                        f"{name}{num} 出现在 {name}{last[ch][1]} 之后，编号未递增",
                        loc=f"{text_of(idx)}（段{idx}）")
            last[ch] = (sub, num)


# --------------------------------------------------------------------------
# 封面与声明页
# --------------------------------------------------------------------------
def check_cover(doc, rows, rules, rep):
    """封面不套样式，但缩进有明确规范：分类号/标题/声明页标题为 0，
    作者信息为 6 字符。声明页标题另由 check_declaration 查。"""
    bad = {}
    font_bad = []
    want_size = ((rules.get("styles") or {}).get("cover_fields")
                 or {}).get("size_pt")
    for r in rows:
        if r.key != "cover":
            continue
        p = r.para
        kind = cover_kind(p)
        if kind is None or kind == "decl_title":
            continue
        chars = p.pformat.get("first_line_chars")
        pt = p.pformat.get("first_line_pt")
        if kind == "field":
            eff = max(chars or 0,
                      (pt / p.size_pt) if (pt and p.size_pt) else 0)
            if abs(eff - 6.0) > 0.1:
                bad.setdefault(kind, []).append((p, f"{eff:g} 字符"))
            if (want_size and p.size_pt
                    and abs(p.size_pt - float(want_size)) > 0.01):
                font_bad.append((p, p.size_pt))
        elif (chars or 0) > 0.01 or (pt or 0) > 0.01:
            got = f"{chars:g} 字符" if chars else f"{pt:g} 磅"
            bad.setdefault(kind, []).append((p, got))

    if font_bad:
        p0, got = font_bad[0]
        rep.add("warn", "封面字体",
                f"封面作者信息：字号应为 {want_size:g} 磅，实际 {got:g} 磅",
                loc=para_loc(p0), ok=0, total=len(font_bad))

    labels = {"label": "分类号/学校代号", "center": "居中标题或英文信息",
              "field": "作者信息", "field_label": "作者信息标签"}
    for kind, items in bad.items():
        p0, got = items[0]
        if kind == "field":
            msg = f"封面{labels[kind]}：规范要求首行缩进 6 字符，实际 {got}"
        else:
            msg = f"封面{labels[kind]}：不应有首行缩进，实际 {got}"
        rep.add("warn", "封面缩进", msg, loc=para_loc(p0),
                ok=0, total=len(items))


def check_declaration(doc, rows, rules, rep):
    cfg = rules.get("declaration") or {}
    kws = cfg.get("title_keywords") or ["原创性声明", "版权使用授权书"]
    found = []
    for r in rows:
        t = "".join(r.para.text.split())
        if t and len(t) <= 20 and any(k in t for k in kws):
            found.append(r.para)

    if not found:
        cover = [r for r in rows if r.key == "cover"]
        if any(has_drawing(r.para.element) for r in cover[-12:]):
            rep.add("info", "原创性声明",
                    "封面区检测到图片，原创性声明/授权书可能是扫描页，"
                    "文字格式无法检查，请对照模板人工确认。")
        else:
            rep.add("warn", "缺失章节",
                    "未检测到「学位论文原创性声明 / 版权使用授权书」")
        return

    for p in found:
        problems = []
        want_align = cfg.get("title_align", "center")
        if (p.align or "") != want_align:
            problems.append(f"应{('居中' if want_align == 'center' else want_align)}"
                            f"（实际 {p.align or '未设置'}）")
        if cfg.get("title_font_cn") and p.font_cn != cfg["title_font_cn"]:
            problems.append(
                f"中文字体应为 {cfg['title_font_cn']}，实际 {p.font_cn or '未解析'}")
        if (cfg.get("title_size_pt") and p.size_pt
                and abs(p.size_pt - float(cfg["title_size_pt"])) > 0.01):
            problems.append(
                f"字号应为 {cfg['title_size_pt']} 磅，实际 {p.size_pt} 磅")
        if ((p.pformat.get("first_line_chars") or 0) > 0.01
                or (p.pformat.get("first_line_pt") or 0) > 0.01):
            problems.append("有首行缩进，应为 0")

        # 标题后第一段正文的首行缩进（模板是 2 字符）。
        for q in doc.paragraphs[p.index + 1:p.index + 5]:
            if not q.text.strip():
                continue
            want = float(cfg.get("body_first_line_chars", 2))
            got = q.size_chars(None)
            if abs(got - want) > 0.1:
                problems.append(f"正文首行缩进应为 {want:g} 字符，实际 {got:g}")
            break

        if problems:
            rep.add("warn", "原创性声明", "；".join(problems),
                    loc=para_loc(p))


# --------------------------------------------------------------------------
# 样式
# --------------------------------------------------------------------------
def metrics_of(p):
    return {
        "line_spacing": p.pformat.get("line_spacing"),
        "space_before": p.pformat.get("space_before"),
        "space_after": p.pformat.get("space_after"),
        "first_line_chars": p.size_chars(None),
        "left_chars": p.left_chars(),
        "align": p.align or "left",
    }


def check_fmt_match(rule, dist, rep, desc, loc, key=None, skip=None):
    skip = skip or set()
    if "line_spacing" in rule and dist.get("line_spacing"):
        check_dist(rep, "行距", desc, dist["line_spacing"],
                   expect_line_spacing(rule["line_spacing"]),
                   lambda v: f"{v[0]} {v[1]}", loc, key=key,
                   skip_fix="line_spacing" in skip)

    for fld, tag in (("space_before", "段前"), ("space_after", "段后")):
        if fld not in rule or not dist.get(fld):
            continue
        w = rule[fld]
        want = ("lines", float(w["lines"])) if "lines" in w else ("pt", float(w["pt"]))
        got = dist[fld]
        if {v[0] for v in got} != {want[0]}:
            rep.add("info", tag, f"{desc}：规范要求 {_show(*want)}，实际以 "
                    f"{_show(*max(got, key=got.get))} 为主（单位不同，请人工确认）", loc)
        else:
            check_dist(rep, tag, desc, got, want, lambda v: _show(*v), loc,
                       key=key, skip_fix=fld in skip)

    if "indent" in rule:
        w = rule["indent"]
        if w.get("first_line_chars") is not None:
            check_dist(rep, "首行缩进", desc, dist.get("first_line_chars", {}),
                       float(w["first_line_chars"]), lambda v: f"{v}字符",
                       loc, key=key, skip_fix="first_line_chars" in skip)
        if w.get("left_chars") is not None:
            check_dist(rep, "左缩进", desc, dist.get("left_chars", {}),
                       float(w["left_chars"]), lambda v: f"{v}字符",
                       loc, key=key, skip_fix="left_chars" in skip)

    if rule.get("align"):
        check_dist(rep, "对齐", desc, dist.get("align", {}), rule["align"],
                   lambda v: str(v), loc, key=key, skip_fix="align" in skip)


def _metric_mismatches(rule, p):
    """这一段相对规则有哪些格式项不符（只看能逐段判的那几项）。"""
    out = []
    if rule.get("line_spacing"):
        want = expect_line_spacing(rule["line_spacing"])
        got = p.pformat.get("line_spacing")
        if got and got != want:
            out.append("line_spacing")
    for fld in ("space_before", "space_after"):
        w = rule.get(fld)
        got = p.pformat.get(fld)
        if w and got:
            want = (("lines", float(w["lines"])) if "lines" in w
                    else ("pt", float(w["pt"])))
            if got[0] == want[0] and got[1] != want[1]:
                out.append(fld)
    ind = rule.get("indent") or {}
    if ind.get("first_line_chars") is not None:
        if abs(p.size_chars(None) - float(ind["first_line_chars"])) > 0.01:
            out.append("first_line_chars")
    if ind.get("left_chars") is not None:
        if abs(p.left_chars() - float(ind["left_chars"])) > 0.01:
            out.append("left_chars")
    if rule.get("align") and (p.align or "left") != rule["align"]:
        out.append("align")
    return out


SKIP_KEYS = {"cover", "table_content", "toc_title"}


def check_styles(doc, rows, rules, rep):
    want = rules["styles"]
    seen = {}
    for r in rows:
        key = r.key
        if key in SKIP_KEYS or key not in want or not key.startswith(
                ("heading", "body", "abstract", "ack", "reference", "appendix",
                 "figure", "table", "toc_entry", "abstract_en")):
            continue
        p = r.para
        if not p.text.strip():
            continue          # 空段是空行/占位，不承载格式意图，不计入统计
        if has_drawing(p.element):
            # 图片段落排版时有意跳过（套正文样式会把嵌入型图片裁掉），
            # 那就不能用样式规范去要求它——报了也没法改，只是噪声。
            continue
        rec = seen.setdefault(key, {"n": 0, "sizes": {}, "fonts": {}, "fonts_en": {},
                                    "metrics": {}, "bad_src": {}, "conflict": {},
                                    "field_bad": set(),
                                    "first": p.index, "first_para": p})
        rec["n"] += 1
        rule = want[key]

        # 含引用域的段排版器不碰。如果它的不符项只落在这类段上，
        # 报告必须标“建议手动修改”，不能承诺自动排。
        if p.has_field:
            for attr in _metric_mismatches(rule, p):
                rec["field_bad"].add(attr)

        # 字符值写成 0、但样式链里还继承着非零磅值——这正是标题多出
        # 首行缩进的形态。必须逐段判，不能只看聚合分布：同一类型里
        # 可能有一段是直接写了 2 字符，那份磅值和它无关。
        ind = rule.get("indent") or {}
        for tag, ckey, pkey in (("首行缩进", "first_line_chars", "first_line_pt"),
                                ("左缩进", "left_chars", "left_pt")):
            if ind.get(ckey) != 0:
                continue
            if (p.pformat.get(ckey) == 0
                    and (p.pformat.get(pkey) or 0) > 0.01):
                rec["conflict"].setdefault(tag, []).append(
                    (p, p.pformat[pkey]))
        if p.size_pt:
            rec["sizes"][p.size_pt] = rec["sizes"].get(p.size_pt, 0) + 1
            if (rule.get("size_pt") is not None
                    and abs(p.size_pt - float(rule["size_pt"])) > 0.01):
                _bump_src(rec, "size_pt", p.format_src.get("size_pt"))
                if p.has_field:
                    rec["field_bad"].add("size_pt")
        if p.font_cn:
            rec["fonts"][p.font_cn] = rec["fonts"].get(p.font_cn, 0) + 1
            if rule.get("font_cn") and p.font_cn != rule["font_cn"]:
                _bump_src(rec, "font_cn", p.format_src.get("font_cn"))
                if p.has_field:
                    rec["field_bad"].add("font_cn")
        if p.font_ascii:
            rec["fonts_en"][p.font_ascii] = rec["fonts_en"].get(p.font_ascii, 0) + 1
            if rule.get("font_en") and p.font_ascii != rule["font_en"]:
                _bump_src(rec, "font_ascii", p.format_src.get("font_ascii"))
                if p.has_field:
                    rec["field_bad"].add("font_ascii")
        for k, v in metrics_of(p).items():
            if v is not None:
                rec["metrics"].setdefault(k, {}).setdefault(v, 0)
                rec["metrics"][k][v] += 1

    # 规范要求了、但一段都没读出来的属性。这种段不参与比对，
    # 报告里原先等于没提——"没报"和"没问题"混在一起。
    unresolved = {}
    for key, info in seen.items():
        rule = want[key]
        for attr, dk in (("size_pt", "sizes"), ("font_cn", "fonts"),
                         ("font_en", "fonts_en")):
            if rule.get(attr) is not None and info["n"]:
                miss = info["n"] - sum(info[dk].values())
                if miss:
                    unresolved[attr] = unresolved.get(attr, 0) + miss

    for key, info in sorted(seen.items()):
        rule = want[key]
        desc = rule.get("desc", key)
        loc = f"首个：{para_loc(info['first_para'])}"
        srcs = info.get("bad_src", {})
        fbad = info.get("field_bad", set())
        if rule.get("size_pt") and info["sizes"]:
            check_dist(rep, "字号", desc, info["sizes"], float(rule["size_pt"]),
                       lambda v: f"{v}pt", loc, key=key,
                       src=srcs.get("size_pt"),
                       skip_fix="size_pt" in fbad)
        if rule.get("font_cn") and info["fonts"]:
            check_dist(rep, "中文字体", desc, info["fonts"], rule["font_cn"],
                       lambda v: str(v), loc, key=key,
                       src=srcs.get("font_cn"),
                       skip_fix="font_cn" in fbad)
        # 西文字体单独查：中文正文里的阿拉伯数字、"1.2" 这类编号走的是西文字体，
        # 只查中文字体会漏掉「标题数字显示成宋体」这种很扎眼的问题。
        if rule.get("font_en") and info["fonts_en"]:
            check_dist(rep, "西文字体", desc, info["fonts_en"], rule["font_en"],
                       lambda v: str(v), loc, key=key,
                       src=srcs.get("font_ascii"),
                       skip_fix="font_ascii" in fbad)
        check_fmt_match(rule, info["metrics"], rep, desc, loc, key=key,
                        skip=fbad)
        for tag, lst in info.get("conflict", {}).items():
            p0, pt = lst[0]
            rep.add("warn", tag,
                    f"{desc}：{len(lst)} 段写的是 0 字符，但样式链里还继承着 "
                    f"{pt} 磅的{tag}，0 字符可能盖不住它（WPS 尤其如此）。"
                    "在样式里把这一项显式设为 0 更稳妥。",
                    loc=f"首个：{para_loc(p0)}", key=key,
                    skip_fix=all(p.has_field for p, _ in lst))

    if unresolved:
        n = sum(unresolved.values())
        labels = {"size_pt": "字号", "font_cn": "中文字体", "font_en": "西文字体"}
        kinds = "、".join(labels[k] for k in sorted(unresolved))
        rep.add("info", "可读性",
                f"有 {n} 处格式读取不到（{kinds}），这些段落没有参与比对，"
                f"不代表它们合规。")
    return seen


def _bump_src(rec, attr, src):
    """记下"不符"的段，这个值是从哪一层算出来的。"""
    c = rec["bad_src"].setdefault(attr, {})
    c[src] = c.get(src, 0) + 1


# --------------------------------------------------------------------------
# 内容
# --------------------------------------------------------------------------
def check_keywords(doc, rules, rep):
    cfg = rules["styles"]["abstract_keywords"]
    for p in doc.body_paragraphs:
        t = p.text.strip()
        if not t.startswith("关键词"):
            continue
        body = t.split("：", 1)[1] if "：" in t else t
        if body.endswith(("；", ";")):
            rep.add("warn", "关键词", "最后一个关键词后不应有标点符号", loc=t[:40])
        n = len([x for x in re.split(r"[；;]", body) if x.strip()])
        lo, hi = cfg["count_range"]
        if not (lo <= n <= hi):
            rep.add("warn", "关键词", f"关键词个数 {n}，规范要求 {lo}～{hi} 个",
                    loc=t[:40])


CJK = re.compile(r"[\u3400-\u4dbf\u4e00-\u9fff]")


def cjk_len(text):
    return len(CJK.findall(text))


def check_wordcount(doc, rules, rep):
    total = cjk_len("\n".join(p.text for p in doc.body_paragraphs))
    lo, hi = rules["word_count"]["thesis_total"]
    tag = "（偏少）" if total < lo else "（偏多）" if total > hi else "（在范围内）"
    lvl = "info" if lo <= total <= hi else "warn"
    rep.add(lvl, "正文字数",
            f"正文约 {total} 字（按汉字计），规范要求 {lo}～{hi} 字{tag}",
            group="content", key="word_count.thesis_total")


def check_content_requirements(doc, rows, rules, rep):
    """字数、文献数量、目录层级这类要求：单独分组，不改内容。"""
    refs = [r.para for r in rows
            if r.key == "reference_item" and r.para.text.strip()]
    cfg = rules.get("reference_count") or {}
    need = int(cfg.get("min") or 0)
    nums = set()
    for p in refs:
        nums.update(int(m.group(1))
                    for m in re.finditer(r"\[\s*(\d+)\s*\]", p.text))
    count = len(nums) if nums else len(refs)
    if need and count < need:
        rep.add("warn", "参考文献数量",
                f"检测到约 {count} 篇，规范要求不少于 {need} 篇"
                + ("（按 [n] 编号统计）" if nums else ""),
                loc="参考文献", group="content", key="reference_count.min")

    if refs:
        foreign = 0
        for p in refs:
            cjk = cjk_len(p.text)
            lat = len(re.findall(r"[A-Za-z]", p.text))
            if lat >= 20 and cjk <= max(2, lat // 5):
                foreign += 1
        ratio = foreign / len(refs)
        want = float(cfg.get("foreign_min_ratio") or 0)
        if want and ratio < want:
            rep.add("warn", "外文文献占比",
                    f"外文文献约 {ratio:.0%}，规范建议不低于 {want:.0%}。"
                    "按中英文字符比例估计，中文作者写英文标题的条目可能被算作外文，"
                    "仅供参考。",
                    loc="参考文献", group="content",
                    key="reference_count.foreign_min_ratio")

    wc = rules.get("word_count") or {}
    target = wc.get("abstract_cn")
    if target:
        n = cjk_len("".join(r.para.text for r in rows
                            if r.key == "abstract_body"))
        lvl = "warn" if not (target * .8 <= n <= target * 1.2) else "info"
        rep.add(lvl, "摘要字数", f"中文摘要约 {n} 字，规范要求 {target} 字左右",
                group="content", key="word_count.abstract_cn")

    target = wc.get("conclusion")
    if target:
        start = None
        for i, r in enumerate(rows):
            if r.key == "heading1" and "结论" in "".join(r.para.text.split()):
                start = i
                break
        if start is not None:
            body = []
            for r in rows[start + 1:]:
                if r.key in ("heading1", "reference_title",
                             "appendix_title", "ack_title"):
                    break
                if r.key != "heading1":
                    body.append(r.para.text)
            n = cjk_len("".join(body))
            lvl = "warn" if not (target * .8 <= n <= target * 1.2) else "info"
            rep.add(lvl, "结论字数",
                    f"结论约 {n} 字，规范要求 {target} 字左右",
                    loc=para_loc(rows[start].para), group="content",
                    key="word_count.conclusion")

    want_depth = (rules.get("styles", {}).get("toc_title") or {}).get("max_depth")
    if want_depth:
        max_depth = 0
        for p in doc.paragraphs:
            m = re.search(r"toc\s*(\d)", p.style_name or "", re.I)
            if m:
                max_depth = max(max_depth, int(m.group(1)))
        if doc.root is not None:
            for instr in doc.root.iter(f"{W}instrText"):
                t = instr.text or ""
                if "TOC" in t.upper():
                    m = re.search(r'\\o\s*"(\d+)-(\d+)"', t)
                    if m:
                        max_depth = max(max_depth, int(m.group(2)))
        if max_depth > int(want_depth):
            rep.add("warn", "目录层级",
                    f"目录列到 {max_depth} 级，规范要求只到 {want_depth} 级",
                    loc="目录", group="content",
                    key="styles.toc_title.max_depth")


def check_heading_numbers(rows, rules, rep):
    """标题序号后是否空 2 格；一级标题的编号形式。"""
    styles = rules.get("styles") or {}
    stats = {}
    for r in rows:
        if r.key not in ("heading1", "heading2", "heading3", "heading4"):
            continue
        p = r.para
        t = p.text.strip()
        m = re.match(r"^(第[一二三四五六七八九十百]+章|"
                     r"\d+(?:\.\d+){0,3})(.*)$", t)
        if not m:
            continue
        num, rest = m.group(1), m.group(2)
        gap = len(rest) - len(rest.lstrip(" \u3000\t"))
        want = len((styles.get(r.key) or {}).get("number_gap") or "  ")
        rec = stats.setdefault(r.key, {"n": 0, "bad": 0, "first": p})
        rec["n"] += 1
        if gap < want:
            rec["bad"] += 1

    for key, rec in stats.items():
        if not rec["bad"]:
            continue
        desc = (styles.get(key) or {}).get("desc", key)
        want = len((styles.get(key) or {}).get("number_gap") or "  ")
        rep.add("warn", "标题序号",
                f"{desc}：{rec['n']} 段里有 {rec['bad']} 段序号后不是 "
                f"{want} 个空格",
                loc=para_loc(rec["first"]), key=key)

    if (styles.get("heading1") or {}).get("number_style") == "arabic":
        cn = [r.para for r in rows
              if r.key == "heading1"
              and r.para.text.strip().startswith("第")
              and "章" in r.para.text[:8]]
        if cn:
            rep.add("info", "标题序号",
                    f"{len(cn)} 个一级标题用“第X章”编号，模板实例是阿拉伯数字"
                    "（1  绪论）。这条涉及全书编号，需向学院确认后再改。",
                    loc=para_loc(cn[0]), key="heading1")


def _run_bold(r):
    b = r.find(f"{W}rPr/{W}b")
    return b is not None and b.get(f"{W}val") not in ("0", "false")


def _label_bold(p, label):
    for r in p.element.findall(f"{W}r"):
        t = "".join(x.text or "" for x in r.iter(f"{W}t"))
        if t.strip().startswith(label):
            return _run_bold(r)
    return None


def _label_font_cn(p, label):
    for r in p.element.findall(f"{W}r"):
        t = "".join(x.text or "" for x in r.iter(f"{W}t"))
        if t.strip().startswith(label):
            rf = r.find(f"{W}rPr/{W}rFonts")
            return rf.get(f"{W}eastAsia") if rf is not None else None
    return None


def check_keyword_format(rows, rules, rep):
    styles = rules.get("styles") or {}
    for r in rows:
        if r.key not in ("abstract_keywords", "abstract_en_keywords"):
            continue
        p = r.para
        t = p.text.strip()
        if not t:
            continue
        rule = styles.get(r.key) or {}
        sep = rule.get("separator")
        if r.key == "abstract_keywords":
            body = t.split("：", 1)[1] if "：" in t else t
            wrong = re.findall(r"[;,，、]", body)
            if sep == "；" and wrong:
                rep.add("warn", "关键词格式",
                        f"关键词之间应用全角分号“；”，发现 {len(wrong)} 处其他分隔符",
                        loc=para_loc(p), key=r.key)
            want_font = rule.get("label_font")
            if want_font:
                got_font = _label_font_cn(p, "关键词")
                if got_font and got_font != want_font:
                    rep.add("warn", "关键词格式",
                            f"“关键词：”应为{want_font}，实际 {got_font}",
                            loc=para_loc(p), key=r.key)
        else:
            body = t.split(":", 1)[1] if ":" in t else t
            wrong = re.findall(r"[；，、]", body)
            if sep == ";" and wrong:
                rep.add("warn", "关键词格式",
                        f"Keywords 之间应用半角分号“;”，发现 {len(wrong)} 处其他分隔符",
                        loc=para_loc(p), key=r.key)
            if rule.get("label_bold"):
                bold = _label_bold(p, "Keywords")
                if bold is False:
                    rep.add("warn", "关键词格式", "“Keywords:”应加粗",
                            loc=para_loc(p), key=r.key)


def check_reference_format(rows, rules, rep):
    rule = (rules.get("styles") or {}).get("reference_item") or {}
    hanging_allowed = bool((rule.get("indent") or {}).get("hanging"))
    gap_want = int(rule.get("gap_after_number") or 1)
    hanging = []
    gap_bad = []
    field_skipped = 0
    for r in rows:
        if r.key != "reference_item" or not r.para.text.strip():
            continue
        p = r.para
        size = p.size_pt or 12.0
        h = max(p.pformat.get("hanging_chars") or 0,
                (p.pformat.get("hanging_pt") or 0) / size)
        if h > 0.01 and not hanging_allowed:
            hanging.append(p)
        if p.has_field:
            field_skipped += 1
            continue
        t = p.text.lstrip()
        m = re.match(r"^\[\s*\d+\s*\]", t)
        if m:
            rest = t[m.end():]
            if len(rest) < gap_want or any(
                    c not in " \t\u3000" for c in rest[:gap_want]):
                gap_bad.append(p)

    if hanging:
        rep.add("warn", "参考文献格式",
                f"{len(hanging)} 条参考文献有悬挂缩进，规范要求不悬挂",
                loc=para_loc(hanging[0]), key="reference_item")
    if gap_bad:
        rep.add("warn", "参考文献格式",
                f"{len(gap_bad)} 条参考文献编号后没有空 {gap_want} 格"
                + (f"；另有 {field_skipped} 条在引用域里，工具不查" if field_skipped else ""),
                loc=para_loc(gap_bad[0]), key="reference_item")


def _starts_new_page(p, prev):
    ppr = p.element.find(f"{W}pPr")
    pb = ppr.find(f"{W}pageBreakBefore") if ppr is not None else None
    if pb is not None and pb.get(f"{W}val") not in ("0", "false"):
        return True
    if prev is None:
        return True
    if p.section != prev.section:
        return True
    for br in prev.element.iter(f"{W}br"):
        if br.get(f"{W}type") == "page":
            return True
    return False


def check_new_page(rows, rules, rep):
    styles = rules.get("styles") or {}
    bad = []
    prev = None
    for r in rows:
        if not r.para.text.strip():
            continue
        rule = styles.get(r.key) or {}
        if rule.get("new_page") and not _starts_new_page(r.para, prev):
            bad.append(r.para)
        prev = r.para
    if bad:
        rep.add("warn", "分页",
                f"{len(bad)} 处标题未检测到另起一页"
                "（没有分页符，也不在节的开始）",
                loc=para_loc(bad[0]))


def classify_punct(text):
    """半角标点分三类：高置信度应改 / 需人工 / 引用标注豁免。

    判据本体在 textfix.punct_fixes（格式化器改的就是同一份判据），
    这里只把下标翻译成人能看的片段，保证"报的"和"改的"永远是一回事。
    """
    hi, lo, ex = punct_fixes(text)

    def snip(i):
        return text[max(0, i - 12): i + 13]

    return [snip(g[0]) for g in hi], [snip(i) for i in lo], ex


def check_punctuation(doc, rules, rep):
    if not rules.get("punctuation", {}).get("enabled"):
        return
    hi, lo, ex = [], [], 0
    for p in doc.paragraphs:
        if not p.text.strip():
            continue
        a, b, c = classify_punct(p.text)
        hi += [(p, s) for s in a]
        lo += [(p, s) for s in b]
        ex += c
    if hi:
        rep.add("warn", "标点", f"{len(hi)} 处半角标点两侧都是中文，应为全角。"
                f"例：{hi[0][1]!r}", loc=f"{len(hi)} 处 · 首处：{para_loc(hi[0][0])}")
    if lo:
        rep.add("info", "标点", f"{len(lo)} 处需人工判断（括号内含拉丁字母，"
                f"或比例式冒号）。例：{lo[0][1]!r}", loc=f"{len(lo)} 处 · 首处：{para_loc(lo[0][0])}")
    if ex:
        rep.add("info", "标点", f"{ex} 处引用标注 [数字] 按规范保持半角，已豁免")


def _bad_char_name(cp, ranges):
    for item in ranges:
        lo, hi = item["range"]
        if lo <= cp <= hi:
            return item["name"], item.get("note", "")
    return None, None


def check_characters(doc, rules, rep):
    """查不换行空格、零宽字符、私有区字符，以及同义字符混用。

    用黑名单而不是白名单：白名单式的"报一切非常见字符"会淹在制表符、
    ℃、外国人名重音字母、罗马数字、勾选框里——那些都是正常用法。
    """
    cfg = rules.get("characters", {})
    if not cfg.get("enabled"):
        return

    ranges = cfg.get("bad", [])
    hits = {}
    for p in doc.paragraphs:
        for ch in p.text:
            name, note = _bad_char_name(ord(ch), ranges)
            if not name:
                continue
            rec = hits.setdefault(name, {"n": 0, "first": p.index,
                                         "note": note, "snippet": None,
                                         "para": p})
            rec["n"] += 1
            if rec["snippet"] is None:
                i = p.text.index(ch)
                rec["snippet"] = p.text[max(0, i - 18): i + 18]

    for name, rec in sorted(hits.items(), key=lambda x: -x[1]["n"]):
        rep.add("warn", "异常字符",
                f"{name} × {rec['n']} 个：{rec['note']}。例：{rec['snippet']!r}",
                loc=para_loc(rec["para"]))

    for syn in cfg.get("synonyms", []):
        found, where = {}, None
        for p in doc.paragraphs:
            for ch in p.text:
                if ch in syn["group"]:
                    found[ch] = found.get(ch, 0) + 1
                    if where is None:
                        i = p.text.index(ch)
                        where = (p.index, p.text[max(0, i - 18): i + 18])
        if len(found) > 1:
            detail = "，".join(f"U+{ord(c):04X} ×{n}"
                              for c, n in sorted(found.items()))
            rep.add("warn", "字符混用",
                    f"{syn['name']} 在同一篇里混用：{detail}；"
                    f"建议统一为 {syn['prefer']}"
                    + (f"。例：{where[1]!r}" if where else ""),
                    loc=f"段{where[0]}" if where else "")


def not_implemented_items(rules):
    """规则里写了、但没有对应代码的条目。报告和界面共用这一份。"""
    return (rules.get("not_implemented") or {}).get("keys") or []


def run_check(input_path, rules, report_path=None, rules_path=None, on_stage=None):
    """跑完整检查。返回 (Report, Doc, rows)，供 CLI 与测试共用。

    rules_path 只用来在报告里注明规则出处——之前的报告把整份规则字典
    打进了"规则："那一行，33KB 一行的垃圾，报告基本没法读。

    on_stage(说明, 已完成, 总数) 是给 GUI 的进度回调，不传就是纯命令行行为。
    load() 占了大头时间，所以它单独算一步，进度条不会一直卡在 0。
    """
    checks = [
        ("页边距与页面尺寸", lambda: check_page(doc, rules, rep)),
        ("页码与脚注", lambda: check_page_numbering(doc, rules, rep)),
        ("章节结构", lambda: check_sections(doc, rules, rep)),
        ("封面缩进", lambda: check_cover(doc, rows, rules, rep)),
        ("原创性声明", lambda: check_declaration(doc, rows, rules, rep)),
        ("图表缺题注", lambda: check_missing_captions(doc, rows, rep)),
        ("图片与表格布局", lambda: check_image_table_layout(doc, rows, rep)),
        ("题注标点", lambda: check_caption_punct(rows, rep)),
        ("标题字距", lambda: check_title_gap(rows, rules, rep)),
        ("内容与结构要求", lambda: check_content_requirements(doc, rows, rules, rep)),
        ("标题序号", lambda: check_heading_numbers(rows, rules, rep)),
        ("关键词格式", lambda: check_keyword_format(rows, rules, rep)),
        ("参考文献格式", lambda: check_reference_format(rows, rules, rep)),
        ("另起一页", lambda: check_new_page(rows, rules, rep)),
        ("图表题注与编号", lambda: check_numbering(rows, rep)),
        ("标题与正文同段", lambda: check_merged_headings(rows, rep)),
        ("跨页保护与表格", lambda: check_pagination(doc, rows, rules, rep)),
        ("字体字号行距缩进", lambda: check_styles(doc, rows, rules, rep)),
        ("关键词", lambda: check_keywords(doc, rules, rep)),
        ("字数", lambda: check_wordcount(doc, rules, rep)),
        ("标点全角半角", lambda: check_punctuation(doc, rules, rep)),
        ("异常字符", lambda: check_characters(doc, rules, rep)),
    ]
    total = 2 + len(checks)

    stage(on_stage, "正在读取文档…", 0, total)
    doc = load(input_path)
    stage(on_stage, "正在分类段落…", 1, total)
    rows = classify(doc)

    rep = Report()
    for k, (name, fn) in enumerate(checks):
        stage(on_stage, f"正在检查：{name}", 2 + k, total)
        fn()
    stage(on_stage, "正在整理报告…", total, total)

    order = {"error": 0, "warn": 1, "info": 2}
    rep.items.sort(key=lambda i: (order.get(i["level"], 3), i["category"]))
    if report_path:
        write_report(rep, doc, rows, input_path, rules, rules_path, report_path)
    return rep, doc, rows


def write_report(rep, doc, rows, input_path, rules, rules_path, report_path):
    tag = {"error": "错误", "warn": "警告", "info": "提示"}
    lines = [
        "# 格式检查报告", "",
        f"- 源文件：`{input_path}`",
        f"- 规则：`{rules_path or '（未提供路径）'}`",
        f"- 格式：错误 {rep.count('error')} · 警告 {rep.count('warn')} · "
        f"提示 {rep.count('info')}",
        f"- 内容与结构要求：{rep.content_count()} 条",
        "",
    ]

    pri = rep.priority()
    lines += [f"## 重点问题（{len(pri)} 条）", ""]
    lines.append("> 筛选标准：全部错误 + 整体不符规范的类型 + 章节标题类。"
                 "其余明细见下方完整清单。")
    lines.append("")
    if pri:
        for it in pri:
            lines.append(f"- **[{tag[it['level']]}] {it['category']}** — {it['msg']}"
                         + (f"  `{it['loc']}`" if it["loc"] else "")
                         + fix_hint(it["category"], it.get("key"),
                                    it.get("skip_fix", False)))
    else:
        lines.append("- （无）")

    lines += ["", "## 完整清单", ""]
    for it in rep.items:
        if it.get("group") == "content":
            continue
        lines.append(f"- **[{tag[it['level']]}] {it['category']}** — {it['msg']}"
                     + (f"  `{it['loc']}`" if it["loc"] else "")
                     + (fix_hint(it["category"], it.get("key"),
                                 it.get("skip_fix", False))
                        if it["level"] != "info" else ""))

    content = [i for i in rep.items if i.get("group") == "content"]
    if content:
        lines += ["", f"## 内容与结构要求（{len(content)} 条）", "",
                  "> 这些是字数、文献数量、目录层级等要求，不属于排版格式；"
                  "工具只报告，不修改内容。"]
        lines.append("")
        for it in content:
            lines.append(f"- **[{tag[it['level']]}] {it['category']}** — {it['msg']}"
                         + (f"  `{it['loc']}`" if it["loc"] else ""))

    counts = Counter(r.key for r in rows)
    lines += ["", "## 文档概况", ""]
    lines.append(f"- 段落总数 {doc.stats['paragraphs_total']}"
                 f"（正文流 {doc.stats['paragraphs_body']} · "
                 f"表格内 {doc.stats['paragraphs_in_table']} · "
                 f"内容控件内 {doc.stats['paragraphs_in_sdt']}）")
    lines.append(f"- 节 {doc.stats['sections']} · 含引用域的段落 {doc.stats['paragraphs_with_fields']}")
    lines += ["", "## 段落分类统计", ""]
    for k, n in counts.most_common():
        lines.append(f"- {k}: {n}")

    nk = not_implemented_items(rules)
    if nk:
        lines += ["", f"## 规范要求、本工具尚未实现（{len(nk)} 项）", "",
                  "> 这些条目写在规则文件里，但没有对应的检查或修正代码。"
                  "单列出来，是为了不让人以为它们已经在查了。"]
        lines.append("")
        for e in nk:
            lines.append(f"- `{e['key']}` — {e['desc']}  \n  _{e['why']}_")

    with open(report_path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("input")
    ap.add_argument("--rules", required=True)
    ap.add_argument("--report", default="report.md")
    args = ap.parse_args()

    rules = yaml.safe_load(open(args.rules, encoding="utf-8"))
    rep, doc, rows = run_check(args.input, rules, args.report,
                               rules_path=args.rules)
    tag = {"error": "错误", "warn": "警告", "info": "提示"}

    print(f"# 格式检查报告\n")
    print(f"- 错误 {rep.count('error')} · 警告 {rep.count('warn')} · 提示 {rep.count('info')}\n")
    print(f"## 重点问题（{len(rep.priority())} 条）\n")
    for it in rep.priority():
        print(f"- **[{tag[it['level']]}] {it['category']}** — {it['msg']}"
              + (f"  `{it['loc']}`" if it["loc"] else ""))
    print(f"\n已写入 {args.report}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    cli_guard(main)
