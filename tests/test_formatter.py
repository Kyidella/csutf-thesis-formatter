"""文档级格式化器的测试。

这一层动的是 sectPr，不碰正文 run。测试要盯住三件事：
  1. 该改的改了
  2. 不该动的字节级没动（其余 zip 部件哈希不变）
  3. 引用域完好
"""

import hashlib
import zipfile

import pytest
import yaml
from docx import Document
from docx.enum.section import WD_SECTION
from docx.oxml.ns import qn
from docx.shared import Cm, Pt

from conftest import RULES, build_docx
from formatter import apply
from docmodel import TWIPS_PER_CM

pytestmark = pytest.mark.skipif(not RULES.exists(), reason="规则文件缺失")


@pytest.fixture(scope="module")
def rules():
    return yaml.safe_load(open(RULES, encoding="utf-8"))


def twips_to_cm(t):
    return round(int(t) / TWIPS_PER_CM, 2)


def part_hashes(path, exclude=("word/document.xml", "word/styles.xml")):
    """除被替换的那两个部件外，其余部件的哈希。"""
    z = zipfile.ZipFile(path)
    return {n: hashlib.sha256(z.read(n)).hexdigest()
            for n in z.namelist() if n not in exclude}


def add_field_paragraph(doc):
    """塞一个 Zotero 引用域，用来验证格式化不动它。"""
    p = doc.add_paragraph()
    r = p.add_run()
    instr = r._element.makeelement(qn("w:instrText"), {})
    instr.text = " ADDIN ZOTERO_ITEM CSL_CITATION {} "
    r._element.append(instr)


# --------------------------------------------------------------------------
def test_页边距被改成规范值(tmp_path, rules):
    src = build_docx(tmp_path / "a.docx", margins_cm=(2.54, 2.54, 3.17, 3.17),
                     paragraphs=[("第一章 绪论", "Heading 1")])
    dst = tmp_path / "b.docx"
    changes, _, _, _ = apply(src, rules, dst)
    assert any("边距" in c.what for c in changes)

    from docmodel import load
    m = load(dst).sections[0].margins_cm
    assert abs(m["top"] - 2.5) < 0.02
    assert abs(m["left"] - 3.0) < 0.02
    assert abs(m["right"] - 2.5) < 0.02


def test_页面尺寸改成A4(tmp_path, rules):
    """Letter 纸必须被改成 A4。

    注意 fixture 要显式给 Letter，否则源文件本来就是 A4，
    "宽高写反"这类 bug 会被漏掉（这正是一次漏网发现的）。
    """
    src = build_docx(tmp_path / "a.docx", page_cm=(21.59, 27.94),
                     paragraphs=[("正文",)])
    dst = tmp_path / "b.docx"
    changes, _, _, _ = apply(src, rules, dst)
    assert any("页面尺寸" in c.what for c in changes), "应报出尺寸改动"

    from docmodel import load
    s = load(dst).sections[0]
    assert abs(s.page_w_cm - 21.0) < 0.05, f"宽应为 21.0cm，实际 {s.page_w_cm}"
    assert abs(s.page_h_cm - 29.7) < 0.05, f"高应为 29.7cm，实际 {s.page_h_cm}"


def test_数值等价的边距不算改动(tmp_path, rules):
    """页脚边距 851 twips 与 850 twips 都是 1.5cm，不该被报成"1.5cm → 1.5cm"。

    真踩过：按字符串比较会报出这种假改动。
    """
    from conftest import set_sect_twips

    src = build_docx(tmp_path / "a.docx", paragraphs=[("正文",)])
    set_sect_twips(src, footer=851, header=850,
                   top=1417, bottom=1417, left=1701, right=1417)
    dst = tmp_path / "b.docx"
    changes, _, _, _ = apply(src, rules, dst)
    spurious = [c.render() for c in changes
                if c.old == c.new or c.old.replace("cm", "") ==
                c.new.replace("cm", "")]
    assert not spurious, f"不该出现新旧相同的假改动：{spurious}"


def test_页码按前置与正文分段(tmp_path, rules):
    """规范：摘要到目录用大写罗马数字，正文起阿拉伯数字重新从 1 开始。"""
    doc = Document()
    doc.add_paragraph("封面")
    for text in ("摘  要", "目  录", "第一章 绪论"):
        doc.add_section(WD_SECTION.NEW_PAGE)
        doc.add_paragraph(text)
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"

    apply(src, rules, dst)
    from docmodel import load
    secs = {s.index: s for s in load(dst).sections}
    assert secs[1].pg_num_fmt == "upperRoman", "摘要所在节应为大写罗马数字"
    assert secs[2].pg_num_fmt == "upperRoman", "目录所在节应为大写罗马数字"
    assert secs[3].pg_num_fmt == "decimal", "正文所在节应为阿拉伯数字"
    assert secs[0].pg_num_fmt is None or secs[0].pg_num_fmt != "upperRoman", "封面不动"
    # 只有每组的第一节重新开始，后面的节必须接着上一节编号。
    # 每个节都写 start=1 会让页脚每章都从 1 重来（用户实测）。
    assert secs[1].pg_num_start == "1"
    assert secs[2].pg_num_start is None
    assert secs[3].pg_num_start == "1"


def test_只改两个xml其余部件逐字节不变(tmp_path, rules):
    """这是"没动到别的东西"的硬证据。

    格式化器只替换 word/document.xml（节与页码）和 word/styles.xml（样式定义），
    图片、字体、批注、页眉页脚部件、settings.xml 等一律逐字节照抄。
    """
    src = build_docx(tmp_path / "a.docx", paragraphs=[("第一章 绪论", "Heading 1")])
    dst = tmp_path / "b.docx"
    before = part_hashes(src)
    apply(src, rules, dst)
    after = part_hashes(dst)
    assert before.keys() == after.keys(), "部件数量不能变"
    changed = [n for n in before if before[n] != after[n]]
    assert changed == [], f"这些部件不该被改动：{changed}"


def test_引用域完好(tmp_path, rules):
    doc = Document()
    add_field_paragraph(doc)
    doc.add_paragraph("第一章 绪论")
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"

    def counts(p):
        x = zipfile.ZipFile(p).read("word/document.xml").decode("utf-8")
        return (x.count("ZOTERO_ITEM"), x.count('w:fldCharType="begin"'),
                x.count('w:fldCharType="end"'))

    before = counts(src)
    apply(src, rules, dst)
    assert counts(dst) == before, "引用域结构不能变"


def test_拒绝原地修改(tmp_path, rules):
    src = build_docx(tmp_path / "a.docx", paragraphs=[("正文",)])
    with pytest.raises(ValueError):
        apply(src, rules, src)


def test_预演模式不写文件(tmp_path, rules):
    src = build_docx(tmp_path / "a.docx", paragraphs=[("正文",)])
    dst = tmp_path / "b.docx"
    changes, _, _, _ = apply(src, rules, dst, dry_run=True)
    assert changes, "预演也应报告会改什么"
    assert not dst.exists(), "预演不应写出文件"


def test_已合规的文件不产生改动(tmp_path, rules):
    """幂等性：跑过一遍之后再跑，应该没有改动。"""
    src = build_docx(tmp_path / "a.docx", paragraphs=[("第一章 绪论", "Heading 1")])
    once = tmp_path / "once.docx"
    twice = tmp_path / "twice.docx"

    apply(src, rules, once)
    changes, _, _, _ = apply(once, rules, twice)
    assert changes == [], f"第二次不该再有改动，实际：{[c.render() for c in changes]}"


def test_横向页不改尺寸(tmp_path, rules):
    """横向页在论文里通常是刻意的（大幅插图），不该被拉回 A4 纵向。"""
    from docx.enum.section import WD_ORIENT
    doc = Document()
    doc.add_paragraph("横向插图页")
    sec = doc.sections[0]
    sec.orientation = WD_ORIENT.LANDSCAPE
    sec.page_width, sec.page_height = Cm(29.7), Cm(21.0)
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"

    changes, notes, _, _ = apply(src, rules, dst)
    assert not any("页面尺寸" in c.what for c in changes)
    assert any("横向" in n for n in notes)

    from docmodel import load
    s = load(dst).sections[0]
    assert abs(s.page_w_cm - 29.7) < 0.05, "横向页尺寸不该被改"


# --------------------------------------------------------------------------
# 段落映射（4b）
# --------------------------------------------------------------------------
def pstyles(path):
    """段落序号 → 该段的 pStyle 值。"""
    from lxml import etree
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
    root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    out = []
    for p in root.iter(f"{W}p"):
        st = p.find(f"{W}pPr/{W}pStyle")
        out.append(st.get(f"{W}val") if st is not None else None)
    return out


def test_段落被指向规范样式(tmp_path, rules):
    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("摘  要", None, "center", "黑体", "Times New Roman", 18),
        ("本文研究了示例植物的生长机制。", None, None, "宋体", "Times New Roman", 12),
    ])
    dst = tmp_path / "b.docx"
    changes, _, style_map, stat = apply(src, rules, dst)

    assert stat["styled"] > 0, "应有段落被指向样式"
    styles = pstyles(dst)
    assert style_map["abstract_title"] in styles
    assert style_map["abstract_body"] in styles


def test_含引用域的段落被跳过(tmp_path, rules):
    """格式改动会被 Zotero 刷新覆盖，且会触发它的提示，所以跳过。"""
    doc = Document()
    doc.add_paragraph("摘  要", style="Heading 1")
    doc.add_paragraph("摘要正文。")
    add_field_paragraph(doc)          # 含 ZOTERO_ITEM 域
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"

    _, notes, _, stat = apply(src, rules, dst)
    assert stat["skip_field"] == 1
    assert any("引用域" in n for n in notes)


def test_目录条目被跳过(tmp_path, rules):
    """目录条目由 TOC 域生成，改 pStyle 会在刷新目录时被覆盖。

    真实目录条目带点前导符（或使用 toc 1/2/3 样式）；这里用点前导符，
    否则「第一章 绪论」会被当成章标题。
    """
    doc = Document()
    doc.add_paragraph("目  录")
    doc.add_paragraph("第一章 绪论................1")
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"

    _, _, _, stat = apply(src, rules, dst)
    assert stat["skip_toc"] >= 1, "带点前导符的目录条目应被判为目录区"


def test_冲突的直接格式被清除(tmp_path, rules):
    """段落上若留着错误的直接字号，样式就算写对了也盖不住。"""
    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("第一章 绪论", "Heading 1", "left", "宋体", "宋体", 24),
    ])
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    from docmodel import load
    from classifier import classify
    d = load(dst)
    h = next(p for p in d.paragraphs if p.text.strip())
    # 直接格式被清掉后，有效格式应回到样式定义的 黑体/16pt
    assert h.size_pt == 16.0, f"字号应回到样式的 16pt，实际 {h.size_pt}"
    assert h.font_cn == "黑体", f"中文字体应回到样式的黑体，实际 {h.font_cn}"


def test_斜体等语义格式不被清除(tmp_path, rules):
    """只清我们管的属性；加粗、斜体、上下标有语义，必须留着。"""
    doc = Document()
    p = doc.add_paragraph("本文研究了示例植物（*Examplea plantus*）的生长。")
    for r in p.runs:
        pass
    r = p.add_run("斜体术语")
    r.italic = True
    r.font.size = Pt(10.5)            # 故意给个错的字号
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    from docmodel import load
    d = load(dst)
    italics = [run for para in d.paragraphs for run in para.element.findall(
        "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}r")
        if run.find("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
                    "rPr/{http://schemas.openxmlformats.org/wordprocessingml/2006/main}i")
        is not None]
    assert italics, "斜体必须保留"



def test_styles_xml仍是合法样式表(tmp_path, rules):
    """写回时若把 document.xml 的内容错写到 styles.xml，这里必须炸。

    两个 xml 都被排除在"其余部件哈希不变"的比对之外，
    所以需要单独断言 styles.xml 本身还是合法的样式表。
    """
    from lxml import etree
    W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"

    src = build_docx(tmp_path / "a.docx", paragraphs=[("第一章 绪论", "Heading 1")])
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    data = zipfile.ZipFile(dst).read("word/styles.xml")
    root = etree.fromstring(data)                 # 坏了会在这里抛
    assert etree.QName(root).localname == "styles"
    assert root.findall(f"{W}style"), "styles.xml 里应还有样式定义"

    doc = etree.fromstring(zipfile.ZipFile(dst).read("word/document.xml"))
    assert etree.QName(doc).localname == "document", "两个 xml 不能写串"


def test_格式化也有进度回调(tmp_path, rules):
    src = build_docx(tmp_path / "a.docx", paragraphs=[("第一章 绪论", "Heading 1")])
    seen = []
    apply(src, rules, tmp_path / "b.docx", dry_run=True,
          on_stage=lambda msg, done, total: seen.append((done, total, msg)))
    assert seen and seen[0][0] == 0
    assert all(t == seen[0][1] for _, t, _ in seen), "分母中途变了"
    assert any("文本" in m for _, _, m in seen), "应该有一个阶段是修文本"


# ---- 图片段落：不能套样式，固定行距要救回来 ----

from conftest import add_fake_image as add_inline_image


def test_图片段落不套正文样式(tmp_path, rules):
    """正文样式带着"固定行距 20 磅"，会把嵌入型图片裁掉。

    实测：某份论文 31 张内嵌图在完整排版输出里全被套上了固定行距。
    这里是回归测试——图片段落必须原样不动。
    """
    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("摘  要", None, "center", "黑体", "Times New Roman", 18),
        ("正文段落。", None, None, "宋体", "Times New Roman", 12),
    ])
    from docx import Document
    d = Document(src)
    img = d.add_paragraph()
    add_inline_image(img)
    d.save(src)

    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    from docmodel import load
    doc = load(dst)
    for p in doc.paragraphs:
        if any(n.tag.split("}")[-1] in ("drawing", "blip")
               for n in p.element.iter()):
            ls = p.pformat.get("line_spacing")
            assert not (ls and ls[0] == "exact"), \
                f"段{p.index} 是图片段落，却被套上了固定行距 {ls}——图会被裁掉"
            assert p.style_id is None, f"段{p.index} 图片段落不该被指派样式"


def test_图片段落上的固定行距会被改回单倍(tmp_path, rules):
    """已经带着固定行距的图片段落（比如上一版工具处理过的文件）要救回来。"""
    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("摘  要", None, "center", "黑体", "Times New Roman", 18),
    ])
    from docx import Document
    from docx.shared import Pt
    d = Document(src)
    img = d.add_paragraph()
    img.paragraph_format.line_spacing = Pt(20)      # 固定行距
    img.paragraph_format.line_spacing_rule = 4      # EXACTLY
    add_inline_image(img)
    d.save(src)

    dst = tmp_path / "b.docx"
    changes, notes, _, stat = apply(src, rules, dst)
    assert stat["unclipped"] == 1, "该报出救回了一段"

    from docmodel import load
    ls = load(dst).paragraphs[1].pformat.get("line_spacing")
    assert not (ls and ls[0] == "exact"), f"固定行距没清掉：{ls}"


def test_缺内容会在说明里写出来(tmp_path, rules):
    """在缺摘要、缺参考文献的稿子上排版，改动清单看着一切正常，
    用户会以为文档没问题。必须明说缺什么。

    真踩过：用户拿一份缺了大半章节的稿子测试，界面上只有一份正常的改动清单。
    """
    src = build_docx(tmp_path / "a.docx", paragraphs=[("随便一段正文。",)])
    dst = tmp_path / "b.docx"
    changes, notes, _, stat = apply(src, rules, dst)

    miss = stat.get("missing_sections")
    assert miss, "缺章节没被记进 stat，界面就没法醒目提示"
    assert "摘要" in miss and "参考文献" in miss
    assert any("没有检测到" in n for n in notes), f"说明里没写：{notes}"


def test_有的章节不会被报成缺失(tmp_path, rules):
    """备齐的那几章不该出现在缺失列表里（附录、ABSTRACT 没给，本来就该报）。"""
    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("摘  要", None, "center", "黑体", "Times New Roman", 18),
        ("中文摘要内容。", None, None, "宋体", "Times New Roman", 12),
        ("目  录", None, "center", "黑体", "Times New Roman", 16),
        ("参考文献", None, "center", "黑体", "Times New Roman", 16),
        ("[1] 某某. 文章[J]. 期刊, 2024.", None, None, "宋体", "Times New Roman", 12),
        ("致  谢", None, "center", "黑体", "Times New Roman", 16),
        ("感谢。", None, None, "宋体", "Times New Roman", 12),
    ])
    _, notes, _, stat = apply(src, rules, tmp_path / "b.docx")
    for have in ("摘要", "目录", "参考文献", "致谢"):
        assert have not in stat["missing_sections"], f"{have} 明明有，却被报成缺失"
    # 没给的那些仍然要报，而且说明里要点名
    assert "附录" in stat["missing_sections"]
    assert any("附录" in n for n in notes)


def test_单附录只写附录不算缺失(tmp_path, rules):
    """只有一篇附录时规范允许直接写“附录”，不写“附录A”。"""
    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("附录", None, "center", "黑体", "Times New Roman", 16),
    ])
    _, _, _, stat = apply(src, rules, tmp_path / "b.docx")
    assert "附录" not in stat["missing_sections"]


def test_页码外观会被自动改好(tmp_path, rules):
    """页脚是独立部件，排版器要能回写它，且只改页码段落。"""
    from check_docx import run_check
    from conftest import add_page_number_footer
    from docmodel import load

    doc = Document()
    doc.add_paragraph("正文。")
    add_page_number_footer(doc)
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    infos = load(dst).page_numbers
    assert infos, "页码域在回写后丢了"
    for info in infos:
        assert info["align"] == "center"
        assert info["font_ascii"] == "Times New Roman"
        assert info["size_pt"] == 9.0
        assert not info["border"]

    rep, _, _ = run_check(dst, rules)
    assert not [i for i in rep.items
                if i["category"] == "页码" and "外观不统一" in i["msg"]]


def test_脚注会被自动改好(tmp_path, rules):
    """脚注编号写进 sectPr，正文套「脚注」样式并清掉直接格式。"""
    from check_docx import run_check
    from conftest import add_footnote_to_docx
    from docmodel import load

    p = build_docx(tmp_path / "a.docx", paragraphs=[("正文。",)])
    add_footnote_to_docx(p)
    dst = tmp_path / "b.docx"
    apply(p, rules, dst)

    d = load(dst)
    assert len(d.footnote_paras) == 2, "两段脚注正文都该保留"
    refs = list(d.footnotes_root.iter(qn("w:footnoteRef")))
    assert len(refs) == 1, "多段落脚注只有第一段该保留编号标记"
    for info in d.footnote_paras:
        assert info["font_cn"] == "宋体"
        assert info["font_ascii"] == "Times New Roman"
        assert info["size_pt"] == 9.0
        pf = info["pformat"]
        assert (pf.get("align") or "left") == "left"
        assert (pf.get("first_line_chars") or 0) == 0
        ls = pf.get("line_spacing")
        assert not ls or (ls[0] == "multiple" and abs(ls[1] - 1.0) < 0.05)
    for sec in d.sections:
        assert sec.footnote_fmt == "decimalEnclosedCircle"
        assert sec.footnote_restart == "eachPage"

    rep, _, _ = run_check(dst, rules)
    assert not [i for i in rep.items if i["category"] == "脚注"]


def test_图片和文字同段时仍然排版_但行距被钉成单倍(tmp_path, rules):
    """图片锚在标题/题注里时，整段跳过会把标题也跳过（用户实测"某个二级标题没排上"）。

    改成：有文字的照常排版，只把行距钉成单倍防裁图。
    """
    from docx import Document
    from conftest import add_fake_image

    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("摘  要", None, "center", "黑体", "Times New Roman", 18),
        ("图2.1 带图的题注", None, "center", "宋体", "Times New Roman", 10.5),
    ])
    d = Document(src)
    add_fake_image(d.paragraphs[1])          # 题注和嵌入图挤在一段
    d.save(src)

    dst = tmp_path / "b.docx"
    changes, notes, _, stat = apply(src, rules, dst)
    assert stat["skip_image"] == 0, "有文字的图片段落不该被跳过"
    assert stat["unclipped"] == 1, "该给它钉一个单倍行距"

    from docmodel import load, W
    p = next(x for x in load(dst).paragraphs
             if x.text.strip() == "图2.1 带图的题注")
    assert p.style_id, "有文字的图片段落应该照常套样式"
    # docmodel 把 lineRule=auto 换算成倍数，所以"单倍"在这里是 ("multiple", 1.0)
    ls = p.pformat.get("line_spacing")
    assert ls == ("multiple", 1.0),         f"行距该被钉成单倍，实际 {ls}（固定行距会裁掉嵌入图）"


def _style_bold_in(dst, style_name):
    """从写出的 styles.xml 里读某个样式的加粗开关。"""
    import zipfile
    from lxml import etree
    from docmodel import W
    root = etree.fromstring(zipfile.ZipFile(dst).read("word/styles.xml"))
    for s in root.findall(f"{W}style"):
        nm = s.find(f"{W}name")
        if nm is not None and (nm.get(f"{W}val") or "").lower() == style_name.lower():
            b = s.find(f"{W}rPr/{W}b")
            if b is None:
                return None
            return b.get(f"{W}val") not in ("0", "false")
    raise AssertionError(f"没找到样式 {style_name}")


def test_标题样式被显式关掉加粗(tmp_path, rules):
    """Word 内置的 heading 2/3/4 自带 <w:b/>。

    我们改了字体字号却没管加粗，结果标题被我们弄成了粗体——规范要的是
    "黑体 三号"，从没说加粗（黑体本身已经够重）。用户实测发现的。
    """
    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("1.2 国内外研究现状", "Heading 2"),
        ("1.2.1 小节标题", "Heading 3"),
    ])
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)
    for name in ("heading 2", "heading 3"):
        assert _style_bold_in(dst, name) is False, \
            f"{name} 必须显式关掉加粗（不写就会继承内置样式的加粗）"


def test_ABSTRACT标题按规范保持加粗(tmp_path, rules):
    """规范明确要求 ABSTRACT 加粗——别把"标题都不加粗"一刀切。
    （这条原先登记在 not_implemented 里，现在实现了。）"""
    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("ABSTRACT", None, "center", None, "Times New Roman", 18),
    ])
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)
    assert _style_bold_in(dst, "ABSTRACT 标题") is True


def _style_ind_in(dst, style_name):
    import zipfile
    from lxml import etree
    from docmodel import W
    root = etree.fromstring(zipfile.ZipFile(dst).read("word/styles.xml"))
    for s in root.findall(f"{W}style"):
        nm = s.find(f"{W}name")
        if nm is not None and (nm.get(f"{W}val") or "").lower() == style_name.lower():
            ind = s.find(f"{W}pPr/{W}ind")
            if ind is None:
                return {}
            return {k.split("}")[-1]: v for k, v in ind.attrib.items()}
    raise AssertionError(f"没找到样式 {style_name}")


def _style_has_keep(dst, style_name):
    import zipfile
    from lxml import etree
    from docmodel import W
    root = etree.fromstring(zipfile.ZipFile(dst).read("word/styles.xml"))
    for s in root.findall(f"{W}style"):
        nm = s.find(f"{W}name")
        if nm is not None and (nm.get(f"{W}val") or "").lower() == style_name.lower():
            ppr = s.find(f"{W}pPr")
            return (ppr is not None
                    and ppr.find(f"{W}keepNext") is not None
                    and ppr.find(f"{W}keepLines") is not None)
    raise AssertionError(f"没找到样式 {style_name}")


def _add_style_ind(style, **attrs):
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    ppr = style.element.get_or_add_pPr()
    ind = ppr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        ppr.append(ind)
    for k, v in attrs.items():
        ind.set(qn(f"w:{k}"), str(v))


def test_标题首行缩进零值同时写磅值(tmp_path, rules):
    """原稿 heading 1-4 同时写了 firstLine=0 和 firstLineChars=0。

    上一版只写 Chars=0，WPS 继续继承 Normal 的 firstLine=200，所有标题
    都多出一截首行缩进。用户肉眼发现的。
    """
    doc = Document()
    _add_style_ind(doc.styles["Normal"], firstLine=200, firstLineChars=200)
    doc.add_paragraph("第一章 绪论", style="Heading 1")
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    ind = _style_ind_in(dst, "heading 1")
    assert ind.get("firstLineChars") == "0"
    assert ind.get("firstLine") == "0", \
        "0 值必须同时写磅值，否则 WPS 会继承 Normal 的 200"


def test_标题补上跨页保护(tmp_path, rules):
    """规范没写，但老师通常要求标题不要孤零零留在页底。

    自动排版给 heading 1-4 的样式加 keepNext / keepLines。
    """
    extra = dict(rules)
    extra["pagination_guard"] = {"heading_keep": True}
    doc = Document()
    ppr = doc.styles["Heading 1"].element.get_or_add_pPr()
    for tag in ("keepNext", "keepLines"):
        node = ppr.find(qn(f"w:{tag}"))
        if node is not None:
            ppr.remove(node)
    doc.add_paragraph("第一章 绪论", style="Heading 1")
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"

    changes, _, _, _ = apply(src, extra, dst)
    assert _style_has_keep(dst, "heading 1")
    assert any("跨页保护" in c.what for c in changes), \
        "补了跨页属性就要在改动清单里说清楚"


def test_英文题注按题注样式居中(tmp_path, rules):
    """Figure / Table 开头的英文题注原先被当正文，居中丢了。

    归到题注类型后，套的是“图题 / 表题”样式（居中、无缩进）。
    """
    from docx import Document
    doc = Document()
    doc.add_paragraph("Figure 1.1 Technical route")
    doc.add_paragraph("Table2.1 Elution gradients")
    doc.add_paragraph("(a) Phenotypic characteristics; (b) Average fruit weight")
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    from docmodel import load
    by_text = {p.text: p for p in load(dst).paragraphs}
    fig = by_text["Figure 1.1 Technical route"]
    tab = by_text["Table2.1 Elution gradients"]
    note = by_text["(a) Phenotypic characteristics; (b) Average fruit weight"]
    assert fig.style_name == "图题" and fig.align == "center"
    assert tab.style_name == "表题" and tab.align == "center"
    assert note.style_name == "图注" and note.align == "center"


def test_标题与图片之间的空段也设同页(tmp_path, rules):
    """标题和图片之间隔着空段时，Word 的 keepNext 只拴住空段，图片仍会跑。

    1.4 研究方法这类“标题 + 空段 + 图片”的结构，空段必须一起拴上。
    """
    from conftest import add_fake_image

    doc = Document()
    doc.add_paragraph("1.4 研究方法", style="Heading 2")
    doc.add_paragraph("")
    pic = doc.add_paragraph("")
    add_fake_image(pic)
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"

    _, notes, _, _ = apply(src, rules, dst)
    from docmodel import load
    d = load(dst)
    assert d.paragraphs[1].pformat.get("keep_next") is True, \
        "标题和图片之间的空段必须设「与下段同页」"
    assert any("空段补了" in n for n in notes)


def test_保留eastAsia提示避免引号变西文(tmp_path, rules):
    """run 上的 hint="eastAsia" 决定“”这类共用字符用哪套字形。

    整块删 rFonts 会把 hint 一起删掉，WPS 就按西文字体渲染引号，
    看起来像全文引号变成了英文引号。只能删字体名，不能删 hint。
    """
    from docx.oxml import OxmlElement
    import zipfile
    from lxml import etree
    from docmodel import W

    doc = Document()
    p = doc.add_paragraph()
    r = p.add_run("“示例植物”")
    rpr = r._element.get_or_add_rPr()
    rf = OxmlElement("w:rFonts")
    rf.set(qn("w:hint"), "eastAsia")
    rf.set(qn("w:ascii"), "宋体")
    rpr.insert(0, rf)
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    root = etree.fromstring(zipfile.ZipFile(dst).read("word/document.xml"))
    for run in root.iter(f"{W}r"):
        t = "".join(x.text or "" for x in run.iter(f"{W}t"))
        if "“示例植物”" in t:
            fonts = run.find(f"{W}rPr/{W}rFonts")
            assert fonts is not None, "hint 必须保留"
            assert fonts.get(f"{W}hint") == "eastAsia"
            assert fonts.get(f"{W}ascii") is None, "字体名仍要清掉"
            return
    raise AssertionError("没找到目标 run")


def test_参考文献标题后补空行(tmp_path, rules):
    """规范要求标题下方空一行空白行，学校模板里也是一个空段落。

    原先只把标题套了样式，空行没补，标题和第一条参考文献贴在一起。
    """
    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("参考文献",),
        ("[1] 张三. 论文[J]. 学报, 2020.",),
    ])
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    from docmodel import load
    d = load(dst)
    idx = next(p.index for p in d.paragraphs if p.text.strip() == "参考文献")
    assert d.paragraphs[idx + 1].text.strip() == "", "标题后应有一个空段落"


def test_已有空行不重复补(tmp_path, rules):
    src = build_docx(tmp_path / "a.docx", paragraphs=[
        ("参考文献",),
        ("",),
        ("[1] 张三. 论文[J]. 学报, 2020.",),
    ])
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    from docmodel import load
    d = load(dst)
    idx = next(p.index for p in d.paragraphs if p.text.strip() == "参考文献")
    assert d.paragraphs[idx + 1].text.strip() == ""
    assert d.paragraphs[idx + 2].text.strip() != "", "空行不应重复"


def test_致谢落款保持右对齐(tmp_path, rules):
    """落款不能套正文样式：原名右对齐，套完会变成两端对齐、跑到左边。"""
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    doc = Document()
    doc.add_paragraph("致  谢")
    doc.add_paragraph("感谢导师的悉心指导。")
    name = doc.add_paragraph("张三")
    name.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    date = doc.add_paragraph("2026年6月")
    date.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    from docmodel import load
    d = load(dst)
    for text in ("张三", "2026年6月"):
        p = next(x for x in d.paragraphs if x.text.strip() == text)
        assert p.align == "right", f"{text} 应保持右对齐"
        assert p.style_id is None, f"{text} 不应被套正文样式"


def test_封面只检查不修改(tmp_path, rules):
    """封面版式差异大，改字号/缩进容易把文字挤到下一行，所以只报告。"""
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    def set_ind(p, chars):
        from docx.oxml import OxmlElement
        from docx.oxml.ns import qn
        ppr = p._p.get_or_add_pPr()
        ind = OxmlElement("w:ind")
        ind.set(qn("w:firstLineChars"), str(int(round(chars * 100))))
        ppr.append(ind)

    doc = Document()
    p = doc.add_paragraph("分类号：    10538      密级：")
    set_ind(p, 3)
    t = doc.add_paragraph("硕士学术学位论文")
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    set_ind(t, 2)
    f = doc.add_paragraph("作 者 姓 名：  张三")
    from conftest import set_font
    for run in f.runs:
        set_font(run, size_pt=12)
    set_ind(f, 8)
    doc.add_paragraph("摘  要")
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    from docmodel import load
    d = load(dst)
    label = next(x for x in d.paragraphs if x.text.startswith("分类号"))
    title = next(x for x in d.paragraphs if x.text.strip() == "硕士学术学位论文")
    field = next(x for x in d.paragraphs if x.text.strip().startswith("作 者"))
    assert label.pformat.get("first_line_chars") == 3, "分类号缩进不该被改"
    assert title.pformat.get("first_line_chars") == 2, "封面标题缩进不该被改"
    assert field.pformat.get("first_line_chars") == 8, "作者信息缩进不该被改"
    assert abs(field.size_pt - 12.0) < 0.01, "作者信息字号不该被改"


def test_图片和图题之间补同页(tmp_path, rules):
    from conftest import add_fake_image

    doc = Document()
    pic = doc.add_paragraph("")
    add_fake_image(pic)
    doc.add_paragraph("图2.7 WRKY75的表达动态")
    doc.add_paragraph("Fig.2.7 Expression Dynamics of WRKY75 Gene")
    src = tmp_path / "a.docx"
    doc.save(src)
    dst = tmp_path / "b.docx"
    apply(src, rules, dst)

    from docmodel import load, has_drawing
    d = load(dst)
    img = next(x for x in d.paragraphs if has_drawing(x.element))
    cap = next(x for x in d.paragraphs
               if x.text.strip().startswith("图2.7"))
    assert img.pformat.get("keep_next") is True, "图片必须拴住下面的图题"
    assert cap.pformat.get("keep_next") is True, "中文图题必须拴住英文图题"
