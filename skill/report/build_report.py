"""연구 보고서 생성기: 하나의 JSON 명세 → docx / pdf / pptx / xlsx / hwpx (모두 같은 고정 양식).

사용법:
  python build_report.py spec.json --formats docx,pdf --out-dir <폴더> [--profile profile.json]

양식(순서 고정, 바꾸지 않는다):
  표지(제목·부제·이름·학번·소속·작성일) → 초록·주제어 → 1. 서론 → 2. 연구 방법
  → 3. 연구 내용 및 결과 → 4. 고찰 → 5. 결론 → 참고문헌(마지막 페이지, 번호·문서 제목·발행처·링크·확인일)
"""
import argparse
import datetime as dt
import json
import os
import re
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
FORMATS = ["docx", "pdf", "pptx", "xlsx", "hwpx"]
FONT = "맑은 고딕"
ACCENT = (0x1F, 0x3A, 0x5F)  # 남색


# ---------------------------------------------------------------- 명세 정리
def load_spec(spec_path, profile_path):
    spec = json.loads(Path(spec_path).read_text(encoding="utf-8"))
    profile = json.loads(Path(profile_path).read_text(encoding="utf-8"))
    for key in ("name", "student_id"):
        if not str(profile.get(key, "")).strip():
            sys.exit(f"profile.json의 '{key}'가 비어 있습니다.")
    for key in ("title", "abstract", "sections", "references"):
        if key not in spec:
            sys.exit(f"명세에 '{key}'가 없습니다.")
    if not spec["references"]:
        sys.exit("참고문헌이 비어 있습니다. 출처 없이 보고서를 만들지 않습니다.")
    for i, r in enumerate(spec["references"], 1):
        if not r.get("title") or not str(r.get("url", "")).startswith("http"):
            sys.exit(f"참고문헌 {i}번에 문서 제목 또는 링크(http...)가 없습니다.")
    spec["date"] = spec.get("date") or dt.date.today().strftime("%Y. %m. %d.")
    spec["profile"] = profile
    return spec


def body_sections(spec):
    """고정된 장 순서. [(장 제목, [(소제목 or None, [문단...])...])]"""
    s = spec["sections"]
    def plain(key):
        return [(None, s.get(key, []))]
    results = [(r.get("heading"), r.get("paragraphs", [])) for r in s.get("results", [])]
    return [
        ("1. 서론", plain("introduction")),
        ("2. 연구 방법", plain("methods")),
        ("3. 연구 내용 및 결과", results or [(None, [])]),
        ("4. 고찰", plain("discussion")),
        ("5. 결론", plain("conclusion")),
    ]


def cover_rows(spec):
    p = spec["profile"]
    rows = [("이름", p["name"]), ("학번", p["student_id"])]
    if p.get("affiliation"):
        rows.append(("소속", p["affiliation"]))
    rows.append(("작성일", spec["date"]))
    return rows


def ref_rows(spec):
    return [(str(i), r["title"], r.get("publisher", ""), r["url"], r.get("accessed", spec["date"]))
            for i, r in enumerate(spec["references"], 1)]


REF_HEAD = ("번호", "문서 제목", "발행처", "링크", "확인일")


# ---------------------------------------------------------------- DOCX
def build_docx(spec, out):
    from docx import Document
    from docx.enum.section import WD_SECTION
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.oxml.ns import qn
    from docx.shared import Pt, RGBColor, Cm

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = sec.bottom_margin = Cm(2.5)
        sec.left_margin = sec.right_margin = Cm(2.5)
    st = doc.styles["Normal"]
    st.font.name = FONT
    st.font.size = Pt(11)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
    st.paragraph_format.line_spacing = 1.5

    def para(text, size=11, bold=False, align=None, color=None, space_after=6):
        p = doc.add_paragraph()
        r = p.add_run(text)
        r.font.size = Pt(size); r.bold = bold
        r.font.name = FONT; r._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)
        if color: r.font.color.rgb = RGBColor(*color)
        if align is not None: p.alignment = align
        p.paragraph_format.space_after = Pt(space_after)
        return p

    def page_break():
        doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # 표지
    for _ in range(6): doc.add_paragraph()
    para("연 구 보 고 서", 14, True, WD_ALIGN_PARAGRAPH.CENTER, ACCENT)
    para(spec["title"], 24, True, WD_ALIGN_PARAGRAPH.CENTER, space_after=4)
    if spec.get("subtitle"):
        para(spec["subtitle"], 14, False, WD_ALIGN_PARAGRAPH.CENTER)
    for _ in range(8): doc.add_paragraph()
    t = doc.add_table(rows=0, cols=2); t.style = "Table Grid"
    t.alignment = 1
    for k, v in cover_rows(spec):
        c = t.add_row().cells
        c[0].text, c[1].text = k, v
        c[0].paragraphs[0].runs[0].bold = True
        c[0].width, c[1].width = Cm(3), Cm(7)
    page_break()

    # 초록
    para("초록", 16, True, color=ACCENT)
    para(spec["abstract"])
    if spec.get("keywords"):
        para("주제어: " + ", ".join(spec["keywords"]), bold=True)
    page_break()

    # 본문
    for chapter, subs in body_sections(spec):
        para(chapter, 16, True, color=ACCENT, space_after=8)
        for sub, paras in subs:
            if sub: para(sub, 13, True)
            for x in paras: para(x)

    # 참고문헌 (마지막 페이지)
    page_break()
    para("참고문헌 (출처)", 16, True, color=ACCENT)
    t = doc.add_table(rows=1, cols=5); t.style = "Table Grid"
    for c, h in zip(t.rows[0].cells, REF_HEAD):
        c.text = h; c.paragraphs[0].runs[0].bold = True
    for row in ref_rows(spec):
        cells = t.add_row().cells
        for c, v in zip(cells, row):
            c.text = v
            for r in c.paragraphs[0].runs: r.font.size = Pt(9)
    doc.save(out)


# ---------------------------------------------------------------- PDF
def build_pdf(spec, out):
    from reportlab.lib import colors
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import cm
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import (PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                    TableStyle)
    from xml.sax.saxutils import escape

    fdir = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
    pdfmetrics.registerFont(TTFont("KR", str(fdir / "malgun.ttf")))
    pdfmetrics.registerFont(TTFont("KRB", str(fdir / "malgunbd.ttf")))
    acc = colors.Color(*[c / 255 for c in ACCENT])
    S = lambda name, **kw: ParagraphStyle(name, fontName=kw.pop("f", "KR"), wordWrap="CJK", **kw)
    body = S("b", fontSize=11, leading=17, spaceAfter=6)
    h1 = S("h1", f="KRB", fontSize=16, leading=22, textColor=acc, spaceBefore=10, spaceAfter=8)
    h2 = S("h2", f="KRB", fontSize=13, leading=18, spaceBefore=6, spaceAfter=4)
    small = S("s", fontSize=8.5, leading=11)
    P = lambda t, st=body: Paragraph(escape(t), st)

    el = [Spacer(1, 5 * cm),
          P("연 구 보 고 서", S("c0", f="KRB", fontSize=14, alignment=1, textColor=acc, leading=20)),
          Spacer(1, 0.4 * cm),
          P(spec["title"], S("c1", f="KRB", fontSize=24, alignment=1, leading=32))]
    if spec.get("subtitle"):
        el.append(P(spec["subtitle"], S("c2", fontSize=14, alignment=1, leading=20)))
    el.append(Spacer(1, 6 * cm))
    ct = Table([[P(k, S("k", f="KRB", fontSize=11)), P(v)] for k, v in cover_rows(spec)],
               colWidths=[3 * cm, 7 * cm])
    ct.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                            ("BACKGROUND", (0, 0), (0, -1), colors.whitesmoke)]))
    el += [ct, PageBreak(), P("초록", h1), P(spec["abstract"])]
    if spec.get("keywords"):
        el.append(P("주제어: " + ", ".join(spec["keywords"]), S("kw", f="KRB", fontSize=11, leading=16)))
    el.append(PageBreak())
    for chapter, subs in body_sections(spec):
        el.append(P(chapter, h1))
        for sub, paras in subs:
            if sub: el.append(P(sub, h2))
            el += [P(x) for x in paras]
    el += [PageBreak(), P("참고문헌 (출처)", h1)]
    data = [[P(h, S("rh", f="KRB", fontSize=9, leading=12)) for h in REF_HEAD]]
    data += [[P(v, small) for v in row] for row in ref_rows(spec)]
    rt = Table(data, colWidths=[1.1 * cm, 5 * cm, 2.8 * cm, 5.6 * cm, 2 * cm], repeatRows=1)
    rt.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.grey),
                            ("BACKGROUND", (0, 0), (-1, 0), colors.whitesmoke),
                            ("VALIGN", (0, 0), (-1, -1), "TOP")]))
    el.append(rt)

    def footer(c, d):
        if d.page > 1:
            c.setFont("KR", 9); c.drawCentredString(A4[0] / 2, 1.2 * cm, f"- {d.page - 1} -")
    SimpleDocTemplate(str(out), pagesize=A4, leftMargin=2.5 * cm, rightMargin=2.5 * cm,
                      topMargin=2.5 * cm, bottomMargin=2.5 * cm, title=spec["title"],
                      author=spec["profile"]["name"]).build(el, onLaterPages=footer)


# ---------------------------------------------------------------- PPTX
def build_pptx(spec, out):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    prs = Presentation(); prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    acc = RGBColor(*ACCENT)

    def box(slide, x, y, w, h, lines, size=18, bold=False, color=None, align=None):
        tf = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
        tf.word_wrap = True
        for i, line in enumerate(lines):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            r = p.add_run(); r.text = line
            r.font.size, r.font.bold, r.font.name = Pt(size), bold, FONT
            if color: r.font.color.rgb = color
            if align is not None: p.alignment = align
            p.space_after = Pt(8)
        return tf

    def titled(title):
        s = prs.slides.add_slide(blank)
        bar = s.shapes.add_shape(1, 0, 0, prs.slide_width, Inches(0.15))
        bar.fill.solid(); bar.fill.fore_color.rgb = acc; bar.line.fill.background()
        box(s, 0.6, 0.4, 12, 0.9, [title], 30, True, acc)
        return s

    def chunks(paras, n=3):
        return [paras[i:i + n] for i in range(0, len(paras), n)] or [[]]

    # 표지
    s = prs.slides.add_slide(blank)
    box(s, 0.8, 2.0, 11.7, 0.6, ["연 구 보 고 서"], 18, True, acc, 2)
    box(s, 0.8, 2.6, 11.7, 1.4, [spec["title"]], 40, True, None, 2)
    if spec.get("subtitle"): box(s, 0.8, 3.9, 11.7, 0.6, [spec["subtitle"]], 20, False, None, 2)
    box(s, 0.8, 5.3, 11.7, 1.5, [f"{k}: {v}" for k, v in cover_rows(spec)], 16, False, None, 2)

    s = titled("초록")
    lines = [spec["abstract"]] + (["주제어: " + ", ".join(spec["keywords"])] if spec.get("keywords") else [])
    box(s, 0.8, 1.5, 11.7, 5.5, lines, 16)

    for chapter, subs in body_sections(spec):
        for sub, paras in subs:
            for part in chunks(paras):
                s = titled(chapter + (f" — {sub}" if sub else ""))
                box(s, 0.8, 1.5, 11.7, 5.6, part, 15)

    rows = ref_rows(spec)
    for i in range(0, len(rows), 8):
        s = titled("참고문헌 (출처)")
        part = rows[i:i + 8]
        tbl = s.shapes.add_table(len(part) + 1, 5, Inches(0.5), Inches(1.4), Inches(12.3),
                                 Inches(0.4 * (len(part) + 1))).table
        for j, w in enumerate([0.7, 4.0, 2.0, 4.4, 1.2]): tbl.columns[j].width = Inches(w)
        for r, row in enumerate([REF_HEAD] + part):
            for c, v in enumerate(row):
                cell = tbl.cell(r, c); cell.text = v
                for p in cell.text_frame.paragraphs:
                    for run in p.runs: run.font.size, run.font.name = Pt(11 if r == 0 else 10), FONT
    prs.save(out)


# ---------------------------------------------------------------- XLSX
def build_xlsx(spec, out):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    hexc = "%02X%02X%02X" % ACCENT
    thin = Side(style="thin", color="999999"); border = Border(thin, thin, thin, thin)
    head_fill = PatternFill("solid", fgColor=hexc)
    wrap = Alignment(wrap_text=True, vertical="top")

    wb = Workbook()
    ws = wb.active; ws.title = "표지"
    ws["A1"] = "연구 보고서"; ws["A1"].font = Font(name=FONT, size=12, bold=True, color=hexc)
    ws["A2"] = spec["title"]; ws["A2"].font = Font(name=FONT, size=20, bold=True)
    ws["A3"] = spec.get("subtitle", "")
    for i, (k, v) in enumerate(cover_rows(spec), 5):
        ws.cell(i, 1, k).font = Font(name=FONT, bold=True); ws.cell(i, 2, v)
        ws.cell(i, 1).border = ws.cell(i, 2).border = border
    ws.column_dimensions["A"].width = 14; ws.column_dimensions["B"].width = 50

    ws = wb.create_sheet("본문")
    ws.append(["장", "소제목", "내용"])
    ws.append(["초록", "", spec["abstract"]])
    if spec.get("keywords"): ws.append(["초록", "주제어", ", ".join(spec["keywords"])])
    for chapter, subs in body_sections(spec):
        for sub, paras in subs:
            for x in paras: ws.append([chapter, sub or "", x])
    for col, w in zip("ABC", (20, 24, 100)): ws.column_dimensions[col].width = w

    ws2 = wb.create_sheet("참고문헌")
    ws2.append(list(REF_HEAD))
    for row in ref_rows(spec): ws2.append(list(row))
    for r, row in enumerate(ws2.iter_rows(min_row=2), 2):
        row[3].hyperlink = row[3].value; row[3].style = "Hyperlink"
    for col, w in zip("ABCDE", (6, 50, 20, 60, 14)): ws2.column_dimensions[col].width = w

    for sheet in (ws, ws2):
        for c in sheet[1]:
            c.font = Font(name=FONT, bold=True, color="FFFFFF"); c.fill = head_fill
        for row in sheet.iter_rows():
            for c in row: c.alignment = wrap; c.border = border
        sheet.freeze_panes = "A2"
    wb.save(out)


# ---------------------------------------------------------------- HWPX (hwpx-skill 사용)
def to_markdown(spec):
    md = [f"# {spec['title']}"]
    if spec.get("subtitle"): md.append(f"**{spec['subtitle']}**")
    md.append("")
    md.append("| 항목 | 내용 |\n|---|---|")
    md += [f"| {k} | {v} |" for k, v in cover_rows(spec)]
    md += ["", "## 초록", spec["abstract"]]
    if spec.get("keywords"): md.append("**주제어:** " + ", ".join(spec["keywords"]))
    for chapter, subs in body_sections(spec):
        md += ["", f"## {chapter}"]
        for sub, paras in subs:
            if sub: md += ["", f"### {sub}"]
            md += ["", *[p + "\n" for p in paras]]
    md += ["", "## 참고문헌 (출처)", "", "| " + " | ".join(REF_HEAD) + " |", "|---|---|---|---|---|"]
    md += ["| " + " | ".join(v.replace("|", "/") for v in row) + " |" for row in ref_rows(spec)]
    return "\n".join(md) + "\n"


def find_hwpx_skill():
    for c in [os.environ.get("HWPX_SKILL_DIR"), Path.home() / ".claude/skills/hwpx-skill"]:
        if c and (Path(c) / "scripts/one_shot.py").exists():
            return Path(c)
    sys.exit("hwpx-skill을 찾지 못했습니다 (~/.claude/skills/hwpx-skill).")


def build_hwpx(spec, out):
    skill = find_hwpx_skill()
    with tempfile.TemporaryDirectory() as td:
        sp = Path(td) / "spec.json"
        sp.write_text(json.dumps({
            "version": 1, "kind": "markdown", "template": "report",
            "output": str(Path(out).resolve()), "markdown": to_markdown(spec),
            "quality": {"hancom": "off", "reject_placeholders": True, "writing": "off"},
            "metadata_date": dt.date.today().isoformat(),
        }, ensure_ascii=False), encoding="utf-8")
        r = subprocess.run([sys.executable, str(skill / "scripts/one_shot.py"), str(sp),
                            "--report", str(Path(td) / "q.json")],
                           cwd=skill, capture_output=True, text=True, encoding="utf-8")
        if not Path(out).exists():
            sys.exit("HWPX 생성 실패:\n" + r.stdout[-2000:] + r.stderr[-2000:])


BUILDERS = {"docx": build_docx, "pdf": build_pdf, "pptx": build_pptx, "xlsx": build_xlsx, "hwpx": build_hwpx}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("spec")
    ap.add_argument("--formats", default="docx")
    ap.add_argument("--out-dir", default=".")
    ap.add_argument("--profile", default=str(HERE / "profile.json"))
    a = ap.parse_args()
    spec = load_spec(a.spec, a.profile)
    fmts = [f.strip().lower() for f in a.formats.split(",") if f.strip()]
    if "all" in fmts: fmts = FORMATS
    bad = [f for f in fmts if f not in FORMATS]
    if bad: sys.exit(f"지원하지 않는 형식: {bad} (지원: {FORMATS})")
    out_dir = Path(a.out_dir); out_dir.mkdir(parents=True, exist_ok=True)
    stem = re.sub(r'[\\/:*?"<>|]', "", spec["title"]).strip()[:60] or "report"
    stem = f"{stem}_{spec['profile']['student_id']}"
    for f in fmts:
        out = out_dir / f"{stem}.{f}"
        BUILDERS[f](spec, out)
        print(f"OK {out.resolve()}")


if __name__ == "__main__":
    main()
