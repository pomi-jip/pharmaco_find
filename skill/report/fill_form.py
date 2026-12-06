"""기존 파일(양식)의 빈칸에 내 정보를 채운다. 원본은 건드리지 않고 새 파일로 저장한다.

사용법:
  python fill_form.py <양식 파일> --info <정보 파일> [--out <출력 파일>] [--set 키=값 ...] [--overwrite]

- 양식: docx, xlsx, pptx, hwpx, pdf(입력 필드가 있는 PDF만)
- 정보 파일: json / txt·md("키: 값" 줄) / docx / xlsx(두 열). 생략하면 profile.json을 쓴다.
- 날짜 칸은 정보 파일에 없으면 오늘 날짜로 채운다.

채우는 규칙(이미 내용이 있는 칸은 --overwrite 없이는 바꾸지 않는다):
  1) {{이름}}, {{name}} 같은 자리표시자 → 값으로 교체
  2) 표에서 라벨 칸(예: "성명") 오른쪽(없으면 아래) 칸이 비어 있으면 → 값 입력
  3) "이름:", "학번 :" 처럼 콜론으로 끝나거나 뒤에 밑줄(____)만 있는 문장 → 값 입력
"""
import argparse
import datetime as dt
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HERE = Path(__file__).resolve().parent

# 표준 키 → 양식에서 쓰일 수 있는 라벨
ALIASES = {
    "name": ["이름", "성명", "성 명", "이 름", "작성자", "제출자", "name"],
    "student_id": ["학번", "학 번", "student id", "studentid", "id"],
    "affiliation": ["소속", "학과", "전공", "학부", "affiliation", "department", "major"],
    "date": ["작성일", "제출일", "날짜", "일자", "작성일자", "제출일자", "date"],
    "email": ["이메일", "email", "e-mail"],
    "phone": ["연락처", "전화번호", "휴대폰", "phone"],
}


def norm(s):
    return re.sub(r"[\s:：_·\.\-]+", "", str(s)).lower()


def canonical(key):
    n = norm(key)
    for k, labels in ALIASES.items():
        if n == norm(k) or n in (norm(l) for l in labels):
            return k
    return key.strip()


# ---------------------------------------------------------------- 정보 파일 읽기
def read_info(path):
    p = Path(path)
    ext = p.suffix.lower()
    pairs = {}
    if ext == ".json":
        pairs = json.loads(p.read_text(encoding="utf-8"))
    elif ext in (".txt", ".md", ""):
        for line in p.read_text(encoding="utf-8").splitlines():
            m = re.match(r"\s*[-*]?\s*([^:：=]+)[:：=]\s*(.+)", line)
            if m:
                pairs[m.group(1)] = m.group(2)
    elif ext == ".docx":
        from docx import Document
        d = Document(p)
        for para in d.paragraphs:
            m = re.match(r"\s*([^:：]+)[:：]\s*(.+)", para.text)
            if m:
                pairs[m.group(1)] = m.group(2)
        for t in d.tables:
            for row in t.rows:
                cells = [c.text.strip() for c in row.cells]
                for i in range(0, len(cells) - 1, 2):
                    if cells[i] and cells[i + 1]:
                        pairs[cells[i]] = cells[i + 1]
    elif ext == ".xlsx":
        from openpyxl import load_workbook
        for row in load_workbook(p, data_only=True).active.iter_rows(values_only=True):
            if row and len(row) > 1 and row[0] and row[1] is not None:
                pairs[str(row[0])] = str(row[1])
    else:
        sys.exit(f"지원하지 않는 정보 파일 형식: {ext}")
    info = {canonical(k): str(v).strip() for k, v in pairs.items() if str(v).strip()}
    return info


def build_values(info):
    """라벨(정규화) → 값. 표준 키의 모든 별칭과 사용자 정의 키를 포함."""
    info = dict(info)
    info.setdefault("date", dt.date.today().strftime("%Y. %m. %d."))
    values = {}
    for k, v in info.items():
        for label in ALIASES.get(k, []) + [k]:
            values[norm(label)] = v
    return info, values


PH = re.compile(r"\{\{\s*([^}]+?)\s*\}\}")
BLANK_TAIL = re.compile(r"^(?P<label>.+?)\s*[:：]?\s*(?P<blank>_{2,}|\s*)$")


def fill_text(text, values, filled):
    """자리표시자/콜론 라벨 문장 처리. 바뀐 문자열 또는 None."""
    def rep(m):
        v = values.get(norm(m.group(1)))
        if v is None:
            return m.group(0)
        filled.append(m.group(1)); return v
    new = PH.sub(rep, text)
    if new != text:
        return new
    m = BLANK_TAIL.match(text)
    if m and (":" in text or "：" in text or "__" in text):
        v = values.get(norm(m.group("label")))
        if v:
            filled.append(m.group("label").strip())
            head = text[: m.start("blank")].rstrip()
            if not head.endswith((":", "：")):
                head += ":"
            return f"{head} {v}"
    return None


def is_label(text, values):
    return bool(text.strip()) and norm(text) in values


# ---------------------------------------------------------------- DOCX
def set_para_text(para, text):
    runs = para.runs
    if runs:
        runs[0].text = text
        for r in runs[1:]:
            r.text = ""
    else:
        para.add_run(text)


def fill_docx(src, out, values, overwrite, filled):
    from docx import Document
    d = Document(src)

    def paras(container):
        yield from container.paragraphs
        for t in container.tables:
            for row in t.rows:
                for c in row.cells:
                    yield from paras(c)

    def tables(container):
        for t in container.tables:
            yield t
            for row in t.rows:
                for c in row.cells:
                    yield from tables(c)

    containers = [d] + [s.header for s in d.sections] + [s.footer for s in d.sections]
    # 표 라벨 → 옆/아래 칸
    for cont in containers:
        for t in tables(cont):
            grid = [list(r.cells) for r in t.rows]
            for i, row in enumerate(grid):
                for j, cell in enumerate(row):
                    if not is_label(cell.text, values):
                        continue
                    target = None
                    if j + 1 < len(row) and row[j + 1]._tc is not cell._tc:
                        target = row[j + 1]
                    elif i + 1 < len(grid):
                        target = grid[i + 1][j]
                    if target is None or is_label(target.text, values):
                        continue
                    if target.text.strip() and not overwrite:
                        continue
                    set_para_text(target.paragraphs[0], values[norm(cell.text)])
                    filled.append(cell.text.strip())
    for cont in containers:
        for p in paras(cont):
            new = fill_text(p.text, values, filled)
            if new is not None:
                set_para_text(p, new)
    d.save(out)


# ---------------------------------------------------------------- XLSX
def fill_xlsx(src, out, values, overwrite, filled):
    from openpyxl import load_workbook
    wb = load_workbook(src)
    for ws in wb.worksheets:
        merged_tail = {c for rng in ws.merged_cells.ranges for row in ws[rng.coord] for c in row[1:]}
        for row in ws.iter_rows():
            for cell in row:
                if not isinstance(cell.value, str):
                    continue
                if PH.search(cell.value):
                    cell.value = fill_text(cell.value, values, filled) or cell.value
                    continue
                if not is_label(cell.value, values):
                    new = fill_text(cell.value, values, filled)
                    if new: cell.value = new
                    continue
                v = values[norm(cell.value)]
                # 오른쪽(병합 칸 건너뛰기) → 아래
                c = cell.column + 1
                while ws.cell(cell.row, c) in merged_tail:
                    c += 1
                for tgt in (ws.cell(cell.row, c), ws.cell(cell.row + 1, cell.column)):
                    if isinstance(tgt.value, str) and is_label(tgt.value, values):
                        continue
                    if tgt.value in (None, "") or overwrite:
                        tgt.value = v; filled.append(cell.value.strip())
                    break
    wb.save(out)


# ---------------------------------------------------------------- PPTX
def fill_pptx(src, out, values, overwrite, filled):
    from pptx import Presentation
    prs = Presentation(src)

    def shapes(coll):
        for sh in coll:
            yield sh
            if sh.shape_type == 6:  # group
                yield from shapes(sh.shapes)

    for slide in prs.slides:
        for sh in shapes(slide.shapes):
            if sh.has_text_frame:
                for p in sh.text_frame.paragraphs:
                    text = "".join(r.text for r in p.runs)
                    new = fill_text(text, values, filled)
                    if new is not None and p.runs:
                        p.runs[0].text = new
                        for r in p.runs[1:]: r.text = ""
            if getattr(sh, "has_table", False) and sh.has_table:
                rows = list(sh.table.rows)
                for i, row in enumerate(rows):
                    cells = list(row.cells)
                    for j, cell in enumerate(cells):
                        if not is_label(cell.text, values):
                            new = fill_text(cell.text, values, filled)
                            if new is not None: cell.text = new
                            continue
                        tgt = cells[j + 1] if j + 1 < len(cells) else (
                            rows[i + 1].cells[j] if i + 1 < len(rows) else None)
                        if tgt is None or is_label(tgt.text, values):
                            continue
                        if not tgt.text.strip() or overwrite:
                            tgt.text = values[norm(cell.text)]; filled.append(cell.text.strip())
    prs.save(out)


# ---------------------------------------------------------------- PDF (입력 필드)
def fill_pdf(src, out, values, overwrite, filled):
    from pypdf import PdfReader, PdfWriter
    reader = PdfReader(src)
    fields = reader.get_fields() or {}
    if not fields:
        sys.exit("이 PDF에는 입력 필드가 없어 칸을 채울 수 없습니다. docx·hwpx 등 원본 파일을 올려 주세요.")
    # 표준 PDF 글꼴은 한글을 못 그리므로, 맑은 고딕으로 값을 페이지에 직접 찍고 채운 필드는 제거(평탄화)한다.
    import io, os
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    fdir = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"
    pdfmetrics.registerFont(TTFont("KR", str(fdir / "malgun.ttf")))
    writer = PdfWriter(); writer.append(reader)
    for page in writer.pages:
        annots = page.get("/Annots")
        if not annots:
            continue
        w, h = float(page.mediabox.width), float(page.mediabox.height)
        buf = io.BytesIO(); c = canvas.Canvas(buf, pagesize=(w, h)); drew = False
        keep = []
        for ref in annots:
            a = ref.get_object()
            name = a.get("/T") or (a.get("/Parent") or {}).get("/T")
            if a.get("/Subtype") != "/Widget" or name is None:
                keep.append(ref); continue
            label = a.get("/TU") or name
            v = values.get(norm(label)) or values.get(norm(name))
            if not v or (a.get("/V") and not overwrite):
                keep.append(ref); continue
            x1, y1, x2, y2 = [float(n) for n in a["/Rect"]]
            size = min(11, (y2 - y1) * 0.6)
            c.setFont("KR", size); c.drawString(x1 + 3, y1 + (y2 - y1 - size) / 2 + 1, v)
            drew = True; filled.append(str(label))
        if drew:
            c.save(); buf.seek(0)
            page.merge_page(PdfReader(buf).pages[0])
            from pypdf.generic import ArrayObject, NameObject
            page[NameObject("/Annots")] = ArrayObject(keep)
    if "/AcroForm" in writer._root_object:
        live = {id(r.get_object()) for p in writer.pages for r in (p.get("/Annots") or [])}
        af = writer._root_object["/AcroForm"]
        from pypdf.generic import ArrayObject, NameObject
        af[NameObject("/Fields")] = ArrayObject([f for f in af.get("/Fields", []) if id(f.get_object()) in live])
    with open(out, "wb") as fh:
        writer.write(fh)


# ---------------------------------------------------------------- HWPX (hwpx-skill의 fill_hwpx.py)
def fill_hwpx(src, out, values, overwrite, filled, info):
    skill = None
    import os
    for c in [os.environ.get("HWPX_SKILL_DIR"), Path.home() / ".claude/skills/hwpx-skill"]:
        if c and (Path(c) / "scripts/fill_hwpx.py").exists():
            skill = Path(c); break
    if not skill:
        sys.exit("hwpx-skill을 찾지 못했습니다 (~/.claude/skills/hwpx-skill).")
    script = skill / "scripts/fill_hwpx.py"
    run = lambda *a: subprocess.run([sys.executable, str(script), *a], cwd=skill,
                                    capture_output=True, text=True, encoding="utf-8")
    r = run("analyze", str(Path(src).resolve()))
    try:
        targets = json.loads(r.stdout)
    except json.JSONDecodeError:
        sys.exit("HWPX 분석 실패:\n" + r.stdout[-1500:] + r.stderr[-1500:])
    keys = set()
    def walk(o):
        if isinstance(o, dict):
            for k in ("key", "label"):
                if isinstance(o.get(k), str): keys.add(o[k])
            for v in o.values(): walk(v)
        elif isinstance(o, list):
            for v in o: walk(v)
    walk(targets)
    vals = {k: values[norm(k)] for k in keys if norm(k) in values}
    # 자리표시자 {{...}}도 replace로 처리
    with tempfile.TemporaryDirectory() as td:
        cur = Path(src).resolve()
        if vals:
            vp = Path(td) / "values.json"
            vp.write_text(json.dumps(vals, ensure_ascii=False), encoding="utf-8")
            nxt = Path(td) / "step1.hwpx"
            r = run("fill", str(cur), str(nxt), "--values", str(vp))
            if not nxt.exists():
                sys.exit("HWPX 채우기 실패:\n" + r.stdout[-1500:] + r.stderr[-1500:])
            cur = nxt; filled += list(vals)
        shutil.copyfile(cur, out)
    # 자리표시자 {{이름}} 교체 (문서에 실제로 있는 것만)
    import zipfile
    with zipfile.ZipFile(out) as z:
        xml = "".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist()
                      if n.startswith("Contents/") and n.endswith(".xml"))
    mp = {m.group(0): values[norm(m.group(1))] for m in PH.finditer(xml) if norm(m.group(1)) in values}
    if mp:
        with tempfile.TemporaryDirectory() as td:
            mpath = Path(td) / "map.json"; tmp = Path(td) / "out.hwpx"
            mpath.write_text(json.dumps(mp, ensure_ascii=False), encoding="utf-8")
            r = run("replace", str(Path(out).resolve()), str(tmp), "--map", str(mpath), "--allow-unmatched")
            if tmp.exists():
                shutil.copyfile(tmp, out); filled += [PH.match(k).group(1) for k in mp]
            else:
                print("경고: 자리표시자 교체 실패\n" + r.stdout[-800:] + r.stderr[-800:], file=sys.stderr)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("form")
    ap.add_argument("--info", default=str(HERE / "profile.json"))
    ap.add_argument("--out")
    ap.add_argument("--set", action="append", default=[], help="키=값 (정보 파일보다 우선)")
    ap.add_argument("--overwrite", action="store_true")
    a = ap.parse_args()

    src = Path(a.form)
    ext = src.suffix.lower().lstrip(".")
    if ext not in ("docx", "xlsx", "pptx", "hwpx", "pdf"):
        sys.exit(f"지원하지 않는 양식 형식: .{ext} (docx, xlsx, pptx, hwpx, pdf). .hwp는 hwpx로 변환 후 사용하세요.")
    info = read_info(a.info)
    for kv in a.set:
        k, _, v = kv.partition("=")
        info[canonical(k)] = v
    info, values = build_values(info)
    out = Path(a.out) if a.out else src.with_name(f"{src.stem}_작성.{ext}")
    if out.resolve() == src.resolve():
        sys.exit("출력 파일이 원본과 같습니다. 원본은 덮어쓰지 않습니다.")

    filled = []
    if ext == "hwpx":
        fill_hwpx(src, out, values, a.overwrite, filled, info)
    else:
        {"docx": fill_docx, "xlsx": fill_xlsx, "pptx": fill_pptx, "pdf": fill_pdf}[ext](
            src, out, values, a.overwrite, filled)

    done = sorted({canonical(f) for f in filled})
    missing = [k for k in ("name", "student_id", "date") if k not in done]
    print(json.dumps({"output": str(out.resolve()), "filled": done, "not_found_in_form": missing},
                     ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
