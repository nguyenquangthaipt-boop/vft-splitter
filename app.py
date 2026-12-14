import io, os, re, shutil, subprocess, tempfile, threading, warnings, zipfile
from copy import copy
import openpyxl
import fitz                                   # PyMuPDF
import streamlit as st
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.pagebreak import Break, RowBreak, ColBreak
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.page import PageMargins
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.styles import Border, PatternFill
from openpyxl.styles.cell_style import StyleArray
from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
from openpyxl.drawing.xdr import XDRPositiveSize2D

warnings.filterwarnings("ignore")

SEP            = ""             # text between document no. and the letter (" " gives "...016 A")
KEEP_TOGETHER  = (0, 3, 6, 10)  # rows moved to the next page with Total+stamp if the stamp does not fit
STAMP_CM       = 7.0            # width of the whole stamp picture on A4 paper, cm
STAMP_RIGHT_MM = 8.0            # gap between the stamp's right edge and the table's right edge, mm

DEFAULT = dict(upto=None, total_label="Total", footer=True, port=None)
CFG = {
    "INV": dict(upto=["ORIGIN CRITERION", "Amount"], total_label="Total", footer=True, port=None),
    "PKL": dict(upto=["Gross Weight"],               total_label="Total", footer=True, port=None),
}
def cfg(name): return {**DEFAULT, **CFG.get(name[:3].upper(), {})}

ORD  = re.compile(r"^\s*\d+\s*(st|nd|rd|th)\s*$", re.I)
HDR  = re.compile(r"^\s*(pallet\s*)?no\.?\s*$", re.I)
STOT = re.compile(r"^\s*s\.?\s*total\b", re.I)
GTOT = re.compile(r"^\s*total\b", re.I)
CONT = re.compile(r"[A-Za-z]{4}\d{6,7}\s*/\s*\S+")

# ======================= processing code =======================
def sval(ws, r, c):
    v = ws.cell(r, c).value
    return v if isinstance(v, str) else None

def last_nonempty_row(ws):
    for r in range(ws.max_row, 0, -1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if v is not None and str(v).strip() != "":
                return r
    return 0

def doc_name(filename, sheetnames):
    base = os.path.splitext(os.path.basename(filename))[0]
    base = re.sub(r"\s\(\d+\)$", "", base)
    prefixes = {n.upper() for n in sheetnames} | {n[:3].upper() for n in sheetnames}
    tokens = base.split()
    while tokens and tokens[0].upper() in prefixes:
        tokens.pop(0)
    base = " ".join(tokens) or base
    return re.sub(r'[\\/:*?"<>|]', "_", base).strip()

def find_label(ws, hdr):
    return next(((r, c) for r in range(1, hdr) for c in range(1, ws.max_column + 1)
                 if sval(ws, r, c) and re.match(r"^\s*CONT\s*/\s*SEAL", sval(ws, r, c), re.I)), None)

def cont_slots(ws, hdr):
    maxc = ws.max_column
    label = find_label(ws, hdr)
    if not label:
        return []
    r0, c0 = label
    slots = []
    for r in range(r0, min(r0 + 8, hdr)):
        for c in range(c0 + 1, c0 + 3):
            v = sval(ws, r, c)
            if v and ORD.match(v):
                slots.append(dict(r=r, ordc=c, textc=c + 1,
                                  text=str(ws.cell(r, c + 1).value or "").strip()))
                break
    if slots:
        return slots
    col = next((c for c in range(c0 + 1, maxc + 1)
                if CONT.search(str(ws.cell(r0, c).value or ""))), None)
    if col is None:
        return []
    r = r0
    while r < hdr and CONT.search(str(ws.cell(r, col).value or "")):
        slots.append(dict(r=r, ordc=None, textc=col, text=str(ws.cell(r, col).value).strip()))
        r += 1
    return slots

def header_shift(ws, hdr, slots):
    """How far the right-hand header block (COUNTRY OF ORIGIN ...) moves up, and which rows disappear."""
    out = dict(shift=0, c0=1, nr=0, hdr_del=[])
    label = find_label(ws, hdr)
    if not slots or not label:
        return out
    c0 = label[1]
    out["c0"] = c0
    maxc = ws.max_column

    def filled(r, c1, c2):
        return any(str(ws.cell(r, c).value or "").strip() for c in range(c1, c2 + 1))

    s0r, lastr = slots[0]["r"], slots[-1]["r"]
    nr = next((r for r in range(lastr + 1, hdr) if filled(r, c0, maxc)), None)
    if nr is None or nr - (s0r + 1) <= 0:
        return out
    shift = nr - (s0r + 1)
    after = set()
    for r in range(1, hdr):
        if filled(r, 1, c0 - 1):
            after.add(r)
        if filled(r, c0, maxc):
            after.add(r if r <= lastr else r - shift)
    last_content = max(after)
    dele = [r for r in range(last_content + 1, hdr)
            if not filled(r, 1, c0 - 1) and (not filled(r, c0, maxc) or r >= nr)][:shift]
    out.update(shift=shift, nr=nr, hdr_del=dele)
    return out

def analyze(ws, name):
def is_num(v):
    if isinstance(v, bool):
        return False
    if isinstance(v, (int, float)):
        return True
    return isinstance(v, str) and v.strip().isdigit()

def analyze(ws, name):
    hdr = next((r for r in range(1, ws.max_row + 1)
                if sval(ws, r, 1) and HDR.match(sval(ws, r, 1))), None)
    if hdr is None:
        return None, "no table header row ('No' / 'Pallet No.' in column A)"
    last = last_nonempty_row(ws)

    ends = [r for r in range(hdr + 1, last + 1)
            if sval(ws, r, 1) and STOT.match(sval(ws, r, 1))]
    if not ends:
        return None, "no container sections found (no 'S.Total' row)"
    sections, prev = [], hdr
    for e in ends:
        p = prev + 1
        while p < e and not is_num(ws.cell(p, 1).value):
            p += 1
        start = p - 1                      # label row, or the row above the first item if there is no label row
        cont = ""
        if start > prev:
            cands = [str(ws.cell(start, c).value).strip() for c in range(2, 8)
                     if ws.cell(start, c).value not in (None, "")]
            cont = next((x for x in cands if CONT.search(x)), "")
        sections.append(dict(start=start, end=e, cont=cont))
        prev = e

    gt = next((e for e in range(sections[-1]["end"] + 1, last + 1)
               if sval(ws, e, 1) and GTOT.match(sval(ws, e, 1))), None)
    ref = gt or sections[-1]["end"]
    footer = list(range(ref + 1, last + 1)) if cfg(name)["footer"] else []

    lastcol = ws.max_column
    targets = cfg(name)["upto"] or []
    if isinstance(targets, str): targets = [targets]
    for t in targets:
        hit = next((c for c in range(1, ws.max_column + 1)
                    if sval(ws, hdr, c) and t.lower() in " ".join(sval(ws, hdr, c).split()).lower()), None)
        if hit:
            lastcol = hit
            break
    slots = cont_slots(ws, hdr)
    for k, s in enumerate(sections):
        s["sec_cont"] = s["cont"]
        if k < len(slots):
            s["cont"] = slots[k]["text"]
    gap = header_shift(ws, hdr, slots)
    return dict(hdr=hdr, sections=sections, footer=footer, lastcol=lastcol, ref=ref, slots=slots,
                shift=gap["shift"], c0=gap["c0"], nr=gap["nr"], hdr_del=gap["hdr_del"]), None

def keep_rows(info, k):
    s = info["sections"][k]
    hd = set(info["hdr_del"])
    return ([r for r in range(1, info["hdr"] + 1) if r not in hd]
            + list(range(s["start"] + 1, s["end"] + 1))
            + info["footer"])

def edit_header(ws, info, k):
    notes, letter, maxc = [], chr(65 + k), ws.max_column
    hdr = info["hdr"]
    done = False
    for r in range(1, hdr):
        for c in range(1, maxc + 1):
            v = sval(ws, r, c)
            if v and re.match(r"^\s*NO\s*:\s*$", v, re.I):
                c2 = next((x for x in range(c + 1, maxc + 1)
                           if ws.cell(r, x).value not in (None, "")), None)
                if c2:
                    ws.cell(r, c2).value = f"{str(ws.cell(r, c2).value).strip()}{letter}"
                    done = True
                break
        if done: break
    if not done: notes.append("document NO: cell not found")

    slots = info["slots"]
    if not slots:
        notes.append("no container lines found next to CONT/SEAL NO")
        return notes
    for s in slots:
        for cc in (s["ordc"], s["textc"]):
            if cc:
                ws.cell(s["r"], cc).value = None
    s0 = slots[0]
    ws.cell(s0["r"], s0["ordc"] or s0["textc"]).value = info["sections"][k]["cont"]
    if k >= len(slots):
        notes.append(f"header has only {len(slots)} container line(s); used the section row text")

    sh, c0, nr = info["shift"], info["c0"], info["nr"]      # close the gap under CONT/SEAL NO
    if sh:
        for r in range(nr, hdr):
            for col in range(c0, maxc + 1):
                src, dst = ws.cell(r, col), ws.cell(r - sh, col)
                dst.value = src.value
                dst._style = copy(src._style)
                src.value = None
                src._style = StyleArray()
    return notes

def set_port(ws, hdr, port):
    for r in range(1, hdr):
        for c in range(1, ws.max_column + 1):
            v = sval(ws, r, c)
            if v and re.match(r"^\s*PORT OF DESTINATION", v, re.I):
                ws.cell(r, c).value = f"PORT OF DESTINATION: {port}"
                return True
    return False

def col_px(ws, n):
    widths = {}
    for d in ws.column_dimensions.values():
        if d.min and d.max and d.width:
            for c in range(d.min, min(d.max, n) + 1):
                widths[c] = d.width
    default = ws.sheet_format.defaultColWidth or 8.43
    return [int(widths.get(c, default) * 7 + 5) for c in range(1, n + 1)]

def table_width_in(ws, lastcol):
    return sum(col_px(ws, lastcol)) / 96

def img_bottom_row(ws, im):
    a = im.anchor
    if getattr(a, "to", None) is not None:
        return a.to.row + 1
    fr, ext = a._from, getattr(a, "ext", None)
    h_pt = ((ext.cy if ext is not None else im.height * 9525) + fr.rowOff) / 12700
    r = fr.row + 1
    default_h = ws.sheet_format.defaultRowHeight or 15
    while h_pt > 0 and r < 5000:
        h_pt -= ws.row_dimensions[r].height or default_h
        r += 1
    return r

def build(SRC, name, k, info, out, K=0, stamp=False):
    c = cfg(name)
    wb = openpyxl.load_workbook(SRC, data_only=True)
    for o in wb.sheetnames:
        if o != name:
            del wb[o]
    ws = wb[name]
    maxr = ws.max_row
    sec = info["sections"][k]
    keep = keep_rows(info, k)
    keepset = set(keep)
    new_row = {old: i + 1 for i, old in enumerate(keep)}
    new_total = new_row[sec["end"]]
    new_hdr = new_row[info["hdr"]]
    delta = info["ref"] - new_total

    last_end = info["sections"][-1]["end"]
    pics = [im for im in ws._images
            if getattr(im.anchor, "_from", None) is not None and im.anchor._from.row + 1 > last_end]
    ws._images = [im for im in ws._images if not any(im is p for p in pics)]

    ws.conditional_formatting = ConditionalFormattingList()

    merges = [(m.min_row, m.max_row, m.min_col, m.max_col) for m in ws.merged_cells.ranges]
    dims = {r: (ws.row_dimensions[r].height, ws.row_dimensions[r].hidden) for r in range(1, maxr + 1)}
    for m in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(m))

    notes = edit_header(ws, info, k)
    if c["port"] and not set_port(ws, info["hdr"], c["port"]):
        notes.append("PORT OF DESTINATION cell not found")
    if c["total_label"]:
        ws.cell(sec["end"], 1).value = c["total_label"]

    dele = [r for r in range(1, maxr + 1) if r not in keepset]
    blocks, s = [], None
    for r in dele:
        if s is None: s, prev = r, r
        elif r == prev + 1: prev = r
        else: blocks.append((s, prev - s + 1)); s, prev = r, r
    if s is not None: blocks.append((s, prev - s + 1))
    for start, cnt in reversed(blocks):
        ws.delete_rows(start, cnt)

    lastcol = info["lastcol"]
    if ws.max_column > lastcol:
        ws.delete_cols(lastcol + 1, ws.max_column - lastcol)

    for r in range(1, maxr + 1):
        ws.row_dimensions[r].height = None
        ws.row_dimensions[r].hidden = False
    for old, new in new_row.items():
        ws.row_dimensions[new].height, ws.row_dimensions[new].hidden = dims[old]

    for r1, r2, c1, c2 in merges:
        if c1 > lastcol:
            continue
        if info["shift"] and c1 >= info["c0"] and r1 >= info["nr"] and r2 < info["hdr"]:
            r1 -= info["shift"]; r2 -= info["shift"]          # merged cells move up with the block
        if not all(r in keepset for r in range(r1, r2 + 1)):
            continue
        c2 = min(c2, lastcol)
        if (r1, c1) != (r2, c2):
            ws.merge_cells(start_row=new_row[r1], end_row=new_row[r2], start_column=c1, end_column=c2)

    for col in range(1, lastcol + 1):
        ws.cell(new_total, col).fill = PatternFill(fill_type=None)
    for r in range(new_total + 1, max(ws.max_row, len(keep)) + 1):
        for col in range(1, lastcol + 1):
            cell = ws.cell(r, col)
            cell.border = Border()
            cell.fill = PatternFill(fill_type=None)

    bottom = len(keep)
    if stamp and pics:
        s_fit = min(1.0, 7.47 / table_width_in(ws, lastcol))
        max_px = max(im.width for im in pics)
        nmax = max(lastcol, max(im.anchor._from.col for im in pics) + 1)
        cum = [0]
        for w in col_px(ws, nmax):
            cum.append(cum[-1] + w * 9525)
        table_emu = cum[lastcol]
        target_right = table_emu - int(STAMP_RIGHT_MM / 25.4 * 914400 / s_fit)

        items = []
        for im in pics:
            w_in = (STAMP_CM / 2.54) * (im.width / max_px) / s_fit
            cx = int(w_in * 914400)
            cy = int(cx * im.height / im.width)
            fr = im.anchor._from
            items.append((im, cx, cy, fr, cum[fr.col] + fr.colOff))
        shift = target_right - max(x + cx for _, cx, _, _, x in items)

        for im, cx, cy, fr, x in items:
            nx = max(0, x + shift)
            col = 0
            while col + 1 < len(cum) - 1 and cum[col + 1] <= nx:
                col += 1
            im.anchor = OneCellAnchor(
                _from=AnchorMarker(col=col, colOff=int(nx - cum[col]),
                                   row=max(0, fr.row - delta), rowOff=fr.rowOff),
                ext=XDRPositiveSize2D(cx, cy))
            ws._images.append(im)
            bottom = max(bottom, img_bottom_row(ws, im))

    ws.row_breaks, ws.col_breaks = RowBreak(), ColBreak()
    try:
        ws.print_area = f"A1:{L(lastcol)}{bottom}"
        ws.print_title_rows = f"{new_hdr}:{new_hdr}"
    except Exception:
        pass
    ws.page_setup.paperSize = 9
    ws.page_setup.orientation = "portrait"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.4, bottom=0.5, header=0.2, footer=0.2)
    ws.print_options.horizontalCentered = True
    ws.print_options.gridLines = False
    if K and new_total - K - 1 > new_hdr + 1:
        ws.row_breaks.append(Break(id=new_total - K - 1))

    for n in list(wb.defined_names):
        del wb.defined_names[n]
    ws.title = f"{name[:3]}{chr(65 + k)}"
    wb.save(out)
    return notes, len(pics)

@st.cache_resource
def pdf_lock():
    return threading.Lock()                   # one shared lock: only one PDF conversion at a time

def to_pdf(xlsx):
    exe = shutil.which("soffice") or shutil.which("libreoffice") or "soffice"
    with pdf_lock():
        subprocess.run([exe, "-env:UserInstallation=file:///tmp/lo_profile", "--headless",
                        "--convert-to", "pdf", "--outdir", os.path.dirname(os.path.abspath(xlsx)), xlsx],
                       check=True, capture_output=True, timeout=300)
    return os.path.splitext(xlsx)[0] + ".pdf"

def inspect(pdf, label):
    doc = fitz.open(pdf)
    total_page = None
    for p in doc:
        if p.search_for(label):
            total_page = p.number
    pages_with, xrefs, cut = set(), {}, False
    for p in doc:
        H = p.rect.height
        for im in p.get_image_info(xrefs=True):
            r = fitz.Rect(im["bbox"])
            if p.number == 0 and r.y0 < 100:
                continue
            pages_with.add(p.number)
            xrefs.setdefault(im.get("xref", 0), set()).add(p.number)
            if r.y1 > H - 34 or r.y0 < 26:
                cut = True
    n = len(doc); doc.close()
    cut = cut or any(len(v) > 1 for v in xrefs.values())
    nostamp = not pages_with
    ok = (not nostamp) and (not cut) and (total_page is None or pages_with == {total_page})
    return dict(pages=n, ok=ok, nostamp=nostamp, cut=cut)

# ======================= plan and run =======================
def find_col(ws, hdr, test):
    for c in range(1, ws.max_column + 1):
        v = sval(ws, hdr, c)
        if v and test(" ".join(v.split()).lower()):
            return c
    return None

def is_qty(t):
    return (t.startswith("q.ty") or t.startswith("quantity")) and not any(x in t for x in ("kg", "carton", "pallet"))
def is_amount(t): return t.startswith("amount")
def is_net(t):    return t.startswith("net weight")
def is_gross(t):  return t.startswith("gross weight")

TOTALS = {
    "INV": [("Total q'ty (pcs)", is_qty, "{:,.0f}"), ("Total amount (USD)", is_amount, "{:,.2f}")],
    "PKL": [("Total net weight (kg)", is_net, "{:,.2f}"), ("Total gross weight (kg)", is_gross, "{:,.2f}")],
}

def make_plan(path, filename):
    wb0 = openpyxl.load_workbook(path, data_only=True)
    base = doc_name(filename, wb0.sheetnames)
    infos, skipped = {}, []
    for name in wb0.sheetnames:
        info, why = analyze(wb0[name], name)
        if info is None:
            skipped.append(f"{name}: {why}")
        else:
            infos[name] = info
    rows, warnings_ = [], []
    counts = {n: len(i["sections"]) for n, i in infos.items()}
    if len(set(counts.values())) > 1:
        warnings_.append(f"Sheets have different numbers of containers: {counts}")
    for name, info in infos.items():
        ws = wb0[name]
        defs = TOTALS.get(name[:3].upper(), [])
        cols = [find_col(ws, info["hdr"], d[1]) for d in defs]
        for k, s in enumerate(info["sections"]):
            row = {"Sheet": name,
                   "Output file": f"{name[:3]} {base}{SEP}{chr(65 + k)}",
                   "Container (cont/seal)": s["cont"]}
            warn = []
            if s["sec_cont"] and s["sec_cont"] != s["cont"]:
                warn.append(f"section row says {s['sec_cont']}")
            for (label, _, fmt), col in zip(defs, cols):
                if col is None:
                    row[label] = "column not found"
                    continue
                tot = 0.0
                for r in range(s["start"] + 1, s["end"]):
                    v = ws.cell(r, col).value
                    if isinstance(v, (int, float)):
                        tot += v
                row[label] = fmt.format(tot)
                sub = ws.cell(s["end"], col).value
                if isinstance(sub, (int, float)) and abs(sub - tot) > 0.01:
                    warn.append(f"{label}: items {fmt.format(tot)} but S.Total row {fmt.format(sub)}")
            row["Warning"] = "; ".join(warn)
            rows.append(row)
    return base, infos, skipped, rows, warnings_

def run_all(path, base, infos, make_xlsx, make_pdf, progress):
    work = tempfile.mkdtemp()
    tmpdir, outdir = os.path.join(work, "tmp"), os.path.join(work, "out")
    os.makedirs(tmpdir); os.makedirs(outdir)
    jobs = [(n, k) for n, i in infos.items() for k in range(len(i["sections"]))]
    files_out, messages = [], []
    for idx, (name, k) in enumerate(jobs):
        info = infos[name]
        fbase = f"{name[:3]} {base}{SEP}{chr(65 + k)}"
        progress.progress(idx / len(jobs), text=f"Creating {fbase} ({idx + 1}/{len(jobs)})")
        notes = []
        if make_xlsx:
            notes, _ = build(path, name, k, info, os.path.join(outdir, fbase + ".xlsx"), 0, False)
            files_out.append(fbase + ".xlsx")
        if make_pdf:
            label = cfg(name)["total_label"] or "S.Total"
            tmp_x = os.path.join(tmpdir, fbase + ".xlsx")
            res, K_used = None, 0
            for K in KEEP_TOGETHER:
                n2, _ = build(path, name, k, info, tmp_x, K, True)
                K_used = K
                res = inspect(to_pdf(tmp_x), label)
                if res["ok"] or res["nostamp"]:
                    break
            if not make_xlsx:
                notes = n2
            shutil.move(os.path.join(tmpdir, fbase + ".pdf"), os.path.join(outdir, fbase + ".pdf"))
            files_out.append(fbase + ".pdf")
            if K_used:
                messages.append(f"{fbase}.pdf: last {K_used} item rows moved with Total and stamp to the next page")
            if res["nostamp"]:
                messages.append(f"{fbase}.pdf: no stamp picture found below the table")
            elif not res["ok"]:
                messages.append(f"{fbase}.pdf: stamp may still touch a page edge, please check")
        for n in notes:
            messages.append(f"{fbase}: {n}")
    progress.progress(1.0, text="Zipping the files")
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for f in files_out:
            z.write(os.path.join(outdir, f), arcname=f)
    shutil.rmtree(work, ignore_errors=True)
    return buf.getvalue(), messages, len(files_out)

# ======================= interface =======================
st.set_page_config(page_title="Invoice / packing list splitter", layout="wide")
st.title("Invoice / packing list splitter")
st.caption("One Excel file and one PDF (with stamp) per sheet and container.")

def reset():
    for k in ("plan", "zip", "msgs", "nfiles", "path", "filename"):
        st.session_state.pop(k, None)

up = st.file_uploader("1. Choose the workbook (.xlsx)", type=["xlsx"])
if up is None:
    reset()
    st.stop()

key = (up.name, up.size)
if st.session_state.get("key") != key:
    reset()
    st.session_state["key"] = key
    d = tempfile.mkdtemp()
    p = os.path.join(d, "source.xlsx")
    with open(p, "wb") as f:
        f.write(up.getbuffer())
    st.session_state["path"] = p
    st.session_state["filename"] = up.name

c1, c2 = st.columns(2)
make_xlsx = c1.checkbox("Excel files (no stamp)", value=True)
make_pdf  = c2.checkbox("PDF files (with stamp)", value=True)

if st.button("2. Run dry", type="secondary"):
    st.session_state.pop("zip", None)
    with st.spinner("Reading the workbook..."):
        try:
            st.session_state["plan"] = make_plan(st.session_state["path"], st.session_state["filename"])
        except Exception as e:
            st.session_state.pop("plan", None)
            st.error(f"Could not read the workbook: {e}")

plan = st.session_state.get("plan")
if plan:
    base, infos, skipped, rows, warns = plan
    st.subheader("Dry run: files that will be created")
    st.write(f"Document name used in file names: `{base}`")
    for sheet in dict.fromkeys(r["Sheet"] for r in rows):
        st.markdown(f"**{sheet}**")
        part = [r for r in rows if r["Sheet"] == sheet]
        st.dataframe(part, use_container_width=True, hide_index=True)
    for s in skipped:
        st.info(f"Skipped sheet: {s}")
    for w in warns:
        st.warning(w)
    if any(r["Warning"] for r in rows):
        st.warning("Please read the Warning column. The header order is used for cont/seal numbers.")
    if not rows:
        st.error("Nothing to create.")
    else:
        st.write(f"{len(rows)} file set(s). Each set has: "
                 + ", ".join(t for t, on in (("1 xlsx", make_xlsx), ("1 pdf", make_pdf)) if on) + ".")
        if st.button("3. OK, create files", type="primary", disabled=not (make_xlsx or make_pdf)):
            bar = st.progress(0.0, text="Starting")
            try:
                z, msgs, n = run_all(st.session_state["path"], base, infos, make_xlsx, make_pdf, bar)
                st.session_state["zip"], st.session_state["msgs"], st.session_state["nfiles"] = z, msgs, n
                bar.progress(1.0, text="Done")
            except Exception as e:
                st.error(f"Failed: {e}")

if st.session_state.get("zip"):
    st.success(f"{st.session_state['nfiles']} files created.")
    for m in st.session_state.get("msgs", []):
        st.warning(m)
    st.download_button("4. Download results (zip)", data=st.session_state["zip"],
                       file_name="output_sheets.zip", mime="application/zip", type="primary")
