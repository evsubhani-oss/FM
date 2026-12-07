"""Core logic for the penalty entry app.

The log (entries.json + images folder) is the single source of truth.
The Excel workbook is always *generated* from the log, so serial numbers,
picture numbers, totals and the Pics sheets can never drift apart.
"""
from __future__ import annotations

import copy
import hashlib
import io
import json
import re
import shutil
import uuid
from datetime import date, datetime
from pathlib import Path

import openpyxl
from openpyxl.drawing.image import Image as XLImage
from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, OneCellAnchor
from openpyxl.drawing.xdr import XDRPositiveSize2D
from openpyxl.styles.cell_style import StyleArray
from openpyxl.utils.units import pixels_to_EMU
from PIL import Image

DATA_ROOT = Path(__file__).parent / "data"
FIRST_DATA_ROW = 4           # row of "Sr. # 1" in every category sheet
PIC_BLOCK_ROWS = 10          # each pair of pictures takes 10 rows
PIC_MAX_W_IN = 3.00          # picture box (from the note in K2)
PIC_MAX_H_IN = 2.20          # a little taller than 1.75" so portrait screenshots stay readable
MAX_STORED_PX = 1200         # downscale big screenshots to keep the workbook small
HISTORY_KEEP = 60


# ----------------------------------------------------------------- storage
class Store:
    """One folder per month: data/2026-11/{entries.json, images/, template.xlsx, history/}"""

    def __init__(self, month: str):
        self.month = month
        self.dir = DATA_ROOT / month
        self.img_dir = self.dir / "images"
        self.hist_dir = self.dir / "history"
        for d in (self.dir, self.img_dir, self.hist_dir):
            d.mkdir(parents=True, exist_ok=True)
        self.entries_path = self.dir / "entries.json"
        self.settings_path = self.dir / "settings.json"
        self.template_path = self.dir / "template.xlsx"

    # entries -------------------------------------------------------------
    def load(self) -> list[dict]:
        if self.entries_path.exists():
            return json.loads(self.entries_path.read_text(encoding="utf-8"))
        return []

    def save(self, entries: list[dict], note: str = "") -> None:
        if self.entries_path.exists():  # snapshot before every change -> undo
            ts = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
            shutil.copy(self.entries_path, self.hist_dir / f"{ts}__{_slug(note)}.json")
            snaps = sorted(self.hist_dir.glob("*.json"))
            for old in snaps[:-HISTORY_KEEP]:
                old.unlink()
        self.entries_path.write_text(json.dumps(entries, indent=1, ensure_ascii=False), encoding="utf-8")

    def history(self) -> list[Path]:
        return sorted(self.hist_dir.glob("*.json"), reverse=True)

    def undo(self) -> str | None:
        snaps = self.history()
        if not snaps:
            return None
        last = snaps[0]
        shutil.copy(last, self.entries_path)
        last.unlink()
        return last.stem.split("__", 1)[-1].replace("-", " ")

    # settings ------------------------------------------------------------
    def settings(self) -> dict:
        if self.settings_path.exists():
            return json.loads(self.settings_path.read_text(encoding="utf-8"))
        return {}

    def save_settings(self, s: dict) -> None:
        self.settings_path.write_text(json.dumps(s, indent=1), encoding="utf-8")

    # images --------------------------------------------------------------
    def add_image(self, pil: Image.Image) -> tuple[str, str]:
        """Save a screenshot, return (file name, content hash)."""
        pil = _normalise(pil)
        buf = io.BytesIO()
        pil.save(buf, "PNG", optimize=True)
        raw = buf.getvalue()
        h = image_hash(pil)
        name = f"{uuid.uuid4().hex[:12]}.png"
        (self.img_dir / name).write_bytes(raw)
        return name, h

    def image_path(self, name: str) -> Path:
        return self.img_dir / name


def _slug(s: str) -> str:
    return re.sub(r"[^A-Za-z0-9]+", "-", s)[:40].strip("-") or "change"


def _normalise(pil: Image.Image) -> Image.Image:
    if pil.mode not in ("RGB", "RGBA"):
        pil = pil.convert("RGB")
    if max(pil.size) > MAX_STORED_PX:
        pil = pil.copy()
        pil.thumbnail((MAX_STORED_PX, MAX_STORED_PX))
    return pil


def image_hash(pil: Image.Image) -> str:
    """Hash of a small grey version, so the same screenshot saved twice is caught."""
    small = pil.convert("L").resize((32, 32))
    return hashlib.md5(small.tobytes()).hexdigest()


# ------------------------------------------------------------- categories
def category_pairs(wb) -> dict[str, str]:
    """{category sheet: pics sheet} found in the template."""
    lower = {ws.title.lower(): ws.title for ws in wb.worksheets}
    pairs = {}
    for ws in wb.worksheets:
        t = ws.title
        if t.lower().endswith(" pics"):
            continue
        p = lower.get(f"{t.lower()} pics")
        if p and _total_row(ws):
            pairs[t] = p
    return pairs


def _total_row(ws) -> int | None:
    for r in range(FIRST_DATA_ROW, ws.max_row + 1):
        v = ws.cell(r, 2).value
        if isinstance(v, str) and v.strip().upper().startswith("TOTAL"):
            return r
    return None


def pic_slot(n: int) -> tuple[int, int, int, int]:
    """Picture n (1-based) -> (anchor row0, anchor col0, label row1, label col1)."""
    block, side = divmod(n - 1, 2)
    row0 = 1 + block * PIC_BLOCK_ROWS
    col0 = 0 if side == 0 else 5
    return row0, col0, row0 + PIC_BLOCK_ROWS, 3 if side == 0 else 8


# ------------------------------------------------------------- catalogue
def build_catalogue(wb_path: Path, entries: list[dict]) -> dict[str, dict[str, float]]:
    """{category: {problem statement: usual fine KM}} learned from the template and the log."""
    cat: dict[str, dict[str, float]] = {}
    if wb_path.exists():
        wb = openpyxl.load_workbook(wb_path)
        for sheet in category_pairs(wb):
            ws = wb[sheet]
            tr = _total_row(ws)
            for r in range(FIRST_DATA_ROW, tr):
                prob, fine = ws.cell(r, 4).value, ws.cell(r, 7).value
                if isinstance(prob, str) and prob.strip():
                    cat.setdefault(sheet, {})[_clean(prob)] = fine
    for e in entries:
        if e.get("problem"):
            cat.setdefault(e["category"], {})[_clean(e["problem"])] = e.get("fine_km")
    return cat


def _clean(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip()


# --------------------------------------------------------------- import
def import_workbook(store: Store, xlsx_bytes: bytes) -> tuple[list[dict], list[str]]:
    """Read rows + screenshots already in a workbook into log entries."""
    wb = openpyxl.load_workbook(io.BytesIO(xlsx_bytes))
    warnings: list[str] = []
    out: list[dict] = []
    for sheet, pics in category_pairs(wb).items():
        ws, ps = wb[sheet], wb[pics]
        # map picture label -> image bytes
        by_label: dict[str, bytes] = {}
        for im in ps._images:
            fr = im.anchor._from
            block = round((fr.row - 1) / PIC_BLOCK_ROWS)
            side = 0 if fr.col < 5 else 1
            n = block * 2 + side + 1
            _, _, lr, lc = pic_slot(n)
            label = ps.cell(lr, lc).value
            key = str(label if label is not None else n).strip()
            by_label[key] = im._data()
        used = set()
        tr = _total_row(ws)
        for r in range(FIRST_DATA_ROW, tr):
            d, prob = ws.cell(r, 3).value, ws.cell(r, 4).value
            if d is None and not prob:
                continue
            refs = parse_refs(ws.cell(r, 5).value)
            imgs = []
            for ref in refs:
                if ref in by_label:
                    pil = Image.open(io.BytesIO(by_label[ref]))
                    name, h = store.add_image(pil)
                    imgs.append({"file": name, "hash": h})
                    used.add(ref)
                else:
                    warnings.append(f"{sheet} row {r}: picture {ref} not found in '{pics}'")
            out.append({
                "id": uuid.uuid4().hex[:10],
                "category": sheet,
                "date": d.date().isoformat() if isinstance(d, datetime) else (d.isoformat() if isinstance(d, date) else None),
                "problem": _clean(prob) if isinstance(prob, str) else "",
                "incidents": _num(ws.cell(r, 6).value),
                "fine_km": _num(ws.cell(r, 7).value),
                "remarks": ws.cell(r, 9).value or "",
                "images": imgs,
                "created": datetime.now().isoformat(timespec="seconds"),
            })
        for lab in by_label:
            if lab not in used:
                warnings.append(f"'{pics}': picture {lab} is not referenced by any row (not imported)")
    return out, warnings


def parse_refs(v) -> list[str]:
    if v is None or v == "":
        return []
    if isinstance(v, (int, float)):
        return [str(int(v))]
    out = []
    for tok in re.split(r"[,&/\s]+", str(v)):
        tok = tok.strip()
        if not tok:
            continue
        m = re.fullmatch(r"(\d+)\s*-\s*(\d+)", tok)
        if m:
            out += [str(i) for i in range(int(m[1]), int(m[2]) + 1)]
        else:
            out.append(tok)
    return out


def _num(v):
    if v is None or v == "":
        return None
    try:
        f = float(v)
        return int(f) if f.is_integer() else f
    except (TypeError, ValueError):
        return None


# --------------------------------------------------------------- checks
def check_entries(entries: list[dict], month: str) -> list[tuple[str, str]]:
    """Return (entry id, problem) pairs for anything that looks wrong."""
    y, m = map(int, month.split("-"))
    issues = []
    seen: dict[str, str] = {}
    for e in entries:
        eid = e["id"]
        if not e.get("date"):
            issues.append((eid, "no date"))
        else:
            d = date.fromisoformat(e["date"])
            if (d.year, d.month) != (y, m):
                issues.append((eid, f"date {d:%d %b %Y} is outside {month}"))
        if not e.get("problem"):
            issues.append((eid, "no problem statement"))
        if not e.get("incidents"):
            issues.append((eid, "no. of incidents is empty"))
        if e.get("fine_km") in (None, ""):
            issues.append((eid, "fine (KM) is empty"))
        if not e.get("images"):
            issues.append((eid, "no screenshot attached"))
        elif e.get("incidents") and len(e["images"]) != e["incidents"] and e.get("source") != OBU_SOURCE:
            issues.append((eid, f"{len(e['images'])} screenshot(s) but {e['incidents']} incident(s) — fine if intended"))
        for im in e.get("images", []):
            if im["hash"] in seen and seen[im["hash"]] != eid:
                issues.append((eid, "same screenshot is also used in another entry"))
            seen.setdefault(im["hash"], eid)
    return issues


def sort_key(e: dict):
    return (e.get("date") or "9999", e.get("created") or "")


def format_refs(nums: list[int]):
    if not nums:
        return None
    if len(nums) == 1:
        return nums[0]
    return ",".join(str(n) for n in nums)


# ---------------------------------------------------------------- export
_REF = re.compile(r"(?:'([^']+)'|([A-Za-z0-9_.\-]+))!(\$?)([A-Z]{1,3})(\$?)(\d+)")


def _shift_refs(wb, sheet: str, old_total: int, delta: int) -> None:
    """Move every cross-sheet reference to rows >= old_total of `sheet` by delta."""
    if delta == 0:
        return

    def fix(m):
        name = m[1] or m[2]
        row = int(m[6])
        if name != sheet or row < old_total:
            return m[0]
        q = f"'{name}'" if m[1] else name
        return f"{q}!{m[3]}{m[4]}{m[5]}{row + delta}"

    for ws in wb.worksheets:
        if ws.title == sheet:
            continue
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("=") and "!" in c.value:
                    c.value = _REF.sub(fix, c.value)


def _row_snapshot(ws, r: int):
    return ws.row_dimensions[r].height, {c: (ws.cell(r, c).value, copy.copy(ws.cell(r, c)._style)) for c in range(1, 12)}


def _write_category(wb, sheet: str, rows: list[dict]) -> None:
    ws = wb[sheet]
    old_total = _total_row(ws)
    data_h, data_style = _row_snapshot(ws, FIRST_DATA_ROW)
    tot_h, tot_style = _row_snapshot(ws, old_total)
    tail = []  # footnote rows under the total
    for r in range(old_total + 1, ws.max_row + 1):
        snap = _row_snapshot(ws, r)
        if any(v for v, _ in snap[1].values()):
            tail.append((r - old_total, snap))
    # unmerge and wipe from the first data row down
    for mr in list(ws.merged_cells.ranges):
        if mr.min_row >= FIRST_DATA_ROW:
            ws.unmerge_cells(str(mr))
    for r in range(FIRST_DATA_ROW, ws.max_row + 1):
        for c in range(1, 12):
            cell = ws.cell(r, c)
            cell.value = None
            cell._style = StyleArray()
        ws.row_dimensions[r].height = None

    n = max(len(rows), 1)
    for i in range(n):
        r = FIRST_DATA_ROW + i
        for c, (_, st) in data_style.items():
            ws.cell(r, c)._style = copy.copy(st)
        ws.row_dimensions[r].height = data_h
        ws.cell(r, 2, i + 1)
        ws.cell(r, 8, f"=G{r}*F{r}*$K$3")
        if i < len(rows):
            e = rows[i]
            ws.cell(r, 3, date.fromisoformat(e["date"]) if e.get("date") else None)
            ws.cell(r, 4, e.get("problem") or None)
            ws.cell(r, 5, e["_refs"])
            ws.cell(r, 6, e.get("incidents"))
            ws.cell(r, 7, e.get("fine_km"))
            ws.cell(r, 9, e.get("remarks") or None)

    tr = FIRST_DATA_ROW + n
    last = tr - 1
    for c, (v, st) in tot_style.items():
        ws.cell(tr, c)._style = copy.copy(st)
    ws.row_dimensions[tr].height = tot_h
    ws.cell(tr, 2, "TOTAL:")
    for col in "FGH":
        ws[f"{col}{tr}"] = f"=SUM({col}{FIRST_DATA_ROW}:{col}{last})"
    ws.merge_cells(f"B{tr}:E{tr}")
    for off, (h, snap) in tail:
        r = tr + off
        ws.row_dimensions[r].height = h
        for c, (v, st) in snap.items():
            ws.cell(r, c)._style = copy.copy(st)
            ws.cell(r, c).value = v
    _shift_refs(wb, sheet, old_total, tr - old_total)


def _write_pics(ws, pics: list[Path]) -> None:
    ws._images = []
    # clear old number labels (keep the K2 size note and anything right of col J)
    for row in ws.iter_rows(min_row=2, max_col=9):
        for c in row:
            if c.value is not None:
                c.value = None
    for n, path in enumerate(pics, start=1):
        row0, col0, lr, lc = pic_slot(n)
        img = XLImage(str(path))
        with Image.open(path) as p:
            w, h = p.size
        scale = min(PIC_MAX_W_IN * 96 / w, PIC_MAX_H_IN * 96 / h)
        wpx, hpx = int(w * scale), int(h * scale)
        img.width, img.height = wpx, hpx
        marker = AnchorMarker(col=col0, colOff=pixels_to_EMU(6), row=row0, rowOff=pixels_to_EMU(4))
        img.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(pixels_to_EMU(wpx), pixels_to_EMU(hpx)))
        ws.add_image(img)
        lab = ws.cell(lr, lc, n)
        lab.alignment = openpyxl.styles.Alignment(horizontal="right")


def export_workbook(store: Store, entries: list[dict], month: str, rate: float | None) -> bytes:
    wb = openpyxl.load_workbook(store.template_path)
    pairs = category_pairs(wb)
    for sheet, pics_sheet in pairs.items():
        rows = sorted([e for e in entries if e["category"] == sheet], key=sort_key)
        pic_paths: list[Path] = []
        for e in rows:
            nums = []
            for im in e.get("images", []):
                pic_paths.append(store.image_path(im["file"]))
                nums.append(len(pic_paths))
            e["_refs"] = format_refs(nums)
        _write_category(wb, sheet, rows)
        _write_pics(wb[pics_sheet], pic_paths)
        for e in rows:
            e.pop("_refs", None)
    _write_summary(wb, month, rate)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _write_summary(wb, month: str, rate: float | None) -> None:
    if "Summary" not in wb.sheetnames:
        return
    ws = wb["Summary"]
    y, m = map(int, month.split("-"))
    import calendar
    last = calendar.monthrange(y, m)[1]
    full = date(y, m, 1).strftime("%B").upper()
    short = date(y, m, 1).strftime("%b").upper()
    for row in ws.iter_rows():
        for c in row:
            v = c.value
            if isinstance(v, str) and v.startswith("PENALTIES FOR THE MONTH OF"):
                c.value = re.sub(r"OF .*?\(01 TO \d+\)", f"OF {full} {y} (01 TO {last:02d})", v)
            elif isinstance(v, str) and v.startswith('="01 to'):
                c.value = re.sub(r'="01 to [^"]*@ "', f'="01 to {last:02d} {short} {y} @ "', v)
    if rate:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.strip().lower().startswith("adjusted rate"):
                    ws.cell(c.row, c.column + 1, rate)


def template_rate(path: Path) -> float | None:
    if not path.exists():
        return None
    ws = openpyxl.load_workbook(path)["Summary"]
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.strip().lower().startswith("adjusted rate"):
                v = ws.cell(c.row, c.column + 1).value
                return float(v) if isinstance(v, (int, float)) else None
    return None


# ------------------------------------------------- OBU anomalies (Missed Trips file)
OBU_PROBLEM = "Unable to Operate OBU"
OBU_SOURCE = "obu"


def _as_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str):
        t = v.strip()
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d %b %Y", "%d-%b-%Y", "%d %B %Y"):
            try:
                return datetime.strptime(t, fmt).date()
            except ValueError:
                pass
    return None


def _date_value_rows(table: list[list]) -> tuple[list[tuple[date, float]], int]:
    rows, missing = [], 0
    has_header = bool(table) and _as_date(table[0][0] if table[0] else None) is None
    for r in (table[1:] if has_header else table):
        if len(r) < 2:
            continue
        d = _as_date(r[0])
        if d is None:
            continue  # "Month total", blanks
        v = _num(r[1])
        if v is None:
            missing += 1
            continue
        rows.append((d, v))
    return rows, missing


def read_obu_summary(data: bytes, filename: str = "x.xlsx") -> tuple[list[tuple[date, float]], str, str]:
    """Daily rows: [(date, total anomalies)], header A, header B.

    Works with the full Missed Trips workbook (its "Daily Summary" sheet) or with any
    workbook / CSV that simply has Date in column A and the count in column B.
    """
    tables: list[tuple[str, list[list]]] = []
    if filename.lower().endswith(".csv"):
        import csv
        text = data.decode("utf-8-sig", errors="replace")
        tables.append(("csv", [row for row in csv.reader(io.StringIO(text))]))
    else:
        import warnings
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
        for ws in wb.worksheets:
            tables.append((ws.title, [list(r[:2]) for r in ws.iter_rows(values_only=True)]))

    def rank(t):
        name, tab = t
        b1 = str(tab[0][1] if tab and len(tab[0]) > 1 else "").lower()
        return (name != "Daily Summary", "anomal" not in b1)

    formulas_unsaved = False
    for name, tab in sorted(tables, key=rank):
        if not tab:
            continue
        rows, missing = _date_value_rows(tab)
        if rows:
            hdr = tab[0] + [None, None]
            a = str(hdr[0]) if hdr[0] not in (None, "") and _as_date(hdr[0]) is None else "Date"
            b = str(hdr[1]) if hdr[1] not in (None, "") and _num(hdr[1]) is None else "Total Anomalies"
            return rows, a, b
        if missing:
            formulas_unsaved = True
    if formulas_unsaved:
        raise ValueError("The numbers in column B aren't saved in this file (they're formulas Excel hasn't "
                         "calculated). Open it in Excel, press Save, and upload it again.")
    raise ValueError("Couldn't find dates in column A with numbers in column B.")


def _font(size: int, bold: bool):
    from PIL import ImageFont
    names = (["calibrib.ttf", "Carlito-Bold.ttf", "DejaVuSans-Bold.ttf"] if bold
             else ["calibri.ttf", "Carlito-Regular.ttf", "DejaVuSans.ttf"])
    for n in names:
        for base in ("", "C:/Windows/Fonts/", "/usr/share/fonts/truetype/crosextra/",
                     "/usr/share/fonts/truetype/dejavu/"):
            try:
                return ImageFont.truetype(base + n, size)
            except OSError:
                pass
    return ImageFont.load_default(size=size)


def render_obu_image(d: date, total, hdr_a: str = "Date", hdr_b: str = "Total Anomalies") -> Image.Image:
    """Same little two-cell table the macro pastes on each date sheet."""
    from PIL import ImageDraw
    s = 3                                  # draw large so it stays sharp when shrunk
    fb, fr = _font(16 * s, True), _font(16 * s, False)
    a2, b2 = d.isoformat(), (str(int(total)) if float(total).is_integer() else str(total))
    meas = ImageDraw.Draw(Image.new("RGB", (1, 1)))
    tw = lambda t, f: meas.textbbox((0, 0), t, font=f)[2]
    pad = 14 * s
    wa = max(tw(hdr_a, fb), tw(a2, fr)) + 2 * pad
    wb_ = max(tw(hdr_b, fb), tw(b2, fr)) + 2 * pad
    rh = 40 * s
    img = Image.new("RGB", (wa + wb_ + 1, 2 * rh + 1), "white")
    dr = ImageDraw.Draw(img)
    dr.rectangle([0, 0, wa + wb_, rh], fill=(243, 243, 243))
    grey = (200, 200, 200)
    for y in (0, rh, 2 * rh):
        dr.line([(0, y), (wa + wb_, y)], fill=grey, width=s)
    for x in (0, wa, wa + wb_):
        dr.line([(x, 0), (x, 2 * rh)], fill=grey, width=s)
    cy = lambda row: row * rh + rh // 2
    dr.text((pad // 2, cy(0)), hdr_a, font=fb, fill="black", anchor="lm")
    dr.text((wa + wb_ - pad // 2, cy(0)), hdr_b, font=fb, fill="black", anchor="rm")
    dr.text((pad // 2, cy(1)), a2, font=fr, fill="black", anchor="lm")
    dr.text((wa + wb_ - pad // 2, cy(1)), b2, font=fr, fill="black", anchor="rm")
    return img


def merge_obu(store: Store, entries: list[dict], rows: list[tuple[date, float]], month: str,
              category: str, problem: str, fine_km, hdr_a: str, hdr_b: str) -> dict:
    """Add one entry per day; re-importing updates the same days instead of duplicating."""
    y, m = map(int, month.split("-"))
    key = lambda e: (e["category"], _clean(e.get("problem", "")).casefold(), e.get("date"))
    existing = {key(e): e for e in entries}
    res = {"added": 0, "updated": 0, "unchanged": 0, "skipped_zero": 0, "other_month": 0}
    for d, total in rows:
        if (d.year, d.month) != (y, m):
            res["other_month"] += 1
            continue
        if not total:
            res["skipped_zero"] += 1
            continue
        k = (category, _clean(problem).casefold(), d.isoformat())
        e = existing.get(k)
        if e and e.get("incidents") == total and e.get("fine_km") == fine_km and e.get("images"):
            res["unchanged"] += 1
            continue
        name, h = store.add_image(render_obu_image(d, total, hdr_a, hdr_b))
        if e:
            e.update({"incidents": total, "fine_km": fine_km, "images": [{"file": name, "hash": h}]})
            res["updated"] += 1
        else:
            entries.append({
                "id": uuid.uuid4().hex[:10], "category": category, "date": d.isoformat(),
                "problem": _clean(problem), "incidents": total, "fine_km": fine_km, "remarks": "",
                "images": [{"file": name, "hash": h}], "source": OBU_SOURCE,
                "created": datetime.now().isoformat(timespec="seconds"),
            })
            res["added"] += 1
    return res
