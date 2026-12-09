"""DVI Defect Trace Back tool.

Author: Kuo, Chun-Te Daniel <chun-te.daniel.kuo@intel.com>

Flow (per Defect Trace Back Flow.pptx):
  1. Input VISUAL_ID, read the DVI query result (xlsx, columns as in DVI Defect Trace Back Query).
  2. OPERATION 1003 with DR_CODE like MI*  -> defect M_POSITION_X / M_POSITION_Y.
  3. For DVI operations (7597,7664,7665,7666,7667) get the images of the same unit/side.
  4. Copy each image from the share to a local cache folder (the share is never modified),
     then crop the LOCAL copy around the defect position with a square bounding box.
  5. Report (xlsx): columns = operation, rows = "X,Y" of the defect.

Coordinates are assumed to be unit-centred microns (+Y up); pixel = centre + um / UM_PER_PIXEL.
Tune with --um-per-px / --flip-x / --flip-y after checking a report.

Usage:
  python defect_traceback.py D6EB055800012 --input "All DVI_D6EB055800012.xlsx"
  python defect_traceback_ui.py
  or double-click "Launch DVI Trace Back.bat" (installs missing packages on first run)
"""
import argparse

# ===== EDIT HERE: visual ID to trace (a command-line argument still overrides it) =====
VISUAL_ID = "D6WW955600003"
# ======================================================================================
import io
import re
import shutil
import sys
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw

Image.MAX_IMAGE_PIXELS = None

DEFECT_OP = 1003
TRACE_OPS = [7597,7599, 7664, 7665, 7666, 7667]
NODE = "ATD.ARIES"
AUTHOR = "Kuo, Chun-Te Daniel"
AUTHOR_EMAIL = "chun-te.daniel.kuo@intel.com"


def to_other_op(x, y):
    """1003 (x, y) -> same spot in the un-rotated operations (centre origin, +Y up)."""
    return -y, x

# Query only the columns and operations used by this report.
DVI_SQL = """
SELECT DISTINCT
    z0.obj_s_id AS obj_s_id
    , z0.lot AS lot
    , z0.operation AS operation
    , To_Char(z0.processing_end_time,'yyyy-mm-dd hh24:mi:ss') AS process_end_date
    , z0.product_name AS product_name, z0.tool_entity AS tool_entity
    , z3.visual_id AS visual_id, z3.unit_disposition AS unit_disposition
    , z8.side AS dr_side
    , z8.code AS dr_code
    , CASE WHEN z9.image_id IS NOT NULL THEN '\\\\' || z0.image_filer_address || '\\' || z0.image_relative_path || z9.image_name ELSE '' END AS image_full_path
    , z5.position_x AS m_position_x, z5.position_y AS m_position_y
    , z5.area_left AS area_left, z5.area_top AS area_top, z5.area_right AS area_right, z5.area_bottom AS area_bottom
    , z4.component_nominal_x AS component_nominal_x, z4.component_nominal_y AS component_nominal_y
FROM AV_DVI_SESSION z0
INNER JOIN AV_DVI_UNIT_TESTING z3 ON z3.lao_start_ww = z0.lao_start_ww AND z3.obj_s_id = z0.obj_s_id
LEFT JOIN AV_DVI_DEVICE_RESULTS z8 ON z8.lao_start_ww = z0.lao_start_ww AND z8.obj_s_id = z0.obj_s_id AND z8.obj_mt_id = z3.obj_mt_id AND z8.obj_ut_id = z3.obj_ut_id
LEFT JOIN AV_DVI_IMAGE_INFO z9 ON z9.lao_start_ww = z0.lao_start_ww AND z9.obj_s_id = z0.obj_s_id AND z9.obj_mt_id = z3.obj_mt_id AND z9.obj_ut_id = z3.obj_ut_id AND z9.image_id = z8.image_id
LEFT JOIN AV_DVI_DEFECT_MEASUREMENTS_1 z5 ON z5.lao_start_ww = z0.lao_start_ww AND z5.obj_s_id = z0.obj_s_id AND z5.obj_mt_id = z3.obj_mt_id AND z5.obj_ut_id = z3.obj_ut_id
AND z0.operation = :defect_op AND z9.image_id IS NOT NULL AND z8.item=z5.item AND z8.sub_item=z5.sub_item
AND (z9.defect_id = z5.defect_id OR (z9.defect_id IS NULL OR z5.defect_id IS NULL))
LEFT JOIN AV_DVI_COMPONENT_MEASUREMENT z4 ON z4.lao_start_ww = z0.lao_start_ww AND z4.obj_s_id = z0.obj_s_id AND z4.obj_mt_id = z3.obj_mt_id AND z4.obj_ut_id = z3.obj_ut_id
AND z0.operation = :defect_op AND z9.image_id IS NOT NULL AND (z5.position_x IS NULL OR z5.position_y IS NULL)
AND z8.side = z4.side AND z8.component_type = z4.component_type AND z8.item Like 'COMPONENT%'
AND (z9.defect_id = z4.component_nid or z9.defect_id is null)
WHERE z0.tool_entity Like 'DVI%' AND z3.visual_id = :visual_id
"""
THUMB = 220  # px shown in the report


def fetch(visual_id, lot, sql_file, work_dir, operations):
    """Fetch traceback data through SQLPathFinder's Oracle client using Kerberos login."""
    import os

    import oracledb

    if not re.fullmatch(r"[A-Za-z0-9_.-]+", visual_id) or (lot and not re.fullmatch(r"[A-Za-z0-9_.-]+", lot)):
        sys.exit("visual_id / lot may only contain letters, digits, _ . -")
    op_binds = {f"op_{i}": str(op) for i, op in enumerate(dict.fromkeys(operations))}
    op_placeholders = ", ".join(f":{name}" for name in op_binds)
    binds = {"visual_id": visual_id, **op_binds}
    if lot:
        binds["lot"] = lot
    if sql_file:  # optional override with a query txt/VG2-style file
        text = Path(sql_file).read_text(encoding="utf-8", errors="replace")
        m = re.search(r"/\*BEGIN SQL\*/(.*?)/\*END SQL\*/", text, re.S)
        sql = (m.group(1) if m else text[text.upper().index("SELECT"):]).strip().rstrip(";")
        sql, n = re.subn(r"(z3\.visual_id\s*=\s*)'[^']*'", r"\1:visual_id", sql, flags=re.I)
        if n != 1:
            sys.exit("Could not find the z3.visual_id filter in the query file.")
        sql = re.sub(r"z0\.lot\s*=\s*'[^']*'", "z0.lot = :lot" if lot else "1=1", sql, flags=re.I)
        sql = f"SELECT * FROM ({sql}\n) dvi_query WHERE dvi_query.operation IN ({op_placeholders})"
    else:
        binds["defect_op"] = str(DEFECT_OP)
        sql = DVI_SQL.strip() + f" AND z0.operation IN ({op_placeholders})"
        if lot:
            sql += " AND z0.lot = :lot"

    spf = Path.home() / "My Programs" / "SQLPathFinder3"
    clients = sorted((spf / "Oracle").glob("instantclient_*"))
    os.environ.setdefault("TNS_ADMIN", str(spf / "Schema"))
    try:
        oracledb.init_oracle_client(lib_dir=str(clients[-1]) if clients else None)
    except Exception as e:
        sys.exit(f"Oracle client init failed: {e}")
    print(f"Running DVI query for {visual_id} (lot {lot or 'any'}) on {NODE} ...")
    with oracledb.connect(dsn=NODE, externalauth=True) as con:
        cur = con.cursor()
        cur.arraysize = 5000
        cur.execute(sql, binds)
        cols = [c[0] for c in cur.description]
        df = pd.DataFrame(cur.fetchall(), columns=cols)
    work = Path(work_dir)
    work.mkdir(parents=True, exist_ok=True)
    out = work / f"DVI_{visual_id}.csv"
    df.to_csv(out, index=False)
    print(f"Fetched {len(df)} rows -> {out}")
    return df


def load(path, visual_id):
    if isinstance(path, pd.DataFrame):
        sheets = {"db": path}
    elif str(path).lower().endswith((".csv", ".tab", ".txt")):
        sheets = {"csv": pd.read_csv(path, sep=None, engine="python")}
    else:
        sheets = pd.read_excel(path, sheet_name=None)
    for d in sheets.values():
        d.columns = [str(c).upper() for c in d.columns]
    sheet = next((d for d in sheets.values() if {"VISUAL_ID", "IMAGE_FULL_PATH"} <= set(d.columns)), None)
    if sheet is None:
        sys.exit("No sheet with VISUAL_ID / IMAGE_FULL_PATH columns found.")
    sheet = sheet[sheet["VISUAL_ID"].astype(str) == visual_id].copy()
    if sheet.empty:
        sys.exit(f"VISUAL_ID {visual_id} not found in {path}")
    # Oracle returns all-NULL columns as object dtype (None); make them numeric so they can fill float columns
    for col in ("M_POSITION_X", "M_POSITION_Y", "COMPONENT_NOMINAL_X", "COMPONENT_NOMINAL_Y",
                "AREA_LEFT", "AREA_TOP", "AREA_RIGHT", "AREA_BOTTOM"):
        if col in sheet.columns:
            sheet[col] = pd.to_numeric(sheet[col], errors="coerce")
    # component-level defects (e.g. MI04 passive missing) have no measurement position: use the component location
    if {"COMPONENT_NOMINAL_X", "COMPONENT_NOMINAL_Y"} <= set(sheet.columns):
        miss = sheet["M_POSITION_X"].isna() | sheet["M_POSITION_Y"].isna()
        sheet.loc[miss, "M_POSITION_X"] = sheet.loc[miss, "COMPONENT_NOMINAL_X"]
        sheet.loc[miss, "M_POSITION_Y"] = sheet.loc[miss, "COMPONENT_NOMINAL_Y"]
    sheet["OPERATION"] = pd.to_numeric(sheet["OPERATION"], errors="coerce")
    sheet["PROCESS_END_DATE"] = pd.to_datetime(sheet["PROCESS_END_DATE"], errors="coerce")
    return sheet


def latest_session(df, need_images=False):
    """Keep only the latest test session (retest 1A,1B,...) of an operation (that has images if requested)."""
    if need_images:
        df = df.dropna(subset=["IMAGE_FULL_PATH"])
    if df.empty:
        return df
    sid = df.sort_values("PROCESS_END_DATE").iloc[-1]["OBJ_S_ID"]
    return df[df["OBJ_S_ID"] == sid]


def side_token(side):
    return {"B": "BOTTOM", "T": "TOP"}.get(str(side).upper(), "")


def pick_images(rows, side, all_images):
    """Distinct images for one operation, matching the defect side. Whole-unit frame 1 first."""
    imgs = rows.dropna(subset=["IMAGE_FULL_PATH"]).drop_duplicates("IMAGE_FULL_PATH")
    tok = side_token(side)
    if tok:
        imgs = imgs[imgs["IMAGE_FULL_PATH"].str.upper().str.contains(tok + "2D")]
    paths = imgs["IMAGE_FULL_PATH"].tolist()

    def rank(p):
        n = p.upper()
        return (0 if "FRAME1_" in n else 1, 0 if "COMPONENT 2D" in n else 1, 1 if "COLOR" in n else 0, n)

    paths.sort(key=rank)
    return paths if all_images else paths[:1]


def localize(path, cache_dir):
    """Copy a share image into the local cache (read-only on the share) and return the local path."""
    src = Path(path)
    dst = cache_dir / src.parent.parent.name / src.parent.name / src.name  # <op>/<tool>/<file>
    try:
        stale = not dst.exists() or dst.stat().st_size != src.stat().st_size
    except OSError:
        if dst.exists():  # share unreachable: use the local copy
            return dst
        raise
    if stale:
        dst.parent.mkdir(parents=True, exist_ok=True)
        tmp = dst.with_suffix(dst.suffix + ".part")
        shutil.copyfile(src, tmp)
        tmp.replace(dst)
    return dst


def fit_um_per_px(defects, size, default):
    """Fit the 1003 image scale from the defect boxes: box centre (px) vs M_POSITION (um), origin at image centre.

    Returns `default` unless there are enough well-spread points and the result is within 5% of it.
    """
    need = {"AREA_LEFT", "AREA_TOP", "AREA_RIGHT", "AREA_BOTTOM"}
    if not need <= set(defects.columns) or size is None:
        return default
    d = defects.dropna(subset=["M_POSITION_X", "M_POSITION_Y", *need]).drop_duplicates(["M_POSITION_X", "M_POSITION_Y"])
    if len(d) < 3:
        return default
    w, h = size
    um = pd.concat([d["M_POSITION_X"], d["M_POSITION_Y"]], ignore_index=True)
    px = pd.concat([(d["AREA_LEFT"] + d["AREA_RIGHT"]) / 2 - w / 2, h / 2 - (d["AREA_TOP"] + d["AREA_BOTTOM"]) / 2],
                   ignore_index=True)
    if um.abs().max() < 10000:  # too close to the centre to separate scale from noise
        return default
    fit = float((um * um).sum() / (um * px).sum())
    return fit if abs(fit / default - 1) <= 0.05 else default


def crop(img, x_um, y_um, half_px, um_per_px, flip_x, flip_y, mark):
    w, h = img.size
    px = w / 2 + (-x_um if flip_x else x_um) / um_per_px
    py = h / 2 + (y_um if flip_y else -y_um) / um_per_px
    box = (int(px - half_px), int(py - half_px), int(px + half_px), int(py + half_px))
    out = Image.new("RGB", (2 * half_px, 2 * half_px), (255, 0, 255))  # magenta = outside image
    out.paste(img.crop(box).convert("RGB"), (max(0, -box[0]), max(0, -box[1])))
    if mark:
        d = ImageDraw.Draw(out)
        r, c = half_px // 3, half_px
        d.ellipse((c - r, c - r, c + r, c + r), outline=(255, 0, 0), width=max(3, half_px // 40))
    return out


def frame_key(name):
    """Row key used to line images up across operations: FRAME<n>, COLOR, or OTHER."""
    m = re.search(r"FRAME(\d+)", name, re.I)
    if m:
        return f"FRAME{int(m.group(1))}"
    return "COLOR" if "COLOR" in name.upper() else "OTHER"


def frame_sort_key(k):
    return (0, int(k[5:]), "") if k.startswith("FRAME") else (1, 0, k)


def write_html(out, a, rows, all_ops, sessions, crops, img_path, cells=None):
    """Self-contained HTML report (images embedded): sticky headers, click-to-zoom, print-friendly."""
    import base64
    import datetime
    import html as H

    cells = cells or {}
    def uri(im):
        buf = io.BytesIO()
        im.convert("RGB").save(buf, "JPEG", quality=88)
        return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()

    def head(op):
        s = sessions.get(op)
        if s is None or s.empty:
            return f"<div class=op>{op}</div><div class=meta>no data</div>"
        f = s.iloc[0]
        d = f["PROCESS_END_DATE"]
        d = d.strftime("%Y-%m-%d %H:%M") if pd.notna(d) else ""
        return f"<div class=op>{op}</div><div class=meta>{H.escape(str(f['TOOL_ENTITY']))}<br>{d}</div>"

    ths = "<th>Frame</th>" + "".join(f"<th>{head(op)}</th>" for op in all_ops)
    body = []
    for ri, r in enumerate(rows):
        pos = f"X {r['x']:,.1f}<br>Y {r['y']:,.1f}" if r["x"] is not None else "no position<br><i>whole image</i>"
        keys = sorted({k for (i, k, _) in cells if i == ri}, key=frame_sort_key) or [""]
        for n, key in enumerate(keys):
            tds = []
            for ci, op in enumerate(all_ops):
                items = "".join(f"<div class=dc><img src='{uri(c)}' data-full='1' alt='{H.escape(lb)}'><div class=meta>{H.escape(lb)}</div></div>"
                                for lb, c in cells.get((ri, key, ci), []))
                if items:
                    tds.append(f"<td>{items}</td>")
                elif not img_path.get((op, r["side"])):
                    tds.append("<td class=na>no image</td>")
                else:
                    tds.append("<td class=na>&ndash;</td>")
            lbl = (f"<td class=lbl rowspan={len(keys)}><span class='tag'>{H.escape(str(r['codes']))}</span>"
                   f"<div class=pos>{pos}</div><div class=meta>side {H.escape(str(r['side']))}</div></td>") if n == 0 else ""
            cls = " class=grp" if n == 0 else ""
            body.append(f"<tr{cls}>{lbl}<td class=fk>{H.escape(key)}</td>{''.join(tds)}</tr>")
    first = sessions[DEFECT_OP].iloc[0] if not sessions[DEFECT_OP].empty else None
    info = ""
    if first is not None:
        info = (f"<span>Lot <b>{H.escape(str(first['LOT']))}</b></span><span>Product <b>{H.escape(str(first['PRODUCT_NAME']).strip())}</b></span>"
                f"<span>Disposition <b>{H.escape(str(first['UNIT_DISPOSITION']))}</b></span>")
    page = f"""<!doctype html><html><head><meta charset=utf-8><title>Defect Trace Back {H.escape(a.visual_id)}</title><style>
body{{font:14px Segoe UI,Arial,sans-serif;margin:0;color:#1f2937;background:#f3f4f6}}
header{{background:#0b4f9c;color:#fff;padding:18px 28px}}header h1{{margin:0 0 6px;font-size:22px}}
.sub{{display:flex;gap:24px;flex-wrap:wrap;font-size:13px;opacity:.95}}
main{{padding:20px 28px}}.note{{font-size:12px;color:#6b7280;margin:0 0 12px}}
table{{border-collapse:separate;border-spacing:0;background:#fff;box-shadow:0 1px 4px #0002}}
th{{position:sticky;top:0;background:#e8f0fb;z-index:2;padding:8px 10px;border-bottom:2px solid #0b4f9c}}
td{{padding:6px;border-bottom:1px solid #e5e7eb;text-align:center;vertical-align:top}}td.fk,td.na{{vertical-align:middle}}
td.lbl{{text-align:left;min-width:150px;position:sticky;left:0;background:#fff;z-index:1;border-right:1px solid #e5e7eb}}
th:first-child{{left:0;z-index:3;position:sticky}}
.op{{font-size:16px;font-weight:600}}.meta{{font-size:11px;color:#6b7280;font-weight:400}}
.tag{{display:inline-block;background:#dc2626;color:#fff;border-radius:4px;padding:1px 8px;font-weight:600}}
.pos{{font-family:Consolas,monospace;margin:6px 0 2px}}.fk{{font-weight:600;font-size:12px;color:#0b4f9c;background:#f8fafc}}tr.grp td{{border-top:3px solid #9ca3af}}.na{{color:#9ca3af;font-size:12px}}.dc{{position:relative;width:{THUMB + 40}px;margin:0 auto}}.dc+.dc,img+.dc{{margin-top:6px}}
.dc .meta{{position:absolute;left:1px;right:1px;bottom:1px;padding:2px 4px;background:#000a;color:#fff;font-size:10px;pointer-events:none;border-radius:0 0 3px 3px}}
img{{width:{THUMB + 40}px;height:auto;border:1px solid #d1d5db;border-radius:3px;cursor:zoom-in;display:block}}
#lb{{display:none;position:fixed;inset:0;background:#000c;z-index:9;align-items:center;justify-content:center;cursor:zoom-out}}
#lb img{{width:auto;max-width:92vw;max-height:92vh;border:0;cursor:zoom-out}}
footer{{margin:14px 0 24px;font-size:11px;color:#6b7280;text-align:right}}footer a{{color:inherit}}
@media print{{header{{-webkit-print-color-adjust:exact;print-color-adjust:exact}}th,td.lbl{{position:static}}tr{{break-inside:avoid}}}}
</style></head><body>
<header><h1>DVI Defect Trace Back &mdash; {H.escape(a.visual_id)}</h1><div class=sub>{info}
<span>Crop <b>{a.box_px}px</b> ({a.box_px * a.um_per_px / 1000:.1f} mm)</span><span>Generated {datetime.datetime.now():%Y-%m-%d %H:%M}</span></div></header>
<main><p class=note>Rows: defect locations at operation {DEFECT_OP}. Columns: the same coordinates cropped from each operation's image. Red circle = defect location. Click an image to enlarge.</p>
<table><thead><tr><th>Defect @ {DEFECT_OP}</th>{ths}</tr></thead><tbody>{''.join(body)}</tbody></table>
<footer>DVI Defect Trace Back &middot; Created by {H.escape(AUTHOR)} &lt;<a href="mailto:{AUTHOR_EMAIL}">{AUTHOR_EMAIL}</a>&gt;</footer></main>
<div id=lb><img></div>
<script>const lb=document.getElementById('lb'),li=lb.querySelector('img');
document.querySelectorAll('td img').forEach(i=>i.onclick=()=>{{li.src=i.src;lb.style.display='flex'}});
lb.onclick=()=>lb.style.display='none';document.onkeydown=e=>{{if(e.key==='Escape')lb.style.display='none'}};</script>
</body></html>"""
    Path(out).write_text(page, encoding="utf-8")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("visual_id", nargs="?", default=VISUAL_ID)
    ap.add_argument("--input", help="query result (csv/xlsx); if omitted the query is run for the visual_id")
    ap.add_argument("--lot", help="lot to restrict the query (recommended: much faster)")
    ap.add_argument("--sql", help="optional query txt to use instead of the built-in query")
    ap.add_argument("--fetch-dir", default="fetch_work", help="where the query CSV is written")
    ap.add_argument("--output", help="report path (default Defect_TraceBack_<visual_id>.html/.xlsx)")
    ap.add_argument("--format", choices=["html", "xlsx"], default="html")
    ap.add_argument("--cache-dir", default="image_cache", help="local folder receiving copies of share images")
    ap.add_argument("--box-px", type=int, default=400, help="crop edge length in image pixels")
    ap.add_argument("--um-per-px", type=float, default=10.0)
    ap.add_argument("--no-calibrate", action="store_true", help="do not fit the 1003 scale from the defect boxes")
    ap.add_argument("--flip-x", action="store_true")
    ap.add_argument("--flip-y", action="store_true", help="use if +Y points down in the image")
    ap.add_argument("--code-prefix", default="MI", help="DR_CODE prefix of defects at operation 1003")
    ap.add_argument("--no-mark", action="store_true")
    ap.add_argument("--ops", default=",".join(map(str, TRACE_OPS)))
    a = ap.parse_args()

    ops = [int(o) for o in a.ops.split(",")]
    cache_dir = Path(a.cache_dir)
    data = load(a.input or fetch(a.visual_id, a.lot, a.sql, a.fetch_dir, [DEFECT_OP, *ops]), a.visual_id)

    # defects from every operation (1003 + trace ops), latest session with images each
    all_ops = [DEFECT_OP] + ops
    sessions = {op: latest_session(data[data["OPERATION"] == op], True) for op in all_ops}
    # 1003 first, then the other operations from most recent to oldest (operations without data last)
    def _end(op):
        s = sessions[op]
        return s["PROCESS_END_DATE"].max() if not s.empty else pd.NaT

    others = sorted(ops, key=lambda o: (pd.isna(_end(o)), -(_end(o).value if pd.notna(_end(o)) else 0)))
    all_ops = [DEFECT_OP] + others
    # traceability: defect list comes from operation 1003 only; the same coordinates are cropped at every operation
    found = sessions[DEFECT_OP]
    found = found[found["DR_CODE"].astype(str).str.upper().str.startswith(a.code_prefix.upper())]
    if found.empty:
        sys.exit(f"No {DEFECT_OP} defects with DR_CODE {a.code_prefix}* for {a.visual_id}")

    # one row per (side, x, y); defects without coordinates (e.g. MI04, MI94) get one row per code/op/side
    pos = found.dropna(subset=["M_POSITION_X", "M_POSITION_Y"]).copy()
    pos["KEY"] = list(zip(pos["DR_SIDE"], pos["M_POSITION_X"].round(1), pos["M_POSITION_Y"].round(1)))
    nopos = found[found["M_POSITION_X"].isna() | found["M_POSITION_Y"].isna()]
    rows = []
    for key, g in pos.groupby("KEY", sort=False):
        rows.append(dict(side=key[0], x=g["M_POSITION_X"].iloc[0], y=g["M_POSITION_Y"].iloc[0],
                         codes=", ".join(sorted(g["DR_CODE"].dropna().unique())),
                         imgs=sorted(g["IMAGE_FULL_PATH"].dropna().unique()),
                         src=", ".join(str(int(o)) for o in sorted(g["OPERATION"].unique()))))
    for key, g in nopos.groupby(["OPERATION", "DR_SIDE", "DR_CODE"], sort=False):
        rows.append(dict(side=key[1], x=None, y=None, codes=key[2], imgs=[], src=str(int(key[0]))))
    rows.sort(key=lambda r: (r["x"] is None, r["codes"], str(r["side"])))

    # images: per operation and side
    img_path = {}
    for op in all_ops:
        for side in {r["side"] for r in rows}:
            ps = pick_images(sessions[op], side, False)
            img_path[(op, side)] = ps[0] if ps else None

    # also keep a local copy of the 1003 images that show each defect (e.g. FRAME6 ...MI05-CONT-00)
    defect_imgs = found["IMAGE_FULL_PATH"].dropna().unique()
    for p in defect_imgs:
        try:
            localize(p, cache_dir)
        except Exception as e:
            print(f"WARN cannot copy defect image {p}: {e}")
    print(f"Copied {len(defect_imgs)} 1003 defect image(s) to {cache_dir}")

    half = a.box_px // 2

    # Rotation is auto-detected from image shapes: 1003 portrait vs other operation landscape (or vice versa)
    local_of, size_of = {}, {}
    for key, path in img_path.items():
        if not path:
            continue
        try:
            local_of[key] = localize(path, cache_dir)
            with Image.open(local_of[key]) as im:
                size_of[key] = im.size
        except Exception as e:
            print(f"WARN op {key[0]}: cannot use {path}: {e}")
    portrait = lambda s: s[1] > s[0]

    def op_rotated(op, side):
        ref, cur = size_of.get((DEFECT_OP, side)), size_of.get((op, side))
        if op == DEFECT_OP or not ref or not cur:
            return False
        return portrait(ref) != portrait(cur)

    flip_1003 = {side: any(op_rotated(op, side) for op in all_ops[1:]) for side in {r["side"] for r in rows}}
    scale_1003 = {}
    for side in flip_1003:
        s = a.um_per_px if a.no_calibrate else fit_um_per_px(found[found["DR_SIDE"] == side], size_of.get((DEFECT_OP, side)), a.um_per_px)
        scale_1003[side] = s
        if abs(s - a.um_per_px) > 1e-9:
            print(f"op {DEFECT_OP} side {side}: calibrated scale {s:.4f} um/px (default {a.um_per_px})")
    if any(flip_1003.values()):
        print("1003 image rotated vs other operations: transforming coordinates and rotating the 1003 crop")
    crops = {}
    for (op, side), path in img_path.items():
        if (op, side) not in local_of:
            continue
        local = local_of[(op, side)]
        img = Image.open(local)
        img.load()
        print(f"op {op} side {side}: {local.name} {img.size}")
        rot = op_rotated(op, side)
        for ri, r in enumerate(rows):
            if r["side"] != side:
                continue
            if r["x"] is None:
                if str(op) != r["src"]:
                    continue
                c = img.convert("RGB")  # no coordinates: show the whole 1003 image only
            else:
                x, y = r["x"], r["y"]
                if rot:
                    x, y = to_other_op(x, y)
                c = crop(img, x, y, half, scale_1003[side] if op == DEFECT_OP else a.um_per_px,
                         a.flip_x, a.flip_y, not a.no_mark)
                if op == DEFECT_OP and flip_1003[side]:
                    c = c.transpose(Image.ROTATE_90)  # 90 deg CCW: same orientation as the other operations
            c.thumbnail((max(a.box_px, 800),) * 2) if r["x"] is None else None
            crops[(all_ops.index(op), ri)] = c
        del img

    # the 1003 images that recorded each defect (e.g. FRAME6 ...MI05-CONT-00), cropped at the same spot
    defect_crops = {}
    open_imgs = {}
    for ri, r in enumerate(rows):
        if r["x"] is None:
            continue
        side = r["side"]
        for p in r["imgs"]:
            if p == img_path.get((DEFECT_OP, side)):
                continue
            try:
                if p not in open_imgs:
                    open_imgs[p] = Image.open(localize(p, cache_dir))
                    open_imgs[p].load()
                im = open_imgs[p]
            except Exception as e:
                print(f"WARN defect image {Path(p).name}: {e}")
                continue
            if im.size != size_of.get((DEFECT_OP, side)):
                print(f"WARN {Path(p).name} is {im.size}, not the 1003 frame size: not cropped")
                continue
            c = crop(im, r["x"], r["y"], half, scale_1003[side], a.flip_x, a.flip_y, not a.no_mark)
            if flip_1003[side]:
                c = c.transpose(Image.ROTATE_90)
            label = re.sub(r"^.*?_P\d+_", "", Path(p).stem)
            defect_crops.setdefault(ri, []).append((label, c))
    open_imgs.clear()

    # other operations' own defect images (not the main frame), cropped at the 1003 coordinates when same size as the main image
    op_defect_crops = {}
    for (op, side), main_path in img_path.items():
        if op == DEFECT_OP or (op, side) not in size_of:
            continue
        rot = op_rotated(op, side)
        for p in pick_images(sessions[op], side, True):
            if p == main_path:
                continue
            try:
                lp = localize(p, cache_dir)
                im = Image.open(lp)
                if im.size != size_of[(op, side)]:
                    print(f"WARN op {op} {Path(p).name} is {im.size}, not the op {op} frame size: not cropped")
                    continue
                im.load()
            except Exception as e:
                print(f"WARN op {op} defect image {Path(p).name}: {e}")
                continue
            label = re.sub(r"^.*?_P\d+_", "", Path(p).stem)
            for ri, r in enumerate(rows):
                if r["side"] != side or r["x"] is None:
                    continue
                x, y = to_other_op(r["x"], r["y"]) if rot else (r["x"], r["y"])
                c = crop(im, x, y, half, a.um_per_px, a.flip_x, a.flip_y, not a.no_mark)
                op_defect_crops.setdefault((all_ops.index(op), ri), []).append((label, c))
            im.close()
    print(f"Added {sum(len(v) for v in op_defect_crops.values())} extra defect-image crop(s) for other operations")

    # one cell list per (defect row, frame key, operation) so FRAMEn / COLOR line up across operations
    cells = {}
    for (ci, ri), c in crops.items():
        p = img_path[(all_ops[ci], rows[ri]["side"])]
        lb = re.sub(r"^.*?_P\d+_", "", Path(p).stem)
        cells.setdefault((ri, frame_key(lb), ci), []).append((lb, c))
    for ri, lst in defect_crops.items():
        for lb, c in lst:
            cells.setdefault((ri, frame_key(lb), 0), []).append((lb, c))
    for (ci, ri), lst in op_defect_crops.items():
        for lb, c in lst:
            cells.setdefault((ri, frame_key(lb), ci), []).append((lb, c))

    if a.format == "html":
        out = a.output or f"Defect_TraceBack_{a.visual_id}.html"
        write_html(out, a, rows, all_ops, sessions, crops, img_path, cells)
        print(f"Saved {out}: {len(rows)} rows x {len(all_ops)} operations")
        return

    for k, c in list(crops.items()):
        c = c.copy()
        c.thumbnail((THUMB, THUMB))
        buf = io.BytesIO()
        c.save(buf, "PNG")
        crops[k] = buf

    wb = Workbook()
    ws = wb.active
    ws.title = "TraceBack"
    ws["A1"] = f"VISUAL_ID {a.visual_id} | box {a.box_px}px ({a.box_px * a.um_per_px:.0f}um) | rows = defect position (side, X, Y)"
    ws["A1"].font = Font(bold=True)
    hdr = PatternFill("solid", fgColor="DDEBF7")
    for i, t in enumerate(["Side", "M_POSITION_X, M_POSITION_Y", "DR_CODE", "Found at op"], 1):
        ws.cell(3, i, t).fill = hdr
    for ci, op in enumerate(all_ops):
        col = 5 + ci
        c = ws.cell(3, col, str(op))
        c.fill, c.alignment = hdr, Alignment(horizontal="center")
        ws.column_dimensions[get_column_letter(col)].width = THUMB / 7
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 14
    for ri, r in enumerate(rows):
        row = 4 + ri
        ws.cell(row, 1, r["side"])
        ws.cell(row, 2, f"{r['x']:.2f}, {r['y']:.2f}" if r["x"] is not None else "no position (whole image)")
        ws.cell(row, 3, r["codes"])
        ws.cell(row, 4, r["src"])
        ws.row_dimensions[row].height = THUMB * 0.76
        for ci in range(len(all_ops)):
            if (ci, ri) in crops:
                crops[(ci, ri)].seek(0)
                xi = XLImage(crops[(ci, ri)])
                xi.anchor = f"{get_column_letter(5 + ci)}{row}"
                ws.add_image(xi)
            elif not img_path.get((all_ops[ci], r["side"])):
                ws.cell(row, 5 + ci, "no image").alignment = Alignment(horizontal="center")
    ws.freeze_panes = "E4"
    out = a.output or f"Defect_TraceBack_{a.visual_id}.xlsx"
    wb.save(out)
    print(f"Saved {out}: {len(rows)} rows x {len(all_ops)} operations")


if __name__ == "__main__":
    main()
