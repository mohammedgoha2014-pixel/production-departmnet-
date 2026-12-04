#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
دليل المصنع — تطبيق بحث للفنيين (Streamlit).

ملف واحد بس: بيقرا SOP_Workbook_Final.xlsx اللي جنبه، ويطلع منه الداتا وصور الـSOP
على أول تشغيل (data/app_data.json + assets/). مفيش تعديل ومفيش تسجيل دخول: عرض وبحث بس.

تشغيل:  streamlit run app.py
بناء الداتا من غير واجهة:  python app.py
"""
import hashlib
import html
import json
import os
import re
import warnings
from datetime import datetime
from io import BytesIO

import streamlit as st

warnings.filterwarnings("ignore")

import openpyxl
from PIL import Image

BASE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(BASE, "SOP_Workbook_Final.xlsx")


def _writable(path):
    try:
        os.makedirs(path, exist_ok=True)
        probe = os.path.join(path, ".write_test")
        with open(probe, "w") as f:
            f.write("1")
        os.remove(probe)
        return True
    except Exception:
        return False


# الداتا والصور بيتولدوا وقت التشغيل. لو فولدر المشروع مش قابل للكتابة، بنستخدم /tmp.
DATA_ROOT = BASE if _writable(BASE) else "/tmp/factory_app_data"
DATA_DIR = os.path.join(DATA_ROOT, "data")
DATA_PATH = os.path.join(DATA_DIR, "app_data.json")
ASSETS = os.path.join(DATA_ROOT, "assets")

st.set_page_config(page_title="دليل المصنع", page_icon="🏭", layout="centered")

CSS = """
<style>
:root { --line:#e5e7eb; --muted:#6b7280; --brand:#0f766e; }
.stApp { direction: rtl; }
[data-testid="stMarkdownContainer"] { text-align: right; }
[data-testid="stMarkdownContainer"] p { line-height: 1.85; }
h1, h2, h3, h4 { text-align: right !important; }
.block-container { padding-top: 1.1rem; padding-bottom: 3rem; max-width: 820px; }
[data-testid="stTextInput"] input { direction: rtl; text-align: right; font-size: 1.08rem; padding: .65rem .8rem; }
.stButton button { justify-content: flex-start; text-align: right; }
.stButton button p { text-align: right; }
[data-testid="stToolbar"], [data-testid="stDecoration"], #MainMenu, footer { display: none !important; }
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p { text-align: right; }
[data-testid="stExpander"] summary p { text-align: right; }
.stSegmentedControl, [data-testid="stSegmentedControl"] { direction: rtl; }
table.kv { width:100%; border-collapse: collapse; margin: .2rem 0 1rem; font-size: .97rem; border:1px solid var(--line); border-radius:10px; overflow:hidden; }
table.kv th { text-align:right; width:46%; font-weight:600; color:#374151; background:#f8fafc; padding:7px 10px; border-bottom:1px solid var(--line); vertical-align: top; }
table.kv td { padding:7px 10px; border-bottom:1px solid var(--line); color:#111827; }
.unrec { color:#9ca3af; font-size:.92rem; }
.chip { display:inline-block; background:#eef2f7; color:#334155; border-radius:999px; padding:2px 10px; margin:0 0 5px 6px; font-size:.85rem; }
.chip.ok { background:#dcfce7; color:#166534; }
.chip.bad { background:#fee2e2; color:#991b1b; }
.chip.warn { background:#fef3c7; color:#92400e; }
.hdr { background:linear-gradient(135deg,#0f766e,#115e59); color:#fff; padding:14px 16px; border-radius:14px; margin-bottom:12px; }
.hdr .t { color:#fff; font-size:1.3rem; font-weight:800; margin:0 0 2px; }
.hdr .sub { color:#ccfbf1; font-size:.86rem; }
.sec { font-size:1.02rem; font-weight:700; color:#0f172a; margin:16px 0 6px; border-right:4px solid var(--brand); padding-right:8px; }
.warnbox { background:#fffbeb; border:1px solid #fcd34d; color:#92400e; border-radius:10px; padding:10px 12px; margin:8px 0 12px; font-size:.9rem; line-height:1.8; }
.info { background:#f1f5f9; color:#334155; border-radius:10px; padding:10px 12px; margin:8px 0 12px; font-size:.9rem; line-height:1.8; }
.step { border:1px solid var(--line); border-radius:12px; padding:10px 12px; margin-bottom:10px; background:#fff; }
.step .top { display:flex; gap:8px; align-items:center; margin-bottom:4px; }
.step-no { display:inline-flex; min-width:26px; height:26px; border-radius:50%; background:var(--brand); color:#fff; align-items:center; justify-content:center; font-weight:700; font-size:.85rem; }
.step-time { background:#f1f5f9; border-radius:8px; padding:1px 8px; font-size:.82rem; color:#334155; }
.step-tool { background:#eef2f7; border-radius:8px; padding:1px 8px; font-size:.82rem; color:#334155; }
.step .tx { font-size:1rem; color:#111827; line-height:1.9; }
.step .nt { font-size:.84rem; color:#6b7280; margin-top:4px; }
.rec-title { font-size:1.5rem; font-weight:800; color:#0f172a; margin:0; }

/* نفس ألوان الثيم القديم من غير ملف إعدادات */
.stApp { color: #111827; }
button[data-variant="pills"] p { color: #111827 !important; }
button[data-variant="pills"][data-selected="true"] { background: rgba(15,118,110,.1) !important; border-color: #0f766e !important; }
button[data-variant="pills"][data-selected="true"] p { color: #0f766e !important; }
[data-testid="stTextInputRootElement"] { background: #f1f5f9 !important; border-color: #f1f5f9 !important; }
[data-testid="stTextInputRootElement"]:focus-within { border-color: #0f766e !important; box-shadow: 0 0 0 1px #0f766e !important; }
.stButton button p { color: #111827; }
[data-testid="stSpinner"] * { color: #0f766e !important; }
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

# ================================================================== بناء الداتا من الاكسل
# ---------------------------------------------------------------- normalization

_DIAC = re.compile(r"[\u0617-\u061A\u064B-\u0652\u0670\u06D6-\u06ED]")


def norm(s):
    if s is None:
        return ""
    s = str(s)
    s = _DIAC.sub("", s)
    s = s.replace("\u0640", "")
    s = re.sub(r"[أإآٱ]", "ا", s)
    s = s.replace("ى", "ي").replace("ة", "ه")
    s = s.replace("\u200f", "").replace("\u200e", "")
    s = re.sub(r"\s+", " ", s)
    return s.strip().lower()


def txt(v):
    """قيمة الخلية كنص نضيف، أو '' لو فاضية."""
    if v is None:
        return ""
    if isinstance(v, float) and v == int(v):
        v = int(v)
    s = str(v).replace("\u200f", "").replace("\u200e", "").strip()
    if s.lower() in ("none", "nan"):
        return ""
    return s


# ---------------------------------------------------------------- header mapping

# كل حقل: (الاسم القانوني، كلمات مفتاحية في الهيدر)
TABLE_FIELDS = {
    "parts": [
        ("client", ["العميل"]),
        ("part_name", ["اسم الجزء", "اسم القطعه"]),
        ("part_code", ["كود المنتج", "كود الجزء"]),
        ("mold_code", ["كود الاسطمبه"]),
        ("resin_code", ["كود الخامه"]),
        ("mold_exists", ["موجوده في شيت الاسطمبات"]),
        ("resin_exists", ["موجوده في شيت الخامات"]),
        ("resin_type", ["نوع الخامه"]),
    ],
    "machines": [
        ("machine_no", ["رقم الماكينه", "رقم المكنه"]),
        ("model", ["الموديل"]),
        ("place", ["المكان"]),
        ("status", ["الحاله"]),
        ("clamp_ton", ["قوه الغلق"]),
        ("power_kw", ["القدره"]),
        ("year", ["سنه التصنيع"]),
        ("serial", ["رقم التسلسل"]),
        ("tiebar_h", ["التيبار افقي"]),
        ("tiebar_v", ["التيبار رايسي", "التيبار راسي"]),
        ("max_opening", ["مسافه فتح"]),
        ("min_mold_thick", ["اقل سمك"]),
        ("max_mold_thick", ["اقصي سمك", "اقصى سمك"]),
        ("cooling_conn", ["وصلات التبريد"]),
        ("ejector", ["الطارد"]),
        ("screw_dia", ["الفرن", "اللولب"]),
        ("shot_weight", ["وزن حقنه"]),
        ("dryers", ["المجففات"]),
        ("hopper", ["القادوس"]),
        ("robot_type", ["نوع الروبوت"]),
        ("robot_year", ["سنه الروبوت"]),
        ("robot_no", ["رقم الروبوت"]),
        ("notes", ["ملاحظات"]),
    ],
    "molds": [
        ("client", ["العميل"]),
        ("mold_code", ["كود الاسطمبه"]),
        ("length_cm", ["طول"]),
        ("width_cm", ["عرض"]),
        ("height_cm", ["ارتفاع"]),
        ("plugs", ["plugs"]),
        ("heaters", ["سخانات"]),
        ("heater_type", ["نوع السخان"]),
        ("valves", ["بلوف"]),
        ("valve_type", ["نوع البلوف"]),
        ("in_conn", ["وصلات داخله"]),
        ("chillers", ["الثلاجات"]),
        ("in_dia", ["قطر داخله"]),
        ("out_conn", ["وصلات خارجه"]),
        ("out_dia", ["قطر خارجه"]),
        ("ejector_pins", ["طواريد"]),
        ("oil_needle", ["نبل الزيت"]),
        ("hose_len", ["طول الخرطوم"]),
        ("flange_dia", ["الفلانشه"]),
        ("sensor", ["حساس"]),
        ("nozzle_r", ["Nozzle"]),
        ("notes", ["ملاحظات"]),
    ],
    "resins": [
        ("resin_code", ["كود الخامه"]),
        ("resin_type", ["النوع"]),
        ("dry_hours", ["زمن التجفيف"]),
        ("dry_temp", ["حراره التجفيف"]),
        ("scrap_pct", ["scrap"]),
        ("mixing", ["الخلط"]),
        ("mb_code", ["كود الماستر باتش"]),
        ("mb_color", ["لون الماستر باتش"]),
        ("mb_pct", ["نسبه الماستر باتش"]),
        ("mix_code", ["كود الخلطه"]),
    ],
    "mixes": [
        ("mix_code", ["كود الخلطه"]),
        ("resin_code", ["كود الخامه"]),
        ("resin_type", ["نوع الخامه"]),
        ("mixing", ["الخلط"]),
        ("mb_code", ["كود الماستر باتش"]),
        ("mb_color", ["لون الماستر باتش"]),
        ("mb_pct", ["نسبه الماستر باتش"]),
        ("scrap_pct", ["scrap"]),
        ("dry_hours", ["زمن التجفيف"]),
        ("dry_temp", ["حراره التجفيف"]),
        ("source_row", ["سطر الخامات"]),
    ],
}

SOP_STEP_FIELDS = [
    ("tool", ["الادوات"]),
    ("text", ["الخطوات"]),
    ("time", ["الزمن"]),
    ("seq", ["التسلسل"]),
    ("notes", ["ملاحظات"]),
    ("applies_to", ["ينطبق علي", "ينطبق على"]),
]

SOP_SHEETS = [
    ("SOP MOLD", "اسطمبة"),
    ("SOP RESIN", "خامة"),
    ("SOP LUBRICATION", "تشحيم"),
    ("SOP CHILLER", "شيلر"),
    ("SOP DRYER", "مجفف"),
    ("SOP COMPRESSOR", "كومبروسر"),
    ("SOP COOLING TOWER", "برج تبريد"),
]


def match_field(header, fields):
    """أطول كلمة مفتاحية هي اللي تكسب، عشان "كود الخلطة" ما تتقراش "الخلط"."""
    h = norm(header)
    if not h:
        return None
    best, best_len = None, -1
    for canon, kws in fields:
        for kw in kws:
            k = norm(kw)
            if k and k in h and len(k) > best_len:
                best, best_len = canon, len(k)
    return best


def find_header_row(ws, fields, max_scan=15):
    """الصف اللي فيه أكبر عدد من عناوين الأعمدة المعروفة."""
    best, best_score = None, 0
    for r in range(1, min(max_scan, ws.max_row) + 1):
        score = 0
        for c in range(1, ws.max_column + 1):
            if match_field(ws.cell(r, c).value, fields):
                score += 1
        if score > best_score:
            best, best_score = r, score
    return best if best_score >= 2 else None


def read_table(ws, fields):
    """يرجع (rows, headers). كل صف: dict بالمفاتيح القانونية + pairs للعرض."""
    hr = find_header_row(ws, fields)
    if hr is None:
        return [], [], None
    colmap = {}       # col -> canon
    headers = []      # (col, header text)
    for c in range(1, ws.max_column + 1):
        raw = txt(ws.cell(hr, c).value)
        if not raw:
            continue
        headers.append((c, raw))
        canon = match_field(raw, fields)
        if canon and canon not in colmap.values():
            colmap[c] = canon
    rows = []
    for r in range(hr + 1, ws.max_row + 1):
        vals = {canon: txt(ws.cell(r, c).value) for c, canon in colmap.items()}
        pairs = [(raw, txt(ws.cell(r, c).value)) for c, raw in headers]
        if not any(v for v in vals.values()):
            continue
        rec = {k: v for k, v in vals.items() if v}
        rec["_row"] = r
        rec["_pairs"] = pairs
        rows.append(rec)
    return rows, headers, hr


# ---------------------------------------------------------------- images

def save_images(ws, slug):
    """يحفظ صور الشيت في assets/sop/<slug>/ ويرجع {row: [paths]}"""
    out_dir = os.path.join(ASSETS, "sop", slug)
    os.makedirs(out_dir, exist_ok=True)
    by_row = {}
    for i, img in enumerate(getattr(ws, "_images", [])):
        try:
            row = img.anchor._from.row + 1
        except Exception:
            continue
        try:
            data = img._data()
        except Exception:
            continue
        path = os.path.join(out_dir, "r%02d_%d.jpg" % (row, i))
        try:
            im = Image.open(BytesIO(data))
            im = im.convert("RGB")
            im.thumbnail((1100, 1100))
            im.save(path, "JPEG", quality=82, optimize=True)
        except Exception:
            # صيغة مش مدعومة (مثلاً EMF) - نحفظها زي ما هي
            ext = (getattr(img, "format", None) or "bin").lower()
            path = os.path.join(out_dir, "r%02d_%d.%s" % (row, i, ext))
            with open(path, "wb") as f:
                f.write(data)
        rel = os.path.relpath(path, ASSETS).replace(os.sep, "/")
        by_row.setdefault(row, []).append(rel)
    return by_row


# ---------------------------------------------------------------- SOP parsing

def find_col(headers, keyword):
    for c, raw in headers:
        if norm(keyword) in norm(raw):
            return c
    return None


def parse_sop(ws, sheet_name, label, slug):
    fields = SOP_STEP_FIELDS
    hr = find_header_row(ws, fields)
    if hr is None:
        return None
    headers = [(c, txt(ws.cell(hr, c).value)) for c in range(1, ws.max_column + 1)]
    headers = [(c, h) for c, h in headers if h]
    images_by_row = save_images(ws, slug)

    # عنوان الشيت: آخر خلية لوحدها فوق الهيدر
    title = ""
    for r in range(1, hr):
        vals = [txt(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        vals = [v for v in vals if v]
        if len(vals) == 1 and len(vals[0]) >= 4 and norm(vals[0]) != "sop":
            title = vals[0]

    if sheet_name == "SOP LUBRICATION":
        return parse_lubrication(ws, hr, headers, images_by_row, sheet_name, label, title)

    steps_col = find_col(headers, "الخطوات")
    if steps_col is None:
        return None
    time_col = find_col(headers, "الزمن")
    tool_col = find_col(headers, "الادوات")
    notes_col = find_col(headers, "ملاحظات")
    applies_col = find_col(headers, "ينطبق")
    seq_col = find_col(headers, "التسلسل")
    img_col = find_col(headers, "الصور")

    time_unit = ""
    for c, h in headers:
        if c == time_col:
            hn = norm(h)
            if "min" in hn:
                time_unit = "دقيقة"
            elif "sec" in hn or "(s)" in hn:
                time_unit = "ثانية"

    # لو مفيش عمود تسلسل، خد العمود اللي على يمين الخطوات لو أرقام
    if seq_col is None:
        cand = steps_col + 1
        nums = [txt(ws.cell(r, cand).value) for r in range(hr + 1, ws.max_row + 1)]
        nums = [n for n in nums if n]
        if nums and all(re.fullmatch(r"\d+", n) for n in nums):
            seq_col = cand

    steps = []
    for r in range(hr + 1, ws.max_row + 1):
        text = txt(ws.cell(r, steps_col).value) if steps_col else ""
        tm = txt(ws.cell(r, time_col).value) if time_col else ""
        if not text and not tm:
            continue
        steps.append({
            "row": r,
            "seq": txt(ws.cell(r, seq_col).value) if seq_col else "",
            "tool": txt(ws.cell(r, tool_col).value) if tool_col else "",
            "text": text,
            "time": tm,
            "time_unit": time_unit,
            "notes": txt(ws.cell(r, notes_col).value) if notes_col else "",
            "images": images_by_row.get(r, []),
            "block": "",
            "machines": [],
        })

    applies = ""
    if applies_col:
        vals = [txt(ws.cell(r, applies_col).value) for r in range(hr + 1, ws.max_row + 1)]
        vals = [v for v in vals if v]
        applies = " / ".join(dict.fromkeys(vals))

    return {
        "sheet": sheet_name,
        "label": label,
        "slug": slug,
        "title": title,
        "columns": [h for _, h in headers],
        "steps": steps,
        "blocks": [],
        "applies_to": applies,
        "machines": extract_machines(applies),
    }


def parse_lubrication(ws, hr, headers, images_by_row, sheet_name, label, title):
    """SOP LUBRICATION: 6 بلوكات جانب بعض، كل بلوك لماكينة."""
    blocks = []
    steps_cols = [c for c, h in headers if norm("الخطوات") in norm(h)]
    for col in steps_cols:
        img_col = col - 1
        block_name = ""
        for r in range(hr - 1, 0, -1):
            v = txt(ws.cell(r, img_col).value)
            if v:
                block_name = v
                break
        # عمود تسلسل اختياري على يمين الخطوات
        cand = col + 1
        nums = [txt(ws.cell(r, cand).value) for r in range(hr + 1, ws.max_row + 1)]
        nums = [n for n in nums if n]
        seq_col = cand if nums and all(re.fullmatch(r"\d+", n) for n in nums) else None

        steps = []
        for r in range(hr + 1, ws.max_row + 1):
            text = txt(ws.cell(r, col).value)
            if not text:
                continue
            steps.append({
                "row": r,
                "seq": txt(ws.cell(r, seq_col).value) if seq_col else "",
                "tool": "",
                "text": text,
                "time": "",
                "time_unit": "",
                "notes": "",
                "images": images_by_row.get(r, []),
                "block": block_name,
                "machines": extract_machines(block_name),
            })
        if steps:
            blocks.append({"name": block_name, "machines": extract_machines(block_name), "steps": steps})

    applies = ""
    applies_col = find_col(headers, "ينطبق")
    if applies_col:
        vals = [txt(ws.cell(r, applies_col).value) for r in range(hr + 1, ws.max_row + 1)]
        vals = [v for v in vals if v]
        applies = " / ".join(dict.fromkeys(vals))

    all_steps = [s for b in blocks for s in b["steps"]]
    return {
        "sheet": sheet_name,
        "label": label,
        "slug": "lubrication",
        "title": title,
        "columns": [h for _, h in headers],
        "steps": all_steps,
        "blocks": blocks,
        "applies_to": applies,
        "machines": sorted({m for b in blocks for m in b["machines"]}),
    }


def extract_machines(s):
    if not s:
        return []
    out = []
    for m in re.findall(r"IN\s*[-_]?\s*(\d+)", str(s), flags=re.I):
        code = "IN %s" % m
        if code not in out:
            out.append(code)
    return out


# ---------------------------------------------------------------- review flags

# تعديلات في الملف ده اتقال عليها "اجتهاد" مش تصحيح مؤكد (شيت التعديلات، عمود "تقدير؟").
# مش بنخفيها، بس بنعلّمها في التطبيق عشان الفني ما ياخدهاش كخطوة معتمدة.
REVIEW_NOTES = [
    {
        "kind": "mold_alias",
        "code": "588137",
        "alias": "S220783",
        "note": "الشيت الأصلي كان فيه سطر منفصل للكود S220783 بنفس مقاسات 588137، واتدمجوا في سطر واحد باجتهاد. محتاج تأكيد إنهم نفس الاسطمبة.",
    },
    {
        "kind": "mold_alias",
        "code": "3040ER0004",
        "alias": "3040ER0006",
        "note": "الشيت الأصلي كان مكتوب فيه 3040ER0006 (مش موجود في شيت الاسطمبات)، واتغيّر لـ3040ER0004 لأنه أقرب كود. محتاج تأكيد.",
    },
    {
        "kind": "mold_alias",
        "code": "D-588236",
        "alias": "588236",
        "note": "الشيت الأصلي كان مكتوب فيه 588236، وشيت الاسطمبات فيه D-588236. اتوحّدوا باجتهاد. محتاج تأكيد.",
    },
    {
        "kind": "mold_alias",
        "code": "MAM660179",
        "alias": "MA660179",
        "note": "الكود في شيت الاسطمبات كان MA660179 ناقص حرف M، واتصلّح باجتهاد. محتاج تأكيد.",
    },
    {
        "kind": "sop_time",
        "sheet": "SOP MOLD",
        "row": 17,
        "note": "زمن تركيب خطوط المياه: الشيت الأصلي كان 120 دقيقة واتغيّر لـ12 باجتهاد. محتاج تأكيد من المصنع.",
    },
]


def apply_flags(recs, sops):
    """يحط الأسماء البديلة على سجلات الاسطمبات ويعلّم الخطوات المشكوك فيها."""
    molds = {m.get("mold_code", ""): m for m in recs["molds"]}
    flags = []
    for f in REVIEW_NOTES:
        if f["kind"] == "mold_alias":
            m = molds.get(f["code"])
            if not m:
                continue
            m.setdefault("aliases", []).append(f["alias"])
            m.setdefault("review_notes", []).append(f["note"])
            flags.append({"where": "اسطمبة " + f["code"], "note": f["note"]})
        elif f["kind"] == "sop_time":
            for s in sops:
                if s["sheet"] != f["sheet"]:
                    continue
                for st in s["steps"]:
                    if st["row"] == f["row"]:
                        st["review_note"] = f["note"]
                        flags.append({"where": "%s خطوة %s" % (f["sheet"], st["seq"] or st["row"]), "note": f["note"]})
    return flags


def build_data():
    if not os.path.exists(XLSX):
        raise FileNotFoundError("مفيش ملف اكسل في %s" % XLSX)
    os.makedirs(DATA_DIR, exist_ok=True)
    os.makedirs(ASSETS, exist_ok=True)
    wb = openpyxl.load_workbook(XLSX, data_only=True)

    recs = {}
    headers = {}
    for key, sheet in [
        ("parts", "Main Data"),
        ("machines", "المكن"),
        ("molds", "الاسطمبات"),
        ("resins", "الخامات"),
        ("mixes", "شيت الخلطات"),
    ]:
        if sheet not in wb.sheetnames:
            recs[key], headers[key] = [], []
            continue
        rows, hdrs, _ = read_table(wb[sheet], TABLE_FIELDS[key])
        recs[key] = rows
        headers[key] = [h for _, h in hdrs]
        print("%-10s %-18s %3d صف" % (key, sheet, len(rows)))

    sops = []
    for sheet, label in SOP_SHEETS:
        if sheet not in wb.sheetnames:
            continue
        slug = {
            "SOP MOLD": "mold",
            "SOP RESIN": "resin",
            "SOP LUBRICATION": "lubrication",
            "SOP CHILLER": "chiller",
            "SOP DRYER": "dryer",
            "SOP COMPRESSOR": "compressor",
            "SOP COOLING TOWER": "cooling_tower",
        }[sheet]
        sop = parse_sop(wb[sheet], sheet, label, slug)
        if sop:
            sops.append(sop)
            print("%-18s %3d خطوة  %2d صورة" % (sheet, len(sop["steps"]),
                  sum(len(s["images"]) for s in sop["steps"])))

    flags = apply_flags(recs, sops)

    with open(XLSX, "rb") as f:
        sha = hashlib.sha256(f.read()).hexdigest()

    data = {
        "built_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "source_file": os.path.basename(XLSX),
        "source_sha256": sha,
        "headers": headers,
        "parts": recs["parts"],
        "machines": recs["machines"],
        "molds": recs["molds"],
        "resins": recs["resins"],
        "mixes": recs["mixes"],
        "sops": sops,
        "review_flags": flags,
    }
    with open(DATA_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    print("\nتم: %s (%.0f KB)" % (DATA_PATH, os.path.getsize(DATA_PATH) / 1024))
    print("صور: %d ملف" % sum(len(fs) for _, _, fs in os.walk(os.path.join(ASSETS, "sop"))))


# ------------------------------------------------------------------ data
def file_sha256(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


@st.cache_resource(show_spinner="جاري تحميل البيانات...")
def load_data():
    """يقرا app_data.json، ولو مش موجود أو الاكسل اتغير، يبنيه من الأول."""
    if not os.path.exists(XLSX):
        st.error("ملف SOP_Workbook_Final.xlsx مش موجود جنب app.py. ارفعه في نفس الفولدر.")
        st.stop()
    need = not os.path.exists(DATA_PATH)
    if not need:
        try:
            with open(DATA_PATH, encoding="utf-8") as f:
                old = json.load(f)
            need = old.get("source_sha256") != file_sha256(XLSX)
        except Exception:
            need = True
    if need:
        build_data()
    with open(DATA_PATH, encoding="utf-8") as f:
        return json.load(f)


# ------------------------------------------------------------------ helpers
def code_key(s):
    return re.sub(r"\s+", "", norm(s))


def esc(v):
    s = html.escape(str(v))
    if s and not re.search(r"[\u0600-\u06FF]", s):
        return '<span dir="ltr" style="unicode-bidi:isolate">%s</span>' % s
    return s


def val_or_unrec(v):
    return esc(v) if v else '<span class="unrec">غير مسجل</span>'


def kv_table(pairs, skip=()):
    rows = []
    for label, v in pairs:
        if label in skip:
            continue
        rows.append("<tr><th>%s</th><td>%s</td></tr>" % (esc(label), val_or_unrec(v)))
    if not rows:
        st.markdown('<div class="info">مفيش بيانات مسجلة.</div>', unsafe_allow_html=True)
        return
    st.markdown('<table class="kv">%s</table>' % "".join(rows), unsafe_allow_html=True)


def blob_of(rec, keys):
    return norm(" ".join(str(rec.get(k, "")) for k in keys))


# ------------------------------------------------------------------ index
TYPE_LABEL = {
    "machine": "ماكينة",
    "mold": "اسطمبة",
    "part": "جزء",
    "resin": "خامة",
    "mix": "خلطة",
    "sop": "SOP",
}
TYPE_ICON = {
    "machine": "🏭",
    "mold": "🧱",
    "part": "📦",
    "resin": "🧪",
    "mix": "⚗️",
    "sop": "📋",
}


@st.cache_resource(show_spinner=False)
def build_index(data):
    items = []
    for m in data["machines"]:
        code = m.get("machine_no", "")
        items.append({
            "type": "machine",
            "key": code,
            "title": code,
            "sub": " · ".join(x for x in [m.get("model"), m.get("place"), m.get("status")] if x),
            "keys": [code, code.replace(" ", "")],
            "blob": blob_of(m, ["model", "place", "serial", "robot_no", "robot_type"]),
        })
    for m in data["molds"]:
        code = m.get("mold_code", "")
        items.append({
            "type": "mold",
            "key": code,
            "title": code,
            "sub": " · ".join(x for x in [m.get("client")] if x),
            "keys": [code] + list(m.get("aliases", [])),
            "blob": blob_of(m, ["client", "notes"]),
        })
    for p in data["parts"]:
        code = p.get("part_code", "")
        items.append({
            "type": "part",
            "key": code + "|" + str(p.get("_row")),
            "title": code,
            "sub": " · ".join(x for x in [p.get("part_name"), p.get("client")] if x),
            "keys": [code, p.get("part_name", "")],
            "blob": blob_of(p, ["client", "mold_code", "resin_code", "resin_type"]),
        })
    for r in data["resins"]:
        code = r.get("resin_code", "")
        items.append({
            "type": "resin",
            "key": r.get("mix_code", ""),
            "title": code,
            "sub": " · ".join(x for x in [r.get("resin_type"), "خلطة " + r.get("mix_code", "")] if x),
            "keys": [code, r.get("mix_code", "")],
            "blob": blob_of(r, ["resin_type", "mb_code", "mb_color"]),
        })
    for x in data["mixes"]:
        items.append({
            "type": "mix",
            "key": x.get("mix_code", ""),
            "title": x.get("mix_code", ""),
            "sub": " · ".join(y for y in [x.get("resin_code"), x.get("resin_type")] if y),
            "keys": [x.get("mix_code", "")],
            "blob": blob_of(x, ["resin_code", "resin_type", "mb_code", "mb_color"]),
        })
    for s in data["sops"]:
        items.append({
            "type": "sop",
            "key": s["sheet"],
            "title": s["sheet"],
            "sub": s.get("title", ""),
            "keys": [s["sheet"], s.get("title", ""), s.get("label", "")],
            "blob": norm(s["sheet"] + " " + s.get("title", "") + " " + s.get("applies_to", "")),
        })
    return items


def search(items, query, limit_per_type=8):
    qn = norm(query)
    if not qn:
        return {}
    qc = qn.replace(" ", "")
    scored = []
    for it in items:
        keys = [norm(k) for k in it["keys"] if k]
        best = 0
        for k in keys:
            kc = k.replace(" ", "")
            if k == qn or kc == qc:
                best = max(best, 100)
            elif k.startswith(qn) or kc.startswith(qc):
                best = max(best, 80)
            elif qn in k or (len(qc) > 2 and qc in kc):
                best = max(best, 60)
        if not best and len(qn) >= 2 and qn in it["blob"]:
            best = 35
        if best:
            scored.append((best, it))
    scored.sort(key=lambda x: (-x[0], TYPE_LABEL[x[1]["type"]], x[1]["title"]))
    out = {}
    for score, it in scored:
        out.setdefault(it["type"], []).append(it)
    return out


# ------------------------------------------------------------------ links
@st.cache_resource(show_spinner=False)
def build_links(data):
    alias = {}
    molds = {}
    for m in data["molds"]:
        molds[code_key(m.get("mold_code", ""))] = m
        for a in m.get("aliases", []):
            alias[code_key(a)] = code_key(m.get("mold_code", ""))
    parts_by_mold, parts_by_resin = {}, {}
    for p in data["parts"]:
        mk = code_key(p.get("mold_code", ""))
        mk = alias.get(mk, mk)
        parts_by_mold.setdefault(mk, []).append(p)
        rk = code_key(p.get("resin_code", ""))
        parts_by_resin.setdefault(rk, []).append(p)
    resins_by_code = {}
    for r in data["resins"]:
        resins_by_code.setdefault(code_key(r.get("resin_code", "")), []).append(r)
    mixes = {x.get("mix_code", ""): x for x in data["mixes"]}
    machines = {m.get("machine_no", ""): m for m in data["machines"]}
    return {
        "alias": alias,
        "molds": molds,
        "parts_by_mold": parts_by_mold,
        "parts_by_resin": parts_by_resin,
        "resins_by_code": resins_by_code,
        "mixes": mixes,
        "machines": machines,
    }


# ------------------------------------------------------------------ nav helpers
def go(kind, key):
    st.session_state["rec"] = {"kind": kind, "key": key}
    st.session_state["q"] = ""
    try:
        st.query_params["r"] = "%s:%s" % (kind, key)
    except Exception:
        pass


def back():
    st.session_state.pop("rec", None)
    try:
        st.query_params.pop("r", None)
    except Exception:
        pass


def nav_button(label, kind, key, k):
    st.button(label, key=k, on_click=go, args=(kind, key), width="stretch")


def open_record(kind, key):
    go(kind, key)


# ------------------------------------------------------------------ renderers
def render_machine(data, links, m):
    code = m.get("machine_no", "")
    st.markdown('<div class="rec-title">ماكينة %s</div>' % esc(code), unsafe_allow_html=True)
    chips = []
    if m.get("model"):
        chips.append('<span class="chip">%s</span>' % esc(m["model"]))
    if m.get("status"):
        cls = "ok" if norm(m["status"]) in ("يعمل", "شغال") else "bad"
        chips.append('<span class="chip %s">%s</span>' % (cls, esc(m["status"])))
    if m.get("place"):
        chips.append('<span class="chip">%s</span>' % esc(m["place"]))
    if m.get("clamp_ton"):
        chips.append('<span class="chip">%s طن</span>' % esc(m["clamp_ton"]))
    st.markdown("".join(chips), unsafe_allow_html=True)

    st.markdown('<div class="sec">مواصفات الماكينة</div>', unsafe_allow_html=True)
    kv_table(m.get("_pairs", []), skip=("ملاحظات / تصحيحات", "ملاحظات"))

    notes = [v for k, v in m.get("_pairs", []) if k.startswith("ملاحظات") and v]
    if notes:
        with st.expander("ملاحظات مكتوبة في الشيت"):
            for n in notes:
                st.markdown("- " + esc(n), unsafe_allow_html=True)

    st.markdown('<div class="sec">SOPs مرتبطة بالماكينة</div>', unsafe_allow_html=True)
    linked = [s for s in data["sops"] if code in s.get("machines", [])]
    if linked:
        for s in linked:
            nav_button("📋 %s — %s" % (s["sheet"], s.get("title") or s.get("label", "")), "sop", s["sheet"], "sop_" + code + s["sheet"])
    else:
        st.markdown('<div class="info">مفيش SOP مسجل على الماكينة دي بالتحديد في الشيت.</div>', unsafe_allow_html=True)

    general = [s for s in data["sops"] if not s.get("machines")]
    if general:
        st.markdown('<div class="sec">SOPs عامة (الشيت مش بيحدد ماكينة)</div>', unsafe_allow_html=True)
        for s in general:
            nav_button("📋 %s — %s" % (s["sheet"], s.get("title") or s.get("label", "")), "sop", s["sheet"], "gsop_" + code + s["sheet"])


def render_mold(data, links, m):
    code = m.get("mold_code", "")
    st.markdown('<div class="rec-title">اسطمبة %s</div>' % esc(code), unsafe_allow_html=True)
    chips = []
    if m.get("client"):
        chips.append('<span class="chip">%s</span>' % esc(m["client"]))
    for a in m.get("aliases", []):
        chips.append('<span class="chip warn">كود بديل: %s</span>' % esc(a))
    st.markdown("".join(chips), unsafe_allow_html=True)

    for note in m.get("review_notes", []):
        st.markdown('<div class="warnbox">⚠ %s</div>' % esc(note), unsafe_allow_html=True)

    st.markdown('<div class="sec">مواصفات الاسطمبة</div>', unsafe_allow_html=True)
    kv_table(m.get("_pairs", []))

    mk = code_key(code)
    parts = links["parts_by_mold"].get(mk, [])
    st.markdown('<div class="sec">الأجزاء اللي بتتعمل على الاسطمبة (%d)</div>' % len(parts), unsafe_allow_html=True)
    if parts:
        for p in parts:
            nav_button("📦 %s — %s" % (p.get("part_code", ""), p.get("part_name", "")), "part",
                       p.get("part_code", "") + "|" + str(p.get("_row")), "p_" + str(p.get("_row")) + mk)
    else:
        st.markdown('<div class="info">مفيش أجزاء مربوطة بالكود ده في شيت Main Data.</div>', unsafe_allow_html=True)

    st.markdown('<div class="sec">المكن اللي بيشغّل الاسطمبة</div>', unsafe_allow_html=True)
    st.markdown('<div class="info">غير مسجل — الشيت مفيش فيه جدول بيربط الاسطمبة بالماكينة. '
                'لو عايز، نضيف عمود "الماكينات اللي بتشغلها" في شيت الاسطمبات.</div>', unsafe_allow_html=True)

    st.markdown('<div class="sec">SOP التركيب</div>', unsafe_allow_html=True)
    for s in data["sops"]:
        if s["sheet"] == "SOP MOLD":
            nav_button("📋 %s — %s" % (s["sheet"], s.get("title", "")), "sop", s["sheet"], "sopmold_" + code)


def render_part(data, links, p):
    code = p.get("part_code", "")
    st.markdown('<div class="rec-title">جزء %s</div>' % esc(code), unsafe_allow_html=True)
    st.markdown('<div style="font-size:1.05rem;color:#334155;margin-bottom:6px">%s</div>' % esc(p.get("part_name", "")), unsafe_allow_html=True)
    chips = []
    if p.get("client"):
        chips.append('<span class="chip">%s</span>' % esc(p["client"]))
    if p.get("resin_type"):
        chips.append('<span class="chip">%s</span>' % esc(p["resin_type"]))
    st.markdown("".join(chips), unsafe_allow_html=True)

    st.markdown('<div class="sec">بيانات الجزء</div>', unsafe_allow_html=True)
    kv_table(p.get("_pairs", []))

    # الاسطمبة
    st.markdown('<div class="sec">الاسطمبة</div>', unsafe_allow_html=True)
    mk = code_key(p.get("mold_code", ""))
    mk = links["alias"].get(mk, mk)
    mold = links["molds"].get(mk)
    if mold:
        nav_button("🧱 %s — %s" % (mold.get("mold_code", ""), mold.get("client", "")), "mold", mold.get("mold_code", ""), "pm_" + str(p.get("_row")))
    else:
        st.markdown('<div class="info">كود الاسطمبة <b>%s</b> مش موجود في شيت الاسطمبات (الشيت نفسه معلّم عليه "لا").</div>'
                    % esc(p.get("mold_code", "")), unsafe_allow_html=True)

    # الخامة
    st.markdown('<div class="sec">الخامة والخلطة</div>', unsafe_allow_html=True)
    rk = code_key(p.get("resin_code", ""))
    rows = links["resins_by_code"].get(rk, [])
    if len(rows) > 1:
        st.markdown('<div class="warnbox">كود الخامة <b dir="ltr">%s</b> متكرر في %d سطر في شيت الخامات، وكل سطر ليه كود خلطة مختلف. '
                    'الشيت مش بيقول أنهي خلطة للجزء ده بالتحديد.</div>' % (esc(p.get("resin_code", "")), len(rows)),
                    unsafe_allow_html=True)
    if rows:
        for r in rows:
            nav_button("🧪 %s — خلطة %s" % (r.get("resin_code", ""), r.get("mix_code", "")), "resin",
                       r.get("mix_code", ""), "pr_%s_%s" % (p.get("_row"), r.get("mix_code")))
    else:
        st.markdown('<div class="info">كود الخامة <b>%s</b> مش موجود في شيت الخامات (الشيت نفسه معلّم عليه "لا").</div>'
                    % esc(p.get("resin_code", "")), unsafe_allow_html=True)


def render_resin(data, links, r):
    code = r.get("resin_code", "")
    st.markdown('<div class="rec-title">خامة %s</div>' % esc(code), unsafe_allow_html=True)
    st.markdown('<div style="font-size:1rem;color:#334155;margin-bottom:6px">%s · خلطة %s</div>'
                % (esc(r.get("resin_type", "")), esc(r.get("mix_code", ""))), unsafe_allow_html=True)

    st.markdown('<div class="sec">بيانات الخامة</div>', unsafe_allow_html=True)
    kv_table(r.get("_pairs", []))

    st.markdown('<div class="sec">الخلطة</div>', unsafe_allow_html=True)
    nav_button("⚗️ %s" % r.get("mix_code", ""), "mix", r.get("mix_code", ""), "rm_" + r.get("mix_code", ""))

    same = links["resins_by_code"].get(code_key(code), [])
    if len(same) > 1:
        st.markdown('<div class="info">الكود ده متكرر في %d سطر في شيت الخامات، وكل سطر ليه كود خلطة مختلف. '
                    'انت شايف سطر <b>%s</b>.</div>' % (len(same), esc(r.get("mix_code", ""))), unsafe_allow_html=True)

    parts = links["parts_by_resin"].get(code_key(code), [])
    st.markdown('<div class="sec">أجزاء بتستخدم الخامة دي (%d)</div>' % len(parts), unsafe_allow_html=True)
    if not parts:
        st.markdown('<div class="info">مفيش أجزاء مربوطة بالكود ده في شيت Main Data.</div>', unsafe_allow_html=True)
    for p in parts[:25]:
        nav_button("📦 %s — %s" % (p.get("part_code", ""), p.get("part_name", "")), "part",
                   p.get("part_code", "") + "|" + str(p.get("_row")), "rp_" + str(p.get("_row")) + code_key(code)[:8])
    if len(parts) > 25:
        st.caption("وفي %d جزء كمان." % (len(parts) - 25))


def render_mix(data, links, x):
    st.markdown('<div class="rec-title">خلطة %s</div>' % esc(x.get("mix_code", "")), unsafe_allow_html=True)
    st.markdown('<div class="sec">بيانات الخلطة</div>', unsafe_allow_html=True)
    kv_table(x.get("_pairs", []))

    st.markdown('<div class="sec">الخامة</div>', unsafe_allow_html=True)
    rows = links["resins_by_code"].get(code_key(x.get("resin_code", "")), [])
    match = [r for r in rows if r.get("mix_code") == x.get("mix_code")]
    if match:
        r = match[0]
        nav_button("🧪 %s" % r.get("resin_code", ""), "resin", r.get("mix_code", ""), "mr_" + x.get("mix_code", ""))
        parts = links["parts_by_resin"].get(code_key(x.get("resin_code", "")), [])
        st.markdown('<div class="sec">أجزاء بتستخدم الخلطة دي (%d)</div>' % len(parts), unsafe_allow_html=True)
        for p in parts[:25]:
            nav_button("📦 %s — %s" % (p.get("part_code", ""), p.get("part_name", "")), "part",
                       p.get("part_code", "") + "|" + str(p.get("_row")), "mp_" + str(p.get("_row")) + x.get("mix_code", ""))


def render_sop(data, s):
    st.markdown('<div class="rec-title">%s</div>' % esc(s["sheet"]), unsafe_allow_html=True)
    if s.get("title"):
        st.markdown('<div style="font-size:1.05rem;color:#334155;margin-bottom:8px">%s</div>' % esc(s["title"]), unsafe_allow_html=True)

    if s.get("machines"):
        chips = "".join('<span class="chip">%s</span>' % esc(m) for m in s["machines"])
        st.markdown('<div class="sec">ينطبق على</div>' + chips, unsafe_allow_html=True)
    else:
        st.markdown('<div class="sec">ينطبق على</div><div class="info">غير مسجل — الشيت مش بيحدد ماكينة أو اسطمبة معينة. '
                    'ده مش معناه إنه ينطبق على الكل.</div>', unsafe_allow_html=True)

    flagged = [x for x in s["steps"] if x.get("review_note")]
    if flagged:
        notes = "".join("<div>• خطوة %s: %s</div>" % (esc(x.get("seq") or x["row"]), esc(x["review_note"])) for x in flagged)
        st.markdown('<div class="warnbox">⚠ <b>خطوات محتاجة تأكيد</b> (قيم اتعدلت باجتهاد ومحتاجة موافقة المصنع):%s</div>' % notes,
                    unsafe_allow_html=True)

    steps = s["steps"]
    if s.get("blocks"):
        names = [b["name"] for b in s["blocks"]]
        pick = st.selectbox("البلوك", names, index=0, key="blk_" + s["sheet"])
        block = next((b for b in s["blocks"] if b["name"] == pick), None)
        steps = block["steps"] if block else steps

    total = 0.0
    for x in steps:
        try:
            total += float(str(x.get("time", "")).replace(",", "."))
        except ValueError:
            pass

    head = "الخطوات (%d)" % len(steps)
    if total > 0:
        head += " — إجمالي الزمن المسجل %.2f" % total
    st.markdown('<div class="sec">%s</div>' % head, unsafe_allow_html=True)

    if not any(x.get("images") for x in steps):
        st.caption("الشيت ده مفيش فيه صور.")

    for i, x in enumerate(steps, 1):
        seq = x.get("seq") or str(i)
        top = ['<span class="step-no">%s</span>' % esc(seq)]
        if x.get("time"):
            top.append('<span class="step-time">%s %s</span>' % (esc(x["time"]), esc(x.get("time_unit", ""))))
        if x.get("tool"):
            top.append('<span class="step-tool">%s</span>' % esc(x["tool"]))
        body = '<div class="step"><div class="top">%s</div><div class="tx">%s</div>' % ("".join(top), esc(x.get("text", "")))
        if x.get("notes"):
            body += '<div class="nt">ملاحظة: %s</div>' % esc(x["notes"])
        if x.get("review_note"):
            body += '<div class="nt">⚠ %s</div>' % esc(x["review_note"])
        body += "</div>"
        st.markdown(body, unsafe_allow_html=True)
        for img in x.get("images", []):
            p = os.path.join(ASSETS, img)
            if os.path.exists(p):
                st.image(p, width="stretch")


def render_record(data, links):
    rec = st.session_state.get("rec")
    if not rec:
        return
    st.button("→ رجوع", key="back", on_click=back, width="stretch")
    kind, key = rec["kind"], rec["key"]
    if kind == "machine":
        m = links["machines"].get(key)
        if m:
            render_machine(data, links, m)
        else:
            st.warning("مش لاقي الماكينة دي.")
    elif kind == "mold":
        m = links["molds"].get(code_key(key))
        if m:
            render_mold(data, links, m)
        else:
            st.warning("مش لاقي الاسطمبة دي.")
    elif kind == "part":
        p = next((x for x in data["parts"] if x.get("part_code", "") + "|" + str(x.get("_row")) == key), None)
        if p:
            render_part(data, links, p)
        else:
            st.warning("مش لاقي الجزء ده.")
    elif kind == "resin":
        r = next((x for x in data["resins"] if x.get("mix_code") == key), None)
        if r:
            render_resin(data, links, r)
        else:
            st.warning("مش لاقي الخامة دي.")
    elif kind == "mix":
        x = links["mixes"].get(key)
        if x:
            render_mix(data, links, x)
        else:
            st.warning("مش لاقي الخلطة دي.")
    elif kind == "sop":
        s = next((x for x in data["sops"] if x["sheet"] == key), None)
        if s:
            render_sop(data, s)
        else:
            st.warning("مش لاقي الـSOP ده.")


# ------------------------------------------------------------------ list views
def filter_rows(rows, keys, q):
    qn = norm(q)
    if not qn:
        return rows
    return [r for r in rows if qn in blob_of(r, keys)]


def view_machines(data, links):
    q = st.text_input("تصفية", key="f_mach", placeholder="اكتب موديل أو مكان أو حالة", label_visibility="collapsed")
    rows = filter_rows(data["machines"], ["machine_no", "model", "place", "status", "serial"], q)
    st.caption("%d ماكينة" % len(rows))
    for m in rows:
        label = "🏭 %s — %s · %s · %s طن" % (m.get("machine_no", ""), m.get("model", "غير مسجل"),
                                          m.get("status", ""), m.get("clamp_ton", "?"))
        nav_button(label, "machine", m.get("machine_no", ""), "lm_" + str(m.get("_row")))


def view_molds(data, links):
    q = st.text_input("تصفية", key="f_mold", placeholder="اكتب كود اسطمبة أو عميل", label_visibility="collapsed")
    rows = filter_rows(data["molds"], ["mold_code", "client"], q)
    st.caption("%d اسطمبة" % len(rows))
    for m in rows:
        parts = len(links["parts_by_mold"].get(code_key(m.get("mold_code", "")), []))
        label = "🧱 %s — %s · %d جزء" % (m.get("mold_code", ""), m.get("client", "غير مسجل"), parts)
        nav_button(label, "mold", m.get("mold_code", ""), "lo_" + str(m.get("_row")))


def view_parts(data, links):
    q = st.text_input("تصفية", key="f_part", placeholder="اكتب كود منتج أو اسم جزء أو عميل", label_visibility="collapsed")
    rows = filter_rows(data["parts"], ["part_code", "part_name", "client", "mold_code", "resin_code"], q)
    st.caption("%d جزء" % len(rows))
    for p in rows:
        label = "📦 %s — %s · %s" % (p.get("part_code", ""), p.get("part_name", "غير مسجل"), p.get("client", ""))
        nav_button(label, "part", p.get("part_code", "") + "|" + str(p.get("_row")), "lp_" + str(p.get("_row")))


def view_resins(data, links):
    q = st.text_input("تصفية", key="f_res", placeholder="اكتب كود خامة أو نوع أو كود خلطة", label_visibility="collapsed")
    rows = filter_rows(data["resins"], ["resin_code", "resin_type", "mix_code", "mb_code", "mb_color"], q)
    st.caption("%d سطر خامة" % len(rows))
    for r in rows:
        label = "🧪 %s — %s · خلطة %s" % (r.get("resin_code", ""), r.get("resin_type", "غير مسجل"), r.get("mix_code", ""))
        nav_button(label, "resin", r.get("mix_code", ""), "lr_" + r.get("mix_code", ""))


def view_mixes(data, links):
    q = st.text_input("تصفية", key="f_mix", placeholder="اكتب كود خلطة أو كود خامة", label_visibility="collapsed")
    rows = filter_rows(data["mixes"], ["mix_code", "resin_code", "resin_type", "mb_code", "mb_color"], q)
    st.caption("%d خلطة" % len(rows))
    for x in rows:
        label = "⚗️ %s — %s · %s" % (x.get("mix_code", ""), x.get("resin_code", "غير مسجل"), x.get("resin_type", ""))
        nav_button(label, "mix", x.get("mix_code", ""), "lx_" + x.get("mix_code", ""))


def view_sops(data, links):
    for s in data["sops"]:
        nav_button("📋 %s — %s" % (s["sheet"], s.get("title") or s.get("label", "")), "sop", s["sheet"], "ls_" + s["sheet"])


# ------------------------------------------------------------------ main
def main():
    # روابط قابلة للمشاركة: ?r=machine:IN 34  و  ?q=588137
    try:
        if not st.session_state.get("rec") and st.query_params.get("r"):
            v = str(st.query_params["r"])
            if ":" in v:
                k, key = v.split(":", 1)
                st.session_state["rec"] = {"kind": k, "key": key}
        if "q" not in st.session_state and st.query_params.get("q"):
            st.session_state["q"] = str(st.query_params["q"])
    except Exception:
        pass

    data = load_data()
    links = build_links(data)
    items = build_index(data)

    st.markdown(
        '<div class="hdr"><div class="t">دليل المصنع</div>'
        '<div class="sub">بحث سريع في المكن والاسطمبات والأجزاء والخامات والخلطات والـSOP — للعرض بس</div></div>',
        unsafe_allow_html=True,
    )

    q = st.text_input("بحث", key="q", label_visibility="collapsed",
                      placeholder="اكتب كود أو اسم — مثال: IN 34")

    rec = st.session_state.get("rec")

    if q and q.strip():
        results = search(items, q)
        if not results:
            st.markdown('<div class="info">مفيش نتيجة لـ "<b>%s</b>". جرّب كود تاني، أو شوف القوايم من تحت.</div>' % esc(q),
                        unsafe_allow_html=True)
        else:
            total = sum(len(v) for v in results.values())
            st.caption("%d نتيجة" % total)
            for kind in ["machine", "mold", "part", "resin", "mix", "sop"]:
                rows = results.get(kind, [])
                if not rows:
                    continue
                st.markdown('<div class="sec">%s %s (%d)</div>' % (TYPE_ICON[kind], TYPE_LABEL[kind], len(rows)),
                            unsafe_allow_html=True)
                for i, it in enumerate(rows[:8]):
                    label = "%s %s" % (TYPE_ICON[kind], it["title"])
                    if it["sub"]:
                        label += " — " + it["sub"]
                    nav_button(label, kind, it["key"], "sr_%s_%s_%d" % (kind, str(it["key"])[:20], i))
                if len(rows) > 8:
                    st.caption("وفي %d نتيجة كمان — ضيّق البحث شوية." % (len(rows) - 8))
        return

    if rec:
        render_record(data, links)
        return

    sel = st.pills("القسم", ["بحث", "مكن", "اسطمبات", "أجزاء", "خامات", "خلطات", "SOP"],
                    default="بحث", label_visibility="collapsed", key="sec") or "بحث"

    if sel == "بحث":
        st.markdown('<div class="info">اكتب في خانة البحث فوق: رقم ماكينة زي <b dir="ltr">IN 34</b>، كود اسطمبة زي <b dir="ltr">588137</b>، '
                    'كود منتج، كود خامة أو اسم نوعها، كود خلطة زي <b dir="ltr" style="white-space:nowrap">MX-001</b>، أو اسم SOP.</div>',
                    unsafe_allow_html=True)
        counts = [("مكن", len(data["machines"])), ("اسطمبات", len(data["molds"])), ("أجزاء", len(data["parts"])),
                  ("خامات", len(data["resins"])), ("خلطات", len(data["mixes"])), ("SOP", len(data["sops"]))]
        st.markdown("".join('<span class="chip">%s: %d</span>' % (esc(k), v) for k, v in counts), unsafe_allow_html=True)
        st.markdown('<div class="sec">أمثلة سريعة</div>', unsafe_allow_html=True)
        p_ex = next((x for x in data["parts"] if x.get("part_code") == "5880850100"), None)
        p_key = (p_ex.get("part_code") + "|" + str(p_ex.get("_row"))) if p_ex else ""
        ex = [("\U0001F3ED ماكينة IN 34", "machine", "IN 34"), ("\U0001F9F1 اسطمبة 588137", "mold", "588137"),
              ("\U0001F4E6 جزء 5880850100", "part", p_key), ("\U0001F4CB SOP MOLD", "sop", "SOP MOLD")]
        c1, c2 = st.columns(2)
        for i, (label, kind, key) in enumerate(ex):
            with (c1 if i % 2 == 0 else c2):
                nav_button(label, kind, key, "ex_%s%d" % (kind, i))
        flagged = data.get("review_flags", [])
        if flagged:
            with st.expander("⚠ تعديلات محتاجة تأكيد من محمد (%d)" % len(flagged)):
                for f in flagged:
                    st.markdown("- **%s**: %s" % (esc(f["where"]), esc(f["note"])), unsafe_allow_html=True)
    elif sel == "مكن":
        view_machines(data, links)
    elif sel == "اسطمبات":
        view_molds(data, links)
    elif sel == "أجزاء":
        view_parts(data, links)
    elif sel == "خامات":
        view_resins(data, links)
    elif sel == "خلطات":
        view_mixes(data, links)
    elif sel == "SOP":
        view_sops(data, links)

    st.markdown('<div style="margin-top:28px;color:#9ca3af;font-size:.8rem;text-align:right">'
                'البيانات من ملف <span dir="ltr">%s</span> — آخر بناء <span dir="ltr">%s</span></div>'
                % (esc(data.get("source_file", "")), esc(data.get("built_at", ""))), unsafe_allow_html=True)


def _running_in_streamlit():
    try:
        return bool(st.runtime.exists())
    except Exception:
        return False


if _running_in_streamlit():
    main()
elif __name__ == "__main__":
    build_data()
