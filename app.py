#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
دليل المصنع — تطبيق بحث للفنيين (Streamlit).

ملف واحد بس: بيقرا SOP_Workbook_Final.xlsx اللي جنبه، ويطلع منه الداتا وصور الـSOP
على أول تشغيل (data/app_data.json + assets/). مفيش تعديل ومفيش تسجيل دخول: عرض وبحث بس.

تشغيل:  streamlit run app.py
بناء الداتا من غير واجهة:  python app.py
"""
import base64
import hashlib
import hmac
import html
import json
import os
import tempfile
import time
import zipfile
import re
import urllib.error
import urllib.parse
import urllib.request
import warnings
from datetime import datetime
from io import BytesIO

import streamlit as st

warnings.filterwarnings("ignore")

# ------------------------------------------------------------------ أرقام إنجليزي
_AR_DIGITS = {ord(c): str(i) for i, c in enumerate("٠١٢٣٤٥٦٧٨٩")}
_AR_DIGITS.update({ord(c): str(i) for i, c in enumerate("۰۱۲۳۴۵۶۷۸۹")})
_AR_DIGITS.update({0x066B: ".", 0x066C: ","})


def _en_digits(v):
    """أرقام عربية (٠١٢٣) أو فارسية (۰۱۲۳) → إنجليزي (0123)، والفاصلة العشرية العربية → نقطة.
    أي رقم داخل من المستخدم بيتحول قبل الحفظ وقبل أي مقارنة، وبيتعرض إنجليزي."""
    if v is None:
        return ""
    return str(v).translate(_AR_DIGITS)


_orig_text_input = st.text_input


def _text_input_en(*a, **k):
    """نفس st.text_input بالظبط، بس القيمة بتتحول لأرقام إنجليزي قبل ما تتخزن."""
    _k = k.get("key")
    if _k and _k in st.session_state:
        _cur = st.session_state.get(_k)
        if isinstance(_cur, str):
            _new = _en_digits(_cur)
            if _new != _cur:
                st.session_state[_k] = _new
    return _orig_text_input(*a, **k)


st.text_input = _text_input_en

import openpyxl
from PIL import Image, ImageDraw

BASE = os.path.dirname(os.path.abspath(__file__))
XLSX = os.path.join(BASE, "SOP_Workbook_Final.xlsx")
SOP_FILE = os.path.join(BASE, "SOP_Sheets.xlsx")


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
_TMP_ROOT = tempfile.gettempdir() if "tempfile" in globals() else "/tmp"
DATA_ROOT = BASE if _writable(BASE) else os.path.join(_TMP_ROOT, "factory_app_data")
DATA_DIR = os.path.join(DATA_ROOT, "data")
DATA_PATH = os.path.join(DATA_DIR, "app_data.json")
ASSETS = os.path.join(DATA_ROOT, "assets")

st.set_page_config(page_title="دليل المصنع", page_icon="🏭", layout="centered")

CSS = """<style>
/* ================= design tokens (من تصميم AI Studio) ================= */
:root{
  --font-ar:'IBM Plex Sans Arabic','Noto Sans Arabic','Segoe UI',Tahoma,Arial,sans-serif;
  --font-mono:'IBM Plex Mono','JetBrains Mono','Cascadia Mono',Consolas,monospace;
  --fs-xs:12px; --fs-sm:14px; --fs-md:16px; --fs-lg:20px; --fs-xl:28px;
  --fw-r:400; --fw-b:700;
  --sp-1:4px; --sp-2:8px; --sp-3:12px; --sp-4:16px; --sp-5:20px; --sp-6:24px;
  --r-sm:6px; --r-md:10px; --r-lg:12px; --r-full:999px; --tap:44px;
  --primary:#142130; --accent:#0E6F82; --accent-h:#0A5868; --accent-s:#E6F2F5; --accent-i:#fff;
  --bg:#F2F5F7; --surf:#fff; --sub:#E9EEF2; --stripe:#F7F9FB; --bd:#D6DEE6; --bds:#B4C0CC;
  --t1:#121C26; --t2:#435364; --t3:#5F7080;
  --ok:#157A3D; --ok-b:#E7F5EC; --ok-d:#B7E0C6;
  --warn:#A35107; --warn-b:#FEF3DF; --warn-d:#F2D091;
  --bad:#B42323; --bad-b:#FDECEC; --bad-d:#F2BABA;
  --sh:0 1px 2px rgba(18,28,38,.06),0 4px 12px rgba(18,28,38,.05);
  --line:#D6DEE6; --muted:#5F7080; --brand:#0E6F82;
}
@media (prefers-color-scheme: dark){
  :root{
    --primary:#0B1117; --accent:#38B2C9; --accent-h:#5BC3D6; --accent-s:#132A32; --accent-i:#081216;
    --bg:#0D131A; --surf:#151E28; --sub:#1D2835; --stripe:#18232E; --bd:#263444; --bds:#394C61;
    --t1:#E7EEF5; --t2:#A9B8C7; --t3:#8496A8;
    --ok:#4ADE80; --ok-b:#12291C; --ok-d:#235235;
    --warn:#FBBF24; --warn-b:#2D220D; --warn-d:#5E4313;
    --bad:#F87171; --bad-b:#2F1518; --bad-d:#61262B;
    --sh:0 1px 2px rgba(0,0,0,.38),0 6px 16px rgba(0,0,0,.30);
    --line:#263444; --muted:#A9B8C7; --brand:#38B2C9;
  }
}

/* ================= أساس ================= */
.stApp{direction:rtl;background:var(--bg);color:var(--t1);font-family:var(--font-ar)}
.block-container{padding-top:.9rem;padding-bottom:3rem;max-width:820px}
[data-testid="stMarkdownContainer"]{text-align:right}
[data-testid="stMarkdownContainer"] p{line-height:1.75;font-size:var(--fs-sm)}
h1,h2,h3,h4{text-align:right!important;color:var(--t1)}
[data-testid="stToolbar"],[data-testid="stDecoration"],#MainMenu,footer{display:none!important}
[data-testid="stCaptionContainer"],[data-testid="stCaptionContainer"] p{text-align:right;color:var(--t3)}
[data-testid="stExpander"]{border:1px solid var(--bd)!important;border-radius:var(--r-lg)!important;background:var(--surf)!important;box-shadow:var(--sh)}
[data-testid="stExpander"] summary p{text-align:right;font-weight:var(--fw-b)}
.mono,.code,.num,.ltr{font-family:var(--font-mono);font-variant-numeric:tabular-nums;direction:ltr;unicode-bidi:isolate}
.code{display:inline-block;font-size:var(--fs-xs);background:var(--sub);padding:2px 6px;border-radius:var(--r-sm)}

/* ================= هيدر الصفحة ================= */
.hdr{background:var(--surf);border:1px solid var(--bd);border-radius:var(--r-lg);box-shadow:var(--sh);padding:16px;margin-bottom:16px}
.hdr .t{color:var(--t1);font-size:var(--fs-xl);font-weight:var(--fw-b);line-height:1.25;margin:0 0 4px}
.hdr .sub{color:var(--t2);font-size:var(--fs-sm);font-weight:var(--fw-r)}
.rec-title{font-size:var(--fs-xl);font-weight:var(--fw-b);color:var(--t1);margin:0;text-align:right}
.sec{font-size:var(--fs-lg);font-weight:var(--fw-b);color:var(--t1);margin:20px 0 10px;padding:0;border:0}
.sub{font-size:var(--fs-md);font-weight:var(--fw-b);color:var(--accent);margin:14px 0 4px}

/* ================= تنبيهات وكروت ================= */
.info{background:var(--surf);border:1px solid var(--bd);border-radius:var(--r-lg);color:var(--t2);
      padding:12px 16px;margin:8px 0 14px;font-size:var(--fs-sm);line-height:1.8;box-shadow:var(--sh)}
.warnbox{background:var(--warn-b);border:1px solid var(--warn-d);border-radius:var(--r-lg);color:var(--t2);
      padding:12px 16px;margin:8px 0 14px;font-size:var(--fs-sm);line-height:1.8}
.warnbox b,.warnbox strong{color:var(--warn)}
.unrec{color:var(--t3);font-size:var(--fs-sm)}

/* ================= شرائح ================= */
.chip{display:inline-flex;align-items:center;gap:5px;padding:4px 10px;border-radius:var(--r-sm);
      font-size:var(--fs-xs);font-weight:var(--fw-b);white-space:nowrap;border:1px solid var(--bd);
      background:var(--sub);color:var(--t2);margin:0 0 5px 6px}
.chip.ok{background:var(--ok-b);color:var(--ok);border-color:var(--ok-d)}
.chip.bad{background:var(--bad-b);color:var(--bad);border-color:var(--bad-d)}
.chip.warn{background:var(--warn-b);color:var(--warn);border-color:var(--warn-d)}

/* ================= خطوات SOP ================= */
.step{border:1px solid var(--bd);border-radius:var(--r-lg);padding:12px 16px;margin-bottom:10px;background:var(--surf);box-shadow:var(--sh)}
.step .top{display:flex;gap:8px;align-items:center;margin-bottom:6px;flex-wrap:wrap}
.step-no{display:inline-flex;min-width:32px;height:32px;border-radius:var(--r-sm);background:var(--accent);
      color:var(--accent-i);align-items:center;justify-content:center;font-weight:var(--fw-b);font-family:var(--font-mono)}
.step-time{background:var(--sub);border-radius:var(--r-sm);padding:2px 8px;font-size:var(--fs-xs);color:var(--t2)}
.step-tool{background:var(--sub);border-radius:var(--r-sm);padding:2px 8px;font-size:var(--fs-xs);color:var(--t2)}
.step .tx{font-size:var(--fs-md);color:var(--t1);line-height:1.9}
.step .nt{font-size:var(--fs-xs);color:var(--t3);margin-top:4px}

/* ================= جداول ================= */
table.kv{width:100%;border-collapse:collapse;margin:.2rem 0 1rem;font-size:var(--fs-sm);
      border:1px solid var(--bd);border-radius:var(--r-lg);overflow:hidden;background:var(--surf)}
table.kv th{text-align:right;width:46%;font-weight:var(--fw-b);color:var(--t2);background:var(--sub);
      padding:10px 12px;border-bottom:1px solid var(--bd);vertical-align:top}
table.kv td{padding:10px 12px;border-bottom:1px solid var(--bd);color:var(--t1)}
table.kv tr:last-child th,table.kv tr:last-child td{border-bottom:0}
table.pt{width:100%;border-collapse:collapse;margin:.2rem 0 1rem;font-size:var(--fs-sm);
      border:1px solid var(--bd);border-radius:var(--r-lg);overflow:hidden;background:var(--surf)}
table.pt th{background:var(--sub);color:var(--t2);font-weight:var(--fw-b);text-align:right;padding:10px 10px;border-bottom:1px solid var(--bds)}
table.pt td{padding:10px;border-bottom:1px solid var(--bd);vertical-align:top;color:var(--t1)}
table.pt tbody tr:nth-child(even) td{background:var(--stripe)}
table.pt td.num{font-family:var(--font-mono);font-variant-numeric:tabular-nums;direction:ltr;text-align:left}
table.pt td.bad{background:var(--bad-b);color:var(--bad);font-weight:var(--fw-b)}
table.pt .flag{display:block;font-size:var(--fs-xs);font-weight:var(--fw-b)}
table.pt .u{color:var(--t3);font-size:var(--fs-xs)}
table.pt .cat{color:var(--t3);font-size:var(--fs-xs);margin-top:2px}
.pt-wrap{overflow-x:auto}
@media (max-width:480px){table.pt{font-size:var(--fs-xs)}table.pt th,table.pt td{padding:6px 6px}}
table.pt.six{table-layout:fixed}
table.pt.six th,table.pt.six td{word-break:break-word;overflow-wrap:anywhere;font-size:var(--fs-xs)}
@media (max-width:480px){table.pt.six th,table.pt.six td{font-size:11px;padding:5px 4px}}

.tblwrap{overflow-x:auto;-webkit-overflow-scrolling:touch;border:1px solid var(--bd);border-radius:var(--r-lg);
      margin:4px 0 10px;background:var(--surf);box-shadow:var(--sh)}
table.list{width:100%;border-collapse:collapse;font-size:var(--fs-xs)}
table.list th{background:var(--sub);color:var(--t2);font-weight:var(--fw-b);padding:10px 8px;text-align:right;white-space:nowrap;border-bottom:1px solid var(--bds)}
table.list td{border-top:1px solid var(--bd);padding:10px 8px;text-align:right;vertical-align:top;color:var(--t1)}
table.list tr:nth-child(even) td{background:var(--stripe)}
a.mlink{color:var(--accent);font-weight:var(--fw-b);text-decoration:none}
a.mlink:hover{text-decoration:underline}

/* ================= صفوف القوايم (م / البنود / الحالة) ================= */
.cl-row{display:flex;align-items:flex-start;gap:8px;direction:rtl;padding:10px 0;border-bottom:1px solid var(--bd)}
.cl-row.cl-head{border-bottom:1px solid var(--bds);padding-bottom:6px}
.cl-num{flex:0 0 26px;text-align:right;font-family:var(--font-mono);font-weight:var(--fw-b);color:var(--t3);font-size:var(--fs-xs);padding-top:2px}
.cl-txt{flex:1;text-align:right;color:var(--t1);font-size:var(--fs-sm);line-height:1.7}
.cl-head .cl-txt,.cl-head .cl-num{color:var(--t2);font-weight:var(--fw-b);font-size:var(--fs-xs)}
.cl-x{color:var(--t3);font-size:var(--fs-xs);margin-top:4px;line-height:1.6}
.cl-h{text-align:center;color:var(--t2);font-weight:var(--fw-b);font-size:var(--fs-xs);padding-bottom:6px;border-bottom:1px solid var(--bds)}

/* ================= أزرار Streamlit ================= */
.stButton button{justify-content:flex-start;text-align:right;padding:0 10px;border-radius:var(--r-md);border:1px solid var(--bd);
      background:var(--surf);color:var(--t1);min-height:var(--tap);font-weight:var(--fw-b);font-size:var(--fs-sm);box-shadow:none}
.stButton button:hover{border-color:var(--accent);background:var(--accent-s);color:var(--accent)}
.stButton button p{text-align:right;color:inherit}
.stButton button[kind="primary"],.stButton button[data-testid="stBaseButton-primary"]{background:var(--accent);border-color:var(--accent);color:var(--accent-i)}
.stButton button[kind="primary"] p{color:var(--accent-i)!important}
.stDownloadButton button{border-radius:var(--r-md);border:1px solid var(--bd);background:var(--surf);color:var(--t1);min-height:var(--tap)}
.stDownloadButton button:hover{border-color:var(--accent);background:var(--accent-s);color:var(--accent)}

/* pills = شرائح التصميم */
button[data-variant="pills"]{border-radius:var(--r-md)!important;border:1px solid var(--bd)!important;background:var(--surf)!important;min-height:var(--tap)}
button[data-variant="pills"] p{color:var(--t2)!important;font-size:var(--fs-sm)!important}
button[data-variant="pills"][data-selected="true"]{background:var(--accent)!important;border-color:var(--accent)!important}
button[data-variant="pills"][data-selected="true"] p{color:var(--accent-i)!important;font-weight:var(--fw-b)!important}

/* أزرار الحالة (segmented_control): نعم أخضر / تحتاج إلى صيانة أصفر */
button[data-variant="segmented_control"]{min-height:38px;border-radius:var(--r-sm)!important;
  font-size:var(--fs-xs)!important;font-weight:var(--fw-b)!important}
button[data-variant="segmented_control"] p{font-size:var(--fs-xs)!important}
button[data-variant="segmented_control"]:nth-of-type(1){background:var(--ok-b)!important;border:1px solid var(--ok-d)!important}
button[data-variant="segmented_control"]:nth-of-type(1) p{color:var(--ok)!important}
button[data-variant="segmented_control"]:nth-of-type(2){background:var(--warn-b)!important;border:1px solid var(--warn-d)!important}
button[data-variant="segmented_control"]:nth-of-type(2) p{color:var(--warn)!important}
button[data-variant="segmented_control"]:nth-of-type(1)[aria-checked="true"]{background:var(--ok)!important;border-color:var(--ok)!important}
button[data-variant="segmented_control"]:nth-of-type(1)[aria-checked="true"] p{color:#fff!important}
button[data-variant="segmented_control"]:nth-of-type(2)[aria-checked="true"]{background:var(--warn)!important;border-color:var(--warn)!important}
button[data-variant="segmented_control"]:nth-of-type(2)[aria-checked="true"] p{color:#fff!important}
@media (prefers-color-scheme: dark){
  button[data-variant="segmented_control"]:nth-of-type(1)[aria-checked="true"] p{color:#062111!important}
  button[data-variant="segmented_control"]:nth-of-type(2)[aria-checked="true"] p{color:#241703!important}
}

/* ================= خانات الإدخال ================= */
[data-testid="stTextInput"] input,[data-testid="stTextArea"] textarea,[data-testid="stNumberInput"] input{
      direction:rtl;text-align:right;font-size:var(--fs-md);padding:.6rem .8rem;background:var(--surf);color:var(--t1)}
[data-testid="stTextInputRootElement"]{background:var(--bg)!important;border:1px solid var(--bd)!important;border-radius:var(--r-md)!important}
[data-testid="stTextInputRootElement"]:focus-within{border-color:var(--accent)!important;box-shadow:0 0 0 1px var(--accent)!important;background:var(--surf)!important}
[data-testid="stSelectbox"] div[data-baseweb="select"]>div{background:var(--surf)!important;border-color:var(--bd)!important;border-radius:var(--r-md)!important;min-height:var(--tap)}
[data-testid="stWidgetLabel"] p{color:var(--t2);font-size:var(--fs-xs);font-weight:var(--fw-b);text-align:right}
[data-testid="stSpinner"] *{color:var(--accent)!important}
[data-testid="stAlert"]{border-radius:var(--r-lg)}
.stApp,.stApp p,.stApp li,.stApp label,.stApp span{color:var(--t1)}
/* هيدر Streamlit والمدخلات تتبع ثيم الجهاز */
[data-testid="stHeader"]{background:var(--bg)!important}
[data-testid="stAppViewContainer"],[data-testid="stAppViewBlockContainer"]{background:var(--bg)!important}
input,textarea,select{color:var(--t1)!important}
input::placeholder,textarea::placeholder{color:var(--t3)!important;opacity:1}
[data-baseweb="select"] div,[data-baseweb="select"] span,[data-baseweb="select"] input{color:var(--t1)!important}
[data-testid="stMarkdownContainer"] a{color:var(--accent)}

/* ===== تصميم AI Studio — التخطيط ===== */

.phead{display:flex;flex-direction:column;gap:3px;margin:0 0 12px}
.phead-row{display:flex;align-items:center;gap:10px;flex-wrap:nowrap}
.mapthumb{flex:0 0 auto;width:96px;height:auto;display:block;border:1px solid var(--bd);border-radius:10px;overflow:hidden;background:var(--surf)}
.mapthumb img{width:96px;height:auto;display:block}
.prow{display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap}
.ptitle{font-size:22px!important;font-weight:var(--fw-b)!important;line-height:1.25;margin:0!important;color:var(--t1)}
.shead h2.stitle{font-size:var(--fs-lg)!important;margin:0!important;line-height:1.3}
.phead h1{margin:0!important}
.pdesc{font-size:var(--fs-sm);color:var(--t2);margin:0}
.toolbar{display:flex;flex-wrap:wrap;align-items:center;gap:8px;margin:0 0 12px}
.chips{display:flex;gap:8px;overflow-x:auto;scrollbar-width:none;margin-bottom:10px;padding-bottom:2px}
.chips a.cbtn,.chips a.cbtn:visited{color:var(--t2);text-decoration:none!important}
.chips a.cbtn.on,.chips a.cbtn.on:visited{color:#fff!important}
.chips.wrap{flex-wrap:nowrap;overflow-x:auto;overflow-y:hidden;padding-bottom:6px;scrollbar-width:thin}
.chips.wrap::-webkit-scrollbar{height:6px}
.chips.wrap::-webkit-scrollbar-thumb{background:var(--bds);border-radius:3px}
.chips.wrap::-webkit-scrollbar-track{background:transparent}
.chips.wrap a.cbtn{min-height:36px;font-size:12px;padding:0 10px}
div[data-testid="stButtonGroup"]{display:flex!important;flex-direction:row!important;width:100%!important;gap:8px}
div[data-testid="stButtonGroup"]>div{flex:1 1 0!important;min-width:0}
div[data-testid="stButtonGroup"] button{width:100%!important;min-height:44px!important;font-size:var(--fs-sm)!important}
[data-testid="stLinkButton"] a,[data-testid="stLinkButton"] a:visited{background:var(--accent)!important;color:#fff!important;border:1px solid var(--accent)!important;border-radius:var(--r-md)!important;min-height:var(--tap)!important;font-weight:var(--fw-b)!important;text-decoration:none!important}
[data-testid="stLinkButton"] a:hover{background:var(--accent-h)!important;color:#fff!important}
[data-testid="stLinkButton"] a p{color:#fff!important}
/* ===== كورس مصنع الحقن ===== */
.crsname{font-family:var(--font-ar);font-size:19px;font-weight:var(--fw-b);color:var(--t1);line-height:1.4;margin:0}
.crsmeta{font-size:var(--fs-xs);color:var(--t3);margin:2px 0 10px;line-height:1.6}
.crssum{font-size:var(--fs-sm);color:var(--t2);line-height:1.8;margin:8px 0}
.crsgrp{font-size:var(--fs-sm);font-weight:var(--fw-b);color:var(--accent);margin:14px 0 6px;
  padding-inline-start:8px;border-inline-start:3px solid var(--accent)}
.crscause{background:var(--surf);border:1px solid var(--bd);border-radius:var(--r-md);
  padding:10px 12px;margin:0 0 8px}
.crsc-t{font-size:var(--fs-sm);font-weight:var(--fw-b);color:var(--t1);line-height:1.65}
.crsc-s{font-size:var(--fs-sm);color:var(--t2);line-height:1.75;margin-top:4px}
.crsc-s b{color:var(--ok)}
.crsf{font-family:var(--font-mono);font-size:var(--fs-md);background:var(--sub);
  border:1px solid var(--bd);border-radius:var(--r-md);padding:10px 12px;margin:8px 0;
  direction:ltr;text-align:left;overflow-x:auto;color:var(--t1);white-space:pre-wrap;
  overflow-wrap:anywhere}
.crsul{margin:6px 0 8px;padding-inline-start:18px;color:var(--t2);font-size:var(--fs-sm);line-height:1.8}
.crsul li{margin:0 0 4px}
.crsgal{display:grid;grid-template-columns:1fr;gap:8px;margin:10px 0 14px}
@media (min-width:560px){.crsgal{grid-template-columns:repeat(2,1fr)}}
.crsfig{margin:0;background:var(--surf);border:1px solid var(--bd);border-radius:var(--r-md);overflow:hidden}
.crsfig img{display:block;width:100%;height:auto;background:var(--sub)}
.crsfig figcaption{font-size:11.5px;color:var(--t3);padding:6px 8px;line-height:1.5}
.crsx{overflow-x:auto;-webkit-overflow-scrolling:touch;margin:6px 0 12px;
  border:1px solid var(--bd);border-radius:var(--r-md)}
.crsx table.pt{margin:0;min-width:620px}
.crsx table.pt th{position:sticky;top:0}
.crscorr{font-size:12px;line-height:1.75;color:var(--warn);background:var(--warn-b);
  border:1px solid var(--warn-d);border-radius:var(--r-md);padding:8px 10px;margin:6px 0}
.crsmg{display:grid;gap:6px;margin:8px 0 2px}
.crsmr{display:grid;grid-template-columns:92px 1fr;gap:8px;font-size:var(--fs-sm);line-height:1.65}
.crsmr .k{color:var(--t3);font-size:11.5px}
.crsmr .v{color:var(--t1)}
.mcard a{color:var(--accent);text-decoration:none;font-weight:var(--fw-b)}
[class*="st-key-crs_r_"] .rowchip .chip{white-space:normal!important;max-width:100%!important}
.crsen{font-size:11.5px;color:var(--t3);text-align:left;direction:ltr;margin:0 0 2px;
  line-height:1.5;overflow-wrap:anywhere}
[class*="st-key-crs_r_"]{background:var(--surf)!important;border:1px solid var(--bd)!important;
  border-radius:var(--r-lg)!important;padding:4px 12px 6px!important;margin:0 0 8px!important;gap:0!important}
[class*="st-key-crs_r_"] button{border:none!important;background:transparent!important;
  box-shadow:none!important;justify-content:flex-start!important;text-align:right!important;
  padding:0!important;min-height:38px!important}
[class*="st-key-crs_r_"] button p{font-size:var(--fs-sm)!important;font-weight:var(--fw-b)!important;
  color:var(--t1)!important;text-align:right!important}
[class*="st-key-crs_r_"] button:hover p{color:var(--accent)!important}
.st-key-crs_tab [role="radiogroup"],.st-key-crs_cat [role="radiogroup"],
.st-key-crs_sev [role="radiogroup"]{display:flex!important;flex-direction:row!important;
  flex-wrap:wrap!important;gap:6px!important;width:100%!important}
.st-key-crs_tab button[data-variant="segmented_control"],
.st-key-crs_cat button[data-variant="segmented_control"],
.st-key-crs_sev button[data-variant="segmented_control"]{width:auto!important;flex:0 0 auto!important;
  min-height:34px!important;height:auto!important;padding:0 10px!important;
  border-radius:var(--r-md)!important;background:var(--surf)!important;
  border:1px solid var(--bd)!important;box-shadow:none!important}
.st-key-crs_tab button[data-variant="segmented_control"] p,
.st-key-crs_cat button[data-variant="segmented_control"] p,
.st-key-crs_sev button[data-variant="segmented_control"] p{color:var(--t2)!important;
  font-size:12px!important;font-weight:var(--fw-b)!important;line-height:1.3!important}
.st-key-crs_tab button[data-variant="segmented_control"]:hover,
.st-key-crs_cat button[data-variant="segmented_control"]:hover,
.st-key-crs_sev button[data-variant="segmented_control"]:hover{border-color:var(--accent)!important}
.st-key-crs_tab button[data-variant="segmented_control"][data-selected="true"],
.st-key-crs_cat button[data-variant="segmented_control"][data-selected="true"],
.st-key-crs_sev button[data-variant="segmented_control"][data-selected="true"]{
  background:var(--accent)!important;border-color:var(--accent)!important}
.st-key-crs_tab button[data-variant="segmented_control"][data-selected="true"] p,
.st-key-crs_cat button[data-variant="segmented_control"][data-selected="true"] p,
.st-key-crs_sev button[data-variant="segmented_control"][data-selected="true"] p{
  color:var(--accent-i,#fff)!important}
.st-key-crs_tab [data-testid="stWidgetLabel"],.st-key-crs_cat [data-testid="stWidgetLabel"],
.st-key-crs_sev [data-testid="stWidgetLabel"]{font-size:11px!important;color:var(--t3)!important;
  margin:0 0 2px!important}
.extcard{background:var(--surf);border:1px solid var(--bd);border-radius:var(--r-lg);box-shadow:var(--sh);padding:14px;margin:10px 0}
.exthead{display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:8px}
.extq{font-size:var(--fs-sm);color:var(--t2);background:var(--sub);border-radius:var(--r-md);padding:8px 10px;margin-bottom:10px}
.extq b{color:var(--t1)}
.exta{font-size:var(--fs-md);color:var(--t1);line-height:1.65;white-space:pre-wrap}
.extfoot{font-size:var(--fs-xs);color:var(--t3);margin-top:10px;border-top:1px solid var(--bd);padding-top:8px}
.clrow{display:flex;align-items:flex-start;gap:10px;padding:12px 2px 6px;border-top:1px solid var(--bds);margin-top:8px}
.clrow .cln{min-width:26px;height:26px;border-radius:var(--r-sm);background:var(--sub);color:var(--t2);font-size:12px;font-weight:700;display:flex;align-items:center;justify-content:center;flex-shrink:0}
.clrow .clt{flex:1;font-size:var(--fs-md);font-weight:700;color:var(--t1);line-height:1.4}
.clrow .clt .cl-x{font-weight:400;font-size:var(--fs-xs);color:var(--t3);margin-top:2px}
.mgrid{display:grid;grid-template-columns:1fr;gap:10px;margin-bottom:12px}
.mcard{display:block;padding:12px 14px;background:var(--surf);border:1px solid var(--bd);border-radius:var(--r-lg);box-shadow:var(--sh);text-decoration:none;color:inherit}
.mcard:hover{border-color:var(--accent);color:inherit;text-decoration:none}
.mhead{display:flex;align-items:center;justify-content:space-between;gap:8px;margin-bottom:8px}
.mcode{font-family:var(--font-mono);font-size:var(--fs-md);font-weight:700;color:var(--t1)!important;margin:0;text-decoration:none!important}
a.mcard,a.mcard:hover,a.mcard *{text-decoration:none!important}
a.mcard:hover .mcode{color:var(--accent)!important}
.spgrid{display:grid;grid-template-columns:repeat(2,1fr);gap:6px}
.spgrid .sk{font-size:11px;color:var(--t3)}
.spgrid .sv{font-size:var(--fs-sm);font-weight:700;color:var(--t1)}
.chips::-webkit-scrollbar{display:none}
.cbtn{min-height:var(--tap);padding:0 12px;border-radius:var(--r-md);border:1px solid var(--bd);background:var(--surf);color:var(--t2);font-size:var(--fs-sm);white-space:nowrap;flex-shrink:0}
.cbtn.on{background:var(--accent);border-color:var(--accent);color:#fff;font-weight:var(--fw-b)}
.kpis{display:grid;grid-template-columns:repeat(2,1fr);gap:10px;margin:0 0 14px}
@media (min-width:900px){.kpis{grid-template-columns:repeat(3,1fr)}.mgrid{grid-template-columns:repeat(2,1fr)}.qgrid{grid-template-columns:repeat(4,1fr)}}
.btnlike{display:block;text-align:center;padding:10px 12px;margin:6px 0;border-radius:var(--r-lg);
background:var(--pri,#0B4F9C);color:#fff!important;text-decoration:none!important;font-weight:600}
.kpi{display:flex;flex-direction:column;justify-content:space-between;min-height:104px;padding:14px;background:var(--surf);border:1px solid var(--bd);border-radius:var(--r-lg);box-shadow:var(--sh);text-align:right;text-decoration:none;color:inherit}
.kpi:hover{border-color:var(--accent);color:inherit;text-decoration:none}
.kpi,.kpi *,.qtile,.qtile *,.lrow,.lrow *{text-decoration:none!important}
.kpi .ktop span,.kpi .kfoot{text-decoration:none!important;border-bottom:0!important}
.ktop{display:flex;justify-content:space-between;align-items:center;color:var(--t2);font-size:var(--fs-sm)}
.kval{font-size:24px;font-weight:var(--fw-b);line-height:1.1;color:var(--t1)}
.kfoot{font-size:var(--fs-xs);color:var(--t3)}
.alertbox{display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:10px;padding:12px 14px;background:var(--warn-b);border:1px solid var(--warn-d);border-radius:var(--r-lg);margin:0 0 14px}
.alertbox .atitle{font-weight:var(--fw-b);color:var(--warn-d);font-size:var(--fs-md)}
.alertbox .atext{font-size:var(--fs-xs);color:var(--t2);margin-top:2px}
.alertbox a.abtn{display:inline-flex;align-items:center;min-height:36px;padding:0 12px;border-radius:var(--r-md);border:1px solid var(--warn-d);background:var(--surf);color:var(--t1);font-size:var(--fs-sm);text-decoration:none;white-space:nowrap}
.alertbox a.abtn.solid{background:var(--warn);border-color:var(--warn);color:#241703;font-weight:var(--fw-b)}
.shead{display:flex;align-items:center;justify-content:space-between;margin:0 0 8px}
.stitle{font-size:var(--fs-lg);font-weight:var(--fw-b);color:var(--t1)}
.elist{display:flex;flex-direction:column;gap:8px;margin-bottom:14px}
.lrow{display:flex;align-items:center;justify-content:space-between;gap:10px;min-height:64px;padding:10px 14px;background:var(--surf);border:1px solid var(--bd);border-radius:var(--r-lg);text-align:right;text-decoration:none;color:inherit}
.lrow:hover{border-color:var(--accent);background:var(--accent-s);color:inherit;text-decoration:none}
.ltitle{font-size:var(--fs-md);font-weight:var(--fw-b);color:var(--t1)}
.lsub{font-size:var(--fs-xs);color:var(--t2)}
.qgrid{display:grid;grid-template-columns:repeat(2,1fr);gap:8px}
.qtile{display:flex;align-items:center;gap:8px;min-height:56px;padding:10px 12px;background:var(--surf);border:1px solid var(--bd);border-radius:var(--r-md);font-weight:var(--fw-b);font-size:var(--fs-sm);color:var(--t1);text-decoration:none}
.qtile:hover{border-color:var(--accent);color:var(--accent);text-decoration:none}
.csum{display:grid;grid-template-columns:repeat(3,1fr);gap:8px;margin:0 0 12px}
.csb{padding:10px;background:var(--surf);border:1px solid var(--bd);border-radius:var(--r-md);text-align:center}
.csb .sv{font-size:var(--fs-lg);font-weight:var(--fw-b);line-height:1.1}
.csb .sk{font-size:var(--fs-xs);color:var(--t3)}
/* شريط التنقل السفلي */
.bnav-app{position:fixed;bottom:0;right:0;left:0;z-index:999990;display:grid;grid-template-columns:repeat(5,1fr);background:var(--surf);border-top:1px solid var(--bd);box-shadow:0 -2px 10px rgba(0,0,0,.06);padding-bottom:env(safe-area-inset-bottom)}
.bnav-app a{display:flex;flex-direction:column;align-items:center;justify-content:center;gap:2px;min-height:58px;padding:6px 2px;font-size:11px;color:var(--t3);text-decoration:none;text-align:center;line-height:1.1}
.bnav-app a.on{color:var(--accent);font-weight:var(--fw-b)}
.bnav-app a:active{background:var(--accent-s)}
[data-testid="stAppViewContainer"] .main .block-container{padding-bottom:86px!important}
@media print{.bnav-app{display:none!important}}
</style>"""
st.markdown(CSS, unsafe_allow_html=True)
st.markdown("""<style>
/* خانات الأرقام والأكواد: LTR من الشمال — النص العربي بيفضل RTL زي ما هو */
[class~="st-key-e_product"] input,
[class~="st-key-e_mold"] input,
[class~="st-key-e_machine"] input,
[class~="st-key-e_material"] input,
[class~="st-key-e_h_mb_code"] input,
[class~="st-key-e_h_product_sop"] input,
[class~="st-key-e_date"] input,
[class~="st-key-e_switch"] input,
[class~="st-key-e_h_clamp_force"] input,
[class~="st-key-e_h_coil_count"] input,
[class~="st-key-e_h_drying_capacity"] input,
[class~="st-key-e_h_drying_hrs"] input,
[class~="st-key-e_h_mb_pct"] input,
[class~="st-key-e_h_scrap_ratio"] input,
[class~="st-key-e_h_weight_g"] input,
[class~="st-key-nm_code"] input,
[class~="st-key-nm_machine"] input,
[class~="st-key-nm_product"] input,
[class~="st-key-nm_mat_code"] input,
[class~="st-key-nm_mat_dh"] input,
[class~="st-key-nm_mat_dt"] input,
[class~="st-key-nm_mat_mb"] input,
[class~="st-key-nm_mat_mbp"] input,
[class~="st-key-nm_mat_scrap"] input,
[class~="st-key-nmat_code"] input,
[class~="st-key-nmat_dh"] input,
[class~="st-key-nmat_dt"] input,
[class~="st-key-nmat_mb"] input,
[class~="st-key-nmat_mbp"] input,
[class~="st-key-nmat_scrap"] input,
[class~="st-key-np_code"] input,
[class~="st-key-np_mold"] input,
[class~="st-key-np_resin"] input,
[class~="st-key-np_mb"] input,
[class~="st-key-q"] input,
[class~="st-key-sq"] input,
[class~="st-key-scq"] input,
[class~="st-key-f_mach"] input,
[class~="st-key-f_mix"] input,
[class~="st-key-f_mold"] input,
[class~="st-key-f_part"] input,
[class~="st-key-f_res"] input,
[class~="st-key-mach_list_q"] input,
[class~="st-key-mold_list_q"] input,
[class~="st-key-ls_q"] input,
[class~="st-key-lub_q"] input,
[class~="st-key-sq_m"] input,
[class~="st-key-sq_r"] input,
[class*="st-key-e_g_"] input,
[class*="st-key-e_water_"] input,
[class*="st-key-ed_new_"] input
{direction:ltr!important;text-align:left!important}
</style>""", unsafe_allow_html=True)
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Sans+Arabic:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;600&display=swap');
:root{
  --bg-canvas:#F4F6F8; --bg-surface:#FFFFFF; --bg-subtle:#EAEFF4;
  --border-strong:#C8D1DC; --border-soft:#DCE3EB;
  --text-primary:#0F172A; --text-secondary:#475569;
  --accent:#0B4F9C; --accent-hover:#083D7A; --accent-tint:#E6EFF9; --accent-fg:#FFFFFF;
  --status-ok:#0E6F3A; --status-warn:#9A5200; --status-err:#B42318; --status-idle:#475569;
}
@media (prefers-color-scheme: dark){
  :root{
    --bg-canvas:#0E1116; --bg-surface:#161B22; --bg-subtle:#1F2630;
    --border-strong:#303946; --border-soft:#242C38;
    --text-primary:#F1F5F9; --text-secondary:#94A3B8;
    --accent:#5AA3FF; --accent-hover:#7BB6FF; --accent-tint:#16263A; --accent-fg:#0E1116;
    --status-ok:#4ADE80; --status-warn:#FBBF24; --status-err:#F87171; --status-idle:#94A3B8;
  }
}
.stApp{background:var(--bg-canvas)!important;color:var(--text-primary)!important;
  font-family:"IBM Plex Sans Arabic",system-ui,-apple-system,sans-serif!important}
[data-testid="stMarkdownContainer"] p,[data-testid="stMarkdownContainer"] li,
[data-testid="stCaptionContainer"] p,[data-testid="stWidgetLabel"] p{color:var(--text-primary)}
h1,h2,h3,h4,.rec-title,.hdr .t{font-family:"IBM Plex Sans Arabic",sans-serif!important;font-weight:700!important}
code,[dir="ltr"],.font-code,.item-code{font-family:"IBM Plex Mono",ui-monospace,Menlo,monospace!important;
  font-variant-numeric:tabular-nums;direction:ltr;unicode-bidi:isolate}
/* الهيدر: أصغر على الموبايل */
.hdr{background:var(--bg-surface)!important;border:1px solid var(--border-strong)!important;
  border-radius:14px!important;padding:11px 14px!important;margin-bottom:12px!important}
.hdr .t{font-size:18px!important;line-height:1.25!important;color:var(--text-primary)!important}
.hdr .sub{color:var(--text-secondary)!important;font-size:12px!important;margin-top:1px}
.block-container{max-width:900px;padding-top:10px;padding-bottom:90px}
[data-testid="stToolbar"],[data-testid="stDecoration"],#MainMenu,footer{display:none!important}
/* البحث الكبير */
[data-testid="stTextInputRootElement"]{background:var(--bg-surface)!important;border:2px solid var(--border-strong)!important;
  border-radius:14px!important;min-height:58px!important}
[data-testid="stTextInputRootElement"] input{font-size:16px!important;font-weight:500!important;color:var(--text-primary)!important;font-family:inherit!important;padding:0 16px!important}
[data-testid="stTextInputRootElement"]:focus-within{border-color:var(--accent)!important;box-shadow:0 0 0 3px var(--accent-tint)!important}
/* العناوين */
.rec-title{font-size:26px!important;line-height:1.2!important;color:var(--text-primary)!important;margin:4px 0 8px!important}
.sec{font-size:16px!important;font-weight:700!important;color:var(--text-primary)!important;border-right:none!important;
  border-bottom:1px solid var(--border-soft)!important;padding:0 0 6px!important;margin:18px 0 10px!important}
.sub{color:var(--accent)!important;font-size:13px!important;font-weight:700!important}
/* الكروت */
.info,.warnbox{background:var(--bg-surface)!important;border:1px solid var(--border-strong)!important;
  border-radius:14px!important;padding:12px 14px!important;font-size:14.5px!important;line-height:1.7!important;
  color:var(--text-primary)!important;box-shadow:none!important}
.warnbox{background:#FFF8EC!important;border-color:#E7C98F!important;color:#7A4A00!important}
.step{background:var(--bg-surface)!important;border:1px solid var(--border-strong)!important;border-radius:14px!important;padding:12px 14px!important}
.step .tx{font-size:15.5px!important;line-height:1.8!important;color:var(--text-primary)!important}
.step .nt{color:var(--text-secondary)!important}
.step-no{background:var(--accent-tint)!important;color:var(--accent)!important}
.step-time,.step-tool{background:var(--bg-subtle)!important;color:var(--text-secondary)!important;border-radius:8px!important}
[data-testid="stVerticalBlockBorderWrapper"]{background:var(--bg-surface)!important;border:1px solid var(--border-strong)!important;border-radius:12px!important}
/* الأزرار: كروت السطر الواحد */
.stButton button{background:var(--bg-surface)!important;border:1px solid var(--border-strong)!important;border-radius:12px!important;
  min-height:52px!important;padding:8px 14px!important;font-family:inherit!important;box-shadow:none!important;
  justify-content:flex-start!important;text-align:right!important;width:100%!important}
.stButton button p{color:var(--text-primary)!important;font-size:14.5px!important;font-weight:600!important}
.stButton button:hover{border-color:var(--accent)!important;background:var(--accent-tint)!important}
.stButton button:hover p{color:var(--accent)!important}
.stButton button[kind="primary"]{background:var(--accent)!important;border-color:var(--accent)!important}
.stButton button[kind="primary"] p{color:var(--accent-fg)!important}
/* كارت السطر الواحد: الحاوية هي الكارت، والزرار اللي جواها شفاف، و«⋯» مركّب جوه الحدود */
.stApp, .block-container, [data-testid="stAppViewContainer"]{overflow-x:hidden!important;max-width:100%!important}
[data-testid="stHorizontalBlock"]{flex-wrap:nowrap!important;gap:8px!important;width:100%!important;max-width:100%!important}
[data-testid="stHorizontalBlock"] > [data-testid="column"]{min-width:0!important;flex:1 1 0!important;
  width:auto!important;max-width:100%!important;padding:0!important}
.rowmark,.menumark{display:none!important}
/* كارت السطر: كلاس ثابت على الحاوية نفسها (st-key-rowcard_*) — مفيش :has بيمطابق الحاويات اللي فوق */
[class*="st-key-rowcard_"]{
  position:relative!important;background:var(--bg-surface)!important;border:1px solid var(--border-strong)!important;
  border-radius:12px!important;padding:6px 10px 6px 56px!important;margin:0 0 10px 0!important;gap:2px!important;
  max-width:100%!important;overflow:visible!important}
[class*="st-key-rowcard_"] button{
  border:none!important;background:transparent!important;box-shadow:none!important;min-height:44px!important;
  padding:4px 2px!important;justify-content:flex-start!important;width:100%!important;max-width:100%!important}
[class*="st-key-rowcard_"] button p{
  overflow:hidden!important;text-overflow:ellipsis!important;white-space:nowrap!important;display:block!important}
/* «⋯» مربع 38×38 جوه الكارت على الشمال، بعيد 10px عن الحد */
[class*="st-key-rowcard_"] div[data-testid="stElementContainer"]:has(.menumark) + div[data-testid="stElementContainer"]{
  position:absolute!important;left:10px!important;top:50%!important;transform:translateY(-50%)!important;
  width:38px!important;min-width:38px!important;max-width:38px!important;height:38px!important;min-height:38px!important;
  margin:0!important;padding:0!important;z-index:2!important}
[class*="st-key-rowcard_"] div[data-testid="stElementContainer"]:has(.menumark) + div[data-testid="stElementContainer"] button{
  width:38px!important;min-width:38px!important;max-width:38px!important;
  height:38px!important;min-height:38px!important;max-height:38px!important;
  border:1px solid var(--border-soft)!important;border-radius:10px!important;background:var(--bg-subtle)!important;
  display:flex!important;align-items:center!important;justify-content:center!important;
  padding:0!important;margin:0!important;box-shadow:none!important;box-sizing:border-box!important}
[class*="st-key-rowcard_"] div[data-testid="stElementContainer"]:has(.menumark) + div[data-testid="stElementContainer"] button p{
  color:var(--text-secondary)!important;font-size:18px!important;font-weight:700!important;margin:0!important;line-height:1!important}
.rowchip{margin:0 0 4px;display:flex;gap:6px;align-items:center;flex-wrap:wrap}
.rowchip .chip{margin:0!important;font-size:11.5px!important;padding:2px 8px!important}
/* شرائح الأقسام: سطر واحد بيفضل يتزحلق بدل ما يلف سطرين */
[data-testid="stPills"] [role="group"], [data-testid="stPills"] > div{flex-wrap:nowrap!important;overflow-x:auto!important;
  scrollbar-width:none;-webkit-overflow-scrolling:touch}
[data-testid="stPills"] [role="group"]::-webkit-scrollbar{display:none}
button[data-variant="pills"]{background:var(--bg-surface)!important;border:1px solid var(--border-strong)!important;
  border-radius:10px!important;min-height:40px!important;padding:0 12px!important;white-space:nowrap!important}
button[data-variant="pills"] p{color:var(--text-primary)!important;font-size:13px!important;font-weight:600!important}
button[data-variant="pills"][data-selected="true"]{background:var(--accent)!important;border-color:var(--accent)!important}
button[data-variant="pills"][data-selected="true"] p{color:var(--accent-fg)!important}
/* أعمدة Streamlit: من غير min-width افتراضي عشان مفيش عمود يفيض برة الشاشة */
/* خانات تعديل البنود: نص لاتيني طويل ما يتقصش من الشمال (RTL) */
[class*="st-key-cle_"] input,[class*="st-key-cl_new_"] input{direction:ltr!important;text-align:left!important}
[data-testid="stHorizontalBlock"] > [data-testid="stColumn"]{min-width:0!important;max-width:100%!important}
[data-testid="stHorizontalBlock"] > [data-testid="stColumn"] > div{min-width:0!important}
/* رأس صفحة التفاصيل: العنوان + زرار «⋯» — الاتنين جوه الشاشة ومفيش فيض */
[data-testid="stHorizontalBlock"]:has(.rec-title) > [data-testid="stColumn"],
[data-testid="stHorizontalBlock"]:has(.rec-title) > [data-testid="column"]{
  min-width:0!important;max-width:100%!important;flex:1 1 0!important;padding:0!important}
[data-testid="stHorizontalBlock"]:has(.rec-title) > [data-testid="stColumn"]:last-child,
[data-testid="stHorizontalBlock"]:has(.rec-title) > [data-testid="column"]:last-child{
  flex:0 0 52px!important;width:52px!important;min-width:52px!important;max-width:52px!important}
[data-testid="stHorizontalBlock"]:has(.rec-title) button{
  width:44px!important;min-width:44px!important;max-width:44px!important;
  height:44px!important;min-height:44px!important;max-height:44px!important;
  padding:0!important;margin:0!important;justify-content:center!important;box-sizing:border-box!important}
[data-testid="stMarkdownContainer"]:has(.cl-t),
[data-testid="stMarkdownContainer"]:has(.cl-h),
[data-testid="stMarkdownContainer"]:has(.cl-n),
[data-testid="stMarkdown"]:has(.cl-t){text-align:right!important;width:100%!important}
/* قايمة الفحص: صف فليكس لكل بند — الرقم يمين والنص متصف يمين والحالة شمال */
.cl-row{display:flex!important;flex-direction:row!important;direction:rtl!important;align-items:flex-start!important;
  width:100%!important;max-width:100%!important;gap:8px!important;padding:9px 0 0!important;
  border-top:1px solid var(--border-soft)!important;box-sizing:border-box!important}
.cl-row.cl-head{border-top:none!important;border-bottom:1px solid var(--border-soft)!important;padding:0 0 5px!important}
.cl-num{flex:0 0 26px!important;width:26px!important;font-size:13px!important;font-weight:700!important;
  color:var(--text-secondary)!important;text-align:right!important;direction:rtl!important}
.cl-txt{flex:1 1 auto!important;min-width:0!important;font-size:14.5px!important;line-height:1.65!important;
  color:var(--text-primary)!important;text-align:right!important;direction:rtl!important;overflow-wrap:anywhere!important}
.cl-row.cl-head .cl-num,.cl-row.cl-head .cl-txt{font-size:12.5px!important;font-weight:700!important;color:var(--text-secondary)!important}
.cl-x{display:block!important;font-size:12px!important;line-height:1.5!important;color:var(--text-secondary)!important;margin:2px 0 0!important;text-align:right!important}
.cl-h{font-size:12.5px;font-weight:700;color:var(--text-secondary);border-bottom:1px solid var(--border-soft);
  padding:0 0 5px;margin:2px 0 0;text-align:right!important}
[data-testid="stSegmentedControl"]{width:100%!important}
[data-testid="stSegmentedControl"] > div{width:100%!important}
[data-testid="stSegmentedControl"] button, [data-testid="stButtonGroup"] button{
  min-height:34px!important;height:auto!important;padding:4px 8px!important;border-radius:9px!important;
  justify-content:center!important;text-align:center!important}
[data-testid="stSegmentedControl"] button p, [data-testid="stButtonGroup"] button p{
  font-size:11.5px!important;font-weight:600!important;line-height:1.25!important;white-space:normal!important}
/* الأيقونات الخطية */
.ico{width:16px;height:16px;vertical-align:-3px;margin-left:6px;opacity:.92}
.rec-title .ico{width:18px;height:18px;vertical-align:-2px;margin-left:8px;color:var(--accent);opacity:1}
.sec .ico{width:15px;height:15px;vertical-align:-2px;margin-left:5px;color:var(--text-secondary);opacity:1}
/* الشيبس */
.chip{background:var(--bg-subtle)!important;color:var(--text-secondary)!important;border:1px solid var(--border-strong)!important;
  border-radius:10px!important;padding:3px 9px!important;font-size:12.5px!important;font-weight:600!important}
.chip.ok{background:#E8F5EE!important;color:var(--status-ok)!important;border-color:#BFE0CC!important}
.chip.bad{background:#FDEDEB!important;color:var(--status-err)!important;border-color:#F1C7C1!important}
.chip.warn{background:#FFF4E2!important;color:var(--status-warn)!important;border-color:#E7D2A8!important}
/* الجداول */
table.kv,table.pt,table.list{border:1px solid var(--border-strong)!important;border-radius:12px!important;overflow:hidden!important}
table.kv th,table.pt th,table.list th{background:var(--bg-subtle)!important;color:var(--text-secondary)!important;
  font-size:14px!important;font-weight:500!important;padding:10px 12px!important;border-bottom:1px solid var(--border-strong)!important}
table.kv td,table.pt td,table.list td{background:var(--bg-surface)!important;color:var(--text-primary)!important;
  font-size:15px!important;font-weight:600!important;padding:10px 12px!important;border-bottom:1px solid var(--border-soft)!important;
  font-variant-numeric:tabular-nums}
table.pt tr:nth-child(even) td,table.list tr:nth-child(even) td{background:var(--bg-surface)!important}
[data-testid="stExpander"]{border:1px solid var(--border-strong)!important;border-radius:12px!important;background:var(--bg-surface)!important}
[data-testid="stExpander"] summary p{font-size:14.5px!important;font-weight:600!important;color:var(--text-primary)!important}
[data-testid="stCaptionContainer"] p{font-size:12.5px!important;color:var(--text-secondary)!important}
</style>
""", unsafe_allow_html=True)

# ================================================================== بناء الداتا من الاكسل
# ---------------------------------------------------------------- normalization

_DIAC = re.compile(r"[\u0617-\u061A\u064B-\u0652\u0670\u06D6-\u06ED]")


def norm(s):
    if s is None:
        return ""
    s = _en_digits(s)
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
    s = _en_digits(v).replace("\u200f", "").replace("\u200e", "").strip()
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
        ("model", ["الموديل", "النوع"]),
        ("place", ["المكان"]),
        ("status", ["الحاله"]),
        ("clamp_ton", ["قوه القفل", "قوه الغلق", "قوه غلق", "قوة القفل"]),
        ("power_kw", ["القدره", "power"]),
        ("year", ["سنه التصنيع"]),
        ("serial", ["رقم التسلسل"]),
        ("tiebar_h", ["التيبار افقي", "المسافه بين التيبار"]),
        ("tiebar_v", ["التيبار رايسي", "التيبار راسي"]),
        ("max_opening", ["مسافه فتح"]),
        ("min_mold_thick", ["اقل سمك"]),
        ("max_mold_thick", ["اقصي سمك", "اقصى سمك"]),
        ("cooling_conn", ["وصلات التبريد"]),
        ("ejector", ["الطارد"]),
        ("screw_dia", ["الفرن", "اللولب"]),
        ("shot_weight", ["وزن حقنه", "وزن للخامه"]),
        ("dryers", ["المجففات"]),
        ("hopper", ["القادوس"]),
        ("robot_type", ["نوع الروبوت", "نوع الروبت"]),
        ("robot_year", ["سنه الروبوت", "تصنيع الروبت", "تصنيع الروبوت"]),
        ("robot_no", ["رقم الروبوت", "تسلسل الروبت", "تسلسل الروبوت"]),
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
        ("nozzle_r", ["Nozzle", "نصف قطر النوزل", "قطر النوزل", "نصف قطر نوزل", "النوزل", "نوزل"]),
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
    "settings": [
        ("setup_id", ["setup_id", "setup id", "setupid", "setup_no", "setup_number", "setup", "id", "كود الاعداد", "رقم الاعداد"]),
        ("product_id", ["product_id", "product id", "productid", "product_no", "product_code", "product", "part_id", "part_no", "part_code", "part", "كود المنتج", "كود الجزء", "رقم المنتج"]),
        ("machine_id", ["machine_id", "machine id", "machineid", "machine_no", "machine_number", "machine", "كود الماكينه", "رقم الماكينه", "الماكينه"]),
        ("material_id", ["material_id", "material id", "materialid", "material_code", "material", "resin_id", "resin_code", "resin", "كود الخامه", "الخامه"]),
        ("mold_id", ["mold_id", "mold id", "moldid", "mold_code", "mold_no", "mold no", "mold", "كود الاسطمبه", "الاسطمبه"]),
        ("date", ["date", "setup_date", "التاريخ"]),
        ("cavities", ["cavities", "no_of_cavities", "عدد الجيوب", "عدد الكفيتي"]),
        ("clamp_force", ["clamp_force", "clamp force", "قوه القفل", "قوه الغلق"]),
        ("product_name", ["product_name", "product name", "اسم المنتج"]),
        ("weight_g", ["weight_g", "weight", "الوزن"]),
        ("model_vendor", ["model_vendor", "model vendor", "model/vendor", "الموديل"]),
        ("compressor_pressure", ["compressor_pressure", "compressor pressure", "ضغط الكومبروسر"]),
        ("robot_speed", ["robot_speed", "robot speed", "سرعه الروبوت"]),
        ("robot_time", ["robot_time", "robot time", "زمن الروبوت"]),
        ("hot_runner_count", ["hot_runner_count", "hot runner count", "no_of_hot_runner", "عدد الهوت رنر"]),
        ("hr_type", ["hr_type", "hr type", "نوع الهوت رنر"]),
        ("valve_gate", ["valve_gate", "valve gate", "الفالف"]),
        ("nozzle_rd", ["nozzle_rd", "nozzle rd", "nozzle_r_d"]),
        ("coil_count", ["coil_count", "coil count", "no_of_coil", "عدد الكويلات"]),
        ("resin_type", ["resin_type", "resin type", "نوع الخامه"]),
        ("color", ["color", "colour", "اللون"]),
        ("scrap_ratio", ["scrap_ratio", "scrap ratio", "نسبه الكسر"]),
        ("drying_hrs", ["drying_hrs", "drying hrs", "drying_hours", "ساعات التجفيف"]),
        ("drying_capacity", ["drying_capacity", "drying capacity", "سعه المجفف"]),
        ("purge_in_out", ["purge_in_out", "purge in out", "purge"]),
        ("air_pipe_dia", ["air_pipe_dia", "air pipe dia", "air_pipe_diameter", "قطر ماسوره الهواء"]),
        ("reason_of_change", ["reason_of_change", "reason of change", "reason", "سبب التغيير", "سبب التعديل"]),
        ("note_of_startup", ["note_of_startup", "note of start up", "startup note", "start up note", "ملاحظات بدء التشغيل"]),
        ("acceptance_notes", ["acceptance_notes", "acceptance notes", "ملاحظات القبول", "ملاحظات معايير القبول"]),
        ("quality_handling", ["quality_handling", "quality handling", "معالجة الجودة"]),
        ("drying_temp", ["drying_temp", "drying temp", "درجة حرارة التجفيف"]),
        ("water_notes", ["water_notes", "water notes", "ملاحظات توصيل المياه"]),
        ("reason_of_change_2", ["reason_of_change_2", "reason 2", "سبب التغيير 2"]),
        ("version", ["version", "ver", "revision", "rev", "النسخه"]),
        ("status", ["status", "state", "الحاله", "حاله الاعداد"]),
        ("approved_by", ["approved_by", "approved by", "approver", "approvedby", "اعتمده", "المعتمد"]),
        ("approved_date", ["approved_date", "approval_date", "approved on", "تاريخ الاعتماد", "تاريخ الموافقه"]),
        ("sop_ref", ["sop_ref", "sop ref", "sop_reference", "sop", "الاس او بي", "مرجع الsop"]),
        ("notes", ["notes", "note", "remark", "remarks", "comment", "ملاحظات", "تعليق"]),
    ],
    "parameters": [
        ("setup_id", ["setup_id", "setup id", "setupid", "setup_no", "setup", "id", "كود الاعداد", "رقم الاعداد"]),
        ("group", ["group", "param_group", "المجموعه"]),
        ("stage", ["stage", "zone", "المرحله", "المنطقه"]),
        ("param_name", ["param_name", "param name", "paramname", "parameter_name", "parameter", "param", "name", "اسم البارامتر", "البارامتر"]),
        ("value", ["value", "val", "setting_value", "القيمه", "قيمه"]),
        ("unit", ["unit", "uom", "الوحده"]),
        ("min", ["min_value", "min value", "minimum", "min", "اقل قيمه", "الحد الادني"]),
        ("max", ["max_value", "max value", "maximum", "max", "اكبر قيمه", "اكثر قيمه", "الحد الاقصي"]),
        ("sort_order", ["sort_order", "sort order", "sortorder", "order", "seq", "ترتيب", "الترتيب"]),
    ],
    "param_defs": [
        ("param_name", ["param_name", "param name", "paramname", "parameter_name", "parameter", "param", "name", "اسم البارامتر", "البارامتر"]),
        ("unit", ["unit", "uom", "الوحده"]),
        ("category", ["category", "group", "type", "التصنيف", "النوع"]),
    ],
    "checklist": [
        ("item_no", ["item_no", "item no", "no", "رقم"]),
        ("setup_id", ["setup_id", "setup id", "setup", "كود الاعداد"]),
        ("text_en", ["text_en", "english", "check_en", "en"]),
        ("text_ar", ["text_ar", "arabic", "check_ar", "عربي", "ar"]),
    ],
}

# أسماء الشيتات اللي بنقبلها (بالمقارنة المرنة)
SHEET_ALIASES = {
    "settings": ["settings", "setting", "setups", "setup", "run settings", "الاعدادات", "اعدادات التشغيل"],
    "parameters": ["parameters", "parameter", "params", "param", "parameter values", "البارامترات"],
    "parameter_defs": ["parameter_defs", "param_defs", "parameterdefs", "parameter defs", "parameter_definitions",
                       "parameter definitions", "defs", "definitions", "تعريفات البارامترات"],
    "checklist": ["checklist", "check list", "pre run check", "prerun checklist", "قائمه الفحص", "قايمه الفحص"],
}

SOP_STEP_FIELDS = [
    ("tool", ["الادوات"]),
    ("text", ["الخطوات"]),
    ("time", ["الزمن"]),
    ("seq", ["التسلسل", "step number", "رقم الخطوة"]),
    ("notes", ["ملاحظات"]),
    ("applies_to", ["ينطبق علي", "ينطبق على"]),
]

SOP_SHEETS = [
    ("SOP MOLD", "اسطمبة"),
    ("SOP RESIN", "خامة"),
    ("SOP LUBRICATION", "تشحيم"),
    ("LS", "تشحيم LS"),
    ("LISONG", "تشحيم LISONG"),
    ("HAITIAN", "تشحيم HAITIAN"),
    ("BOLE", "تشحيم BOLE"),
    ("LM", "تشحيم LM"),
    ("SOP CHILLER", "شيلر"),
    ("SOP DRYER", "مجفف"),
    ("SOP COMPRESSOR", "كومبروسر"),
    ("SOP COOLING TOWER", "برج تبريد"),
]
SOP_SLUG = {"SOP MOLD": "mold", "SOP RESIN": "resin", "SOP LUBRICATION": "lubrication",
            "LS": "ls", "LISONG": "lisong", "HAITIAN": "haitian", "BOLE": "bole", "LM": "lm",
            "SOP CHILLER": "chiller", "SOP DRYER": "dryer", "SOP COMPRESSOR": "compressor",
            "SOP COOLING TOWER": "cooling_tower"}
BRAND_SOP_SHEETS = {"LS", "LISONG", "HAITIAN", "BOLE", "LM"}
BRAND_SOP_NORM = set(norm(x) for x in BRAND_SOP_SHEETS)
# أقل عدد خطوات نقبله من ورقة في SOP_Sheets.xlsx قبل ما تتحل محل ورقة شغالة.
# أقل من كده معناها إن الشيت مقروء غلط (بلوكات، خلايا مدمجة، عنوان مختلف)،
# فبنسيب الورقة القديمة زي ما هي بدل ما نضيّع SOP كان شغال.
MIN_SOP_STEPS = 5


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


# ------------------------------------------------ قارئ سريع لملف الشيتات التانية
# SOP_Sheets.xlsx ممكن يكون كبير (فيه صور كتير)، فبنقراه من جوه الـzip على طول
# بدل ما نحمّل الملف كله في الرام. النتيجة نفس شكل ورقة openpyxl اللي parse_sop فاهمه.


class _XCell:
    __slots__ = ("value",)

    def __init__(self, v):
        self.value = v


class _XImg:
    """شكل صورة openpyxl بالحد الأدنى اللي save_images بيستخدمه."""

    def __init__(self, row0, data):
        class _From(object):
            pass

        class _Anchor(object):
            pass

        a = _Anchor()
        a._from = _From()
        a._from.row = row0
        self.anchor = a
        self._bytes = data

    def _data(self):
        return self._bytes


class _XSheet:
    """ورقة بديلة: نفس max_row / max_column / cell / _images."""

    def __init__(self, name, grid, images, max_row, max_col):
        self.title = name
        self._grid = grid
        self._images = images
        self.max_row = max_row
        self.max_column = max_col

    def cell(self, r, c):
        return _XCell(self._grid.get((r, c), ""))


def _x_text(el):
    return "".join((t.text or "") for t in el.iter() if t.tag.endswith("}t"))


def _x_col(ref):
    m = re.match(r"([A-Z]+)(\d+)$", (ref or "").upper())
    if not m:
        return 0, 0
    col = 0
    for ch in m.group(1):
        col = col * 26 + (ord(ch) - 64)
    return int(m.group(2)), col


def _x_rels(z, path):
    """يقرا ملف العلاقات اللي جنب path ويرجع {id: target}."""
    rel = path.rsplit("/", 1)
    rel_path = rel[0] + "/_rels/" + rel[1] + ".rels"
    out = {}
    try:
        data = z.read(rel_path)
    except KeyError:
        return out
    for m in re.finditer(r"<Relationship\b[^>]*>", data.decode("utf-8", "ignore")):
        el = m.group(0)
        rid = re.search(r'Id="([^"]+)"', el)
        tgt = re.search(r'Target="([^"]+)"', el)
        if rid and tgt:
            out[rid.group(1)] = html.unescape(tgt.group(1))
    return out


def _x_path(base, target):
    target = target.replace("\\", "/")
    if target.startswith("xl/"):
        return target
    if target.startswith("/"):
        return target.lstrip("/")
    parts = base.split("/")[:-1]
    for seg in target.split("/"):
        if seg == "..":
            if parts:
                parts.pop()
        elif seg and seg != ".":
            parts.append(seg)
    return "/".join(parts)


def _x_images_pos(z, sheet_path):
    """[(row, col, bytes)] لكل صورة، بالصف والعمود اللي هي ملزوقة فيه."""
    out = []
    rels = _x_rels(z, sheet_path)
    # ملحوظة: لو ملف الرسم موجود والصور موجودة بس علاقات الشيت بالرسم ضايعة،
    # ترتيب الصور بالنسبة للخطوات مش معروف. مش بنخمّن — بنسيب الشيت من غير صور
    # أحسن ما نحط صورة غلط جنب خطوة.
    drawings = [_x_path(sheet_path, t) for t in rels.values() if "drawing" in t.lower()]
    for dpath in drawings:
        try:
            dxml = z.read(dpath).decode("utf-8", "ignore")
        except KeyError:
            continue
        drels = _x_rels(z, dpath)
        if not drels:
            continue
        for anchor in re.finditer(r"<(?:xdr:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b(.*?)</(?:xdr:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)>", dxml, re.S):
            body = anchor.group(1)
            mrow = re.search(r"<(?:xdr:)?from>.*?<(?:xdr:)?row>(\d+)</(?:xdr:)?row>", body, re.S)
            mcol = re.search(r"<(?:xdr:)?from>.*?<(?:xdr:)?col>(\d+)</(?:xdr:)?col>", body, re.S)
            row = (int(mrow.group(1)) + 1) if mrow else 1
            col = (int(mcol.group(1)) + 1) if mcol else 1
            for blip in re.finditer(r'r:embed="([^"]+)"', body):
                media = drels.get(blip.group(1), "")
                if not media:
                    continue
                try:
                    out.append((row, col, z.read(_x_path(dpath, media))))
                except KeyError:
                    pass
    return out


def _x_images(z, sheet_path):
    """{row: [bytes]} — بيستخدم نفس منطق _x_images_pos عشان الحالتين متطابقتين."""
    out = {}
    for row, _col, blob in _x_images_pos(z, sheet_path):
        out.setdefault(row, []).append(blob)
    return out


def _sheet_image_list(z, sheet_path):
    """[(row, col, media_path)] — كل صورة ملزوقة في الشيت، بالصف والعمود ومسارها جوه الملف."""
    out = []
    rels = _x_rels(z, sheet_path)
    drawings = [_x_path(sheet_path, t) for t in rels.values() if "drawing" in t.lower()]
    for dpath in drawings:
        try:
            dxml = z.read(dpath).decode("utf-8", "ignore")
        except KeyError:
            continue
        drels = _x_rels(z, dpath)
        if not drels:
            continue
        for anchor in re.finditer(r"<(?:xdr:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)\b(.*?)</(?:xdr:)?(?:twoCellAnchor|oneCellAnchor|absoluteAnchor)>", dxml, re.S):
            body = anchor.group(1)
            mrow = re.search(r"<(?:xdr:)?from>.*?<(?:xdr:)?row>(\d+)</(?:xdr:)?row>", body, re.S)
            mcol = re.search(r"<(?:xdr:)?from>.*?<(?:xdr:)?col>(\d+)</(?:xdr:)?col>", body, re.S)
            row = (int(mrow.group(1)) + 1) if mrow else 1
            col = (int(mcol.group(1)) + 1) if mcol else 1
            for blip in re.finditer(r'r:embed="([^"]+)"', body):
                media = drels.get(blip.group(1), "")
                if media:
                    out.append((row, col, _x_path(dpath, media)))
    return out


def _sheet_path_of(z, sheet):
    """مسار xml بتاع الشيت من اسمه."""
    wbxml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
    rels = _x_rels(z, "xl/workbook.xml")
    for m in re.finditer(r"<sheet\b[^>]*>", wbxml):
        el = m.group(0)
        nm = re.search(r'name="([^"]+)"', el)
        rid = re.search(r'r:id="([^"]+)"', el)
        if nm and rid and norm(html.unescape(nm.group(1))) == norm(sheet):
            return _x_path("xl/workbook.xml", rels.get(rid.group(1), ""))
    return None


def _img_hash_path(data):
    """يحفظ الصورة ببصمتها — نفس الصورة ما تتخزنش مرتين."""
    try:
        sha = hashlib.sha1(data).hexdigest()
    except Exception:
        return ""
    rel = os.path.join("img", sha[:2], sha[2:16] + ".jpg")
    path = os.path.join(ASSETS, rel)
    if os.path.exists(path):
        return rel.replace(os.sep, "/")
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        im = Image.open(BytesIO(data)).convert("RGB")
        im.thumbnail((1100, 1100))
        im.save(path, "JPEG", quality=82, optimize=True)
    except Exception:
        return ""
    return rel.replace(os.sep, "/")


@st.cache_data(ttl=1800, show_spinner=False)
def sheet_image_count(path, size, mtime, sheet):
    """عدد صور الشيت — من غير ما نفك ضغط الصور نفسها."""
    import zipfile

    try:
        with zipfile.ZipFile(path) as z:
            target = _sheet_path_of(z, sheet)
            if not target:
                return 0
            return len(_sheet_image_list(z, target))
    except Exception:
        return 0


@st.cache_data(ttl=1800, show_spinner=False)
def sheet_images(path, size, mtime, sheet):
    """{row: [مسارات]} — كل صور الشيت محفوظة ببصمتها في assets/img."""
    import zipfile

    out = {}
    try:
        with zipfile.ZipFile(path) as z:
            target = _sheet_path_of(z, sheet)
            if not target:
                return {}
            for row, _col, media in _sheet_image_list(z, target):
                try:
                    blob = z.read(media)
                except KeyError:
                    continue
                pp = _img_hash_path(blob)
                if pp:
                    out.setdefault(row, []).append(pp)
    except Exception:
        return {}
    return out


@st.cache_data(ttl=1800, show_spinner=False)
def media_count(path, size, mtime):
    """عدد الصور المخزنة جوه الملف نفسه (xl/media)."""
    import zipfile

    try:
        with zipfile.ZipFile(path) as z:
            return sum(1 for n in z.namelist() if n.startswith("xl/media/"))
    except Exception:
        return 0


def sheet_images_block(f, sheet, key_prefix=""):
    """يعرض كل صور الشيت تحت بعض، كل مجموعة تحت عنوان صفها."""
    imgs = sheet_images(f["path"], f["size"], f["mtime"], sheet)
    total = sum(len(v) for v in imgs.values())
    if not total:
        return 0
    _cap = 12
    st.markdown('<div class="sec">صور الشيت (%d صورة)</div>' % total, unsafe_allow_html=True)
    if total > _cap:
        st.caption("أول %d صورة معروضة، والباقي جوه «باقي الصور». كل صورة تحت عنوان صفها."
                   % _cap)
    else:
        st.caption("كل صورة تحت عنوان الصف اللي هي فيه — مفيش صورة متشالة.")
    _shown = {"n": 0}
    _rest = []
    tbl = None
    for row in sorted(imgs):
        first = ""
        try:
            if tbl is None:
                tbl = _sheet_table(f["path"], f["size"], f["mtime"], sheet)
            if 0 < row - 1 <= len(tbl["rows"]):
                first = (tbl["rows"][row - 1][0] or "").strip()
        except Exception:
            first = ""
        _head = first or ("صف %d" % row)
        for pp in imgs[row]:
            full = os.path.join(ASSETS, pp)
            if not os.path.exists(full):
                continue
            if _shown["n"] < _cap:
                if _shown["n"] == 0 or imgs[row].index(pp) == 0:
                    st.markdown('<div class="sub">\u2066%s\u2069</div>' % esc(_head),
                                unsafe_allow_html=True)
                st.image(full, width=320)
                _shown["n"] += 1
            else:
                _rest.append((_head, full))
    if _rest:
        with st.expander("باقي الصور (%d)" % len(_rest)):
            _last = None
            for _h, _fp in _rest:
                if _h != _last:
                    st.markdown('<div class="sub">\u2066%s\u2069</div>' % esc(_h), unsafe_allow_html=True)
                    _last = _h
                st.image(_fp, width=320)
    return total


def _x_sheet(z, sheet_path, name, sst):
    """يقرا قيم ورقة واحدة + صورها."""
    import xml.etree.ElementTree as ET

    grid = {}
    max_row = max_col = 0
    try:
        data = z.read(sheet_path)
    except KeyError:
        return None
    for _ev, el in ET.iterparse(BytesIO(data), events=("end",)):
        if not el.tag.endswith("}c"):
            continue
        row, col = _x_col(el.get("r"))
        t = el.get("t")
        val = ""
        if t == "s":
            v = el.find("{*}v")
            try:
                val = sst[int(v.text)] if v is not None and v.text is not None else ""
            except (ValueError, IndexError):
                val = ""
        elif t == "inlineStr":
            val = _x_text(el)
        else:
            v = el.find("{*}v")
            val = (v.text or "") if v is not None else ""
        val = (val or "").strip()
        if val:
            grid[(row, col)] = val
            if row > max_row:
                max_row = row
            if col > max_col:
                max_col = col
        el.clear()
    images = _x_images(z, sheet_path)
    return _XSheet(name, grid, [_XImg(r - 1, b) for r, bs in sorted(images.items()) for b in bs],
                   max_row, max_col)


# ------------------------------------------------------ LUBRICATION (ملف البلوكات)
# ملف LUBRICATION.xlsx مش جدول واحد: خمس بلوكات جانب بعض، كل بلوك ماركة،
# فيه عمود صور وعمود خطوات. بنحوّله لخمس SOP منفصلة بصورها.

def _machine_codes(text):
    """أرقام المكن من نص زي "LS (IN24)" أو "(IN 15 ,7,18)"."""
    t = txt(text).upper()
    codes = []
    for grp in re.findall(r"\(([^)]*)\)", t):
        if "IN" in grp:
            for n in re.findall(r"\d+", grp):
                codes.append("IN %d" % int(n))
    if not codes:
        for n in re.findall(r"IN\s*(\d+)", t):
            codes.append("IN %d" % int(n))
    return list(dict.fromkeys(codes))


MAKER_BRANDS = ["LISONG", "HAITIAN", "BOLE", "LM", "LS"]


def _brand_of(model):
    """اسم صانع الماكينة من خانة الموديل: LISONG 600 -> LISONG، BOLE 250 -> BOLE."""
    m = norm(model).upper()
    if not m:
        return ""
    for b in MAKER_BRANDS:  # الأطول الأول عشان LISONG قبل LS
        if m == b or m.startswith(b + " ") or m.startswith(b + "-"):
            return b
    return ""


def parse_lubrication_matrix(path, assets_dir=None):
    import zipfile

    if not path or not os.path.exists(path):
        return []
    out = []
    try:
        with zipfile.ZipFile(path) as z:
            wbxml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
            rels = _x_rels(z, "xl/workbook.xml")
            paths = {}
            for m in re.finditer(r"<sheet\b[^>]*>", wbxml):
                el = m.group(0)
                nm = re.search(r'name="([^"]+)"', el)
                rid = re.search(r'r:id="([^"]+)"', el)
                if nm and rid and rels.get(rid.group(1)):
                    paths[nm.group(1)] = _x_path("xl/workbook.xml", rels[rid.group(1)])
            sst = []
            try:
                for _ev, el in ET_parse(z.read("xl/sharedStrings.xml")):
                    if el.tag.endswith("}si"):
                        sst.append(_x_text(el))
                        el.clear()
            except KeyError:
                pass
            for name, sheet_path in paths.items():
                ws = _x_sheet(z, sheet_path, name, sst)
                if ws is None:
                    continue
                grid = ws._grid
                imgs = _x_images_pos(z, sheet_path)
                hdr_row = None
                for r in range(1, min(ws.max_row, 15) + 1):
                    rowtxt = [txt(grid.get((r, c), "")) for c in range(1, min(ws.max_column, 40) + 1)]
                    if sum(1 for v in rowtxt if "خطوات" in norm(v)) >= 2:
                        hdr_row = r
                        break
                if not hdr_row:
                    continue
                title_row, mach_row = hdr_row - 2, hdr_row - 1
                cols = [c for c in range(1, ws.max_column + 1)
                        if "خطوات" in norm(grid.get((hdr_row, c), ""))]
                for step_col in cols:
                    # الشيت: عمود الصور، بعده عمود الخطوات، وبعده رقم الخطوة
                    img_col = step_col - 1
                    num_col = step_col + 1
                    title = txt(grid.get((title_row, step_col), "")) or txt(grid.get((title_row, img_col), ""))
                    mach = txt(grid.get((mach_row, step_col), "")) or txt(grid.get((mach_row, img_col), ""))
                    brand = re.sub(r"(?i)^lubrication\s*(of)?\s*", "", title).replace("MACHINE", "").strip()
                    brand = re.sub(r"\s+", " ", brand).strip() or ("%s %d" % (name, step_col))
                    steps = []
                    for r in range(hdr_row + 1, ws.max_row + 1):
                        body = txt(grid.get((r, step_col), ""))
                        num = txt(grid.get((r, num_col), ""))
                        if not body and not num:
                            continue
                        if not body:
                            body, num = num, ""
                        photos = [b for (ir, ic, b) in imgs
                                  if ir == r and ic in (img_col, step_col, num_col)]
                        paths_img = _save_bytes(photos, "lub_%s" % re.sub(r"\W+", "_", brand.lower()), r)
                        steps.append({"row": r, "seq": num, "tool": "", "text": body, "time": "",
                                      "time_unit": "", "notes": "", "images": paths_img, "block": "",
                                      "machines": []})
                    if not steps:
                        continue
                    codes = _machine_codes(mach)
                    out.append({"sheet": "LUBRICATION %s" % brand.upper(), "label": "تشحيم %s" % brand.upper(),
                                "slug": "lub_%s" % re.sub(r"\W+", "_", brand.lower()),
                                "title": title or ("LUBRICATION %s" % brand),
                                "columns": ["الصور", "الخطوات"], "steps": steps, "blocks": [],
                                "applies_to": " / ".join(codes), "machines": codes,
                                "source_file": os.path.basename(path)})
    except Exception:
        return out
    return out


def _save_bytes(blobs, slug, row):
    """يحفظ صور صف في assets/sop/<slug>/ ويرجع المسارات."""
    paths = []
    if not blobs:
        return paths
    out_dir = os.path.join(ASSETS, "sop", slug)
    try:
        os.makedirs(out_dir, exist_ok=True)
    except OSError:
        return paths
    for i, data in enumerate(blobs):
        path = os.path.join(out_dir, "r%02d_%d.jpg" % (row, i))
        try:
            im = Image.open(BytesIO(data)).convert("RGB")
            im.thumbnail((1100, 1100))
            im.save(path, "JPEG", quality=82, optimize=True)
        except Exception:
            continue
        paths.append(os.path.relpath(path, ASSETS).replace(os.sep, "/"))
    return paths


def _is_resin_file(path):
    """ملف الخامة المخصص: اسمه فيه resin أو خامة."""
    lab = norm(os.path.basename(str(path or "")))
    return ("resin" in lab) or (norm("خامة") in lab)


def _sop_title_cell(ws, hr):
    """عنوان الورقة فوق صف العناوين، لو فيه كلمة SOP (زي «SOP OF RESIN»)."""
    try:
        for r in range(1, max(2, hr)):
            for c in range(1, min(ws.max_column or 1, 12) + 1):
                v = txt(ws.cell(r, c).value)
                if v and "sop" in norm(v):
                    return v
    except Exception:
        return ""
    return ""


# --------------------------------------------------- شيتات المكن والمعدات الجديدة
# ملفات الماركة (BOLE/HAITIAN/LISONG/LM/LS/WINTEC) وملفات المعدات
# (chiller/compressor/cooling tower/dryer/crusher/mixer/shredder) بقت بتتقرا
# بنفس محرك الـSOP القديم، من غير أي تغيير في شكل الشاشات.
_EQ_LABELS = {"chiller": "شيلر", "compressor": "كومبروسر", "cooling tower": "برج تبريد",
              "dryer": "مجفف", "crusher": "كسارة", "mixer": "خلاط", "shredder": "مفرمة"}
_BRANDS = ("BOLE", "HAITIAN", "LISONG", "WINTEC", "LM", "LS")


def _slug_of(v):
    return re.sub(r"[^a-z0-9]+", "_", str(v or "").lower()).strip("_") or "x"


def _machines_in_text(*vals):
    """أرقام المكن من نص العنوان: (IN 9,25,26) ← ['IN 9','IN 25','IN 26']."""
    out = []
    for v in vals:
        for m in re.finditer(r"IN\s*([0-9][0-9\s,،\-]*)", str(v or ""), re.I):
            for num in re.findall(r"\d+", m.group(1)):
                c = "IN %s" % num
                if c not in out:
                    out.append(c)
    return out


def _parse_any_steps(ws, canon, label, slug):
    """قراءة جدول خطوات عنوان عموده «خطوات …» مش «الخطوات» بالظبط (شيتات الصيانة)."""
    hr = None
    for r in range(1, min(ws.max_row, 12) + 1):
        for c in range(1, ws.max_column + 1):
            v = txt(ws.cell(r, c).value)
            if v and "خطوات" in norm(v):
                hr = r
                break
        if hr:
            break
    if hr is None:
        return None
    headers = [(c, txt(ws.cell(hr, c).value)) for c in range(1, ws.max_column + 1)]
    headers = [(c, h) for c, h in headers if h]
    steps_col = next((c for c, h in headers if "خطوات" in norm(h)), None)
    if steps_col is None:
        return None
    time_col = next((c for c, h in headers if "الزمن" in norm(h)), None)
    seq_col = next((c for c, h in headers if "التسلسل" in norm(h)), None)
    img_col = next((c for c, h in headers if norm(h) == norm("الصور")), None)
    if seq_col is None:
        cand = steps_col + 1
        nums = [txt(ws.cell(r, cand).value) for r in range(hr + 1, ws.max_row + 1)]
        nums = [n for n in nums if n]
        if nums and all(re.fullmatch(r"\d+", n) for n in nums):
            seq_col = cand
    try:
        images_by_row = save_images(ws, slug)
    except Exception:
        images_by_row = {}
    title = ""
    for r in range(1, hr):
        vals = [txt(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        vals = [v for v in vals if v]
        if len(vals) == 1 and len(vals[0]) >= 4:
            title = vals[0]
    steps = []
    for r in range(hr + 1, ws.max_row + 1):
        t = txt(ws.cell(r, steps_col).value)
        tm = txt(ws.cell(r, time_col).value) if time_col else ""
        if not t and not tm:
            continue
        steps.append({"row": r, "seq": txt(ws.cell(r, seq_col).value) if seq_col else "",
                      "tool": "", "text": t, "time": tm, "time_unit": "دقيقة",
                      "notes": "", "images": images_by_row.get(r, []),
                      "block": "", "machines": []})
    if not steps:
        return None
    return {"sheet": canon, "label": label, "slug": slug, "title": title, "steps": steps,
            "applies_to": "", "machines": []}


def _extra_sop_sheet(name, fname):
    """اسم شيت جديد ← (اسم الـSOP، اللابل، السلَغ) أو None لو مش من النوع ده."""
    raw = str(name or "").strip()
    if not raw:
        return None
    low = raw.lower()
    fl = str(fname or "").lower()
    stage = "تشغيل" if "تشغيل" in raw else ("صيانه" if ("صيانه" in raw or "صيانة" in raw) else "")
    brand = ""
    for b in _BRANDS:
        if b.lower() in fl:
            brand = b
            break
    if low.startswith("sop"):
        base = re.sub(r"^sop\s*(of\s*)?", "", raw, flags=re.I)
        base = re.sub(r"(تشغيل|صيانه|صيانة)", "", base).strip(" -_")
        if not base:
            return None
        lbl = _EQ_LABELS.get(base.lower(), base)
        if stage:
            return ("SOP %s — %s" % (base.upper(), stage), "%s — %s" % (lbl, stage),
                    "eq_%s_%s" % (_slug_of(base), "op" if stage == "تشغيل" else "mtn"))
        return ("SOP %s" % base.upper(), lbl, "eq_%s" % _slug_of(base))
    if low.endswith("machine") or "maintenance of" in low:
        b = brand or re.sub(r"\s*machine$", "", raw, flags=re.I).strip()
        if not b:
            return None
        return ("MAINTENANCE %s" % b.upper(), b.upper(), "mt_%s" % _slug_of(b))
    if low.startswith("lubrication"):
        b = brand or re.sub(r"^lubrication\s*", "", raw, flags=re.I).strip() or "MACHINE"
        return ("LUBRICATION %s" % b.upper(), b.upper(), "lb_%s" % _slug_of(b))
    return None


def parse_sop_file(path):
    """SOP من SOP_Sheets.xlsx (لو موجود). بيرجع [] لو الملف مش موجود أو فاضي."""
    import zipfile

    if not path or not os.path.exists(path):
        return []
    out = []
    try:
        with zipfile.ZipFile(path) as z:
            wb = z.read("xl/workbook.xml").decode("utf-8", "ignore")
            rels = _x_rels(z, "xl/workbook.xml")
            sst = []
            try:
                for _ev, el in ET_parse(z.read("xl/sharedStrings.xml")):
                    if el.tag.endswith("}si"):
                        sst.append(_x_text(el))
                        el.clear()
            except KeyError:
                pass
            paths = {}
            for m in re.finditer(r"<sheet\b[^>]*>", wb):
                el = m.group(0)
                nm = re.search(r'name="([^"]+)"', el)
                rid = re.search(r'r:id="([^"]+)"', el)
                if not nm or not rid:
                    continue
                name = html.unescape(nm.group(1))
                target = rels.get(rid.group(1), "")
                if target:
                    paths[name] = _x_path("xl/workbook.xml", target)
            lookup = {norm(n): n for n in paths}
            for sheet, label in SOP_SHEETS:
                real = lookup.get(norm(sheet))
                if not real:
                    continue
                ws = _x_sheet(z, paths[real], sheet, sst)
                if ws is None:
                    continue
                try:
                    sop = parse_sop(ws, sheet, label, SOP_SLUG[sheet])
                except Exception:
                    continue
                if sop and sop.get("steps"):
                    sop["source_file"] = os.path.basename(path)
                    out.append(sop)
            # ملف الخامة المخصص: الورقة اسمها Sheet1 والعنوان جواها «SOP OF RESIN».
            # بنقراه بالعنوان، وبس لما مفيش ورقة اتطابقت بالاسم، وبس للملفات اللي اسمها resin/خامة.
            if not out and _is_resin_file(path):
                for name in paths:
                    ws = _x_sheet(z, paths[name], name, sst)
                    if ws is None:
                        continue
                    hr = find_header_row(ws, SOP_STEP_FIELDS)
                    if hr is None:
                        continue
                    title = _sop_title_cell(ws, hr)
                    if not title:
                        continue
                    try:
                        sop = parse_sop(ws, "SOP RESIN", "خامة", SOP_SLUG["SOP RESIN"])
                    except Exception:
                        sop = None
                    if sop and sop.get("steps"):
                        sop["source_file"] = os.path.basename(path)
                        sop["from_title"] = title
                        sop["dedicated_resin"] = True
                        out.append(sop)
                        break
            # ملفات المكن والمعدات الجديدة: صيانة/تزييت/تشغيل لكل نوع
            _have = {norm(x["sheet"]) for x in out}
            for _name in paths:
                _info = _extra_sop_sheet(_name, os.path.basename(path))
                if not _info:
                    continue
                _canon, _label, _slug = _info
                if norm(_canon) in _have:
                    continue
                _ws = _x_sheet(z, paths[_name], _name, sst)
                if _ws is None:
                    continue
                try:
                    _sop = parse_sop(_ws, _canon, _label, _slug)
                except Exception:
                    _sop = None
                if not _sop or not _sop.get("steps"):
                    try:
                        _sop = _parse_any_steps(_ws, _canon, _label, _slug)
                    except Exception:
                        _sop = None
                if not _sop or not _sop.get("steps"):
                    continue
                _sop["source_file"] = os.path.basename(path)
                _sop["equipment"] = True
                _head = " ".join(txt(_ws.cell(_r, _c).value) for _r in range(1, 7)
                                 for _c in range(1, min(_ws.max_column, 8) + 1))
                _ms = _machines_in_text(_head)
                if _ms:
                    _sop["machines"] = _ms
                out.append(_sop)
                _have.add(norm(_canon))
    except Exception:
        return []
    return out


def ET_parse(data):
    import xml.etree.ElementTree as ET

    return ET.iterparse(BytesIO(data), events=("end",))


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
        "confirmed": "23/12/2026",
        "note": "الكود S220783 اتدمج مع 588137 — اتأكد من المصنع إنهم نفس الاسطمبة (23/12/2026).",
    },
    {
        "kind": "mold_alias",
        "code": "3040ER0004",
        "alias": "3040ER0006",
        "confirmed": "23/12/2026",
        "note": "الكود 3040ER0006 اتوحّد مع 3040ER0004 — اتأكد من المصنع (23/12/2026).",
    },
    {
        "kind": "mold_alias",
        "code": "D-588236",
        "alias": "588236",
        "confirmed": "23/12/2026",
        "note": "الكود 588236 هو نفسه D-588236 — اتأكد من المصنع (23/12/2026).",
    },
    {
        "kind": "mold_alias",
        "code": "MAM660179",
        "alias": "MA660179",
        "confirmed": "23/12/2026",
        "note": "الكود MA660179 هو نفسه MAM660179 — اتأكد من المصنع (23/12/2026).",
    },
    # كل النقط اللي كانت هنا اتأكدت من المصنع يوم 23/12/2026 — مفيش نقط مراجعة مفتوحة.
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
            if f.get("confirmed"):
                continue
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


SETTINGS_SHEETS = ("settings", "parameters", "parameter_defs")
HEADER_KEYS = ["date", "cavities", "clamp_force", "product_name", "weight_g", "model_vendor", "compressor_pressure",
               "robot_speed", "robot_time", "hot_runner_count", "hr_type", "valve_gate", "nozzle_rd", "coil_count",
               "resin_type", "color", "scrap_ratio", "drying_hrs", "drying_capacity", "purge_in_out", "air_pipe_dia", "reason_of_change", "reason_of_change_2", "note_of_startup", "water_notes", "acceptance_notes",
               "quality_handling", "drying_temp", "client", "model", "mb_code", "mb_color", "mb_pct",
               "material_type", "hourly_output", "min_dryer_capacity", "dryer_kg_h", "dryer_check",
               "product_sop", "tools_required", "workers_count"]
HEADER_LABELS = [
    ("date", "التاريخ"), ("cavities", "عدد العيون"), ("clamp_force", "قوة القفل (TON)"), ("weight_g", "وزن المنتج (جرام)"),
    ("compressor_pressure", "ضغط الكومبروسر (bar)"), ("model_vendor", "الموديل / العميل"),
    ("air_pipe_dia", "قطر ماسورة الهواء"), ("nozzle_rd", "نوزل الاسطمبة (mm)"),
    ("robot_speed", "سرعة الروبوت"), ("robot_time", "زمن الروبوت (ث)"), ("hot_runner_count", "عدد سخانات الاسطمبة"),
    ("hr_type", "نوع سخانات الاسطمبة"), ("valve_gate", "كهرباء جهاز البلوف"), ("coil_count", "بلوف الهواء في الاسطمبة"),
    ("resin_type", "نوع الخامة"), ("color", "اللون / نسبة الماستر"), ("scrap_ratio", "نسبة الكسر (%)"),
    ("client", "العميل"), ("model", "الموديل"), ("material_type", "نوع الخامة (من شيت الخامات)"),
    ("mb_code", "كود الماستر باتش"), ("mb_color", "لون الماستر باتش"), ("mb_pct", "نسبة الماستر باتش"),
    ("hourly_output", "الانتاج في الساعة (قطعة)"),
    ("dryer_kg_h", "استهلاك الخامة (كجم/ساعة)"), ("min_dryer_capacity", "أقل سعة مجفف مطلوبة (كجم)"),
    ("dryer_check", "مجفف الماكينة"),
    ("drying_hrs", "التجفيف (ساعات)"), ("drying_capacity", "سعة المجفف"), ("purge_in_out", "بيرج دخول/خروج"),
    ("product_sop", "SOP المنتج"), ("tools_required", "الأدوات المطلوبة"), ("workers_count", "عدد العمال"),
]
GROUP_ORDER = [
    ("times", "الأزمنة"), ("mold_close", "قفل الاسطمبة"), ("mold_open", "فتح الاسطمبة"),
    ("hold_pressure", "ضغط التثبيت"), ("injection", "الحقن"), ("suck_back", "السحب (Suck back)"),
    ("charge", "التحضير"), ("ejector_fwd", "الطارد للأمام"), ("ejector_bwd", "الطارد للخلف"),
    ("core_fwd", "الكور للأمام"), ("core_bwd", "الكور للخلف"), ("heaters", "السخانات"),
    ("water", "المياه"), ("heater_controller", "سخانات الاسطمبة"), ("nozzle", "الفرن"), ("egm", "EGM"), ("acceptance", "معايير القبول"),
]
STATUS_OK = "معتمد"
# إعداد كان معتمد واتعدّل: مش معتمد تاني لحد ما يعتمده من جديد.
STATUS_RECHECK = "محتاج إعادة اعتماد"
STATUS_RECHECK_N = norm(STATUS_RECHECK)   # للمقارنة: norm بيوحّد الهمزات والتاء المربوطة
# مفيش أي كود ولا بصمة كود مكتوبة في الملف — الأكواد كلها من Streamlit Secrets بس:
# APPROVE_CODE (اعتماد) و EDIT_CODE (تعديل) و DELETE_CODE (مسح).
# مفيش أي رجوع من كود لكود: لو السر مش متظبط، العملية بتترفض برسالة واضحة.


def _secret_code(name):
    """كود من Streamlit Secrets بالاسم — فاضي لو مش متظبط."""
    return str(_secret(name) or "").strip()


def _code_set(which):
    """السر متظبط عند المسؤول؟ which = APPROVE_CODE / EDIT_CODE / DELETE_CODE."""
    return bool(_secret_code(which))


def _code_ok(which, v):
    """مقارنة الكود بالسر بمقارنة ثابتة الزمن (hmac.compare_digest).
    الكود الصح بيفتح التعديل/الحذف للجلسة دي 15 دقيقة — مش بديل عن كلمة سر المسؤول."""
    v = str(v or "").strip()
    secret = str(_secret_code(which) or "")
    if not v or not secret:
        return False
    ok = hmac.compare_digest(v.encode("utf-8"), secret.encode("utf-8"))
    if ok:
        try:
            st.session_state["_code_ok_at"] = time.time()
        except Exception:
            pass
    return ok


def _code_session_ok():
    """اتأكد كود صح في الجلسة دي قريب؟"""
    try:
        _t = float(st.session_state.get("_code_ok_at") or 0)
    except Exception:
        _t = 0
    return bool(_t) and (time.time() - _t) < 900


def approve_code_set():
    """كود الاعتماد متاح؟ (سر APPROVE_CODE بس)."""
    return _code_set("APPROVE_CODE")


def edit_code_set():
    """كود التعديل متاح؟ (سر EDIT_CODE)."""
    return _code_set("EDIT_CODE")


APPROVER_NAME = "محمد"        # اسم المعتمد ثابت — الكود بس هو اللي بيتكتب كل مرة


def approval_code_input(key):
    """خانة كود الاعتماد: بتتكتب كل مرة، مش بتتحفظ، والمتصفح مش بيتعرض يحفظها.
    الخانة جوه نموذج بيتمسح بعد كل إرسال، فبترجع فاضية في كل محاولة."""
    return st.text_input("كود الاعتماد", type="password", key=key,
                         autocomplete="new-password", placeholder="اكتب الكود كل مرة")


def approval_code_err(key):
    """رسالة خطأ الكود اللي اتقالت في المحاولة اللي فاتت (لو فيه)."""
    _e = st.session_state.pop(key + "_err", "")
    if _e:
        st.error(_e)


def clear_code_input(key):
    """مسح احتياطي لأي أثر للكود في حالة الجلسة (النموذج نفسه بيتمسح بعد الإرسال)."""
    try:
        st.session_state.pop(key, None)
    except Exception:
        pass


def code_fail(key, msg):
    """محاولة كود غلط: رسالة واضحة، والكود مش بيتحفظ في أي مكان."""
    clear_code_input(key)
    st.error(msg)


def approval_code_ok(v):
    """صحة كود الاعتماد: سر APPROVE_CODE بس. لو مش متظبط، مفيش اعتماد."""
    return _code_ok("APPROVE_CODE", v)


def edit_code_ok(v):
    """صحة كود تعديل الإعداد: سر EDIT_CODE بس."""
    return _code_ok("EDIT_CODE", v)


def code_err_msg(action="العملية"):
    """رسالة واحدة واضحة: الكود مش متظبط عند المسؤول، ولا الكود اللي اتكتب غلط."""
    if not (approve_code_set() or edit_code_set() or delete_code_set()):
        return ("الأكواد مش متظبطة عند المسؤول (APPROVE_CODE / EDIT_CODE / DELETE_CODE في Secrets) — "
                "%s مش هتتم." % action)
    return "الكود مش صح — %s زي ما هي." % action


def _sort_num(v):
    try:
        return float(str(v).replace(",", "."))
    except (TypeError, ValueError):
        return 1e9


def _flat(s):
    return norm(s).replace("_", " ").replace("-", " ").strip()


def scrap_pct_val(v):
    """نسبة الكسر نسبة مئوية دايمًا: 0.25 و 25 و "25%" كلهم يطلعوا 25.
    القيمة اللي مش رقم بتتساب زي ما هي."""
    t = txt(v).strip().replace("٪", "%").replace(" ", "")
    if not t:
        return v if v not in (None, "") else ""
    pct = t.endswith("%")
    core = t[:-1] if pct else t
    try:
        n = float(core.replace(",", "."))
    except (TypeError, ValueError):
        return v
    if not pct and 0 < n < 1:
        n = n * 100
    return "%g" % n


def find_sheet(wb, key, used=()):
    """يدور على شيت باسم مطابق أو قريب (حروف كبيرة/شرطة/مسافة) من غير ما ياخد شيت متاخد."""
    names = [n for n in wb.sheetnames if n not in used]
    aliases = [_flat(a) for a in SHEET_ALIASES[key]]
    for a in aliases:
        for n in names:
            if _flat(n) == a:
                return n
    for a in aliases:
        for n in names:
            nn = _flat(n)
            if a and (a in nn or nn in a):
                return n
    return None



# ------------------------------------------------------------------ إدخال سريع (quick_settings + quick_params)
QUICK_SETTINGS_FIELDS = TABLE_FIELDS["settings"]
QUICK_PARAM_FIELDS = [
    ("setup_id", ["setup_id", "setup id", "setup", "id", "كود الاعداد", "رقم الاعداد"]),
    ("param_name", ["param_name", "param name", "parameter", "param", "name", "اسم البارامتر", "البارامتر", "البند"]),
    ("values", ["values", "value", "vals", "القيم", "القيمه", "قيم"]),
    ("unit", ["unit", "uom", "الوحده"]),
    ("tolerance", ["tolerance", "tol", "السماحيه", "سماحيه"]),
]
QUICK_UNITS = {"speed": "%", "pressure": "bar", "position": "mm", "time": "s"}


def quick_resolve(name):
    """اسم بارامتر بحروف حرة (عربي/انجليزي) -> (group, param_name, unit) أو None لو مش معروف."""
    k = " " + norm(name).replace("_", " ").replace("-", " ").replace(".", " ") + " "
    has = lambda *ws: any(w in k for w in ws)
    sp = "speed" if has("speed", "سرعه") else None
    pr = "pressure" if has("pressure", "press", "ضغط") else None
    po = "position" if has("position", "postion", "pos ", "موقع", "مسافه") else None
    ti = "time" if has("time", "زمن", "وقت") else None
    pick = sp or pr or po
    delay = has("delay", "تاخير")
    if has("actual pressure", "ضغط فعلي"):
        return "times", "actual_pressure", "bar"
    if has("cushion", "caushion", "مخده"):
        return "times", "cushion", "mm"
    if has("cooling", "تبريد"):
        return "times", "cooling_time", "s"
    if has("cycle", "دوره"):
        return "times", "cycle_time", "s"
    if has("protection", "حمايه", "تامين"):
        return "times", "mold_protection", "s"
    side = lambda: "bwd" if has("bwd", "back", "خلف", "رجوع") else "fwd"
    group = None
    if has("mold close", "قفل"):
        group = "mold_close"
    elif has("mold open", "فتح"):
        group = "mold_open"
    elif has("hold", "تثبيت"):
        group = "hold_pressure"
        pick = pick or ("time" if ti else "pressure")
    elif has("suck", "سحب"):
        group = "suck_back"
    elif has("charge", "شحن"):
        group = "charge"
    elif has("ejector", "طارد"):
        group = "ejector_" + side()
        if delay:
            return "times", group + "_delay", "s"
    elif has("core", "كور"):
        group = "core_" + side()
        if delay:
            return "times", group + "_delay", "s"
    elif has("heater", "سخان", "heat"):
        return "heaters", "ACTUAL" if has("actual", "فعلي") else "SET", "C"
    elif has("egm"):
        group = "egm"
    elif has("nozzle", "نوزل"):
        group = "nozzle"
    elif has("inject", "حقن"):
        if ti and not pick:
            return "times", "injection_time", "s"
        group = "injection"
    if not group:
        return None
    if group in ("mold_close", "mold_open") and ti and not pick:
        return "times", group + "_time", "s"
    p = pick or ti
    if not p:
        return None
    return group, p, QUICK_UNITS.get(p, "")



def quick_resolve_ext(name):
    """الحالات الخاصة: مياه، نوزل تقدم/رجوع، EGM، كنترولر، قبول G، تحويل الهولد، بداية الكور.
    بيرجع (group, param, unit, mode) أو None. mode = "split" (مراحل بالسلاش) أو اسم المرحلة الثابتة."""
    k = " " + norm(name).replace("_", " ").replace("-", " ").replace(".", " ") + " "
    has = lambda *ws: any(w in k for w in ws)
    m = re.match(r"^\s*g\s*(\d+)\s*(?:قيمه|value|val)?\s*(\d)?\s*$", k)
    if m:
        nm = "G%s" % m.group(1) + (" قيمة %s" % m.group(2) if m.group(2) else "")
        return "acceptance", nm, "", ""
    if has("heater", "سخان") and has("nozzle", "نوزل"):
        return "heaters", "ACTUAL" if has("actual", "فعلي") else "SET", "C", "نوزل طويل"
    if has("switch", "تحويل") and has("hold", "تثبيت", "switch over", "switchover", "تحويل"):
        return "hold_pressure", "switch_over", "", ""
    if has("water", "مياه", "ماء", "موايه") or has("jaw", "slider", "boiler"):
        if has("movable", "متحرك"):
            st = "متحرك"
        elif has("fixed", "ثابت"):
            st = "ثابت"
        elif has("jaw"):
            st = "JAW"
        elif has("slider"):
            st = "SLIDER"
        else:
            st = ""
        if has("boiler", "بويلر"):
            return "water", "boiler_type", "", st
        if has("lines", "خطوط"):
            return "water", "lines", "", st
        if has("pipe", "diameter", "قطر"):
            return "water", "pipe_dia", "mm", st
        if has("source", "chiller", "مصدر") or (not st):
            return "water", "water_temp_source", "", ""
        return "water", "ACTUAL" if has("actual", "فعلي") else "SET", "C", st
    if has("controller", "كنترولر"):
        mm = re.search(r"(\d+)", k)
        pair = mm.group(1) if mm else "1"
        return "heater_controller", "SET" if has(" set ") else "NO", "", ("hc", pair)
    if has("nozzle", "نوزل") and has("advance", "تقدم", "retract", "رجوع", "ارجاع"):
        st = "advance" if has("advance", "تقدم") else "retract"
        if has("option", "اختيار"):
            return "nozzle", "option", "", st
        for w, nm, u in (("speed", "speed", ""), ("سرعه", "speed", ""), ("pressure", "pressure", ""), ("ضغط", "pressure", ""),
                         ("time", "time", "s"), ("زمن", "time", "s")):
            if has(w):
                return "nozzle", nm, u, st
        return None
    if has("egm"):
        for w, nm, u in (("delay", "delay_time", "s"), ("تاخير", "delay_time", "s"), ("pressure", "pressure", ""),
                         ("ضغط", "pressure", ""), ("time", "time", "s"), ("زمن", "time", "s")):
            if has(w):
                return "egm", nm, u, ""
        return None
    if has("core", "كور") and has("start", "بدايه"):
        side = "core_bwd" if has("bwd", "back", "خلف", "رجوع") else "core_fwd"
        return side, ("start selection" if has("selection", "اختيار") else "start position"), "", "split"
    return None


def quick_values(raw):
    """'30/40/60' -> ['30','40','60'] (فاضي = مرحلة مش مستخدمة)."""
    if isinstance(raw, datetime):  # الاكسل حوّل 5/10 لتاريخ
        return ["%d" % raw.day, "%d" % raw.month], True
    t = txt(raw)
    if not t:
        return [], False
    parts = re.split(r"[/\\|;؛،]", t)
    if len(parts) == 1 and len(t.split()) > 1:
        parts = t.split()
    return [x.strip() for x in parts], False


def quick_tol(raw):
    """±10 | 10 | 5-10 (يعني -5 و +10) | ±10% -> (lo, hi, percent) أو None."""
    t = txt(raw).replace("±", "+-").replace(" ", "").replace("(", "").replace(")", "")
    t = re.sub(r"\+-$", "", t) if re.match(r"^[\d.]+\+-$", t) else t
    if re.match(r"^[\d.]+\+-$", t):
        t = t[:-2]
    if not t:
        return None
    m = re.match(r"^(?:\+-|\+/-)?([\d.]+)(%)?$", t)
    if m:
        return float(m.group(1)), float(m.group(1)), bool(m.group(2))
    m = re.match(r"^-?([\d.]+)[-:]\+?([\d.]+)(%)?$", t)
    if m:
        return float(m.group(1)), float(m.group(2)), bool(m.group(3))
    raise ValueError(t)


def _g(x):
    return ("%.4f" % x).rstrip("0").rstrip(".")


def stage_of(mode, i):
    return mode if isinstance(mode, str) else "%s-%s" % (mode[1], "أ" if i == 1 else "ب")


def merge_quick(wb, qs_sheet, qp_sheet, setups, state):
    notes_all = state.setdefault("quick_notes", [])
    if not qs_sheet and not qp_sheet:
        return
    by_id = {norm(s["setup_id"]): s for s in setups}
    heads = {}
    if qs_sheet:
        rows, _, _ = read_table(wb[qs_sheet], QUICK_SETTINGS_FIELDS)
        for r in rows:
            sid = r.get("setup_id", "")
            if not sid:
                continue
            if norm(sid) in by_id:
                notes_all.append("setup_id %s مكرر (موجود قبل كده) فاتجاهلت سطر quick_settings" % sid)
                continue
            rec = {k: r.get(k, "") for k in HEADER_KEYS}
            rec.update({k: r.get(k, "") for k in ("product_id", "machine_id", "material_id", "mold_id", "version",
                                                  "status", "approved_by", "approved_date", "sop_ref", "notes")})
            rec.update({"setup_id": sid, "status_norm": norm(r.get("status", "")), "_row": r.get("_row"),
                        "params": [], "source": "quick_settings", "form_note": []})
            setups.append(rec)
            by_id[norm(sid)] = rec
            heads[norm(sid)] = rec
    if not qp_sheet:
        return
    rows, hdrs, _ = read_table(wb[qp_sheet], QUICK_PARAM_FIELDS)
    vcol = next((c for c, h in hdrs if match_field(h, QUICK_PARAM_FIELDS) == "values"), None)
    if vcol is None:
        notes_all.append("شيت quick_params مفيهوش عمود values")
        return
    for r in rows:
        sid = norm(r.get("setup_id", ""))
        s = heads.get(sid)
        if not s:
            if sid:
                notes_all.append("سطر في quick_params لإعداد مش موجود في quick_settings: %s" % r.get("setup_id"))
            continue
        name = r.get("param_name", "")
        vals, was_date = quick_values(wb[qp_sheet].cell(r["_row"], vcol).value)
        if not vals:
            continue
        if was_date:
            s["form_note"].append("القيمة في %s اتحولت لتاريخ في الاكسل واتصلحت لـ %s — الأفضل تكتب الخانة كنص" % (name, "/".join(vals)))
        mode = "split"
        ext_r = quick_resolve_ext(name)
        if ext_r:
            res, mode = ext_r[:3], ext_r[3]
        else:
            res = quick_resolve(name)
        if isinstance(mode, str) and mode != "split":
            vals = [wb[qp_sheet].cell(r["_row"], vcol).value]
            vals = [txt(vals[0])] if not isinstance(vals[0], datetime) else ["%d/%d" % (vals[0].day, vals[0].month)]
        if res is None:
            group, pname, unit = "", name, ""
            s["form_note"].append("اسم البارامتر مش معروف: %s (اتسجل زي ما هو من غير مجموعة)" % name)
        else:
            group, pname, unit = res
        unit = r.get("unit") or unit
        if group == "hold_pressure" and pname == "switch_over" and vals:
            sv, su = split_unit(vals[0])
            vals = [sv]
            unit = r.get("unit") or su or unit
        tol = None
        try:
            tol = quick_tol(r.get("tolerance", ""))
        except ValueError:
            s["form_note"].append("السماحية '%s' لـ %s مش مفهومة فاتجاهلتها (اكتب ±10 أو 5-10)" % (r.get("tolerance"), name))
        for i, v in enumerate(vals, 1):
            if v == "" or v.lower() in _NOT_USED:
                continue
            lo = hi = ""
            n = _num(v)
            ref = n
            if group in ("heaters", "water") and pname == "ACTUAL":
                # الفعلي بيتقارن بالمضبوط: السماحية بتتحسب حوالين قيمة SET بتاعة نفس المنطقة
                want = str(i) if group == "heaters" and mode == "split" else stage_of(mode, i)
                st_ref = next((p for p in s["params"] if p["group"] == group and p["param_name"] == "SET"
                               and p["stage"] == want), None)
                ref = _num(st_ref["value"]) if st_ref else None
            if tol and ref is not None and n is not None:
                dl, dh = (ref * tol[0] / 100, ref * tol[1] / 100) if tol[2] else (tol[0], tol[1])
                lo, hi = _g(ref - dl), _g(ref + dh)
            stage = "" if group == "times" else str(i)
            if mode != "split":
                stage = stage_of(mode, i)
            s["params"].append({"group": group, "stage": stage, "param_name": pname, "value": v, "unit": unit,
                                "min": lo, "max": hi, "sort_order": str(len(s["params"]) + 1), "category": ""})
    state["quick_count"] = len(heads)


def build_setups(wb):
    """إعدادات التشغيل: settings + parameters + parameter_defs (كلها اختيارية ومقبولة بأسماء قريبة)."""
    qs_sheet = next((n for n in wb.sheetnames if _flat(n) == "quick settings"), None)
    qp_sheet = next((n for n in wb.sheetnames if _flat(n) == "quick params"), None)
    taken = {x for x in (qs_sheet, qp_sheet) if x}
    defs_sheet = find_sheet(wb, "parameter_defs", used=taken)
    params_sheet = find_sheet(wb, "parameters", used=taken | ({defs_sheet} if defs_sheet else set()))
    settings_sheet = find_sheet(wb, "settings", used=taken | {x for x in (defs_sheet, params_sheet) if x})
    check_sheet = find_sheet(wb, "checklist", used=taken | {x for x in (defs_sheet, params_sheet, settings_sheet) if x})
    found = {"settings": settings_sheet, "parameters": params_sheet, "parameter_defs": defs_sheet}
    unreadable = []
    for k in ("settings", "parameters"):
        if found[k] and find_header_row(wb[found[k]], TABLE_FIELDS[k]) is None:
            unreadable.append(found[k])
            found[k] = None
    settings_sheet, params_sheet = found["settings"], found["parameters"]

    state = {
        "sheets": found,
        "sheets_present": [k for k, v in found.items() if v],
        "all_present": all(found.values()),
        "settings_rows": 0,
        "parameter_rows": 0,
        "def_rows": 0,
        "orphan_params": 0,
        "no_status": False,
        "unreadable": unreadable,
        "checklist": [],
        "checklist_sheet": check_sheet,
    }
    if check_sheet:
        rows, _, _ = read_table(wb[check_sheet], TABLE_FIELDS["checklist"])
        state["checklist"] = [{"no": r.get("item_no", ""), "setup_id": r.get("setup_id", ""),
                               "en": r.get("text_en", ""), "ar": r.get("text_ar", "")}
                              for r in rows if r.get("text_en") or r.get("text_ar")]
    defs = {}
    if defs_sheet:
        rows, _, _ = read_table(wb[defs_sheet], TABLE_FIELDS["param_defs"])
        state["def_rows"] = len(rows)
        for r in rows:
            name = r.get("param_name", "")
            if name:
                defs[norm(name)] = {
                    "param_name": name,
                    "unit": r.get("unit", ""),
                    "category": r.get("category", ""),
                }

    setups = []
    if settings_sheet:
        rows, _, _ = read_table(wb[settings_sheet], TABLE_FIELDS["settings"])
        state["settings_rows"] = len(rows)
        for r in rows:
            if not r.get("setup_id"):
                continue
            rec = {k: r.get(k, "") for k in HEADER_KEYS}
            rec.update({
                "setup_id": r.get("setup_id", ""),
                "product_id": r.get("product_id", ""),
                "machine_id": r.get("machine_id", ""),
                "material_id": r.get("material_id", ""),
                "mold_id": r.get("mold_id", ""),
                "version": r.get("version", ""),
                "status": r.get("status", ""),
                "status_norm": norm(r.get("status", "")),
                "approved_by": r.get("approved_by", ""),
                "approved_date": r.get("approved_date", ""),
                "sop_ref": r.get("sop_ref", ""),
                "notes": r.get("notes", ""),
                "_row": r.get("_row"),
                "params": [],
            })
            setups.append(rec)

    params_by_setup = {}
    if params_sheet:
        rows, _, _ = read_table(wb[params_sheet], TABLE_FIELDS["parameters"])
        state["parameter_rows"] = len(rows)
        for r in rows:
            sid = norm(r.get("setup_id", ""))
            if sid:
                params_by_setup.setdefault(sid, []).append(r)

    known = {norm(s["setup_id"]) for s in setups}
    state["orphan_params"] = sum(len(v) for k, v in params_by_setup.items() if k not in known)
    state["no_status"] = not any(s["status_norm"] for s in setups)

    for s in setups:
        plist = sorted(params_by_setup.get(norm(s["setup_id"]), []),
                       key=lambda p: (_sort_num(p.get("sort_order")), p.get("_row") or 0))
        for p in plist:
            name = p.get("param_name", "")
            d = defs.get(norm(name), {})
            s["params"].append({
                "group": p.get("group", ""),
                "stage": p.get("stage", ""),
                "param_name": name,
                "value": p.get("value", ""),
                "unit": p.get("unit", "") or d.get("unit", ""),
                "min": p.get("min", ""),
                "max": p.get("max", ""),
                "sort_order": p.get("sort_order", ""),
                "category": d.get("category", ""),
            })

    state["quick_sheets"] = [x for x in (qs_sheet, qp_sheet) if x]
    merge_quick(wb, qs_sheet, qp_sheet, setups, state)
    return setups, list(defs.values()), state


# ------------------------------------------------------------------ فورم الاعداد (DPGF-06-36)
# الفورم مطبوع بمواقع ثابتة، بس النسخ المختلفة بتتزحزح صف أو عمود. فبندور على العناوين
# (Mold close / Heaters ...) ونقرا القيم بالنسبة لمكان كل عنوان، مش بعنوان خلية ثابت.

FORM_HEAD_LABELS = [
    # (مفتاح، نص العنوان بالحروف الصغيرة، عدد الأعمدة اللي بنبص فيها يمين العنوان)
    ("date", "date", 2), ("mold_id", "mold no", 2), ("robot_speed", "robot speed", 2), ("resin_type", "resin type", 2),
    ("machine_id", "machine no", 2), ("cavities", "no.of cavities", 2), ("robot_time", "robot time", 2),
    ("color", "color code", 2), ("clamp_force", "clamp force", 2), ("product_name", "product name", 2),
    ("hot_runner_count", "no of hot runner", 2), ("scrap_ratio", "scrap ratio", 2),
    ("weight_g", "weight of product", 2), ("model_vendor", "model / vendor", 2), ("hr_type", "type of hr", 2),
    ("drying_hrs", "drying /hrs", 2), ("compressor_pressure", "compressor pressure", 2),
    ("air_pipe_dia", "diameter of air pipe", 2), ("valve_gate", "valve gate", 2),
    ("drying_capacity", "drying hopper", 2), ("nozzle_rd", "nozzle (r/d)", 2), ("coil_count", "no of coil", 2),
    ("purge_in_out", "s.up purge", 2),
]
FORM_ANCHORS = [  # لو واحد منهم مش موجود، الفورم مختلف عن DPGF-06-36
    "mold no", "machine no", "injection time", "mold close", "mold open", "hold pressure", "injection",
    "suck", "heaters", "mold fixed part", "nozzle advance", "egm setting",
]
_NOT_USED = {"no", "n", "none", "-", "—", "nan", ""}


def _fv(v):
    """قيمة خلية الفورم كنص. التاريخ بيتحول لـ d/m/Y."""
    if isinstance(v, datetime):
        return "%d/%d/%d" % (v.day, v.month, v.year)
    return txt(v)


def _cells(ws, max_row=None):
    for row in ws.iter_rows(max_row=max_row):
        for c in row:
            if c.value is not None and str(c.value).strip() != "":
                yield c


def _find(ws, text, rows=None, exact=False, after_row=0):
    """أول خلية نصها بيحتوي (أو بيساوي) النص. بترجع (row, col) أو None."""
    t = text.lower()
    for c in _cells(ws, rows):
        if c.row <= after_row or not isinstance(c.value, str):
            continue
        s = " ".join(c.value.lower().split())
        if (s == t) if exact else (t in s):
            return c.row, c.column
    return None


def _tol(raw):
    """'40(10±)' -> (40, 10).  '(10±)' لوحدها -> (None, 10).  غير كده -> (raw, None)."""
    s = txt(raw)
    m = re.match(r"^\s*([-\d.,]*)\s*\(\s*([\d.,]+)\s*±?\s*\)?\s*$", s)
    if m:
        return m.group(1).replace(",", "."), m.group(2).replace(",", ".")
    return s, None



def split_unit(v):
    """'40 mm' -> ('40','mm') ; '2 s' -> ('2','s') ; رقم لوحده -> (رقم, '')."""
    t = txt(v) if not isinstance(v, str) else v.strip()
    m = re.match(r"^([\d.,]+)\s*(mm|مم|cm|سم|s|sec|ث|ثانيه|ثانية)$", t, re.I)
    if not m:
        return t, ""
    u = m.group(2).lower()
    return m.group(1), ("s" if u in ("s", "sec", "ث", "ثانيه", "ثانية") else ("mm" if u in ("mm", "مم") else u))


def parse_form_text(ws, head, P, add):
    """نص حر: Note of start up و Reason change، وقيم الأرقام اللي تحت كل G في معايير القبول."""
    V = lambda r, c: ws.cell(r, c).value if r >= 1 and c >= 1 else None
    n = _find(ws, "note of start up")
    if n:
        t = txt(V(*n))
        t = re.sub(r"(?is)^\s*note of start up\s*:?", "", t).strip()
        t = re.sub(r"(?i)^1\.\s*amont of purge before start up\s*/\s*shot\s*:?", "", t).strip()
        if t:
            head["note_of_startup"] = t
    rs = _find(ws, "reason", rows=70)
    if rs:
        ac = _find(ws, "acceptance criteria")
        limit = ac[1] if ac else 99
        parts = []
        for r in range(rs[0] + 1, rs[0] + 25):
            for c in range(1, limit):
                v = txt(V(r, c))
                if v and not re.match(r"^(reason|change)\s*$", v, re.I) and not re.search(r"dpgf|issues/rev|rev\s*\d", v, re.I):
                    parts.append(v)
        if parts:
            head["reason_of_change"] = " | ".join(parts)
    ac = _find(ws, "acceptance criteria")
    gcells = [c for c in _cells(ws) if isinstance(c.value, str) and re.match(r"^\s*G\s*\d+\s*\(", c.value)]
    if ac and gcells:
        gcol = min(c.column for c in gcells)
        notes = []
        for r in range(ac[0] + 1, ws.max_row + 1):
            for c in range(ac[1], gcol):
                v = txt(V(r, c))
                if v and not re.search(r"dpgf|issues/rev", v, re.I):
                    notes.append(v)
        if notes:
            head["acceptance_notes"] = " | ".join(notes)
    # أرقام تحت كل G
    cells = [c for c in _cells(ws) if isinstance(c.value, str) and re.match(r"^\s*G\s*\d+\s*\(", c.value)]
    cells.sort(key=lambda c: (c.row, c.column))
    for c in cells:
        g = re.match(r"^\s*G\s*(\d+)", c.value).group(1)
        for k in (1, 2):
            v = V(c.row + k, c.column)
            if isinstance(v, str) and re.match(r"^\s*G\s*\d+", v):
                break
            if txt(v) != "":
                add("acceptance", "", "G%s قيمة %d" % (g, k), v)


def parse_form(ws):
    """يرجع (head, params, info). info: code, rev, missing (عناوين مش لاقيها)."""
    V = lambda r, c: ws.cell(r, c).value if r >= 1 and c >= 1 else None
    info = {"missing": []}
    for a in FORM_ANCHORS:
        if not _find(ws, a):
            info["missing"].append(a)
    f = _find(ws, "dpgf")
    info["code"] = txt(V(*f)) if f else ""
    rv = _find(ws, "issues/rev")
    info["rev"] = txt(V(*rv)) if rv else ""

    head = {}
    labels = [t for _, t, _ in FORM_HEAD_LABELS]
    for key, label, span in FORM_HEAD_LABELS:
        pos = _find(ws, label, rows=14)
        if not pos:
            continue
        r, c = pos
        for dc in range(1, span + 1):
            v = V(r, c + dc)
            if isinstance(v, str) and any(l in " ".join(v.lower().split()) for l in labels):
                break
            if v is not None and txt(v) != "":
                head[key] = _fv(v)
                break

    P = []

    def add(group, stage, name, val, unit="", lo="", hi=""):
        v = _fv(val) if not isinstance(val, str) else val.strip()
        if v.lower() in _NOT_USED:
            return
        P.append({"group": group, "stage": str(stage) if stage is not None else "", "param_name": name,
                  "value": v, "unit": unit, "min": lo, "max": hi, "sort_order": str(len(P) + 1)})

    def num(v):
        try:
            return float(str(v).replace(",", "."))
        except ValueError:
            return None

    def pm(v, tol, unit_round=2):
        n = num(v)
        if n is None or tol is None:
            return "", ""
        return str(round(n - tol, unit_round)).rstrip("0").rstrip("."), str(round(n + tol, unit_round)).rstrip("0").rstrip(".")

    # الأزمنة (قيمة تحت كل عنوان)
    for key, label, unit in [("injection time", "injection_time", "s"), ("cooling time", "cooling_time", "s"),
                             ("cycle time", "cycle_time", "s"), ("mold protection", "mold_protection", "s"),
                             ("actual pressure", "actual_pressure", "bar"), ("caushion", "cushion", "mm"),
                             ("cushion", "cushion", "mm"),
                             ("ejector fwd time", "ejector_fwd_delay", "s"), ("ejector bwd time", "ejector_bwd_delay", "s"),
                             ("core fwd delay", "core_fwd_delay", "s"), ("core bwd delay", "core_bwd_delay", "s"),
                             ("mold open time", "mold_open_time", "s"), ("mold close time", "mold_close_time", "s")]:
        pos = _find(ws, key, rows=24)
        if pos and not any(p["param_name"] == label for p in P):
            add("times", "", label, V(pos[0] + 1, pos[1]), unit)

    def stages_block(anchor_text, group, side, count, rows, after_row=0, anchor_exact=False):
        """عناوين المراحل في صف العنوان نفسه. side=-1 يعني الأرقام على يسار العنوان، +1 على يمينه."""
        pos = _find(ws, anchor_text, after_row=after_row, exact=anchor_exact)
        if not pos:
            return None
        r, c = pos
        for k in range(1, count + 1):
            col = c + side * k
            if col < 1:
                break
            hdr = V(r, col)
            stg = txt(hdr)
            for off, name, unit in rows:
                val = V(r + off, col)
                if txt(val) != "":
                    add(group, stg or str(k), name, val, unit)
        return pos

    stages_block("mold close", "mold_close", -1, 6, [(1, "speed", "%"), (2, "pressure", "bar"), (3, "position", "mm")], anchor_exact=True)
    stages_block("mold open", "mold_open", -1, 6, [(1, "speed", "%"), (2, "pressure", "bar"), (3, "position", "mm")], anchor_exact=True)
    pos = stages_block("hold pressure", "hold_pressure", -1, 4, [(1, "pressure", "bar"), (2, "speed", "%"), (3, "time", "s")])
    if pos:
        # مكان switch over: تحت عنوان position/time (على يسار أرقام المراحل بعمود)
        pt = _find(ws, "position/time", after_row=pos[0] - 1)
        if pt and V(pt[0] + 1, pt[1]) is not None:
            _sv, _su = split_unit(V(pt[0] + 1, pt[1]))
            add("hold_pressure", "", "switch_over", _sv, _su)
    stages_block("suck", "suck_back", 1, 4, [(1, "speed", "%"), (2, "pressure", "bar"), (3, "position", "mm")], anchor_exact=True)
    stages_block("injection", "injection", -1, 6, [(1, "speed", "%"), (2, "pressure", "bar"), (3, "position", "mm")],
                 after_row=(_find(ws, "suck", exact=True) or (0, 0))[0], anchor_exact=True)
    for anchor, group in [("ejector forward", "ejector_fwd"), ("ejector backward", "ejector_bwd")]:
        stages_block(anchor, group, -1, 2, [(1, "speed", "%"), (2, "pressure", "bar"), (3, "position", "mm"), (4, "time", "s")])
    for anchor, group, rows in [
        ("core forward", "core_fwd", [(1, "speed", "%"), (2, "pressure", "bar"), (3, "time", "s"), (4, "start position", ""), (5, "start selection", "")]),
        ("core backward", "core_bwd", [(1, "speed", "%"), (2, "pressure", "bar"), (3, "time", "s"), (4, "start position", ""), (5, "start selection", "")]),
    ]:
        stages_block(anchor, group, -1, 2, rows)

    # السخانات
    pos = _find(ws, "heaters", exact=True)
    if pos:
        r, c = pos
        for k in range(1, 9):
            stg = txt(V(r, c + k))
            if not stg:
                continue
            stg = "نوزل طويل" if "nozzle" in stg.lower() else stg
            add("heaters", stg, "SET", V(r + 1, c + k), "C")
            add("heaters", stg, "ACTUAL", V(r + 2, c + k), "C")

    # المياه
    wt = _find(ws, "water temp")
    if wt:
        add("water", "", "water_temp_source", V(wt[0], wt[1] + 1))
    for anchor, stage in [("mold fixed part", "ثابت"), ("mold movable part", "متحرك")]:
        pos = _find(ws, anchor)
        if not pos:
            continue
        r, c = pos
        col = c + 1
        sv, st_ = _tol(V(r + 1, col))
        av, _ = _tol(V(r + 2, col))
        lo, hi = pm(sv, num(st_)) if sv else ("", "")
        add("water", stage, "SET", sv, "C", lo, hi)
        add("water", stage, "ACTUAL", av, "C", lo, hi)
        add("water", stage, "boiler_type", V(r + 3, col))
        add("water", stage, "lines", V(r + 4, col))
        add("water", stage, "pipe_dia", V(r + 5, col), "mm")
    for anchor in ("jaw", "slider"):
        pos = _find(ws, anchor, exact=True)
        if pos:
            r, c = pos
            sv, st_ = _tol(V(r + 1, c))
            av, _ = _tol(V(r + 2, c))
            lo, hi = pm(sv, num(st_)) if sv else ("", "")
            add("water", anchor.upper(), "SET", sv, "C", lo, hi)
            add("water", anchor.upper(), "ACTUAL", av, "C", lo, hi)
            _ln = txt(V(r + 4, c))
            if _ln and "±" not in _ln:
                add("water", anchor.upper(), "lines", _ln)

    # النوزل
    for anchor, name in [("nozzle advance", "advance"), ("nozzle retract", "retract")]:
        pos = None
        for c in _cells(ws):
            if isinstance(c.value, str) and " ".join(c.value.lower().split()) == anchor:
                pos = (c.row, c.column)
                break
        if pos:
            r, c = pos
            for k, (nm, unit) in enumerate([("speed", ""), ("pressure", ""), ("time", "s")], 1):
                add("nozzle", name, nm, V(r, c + k), unit)
    pos = _find(ws, "nozzle retract opt")
    if pos:
        vals = [txt(V(pos[0], pos[1] + k)) for k in (1, 2)]
        vals = [x for x in vals if x and "yes" not in x.lower()]
        add("nozzle", "retract", "option", vals[-1] if vals else "")

    # EGM
    pos = _find(ws, "egm setting")
    if pos:
        r, c = pos
        for k, (nm, unit) in enumerate([("delay_time", "s"), ("pressure", ""), ("time", "s")]):
            add("egm", "", nm, V(r + 2, c + k), unit)

    # سخانات الاسطمبة (الفورم فيه أزواج NO/SET في عمودين - بنسجله زي ما هو)
    hc = _find(ws, "heater controller")
    if hc:
        r0, c0 = hc
        pair = 0
        for r in range(r0 + 1, r0 + 12):
            lab = V(r, c0)
            if not isinstance(lab, str) or lab.strip().lower() not in ("no", "set"):
                continue
            if lab.strip().lower() == "no":
                pair += 1
            for k in (1, 2):
                v = V(r, c0 + k)
                if txt(v) != "":
                    add("heater_controller", "%d-%s" % (pair, "أ" if k == 1 else "ب"), lab.strip().upper(), v)

    # معايير القبول: القيمة اللي بين القوسين في G1 ( 0.5 )
    for c in _cells(ws):
        if isinstance(c.value, str):
            m = re.match(r"^\s*G\s*(\d+)\s*\(\s*([^)]+?)\s*\)\s*$", c.value)
            if m and m.group(2).strip():
                add("acceptance", "", "G%s" % m.group(1), m.group(2))
    parse_form_text(ws, head, P, add)
    return head, P, info


# ------------------------------------------------------------------ ملفات المنتج (bundle)
PARSER_VERSION = "bundle-6"


SKIP_DIRS = {".git", ".github", "__pycache__", "assets", ".streamlit", ".devcontainer", "node_modules"}
# فولدر data/ و docs/ بيتقروا عادي (الملفات بتنقل هناك) — والروت لسه بيتقرا كـfallback.
READ_DIRS_FIRST = ("data", "docs")

# ملف Data Of Vendor اتشال من التطبيق: مش بيتقرا ومش بيظهر في قايمة الملفات،
# حتى لو الملف لسه موجود في الريبو.
SKIP_FILES = {"data of vendor"}


def _skipped_file(name):
    return norm(file_label(name)) in SKIP_FILES


def walk_xlsx():
    """كل ملفات الاكسل جوه فولدر التطبيق وأي فولدر جواه، بأي عمق."""
    out = []
    for root, dirs, files in os.walk(BASE):
        dirs[:] = sorted(d for d in dirs if not d.startswith(".") and d not in SKIP_DIRS)
        for n in sorted(files):
            if not n.lower().endswith(".xlsx") or n.startswith("~$"):
                continue
            if _skipped_file(n):
                continue
            p = os.path.join(root, n)
            try:
                stt = os.stat(p)
            except OSError:
                continue
            out.append({"name": n, "path": p, "size": stt.st_size, "mtime": int(stt.st_mtime),
                        "rel": os.path.relpath(p, BASE).replace(os.sep, "/")})
    return out


def master_xlsx():
    """الملف الأساسي: جنب app.py، ولو مش موجود بندوّر عليه جوه الفولدرات."""
    if os.path.exists(XLSX):
        return XLSX
    for f in walk_xlsx():
        if norm(file_label(f["name"])) == norm("SOP_Workbook_Final"):
            return f["path"]
    return XLSX


# ملفات التقسيم: كل ملف فيه شيتاته بأسماء الشيت الأصلية زي ما هي.
SPLIT_FILES = [
    ("Machines_Data.xlsx", ["المكن"]),
    ("Molds_Data.xlsx", ["الاسطمبات", "SOP MOLD"]),
    ("Materials_Data.xlsx", ["الخامات", "شيت الخلطات", "SOP RESIN"]),
    ("MainData_Edits.xlsx", ["Main Data", "التعديلات"]),
    ("Lube_SOP.xlsx", ["SOP LUBRICATION"]),
]
MISSING_FILES = []   # بيتحسب في build_data: (اسم الملف, [الشيتات الناقصة])


def _split_rank(path):
    n = os.path.basename(path)
    for i, (nm, _sheets) in enumerate(SPLIT_FILES):
        if norm(n) == norm(nm):
            return (0, i, n)
    if norm(file_label(n)) == norm("SOP_Workbook_Final"):
        return (1, 0, n)
    return (2, 0, n)


def all_xlsx_paths():
    """كل ملفات الإكسل الموجودة، وملفات التقسيم الأول وبعدها الملف الكبير."""
    return sorted(dict.fromkeys(f["path"] for f in walk_xlsx()), key=_split_rank)


def has_any_xlsx():
    return bool(walk_xlsx())


class _SheetFinder(object):
    """بيدوّر على أي شيت في أي ملف إكسل، وبيفتح الملفات واحد واحد بس لما يحتاجها."""

    def __init__(self, paths):
        self.paths = list(paths)
        self._wbs = []
        self._done = set()
        self.found = set()
        self.used = {}      # مسار الملف -> أسماء الشيتات اللي اتقريت منه فعلاً

    def _open(self, p):
        if p in self._done:
            return
        self._done.add(p)
        try:
            self._wbs.append((p, openpyxl.load_workbook(p, data_only=True)))
        except Exception:
            pass

    def wb_for(self, sheet):
        n = norm(sheet)
        for _p, wb in self._wbs:
            for name in wb.sheetnames:
                if norm(name) == n:
                    self.found.add(n)
                    self.used.setdefault(_p, set()).add(name)
                    return wb, name
        for p in self.paths:
            if p in self._done:
                continue
            self._open(p)
            for _q, wb in self._wbs[-1:]:
                for name in wb.sheetnames:
                    if norm(name) == n:
                        self.found.add(n)
                        self.used.setdefault(p, set()).add(name)
                        return wb, name
        return None, None

    def loaded(self):
        return list(self._wbs)


def discover_bundles():
    """أي ملف xlsx تاني (غير الملف الأساسي) فيه شيت setting sheet — بأي عمق."""
    out = []
    master = os.path.abspath(master_xlsx())
    _split = {norm(nm) for nm, _sh in SPLIT_FILES}
    for f in walk_xlsx():
        if os.path.abspath(f["path"]) == master:
            continue
        if norm(os.path.basename(f["path"])) in _split:
            continue
        out.append(f["path"])
    return out


def sources_sha256():
    h = hashlib.sha256()
    h.update(PARSER_VERSION.encode())
    _paths = all_xlsx_paths()
    if os.path.exists(SOP_FILE):
        _paths = _paths + [SOP_FILE]
    for p in _paths:
        h.update(os.path.basename(p).encode())
        h.update(file_sha256(p).encode())
    return h.hexdigest()


def _sheet_by(wb, pred):
    for n in wb.sheetnames:
        k = norm(n)
        if pred(k):
            return n
    return None


def parse_steps(ws, slug):
    """جداول الخطوات: كل خلية عنوانها فيه "الخطوات" بتفتح جدول. الصور بتتربط بالصف نفسه."""
    images = save_images(ws, slug)
    tables, used_rows = [], set()
    hdrs = [(c.row, c.column, str(c.value)) for c in _cells(ws) if isinstance(c.value, str) and "خطوات" in norm(c.value)]
    for r, c, title in hdrs:
        tcol = ncol = None
        for cc in _cells(ws):
            if cc.row != r or not isinstance(cc.value, str):
                continue
            k = norm(cc.value)
            if ("زمن" in k or "time" in k) and tcol is None:
                tcol = cc.column
            if "ملاحظات" in k and ncol is None:
                ncol = cc.column
        steps, blank = [], 0
        for rr in range(r + 1, ws.max_row + 1):
            t = txt(ws.cell(rr, c).value)
            imgs = images.get(rr, [])
            if not t and not imgs:
                blank += 1
                if blank >= 3:
                    break
                continue
            blank = 0
            steps.append({"seq": str(len(steps) + 1), "text": t, "time": txt(ws.cell(rr, tcol).value) if tcol else "",
                          "images": imgs, "row": rr})
            used_rows.add(rr)
        notes = []
        if ncol:
            for rr in range(r + 1, ws.max_row + 1):
                t = txt(ws.cell(rr, ncol).value)
                if t:
                    notes.append(t)
        tables.append({"title": title.strip(), "steps": steps, "notes": notes})
    # قايمة من غير عنوان (SOP تشغيل: العمود B) — الصور بتتربط بالصف زي باقي الشيتات
    if not tables or "تشغيل" in norm(ws.title):
        taken = {s["row"] for t in tables for s in t["steps"]}
        left = []
        for rr in range(2, ws.max_row + 1):
            t = txt(ws.cell(rr, 2).value)
            if t:
                # صورة الصف بتتبع الجدول اللي ليه عنوان (زي خطوات تخزين المنتج)، مش بتتكرر هنا
                left.append({"seq": str(len(left) + 1), "text": t, "time": "",
                             "images": [] if rr in taken else images.get(rr, []), "row": rr})
        if left:
            tables.insert(0, {"title": "خطوات التشغيل", "steps": left, "notes": []})
    steps_all = {s["row"] for t in tables for s in t["steps"]}
    extra = [p for rr, ps in images.items() if rr not in steps_all for p in ps]
    return {"tables": tables, "extra_images": extra}


def parse_check_pairs(wb):
    ar_n = _sheet_by(wb, lambda k: "translate" in k and "check" in k)
    en_n = _sheet_by(wb, lambda k: "check" in k and "translate" not in k)

    def items(n):
        out = []
        if not n:
            return out
        for r in range(3, wb[n].max_row + 1):
            t = txt(wb[n].cell(r, 2).value)
            if t and "مسؤول" not in t:
                out.append(t)
        return out
    ar, en = items(ar_n), items(en_n)
    res = []
    for i in range(max(len(ar), len(en))):
        res.append({"no": str(i + 1), "setup_id": "", "ar": ar[i] if i < len(ar) else "", "en": en[i] if i < len(en) else ""})
    return res


def _sheet_names_quick(path):
    """أسماء الشيتات من غير تحميل الملف كله — ملفات 20 ميجا كانت بتتفتح على الفاضي."""
    import zipfile

    try:
        with zipfile.ZipFile(path) as z:
            wbxml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
        out = []
        for m in re.finditer(r"<sheet\b[^>]*name=\"([^\"]+)\"", wbxml):
            out.append(norm(html.unescape(m.group(1))).replace(" ", ""))
        return out
    except Exception:
        return None


def parse_bundle(path):
    _names = _sheet_names_quick(path)
    if _names is not None:
        if "settingsheet" not in _names and "quicksettings" not in _names:
            return None
    wb = openpyxl.load_workbook(path, data_only=True)
    form_n = _sheet_by(wb, lambda k: k.replace(" ", "") == "settingsheet")
    if not form_n:
        return None
    head, params, info = parse_form(wb[form_n])
    # كود الاسطمبة لو مش مكتوب في الشيت: بناخده من اسم الملف (زي «inner door MDQ65877101.xlsx»)
    if not txt(head.get("mold_id")):
        for _tok in re.split(r"[^A-Za-z0-9\-]+", os.path.splitext(os.path.basename(path))[0]):
            if re.match(r"^[A-Za-z]{2,4}-?\d{5,}$", _tok or ""):
                head["mold_id"] = _tok.upper()
                head["mold_from_filename"] = True
                break
    base = re.sub(r"[^A-Za-z0-9]+", "_", os.path.splitext(os.path.basename(path))[0])[:24]
    sops = []
    for key, title, pred in [
        ("product", "SOP المنتج", lambda k: "sop" in k and ("product" in k or "منتج" in k)),
        ("resin", "SOP الخامة", lambda k: "sop" in k and any(x in k for x in ("resin", "risene", "الخام"))),
        ("mold", "SOP تركيب الاسطمبة", lambda k: "sop" in k and "mold" in k and "report" not in k),
        ("run", "SOP للتشغيل", lambda k: "تشغيل" in k),
    ]:
        n = _sheet_by(wb, pred)
        if not n:
            continue
        res = parse_steps(wb[n], "%s_%s" % (base, key))
        if any(t["steps"] for t in res["tables"]):
            sops.append({"key": key, "title": title, "sheet": n.strip(), **res})
    report = []
    rn = _sheet_by(wb, lambda k: "mold" in k and "report" in k)
    if rn:
        ws = wb[rn]
        for r in range(3, ws.max_row + 1):
            a, b, h = txt(ws.cell(r, 1).value), txt(ws.cell(r, 2).value), txt(ws.cell(r, 8).value)
            if a or b or h:
                report.append({"point": a, "status": b, "remark": h})
    checklist = parse_check_pairs(wb)
    wb.close()
    return head, params, info, sops, report, checklist



TOL_RULES = {("times", "injection_time"): 0.8, ("times", "mold_protection"): 0.8, ("times", "actual_pressure"): 10}


def merge_bundles(setups, state):
    """يقرا ملفات المنتج ويضيف إعداداتها. بيرجع قايمة ملاحظات عن كل ملف (مكرر، شكل مختلف، فاضي)."""
    issues, seen = [], {}
    state["bundles"] = []
    for path in discover_bundles():
        fn = os.path.basename(path)
        try:
            res = parse_bundle(path)
        except Exception as e:  # ملف تالف أو شكل غريب: منوقفش البناء
            issues.append({"file": fn, "kind": "unreadable", "note": "الملف مش مقروء (%s)" % type(e).__name__})
            continue
        if res is None:
            try:
                wbq = openpyxl.load_workbook(path, data_only=True)
                qs_n = next((n for n in wbq.sheetnames if _flat(n) == "quick settings"), None)
                qp_n = next((n for n in wbq.sheetnames if _flat(n) == "quick params"), None)
            except Exception:
                qs_n = qp_n = None
            if qs_n and qp_n:
                before = len(setups)
                merge_quick(wbq, qs_n, qp_n, setups, state)
                issues.append({"file": fn, "kind": "ok", "setup": "%d إعداد quick" % (len(setups) - before),
                               "note": "إعدادات quick_settings من الملف ده"})
                continue
            issues.append({"file": fn, "kind": "skipped", "note": "مفيهوش شيت setting sheet فاتجاهلته"})
            continue
        head, params, info, sops, report, checklist = res
        notes = []
        if info["missing"]:
            notes.append("شكل الفورم مختلف عن DPGF-06-36 (ناقص: %s)" % "، ".join(info["missing"]))
        if "dpgf-06-36" not in info["code"].lower():
            notes.append("كود الفورم مش DPGF-06-36 (المكتوب: %s)" % (info["code"] or "مفيش"))
        if head.get("mold_from_filename"):
            notes.append("كود الاسطمبة مش مكتوب في الشيت — اتاخد من اسم الملف (%s)" % head.get("mold_id"))
        if not head.get("mold_id") or len(params) < 10:
            notes.append("الفورم فاضي أو شبه فاضي (اسطمبة: %s، %d بارامتر)" % (head.get("mold_id") or "غير مسجل", len(params)))
        if re.match(r"^\d{1,2}/\d{1,2}/\d{4}$", head.get("purge_in_out", "")):
            notes.append("خانة purge اتحولت لتاريخ (%s) — غالبا كانت 10/10" % head["purge_in_out"])
        mold, mach = head.get("mold_id", ""), head.get("machine_id", "")
        key = (code_key(mold), code_key(mach))
        sid = "%s @ %s" % (mold or "؟", mach or "؟")
        if mold and key in seen:
            notes.append("مكرر: نفس الاسطمبة والماكينة موجودين في %s" % seen[key])
            sid += " (%s)" % fn
        else:
            seen[key] = fn
        for p in params:
            tol = TOL_RULES.get((p["group"], p["param_name"]))
            v = _num(p["value"])
            if tol is not None and v is not None and not p["min"]:
                p["min"], p["max"] = ("%g" % round(v - tol, 2)), ("%g" % round(v + tol, 2))
        rec = {k: head.get(k, "") for k in HEADER_KEYS + ["machine_id", "mold_id", "resin_type"]}
        _ct, _conv = _clamp_ton(head.get("clamp_force"))
        if _conv:
            notes.append("قوة القفل اتكتبت %s kN في الشيت — اتعرضت %s طن (÷10)." % (txt(head.get("clamp_force")), _ct))
            head["clamp_force"] = _ct
        rec.update({"setup_id": sid, "product_id": "", "material_id": _material_code(head.get("resin_type", "")),
                    "version": "", "status": "", "status_norm": "", "approved_by": "", "approved_date": "",
                    "sop_ref": "", "notes": "", "_row": None, "params": params, "sops": sops, "report": report,
                    "source": fn, "form_note": notes})
        setups.append(rec)
        state["bundles"].append(fn)
        if checklist and not state.get("checklist"):
            state["checklist"] = checklist
            state["checklist_sheet"] = fn
        issues.append({"file": fn, "kind": "ok" if not notes else "warn", "setup": sid,
                       "product": head.get("product_name", ""), "mold": mold, "machine": mach,
                       "resin": head.get("resin_type", ""), "date": head.get("date", ""),
                       "params": len(params), "sops": [x["title"] for x in sops], "note": "؛ ".join(notes)})
        _log("%-22s %-20s ماكينة %-4s %3d بارامتر  %d SOP  %s" % (fn[:22], mold, mach, len(params), len(sops), "; ".join(notes)))
    # نفس الاسطمبة والماكينة في ملف منتج وفي الشيت السريع: بنسيب ملف المنتج
    # (ده الفورم الكامل ببارامتراته) وبنشيل صف الشيت السريع، وناخد منه الـSOP
    # والتقرير لو ملف المنتج مفيهوش.
    quick = {(code_key(x.get("mold_id", "")), code_key(x.get("machine_id", ""))): x
             for x in setups if x.get("source") == "quick_settings" and x.get("mold_id")}
    for x in list(setups):
        if x.get("source") == "quick_settings":
            continue
        q = quick.get((code_key(x.get("mold_id", "")), code_key(x.get("machine_id", ""))))
        if q is None or q is x:
            continue
        if not x.get("sops"):
            x["sops"] = q.get("sops", [])
        if not x.get("report"):
            x["report"] = q.get("report", [])
        x.setdefault("form_note", []).append(
            "البارامترات من ملف المنتج %s. فيه صف قديم في الشيت السريع لنفس الاسطمبة والماكينة." % x.get("source"))
        if q in setups:
            setups.remove(q)
    # مكرر تاني (ملفين منتج/شيت سريع مش quick_settings): بنسيب السجل الأكمل — الأكتر بارامترات،
    # ولو متساويين اللي فيه زمن فتح وقفل الاسطمبة. والباقي بيتشال مع ملاحظة.
    _groups = {}
    for x in setups:
        if x.get("source") == "quick_settings":
            continue
        _k = (code_key(x.get("mold_id", "")), code_key(x.get("machine_id", "")))
        if _k[0]:
            _groups.setdefault(_k, []).append(x)

    def _full(r):
        _names = {str(p.get("param_name")) for p in (r.get("params") or []) if isinstance(p, dict)}
        return (len(r.get("params") or []),
                1 if ("mold_open_time" in _names and "mold_close_time" in _names) else 0)
    for _k, _rs in _groups.items():
        if len(_rs) < 2:
            continue
        _rs_sorted = sorted(_rs, key=_full, reverse=True)
        _keep = _rs_sorted[0]
        for _drop in _rs_sorted[1:]:
            _keep.setdefault("form_note", []).append(
                "اتشال سجل مكرر من %s (بارامترات أقل) — الأصل %s."
                % (_drop.get("source"), _keep.get("source")))
            if _drop in setups:
                setups.remove(_drop)
    state["settings_rows"] = state.get("settings_rows", 0)
    return issues


def _log(*a, **k):
    """لوج صامت: مفيش طبع في وش المستخدم. للتصحيح: FACTORY_DEBUG=1."""
    if os.environ.get("FACTORY_DEBUG"):
        print(*a, **k)


# تصحيح بقرار المستخدم (27/12): ساعات تجفيف 0103-013095 هي 3، والشيت مكتوب فيه 1.
def _fix_key(v):
    return re.sub(r"[^0-9A-Za-z\u0600-\u06FF]", "", norm(v)).upper()


MATERIAL_FIX = {_fix_key("0103-013095"): {"dry_hours": "3"}}
MATERIAL_FIX_NOTE = "مصحّح بقرار المستخدم 27/12: ساعات التجفيف 3 (الشيت كان مكتوب فيه 1)."


def _apply_material_fix(recs):
    """تصحيح ثابت لسطر الخامة — بيتطبق على أي مصدر (ملف واحد أو ملفات مقسومة)."""
    n = 0
    for r in (recs.get("resins") or []):
        if not isinstance(r, dict):
            continue
        fx = MATERIAL_FIX.get(_fix_key(r.get("resin_code", "")))
        if not fx:
            continue
        for f, v in fx.items():
            if txt(r.get(f, "")) != v:
                r[f] = v
                n += 1
        r["_fixed"] = MATERIAL_FIX_NOTE
        _pairs = [list(pp) for pp in (r.get("_pairs") or [])]
        _labs = {norm("زمن التجفيف"), norm("التجفيف (ساعات)"), norm("drying_hours"), norm("dry_hours")}
        for i, pp in enumerate(_pairs):
            if len(pp) > 1 and norm(pp[0]) in _labs:
                _pairs[i] = [pp[0], fx.get("dry_hours", pp[1])]
        if _pairs:
            r["_pairs"] = _pairs
    return n


def _rec_approved(r):
    for f in ("status", "approve_status", "state", "approved"):
        v = norm(txt(r.get(f, "")))
        if v in (norm(STATUS_OK), "approved", "معتمد", "معتمدة", "yes", "true", "1"):
            return True
    return False


def _date_sort(v):
    """تاريخ كنص قابل للمقارنة: YYYYMMDDHHMM (بيفهم 2026-12-27 و 27/12/2026)."""
    s = str(v or "").strip()
    if not s:
        return ""
    m = re.search(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})", s)
    if m:
        y, mo, d = m.groups()
        rest = s[m.end():]
    else:
        m = re.search(r"(\d{1,2})[-/](\d{1,2})[-/](\d{4})", s)
        if not m:
            return ""
        d, mo, y = m.groups()
        rest = s[m.end():]
    hm = re.search(r"(\d{1,2}):(\d{2})", rest)
    tail = ("%02d%s" % (int(hm.group(1)), hm.group(2))) if hm else "0000"
    return "%s%02d%02d%s" % (y, int(mo), int(d), tail)


def _rec_newest(r):
    best = ""
    for f in ("date", "approved_date", "approved_at", "at", "built_at", "updated_at",
              "created_at", "time", "ts"):
        k = _date_sort(r.get(f, ""))
        if k > best:
            best = k
    return best


def _rec_filled(r):
    return sum(1 for v in r.values() if txt(v))


DUP_KEYS = {
    "molds": lambda r: (code_key(r.get("mold_code", "")), norm(r.get("machine", ""))),
    "resins": lambda r: (code_key(r.get("resin_code", "")), norm(r.get("mix_code", "")),
                         code_key(r.get("mb_code", "")), norm(r.get("mb_pct", "")),
                         txt(r.get("dry_hours", "")), txt(r.get("dry_temp", ""))),
    "parts": lambda r: (code_key(r.get("part_code", "")), norm(r.get("mold_code", ""))),
    "setups": lambda r: (norm(r.get("mold_id", "")), norm(r.get("machine_id", "")), norm(r.get("date", ""))),
}
DUP_LABEL = {"molds": "اسطمبة", "resins": "خامة", "parts": "جزء", "setups": "إعداد تشغيل"}


def _dup_priority(data):
    """قاعدة المستخدم: عند التكرار — المعتمد الأول، ولو مفيش معتمد الأجدد.
    الخاسر بيتشال من القوايم والعدّ والبحث، وبيتحفظ في data['superseded'] عشان يفضل ظاهر."""
    sup = {k: list(v or []) for k, v in (data.get("superseded") or {}).items()}
    for kind, keyf in DUP_KEYS.items():
        rows = [r for r in (data.get(kind) or []) if isinstance(r, dict)]
        groups = {}
        for r in rows:
            k = keyf(r)
            if not any(k):
                continue
            groups.setdefault(k, []).append(r)
        winner, drop = {}, {}
        for k, grp in groups.items():
            if len(grp) < 2:
                continue
            win = sorted(grp, key=lambda r: (1 if _rec_approved(r) else 0, _rec_newest(r), _rec_filled(r)),
                         reverse=True)[0]
            winner[k] = win
            for r in grp:
                if r is not win:
                    drop[id(r)] = win
        if not drop:
            continue
        keep, gone = [], []
        for r in rows:
            w = drop.get(id(r))
            if w is None:
                keep.append(r)
                continue
            x = dict(r)
            x["_superseded_by"] = (txt(w.get("mold_code", "")) or txt(w.get("resin_code", ""))
                                   or txt(w.get("part_code", "")) or txt(w.get("setup_id", "")))
            x["_superseded_why"] = "المعتمد" if _rec_approved(w) else "الأجدد"
            x["_superseded_date"] = _rec_newest(r)
            gone.append(x)
        data[kind] = keep
        sup[kind] = list(sup.get(kind) or []) + gone
    data["superseded"] = sup
    return data


def build_data():
    global XLSX, MISSING_FILES
    XLSX = master_xlsx()
    _paths = all_xlsx_paths()
    if not _paths:
        raise FileNotFoundError("مفيش أي ملف اكسل في %s" % BASE)
    os.makedirs(DATA_DIR, exist_ok=True)
    os.makedirs(ASSETS, exist_ok=True)
    # كل شيت بيتجاب من أي ملف فيه، فالتقسيم على ملفات كتير ما بيكسرش حاجة،
    # والملف الكبير القديم لوحده بيفضل شغال زي الأول.
    finder = _SheetFinder(_paths)

    recs = {}
    headers = {}
    for key, sheet in [
        ("parts", "Main Data"),
        ("machines", "المكن"),
        ("molds", "الاسطمبات"),
        ("resins", "الخامات"),
        ("mixes", "شيت الخلطات"),
    ]:
        _wb, _real = finder.wb_for(sheet)
        if _wb is None:
            recs[key], headers[key] = [], []
            continue
        rows, hdrs, _ = read_table(_wb[_real], TABLE_FIELDS[key])
        recs[key] = rows
        headers[key] = [h for _, h in hdrs]
        _log("%-10s %-18s %3d صف" % (key, sheet, len(rows)))

    # المكن بقى من شيت DATA OF MACHINE (44 عمود) لو موجود، والحالة بتتاخد من الملف الأساسي
    _mdm = next((c for c in repo_files()
                 if norm(file_label(c["name"])) == norm("Data Of Machine")), None)
    if _mdm is not None:
        _wb2 = None
        try:
            _wb2 = openpyxl.load_workbook(_mdm["path"], data_only=True)
            _ms = next((n for n in _wb2.sheetnames if norm(n) == norm("ماكينات الحقن")), None)
            if _ms:
                _mrows, _mhdrs, _ = read_table(_wb2[_ms], TABLE_FIELDS["machines"])
                if _mrows:
                    _st = {norm(m.get("machine_no", "")): m.get("status", "") for m in recs["machines"]}
                    for _r in _mrows:
                        # كود الماكينة يتوحد: "IN9" تبقى "IN 9" عشان الروابط تظبط
                        _code = re.sub(r"\s+", " ", str(_r.get("machine_no", "")).strip())
                        _code = re.sub(r"^([A-Za-z]+)\s*(\d)", r"\1 \2", _code)
                        if _code:
                            _r["machine_no"] = _code
                        # تواريخ الروبوت بتيجي datetime من الاكسل — بنسيب السنة لوحدها
                        _ry = str(_r.get("robot_year", "") or "").strip()
                        _m = re.search(r"(19|20)\d{2}", _ry)
                        if _ry and _m and _ry != _m.group(0):
                            _r["robot_year"] = _m.group(0)
                        if not _r.get("status"):
                            _sv = _st.get(norm(_r.get("machine_no", "")))
                            if _sv:
                                _r["status"] = _sv
                        _tb = _r.get("tiebar_h") or ""
                        if "*" in _tb and not _r.get("tiebar_v"):
                            _p1, _p2 = _tb.split("*", 1)
                            _r["tiebar_h"] = txt(_p1)
                            _r["tiebar_v"] = txt(_p2)
                    recs["machines"] = _mrows
                    _log("%-10s %-18s %3d صف (DATA OF MACHINE)" % ("machines", _ms, len(_mrows)))
        except Exception as _e:
            _log("DATA OF MACHINE: مقدرتش أقراه (%s) — رجعنا لشيت المكن" % type(_e).__name__)
        finally:
            if _wb2 is not None:
                try:
                    _wb2.close()
                except Exception:
                    pass

    sops = []
    # مطابقة أسماء الأوراق بتتجاهل المسافات وحالة الحروف، عشان الدمج في
    # LibreOffice/Excel ممكن يطلع "LS " أو "ls" بدل "LS".
    for sheet, label in SOP_SHEETS:
        _wb, real = finder.wb_for(sheet)
        if _wb is None:
            continue
        slug = SOP_SLUG[sheet]
        sop = parse_sop(_wb[real], real, label, slug)
        if sop:
            sops.append(sop)
            _log("%-18s %3d خطوة  %2d صورة" % (sheet, len(sop["steps"]),
                  sum(len(s["images"]) for s in sop["steps"])))

    # الشيتات التانية (SOP_Sheets.xlsx): لو موجودة بتحل محل تشحيم الورك بوك
    # وبتحل محل أي ورقة بنفس الاسم. لو مش موجودة، الدنيا زي ما هي.
    raw_extra = []
    seen_sop = set()
    lub_sops = []
    for _p in [SOP_FILE] + [x["path"] for x in repo_files() if os.path.basename(x["path"]) != os.path.basename(XLSX)]:
        for _s in parse_sop_file(_p):
            if _s["sheet"] in seen_sop:
                continue
            seen_sop.add(_s["sheet"])
            raw_extra.append(_s)
    # أوراق ماركات التشحيم بتتحكم بنفس القاعدة مهما كان مصدرها: من الورك بوك
    # نفسه (ملف مدموج) أو من SOP_Sheets.xlsx (ملف منفصل).
    short = [x for x in raw_extra
             if len(x["steps"]) < MIN_SOP_STEPS
             and norm(x["sheet"]) not in BRAND_SOP_NORM
             and not norm(x["sheet"]).startswith(norm("LUBRICATION "))
             and not norm(x["sheet"]).startswith(norm("MAINTENANCE "))]
    extra_sops = [x for x in raw_extra if x not in short]
    lub_sops = []
    for _f in repo_files():
        if file_label(_f["name"]).strip().lower().startswith("lubrication"):
            for _s in parse_lubrication_matrix(_f["path"]):
                if _s["sheet"] not in seen_sop:
                    seen_sop.add(_s["sheet"])
                    lub_sops.append(_s)
    for x in short:
        _log("SOP_Sheets.xlsx     %-18s %d خطوة بس — سيبنا الورقة القديمة زي ما هي"
              % (x["sheet"], len(x["steps"])))
    _ded_resin = [x for x in extra_sops if x.get("dedicated_resin")]
    if _ded_resin:
        # ملف الخامة المخصص بياخد مكان SOP RESIN بتاع الورك بوك، حتى لو الورك فيه صور
        sops = [x for x in sops if norm(x["sheet"]) != norm("SOP RESIN")]
        extra_sops = [x for x in extra_sops if x.get("dedicated_resin")
                      or norm(x["sheet"]) != norm("SOP RESIN")]
        _log("SOP RESIN          اتقرا من ملف الخامة المخصص: %d خطوة" % len(_ded_resin[0]["steps"]))
    if extra_sops:
        # ورقة جديدة من غير صور مش بتحل محل ورقة شغالة فيها صور
        keep_master = set()
        for x in extra_sops:
            if sum(len(st["images"]) for st in x["steps"]):
                continue
            for old_s in sops:
                if old_s["sheet"] == x["sheet"] and sum(len(st["images"]) for st in old_s["steps"]):
                    keep_master.add(x["sheet"])
                    _log("%-18s نسخة من غير صور — سيبنا النسخة اللي فيها صور" % x["sheet"])
                    break
        extra_sops = [x for x in extra_sops if x["sheet"] not in keep_master]
        names = set(x["sheet"] for x in extra_sops)
        sops = [x for x in sops if x["sheet"] not in names]
        sops.extend(extra_sops)
        _log("ملفات SOP          %3d ورقة  %3d خطوة" % (
            len(extra_sops), sum(len(x["steps"]) for x in extra_sops)))

    if lub_sops:
        # الربط من شيت المكن نفسه: كل ماكينة بتاخد تشحيم صانعها
        by_brand = {}
        for _m in recs["machines"]:
            _b = _brand_of(_m.get("model", ""))
            if _b:
                by_brand.setdefault(_b, []).append(txt(_m.get("machine_no", "")))
        for _s in lub_sops:
            _b = norm(_s["sheet"]).upper().replace(norm("LUBRICATION ").upper(), "").strip()
            _codes = by_brand.get(_b, [])
            if _codes:
                _s["machines"] = _codes
                _s["applies_to"] = " / ".join(_codes)
            _log("LUBRICATION %-8s %d ماكينة" % (_b, len(_codes)))
        sops.extend(lub_sops)
        _log("LUBRICATION         %d ماركة  %d خطوة  %d صورة" % (
            len(lub_sops), sum(len(x["steps"]) for x in lub_sops),
            sum(len(st["images"]) for x in lub_sops for st in x["steps"])))

    # نفس الورقة ممكن تيجي من أكتر من ملف: بناخد الأغنى ونضم أرقام المكن من الكل
    _merged, _order = {}, []
    for _s in sops:
        _k = norm(_s.get("sheet", ""))
        if _k not in _merged:
            _merged[_k] = _s
            _order.append(_k)
            continue
        _a = _merged[_k]
        _a_imgs = sum(len(st.get("images") or []) for st in _a.get("steps") or [])
        _b_imgs = sum(len(st.get("images") or []) for st in _s.get("steps") or [])
        if (_b_imgs, len(_s.get("steps") or [])) > (_a_imgs, len(_a.get("steps") or [])):
            _s["machines"] = list(dict.fromkeys((_s.get("machines") or []) + (_a.get("machines") or [])))
            _merged[_k] = _s
        else:
            _a["machines"] = list(dict.fromkeys((_a.get("machines") or []) + (_s.get("machines") or [])))
    sops = [_merged[_k] for _k in _order]

    # أوراق التزييت: أرقام المكن بتتجمع من شيت المكن نفسه (ماركة الماكينة)
    _by_brand = {}
    for _m in recs["machines"]:
        _b = _brand_of(_m.get("model", ""))
        if _b:
            _by_brand.setdefault(_b, []).append(txt(_m.get("machine_no", "")))
    for _s in sops:
        _k = norm(_s.get("sheet", "")).upper()
        if not _k.startswith(norm("LUBRICATION ").upper()):
            continue
        _b = _k.replace(norm("LUBRICATION ").upper(), "").strip()
        _codes = _by_brand.get(_b) or []
        if _codes:
            _s["machines"] = list(dict.fromkeys((_s.get("machines") or []) + _codes))
            _s["applies_to"] = " / ".join(_s["machines"])

    # شيت التشحيم القديم بيتشال بس لو أوراق الماركات كلها عدّت الحد الأدنى.
    # لو ماركة واحدة مقروءة غلط، بنسيب القديم كله عشان ما نضيّعش تغطية ماركة.
    brand = [x for x in sops if norm(x["sheet"]) in BRAND_SOP_NORM]
    brand_short = [x for x in brand if len(x["steps"]) < MIN_SOP_STEPS]
    if brand_short:
        for x in brand_short:
            _log("%-18s %d خطوة بس — مش بنعرضها، وسيبنا شيت التشحيم القديم كله"
                  % (x["sheet"], len(x["steps"])))
        gone = set(x["sheet"] for x in brand_short)
        sops = [x for x in sops if x["sheet"] not in gone]
    if brand:
        have = set(norm(x["sheet"]) for x in brand)
        missing = BRAND_SOP_NORM - have
        if brand_short or missing:
            _log("تشحيم الماركات      %d ورقة — سيبنا شيت التشحيم القديم (ناقص: %s)"
                  % (len(brand), ", ".join(sorted(missing)) or "ورقة قصيرة"))
        else:
            sops = [x for x in sops if norm(x["sheet"]) != norm("SOP LUBRICATION")]
            _log("تشحيم الماركات      %d ورقة — شيت التشحيم القديم اتشال" % len(brand))
    if len(lub_sops) >= 5 and any(norm(x["sheet"]) == norm("SOP LUBRICATION") for x in sops):
        sops = [x for x in sops if norm(x["sheet"]) != norm("SOP LUBRICATION")]
        _log("LUBRICATION         %d ماركة — شيت التشحيم القديم اتشال" % len(lub_sops))

    # عميل كل اسطمبة من ملف Data Of Mold (اسم الشيت = العميل)
    mold_clients = {}
    try:
        for _f in repo_files():
            if norm(file_label(_f["name"])) == norm("Data Of Mold"):
                for _m in _file_meta(_f["path"], _f["size"], _f["mtime"]):
                    _client = txt(_m["name"]).strip()
                    _tbl = _sheet_table(_f["path"], _f["size"], _f["mtime"], _m["name"])
                    if not _tbl["headers"]:
                        continue
                    for _r in _tbl["rows"]:
                        _code = code_key(_r[0]) if _r else ""
                        if _code and _code not in mold_clients:
                            mold_clients[_code] = _client
                break
    except Exception:
        mold_clients = {}
    _log("mold clients        %d اسطمبة" % len(mold_clients))

    flags = apply_flags(recs, sops)

    _swb = None
    for _p, _w in finder.loaded():
        _names = {norm(x) for x in _w.sheetnames}
        if _names & {norm(x) for x in ("settings", "parameters", "parameter_defs",
                                       "quick settings", "quick params", "checklist")}:
            _swb = _w
            break
    if _swb is None:
        _swb = openpyxl.Workbook()
    setups, param_defs, settings_state = build_setups(_swb)
    _log("settings            %3d إعداد  %3d بارامتر  %3d تعريف"
          % (settings_state["settings_rows"], settings_state["parameter_rows"], settings_state["def_rows"]))

    bundle_issues = merge_bundles(setups, settings_state)
    _fix_n = _apply_material_fix(recs)
    if _fix_n:
        _log("تصحيح خامة       0103-013095 ساعات التجفيف 3 (كانت 1 في الشيت)")

    # أي شيت من ملفات التقسيم مش موجود في أي ملف؟ بنقول اسم الملف بالظبط
    _have_sheets = set(finder.found)
    for _p in _paths:
        try:
            _ro = openpyxl.load_workbook(_p, read_only=True)
            _have_sheets |= {norm(n) for n in _ro.sheetnames}
            try:
                _ro.close()
            except Exception:
                pass
        except Exception:
            pass
    MISSING_FILES = []
    for _fn, _sheets in SPLIT_FILES:
        _lost = [x for x in _sheets if norm(x) not in _have_sheets]
        if _lost:
            MISSING_FILES.append((_fn, _lost))
    for _fn, _lost in MISSING_FILES:
        _log("ناقص: %s — شيت %s" % (_fn, " / ".join(_lost)))
    sha = sources_sha256()

    data = {
        "built_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "source_file": " + ".join(os.path.basename(_p2) for _p2, _sh2 in
                                  sorted(finder.used.items(), key=lambda kv: _split_rank(kv[0])) if _sh2),
        "source_files": [{"file": os.path.basename(_p2), "sheets": sorted(_sh2)}
                         for _p2, _sh2 in sorted(finder.used.items(), key=lambda kv: _split_rank(kv[0]))],
        "missing_files": MISSING_FILES,
        "source_sha256": sha,
        "headers": headers,
        "parts": recs["parts"],
        "machines": recs["machines"],
        "molds": recs["molds"],
        "resins": recs["resins"],
        "mixes": recs["mixes"],
        "sops": sops,
        "setups": setups,
        "param_defs": param_defs,
        "settings_state": settings_state,
        "bundle_issues": bundle_issues,
        "review_flags": flags,
        "mold_clients": mold_clients,
        "superseded": {},
    }
    _dup_priority(data)   # قاعدة التكرار: المعتمد الأول، وبعده الأجدد
    _log("تكرار              %d سجل قديم متشال من العدّ" % sum(len(v) for v in (data.get("superseded") or {}).values()))
    with open(DATA_PATH, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=1)
    _log("\nتم: %s (%.0f KB)" % (DATA_PATH, os.path.getsize(DATA_PATH) / 1024))
    _log("صور: %d ملف" % sum(len(fs) for _, _, fs in os.walk(os.path.join(ASSETS, "sop"))))


# ------------------------------------------------------------------ data
_SHA_CACHE = {}


@st.cache_resource(show_spinner=False)
def _sha_cache():
    """كاش بصمات الملفات — عايش على مستوى البروسيس مش الـrerun."""
    return {}


def file_sha256(path):
    """بصمة الملف. بنحفظها في الرام لحد ما حجم/تاريخ الملف يتغير،
    عشان ملفات الـ85 ميجا ما تتقراش كل مرة المستخدم يدوس زرار."""
    _cache = _sha_cache()
    try:
        stt = os.stat(path)
        key = (path, stt.st_size, int(stt.st_mtime))
        if key in _cache:
            return _cache[key]
    except OSError:
        key = None
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    digest = h.hexdigest()
    if key is not None:
        _cache[key] = digest
    return digest


APP_DATA_REPO_PATHS = ("data/app_data.json", "app_data.json")


def _fetch_app_data_from_repo():
    """تنزيل app_data.json من الريبو بدل بناء 235 ميجا من أول وجديد.
    بيرجع True لو الملف اتكتب. لو الريبو مش متاح، بيرجع False وبنبني عادي."""
    st_ = get_store()
    if not st_.repo:
        return False
    try:
        for _p in APP_DATA_REPO_PATHS:
            code, res = _gh("GET", "https://api.github.com/repos/%s/contents/%s?ref=%s"
                            % (st_.repo, _ghp(_p), st_.branch), st_.token)
            if code == 200 and isinstance(res, dict) and res.get("content"):
                raw = base64.b64decode(res["content"])
                json.loads(raw.decode("utf-8"))          # لازم يكون JSON سليم قبل ما نكتبه
                os.makedirs(DATA_DIR, exist_ok=True)
                with open(DATA_PATH, "wb") as fh:
                    fh.write(raw)
                return True
    except Exception:
        return False
    return False


@st.cache_resource(show_spinner="جاري تحميل البيانات...")
def _iter_sop_images(doc):
    """كل مسارات صور الـSOP في الداتا: steps و blocks و extra_images."""
    for s in (doc.get("sops") or []):
        for x in (s.get("extra_images") or []):
            yield x
        for stp in (s.get("steps") or []):
            for x in (stp.get("images") or []):
                yield x
        for blk in (s.get("blocks") or []):
            for x in (blk.get("images") or []):
                yield x


def _data_images_missing(doc, limit=5):
    """فيه صور SOP مطلوبة في الداتا ومش موجودة على السيرفر؟"""
    miss = 0
    for _x in _iter_sop_images(doc):
            p = _x.get("path") if isinstance(_x, dict) else str(_x)
            if not p:
                continue
            try:
                if (os.path.exists(p) or os.path.exists(os.path.join(ASSETS, p))
                        or os.path.exists(os.path.join(DATA_ROOT, p))):
                    continue
            except Exception:
                continue
            miss += 1
            if miss >= limit:
                return True
    return False


def load_data():
    """يقرا app_data.json الجاهز من الريبو، ولو مش موجود أو الإكسل اتغير بيبني من الاكسل."""
    global MISSING_FILES
    _have_master = has_any_xlsx()
    if not os.path.exists(DATA_PATH):
        # الكولد ستارت: نزّل الملف الجاهز من الريبو الأول — مش مربوط بوجود الإكسل
        _fetch_app_data_from_repo()
    need = not os.path.exists(DATA_PATH)
    if not need:
        try:
            with open(DATA_PATH, encoding="utf-8") as f:
                old = json.load(f)
        except Exception:
            old = {}
            need = True
        if not need and _have_master:
            # بصمة الإكسل اتغيرت؟ يبقى الملف الجاهز قديم وبنبني من جديد
            try:
                need = old.get("source_sha256") != sources_sha256()
            except Exception:
                need = True
        if not need and old and _data_images_missing(old):
            # صور الـSOP مش على السيرفر: نبني تاني عشان تتولّد من ملفات الإكسل
            if _have_master:
                need = True
            else:
                st.session_state["_img_warn"] = True
    if need and not _have_master:
        st.error("مفيش أي ملف إكسل في فولدر التطبيق، و app_data.json مش موجود كمان. "
                 "ارفع ملفات الإكسل (أو app_data.json) في نفس فولدر app.py أو جوه أي فولدر جواه.")
        st.stop()
    if need:
        build_data()
    with open(DATA_PATH, encoding="utf-8") as f:
        _d = json.load(f)
    MISSING_FILES = [tuple(x) for x in (_d.get("missing_files") or []) if isinstance(x, (list, tuple))]
    return _d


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
    "setup": "إعداد تشغيل",
    "resin": "خامة",
    "mix": "خلطة",
    "sop": "SOP",
}
# أيقونات خطية جوه الملف نفسه (SVG inline) — مفيش ملفات صور في الريبو، وبتاخد لون النص تلقائيًا.
_ICO = {
    'machine': 'M19.93,8.35l-3.6,1.68L14,7.7V6.3l2.33-2.33l3.6,1.68c0.38,0.18,0.82,0.01,1-0.36c0.18-0.38,0.01-0.82-0.36-1l-3.92-1.83 c-0.38-0.18-0.83-0.1-1.13,0.2L13.78,4.4C13.6,4.16,13.32,4,13,4c-0.55,0-1,0.45-1,1v1H8.82C8.4,4.84,7.3,4,6,4C4.34,4,3,5.34,3,7 c0,1.1,0.6,2.05,1.48,2.58L7.08,18H6c-1.1,0-2,0.9-2,2v1h13v-1c0-1.1-0.9-2-2-2h-1.62L8.41,8.77C8.58,8.53,8.72,8.28,8.82,8H12v1 c0,0.55,0.45,1,1,1c0.32,0,0.6-0.16,0.78-0.4l1.74,1.74c0.3,0.3,0.75,0.38,1.13,0.2l3.92-1.83c0.38-0.18,0.54-0.62,0.36-1 C20.75,8.34,20.31,8.17,19.93,8.35z M6,8C5.45,8,5,7.55,5,7c0-0.55,0.45-1,1-1s1,0.45,1,1C7,7.55,6.55,8,6,8z M11.11,18H9.17 l-2.46-8h0.1L11.11,18z',
    'mold': 'M11.99 18.54l-7.37-5.73L3 14.07l9 7 9-7-1.63-1.27zM12 16l7.36-5.73L21 9l-9-7-9 7 1.63 1.27L12 16zm0-11.47L17.74 9 12 13.47 6.26 9 12 4.53z',
    'part': 'M12 2l-5.5 9h11L12 2zm0 3.84L13.93 9h-3.87L12 5.84zM17.5 13c-2.49 0-4.5 2.01-4.5 4.5s2.01 4.5 4.5 4.5 4.5-2.01 4.5-4.5-2.01-4.5-4.5-4.5zm0 7c-1.38 0-2.5-1.12-2.5-2.5s1.12-2.5 2.5-2.5 2.5 1.12 2.5 2.5-1.12 2.5-2.5 2.5zM3 21.5h8v-8H3v8zm2-6h4v4H5v-4z',
    'resin': 'M10 12c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2zM6 8c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2zm0 8c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2zm12-8c1.1 0 2-.9 2-2s-.9-2-2-2-2 .9-2 2 .9 2 2 2zm-4 8c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2zm4-4c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2zm-4-4c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2zm-4-4c-1.1 0-2 .9-2 2s.9 2 2 2 2-.9 2-2-.9-2-2-2z',
    'mix': 'M13,11.33L18,18H6l5-6.67V6h2 M15.96,4H8.04C7.62,4,7.39,4.48,7.65,4.81L9,6.5v4.17L3.2,18.4C2.71,19.06,3.18,20,4,20h16 c0.82,0,1.29-0.94,0.8-1.6L15,10.67V6.5l1.35-1.69C16.61,4.48,16.38,4,15.96,4L15.96,4z',
    'setup': 'M19 5v2h-4V5h4M9 5v6H5V5h4m10 8v6h-4v-6h4M9 17v2H5v-2h4M21 3h-8v6h8V3zM11 3H3v10h8V3zm10 8h-8v10h8V11zm-10 4H3v6h8v-6z',
    'sop': 'M8 16h8v2H8zm0-4h8v2H8zm6-10H6c-1.1 0-2 .9-2 2v16c0 1.1.89 2 1.99 2H18c1.1 0 2-.9 2-2V8l-6-6zm4 18H6V4h7v5h5v11z',
    'files': 'M9.17 6l2 2H20v10H4V6h5.17M10 4H4c-1.1 0-1.99.9-1.99 2L2 18c0 1.1.9 2 2 2h16c1.1 0 2-.9 2-2V8c0-1.1-.9-2-2-2h-8l-2-2z',
    'delete': 'M16 9v10H8V9h8m-1.5-6h-5l-1 1H5v2h14V4h-3.5l-1-1zM18 7H6v12c0 1.1.9 2 2 2h8c1.1 0 2-.9 2-2V7z',
    'ask': 'M11.99 2C6.47 2 2 6.48 2 12s4.47 10 9.99 10C17.52 22 22 17.52 22 12S17.52 2 11.99 2zm7.48 7.16l-5.01-.43-2-4.71c3.21.19 5.91 2.27 7.01 5.14zm-5.07 6.26L12 13.98l-2.39 1.44.63-2.72-2.11-1.83 2.78-.24L12 8.06l1.09 2.56 2.78.24-2.11 1.83.64 2.73zm-2.86-11.4l-2 4.72-5.02.43c1.1-2.88 3.8-4.97 7.02-5.15zM4 12c0-.64.08-1.26.23-1.86l3.79 3.28-1.11 4.75C5.13 16.7 4 14.48 4 12zm3.84 6.82L12 16.31l4.16 2.5c-1.22.75-2.64 1.19-4.17 1.19-1.52 0-2.94-.44-4.15-1.18zm9.25-.65l-1.11-4.75 3.79-3.28c.14.59.23 1.22.23 1.86 0 2.48-1.14 4.7-2.91 6.17z',
    'tune': 'M3 17v2h6v-2H3zM3 5v2h10V5H3zm10 16v-2h8v-2h-8v-2h-2v6h2zM7 9v2H3v2h4v2h2V9H7zm14 4v-2H11v2h10zm-6-4h2V7h4V5h-4V3h-2v6z',
    'check': 'M22,7h-9v2h9V7z M22,15h-9v2h9V15z M5.54,11L2,7.46l1.41-1.41l2.12,2.12l4.24-4.24l1.41,1.41L5.54,11z M5.54,19L2,15.46 l1.41-1.41l2.12,2.12l4.24-4.24l1.41,1.41L5.54,19z',
    'maint': 'M22.61 18.99l-9.08-9.08c.93-2.34.45-5.1-1.44-7C9.79.61 6.21.4 3.66 2.26L7.5 6.11 6.08 7.52 2.25 3.69C.39 6.23.6 9.82 2.9 12.11c1.86 1.86 4.57 2.35 6.89 1.48l9.11 9.11c.39.39 1.02.39 1.41 0l2.3-2.3c.4-.38.4-1.01 0-1.41zm-3 1.6l-9.46-9.46c-.61.45-1.29.72-2 .82-1.36.2-2.79-.21-3.83-1.25C3.37 9.76 2.93 8.5 3 7.26l3.09 3.09 4.24-4.24-3.09-3.09c1.24-.07 2.49.37 3.44 1.31 1.08 1.08 1.49 2.57 1.24 3.96-.12.71-.42 1.37-.88 1.96l9.45 9.45-.88.89z',
}


def _svg(name, size=16):
    """أيقونة SVG مضمّنة — بتاخد لون النص الحالي، فبتشتغل في الفاتح والغامق."""
    _d = _ICO.get(name, "")
    if not _d:
        return ""
    return ('<svg class="ico" width="%d" height="%d" viewBox="0 0 24 24" fill="currentColor" '
            'aria-hidden="true" focusable="false"><path d="%s"/></svg>' % (size, size, _d))


# نفس الأيقونات لأزرار Streamlit (الزرار بياخد نص بس)
TYPE_MICO = {
    "machine": ":material/precision_manufacturing:",
    "mold": ":material/layers:",
    "part": ":material/category:",
    "resin": ":material/grain:",
    "mix": ":material/science:",
    "setup": ":material/dashboard:",
    "sop": ":material/description:",
    "files": ":material/folder:",
    "delete": ":material/delete:",
    "check": ":material/checklist:",
    "maint": ":material/build:",
}

MENU_ICO = {
    "الأعطال": TYPE_MICO["maint"],
    "الماكينات": TYPE_MICO["machine"],
    "الاسطمبات": TYPE_MICO["mold"],
    "الخامات": TYPE_MICO["resin"],
    "الأجزاء": TYPE_MICO["part"],
    "كل الملفات": TYPE_MICO["files"],
    "الإعدادات المحذوفة": TYPE_MICO["delete"],
}


@st.cache_resource(show_spinner=False)
def _perf_memo():
    """قاموس كاش واحد للبروسيس — عشان نتجنب إعادة بناء الفهارس كل rerun."""
    return {}


def _memo_get(name, sig, fn):
    """نفس النتيجة لنفس التوقيع من غير ما نعمل hash لديكشنري كبير."""
    if sig is None:
        return fn()
    m = _perf_memo()
    k = (name, sig)
    if k in m:
        return m[k]
    val = fn()
    try:
        if len(m) > 8:
            for kk in list(m.keys())[:-4]:
                m.pop(kk, None)
    except Exception:
        pass
    m[k] = val
    return val


def _quick_sig(data):
    """توقيع رخيص للداتا: وقت البناء + بصمة المصدر + أعداد السجلات."""
    try:
        return (data.get("built_at") or "", data.get("source_sha256") or "",
                len(data.get("machines") or ()), len(data.get("molds") or ()),
                len(data.get("parts") or ()), len(data.get("resins") or ()),
                len(data.get("setups") or ()), len(data.get("sops") or ()),
                len(data.get("mixes") or ()))
    except Exception:
        return None


def _store_sig(store):
    """بصمة المخزن — بتتغير مع أي حفظ، فالليستات بتتبني تاني لما الداتا تتغير بس."""
    try:
        if not store.enabled():
            return ""
        doc = store.read()
        return hashlib.sha256(json.dumps(doc, sort_keys=True, ensure_ascii=False).encode("utf-8")).hexdigest()[:20]
    except Exception:
        return "err-%d" % int(time.time() * 1000)


def build_index(data, _sig=None):
    return _memo_get("index", _sig or _quick_sig(data), lambda: _build_index_impl(data))


def _build_index_impl(data):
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
            "key": resin_key(r),
            "title": code,
            "sub": " · ".join(x for x in [r.get("resin_type"), r.get("supplier"),
                                          ("خلطة " + r.get("mix_code", "")) if r.get("mix_code") else ""] if x),
            "keys": [code, r.get("mix_code", "")],
            "blob": blob_of(r, ["resin_type", "mb_code", "mb_color", "resin_desc", "supplier"]),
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
    for s in data.get("setups", []):
        if not (s.get("status_norm") == STATUS_OK or (s.get("source") and not s.get("status_norm"))):
            continue
        items.append({
            "type": "setup",
            "key": s.get("setup_id", ""),
            "title": s.get("product_id", "") or s.get("setup_id", ""),
            "sub": " · ".join(x for x in ["ماكينة " + s.get("machine_id", "") if s.get("machine_id") else "",
                                           s.get("version", ""),
                                           "خامة " + s.get("material_id", "") if s.get("material_id") else ""] if x),
            "keys": [s.get("product_id", ""), s.get("setup_id", ""), s.get("mold_id", "")],
            "blob": norm(" ".join(str(s.get(k, "")) for k in
                                 ("machine_id", "material_id", "mold_id", "version", "notes"))),
        })
    return items


# كلمات السؤال اللي مش بتساعد البحث: بتتشال قبل المطابقة
ASK_STOP = {norm(w) for w in (
    "الخامة خامة خامه الخامه الخامات مواصفات مواصفاتها مواصفاته بيانات معلومات تفاصيل سجل ورقة "
    "ايه إيه ازاي إزاي اعداد إعداد اعدادات إعدادات تشغيل ماكينة ماكينه الماكينة الماكينه "
    "اسطمبة اسطمبه الاسطمبة الاسطمبه اسطمبات جزء الجزء خلطة خلطه العميل عميل كام اذكر عرفني "
    "اعرف قولي عايز عاوز هو هي على علي عن في من مع كل حاجة حاجه بتاعة بتاع اللي اللي؟ ده دي "
    "جزء الجزء اسطمبات ماكينات خلطات خامات اعدادات").split()}
SEARCH_STOP = ASK_STOP


def _code_hit(code, key):
    """مطابقة كود واحد على مفتاح سجل — مطابقة تامة أو بادئة أو رقم ماكينة (34 = IN 34)."""
    c = re.sub(r"[-_/.\s]", "", code)
    k = re.sub(r"[-_/.\s]", "", key)
    if not c or not k:
        return 0
    if k == c:
        return 100
    if c.isdigit():
        if len(c) < 2:
            return 0
        _n = str(int(c))
        if k == "in" + _n or k == _n:
            return 95
        if re.match(r"^in0*%s$" % re.escape(_n), k):
            return 95
        if re.match(r"^m0*%s-" % re.escape(_n), k):
            return 85           # إعداد تشغيل ماكينة رقمها كذا
        return 0
    if k.startswith(c) or c.startswith(k):
        return 80
    if len(c) >= 3 and c in k:
        return 60
    return 0


# أسماء البوليمرات بالعربي → الكود اللي في الشيتات
POLYMER_AR = {
    "بولي بروبيلين": "pp", "بوليبروبيلين": "pp", "بروبيلين": "pp",
    "بولي ايثيلين": "pe", "بولي اثيلين": "pe", "ايثيلين": "pe",
    "بولي ستايرين": "ps", "بوليسترين": "ps", "ستايرين": "ps",
    "اكريلونيتريل بيوتادايين ستايرين": "abs", "ايه بي اس": "abs", "abs": "abs",
    "بولي كربونات": "pc", "كربونات": "pc",
    "بولي اميد": "pa", "نايلون": "pa", "بولي امايد": "pa",
    "بولي اوكسي ميثيلين": "pom", "اسيتال": "pom", "بولي اسيتال": "pom",
    "بولي فينيل كلوريد": "pvc", "بي في سي": "pvc",
    "هاي امباكت": "hips", "هايبس": "hips",
    "بولي ايثيلين تيريفثاليت": "pet", "بي اي تي": "pet",
    "بولي استر": "pet", "بوليستر": "pet",
}


def _word_hit(w, text):
    """كلمة في نص: الكلمات القصيرة (PP / LG) بحدود كلمة، والطويلة بالاحتواء."""
    if not w or not text:
        return False
    if len(w) <= 3:
        return re.search(r"(?<![0-9A-Za-z\u0600-\u06FF])" + re.escape(w)
                         + r"(?![0-9A-Za-z\u0600-\u06FF])", text) is not None
    return w in text


def _search_terms(q):
    """يفكّك السؤال لأكواد وكلمات: «الخامة 0103-012645 مواصفاتها إيه؟» → كود واحد."""
    codes, words = [], []
    for raw in re.findall(r"[A-Za-z0-9][A-Za-z0-9\-_/.]*", q or ""):
        t = norm(raw).strip("-_/.")
        if not t:
            continue
        if any(ch.isdigit() for ch in t):
            codes.append(t)
        elif len(t) >= 2:
            words.append(t)
    for w in re.split(r"[^0-9A-Za-z\u0600-\u06FF]+", norm(q or "")):
        w = w.strip("؟?،,.!؛;:ـ")
        if not w or len(w) < 2 or w in ASK_STOP or any(ch.isdigit() for ch in w):
            continue
        words.append(w)

    # أسماء البوليمرات بالعربي بتتحول لكودها (بولي بروبيلين → pp)
    _nq = " " + norm(q or "") + " "
    _extra = []
    for _ph, _code in POLYMER_AR.items():
        if " " + norm(_ph) + " " in _nq:
            _extra.append(_code)
            words = [w for w in words if w not in norm(_ph).split()]
    words += _extra

    def _uniq(x):
        out = []
        for i in x:
            if i not in out:
                out.append(i)
        return out
    return _uniq(codes), _uniq(words)


def search(items, query, limit_per_type=8):
    """بحث على ٣ طبقات: مطابقة السؤال كله، وكل كود لوحده، وبعدين الكلمات."""
    qn = norm(query)
    if not qn:
        return {}
    qc = qn.replace(" ", "")
    codes, words = _search_terms(query)
    scored = []
    for it in items:
        keys = [norm(k) for k in it["keys"] if k]
        kc_keys = [k.replace(" ", "") for k in keys]
        best = 0
        # ١) مطابقة السؤال كله زي ما هي (بكود واحد النتيجة زي الأول بالظبط)
        for k in keys:
            kc = k.replace(" ", "")
            if k == qn or kc == qc:
                best = max(best, 100)
            elif k.startswith(qn) or kc.startswith(qc):
                best = max(best, 80)
            elif qn in k or (len(qc) > 2 and qc in kc):
                best = max(best, 60)
        # ٢) كل كود في السؤال بيتطابق لوحده، ودرجته الحقيقية بتحافظ على الترتيب
        for code in codes:
            _h = max([_code_hit(code, k) for k in keys + kc_keys] or [0])
            if _h >= 60:
                best = max(best, _h)
        # ٣) الكلمات: كلها في الوصف، أو كلمة في مفتاح، أو (سؤال بكلمة واحدة) في الوصف
        if not best and len(qn) >= 2 and qn in it["blob"]:
            best = 35
        if words:
            if all(_word_hit(w, it["blob"]) for w in words):
                best = max(best, 45)
            elif any(_word_hit(w, k) for w in words for k in keys):
                best = max(best, 40)
            elif len(words) == 1 and _word_hit(words[0], it["blob"]):
                best = max(best, 25)
        if best:
            scored.append((best, it))
    _torder = {"resin": 0, "mix": 1, "mold": 2, "machine": 3, "setup": 4, "part": 5, "sop": 6}
    scored.sort(key=lambda x: (-x[0], _torder.get(x[1]["type"], 9), x[1]["title"]))
    out = {}
    for score, it in scored:
        out.setdefault(it["type"], []).append(it)
    return out


# ------------------------------------------------------------------ links
def build_links(data, _sig=None):
    return _memo_get("links", _sig or _quick_sig(data), lambda: _build_links_impl(data))


def _build_links_impl(data):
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
NAV_HIST_KEY = "nav_hist"
NAV_CUR_KEY = "nav_cur"


def _nav_loc():
    """مكان الصفحة الحالي — بيتحفظ في التاريخ عشان «رجوع» يرجّع نفس المكان."""
    _r = st.session_state.get("rec") or {}
    return {"page": st.session_state.get("page") or "",
            "sec": st.session_state.get("sec") or "بحث",
            "kind": (_r or {}).get("kind") or "",
            "key": str((_r or {}).get("key") or ""),
            "m_path": list(st.session_state.get("m_path") or [])}


def _nav_label(loc):
    """اسم المكان اللي هنرجع له — بيتكتب تحت الزرار."""
    _k = (loc or {}).get("kind") or ""
    if _k:
        return {"machine": "الماكينة", "mold": "الاسطمبة", "resin": "الخامة", "mix": "الخلطة",
                "part": "الجزء", "setup": "إعداد التشغيل", "sop": "SOP"}.get(_k, "السجل")
    _p = (loc or {}).get("page") or ""
    if _p:
        return {"newmold": "تسجيل اسطمبة", "entry": "setting sheet", "newpart": "إضافة جزء",
                "newmaterial": "تسجيل خامة", "faults": "الأعطال", "qr": "QR",
                "resume": "الاستكمال", "print": "الطباعة", "moldspecs": "بيانات الاسطمبة"}.get(_p, "الصفحة السابقة")
    _s = (loc or {}).get("sec") or ""
    return {"بحث": "الرئيسية", "مكن": "الماكينات", "اسطمبات": "الاسطمبات", "أجزاء": "الأجزاء",
            "خامات": "الخامات", "خلطات": "الخلطات", "تشغيل": "التشغيل", "فحص": "الفحص",
            "القوايم": "القوايم", "اسأل": "اسأل", "إضافة جزء": "إضافة جزء",
            "إعدادات": "الإعدادات"}.get(_s, "السابق")


def _nav_track():
    """كل مرة الصفحة تتغير، المكان القديم بيتزق على التاريخ — فالتنقل وراء بعض."""
    cur = _nav_loc()
    last = st.session_state.get(NAV_CUR_KEY)
    if last is None:
        st.session_state[NAV_CUR_KEY] = cur
        return
    if cur != last:
        hist = list(st.session_state.get(NAV_HIST_KEY) or [])
        hist.append(last)
        st.session_state[NAV_HIST_KEY] = hist[-50:]
        st.session_state[NAV_CUR_KEY] = cur


def _nav_apply(loc):
    loc = loc or {}
    st.session_state["page"] = loc.get("page") or ""
    st.session_state["sec"] = loc.get("sec") or "بحث"
    if loc.get("m_path"):
        st.session_state["m_path"] = list(loc["m_path"])
    else:
        st.session_state.pop("m_path", None)
    if loc.get("kind"):
        st.session_state["rec"] = {"kind": loc["kind"], "key": loc.get("key") or ""}
    else:
        st.session_state.pop("rec", None)
    try:
        st.query_params.pop("r", None)
        st.query_params.pop("p", None)
    except Exception:
        pass
    st.session_state["_qp_p"] = ""
    st.session_state[NAV_CUR_KEY] = loc


def nav_back():
    """يرجع للمكان اللي جيت منه بالظبط — وراء بعض في نفس الصفحة."""
    hist = list(st.session_state.get(NAV_HIST_KEY) or [])
    loc = hist.pop() if hist else {"page": "", "sec": "بحث", "kind": "", "key": "", "m_path": []}
    st.session_state[NAV_HIST_KEY] = hist
    _nav_apply(loc)


def nav_home():
    """رجوع للرئيسية — بيشتغل لما مفيش تاريخ تنقل (أول ما الاب يفتح)."""
    _nav_apply({"page": "", "sec": "بحث", "kind": "", "key": "", "m_path": []})


KIND_PARENT = {"machine": "مكن", "mold": "اسطمبات", "part": "أجزاء", "resin": "خامات",
               "mix": "خلطات", "setup": "تشغيل", "sop": "القوايم"}
PAGE_PARENT = {"moldspecs": ("", "بحث"), "newmold": ("", "بحث"), "entry": ("", "بحث"),
               "newpart": ("", "بحث"), "newmaterial": ("", "بحث"), "resume": ("", "بحث"),
               "qr": ("", "بحث"), "faults": ("", "بحث"), "print": ("", "بحث")}


def _nav_parent(loc):
    """أب المكان الحالي: السجل بيرجع لقايمة قسمه، والصفحة بترجع للرئيسية.
    بيشتغل حتى لو الصفحة اتفتحت من لينك مباشر (مفيش تاريخ)."""
    loc = loc or {}
    _k = loc.get("kind") or ""
    if _k:
        return {"page": "", "sec": KIND_PARENT.get(_k, "بحث"), "kind": "", "key": "", "m_path": []}
    _p = loc.get("page") or ""
    if _p:
        _pg, _sc = PAGE_PARENT.get(_p, ("", "بحث"))
        return {"page": _pg, "sec": _sc, "kind": "", "key": "", "m_path": []}
    if loc.get("m_path"):
        return {"page": "", "sec": "القوايم", "kind": "", "key": "", "m_path": list(loc["m_path"])[:-1]}
    return {"page": "", "sec": "بحث", "kind": "", "key": "", "m_path": []}


def nav_back_button():
    """زرار «رجوع» — نفس المكان فوق في كل صفحة، وبيقول هيرجع لفين.
    لو مفيش تاريخ (أول فتحة)، بيرجع للرئيسية عشان الزرار يفضل موجود دايمًا."""
    hist = st.session_state.get(NAV_HIST_KEY) or []
    _loc = _nav_loc()
    _home = (not _loc["page"]) and (not _loc["kind"]) and (_loc["sec"] == "بحث") and not _loc["m_path"]
    if not hist and _home:
        return
    _dest = hist[-1] if hist else _nav_parent(_loc)
    st.button("→ رجوع", key="nav_back_btn", width="stretch",
              on_click=(nav_back if hist else (lambda: _nav_apply(_dest))))


def go(kind, key):
    st.session_state["rec"] = {"kind": kind, "key": key}
    try:
        st.session_state["q"] = ""
    except Exception:
        # بنتصرف صح لو النداء جاي من غير زرار (الصفحة اتعملت قبل كده)
        pass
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


_NAV_SEEN = {}
_ROW_SEEN = {}


def nav_button(label, kind, key, k):
    """زرار تنقل. المفتاح بيبقى فريد لكل عنصر في الصفحة، ولو حصل أي خطأ بيظهر كنص مش بيوقّع الصفحة."""
    base = str(k)
    n = _NAV_SEEN.get(base, 0)
    _NAV_SEEN[base] = n + 1
    uniq = base if n == 0 else "%s#%d" % (base, n)
    try:
        st.button(label, key=uniq, on_click=go, args=(kind, key), width="stretch")
    except Exception:
        try:
            st.button(label, key=uniq + "##", on_click=go, args=(kind, key), width="stretch")
        except Exception:
            st.markdown('<div class="info">%s</div>' % esc(str(label)), unsafe_allow_html=True)



# ------------------------------------------------------------------ renderers
@st.cache_data(ttl=600, show_spinner=False)
def _machine_sheet_row(path, size, mtime, sheet, machine_no):
    """كل أعمدة الشيت للماكينة دي زي ما هي — [(عنوان العمود, القيمة)]."""
    out = []
    want = norm(machine_no)
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return out
    try:
        ws = wb[sheet]
        hdr = None
        for row in ws.iter_rows(values_only=True):
            vals = [txt(v) for v in row]
            if not any(vals):
                continue
            if hdr is None:
                if sum(1 for v in vals if v) < 2 or all(re.match(r"^column\s*\d+$", v, re.I) for v in vals if v):
                    continue
                hdr = vals
                continue
            if norm(vals[0]) == want:
                for i, h in enumerate(hdr):
                    v = vals[i] if i < len(vals) else ""
                    if h and v:
                        out.append((h, v))
                break
    except Exception:
        return out
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return out


def _maintenance_file():
    """ملف تعليمات صيانة الماكينات والخدمات لو موجود."""
    for cand in repo_files():
        lab = norm(file_label(cand["name"]))
        if "maintenance" in lab or norm("صيانة") in lab:
            return cand
    return None


def _maintenance_block_for(code):
    """بلوك تعليمات الصيانة اللي بيخص الماكينة دي، حسب أرقام المكن المكتوبة في الشيت."""
    mf = _maintenance_file()
    if mf is None:
        return None, None
    want = norm(code)
    for b in _maintenance_blocks(mf["path"], mf["size"], mf["mtime"]):
        codes = [c for g in b["machines"] for c in _codes_in(g)]
        if want in [norm(c) for c in codes]:
            b["codes"] = codes
            return mf, b
    return mf, None


def render_machine(data, links, m):
    code = m.get("machine_no", "")
    ro_banner()
    _hc1, _hc2 = st.columns([5, 1])
    with _hc1:
        st.markdown('<div class="rec-title">ماكينة %s</div>' % esc(code), unsafe_allow_html=True)
    with _hc2:
        act_menu("machine", code, m, "ماكينة %s" % code, "pg")
    act_panel("machine", code, m, "pg")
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

    # كل اللي مرتبط بالماكينة كأيقونات — كل واحدة بتفتح صفحتها
    digits = re.sub(r"\D", "", code)
    # الماكينة اللي رقمها اتغير: القديم بيفضل مربوط بالإعدادات والـSOP بتاعتها
    _codes = {code}
    _prev = txt(m.get("_prev_no", "")) or txt(m.get("_orig_no", ""))
    if _prev:
        _codes.add(_prev)
    _digits = {re.sub(r"\D", "", c) for c in _codes} - {""}
    _link_keys = {norm(c) for c in _codes} | _digits

    def _on_machine(x):
        return any(c in (x.get("machines") or []) for c in _codes)

    linked = [x for x in data["sops"] if _on_machine(x)
              and not norm(x.get("sheet", "")).startswith(norm("LUBRICATION "))
              and not norm(x.get("sheet", "")).startswith(norm("MAINTENANCE "))]
    lub = [x for x in data["sops"] if norm(x["sheet"]).startswith(norm("LUBRICATION "))
           and _on_machine(x)]
    mine = [x for x in data.get("setups", [])
            if norm(str(x.get("machine_id", ""))) in _link_keys]
    my_files = []
    for x in mine:
        src = str(x.get("source", "") or "")
        if src and src not in my_files:
            my_files.append(src)
    _brand = ""
    if str(m.get("model") or "").strip():
        _brand = str(m.get("model")).strip().split()[0].upper()
    brand_checks = _checklist_map().get(_nrm(_brand), []) if _brand else []
    setup_checks = []
    for src in my_files:
        cf = next((c for c in repo_files() if norm(file_label(c["name"])) == norm(file_label(src))), None)
        if cf is None:
            continue
        for cm in _file_meta(cf["path"], cf["size"], cf["mtime"]):
            if "check" in norm(cm["name"]) and (cf["path"], cm["name"]) not in [(a["path"], b) for a, b in setup_checks]:
                setup_checks.append((cf, cm["name"]))
    def _short(t, n=14):
        t = str(t or "").strip()
        return t if len(t) <= n else t[:n - 1] + "…"

    icons = []
    for x in linked:
        icons.append((" SOP", _short(x.get("label") or x["sheet"]), "sop", x["sheet"],
                      "ic_s_%s_%s" % (digits or code, x["sheet"])))
    for x in lub:
        icons.append((" تزييت", _short(x.get("label") or x["sheet"]), "sop", x["sheet"],
                      "ic_l_%s_%s" % (digits or code, x["sheet"])))
    for x in [y for y in data["sops"]
              if norm(y.get("sheet", "")).startswith(norm("MAINTENANCE "))
              and code in (y.get("machines") or [])]:
        icons.append((" صيانة", _short(x.get("label") or x["sheet"], 30), "sop", x["sheet"],
                      "ic_bm_%s_%s" % (digits or code, x["sheet"])))
    for x in mine:
        icons.append((" إعداد", _short(x.get("version") or x.get("setup_id"), 12), "setup",
                      x.get("setup_id", ""), "ic_g_%s_%s" % (digits or code, x.get("setup_id", ""))))
    for i, (cf, csh) in enumerate(brand_checks):
        _ck = _checklist_kind(csh)
        icons.append((" فحص نوع", _short("%s%s" % (file_label(cf["name"]),
                                                     (" — " + _ck) if _ck else ""), 34), "checksheet",
                      "%s|%s" % (cf["path"], csh), "ic_bc_%d_%s" % (i, digits or code)))
    _mf, _blk = _maintenance_block_for(code)
    _brand_maint = [x for x in data["sops"]
                    if norm(x.get("sheet", "")).startswith(norm("MAINTENANCE "))
                    and code in (x.get("machines") or [])]
    if _blk is not None and not _brand_maint:
        icons.append((" صيانة", _short("%s · %d خطوة" % (_blk["title"], len(_blk["steps"])), 34),
                      "maint", _blk["key"], "ic_m_%s_%s" % (digits or code, _blk["key"])))
    if icons:
        st.markdown('<div class="sec">كل اللي مرتبط بالماكينة</div>', unsafe_allow_html=True)
        st.caption("%d حاجة مرتبطة بالماكينة — دوس على أي واحدة تفتحها." % len(icons))
        _REL_MICO = {"sop": TYPE_MICO["sop"], "setup": TYPE_MICO["setup"],
                     "checksheet": TYPE_MICO["check"], "maint": TYPE_MICO["maint"]}
        for emo, lab, kk, kv, wkey in icons:
            nav_button("%s %s" % (_REL_MICO.get(kk, ""), lab), kk, kv, wkey)
    if not brand_checks:
        st.caption("مفيش قايمة فحص مسجلة للنوع ده%s."
                   % ((" (%s)" % _brand) if _brand else ""))
    if setup_checks:
        with st.expander("قوايم فحص جوه ملفات الإعدادات (%d) — مش قوايم نوع الماكينة" % len(setup_checks)):
            for _i, (cf, csh) in enumerate(setup_checks):
                nav_button("%s · %s" % (file_label(cf["name"]), csh), "checksheet",
                           "%s|%s" % (cf["path"], csh), "ic_sc_%d_%s" % (_i, digits or code))
    if _blk is None:
        _covered = []
        if _mf is not None:
            for _b in _maintenance_blocks(_mf["path"], _mf["size"], _mf["mtime"]):
                _covered.append(_b["title"].replace("MAINTENANCE OF ", "").replace(" MACHINE", "").strip())
        st.caption("مفيش تعليمات صيانة مسجلة لنوع الماكينة دي في شيت تعليمات صيانة الماكينات%s."
                   % ((" — المسجل حاليًا: " + "، ".join(_covered)) if _covered else ""))

    st.markdown('<div class="sec">مواصفات الماكينة</div>', unsafe_allow_html=True)
    kv_table(m.get("_pairs", []), skip=("ملاحظات / تصحيحات", "ملاحظات"))

    notes = [v for k, v in m.get("_pairs", []) if k.startswith("ملاحظات") and v]
    if notes:
        with st.expander("ملاحظات مكتوبة في الشيت"):
            for n in notes:
                st.markdown("- " + esc(n), unsafe_allow_html=True)

    st.markdown('<div class="sec">SOPs مرتبطة بالماكينة</div>', unsafe_allow_html=True)
    if linked:
        for _i, s in enumerate(linked):
            nav_button("%s — %s" % (s["sheet"], s.get("title") or s.get("label", "")), "sop", s["sheet"],
                       "sop_%s_%s_%d" % (code, s["sheet"], _i))
    else:
        st.markdown('<div class="info">مفيش SOP مسجل على الماكينة دي بالتحديد في الشيت.</div>', unsafe_allow_html=True)

    # التزييت: خطوات التشحيم اللي مكتوب إنها بتنطبق على الماكينة دي
    if lub:
        st.markdown('<div class="sec">التزييت والصيانة</div>', unsafe_allow_html=True)
        for s in lub:
            nav_button("%s — %d خطوة" % (s.get("label", s["sheet"]), len(s.get("steps") or [])),
                       "sop", s["sheet"], "lub_" + code + s["sheet"])

    # صيانة الماكينة من ملف الماركة (MAINTENANCE <BRAND>)
    _bm = [y for y in data["sops"] if norm(y.get("sheet", "")).startswith(norm("MAINTENANCE "))
           and code in (y.get("machines") or [])]
    if _bm:
        st.markdown('<div class="sec">صيانة الماكينة</div>', unsafe_allow_html=True)
        for _s in _bm:
            nav_button("%s — %d خطوة" % (_s.get("label", _s["sheet"]), len(_s.get("steps") or [])),
                       "sop", _s["sheet"], "bm_" + code + _s["sheet"])

    # إعدادات التشغيل المسجلة على الماكينة دي
    if mine:
        st.markdown('<div class="sec">إعدادات تشغيل على الماكينة دي</div>', unsafe_allow_html=True)
        setup_buttons(mine, "hm_" + code)

    # قوايم الفحص: من ملفات المنتجات اللي بتشتغل على الماكينة دي
    if setup_checks:
        st.markdown('<div class="sec">قوايم الفحص</div>', unsafe_allow_html=True)
        for i, (f, sh) in enumerate(setup_checks):
            st.button("\u2066%s\u2069 — \u2066%s\u2069" % (sh, file_label(f["name"])),
                      key="hchk_%d_%s" % (i, digits or code),
                      on_click=go, args=("checksheet", "%s|%s" % (f["path"], sh)))

    # كل أعمدة الشيت زي ما هي — عشان أي خانة في الشيت تبان في التطبيق
    mf, msheet = _machines_sheet_for("injection")
    if mf is not None and len(m.get("_pairs") or []) < 30:
        full = _machine_sheet_row(mf["path"], mf["size"], mf["mtime"], msheet, code)
        if not full and _prev:
            full = _machine_sheet_row(mf["path"], mf["size"], mf["mtime"], msheet, _prev)
        if full:
            with st.expander("كل أعمدة الشيت (%d خانة)" % len(full)):
                st.caption("نفس أعمدة شيت %s زي ما هي، من غير أي تحويل." % msheet)
                if m.get("_edited") or m.get("_prev_no"):
                    st.caption("القيم فوق دي من الشيت الأصلي قبل تعديلات التطبيق — التعديلات ظاهرة في الكارت.")
                kv_table(full)

    general = [s for s in data["sops"] if not s.get("machines") and not s.get("equipment")]
    if general:
        st.markdown('<div class="sec">SOPs عامة (الشيت مش بيحدد ماكينة)</div>', unsafe_allow_html=True)
        for _i, s in enumerate(general):
            nav_button("%s — %s" % (s["sheet"], s.get("title") or s.get("label", "")), "sop", s["sheet"],
                       "gsop_%s_%s_%d" % (code, s["sheet"], _i))


def visible_setups(data, product="", mold=""):
    """إعدادات تظهر تحت الجزء/الاسطمبة: المعتمدة + اللي جاية من ملف أو quick من غير حالة."""
    out = []
    for x in data.get("setups", []):
        if not (x.get("status_norm") == STATUS_OK or (x.get("source") and not x.get("status_norm"))):
            continue
        if (product and code_key(x.get("product_id", "")) == code_key(product)) or \
           (mold and code_key(x.get("mold_id", "")) == code_key(mold)):
            out.append(x)
    return out


def setup_buttons(items, tag):
    for x in items:
        nav_button("%s · ماكينة %s · %s" % (x.get("setup_id", ""), x.get("machine_id", "") or "غير مسجل",
                                               x.get("status", "") or "غير مسجل"),
                   "setup", x.get("setup_id", ""), "%s_%s" % (tag, x.get("setup_id", "")))


def render_mold(data, links, m):
    code = m.get("mold_code", "")
    ro_banner()
    _hc1, _hc2 = st.columns([5, 1])
    with _hc1:
        st.markdown('<div class="rec-title">اسطمبة %s</div>' % esc(code), unsafe_allow_html=True)
    with _hc2:
        act_menu("mold", code, m, "اسطمبة %s" % code, "pg")
    act_panel("mold", code, m, "pg")
    chips = []
    if m.get("client"):
        chips.append('<span class="chip">%s</span>' % esc(m["client"]))
    for a in m.get("aliases", []):
        chips.append('<span class="chip warn">كود بديل: %s</span>' % esc(a))
    st.markdown("".join(chips), unsafe_allow_html=True)

    for note in m.get("review_notes", []):
        st.markdown('<div class="warnbox"> %s</div>' % esc(note), unsafe_allow_html=True)

    st.markdown('<div class="sec">إضافة</div>', unsafe_allow_html=True)
    st.button("اعمل setting sheet للاسطمبة دي", key="mold_new_setup_" + code_key(code), width="stretch",
              on_click=go_page, args=("entry", {"mold": code}))

    st.markdown('<div class="sec">مواصفات الاسطمبة</div>', unsafe_allow_html=True)
    kv_table(m.get("_pairs", []))

    mk = code_key(code)
    parts = links["parts_by_mold"].get(mk, [])
    st.markdown('<div class="sec">الأجزاء اللي بتتعمل على الاسطمبة (%d)</div>' % len(parts), unsafe_allow_html=True)
    if parts:
        for i, p in enumerate(parts):
            nav_button("%s — %s" % (p.get("part_code", ""), p.get("part_name", "")), "part",
                       p.get("part_code", "") + "|" + str(p.get("_row")),
                       "p_%s_%s_%d" % (str(p.get("_row")), mk, i))
    else:
        st.markdown('<div class="info">مفيش أجزاء مربوطة بالكود ده في شيت Main Data.</div>', unsafe_allow_html=True)

    # كل السجلات اللي على الاسطمبة (مش المعتمدة بس) — صفحة الـQR لازم توري كل حاجة
    ms = [x for x in data.get("setups", []) if code_key(x.get("mold_id", "")) == mk]

    # المكن اللي بيشغّل الاسطمبة — من السجلات نفسها
    st.markdown('<div class="sec">المكن اللي بيشغّل الاسطمبة</div>', unsafe_allow_html=True)
    _machs = []
    for _x in ms:
        _mid = str(_x.get("machine_id", "") or "").strip()
        if _mid and _mid not in _machs:
            _machs.append(_mid)
    if _machs:
        _mc = st.columns(min(len(_machs), 3))
        for _i, _mid in enumerate(_machs):
            with _mc[_i % len(_mc)]:
                nav_button("ماكينة %s" % _mid, "machine", _mid, "mo_m_%s_%s" % (mk, _mid))
    else:
        st.markdown('<div class="info">مفيش ماكينة مسجلة للاسطمبة دي — المكن بيتجمع من إعدادات التشغيل المسجلة.</div>',
                    unsafe_allow_html=True)

    # الخامات اللي بتشتغل بيها — من السجلات ومن أجزاء الاسطمبة
    st.markdown('<div class="sec">الخامات اللي بتشتغل بيها</div>', unsafe_allow_html=True)
    _mats, _mtypes = [], {}
    for _x in ms:
        _m = str(_x.get("material_id", "") or "").strip()
        if _m and _m not in _mats:
            _mats.append(_m)
    for _p in parts:
        _rc = str(_p.get("resin_code", "") or "").strip()
        if _rc and _rc not in _mats:
            _mats.append(_rc)
        if _rc and _p.get("resin_type"):
            _mtypes.setdefault(_rc, str(_p.get("resin_type")))
    if _mats:
        st.markdown("".join('<span class="chip">%s%s</span>'
                            % (esc(_m), (" · " + esc(_mtypes[_m])) if _m in _mtypes else "")
                            for _m in _mats), unsafe_allow_html=True)
    else:
        st.markdown('<div class="info">مفيش خامة مسجلة للاسطمبة دي لحد دلوقتي.</div>', unsafe_allow_html=True)

    if ms:
        st.markdown('<div class="sec">إعدادات التشغيل (%d)</div>' % len(ms), unsafe_allow_html=True)
        for _x in ms:
            nav_button("%s · ماكينة %s · %s · %s"
                       % (str(_x.get("setup_id", "")), str(_x.get("machine_id", "") or "غير مسجل"),
                          str(_x.get("date", "") or "غير مسجل"), str(_x.get("status", "") or "غير مسجل")),
                       "setup", _x.get("setup_id", ""), "mo_su_%s_%s" % (mk, _x.get("setup_id", "")))
        _all = [(_x, (_im if isinstance(_im, dict) else {"path": str(_im)}))
                for _x in ms for _im in (_x.get("images") or [])]
        if _all:
            st.markdown('<div class="sec">صور الإعدادات (%d)</div>' % len(_all), unsafe_allow_html=True)
            _st = get_store()
            for _x, _im in _all[:40]:
                _raw = _st.get_image(_im.get("path", ""))
                _cap = " · ".join([str(_x.get("machine_id", "") or ""), str(_x.get("date", "") or ""),
                                   str(_im.get("label", "") or "")]).strip(" ·")
                if _raw:
                    try:
                        st.image(_raw, caption=_cap, width=300)
                    except Exception:
                        st.caption("%s: الصورة مش مقروءة" % (_cap or "صورة"))
                else:
                    st.caption("%s (الصورة مش متاحة دلوقتي)" % (_cap or "صورة"))
            if len(_all) > 40:
                st.caption("فيه %d صورة كمان — كلها في صفحات الإعدادات فوق." % (len(_all) - 40))

    # SOP: التركيب + أي SOP الشيت بيقول إنها بتنطبق على الاسطمبة أو على أجزائها
    st.markdown('<div class="sec">SOP التركيب</div>', unsafe_allow_html=True)
    _seen = set()
    for _i, s in enumerate(data["sops"]):
        if s["sheet"] == "SOP MOLD":
            _seen.add(s["sheet"])
            nav_button("%s — %s" % (s["sheet"], s.get("title", "")), "sop", s["sheet"],
                       "sopmold_%s_%s_%d" % (code, s["sheet"], _i))
    _rel = []
    for _k in [code] + [str(_p.get("part_code", "")) for _p in parts]:
        for _s in linked_sops(data, _k):
            if _s["sheet"] not in _seen and _s["sheet"] not in [r["sheet"] for r in _rel]:
                _rel.append(_s)
    if _rel:
        st.markdown('<div class="sec">SOP مرتبطة بالاسطمبة وأجزائها</div>', unsafe_allow_html=True)
        for _i, _s in enumerate(_rel):
            nav_button("%s — %s" % (_s["sheet"], _s.get("title") or _s.get("label", "")), "sop",
                       _s["sheet"], "morel_%s_%s_%d" % (mk, _s["sheet"], _i))


def render_part(data, links, p):
    code = p.get("part_code", "")
    ro_banner()
    _pk = code + "|" + str(p.get("_row"))
    _hc1, _hc2 = st.columns([5, 1])
    with _hc1:
        st.markdown('<div class="rec-title">جزء %s</div>' % esc(code), unsafe_allow_html=True)
    with _hc2:
        act_menu("part", _pk, p, "الجزء %s" % code, "pg")
    act_panel("part", _pk, p, "pg")
    st.markdown('<div style="font-size:1.05rem;color:var(--t2);margin-bottom:6px">%s</div>' % esc(p.get("part_name", "")), unsafe_allow_html=True)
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
        nav_button("%s — %s" % (mold.get("mold_code", ""), mold.get("client", "")), "mold", mold.get("mold_code", ""), "pm_" + str(p.get("_row")))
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
        for _i, r in enumerate(rows):
            nav_button("%s — خلطة %s" % (r.get("resin_code", ""), r.get("mix_code", "")), "resin",
                       r.get("mix_code", ""), "pr_%s_%d_%s" % (p.get("_row"), _i, r.get("mix_code")))
    else:
        st.markdown('<div class="info">كود الخامة <b>%s</b> مش موجود في شيت الخامات (الشيت نفسه معلّم عليه "لا").</div>'
                    % esc(p.get("resin_code", "")), unsafe_allow_html=True)

    ok_setups = visible_setups(data, product=code, mold=p.get("mold_code", ""))
    if ok_setups:
        st.markdown('<div class="sec">إعدادات التشغيل (%d)</div>' % len(ok_setups), unsafe_allow_html=True)
        for x in ok_setups:
            nav_button("ماكينة %s · نسخة %s" % (x.get("machine_id", "غير مسجل"), x.get("version", "") or "غير مسجل"),
                       "setup", x.get("setup_id", ""), "pp_" + str(x.get("setup_id", "")))


    # ملفات المنتج: أي ملف اكسل في الريبو اسمه فيه كود الجزء — صوره وشيتاته
    _pn = norm(code)
    _pfiles = [x for x in repo_files() if _pn and _pn in norm(file_label(x["name"]))] if _pn else []
    if _pfiles:
        st.markdown('<div class="sec">ملفات المنتج (%d)</div>' % len(_pfiles), unsafe_allow_html=True)
        st.caption("دوس على اسم الشيت تشوف كل صوره. نفس الصورة بتتحفظ مرة واحدة حتى لو اتكررت في أكتر من شيت.")
        for _i, _f in enumerate(_pfiles):
            _ic = media_count(_f["path"], _f["size"], _f["mtime"])
            st.button("\U0001F4C4 %s — %d صورة" % (file_label(_f["name"]), _ic),
                      key="pf_%s_%d" % (code_key(code)[:10], _i), width="stretch",
                      on_click=lambda nm=_f["name"]: st.session_state.update(
                          {"rec": None, "f_open": nm, "f_sheet": None}))
            for _j, _m in enumerate(_file_meta(_f["path"], _f["size"], _f["mtime"])):
                _c = sheet_image_count(_f["path"], _f["size"], _f["mtime"], _m["name"])
                if not _c:
                    continue
                st.button("\u21b3 %s — %d صورة" % (_m["name"], _c),
                          key="pfs_%s_%d_%d" % (code_key(code)[:10], _i, _j), width="stretch",
                          on_click=lambda nm=_f["name"], sh=_m["name"]: st.session_state.update(
                              {"img_open": (nm, sh)}))
        _open = st.session_state.get("img_open")
        if _open:
            _f = next((x for x in _pfiles if x["name"] == _open[0]), None)
            if _f is not None:
                sheet_images_block(_f, _open[1])


def _tds_for(code):
    """صفحات الـPDF اللي فيها كود الخامة — دي مصادر TDS الرسمية لو موجودة."""
    ck = code_key(code)
    if not ck or len(ck) < 4:
        return []
    d = _pdf_data() or {}
    pages = d.get("pages") or []

    def _scan():
        out = []
        for pg in pages:
            t = str(pg.get("text") or "")
            if ck in code_key(t):
                out.append(pg)
            if len(out) >= 4:
                break
        return out
    return _memo_get("tds_pages_%s" % ck, _pdf_sig(), _scan)


TDS_AI_KEY = "tds_ai"
TDS_AI_PROMPT = (
    "انت مهندس بلاستيك في مصنع حقن. عايز بيانات التجفيف الفنية (TDS) للخامة دي.\n"
    "رجّع JSON بس، من غير أي كلام قبله أو بعده، بالمفاتيح دي بالظبط:\n"
    '{"polymer":"اسم البوليمر","dry_temp_c":رقم_أو_null,"dry_hours":رقم_أو_null,'
    '"notes":"جملة قصيرة بالعربي","confidence":"high أو medium أو low"}\n'
    "dry_temp_c = حرارة التجفيف بالسيلسيوس، dry_hours = عدد ساعات التجفيف.\n"
    "لو مش متأكد من رقم سيب null وحط confidence low. متخترعش أرقام.\n\n"
    "بيانات الخامة:\nالكود: %s\nالنوع: %s\nالوصف: %s\nالشركة: %s")


def _tds_ai_all(store=None):
    st_ = store or get_store()
    try:
        doc = safe_doc(st_.read() or {}) if st_.enabled() else {}
    except Exception:
        doc = {}
    out = {}
    for x in (doc.get(TDS_AI_KEY) or []):
        if not (isinstance(x, dict) and x.get("resin_code")):
            continue
        k = code_key(x.get("resin_code", ""))
        cur = out.get(k)
        # عند التكرار: المعتمد الأول، ولو مفيش معتمد الأجدد
        if cur is None or _rec_approved(x) or (not _rec_approved(cur)
                                               and _rec_newest(x) >= _rec_newest(cur)):
            out[k] = x
    return out


def _tds_ai_get(code, store=None):
    try:
        return _tds_ai_all(store).get(code_key(code))
    except Exception:
        return None


def _tds_ai_save(store, rec):
    """يحفظ نتيجة الـAI للخامة (مسودة) في مخزن التطبيق."""
    def _m(doc):
        rows = [x for x in (doc.get(TDS_AI_KEY) or []) if isinstance(x, dict)]
        rows = [x for x in rows if code_key(x.get("resin_code", "")) != code_key(rec.get("resin_code", ""))]
        rows.append(rec)
        doc[TDS_AI_KEY] = rows
        return doc
    return store.save(_m)


def _tds_ai_approve(store, code, by):
    """يحوّل مسودة الـAI لمعتمدة باسم المعتمد وتاريخه."""
    def _m(doc):
        rows = [x for x in (doc.get(TDS_AI_KEY) or []) if isinstance(x, dict)]
        for x in rows:
            if code_key(x.get("resin_code", "")) == code_key(code):
                x["status"] = "approved"
                x["approved_by"] = by
                x["approved_at"] = datetime.now().strftime("%d/%m/%Y %H:%M")
        doc[TDS_AI_KEY] = rows
        return doc
    return store.save(_m)


def _tds_ai_json(text):
    """يطلع dict من رد الـAI. أي حاجة مش dict (list أو نص) بترجع None."""
    t = str(text or "").strip()
    t = re.sub(r"^```(?:json)?|```$", "", t, flags=re.M).strip()

    def _as_dict(x):
        return x if isinstance(x, dict) else None

    try:
        obj = json.loads(t)
        # الناتج اللي مش object (list أو نص أو رقم) مرفوض — مش بنحاول نلقط حاجة منه
        return (obj, "") if isinstance(obj, dict) else (None, "الرد مش JSON سليم — مفيش حاجة اتخزنت.")
    except Exception:
        pass
    # أول { في النص — من غير regex جشع
    _i = t.find("{")
    if _i >= 0:
        try:
            obj, _end = json.JSONDecoder().raw_decode(t[_i:])
            d = _as_dict(obj)
            if d is not None:
                return d, ""
        except Exception:
            pass
    return None, "الرد مش JSON سليم — مفيش حاجة اتخزنت."


def tds_ai_fetch(r):
    """يسأل الـAI عن بيانات TDS للخامة (نفس مسار النداء اللي بيخدم اسأل)."""
    prompt = TDS_AI_PROMPT % (txt(r.get("resin_code", "")), txt(r.get("resin_type", "")),
                              txt(r.get("resin_desc", "")), txt(r.get("supplier", "")))
    text, err, model, _prov, _det = _ai_answer(prompt, temperature=0.2, max_tokens=1200,
                                               timeout=AI_MODEL_TIMEOUT, json_mode=True,
                                               max_models=4, max_groq=2)
    if err:
        return None, err, model
    data, perr = _tds_ai_json(text)
    if data is None:
        return None, perr, model
    _poly = txt(data.get("polymer", "")).strip()
    _conf = norm(txt(data.get("confidence", ""))) or "low"
    if _conf not in ("high", "medium", "low"):
        _conf = "low"
    _dt, _dh = data.get("dry_temp_c"), data.get("dry_hours")

    def _num(v):
        try:
            if v in (None, "", "null"):
                return None
            f = float(str(v).replace(",", "."))
            return int(f) if f == int(f) else f
        except Exception:
            return None
    _dt, _dh = _num(_dt), _num(_dh)
    # قاعدة المصنع: حرارة 50-160° وساعات 3-8.
    # أقل من 50 = «NO» (الخامة مش محتاجة تجفيف) والحرارة والساعات الاتنين NO،
    # وأي قيمة برّه المدى (فوق 160 أو ساعات فوق 8 أو تحت 3) بتترفض (null) ومش بتتحفظ كرقم.
    try:
        if _dt is not None and float(_dt) < 50:
            _dt, _dh = "NO", "NO"
        else:
            if _dt is not None and not (50 <= float(_dt) <= 160):
                _dt = None
            if _dh is not None and not (3 <= float(_dh) <= 8):
                _dh = None
    except Exception:
        _dt, _dh = None, None
    if not _poly and _dt is None and _dh is None:
        return None, "الرد مفيهوش بيانات خامة معروفة — مفيش حاجة اتخزنت.", model
    return ({"polymer": _poly, "dry_temp_c": _dt, "dry_hours": _dh,
             "notes": txt(data.get("notes", "")).strip()[:300], "confidence": _conf},
            "", model)


def _resin_sheet_dry(r):
    """قيم التجفيف الجاية من الشيت (أو من سطر الخامة المسجل) — (ساعات, حرارة)."""
    _dh, _dt = txt(r.get("dry_hours", "")), txt(r.get("dry_temp", ""))
    if not (_dh or _dt):
        try:
            _st = get_store()
            _doc = safe_doc(_st.read() or {}) if _st.enabled() else {}
            _ck = code_key(r.get("resin_code", ""))
            for _m in (_doc.get("materials") or []):
                if code_key(_m.get("resin_code", "")) == _ck:
                    _dh = txt(_m.get("dry_hours", "")) or _dh
                    _dt = txt(_m.get("dry_temp", "")) or _dt
                    break
        except Exception:
            pass
    return _dh, _dt


TDS_MIGRATIONS_KEY = "migrations"


def _tds_migrate(store):
    """هجرة لمرة واحدة: مسودة 0103-012645 من الشيت اتشالت، ومعتمد الـAI (80°/3 ساعات) بقى الرسمي."""
    try:
        if not store.enabled():
            return False, ""
        _doc = safe_doc(store.read() or {})
        _mig = dict(_doc.get(TDS_MIGRATIONS_KEY) or {})
        if _mig.get("tds_0103_012645"):
            return False, ""
        _rows = [x for x in (_doc.get(TDS_AI_KEY) or []) if isinstance(x, dict)]
        _hit = next((x for x in _rows
                     if code_key(x.get("resin_code", "")) == code_key("0103-012645")), None)
        if not _hit or str(_hit.get("status", "")) == "approved":
            _mig["tds_0103_012645"] = "تم"
            return False, ""

        def _m(doc):
            rows = [x for x in (doc.get(TDS_AI_KEY) or []) if isinstance(x, dict)]
            for x in rows:
                if code_key(x.get("resin_code", "")) == code_key("0103-012645"):
                    x["status"] = "approved"
                    x["approved_by"] = "محمد"
                    x["approved_at"] = datetime.now().strftime("%d/%m/%Y %H:%M")
                    x["superseded_sheet"] = True
                    x["migrated"] = "استبدال مسودة الشيت (70°/2 ساعة) بالمعتمد من الـAI"
            doc[TDS_AI_KEY] = rows
            _m2 = dict(doc.get(TDS_MIGRATIONS_KEY) or {})
            _m2["tds_0103_012645"] = "تم"
            doc[TDS_MIGRATIONS_KEY] = _m2
            doc["notices"] = _notice_add(doc, "tds_0103_012645",
                                         "TDS الخامة 0103-012645 بقى معتمد من الـAI (80° / 3 ساعات) باسم محمد، "
                                         "ومسودة الشيت القديمة اتشالت.")
            return doc
        ok, err, _p = store.save(_m)
        return (True, "") if ok else (False, err)
    except Exception as e:
        return False, str(e)


def _material_fix_migrate(store):
    """هجرة لمرة واحدة: 0103-013095 ساعات التجفيف بقت 3 (كانت 1 في شيت الخامات).
    التصحيح نفسه ثابت في الكود، والعلامة دي بتتكتب مرة واحدة عشان تتنفذ مرة واحدة بس."""
    try:
        if not store.enabled():
            return False, ""
        _doc = safe_doc(store.read() or {})
        _mig = dict(_doc.get(TDS_MIGRATIONS_KEY) or {})
        if _mig.get("mat_0103_013095_dry3"):
            return False, ""
        _k = _fix_key("0103-013095")
        _hit = [x for x in (_doc.get("materials") or [])
                if isinstance(x, dict) and _fix_key(x.get("resin_code", "")) == _k]
        if not _hit:
            return False, ""

        def _m(doc):
            _mats = [dict(x) for x in (doc.get("materials") or []) if isinstance(x, dict)]
            for x in _mats:
                if _fix_key(x.get("resin_code", "")) == _k:
                    x["dry_hours"] = "3"
                    x["_fixed"] = MATERIAL_FIX_NOTE
            doc["materials"] = _mats
            _m2 = dict(doc.get(TDS_MIGRATIONS_KEY) or {})
            _m2["mat_0103_013095_dry3"] = "تم"
            doc[TDS_MIGRATIONS_KEY] = _m2
            doc["notices"] = _notice_add(doc, "mat_0103_013095_dry3",
                                         "خامة 0103-013095: ساعات التجفيف بقت 3 ساعات (الشيت كان مكتوب فيه 1) — "
                                         "الحرارة 70° زي ما هي.")
            return doc
        ok, err, _p = store.save(_m)
        return (True, "") if ok else (False, err)
    except Exception as e:
        return False, str(e)


def _notice_add(doc, nid, text):
    """رسالة تصحيح لمرة واحدة — بتتحفظ في المخزن عشان ما تضيعش لو أول تحميل طلع صفحة فاضية."""
    rows = [x for x in (doc.get("notices") or []) if isinstance(x, dict)]
    if any(x.get("id") == nid for x in rows):
        return rows
    rows.append({"id": nid, "text": text, "at": datetime.now().strftime("%d/%m/%Y %H:%M")})
    return rows


def _notices_pending(store):
    """الرسائل اللي لسه محمد ما شفهاش."""
    try:
        if not store.enabled():
            return []
        doc = safe_doc(store.read() or {})
        seen = set(doc.get("notices_seen") or [])
        return [x for x in (doc.get("notices") or [])
                if isinstance(x, dict) and x.get("id") and x.get("id") not in seen]
    except Exception:
        return []


def _notices_seed(store):
    """يضمن إن رسائل التصحيحات اللي حصلت موجودة — حتى لو أول تحميل ضاع."""
    try:
        if not store.enabled():
            return
        doc = safe_doc(store.read() or {})
        mig = dict(doc.get(TDS_MIGRATIONS_KEY) or {})
        seen = set(doc.get("notices_seen") or [])
        want = []
        if mig.get("mat_0103_013095_dry3") and "mat_0103_013095_dry3" not in seen:
            want.append(("mat_0103_013095_dry3",
                         "خامة 0103-013095: ساعات التجفيف بقت 3 ساعات (الشيت كان مكتوب فيه 1) — الحرارة 70° زي ما هي."))
        if mig.get("tds_0103_012645") and "tds_0103_012645" not in seen:
            want.append(("tds_0103_012645",
                         "TDS الخامة 0103-012645 بقى معتمد من الـAI (80° / 3 ساعات) باسم محمد، ومسودة الشيت القديمة اتشالت."))
        if not want:
            return

        def _m(doc2):
            for nid, text in want:
                doc2["notices"] = _notice_add(doc2, nid, text)
            return doc2
        store.save(_m)
    except Exception:
        pass


def _notices_done(store):
    """«شفتها»: بتعلّم الرسائل كمقروءة (ما ترجعش تاني) وبتفضي القايمة."""
    try:
        if not store.enabled():
            return
        def _m(doc):
            seen = list(doc.get("notices_seen") or [])
            for x in (doc.get("notices") or []):
                if isinstance(x, dict) and x.get("id") and x.get("id") not in seen:
                    seen.append(x.get("id"))
            doc["notices_seen"] = seen
            doc["notices"] = []
            return doc
        store.save(_m)
    except Exception:
        pass


def _tds_block(r):
    """TDS الخامة: المصدر الرسمي من ملفات الريبو، والمسودة متعلّمة إنها مسودة."""
    code = txt(r.get("resin_code", ""))
    st.markdown('<div class="sec">TDS — ورقة بيانات الخامة</div>', unsafe_allow_html=True)
    try:
        pages = _tds_for(code)
    except Exception:
        pages = []
    if pages:
        st.markdown('<div class="mcard"><div class="crsname">مصدر رسمي: TDS من ملفات الريبو</div>'
                    '<div class="lsub">الكود %s لقيناه في %d صفحة. الأرقام الرسمية هي اللي في الصفحات دي — '
                    'أي رقم تاني في الشاشة دي مسودة.</div></div>' % (esc(code), len(pages)),
                    unsafe_allow_html=True)
        for pg in pages:
            _lines = [_pdf_fix_line(x) for x in str(pg.get("text") or "").split("\n") if x.strip()]
            _hit = [x for x in _lines if code_key(code) in code_key(x)] or _lines[:4]
            st.markdown('<div class="crsgrp">%s — صفحة %s</div>%s'
                        % (esc(pg.get("file", "")), esc(str(pg.get("page", ""))), _crs_ul(_hit[:5])),
                        unsafe_allow_html=True)
    else:
        st.markdown('<div class="info">مفيش ملف TDS رسمي للكود <b>%s</b> في ملفات الريبو لسه. '
                    'لو رفعت PDF الـTDS هيتقرأ منه ويظهر هنا كمصدر.</div>' % esc(code),
                    unsafe_allow_html=True)
    _ai0 = _tds_ai_get(code)
    _ai0_ok = bool(_ai0) and str((_ai0 or {}).get("status", "")) == "approved"
    _dh, _dt = _resin_sheet_dry(r)
    if _ai0_ok:
        st.markdown('<div class="info">قيم التجفيف الرسمية للخامة دي هي المعتمدة تحت — مسودة الشيت القديمة '
                    'اتشالت.</div>', unsafe_allow_html=True)
    elif _dh or _dt:
        _dv = "" if norm(_dt) == "no" else _dt
        _hv = "" if norm(_dh) == "no" else _dh
        _v = " · ".join([x for x in [("حرارة %s°" % _dv) if _dv else "",
                                     ("%s ساعة" % _hv) if _hv else "",
                                     "مسجلة «لا تجفيف»" if (norm(_dt) == "no" or norm(_dh) == "no") else ""]
                         if x])
        st.markdown('<div class="warnbox"><b>مسودة — مش رقم رسمي.</b> قيم التجفيف (%s) جاية من الشيت '
                    'ومش متأكدة من TDS الشركة. مش بتتحفظ كرقم رسمي ومش بتغذي حساب المجفف — '
                    'لازم تتأكد من الـTDS قبل ما تعتمدها.</div>' % esc(_v), unsafe_allow_html=True)
    else:
        st.markdown('<div class="info">مفيش قيم تجفيف مسجلة للخامة دي — تتاخد من الـTDS الرسمي.</div>',
                    unsafe_allow_html=True)

    # ---------------- TDS من الـAI ----------------
    _kk = re.sub(r"[^0-9A-Za-z_]", "_", code_key(code) or "resin")
    _ai = _tds_ai_get(code)
    st.markdown('<div class="sec">TDS من الـAI</div>', unsafe_allow_html=True)
    if _ai:
        _appr = str(_ai.get("status", "")) == "approved"
        _vals = []
        _dtv, _dhv = _ai.get("dry_temp_c"), _ai.get("dry_hours")
        if str(_dtv).strip().upper() == "NO" or str(_dhv).strip().upper() == "NO":
            _vals.append("NO — الخامة مش محتاجة تجفيف")
        else:
            if _dtv is not None:
                _vals.append("حرارة %s°" % _dtv)
            if _dhv is not None:
                _vals.append("%s ساعة" % _dhv)
        st.markdown('<div class="mcard"><div class="mhead"><div>'
                    '<div class="crsname">%s</div><div class="lsub">%s</div></div>'
                    '<span class="chip %s">%s</span></div>%s%s</div>'
                    % ("بيانات من الـAI" if not _appr else "TDS معتمد (من الـAI)",
                       esc(" · ".join(_vals) or "مفيش أرقام"),
                       "ok" if _appr else "warn", "معتمدة" if _appr else "مسودة",
                       ('<div class="lsub">%s</div>' % esc(_ai.get("notes"))) if _ai.get("notes") else "",
                       '<div class="extfoot">%s · %s · ثقة %s%s%s</div>'
                       % (esc(_ai.get("polymer", "") or "—"), esc(_ai.get("model", "") or "—"),
                          esc(_ai.get("confidence", "") or "—"),
                          (" · اعتماد: %s %s" % (esc(_ai.get("approved_by", "")),
                                                  esc(_ai.get("approved_at", "")))) if _appr else "",
                          " · بدل مسودة الشيت القديمة" if _ai.get("superseded_sheet") else "")),
                    unsafe_allow_html=True)
        if not _appr:
            st.markdown('<div class="warnbox">دي مسودة من الـAI — مش رقم رسمي، ومش بتغذي حساب المجفف. '
                        'اعتمدها بعد ما تراجعها.</div>', unsafe_allow_html=True)
            if not approve_code_set():
                st.caption("كود الاعتماد مش متظبط عند المسؤول (APPROVE_CODE).")
            else:
                with st.form("tdsap_" + _kk, clear_on_submit=True):
                    st.caption("الاعتماد بيتسجل باسم %s — الكود بيتكتب كل مرة ومش بيتحفظ." % APPROVER_NAME)
                    _cd = approval_code_input("tdsap_c_" + _kk)
                    _okgo = st.form_submit_button("اعتمد بيانات الـTDS", width="stretch", type="primary")
                if _okgo:
                    if not approval_code_ok(_cd):
                        code_fail("tdsap_c_" + _kk, "كود الاعتماد مش صح — مفيش حاجة اتغيرت.")
                    else:
                        ok, err, _p = _tds_ai_approve(get_store(), code, APPROVER_NAME)
                        if ok:
                            st.session_state["rs_msg"] = "بيانات TDS للخامة %s بقت معتمدة." % code
                            st.rerun()
                        else:
                            st.error("الاعتماد مش اتحفظ: %s" % err)
    else:
        st.caption("مفيش بيانات من الـAI للخامة دي لسه. الزرار بيبعت الكود والنوع والوصف والشركة بس.")
    if st.button("جيب TDS من الـAI", key="tdsai_" + _kk, width="stretch"):
        try:
            with st.spinner("بيسأل الـAI…"):
                _data, _err, _model = tds_ai_fetch(r)
        except Exception:
            _data, _err, _model = None, "حصل خطأ غير متوقع في الرد — مفيش حاجة اتخزنت.", ""
        if _err:
            st.error(_err)
        else:
            _rec = dict(_data)
            _rec.update({"resin_code": txt(r.get("resin_code", "")),
                         "resin_type": txt(r.get("resin_type", "")),
                         "model": _model,
                         "at": datetime.now().strftime("%d/%m/%Y %H:%M"),
                         "status": "draft"})
            # لو الخامة عندها مسودة قديمة من الشيت: الجديدة بتحل مكانها معتمدة باسم محمد
            _sdh, _sdt = _resin_sheet_dry(r)
            _prev = _tds_ai_get(code)
            if (_sdh or _sdt) and not (_prev and str(_prev.get("status", "")) == "approved"):
                _rec.update({"status": "approved", "approved_by": "محمد",
                             "approved_at": datetime.now().strftime("%d/%m/%Y %H:%M"),
                             "superseded_sheet": True})
            _ok, _e2, _p2 = _tds_ai_save(get_store(), _rec)
            if _ok:
                st.session_state["rs_msg"] = (
                    "بيانات TDS من الـAI اتحفظت معتمدة للخامة %s — والمسودة القديمة من الشيت اتشالت."
                    % code) if _rec.get("status") == "approved" else (
                    "بيانات TDS من الـAI اتخزنت كمسودة للخامة %s." % code)
                st.rerun()
            else:
                st.error("الحفظ مش ناجح: %s" % _e2)


def render_resin(data, links, r):
    code = r.get("resin_code", "")
    ro_banner()
    _hc1, _hc2 = st.columns([5, 1])
    with _hc1:
        st.markdown('<div class="rec-title">خامة %s</div>' % esc(code), unsafe_allow_html=True)
    with _hc2:
        act_menu("resin", resin_key(r), r, "الخامة %s" % code, "pg")
    act_panel("resin", resin_key(r), r, "pg")
    st.markdown('<div style="font-size:1rem;color:var(--t2);margin-bottom:6px">%s · خلطة %s</div>'
                % (esc(r.get("resin_type", "")), esc(r.get("mix_code", ""))), unsafe_allow_html=True)

    st.markdown('<div class="sec">بيانات الخامة</div>', unsafe_allow_html=True)
    _extra = []
    if txt(r.get("resin_desc")):
        _extra.append(("وصف الخامة", r.get("resin_desc")))
    if txt(r.get("supplier")):
        _extra.append(("المصنع / الشركة", r.get("supplier")))
    if _extra:
        kv_table(_extra)
    kv_table(r.get("_pairs", []))
    _tds_block(r)

    st.markdown('<div class="sec">الخلطة</div>', unsafe_allow_html=True)
    nav_button("%s" % r.get("mix_code", ""), "mix", r.get("mix_code", ""),
               "rm_%s_%s" % (code_key(code)[:8], r.get("mix_code", "")))

    same = links["resins_by_code"].get(code_key(code), [])
    if len(same) > 1:
        st.markdown('<div class="info">الكود ده متكرر في %d سطر في شيت الخامات، وكل سطر ليه كود خلطة مختلف. '
                    'انت شايف سطر <b>%s</b>.</div>' % (len(same), esc(r.get("mix_code", ""))), unsafe_allow_html=True)

    parts = links["parts_by_resin"].get(code_key(code), [])
    st.markdown('<div class="sec">أجزاء بتستخدم الخامة دي (%d)</div>' % len(parts), unsafe_allow_html=True)
    if not parts:
        st.markdown('<div class="info">مفيش أجزاء مربوطة بالكود ده في شيت Main Data.</div>', unsafe_allow_html=True)
    for i, p in enumerate(parts[:25]):
        nav_button("%s — %s" % (p.get("part_code", ""), p.get("part_name", "")), "part",
                   p.get("part_code", "") + "|" + str(p.get("_row")),
                   "rp_%s_%s_%d" % (str(p.get("_row")), code_key(code)[:8], i))
    if len(parts) > 25:
        st.caption("وفي %d جزء كمان." % (len(parts) - 25))


def render_mix(data, links, x):
    ro_banner()
    _hc1, _hc2 = st.columns([5, 1])
    with _hc1:
        st.markdown('<div class="rec-title">خلطة %s</div>' % esc(x.get("mix_code", "")), unsafe_allow_html=True)
    with _hc2:
        act_menu("mix", x.get("mix_code", ""), x, "الخلطة %s" % x.get("mix_code", ""), "pg")
    act_panel("mix", x.get("mix_code", ""), x, "pg")
    st.markdown('<div class="sec">بيانات الخلطة</div>', unsafe_allow_html=True)
    kv_table(x.get("_pairs", []))

    st.markdown('<div class="sec">الخامة</div>', unsafe_allow_html=True)
    rows = links["resins_by_code"].get(code_key(x.get("resin_code", "")), [])
    match = [r for r in rows if r.get("mix_code") == x.get("mix_code")]
    if match:
        r = match[0]
        nav_button("%s" % r.get("resin_code", ""), "resin", resin_key(r),
                   "mr_%s_%s" % (str(x.get("mix_code", "")), code_key(r.get("resin_code", ""))[:8]))
        parts = links["parts_by_resin"].get(code_key(x.get("resin_code", "")), [])
        st.markdown('<div class="sec">أجزاء بتستخدم الخلطة دي (%d)</div>' % len(parts), unsafe_allow_html=True)
        for i, p in enumerate(parts[:25]):
            nav_button("%s — %s" % (p.get("part_code", ""), p.get("part_name", "")), "part",
                       p.get("part_code", "") + "|" + str(p.get("_row")),
                       "mp_%s_%s_%d" % (str(p.get("_row")), str(x.get("mix_code", "")), i))


def render_sop(data, s):
    ro_banner()
    _hc1, _hc2 = st.columns([5, 1])
    with _hc1:
        st.markdown('<div class="rec-title">%s</div>' % esc(s["sheet"]), unsafe_allow_html=True)
    with _hc2:
        act_menu("sop", s["sheet"], s, "الـSOP %s" % s["sheet"], "pg")
    act_panel("sop", s["sheet"], s, "pg")
    if s.get("title"):
        st.markdown('<div style="font-size:1.05rem;color:var(--t2);margin-bottom:8px">%s</div>' % esc(s["title"]), unsafe_allow_html=True)

    if s.get("machines"):
        chips = "".join('<span class="chip">%s</span>' % esc(m) for m in s["machines"])
        st.markdown('<div class="sec">ينطبق على</div>' + chips, unsafe_allow_html=True)
    else:
        st.markdown('<div class="sec">ينطبق على</div><div class="info">غير مسجل — الشيت مش بيحدد ماكينة أو اسطمبة معينة. '
                    'ده مش معناه إنه ينطبق على الكل.</div>', unsafe_allow_html=True)

    flagged = [x for x in s["steps"] if x.get("review_note")]
    if flagged:
        notes = "".join("<div>• خطوة %s: %s</div>" % (esc(x.get("seq") or x["row"]), esc(x["review_note"])) for x in flagged)
        st.markdown('<div class="warnbox"> <b>خطوات محتاجة تأكيد</b> (قيم اتعدلت باجتهاد ومحتاجة موافقة المصنع):%s</div>' % notes,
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
            body += '<div class="nt"> %s</div>' % esc(x["review_note"])
        body += "</div>"
        st.markdown(body, unsafe_allow_html=True)
        for img in (x.get("images") or []):
            p = os.path.join(ASSETS, img)
            if os.path.exists(p):
                st.image(p, width="stretch")


# ------------------------------------------------------------------ إعدادات التشغيل
def status_chip(status):
    sn = norm(status)
    if not status:
        return '<span class="chip warn">تجريبي</span>'
    if sn == STATUS_OK:
        return '<span class="chip ok">%s</span>' % esc(status)
    if sn in ("تجريبي", "تجريبى", "trial", "draft"):
        return '<span class="chip warn">%s</span>' % esc(status)
    if sn == STATUS_RECHECK_N:
        return '<span class="chip bad">%s</span>' % esc(status)
    if sn in ("ملغي", "ملغى", "cancelled", "canceled", "inactive"):
        return '<span class="chip bad">%s</span>' % esc(status)
    return '<span class="chip">%s</span>' % esc(status)


def machine_record(links, machine_id):
    if not machine_id:
        return None
    m = links["machines"].get(machine_id)
    if m:
        return m
    ck = code_key(machine_id)
    return next((x for x in links["machines"].values() if code_key(x.get("machine_no", "")) == ck), None)


def machine_text(links, machine_id):
    if not machine_id:
        return ""
    m = machine_record(links, machine_id)
    if m:
        return " · ".join(x for x in [m.get("machine_no", ""), m.get("model", "")] if x)
    return machine_id


def _num(v):
    try:
        return float(_en_digits(v).replace(",", ".").strip())
    except (TypeError, ValueError):
        return None


def _s(v):
    """نص من أي خانة — أرقام number_input بترجع int/float مش نص."""
    if v is None:
        return ""
    if isinstance(v, float):
        return ("%g" % v).strip()
    return _en_digits(v).strip()


def out_of_range(p):
    """True لو القيمة برا min/max (لازم الاتنين يكونوا مسجلين والقيمة رقم)."""
    v, lo, hi = _num(p.get("value")), _num(p.get("min")), _num(p.get("max"))
    if v is None or lo is None or hi is None:
        return False
    return v < lo or v > hi


def _cell(p):
    val, unit = p.get("value", ""), p.get("unit", "")
    if val:
        txt_ = esc(val) + (' <span class="u">%s</span>' % esc(unit) if unit else "")
    else:
        txt_ = '<span class="unrec">غير مسجل</span>'
    bad = out_of_range(p)
    rng = ""
    if p.get("min") or p.get("max"):
        rng = '<div class="cat" dir="ltr">%s – %s</div>' % (esc(p.get("min") or "؟"), esc(p.get("max") or "؟"))
    cls = "num bad" if bad else "num"
    flag = ' <span class="flag"> خارج السماحية</span>' if bad else ""
    return '<td class="%s">%s%s%s</td>' % (cls, txt_, flag, rng)


def _stage_key(x):
    n = _num(x)
    return (0, n, "") if n is not None else (1, 0, str(x))


def group_table(params, stage_word):
    """صف لكل بارامتر، وعمود لكل مرحلة موجودة فعلاً (من غير خانات فاضية)."""
    names, seen = [], set()
    for p in params:
        k = norm(p.get("param_name", ""))
        if k not in seen:
            seen.add(k)
            names.append((k, p.get("param_name", "")))
    stages = sorted({p.get("stage", "") for p in params}, key=_stage_key)
    if any(s_ in STAGE_AR for s_ in stages):
        stages = [s_ for s_ in stages if s_ in STAGE_AR] + [s_ for s_ in stages if s_ not in STAGE_AR]
    stages = list(reversed(stages))
    cell = {(norm(p.get("param_name", "")), p.get("stage", "")): p for p in params}
    if stages == [""]:
        head = "<tr><th>البارامتر</th><th>القيمة</th></tr>"
    else:
        head = "<tr><th>البارامتر</th>%s</tr>" % "".join(
            "<th>%s</th>" % (esc(STAGE_AR.get(g, "%s %s" % (stage_word, g))) if g else "عام") for g in stages)
    body = []
    for k, label in names:
        tds = []
        for g in stages:
            p = cell.get((k, g))
            tds.append(_cell(p) if p else '<td class="num"><span class="unrec">—</span></td>')
        body.append("<tr><td>%s</td>%s</tr>" % (esc(label), "".join(tds)))
    st.markdown('<div class="pt-wrap"><table class="pt"><thead>%s</thead><tbody>%s</tbody></table></div>'
                % (head, "".join(body)), unsafe_allow_html=True)


def params_table(params):
    """البارامترات متقسمة بالمجموعة، وجواها بالمرحلة. المجموعات المعروفة الأول بترتيب الفورم."""
    if not params:
        return
    order = [g for g, _ in GROUP_ORDER]
    label = dict(GROUP_ORDER)
    buckets = {}
    for p in params:
        buckets.setdefault(norm(p.get("group", "")).replace(" ", "_"), []).append(p)
    keys = [g for g in order if g in buckets] + [g for g in buckets if g not in order]
    bad_total = sum(1 for p in params if out_of_range(p))
    if bad_total:
        st.markdown('<div class="warnbox"> %d قيمة خارج السماحية (مظللة بالأحمر)</div>' % bad_total,
                    unsafe_allow_html=True)
    for g in keys:
        title = label.get(g) or (g.replace("_", " ") if g else "بارامترات")
        rows = buckets[g]
        n_bad = sum(1 for p in rows if out_of_range(p))
        st.markdown('<div class="sub">%s%s</div>' % (esc(title), (" ·  %d" % n_bad) if n_bad else ""),
                    unsafe_allow_html=True)
        group_table(rows, "منطقة" if g == "heaters" else "مرحلة")


def checklist_section(state, setup_id):
    items = [c for c in state.get("checklist", []) if not c.get("setup_id") or norm(c["setup_id"]) == norm(setup_id)]
    if not state.get("checklist_sheet"):
        return
    st.markdown('<div class="sec">قائمة الفحص قبل التشغيل (%d)</div>' % len(items), unsafe_allow_html=True)
    if not items:
        st.markdown('<div class="info">شيت قائمة الفحص موجود بس فاضي.</div>', unsafe_allow_html=True)
        return
    rows = []
    for c in items:
        ar = esc(c["ar"]) if c["ar"] else '<span class="unrec">غير مسجل</span>'
        en = ('<div class="cat" dir="ltr" style="text-align:left">%s</div>' % esc(c["en"])) if c["en"] else ""
        rows.append("<tr><td class='num'>%s</td><td>%s%s</td></tr>" % (esc(c["no"]), ar, en))
    with st.expander("افتح القائمة"):
        st.markdown('<table class="pt"><tbody>%s</tbody></table>' % "".join(rows), unsafe_allow_html=True)


def parts_for_setup(data, s):
    pid, mold = code_key(s.get("product_id", "")), code_key(s.get("mold_id", ""))
    out = []
    for p in data["parts"]:
        if (pid and code_key(p.get("part_code", "")) == pid) or (mold and code_key(p.get("mold_code", "")) == mold):
            out.append(p)
    return out


def render_steps(steps, key):
    for i, x in enumerate(steps, 1):
        top = ['<span class="step-no">%s</span>' % esc(x.get("seq") or i)]
        if x.get("time"):
            top.append('<span class="step-time">%s</span>' % esc(x["time"]))
        st.markdown('<div class="step"><div class="top">%s</div><div class="tx">%s</div></div>'
                    % ("".join(top), esc(x.get("text", "")) or '<span class="unrec">بدون نص</span>'), unsafe_allow_html=True)
        for img in (x.get("images") or []):
            p = os.path.join(ASSETS, img)
            if os.path.exists(p):
                st.image(p, width="stretch")


def run_sop_saved(s):
    """SOP للتشغيل اللي اتكتب في الفورم: ملاحظات وصور، بترجع زي ما اتحفظت."""
    notes = {int(x.get("n") or 0): x.get("note", "") for x in (s.get("run_sop") or [])}
    imgs = {im.get("slot"): im for im in (s.get("images") or [])
            if str(im.get("slot", "")).startswith("run_")}
    rows = [(i, notes.get(i, ""), imgs.get("run_%d" % i)) for i in range(1, 11)]
    rows = [r for r in rows if r[1] or r[2]]
    if not rows:
        return
    st.markdown('<div class="sec">SOP للتشغيل (%d)</div>' % len(rows), unsafe_allow_html=True)
    _st = get_store()
    for i, note, im in rows:
        st.markdown('<div class="step"><div class="top"><span class="step-no">%d</span></div>'
                    '<div class="tx">%s</div></div>'
                    % (i, esc(note) or '<span class="unrec">بدون نص</span>'), unsafe_allow_html=True)
        if im:
            raw = _st.get_image(im.get("path", ""))
            if raw:
                try:
                    st.image(raw, width="stretch")
                except Exception:
                    st.caption("الصورة مش مقروءة (%s)" % im.get("path", ""))
            else:
                st.caption("الصورة مش متاحة دلوقتي (%s)" % im.get("path", ""))


def bundle_sections(s):
    for sop in (s.get("sops") or []):
        if not isinstance(sop, dict):
            continue
        n = sum(len(t.get("steps") or []) for t in (sop.get("tables") or []) if isinstance(t, dict))
        # شيت التشغيل فيه جدولين: خطوات التشغيل نفسها، وخطوات تخزين المنتج جنبها.
        # العنوان بيعد خطوات التشغيل، وكل جدول بيوري عدده فوقه.
        if sop.get("key") == "run" and len(sop["tables"]) > 1:
            n = len(sop["tables"][0]["steps"])
        with st.expander("%s (%d خطوة)" % (sop["title"], n)):
            if sop.get("key") == "run":
                # مكان قائمة الفحص العامة قبل التشغيل — محمد هيبعتها لكل المنتجات.
                st.markdown('<div class="info"><b>قائمة الفحص العامة قبل التشغيل (CHECK LIST)</b><br>'
                            'مكانها هنا في أول خطوات التشغيل لكل المنتجات — لسه مفيهاش داتا.</div>',
                            unsafe_allow_html=True)
            for t in sop["tables"]:
                if len(sop["tables"]) > 1 or t["title"] != sop["title"]:
                    _nimg = sum(len(x.get("images") or []) for x in t["steps"])
                    st.markdown('<div class="sub">%s (%d خطوة%s)</div>'
                                % (esc(t["title"]), len(t["steps"]),
                                   (" · %d صورة" % _nimg) if _nimg else ""), unsafe_allow_html=True)
                render_steps(t["steps"], sop["key"])
                if t["notes"]:
                    st.markdown('<div class="info"><b>ملاحظات الشيت:</b>%s</div>'
                                % "".join("<div>• %s</div>" % esc(x) for x in t["notes"]), unsafe_allow_html=True)
            for img in sop.get("extra_images", []):
                p = os.path.join(ASSETS, img)
                if os.path.exists(p):
                    st.image(p, width="stretch")
    if s.get("report"):
        rows = "".join("<tr><td>%s</td><td>%s</td><td>%s</td></tr>" % (esc(r["point"]), esc(r["status"]), esc(r["remark"]))
                       for r in s["report"])
        with st.expander("تقرير الاسطمبة (%d سطر)" % len(s["report"])):
            st.markdown('<table class="pt"><thead><tr><th>البند</th><th>الحالة</th><th>ملاحظات</th></tr></thead>'
                        '<tbody>%s</tbody></table>' % rows, unsafe_allow_html=True)


def open__log(sid):
    st.session_state["print_id"] = sid
    go_page("print")


def make_pdf(rec, sid):
    data, err = build_setup_pdf(rec)
    if data:
        st.session_state["pdf_ready_" + sid] = data
        st.session_state.pop("pdf_err_" + sid, None)
    else:
        st.session_state["pdf_err_" + sid] = err


EDIT_LOCKED_GROUPS = ("heaters", "acceptance")


def sheet_menu(s, sid, where=""):
    """زرار «⋯» على كل إعداد: تعديل / إضافة، اعتماد، مسح."""
    with st.popover("⋯", help="اعتماد · مسح · تعديل البارامتر"):
        st.caption("إعداد %s" % sid)
        if st.button("تعديل", key="smenu_edit_%s_%s" % (where, sid), width="stretch"):
            st.session_state["sheet_act"] = ["edit", sid]
            go("setup", sid)
            st.rerun()
        if st.button("اعتماد", key="smenu_appr_%s_%s" % (where, sid), width="stretch"):
            st.session_state["sheet_act"] = ["appr", sid]
            go("setup", sid)
            st.rerun()
        if st.button("مسح", key="smenu_del_%s_%s" % (where, sid), width="stretch"):
            st.session_state["sheet_act"] = ["del", sid]
            go("setup", sid)
            st.rerun()
        if st.button("فتح للقراءة فقط", key="smenu_ro_%s_%s" % (where, sid), width="stretch"):
            set_ro(True)
            st.session_state["sheet_act"] = None
            go("setup", sid)
            st.rerun()


def _move_slot(order, slot, step):
    """يحرّك صورة خطوة واحدة في الترتيب (من غير ما يلمس باقي الصور)."""
    order = list(order or [])
    if slot not in order:
        return order
    k = order.index(slot) + step
    if 0 <= k < len(order):
        i = order.index(slot)
        order[i], order[k] = order[k], order[i]
    return order


def sheet_edit_block(data, links, s, sid):
    """تعديل الإعداد بالكامل بعد كود التعديل: أي قيمة بارامتر، وأي صورة (مسح / تحريك / إضافة)."""
    st.markdown('<div class="sec">تعديل — %s</div>' % esc(sid), unsafe_allow_html=True)
    if not st.session_state.get("edit_ok_" + sid):
        if not edit_code_set():
            st.markdown('<div class="warnbox">كود التعديل مش متظبط في إعدادات التطبيق '
                        '(<span dir="ltr">EDIT_CODE</span> في Secrets). لحد ما يتضاف، التعديل مقفول '
                        'والإعداد زي ما هو.</div>', unsafe_allow_html=True)
            return
        st.caption("التعديل محتاج كود تعديل الإعداد. الكود مش بيتعرض ولا بيتسجل كنص.")
        _c = st.text_input("كود التعديل", type="password", key="ed_code_" + sid)
        if st.button("افتح التعديل", key="ed_open_" + sid, width="stretch"):
            if edit_code_ok(_c):
                st.session_state["edit_ok_" + sid] = True
                st.rerun()
            else:
                st.error("الكود مش صح — الإعداد زي ما هو.")
        return

    st.caption("كل حاجة مفتوحة هنا: أي قيمة، وأي صورة (مسح، تحريك، إضافة). الحفظ بيسجل القديم "
               "والجديد والسبب. لو الإعداد معتمد، أي تعديل بيرجّعه «%s»." % STATUS_RECHECK)

    # ------------------------------------------------ القيم
    params = [p for p in (s.get("params") or []) if isinstance(p, dict)]
    staged_key = "ed_list_" + sid
    if staged_key not in st.session_state:
        st.session_state[staged_key] = []
    if params:
        st.markdown('<div class="sec">القيم</div>', unsafe_allow_html=True)

        def _label(p):
            return "%s · %s · %s = %s" % (MOTION_AR.get(p.get("group", ""), p.get("group", "")),
                                          STAGE_AR.get(str(p.get("stage", "")), str(p.get("stage", ""))) or "-",
                                          PARAM_AR.get(p.get("param_name", ""), p.get("param_name", "")),
                                          p.get("value", ""))
        _labels = [_label(p) for p in params]
        pick = st.selectbox("البارامتر اللي هيتغير", _labels, key="ed_pick_" + sid)
        _p = params[_labels.index(pick)] if pick in _labels else params[0]
        newv = st.text_input("القيمة الجديدة (القديمة: %s)" % _p.get("value", ""), key="ed_new_" + sid)
        if st.button("أضف التغيير للقائمة", key="ed_add_" + sid, width="stretch"):
            if not (newv or "").strip():
                st.error("اكتب القيمة الجديدة الأول.")
            else:
                st.session_state[staged_key].append({
                    "group": _p.get("group", ""), "stage": str(_p.get("stage", "")),
                    "param_name": _p.get("param_name", ""), "old": _p.get("value", ""),
                    "new": (newv or "").strip()})
                st.rerun()
    else:
        st.markdown('<div class="info">الإعداد ده مفيهوش بارامترات مسجلة.</div>', unsafe_allow_html=True)

    _staged = st.session_state.get(staged_key) or []
    if _staged:
        st.markdown("**التغييرات اللي هتتحفظ (%d):**" % len(_staged))
        for c in _staged:
            st.markdown('- %s · %s · %s: <span dir="ltr">%s → %s</span>'
                        % (esc(MOTION_AR.get(c["group"], c["group"])), esc(c["stage"] or "-"),
                           esc(PARAM_AR.get(c["param_name"], c["param_name"])), esc(c["old"]), esc(c["new"])),
                        unsafe_allow_html=True)
        if st.button("امسح القايمة اللي فوق (قبل الحفظ)", key="ed_clear_" + sid):
            st.session_state[staged_key] = []
            st.rerun()

    # ------------------------------------------------ الصور
    order_key = "ed_img_order_" + sid
    del_key = "ed_img_del_" + sid
    _imgs_all = [x for x in (s.get("images") or []) if isinstance(x, dict)]
    _slots_now = [x.get("slot") for x in _imgs_all]
    if order_key not in st.session_state or sorted(st.session_state[order_key]) != sorted(_slots_now):
        st.session_state[order_key] = list(_slots_now)
        st.session_state[del_key] = []
    order = list(st.session_state.get(order_key) or [])
    deleted = list(st.session_state.get(del_key) or [])
    by_slot = {x.get("slot"): x for x in _imgs_all}
    live = [sl for sl in order if sl in by_slot and sl not in deleted]

    st.markdown('<div class="sec">الصور (%d)</div>' % len(live), unsafe_allow_html=True)
    if _imgs_all:
        st.caption("«مسح» بتشيل الصورة من الإعداد (ملف الصورة نفسه ما بيتمسحش من الريبو)، "
                   "و«تحريك» بتغيّر ترتيبها. اللي هيتشال بيتسجل في سجل التعديل.")
        _st = get_store()
        _labels = {sl: ("%s — %s" % (sl, by_slot[sl].get("label", ""))).strip(" —") for sl in live}
        if live:
            c_sel, c_up, c_dn = st.columns([2, 1, 1])
            with c_sel:
                _mv = st.selectbox("صورة تتحرك", list(_labels.values()), key="ed_movepick_" + sid)
            with c_up:
                if st.button("لفوق", key="ed_moveup_" + sid, width="stretch"):
                    _slot = [k for k, v in _labels.items() if v == _mv][0]
                    st.session_state[order_key] = _move_slot(order, _slot, -1)
                    st.rerun()
            with c_dn:
                if st.button("لتحت", key="ed_movedown_" + sid, width="stretch"):
                    _slot = [k for k, v in _labels.items() if v == _mv][0]
                    st.session_state[order_key] = _move_slot(order, _slot, 1)
                    st.rerun()
        for _k, _sl in enumerate(list(live)):
            _im = by_slot[_sl]
            _cap = " — ".join(x for x in [_im.get("label", ""), _im.get("comment", "")] if x) or str(_sl)
            _raw = _st.get_image(_im.get("path", ""))
            c_img, c_del = st.columns([4, 1])
            with c_img:
                if _raw:
                    try:
                        st.image(_raw, caption=_cap, width=200)
                    except Exception:
                        st.caption(_cap)
                else:
                    st.caption("%s (الصورة مش متاحة دلوقتي)" % _cap)
            with c_del:
                if st.button("مسح", key="ed_imgdel_%s_%s" % (sid, _sl), help="امسح الصورة من الإعداد"):
                    st.session_state[del_key] = list(dict.fromkeys(deleted + [_sl]))
                    st.rerun()
    if deleted:
        st.markdown('<div class="info">هيتشالوا من الإعداد: %s</div>' % esc("، ".join(deleted)), unsafe_allow_html=True)

    new_photos = st.file_uploader("أضف صور (تقدر تختار أكتر من صورة)", type=IMG_TYPES,
                                  accept_multiple_files=True, key="ed_newimgs_" + sid)

    # ------------------------------------------------ الحفظ
    reason = st.text_area("سبب التعديل *", key="ed_reason_" + sid, height=70)
    if st.button("احفظ التعديل", key="ed_save_" + sid, width="stretch"):
        _imgs_before = [x.get("slot") for x in _imgs_all]
        _moved = [sl for sl in order if sl in by_slot and sl not in deleted] != [sl for sl in _imgs_before if sl not in deleted]
        if not _staged and not deleted and not (new_photos or []) and not _moved:
            st.error("مفيش أي تغيير — عدّل قيمة أو صورة الأول.")
            return
        if not (reason or "").strip():
            st.error("اكتب سبب التعديل — التعديل بيتسجل بالسبب.")
            return
        store = get_store()
        if not store.enabled():
            st.error("الحفظ مش مفعّل (GH_TOKEN / GH_REPO).")
            return
        rec = dict(s)
        rec["params"] = [dict(p) for p in (s.get("params") or []) if isinstance(p, dict)]
        _changed = 0
        for c in _staged:
            for p in rec["params"]:
                if (p.get("group") == c.get("group") and str(p.get("stage", "")) == str(c.get("stage"))
                        and p.get("param_name") == c.get("param_name")):
                    if txt(p.get("value")) != txt(c.get("new")):
                        p["value"] = c.get("new", "")
                        _changed += 1
        _new_items = []
        for _k, _f in enumerate(new_photos or []):
            _new_items.append({"slot": "add_%d" % (_k + 1), "label": "صورة إضافية %d" % (_k + 1),
                               "comment": (reason or "")[:120], "data": _f.getvalue()})
        _saved_imgs, _imgerrs = ([], [])
        if _new_items:
            _new_items = free_slots(_imgs_all, _new_items)
            _saved_imgs, _imgerrs = save_entry_images(store, sid, _new_items)
        _kept = [dict(by_slot[sl]) for sl in order if sl in by_slot and sl not in deleted]
        rec["images"] = _kept + [dict(x) for x in _saved_imgs]
        _img_ops = []
        if deleted:
            _img_ops.append("مسح %d صورة (%s)" % (len(deleted), "، ".join(deleted[:4])))
        if _saved_imgs:
            _img_ops.append("إضافة %d صورة" % len(_saved_imgs))
        if _moved:
            _img_ops.append("تغيير ترتيب الصور")
        _edits = list(s.get("edits") or [])
        _edits.append({"at": datetime.now().strftime("%Y-%m-%d %H:%M"),
                       "reason": (reason or "").strip(),
                       "changes": [dict(c) for c in _staged],
                       "photo": (_saved_imgs[0].get("path") if _saved_imgs else ""),
                       "images": _img_ops})
        rec["edits"] = _edits
        _notes = list(rec.get("form_note") or [])
        _bits = []
        if _changed:
            _bits.append("%d قيمة" % _changed)
        if _img_ops:
            _bits.append("، ".join(_img_ops))
        _notes.append("تعديل %s: %s — %s" % (_edits[-1]["at"], " و ".join(_bits),
                                              (reason or "").strip()[:80]))
        rec["form_note"] = _notes
        _was_ok = s.get("status_norm") == STATUS_OK
        _override = STATUS_RECHECK if (_was_ok and (_changed or _img_ops)) else None
        ok, err, saved = store.update_setup(rec, status_override=_override, allow_image_changes=True)
        if ok:
            st.session_state[staged_key] = []
            st.session_state[order_key] = [x.get("slot") for x in (saved.get("images") or [])]
            st.session_state[del_key] = []
            st.session_state["sheet_act"] = None
            st.session_state["appr_msg"] = (
                "اتحفظ تعديل الإعداد %s%s." % (sid, " — الحالة بقت «%s»" % STATUS_RECHECK if _override else ""))
            st.rerun()
        else:
            st.error("التعديل مش اتحفظ: %s" % err)
            for m in _imgerrs:
                st.warning(m)


def sheet_action_block(data, links, s, sid):
    """اللي بيتفتح من قائمة «⋯»: تعديل، اعتماد، مسح."""
    act = st.session_state.get("sheet_act") or []
    if not act or len(act) != 2 or act[1] != sid:
        return
    kind = act[0]
    if kind == "edit":
        sheet_edit_block(data, links, s, sid)
    elif kind == "appr":
        st.markdown('<div class="sec">اعتماد — %s</div>' % esc(sid), unsafe_allow_html=True)
        if s.get("status_norm") == STATUS_OK:
            st.markdown('<div class="info">الإعداد ده معتمد بالفعل (%s %s).</div>'
                        % (esc(s.get("approved_by", "")), esc(s.get("approved_date", ""))), unsafe_allow_html=True)
        else:
            if not approve_code_set():
                st.markdown('<div class="warnbox">كود الاعتماد مش متظبط عند المسؤول. لازم يضيف '
                            '<b dir="ltr">APPROVE_CODE</b> في إعدادات التطبيق (Secrets). مفيش اعتماد '
                            'من غير كود، ومفيش رجوع لكود تاني.</div>', unsafe_allow_html=True)
                return
            st.caption("الاعتماد بكود الاعتماد دايمًا — حتى لو انت داخل بكلمة سر المسؤول. "
                       "الاعتماد بيتسجل باسم %s، والكود بيتكتب كل مرة ومش بيتحفظ." % APPROVER_NAME)
            with st.form("apprf_m_" + sid, clear_on_submit=True):
                code = approval_code_input("appr_m_code_" + sid)
                _mgo = st.form_submit_button("اعتمد الإعداد", width="stretch")
            if _mgo:
                if not approval_code_ok(code):
                    code_fail("appr_m_code_" + sid, code_err_msg("الاعتماد"))
                else:
                    ok, err = get_store().approve(sid, APPROVER_NAME)
                    clear_code_input("appr_m_code_" + sid)
                    if ok:
                        st.session_state["sheet_act"] = None
                        st.session_state["appr_msg"] = "تم اعتماد الإعداد %s باسم %s." % (sid, APPROVER_NAME)
                        st.rerun()
                    else:
                        st.error("الاعتماد مش متحفظ: %s" % err)
    elif kind == "del":
        st.markdown('<div class="sec">مسح — %s</div>' % esc(sid), unsafe_allow_html=True)
        if s.get("source") != "تسجيل من الموبايل":
            setup_soft_delete_block(s, sid, where="menu")
        else:
            _dimg = [x.get("path") for x in (s.get("images") or []) if isinstance(x, dict) and x.get("path")]
            st.markdown('<div class="warnbox">هيتشال نهائي: الإعداد <b>%s</b>%s. مفيش رجوع بعد الحذف.</div>'
                        % (esc(sid), ("، ومعاه %d صورة" % len(_dimg)) if _dimg else ""), unsafe_allow_html=True)
            pw = st.text_input("كلمة السر أو كود المسح", type="password", key="del_m_pw_" + sid)
            chk = st.checkbox("أكد إنك عايز تمسح الإعداد ده", key="del_m_chk_" + sid)
            if st.button("امسح الإعداد", key="del_m_" + sid, width="stretch", disabled=not chk):
                if not ((app_password() and pw == app_password()) or delete_code_ok(pw)):
                    st.error("كلمة السر أو كود المسح مش صح — الإعداد زي ما هو.")
                else:
                    ok, err = _store_remove(get_store(), "setups", "setup_id", sid)
                    if not ok:
                        st.error("الحذف مش اتم: %s" % err)
                    else:
                        _msg = "الإعداد %s اتحذف." % sid
                        if _dimg:
                            _iok, _ierr = repo_delete_paths(get_store(), _dimg,
                                                            "app: حذف إعداد %s وصوره (%d صورة)" % (sid, len(_dimg)))
                            if _iok:
                                _msg = "الإعداد %s اتحذف وصوره %d اتمسحت." % (sid, len(_dimg))
                            else:
                                _msg = ("الإعداد %s اتحذف، بس صوره (%d) لسه في الريبو: %s — "
                                        "نضّفها من «الصور غير المستخدمة»." % (sid, len(_dimg), _ierr))
                        st.session_state["sheet_act"] = None
                        st.session_state["appr_msg"] = _msg
                        st.session_state["rs_msg"] = _msg
                        go_page("")
                        st.rerun()
    if st.button("→ قفل البلوك ده", key="act_close_" + sid + "_" + kind):
        st.session_state["sheet_act"] = None
        st.rerun()



def render_setup(data, links, s):
    sid = s.get("setup_id", "")
    ro_banner()
    if not ro_on():
        sheet_action_block(data, links, s, sid)
    _c1, _c2 = st.columns([5, 1])
    with _c1:
        st.markdown('<div class="rec-title">إعداد تشغيل %s</div>' % esc(sid), unsafe_allow_html=True)
    with _c2:
        sheet_menu(s, sid, "page")
    if any(isinstance(x, dict) and x.get("status") == "pending" for x in (s.get("pending_edits") or [])):
        st.markdown('<div class="warnbox">⏳ في تغيير بارامتر مستني الاعتماد — القيم الحالية لسه زي ما هي.</div>',
                    unsafe_allow_html=True)
    chips = [status_chip(s.get("status"))]
    if s.get("version"):
        chips.append('<span class="chip">نسخة %s</span>' % esc(s["version"]))
    if s.get("product_id"):
        chips.append('<span class="chip">منتج %s</span>' % esc(s["product_id"]))
    if s.get("source"):
        chips.append('<span class="chip">من ملف %s</span>' % esc(s["source"]))
    st.markdown("".join(chips), unsafe_allow_html=True)
    _saved_mism = [x for x in (s.get("mismatches") or []) if x]
    if _saved_mism:
        st.markdown('<div class="sec">ملاحظة على الإعداد — مش خطأ</div>', unsafe_allow_html=True)
        st.caption("اتسجلت وقت الحفظ. الإعداد محفوظ زي ما هو، والملاحظة للمراجعة.")
        for _m in _saved_mism:
            st.markdown('<div class="info">%s</div>' % esc(_m), unsafe_allow_html=True)
    for n in s.get("form_note", []):
        if str(n).startswith("ملاحظة (مش خطأ)"):
            continue
        st.markdown('<div class="warnbox"> %s</div>' % esc(n), unsafe_allow_html=True)

    st.markdown('<div class="sec">بيانات الإعداد</div>', unsafe_allow_html=True)
    _head_rows = [
        ("كود المنتج", s.get("product_id", "")),
        ("وصف المنتج", s.get("product_name", "")),
        ("الماكينة", machine_text(links, s.get("machine_id", ""))),
        ("الخامة", s.get("material_id", "")),
        ("الاسطمبة", s.get("mold_id", "")),
        ("النسخة", s.get("version", "")),
        ("الحالة", s.get("status", "")),
        ("اعتمده", s.get("approved_by", "")),
        ("تاريخ الاعتماد", s.get("approved_date", "")),
        ("SOP", s.get("sop_ref", "")),
        ("ملاحظات", s.get("notes", "")),
    ] + [(lbl, scrap_pct_val(s.get(k, "")) if k == "scrap_ratio" else s.get(k, ""))
         for k, lbl in HEADER_LABELS if s.get(k)]
    kv_table([(lbl, val) for lbl, val in _head_rows if val not in ("", None)])

    _mcode = txt(s.get("material_id", "")).strip()
    if _mcode:
        st.markdown('<div class="sec">الخامة (من جدول الخامات)</div>', unsafe_allow_html=True)
        _mrows = links["resins_by_code"].get(code_key(_mcode), [])
        if _mrows:
            _mr = _mrows[0]
            st.caption("كود الخامة %s — التفاصيل دي من جدول الخامات، والإعداد مربوط بيه." % _mcode)
            kv_table([("نوع الخامة", _mr.get("resin_type", "")),
                      ("نسبة الكسر (%)", scrap_pct_val(_mr.get("scrap_pct", ""))),
                      ("التجفيف (ساعات)", _mr.get("dry_hours", "")),
                      ("حرارة التجفيف (C)", _mr.get("dry_temp", "")),
                      ("كود الماستر باتش", _mr.get("mb_code", "")),
                      ("لون الماستر باتش", _mr.get("mb_color", "")),
                      ("نسبة الماستر باتش", _mr.get("mb_pct", "")),
                      ("كود الخلطة", _mr.get("mix_code", ""))])
            _diff, _only = [], []
            for _k, _src, _lbl in (("resin_type", "resin_type", "نوع الخامة"),
                                   ("scrap_ratio", "scrap_pct", "نسبة الكسر"),
                                   ("drying_hrs", "dry_hours", "التجفيف (ساعات)"),
                                   ("drying_temp", "dry_temp", "حرارة التجفيف (C)"),
                                   ("mb_code", "mb_code", "كود الماستر باتش"),
                                   ("mb_color", "mb_color", "لون الماستر باتش"),
                                   ("mb_pct", "mb_pct", "نسبة الماستر باتش")):
                _a, _b = txt(s.get(_k, "")).strip(), txt(_mr.get(_src, "")).strip()
                if _k == "scrap_ratio":
                    _a, _b = txt(scrap_pct_val(_a)), txt(scrap_pct_val(_b))
                if _a and _b and norm(_a) != norm(_b):
                    _diff.append("%s: الشيت %s · الخامة %s" % (_lbl, _a, _b))
                elif _a and not _b:
                    _only.append("%s: الشيت %s" % (_lbl, _a))
            if _diff:
                st.markdown('<div class="warnbox">الشيت فيه قيم مختلفة عن جدول الخامات — %s</div>'
                            % esc("؛ ".join(_diff)), unsafe_allow_html=True)
            if _only:
                st.markdown('<div class="info">قيم مسجلة في الشيت وجدول الخامات سايبها فاضية — %s</div>'
                            % esc("؛ ".join(_only)), unsafe_allow_html=True)
            for _i, _r in enumerate(_mrows):
                nav_button("%s — خلطة %s" % (_r.get("resin_code", ""), _r.get("mix_code", "")), "resin",
                           _r.get("mix_code", ""),
                           "sm_%s_%s_%d" % (str(s.get("setup_id", "")), code_key(_mcode)[:8], _i))
        else:
            st.markdown('<div class="info">كود الخامة <b dir="ltr">%s</b> مش مسجل في جدول الخامات.</div>'
                        % esc(_mcode), unsafe_allow_html=True)

    if s.get("status_norm") == STATUS_OK and is_admin():
        st.markdown('<div class="sec">إدارة الاعتماد</div>', unsafe_allow_html=True)
        st.caption("الإعداد ده معتمد. إرجاعه لتجريبي بيمنع إنه يظهر كإعداد معتمد لحد ما تعتمده تاني.")
        if st.button("إرجاع لتجريبي", key="unappr_" + sid, width="stretch"):
            ok, err = get_store().set_status(sid, "تجريبي", "", "")
            if ok:
                st.session_state["appr_msg"] = "الإعداد %s رجع تجريبي." % sid
                st.rerun()
            else:
                st.error("مش اتعمل: %s" % err)
    elif s.get("status_norm") == STATUS_OK:
        st.markdown('<div class="info">الإعداد ده معتمد. أي تعديل عليه أو إرجاعه للمسؤول بس.</div>',
                    unsafe_allow_html=True)

    if s.get("status_norm") != STATUS_OK:
        st.markdown('<div class="sec">اعتماد</div>', unsafe_allow_html=True)
        _adm = is_admin()
        if s.get("status_norm") == STATUS_RECHECK_N:
            st.caption("الإعداد ده كان معتمد واتعدّل بعد الاعتماد، فمحتاج إعادة اعتماد. "
                       "اكتب كود الاعتماد عشان يرجع معتمد بالقيم الجديدة.")
        else:
            st.caption("الإعداد ده تجريبي. عشان يبقى معتمد اكتب كود الاعتماد.")
        st.caption("الاعتماد بكود الاعتماد دايمًا — حتى لو انت داخل بكلمة سر المسؤول. "
                   "الاعتماد بيتسجل باسم %s، والكود بيتكتب كل مرة ومش بيتحفظ." % APPROVER_NAME)
        with st.form("apprf_" + sid, clear_on_submit=True):
            code = approval_code_input("appr_code_" + sid)
            _pgo = st.form_submit_button("اعتمد الإعداد", width="stretch")
        if _pgo:
            if not (code or "").strip():
                st.error("اكتب كود الاعتماد الأول — الإعداد فضل تجريبي.")
            elif not approval_code_ok(code):
                code_fail("appr_code_" + sid, code_err_msg("الاعتماد"))
            else:
                ok, err = get_store().approve(sid, APPROVER_NAME)
                clear_code_input("appr_code_" + sid)
                if ok:
                    st.session_state["appr_msg"] = "تم اعتماد الإعداد %s باسم %s." % (sid, APPROVER_NAME)
                    st.rerun()
                else:
                    st.error("الاعتماد مش متحفظ: %s" % err)

    if s.get("source") == "تسجيل من الموبايل":
        st.markdown('<div class="sec">امسح الإعداد</div>', unsafe_allow_html=True)
        _delsid = str(s.get("setup_id", ""))
        _dimg = [x.get("path") for x in (s.get("images") or []) if isinstance(x, dict) and x.get("path")]
        st.markdown('<div class="warnbox">اللي هيتمسح نهائي: الإعداد <b>%s</b> — ماكينة %s، اسطمبة %s، تاريخ %s'
                    '%s. مفيش رجوع بعد الحذف.</div>'
                    % (esc(_delsid), esc(txt(s.get("machine_id")) or "—"), esc(txt(s.get("mold_id")) or "—"),
                       esc(txt(s.get("date")) or "—"),
                       ("، ومعاه %d صورة بتاعته (%s)" % (len(_dimg), esc(_dimg[0].rsplit("/", 1)[0])))
                       if _dimg else "، ومفيش صور مربوطة بيه"),
                    unsafe_allow_html=True)
        _del_pw = st.text_input("كلمة السر أو كود المسح", type="password", key="del_pw_" + sid)
        _del_ok = st.checkbox("أكد إنك عايز تمسح الإعداد ده", key="del_chk_" + sid)
        if st.button("امسح الإعداد", key="del_" + sid, width="stretch", disabled=not _del_ok):
            if not ((app_password() and _del_pw == app_password()) or delete_code_ok(_del_pw)):
                st.error("كلمة السر أو الكود مش صح — الإعداد زي ما هو، مفيش حذف.")
            else:
                st.session_state["admin_ok"] = True
                ok, err = get_store().remove("setups", "setup_id", _delsid)
                if not ok:
                    st.error("الحذف مش اتم: %s" % err)
                else:
                    _imgerr = ""
                    if _dimg:
                        _iok, _imgerr = repo_delete_paths(get_store(), _dimg,
                                                          "app: حذف إعداد %s وصوره (%d صورة)" % (_delsid, len(_dimg)))
                    st.session_state["appr_msg"] = "الإعداد %s اتحذف%s." % (
                        _delsid, (" وصوره %d" % len(_dimg)) if _dimg and not _imgerr else "")
                    if _imgerr:
                        st.warning("الإعداد اتمسح، بس صوره مش اتمسحت: %s — تقدر تمسحها من «صور غير مستخدمة»." % _imgerr)
                    st.toast("الإعداد %s اتحذف." % _delsid)
                    go_page("")
                    st.rerun()
    else:
        setup_soft_delete_block(s, sid, where="page")
    if st.session_state.pop("appr_msg", None):
        st.success("تم.")

    for key, lbl in (("acceptance_notes", "ملاحظات معايير القبول"), ("reason_of_change", "سبب التغيير (Reason of change)"),
                     ("reason_of_change_2", "سبب التغيير 2"), ("note_of_startup", "ملاحظات بدء التشغيل (Note of start up)"),
                     ("water_notes", "ملاحظات توصيل المياه")):
        if s.get(key):
            st.markdown('<div class="info"><b>%s:</b><div>%s</div></div>' % (lbl, esc(s[key]).replace("\n", "<br>")),
                        unsafe_allow_html=True)

    imgs = [(_im if isinstance(_im, dict) else {"path": str(_im)}) for _im in (s.get("images") or [])]
    if imgs:
        st.markdown('<div class="sec">الصور (%d)</div>' % len(imgs), unsafe_allow_html=True)
        _st = get_store()
        for im in imgs:
            raw = _st.get_image(im.get("path", ""))
            cap = " — ".join(x for x in [im.get("label", ""), im.get("comment", "")] if x)
            if raw:
                try:
                    st.image(raw, caption=cap, width=300)
                except Exception:
                    st.caption("%s: الصورة مش مقروءة (%s)" % (cap or "صورة", im.get("path", "")))
            else:
                st.caption("%s: الصورة مش متاحة دلوقتي (%s)" % (cap or "صورة", im.get("path", "")))

    pid = s.get("product_id", "")
    mk = links["alias"].get(code_key(s.get("mold_id", "")), code_key(s.get("mold_id", "")))
    mold = links["molds"].get(mk) if s.get("mold_id") else None
    mach = machine_record(links, s.get("machine_id", ""))
    res = links["resins_by_code"].get(code_key(s.get("material_id", "")), []) if s.get("material_id") else []
    sop = next((x for x in data["sops"] if norm(x["sheet"]) == norm(s.get("sop_ref", ""))), None) \
        if s.get("sop_ref") else None

    st.markdown('<div class="sec">طباعة</div>', unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        st.button("صفحة طباعة", key="pr_open_" + sid, width="stretch",
                  on_click=open__log, args=(sid,))
    with c2:
        st.button("PDF", key="pdf_mk_" + sid, width="stretch", on_click=make_pdf, args=(s, sid))
        if st.session_state.get("pdf_err_" + sid):
            st.error(st.session_state["pdf_err_" + sid])
        if st.session_state.get("pdf_ready_" + sid):
            st.download_button("نزّل الـPDF", data=st.session_state["pdf_ready_" + sid],
                               file_name="setting_%s.pdf" % re.sub(r"[^A-Za-z0-9]", "", sid or "new"),
                               mime="application/pdf", key="pdf_dl_" + sid, width="stretch")

    st.markdown('<div class="sec">افتح</div>', unsafe_allow_html=True)
    parts = parts_for_setup(data, s)
    for _i, p in enumerate(parts[:3]):
        nav_button("المنتج %s — %s" % (p.get("part_code", ""), p.get("part_name", "")), "part",
                   p.get("part_code", "") + "|" + str(p.get("_row")),
                   "su_p_%s_%d_%s" % (sid, _i, str(p.get("_row"))))
    if mach:
        nav_button("الماكينة %s — %s" % (mach.get("machine_no", ""), mach.get("model", "")), "machine",
                   mach.get("machine_no", ""), "su_m_0_" + sid)
    if mold:
        nav_button("الاسطمبة %s — %s" % (mold.get("mold_code", ""), mold.get("client", "")), "mold",
                   mold.get("mold_code", ""), "su_mo_0_" + sid)
    _seen_mix = set()
    _res_links = []
    for r in res:
        _mx = str(r.get("mix_code", "") or "").strip()
        if not _mx or _mx in _seen_mix:
            continue
        _seen_mix.add(_mx)
        _res_links.append(r)
    for _i, r in enumerate(_res_links[:2]):
        nav_button("الخامة %s — خلطة %s" % (r.get("resin_code", ""), r.get("mix_code", "")), "resin",
                   r.get("mix_code", ""), "su_r_%s_%d" % (sid, _i))
    if sop:
        nav_button("%s — %s" % (sop["sheet"], sop.get("title") or sop.get("label", "")), "sop", sop["sheet"], "su_s_0_" + sid)

    st.markdown('<div class="sec">البارامترات (%d)</div>' % len(s.get("params") or []), unsafe_allow_html=True)
    if s.get("params"):
        params_table(s["params"])
    else:
        st.markdown('<div class="info">مفيش بارامترات مسجلة للإعداد ده في شيت parameters.</div>', unsafe_allow_html=True)
    run_sop_saved(s)
    bundle_sections(s)
    checklist_section(data.get("settings_state") or {}, sid)


def _setup_hit(s, qn, qc, codes):
    vals = [norm(s.get(k, "")) for k in ("product_id", "product_name", "setup_id", "machine_id", "material_id", "mold_id", "resin_type")]
    for v in vals:
        if not v:
            continue
        if v == qn or v.replace(" ", "") == qc:
            return True
        if len(qn) >= 2 and qn in v:
            return True
    if norm(s.get("product_id", "")) and norm(s.get("product_id", "")) in codes:
        return True
    return code_key(s.get("mold_id", "")) in mold_codes_of(codes)


_MOLDS_CACHE = {}


def mold_codes_of(part_codes):
    """كل أكواد الاسطمبات بتاعة الأجزاء المطابقة للبحث (عشان نوصل للإعداد من رقم الجزء)."""
    return _MOLDS_CACHE.get("m", set())


def _set_sq(value):
    st.session_state["sq"] = value


def view_settings(data, links):
    state = data.get("settings_state") or {}
    setups = data.get("setups") or []
    found = state.get("sheets") or {}

    _del_n = len(deleted_setups())
    if _del_n:
        nav_button("الإعدادات المحذوفة (%d) — ترجّعها من هنا" % _del_n, "deleted", "", "go_del_list")

    if not setups:
        if state.get("unreadable"):
            st.markdown('<div class="info">لقيت شيت اسمه <b dir="ltr">%s</b> بس مش جدول عادي (عناوين الأعمدة مش متعرفة)، '
                        'فمش هقراه. الصفحة محتاجة الشيتات المسطحة <b dir="ltr">settings</b> و<b dir="ltr">parameters</b>.</div>'
                        % esc("، ".join(state["unreadable"])), unsafe_allow_html=True)
        missing = [k for k in ("settings", "parameters", "parameter_defs") if not found.get(k)]
        if missing:
            st.markdown('<div class="info"><b>إعدادات التشغيل لسه مفيهاش داتا.</b><br>'
                        'الملف محتاج 3 شيتات: <b dir="ltr">settings</b> و<b dir="ltr">parameters</b> و<b dir="ltr">parameter_defs</b> '
                        '(ناقص: %s).<br>أول ما تتضاف وتترفع، الصفحة هتشتغل لوحدها — مش محتاج تغير حاجة في التطبيق.</div>'
                        % esc("، ".join(missing)), unsafe_allow_html=True)
        else:
            st.markdown('<div class="info">الشيتات موجودة بس لسه فاضية — مفيش سطور في شيت settings.</div>',
                        unsafe_allow_html=True)
        return

    q = st.text_input("بحث", key="sq", label_visibility="collapsed",
                      placeholder="رقم الاسطمبة أو كود المنتج")
    show_all = st.toggle("اعرض التجريبي والملغي كمان", value=bool(state.get("no_status")), key="show_all_setups")

    def keep(s):
        if show_all:
            return True
        if s.get("source") and not s.get("status_norm"):
            return True  # فورم من ملف منتج: مفيهوش حقل اعتماد، فبيظهر مع تنبيه
        return s.get("status_norm") == STATUS_OK

    pool = [s for s in setups if keep(s)]

    qn = norm(q or "")
    if not qn:
        products = {}
        for s in pool:
            products.setdefault(s.get("product_id", "") or s.get("product_name", "") or "غير مسجل", []).append(s)
        if not products:
            st.markdown('<div class="info">مفيش إعدادات بالحالة المختارة. جرّب تشغيل "اعرض التجريبي والملغي".</div>',
                        unsafe_allow_html=True)
            return
        st.caption("%d منتج · %d إعداد" % (len(products), len(pool)))
        st.markdown('<div class="sec">اختار منتج</div>', unsafe_allow_html=True)
        for name in sorted(products):
            machines = {x.get("machine_id", "") for x in products[name]}
            st.button("%s — %d إعداد على %d ماكينة" % (name, len(products[name]), len(machines)),
                      key="sp_" + str(abs(hash(name))), on_click=_set_sq, args=(name,), width="stretch")
        return

    qc = qn.replace(" ", "")
    codes = set()
    for p in data["parts"]:
        pc, pn = norm(p.get("part_code", "")), norm(p.get("part_name", ""))
        if (pc and (qn in pc or pc in qn)) or (pn and len(qn) >= 2 and qn in pn):
            codes.add(pc)

    _MOLDS_CACHE["m"] = {code_key(p.get("mold_code", "")) for p in data["parts"]
                         if norm(p.get("part_code", "")) in codes and p.get("mold_code")}
    matched = [s for s in pool if _setup_hit(s, qn, qc, codes)]
    with st.expander("فلاتر ثانوية (ماكينة / خامة / اسم)"):
        fm = st.text_input("الماكينة", key="sq_m")
        fr = st.text_input("الخامة", key="sq_r")
    if (fm or "").strip():
        matched = [x for x in matched if norm(fm) in norm(x.get("machine_id", ""))]
    if (fr or "").strip():
        matched = [x for x in matched if norm(fr) in norm(x.get("material_id", ""))]
    if not matched:
        st.markdown('<div class="info">مفيش إعدادات مطابقة لـ "<b>%s</b>"%s.</div>'
                    % (esc(q), "" if show_all else " (المعتمد بس) — جرّب تشغيل \"اعرض التجريبي والملغي\""),
                    unsafe_allow_html=True)
        return

    groups = {}
    for s in matched:
        groups.setdefault(s.get("machine_id", "") or "غير مسجل", []).append(s)

    def mkey(x):
        digits = re.sub(r"\D", "", str(x))
        return (int(digits) if digits else 9999, str(x))

    st.caption("%d إعداد على %d ماكينة" % (len(matched), len(groups)))
    for mid in sorted(groups, key=mkey):
        row = groups[mid]
        st.markdown('<div class="sec">%s (%d)</div>' % (esc(machine_text(links, mid) or "غير مسجل"), len(row)),
                    unsafe_allow_html=True)
        for s in row:
            bits = [" " + (s.get("version") or s.get("product_name") or "بدون نسخة")]
            if s.get("material_id"):
                bits.append("خامة " + s["material_id"])
            if s.get("mold_id"):
                bits.append("اسطمبة " + s["mold_id"])
            bits.append(s.get("status") or "تجريبي")
            _rc1, _rc2 = st.columns([5, 1])
            with _rc1:
                nav_button("·".join(bits), "setup", s.get("setup_id", ""), "ss_" + str(s.get("setup_id", "")))
            with _rc2:
                sheet_menu(s, str(s.get("setup_id", "")), "row")

    if state.get("orphan_params"):
        st.caption("%d سطر في parameters بكود إعداد مش موجود في settings." % state["orphan_params"])


def render_record(data, links):
    rec = st.session_state.get("rec")
    if not rec:
        return
    kind, key = rec["kind"], rec["key"]
    if kind == "machine":
        m = links["machines"].get(key)
        if not m:
            # ?machine=30 يفتح «IN 30» — مطابقة مرنة بالكود
            _ck = code_key(key)
            m = next((x for x in links["machines"].values()
                      if code_key(x.get("machine_no", "")) in
                      (_ck, code_key("IN " + str(key)), code_key("IN" + str(key)))), None)
        if m:
            render_machine(data, links, m)
        else:
            st.warning("مش لاقي الماكينة دي.")
    elif kind == "mold":
        key = links["alias"].get(code_key(key), key)
        m = links["molds"].get(code_key(key))
        if m:
            render_mold(data, links, m)
        else:
            st.warning("مش لاقي الاسطمبة دي.")
    elif kind == "moldspecs":
        bits = (key.split("|") + ["", "", "", ""])[:4]
        render_mold_specs(data, links, get_store(),
                          {"mold": bits[0], "machine": bits[1], "product": bits[2], "client": bits[3]})
    elif kind == "part":
        p = next((x for x in data["parts"] if x.get("part_code", "") + "|" + str(x.get("_row")) == key), None)
        if p:
            render_part(data, links, p)
        else:
            st.warning("مش لاقي الجزء ده.")
    elif kind == "resin":
        r = next((x for x in data["resins"]
                  if resin_key(x) == key or x.get("mix_code") == key or x.get("resin_code") == key), None)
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
    elif kind == "maint":
        mf = _maintenance_file()
        blocks = _maintenance_blocks(mf["path"], mf["size"], mf["mtime"]) if mf else []
        b = next((x for x in blocks if x["key"] == key), None)
        if b and mf is not None:
            st.markdown('<div class="rec-title">%s</div>' % esc(b["title"]), unsafe_allow_html=True)
            st.caption("تعليمات الصيانة والخدمات — %d خطوة" % len(b["steps"]))
            _maint_block_view(mf, b)
        else:
            st.warning("مش لاقي تعليمات الصيانة دي.")
    elif kind == "doc":
        _f = next((x for x in doc_files() if x["path"] == key), None)
        if _f:
            render_doc_file(_f)
        else:
            st.warning("الملف ده مش موجود في الريبو.")
    elif kind == "checksheet":
        path, _, sheet = key.partition("|")
        f = next((c for c in repo_files() if c["path"] == path), None)
        if f:
            st.markdown('<div class="rec-title">%s</div>' % esc(sheet), unsafe_allow_html=True)
            st.caption(file_label(f["name"]))
            _file_sheet_view(f, sheet, group=False, key_prefix="chk_")
        else:
            st.warning("مش لاقي الملف ده.")
    elif kind == "sop":
        s = next((x for x in data["sops"] if x["sheet"] == key), None)
        if s:
            render_sop(data, s)
        else:
            st.warning("مش لاقي الـSOP ده.")
    elif kind == "deleted":
        render_deleted(data, links)
    elif kind == "setup":
        s = next((x for x in data.get("setups", []) if x.get("setup_id") == key), None)
        if s:
            render_setup(data, links, s)
        else:
            st.warning("مش لاقي إعداد التشغيل ده.")


# ================================================================== اسأل (ذكاء اصطناعي)
# الصفحة دي بتجاوب من داتا المصنع نفسها: بنختار السجلات اللي ليها علاقة بالسؤال بس،
# وبنبعتها مع السؤال لموديل Gemini. مفيش إرسال للداتا كلها، ومفيش إجابة من غير داتا.
# مفيش اسم موديل ثابت: بنجيب القايمة من جوجل نفسها، ونختار موديل متاح، ولو الاسم رجّع 404 بنجرب اللي بعده.
# أسماء موديلات موثّقة في دوكس جوجل (اتأكدت منها 26 ديسمبر 2026 من ai.google.dev/gemini-api/docs/models).
# دي مش "الحقيقة" — الحقيقة هي اللي بترجعه ListModels. القايمة دي بتتستخدم **بس** لما نداء القايمة نفسه يفشل،
# وبترتيبها. أي اسم منها بيرجّع 404 بيتعدّى من غير ما يظهر للمستخدم. (gemini-4-argon مش موجود هنا —
# اتشال من جوجل في 15 ديسمبر 2026.)
ASK_MODEL_IF_DISCOVERY_FAILS = ["gemini-3.8-flash", "gemini-4-neon", "gemini-helium", "gemini-2.5-flash"]
ASK_MODEL_SKIP = ("tts", "live", "image", "transcribe", "embedding", "computer-use",
                  "deep-research", "learnlm")
ASK_MODEL_TRIES = 3
ASK_MODELS_TTL = 3600        # صلاحية كاش قايمة موديلات جوجل — ساعة
ASK_LIST_TIMEOUT = 10
ASK_CALL_TIMEOUT = 60
ASK_SLOW_MSG = "خدمة الذكاء الاصطناعي بطيئة ومردّتش في الوقت — جرّب تاني، أو دوّر في البحث العادي."
ASK_MAX_CTX = 9000


def ai_any_key():
    """فيه أي مفتاح مزوّد متظبط؟"""
    try:
        return bool(gemini_key() or groq_key() or openrouter_key())
    except Exception:
        return bool(gemini_key())


def gemini_key():
    return _secret("GEMINI_API_KEY")


def _ask_model_rank(name):
    """ترتيب الأولوية: flash العادي، بعده flash-lite، والباقي (pro وغيره) آخر؛ وجوّه كل عيلة الأحدث الأول."""
    n = str(name).lower()
    nums = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", n)[:3]]
    ver = tuple(-x for x in (nums + [0.0, 0.0, 0.0])[:3])
    fam = 0 if "flash" in n else 1          # flash و flash-lite الأول، وأي pro بعديهم
    lite = 1 if "flash-lite" in n else 0    # لو نفس الإصدار: flash العادي قبل flash-lite
    return (fam, ver, lite)


def _ms(t0):
    try:
        return int(round((time.time() - t0) * 1000))
    except Exception:
        return 0


def ask_model_list(key, diag=None):
    """أسماء الموديلات المتاحة للمفتاح اللي بتدعم generateContent، مرتبة بالأولوية.
    الاسم مبيتبنيش هنا ولا في أي مكان تاني — يا إما جه من قايمة جوجل، يا إما مفيش موديل.
    لو النداء نفسه فشل أو علّق، بنرجّع ليستة فاضية والسبب في diag (list_code / list_err).
    diag: dict اختياري بيتحط فيه وقت الرد وكود HTTP والأعداد للتشخيص."""
    _d = diag if diag is not None else {}
    _cached = st.session_state.get("ask_models")
    _cached_at = float(st.session_state.get("ask_models_at") or 0)
    if _cached and (time.time() - _cached_at) < ASK_MODELS_TTL:
        _d.update(st.session_state.get("ask_list_diag") or {})
        _d["cached"] = True
        return list(_cached)
    names, _total, _gen, _code = [], 0, 0, ""
    _t0 = time.time()
    try:
        _u = "https://generativelanguage.googleapis.com/v1beta/models?pageSize=1000"
        _rq = urllib.request.Request(_u, headers={"Accept": "application/json",
                                                 "x-goog-api-key": str(key)})
        with urllib.request.urlopen(_rq, timeout=ASK_LIST_TIMEOUT) as _r:
            _code = str(getattr(_r, "status", "") or getattr(_r, "code", "") or "200")
            _doc = json.loads(_r.read().decode("utf-8", "ignore"))
        _models = [m for m in (_doc.get("models") or []) if isinstance(m, dict)]
        _total = len(_models)
        for _m in _models:
            if "generateContent" not in (_m.get("supportedGenerationMethods") or []):
                continue
            _gen += 1
            _nm = str(_m.get("name") or "")
            if _nm.startswith("models/"):
                _nm = _nm[7:]
            if not _nm or any(_t in _nm.lower() for _t in ASK_MODEL_SKIP):
                continue
            names.append(_nm)
    except urllib.error.HTTPError as _e:
        _code = "HTTP %s" % getattr(_e, "code", "")
    except Exception as _e:
        _code = type(_e).__name__ or "خطأ"
    _d["list_ms"] = _ms(_t0)
    _d["list_code"] = _code or "200"
    _d["total"] = _total
    _d["gen"] = _gen
    _d["cached"] = False
    names = sorted(set(names), key=_ask_model_rank)
    _d["list_err"] = not names
    if names:
        st.session_state["ask_models_at"] = time.time()
        st.session_state["ask_models"] = names
        st.session_state["ask_list_diag"] = dict(_d)
        _d["discovery_failed"] = False
        return names
    # القايمة نفسها فشلت — بنجرب الأسماء الموثّقة بالترتيب، والسبب الحقيقي بيفضل في diag
    _d["discovery_failed"] = True
    return list(ASK_MODEL_IF_DISCOVERY_FAILS)


PDF_FILE = "pdf_index.json"
ASK_CORPUS_BUDGET = 5200      # أقصى حروف من الكورس والملفات في النداء
ASK_CORPUS_CHUNK = 760        # أقصى حروف للقطعة الواحدة
ASK_STOP_WORDS = {"من", "في", "علي", "على", "عن", "اللي", "ايه", "إيه", "هو", "هي", "ده", "دي", "ما", "لا",
            "مع", "او", "أو", "ثم", "كل", "بعد", "قبل", "عند", "يعني", "عايز", "عايزه", "قول",
            "اشرح", "ازاي", "إزاي", "امتي", "إمتي", "ليه", "كام", "هل", "انا", "أنا", "احنا",
            "ده", "كده", "بس", "برضه", "لو", "كان", "كانت", "يكون", "فيه", "فيها", "منه", "منها",
            "the", "a", "an", "of", "is", "are", "what", "how", "and", "to", "in", "for"}
_ASK_KEEP = re.compile(r"[^0-9A-Za-z\u0600-\u06FF\s\.،,\-—:;()/%+×÷=°\u00b0]")


@st.cache_data(show_spinner=False)
def _pdf_read(path, size, mtime):
    """قراءة فهرس الـPDF — الكاش مفتاحه (المسار + الحجم + وقت التعديل)."""
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _app_base_dir():
    try:
        return os.path.dirname(os.path.abspath(__file__))
    except Exception:
        return os.getcwd()


def find_named_file(name):
    """يدوّر على ملف باسم معيّن: جنب app.py، وبعدين data/ و docs/، وبعدين أي فولدر جواه (مستوى واحد)."""
    base = _app_base_dir()
    cands = [os.path.join(base, name)]
    for d in READ_DIRS_FIRST:
        cands.append(os.path.join(base, d, name))
    for p in cands:
        try:
            if os.path.isfile(p):
                return p
        except Exception:
            pass
    try:
        for d in sorted(os.listdir(base)):
            p = os.path.join(base, d, name)
            if os.path.isfile(p):
                return p
    except Exception:
        pass
    return None


def _pdf_sig():
    p = find_named_file(PDF_FILE)
    if not p:
        return None
    try:
        stt = os.stat(p)
        return (p, int(stt.st_size), int(stt.st_mtime))
    except Exception:
        return None


def _pdf_data():
    sig = _pdf_sig()
    if not sig:
        return None
    try:
        return _memo_get("pdf", sig, lambda: _pdf_read(sig[0], sig[1], sig[2]))
    except Exception:
        return None


def _pdf_fix_line(ln):
    """نص الـPDF مستخرج بالترتيب البصري — بنعكسه للسطر العربي عشان يبقى مقروء."""
    if re.search(r"[\u0600-\u06FF]", ln):
        ln = ln[::-1]
    ln = _ASK_KEEP.sub(" ", ln)
    return re.sub(r"\s+", " ", ln).strip()


def _pdf_chunks(p):
    out = []
    for pg in (p.get("pages") or []):
        raw = str(pg.get("text") or "")
        if not raw.strip():
            continue
        lines = [_pdf_fix_line(x) for x in raw.split("\n")]
        lines = [x for x in lines if len(x) > 2 and "صفحة الكتاب" not in x
                 and "صفحة PDF" not in x and "FDP" not in x]
        buf = ""
        for ln in lines:
            if len(buf) + len(ln) > ASK_CORPUS_CHUNK and buf:
                out.append({"t": "[مرجع فني] " + buf})
                buf = ""
            buf = (buf + " " + ln).strip() if buf else ln
        if buf:
            out.append({"t": "[مرجع فني] " + buf})
    return out


def _course_chunks(d):
    """تحويل محتوى الكورس لقطع نصية بعناوين الحقول — عشان البحث والجواب."""
    out = []
    try:
        for it in ((d.get("defects") or {}).get("items") or []):
            _head = "عيب حقن %s: %s (%s) — النوع %s — الدرجة %s." % (
                txt(it.get("code")), txt(it.get("name_ar")), txt(it.get("name_en")),
                txt(it.get("category_ar")), txt(it.get("severity")))
            out.append({"t": _head + " الملخص: " + txt(it.get("summary_ar"))})
            _c = []
            for c in (it.get("causes") or []):
                _c.append("سبب: %s (بسبب %s) — الحل: %s" % (txt(c.get("cause_ar")),
                                                            txt(c.get("factor_ar")),
                                                            txt(c.get("solution_ar"))))
            for i in range(0, len(_c), 3):
                out.append({"t": "أسباب وحلول العيب %s %s: %s" % (
                    txt(it.get("code")), txt(it.get("name_ar")), " | ".join(_c[i:i + 3]))})
            _ch = [txt(x) for x in (it.get("shop_floor_checks_ar") or []) if txt(x)]
            if _ch:
                out.append({"t": "فحوصات أرض المصنع للعيب %s %s: %s" % (
                    txt(it.get("code")), txt(it.get("name_ar")), " | ".join(_ch))})
        for f in ((d.get("formulas") or {}).get("items") or []):
            _t = "معادلة %s %s: %s. الشرح: %s. المتغيرات: %s." % (
                txt(f.get("num")), txt(f.get("title_ar")), txt(f.get("formula")),
                txt(f.get("desc_ar")), " ; ".join(txt(v) for v in (f.get("variables_ar") or [])))
            if txt(f.get("note_ar")):
                _t += " ملاحظة: " + txt(f.get("note_ar"))
            if txt(f.get("correction_ar")):
                _t += " تصحيح: " + txt(f.get("correction_ar"))
            out.append({"t": _t})
        _m = d.get("materials") or {}
        for x in (_m.get("identification_grid") or []):
            out.append({"t": "تعريف خامة %s %s (%s): كثافة %s، طفو %s، الشكل %s، اختبار اللهب %s، الرائحة %s، ملاحظة %s، الاستخدامات %s." % (
                txt(x.get("code")), txt(x.get("name_ar")), txt(x.get("name_en")), txt(x.get("density")),
                txt(x.get("float_sink")), txt(x.get("appearance_ar")), txt(x.get("flame_test_ar")),
                txt(x.get("smell_test_ar")), txt(x.get("chemical_note_ar")), txt(x.get("applications_ar")))})
        for x in (_m.get("processing_specs") or []):
            def _r(v):
                return ("%s – %s" % (txt(v[0]), txt(v[1]))) if isinstance(v, list) and len(v) == 2 else txt(v)
            out.append({"t": "تشغيل خامة %s: كثافة نوعية %s، تجفيف %s، حرارة قالب %s °F، حرارة مصهور %s °F، انكماش %s." % (
                txt(x.get("name_ar")), txt(x.get("specific_gravity")), txt(x.get("drying_c")),
                _r(x.get("mold_temp_f")), _r(x.get("melt_temp_f")), txt(x.get("shrinkage")))})
        for x in (_m.get("additives") or []):
            out.append({"t": "إضافة %s: الغرض %s، الجرعة %s، أثرها %s، خطر عيوب %s." % (
                txt(x.get("nameAr")), txt(x.get("purposeAr")), txt(x.get("typicalDosage")),
                txt(x.get("moldingImpactAr")), txt(x.get("defectRiskAr")))})
        _mc = d.get("machine") or {}
        for u in (_mc.get("units") or []):
            out.append({"t": "ماكينة — %s: %s الفحوصات: %s" % (
                txt(u.get("title_ar")), txt(u.get("overview_ar")),
                " | ".join(txt(x) for x in (u.get("checks_ar") or [])))})
        for stp in (_mc.get("cycle_steps") or []):
            out.append({"t": "دورة الحقن خطوة %s: %s — %s" % (
                txt(stp.get("step")), txt(stp.get("titleAr")), txt(stp.get("summaryAr")))})
        for sc in (_mc.get("screw_types") or []):
            out.append({"t": "مسمار %s: %s، نسبة الضغط %s، الاستخدام %s، تطبيقات %s." % (
                txt(sc.get("number")), txt(sc.get("nameAr")), txt(sc.get("cr")),
                txt(sc.get("useAr")), txt(sc.get("applicationsAr")))})
        for a in ((d.get("auxiliaries") or {}).get("items") or []):
            out.append({"t": "معدة مساعدة %s: %s السلامة: %s" % (
                txt(a.get("titleAr")), txt(a.get("definitionAr")),
                " | ".join(txt(x) for x in (a.get("safetyPointsAr") or [])))})
        _md = d.get("molds") or {}
        for g in (_md.get("gates") or []):
            out.append({"t": "بوابة %s %s: %s قاعدة التصميم: %s خطر عيوب: %s" % (
                txt(g.get("num")), txt(g.get("nameAr")), txt(g.get("taglineAr")),
                txt(g.get("designRuleAr")), txt(g.get("defectRiskAr")))})
        for cat in (_md.get("categories") or []):
            for it in (cat.get("items") or []):
                out.append({"t": "اسطمبة — %s: %s" % (
                    txt(it.get("nameAr")), " | ".join(txt(x) for x in (it.get("pointsAr") or [])))})
        _ts = d.get("tests") or {}
        for x in (_ts.get("test_types") or []):
            out.append({"t": "اختبار %s %s: %s العينة: %s معيار القبول: %s" % (
                txt(x.get("num")), txt(x.get("nameAr")), txt(x.get("summaryAr")),
                txt(x.get("specimenAr")), txt(x.get("criteriaAr")))})
        for f in (_ts.get("failure_modes") or []):
            out.append({"t": "نمط فشل %s: الأسباب %s — الوقاية %s" % (
                txt(f.get("nameAr")), " | ".join(txt(x) for x in (f.get("causesAr") or [])),
                " | ".join(txt(x) for x in (f.get("preventionAr") or [])))})
        for m6 in (d.get("six_m") or []):
            out.append({"t": "عامل %s: %s الفحوصات: %s" % (
                txt(m6.get("title_ar")), txt(m6.get("desc_ar")),
                " | ".join(txt(x) for x in (m6.get("key_checks_ar") or [])))})
    except Exception:
        pass
    return out


def _ask_terms(q):
    s = norm(q)
    s = re.sub(r"[^\w\u0600-\u06FF\s]+", " ", s)
    return [t for t in s.split() if len(t) > 1 and t not in ASK_STOP_WORDS]


def _ask_index():
    """فهرس البحث (الكورس + الملفات) — بيتبني مرة واحدة ويتخزن بمفتاح تواقيع الملفين."""
    sig = (_course_sig(), _pdf_sig())
    return _memo_get("askidx", sig, lambda: _ask_index_impl())


def _ask_index_impl():
    chunks = []
    try:
        d = _course_data()
        if d:
            chunks.extend(_course_chunks(d))
    except Exception:
        pass
    try:
        p = _pdf_data()
        if p:
            chunks.extend(_pdf_chunks(p))
    except Exception:
        pass
    for c in chunks:
        c["b"] = norm(c["t"])
    return chunks


def _ask_corpus(q, budget):
    """أحسن القطع من الكورس والملفات لكلمات السؤال، جوه ميزانية الحروف."""
    try:
        chunks = _ask_index()
    except Exception:
        return "", 0
    terms = _ask_terms(q)
    if not terms or not chunks:
        return "", 0
    scored = []
    for c in chunks:
        b = c.get("b") or ""
        sc = 0
        for t in terms:
            if t in b:
                sc += 2 if len(t) > 3 else 1
        if sc:
            scored.append((sc, c.get("t") or ""))
    if not scored:
        return "", 0
    scored.sort(key=lambda x: -x[0])
    out, used = [], 0
    for sc, t in scored[:12]:
        if used + len(t) > budget:
            continue
        out.append("• " + t)
        used += len(t)
        if used >= budget * 0.92:
            break
    return "\n".join(out), len(out)


CLAMP_KN_MARK = re.compile(r"k\s*n", re.I)
CLAMP_KN_ABOVE = 4000     # فوق الرقم ده مش معقول يكون طن في المصنع ده — يعني القيمة kN


def _clamp_ton(v):
    """قوة الغلق بالطن. أي قيمة بالـkN بتتقسم على 10 (قرار محمد: 8500 kN = 850 طن).
    بيرجع (الطن كنص, هل اتحولت من kN). فرق الـ9.81 عن 10 حوالي 2%."""
    raw = txt(v)
    if not raw:
        return "", False
    m = re.search(r"-?\d+(?:\.\d+)?", raw.replace(",", ""))
    if not m:
        return raw, False
    num = float(m.group(0))
    if CLAMP_KN_MARK.search(raw) or num >= CLAMP_KN_ABOVE:
        ton = num / 10.0
        out = ("%g" % round(ton, 2))
        return out, True
    return ("%g" % round(num, 2)) if num == int(num) else ("%g" % num), False


def _material_code(v):
    """كود الخامة من خلية زي «RAA34666401/pp» أو «(RAA34666401)» أو «RAA31426452-PP-Black» أو «pp».
    بترجع الكود لو فيه حروف+أرقام، وإلا سترينج فاضي (يعني الخلية نوع مش كود)."""
    s0 = txt(v)
    if not s0:
        return ""
    for part in re.split(r"[/|,،;]", s0):
        p = part.strip().strip("()[]{}<> ").strip()
        if not p:
            continue
        m = re.match(r"^([A-Za-z]{1,6}[\s\-]?\d[0-9A-Za-z]*)", p)
        if m:
            return m.group(1).strip()
    return ""


def _resin_codes(data):
    return {code_key(r.get("resin_code", "")) for r in (data.get("resins") or []) if r.get("resin_code")}


def _mat_unresolved(data, rec):
    """الخامة اتحادت لكود بس مش موجود في شيت الخامات — بنعلّمها للمراجعة بدل ما نحسبها ناقصة."""
    c = code_key(txt(rec.get("material_id", "")))
    return bool(c) and c not in _resin_codes(data)


def _ask_rows(kind, key, data, links):
    """السجل الكامل من نوعه."""
    if kind == "machine":
        return next((x for x in data.get("machines") or []
                     if code_key(x.get("machine_no", "")) == code_key(key)), None)
    if kind == "mold":
        return links["molds"].get(code_key(key))
    if kind == "part":
        return next((x for x in data.get("parts") or []
                     if x.get("part_code", "") + "|" + str(x.get("_row")) == key), None)
    if kind == "resin":
        return next((x for x in data.get("resins") or []
                     if resin_key(x) == key or x.get("mix_code") == key or x.get("resin_code") == key), None)
    if kind == "mix":
        return links["mixes"].get(key)
    if kind == "sop":
        return next((x for x in data.get("sops") or [] if x.get("sheet") == key), None)
    if kind == "setup":
        return next((x for x in data.get("setups") or [] if x.get("setup_id") == key), None)
    return None


def ask_context(data, links, q):
    """سياق مختصر: إحصاءات + السجلات اللي ليها علاقة بالسؤال (بالكلمات والأكواد)."""
    lines = []
    lines.append("إحصاءات المصنع: مكن %d، اسطمبات %d، أجزاء %d، خامات %d، خلطات %d، SOP %d، إعدادات تشغيل %d."
                 % (len(data.get("machines") or []), len(data.get("molds") or []), len(data.get("parts") or []),
                    len(data.get("resins") or []), len(data.get("mixes") or []), len(data.get("sops") or []),
                    len(data.get("setups") or [])))
    items = build_index(data)
    hits = search(items, q, limit_per_type=4)
    used = []
    for kind in ("machine", "mold", "part", "setup", "resin", "mix", "sop"):
        for it in (hits.get(kind) or [])[:4]:
            rec = _ask_rows(kind, it.get("key"), data, links)
            if not rec:
                continue
            used.append("%s %s" % (TYPE_LABEL.get(kind, kind), it.get("title") or it.get("key")))
            lines.append("")
            lines.append("— %s: %s" % (TYPE_LABEL.get(kind, kind), it.get("title") or it.get("key")))
            if kind == "setup":
                lines.append("  المنتج %s · ماكينة %s · اسطمبة %s · خامة %s · نسخة %s · الحالة %s"
                             % (rec.get("product_id", ""), rec.get("machine_id", ""), rec.get("mold_id", ""),
                                rec.get("material_id", ""), rec.get("version", ""),
                                rec.get("status") or rec.get("status_norm", "")))
                _pr = [p for p in (rec.get("params") or []) if isinstance(p, dict)][:80]
                for p in _pr:
                    lines.append("  %s · مرحلة %s · %s = %s %s"
                                 % (MOTION_AR.get(p.get("group", ""), p.get("group", "")), p.get("stage", ""),
                                    PARAM_AR.get(p.get("param_name", ""), p.get("param_name", "")),
                                    p.get("value", ""), p.get("unit", "")))
            elif kind == "sop":
                lines.append("  ينطبق على: %s" % ("، ".join(rec.get("machines") or []) or "غير مسجل"))
                for stp in (rec.get("steps") or [])[:20]:
                    lines.append("  خطوة %s: %s" % (stp.get("seq") or stp.get("row"), stp.get("text", "")))
            else:
                for k, v in (rec.get("_pairs") or [])[:24]:
                    if txt(v) != "":
                        lines.append("  %s: %s" % (k, v))
            if sum(len(x) for x in lines) > ASK_MAX_CTX:
                break
        if sum(len(x) for x in lines) > ASK_MAX_CTX:
            break
    if not used:
        lines.append("")
        lines.append("مفيش سجل في المصنع مطابق لكلمات السؤال.")
    try:
        _rest = max(1200, ASK_MAX_CTX - sum(len(x) for x in lines))
        _extra, _n = _ask_corpus(q, min(ASK_CORPUS_BUDGET, _rest))
        if _extra:
            lines.append("")
            lines.append("— مراجع فنية من كورس المصنع والملفات (استخدمها في الإجابة، ومتذكرش مصدرها):")
            lines.append(_extra)
    except Exception:
        pass
    return "\n".join(lines), used


def _gemini_call(model, key, body, timeout=ASK_CALL_TIMEOUT):
    """نداء generateContent واحد."""
    _u = "https://generativelanguage.googleapis.com/v1beta/models/%s:generateContent" % model
    _rq = urllib.request.Request(_u, data=json.dumps(body).encode("utf-8"),
                                 headers={"Content-Type": "application/json",
                                          "x-goog-api-key": str(key)})
    with urllib.request.urlopen(_rq, timeout=timeout) as _r:
        return json.loads(_r.read().decode("utf-8", "ignore"))


def _ask_err_msg(code):
    """رسالة واحدة لكل كود — من غير ما نقول للمستخدم إن اسم الموديل غلط وهو كود سيرفر."""
    try:
        code = int(code or 0)
    except Exception:
        code = 0
    if code in (500, 502, 503, 504):
        return "الخدمة مشغولة دلوقتي (%s) — جرّب تاني بعد شوية." % code
    if code == 404:
        return "الموديل مش متاح للحساب."
    if code in (400, 401, 403):
        return "المفتاح مرفوض أو مش مفعّل (HTTP %s) — راجع GEMINI_API_KEY في إعدادات التطبيق." % code
    if code == 429:
        return "الخدمة مشغولة أو الحد اليومي خلص (429). جرّب بعد شوية."
    if not code:
        return ASK_SLOW_MSG
    return "خدمة الذكاء الاصطناعي رجّعت خطأ (HTTP %s). جرّب تاني بعد شوية." % code


def _ask_no_list_msg(diag):
    """رسالة فشل قايمة الموديلات — بكود HTTP الحقيقي، ومن غير أي نداء إجابة."""
    _c = str((diag or {}).get("list_code") or "")
    if _c in ("HTTP 400", "HTTP 401", "HTTP 403"):
        return "المفتاح مرفوض أو مش مفعّل (%s) — راجع GEMINI_API_KEY في إعدادات التطبيق." % _c
    if _c == "HTTP 429":
        return "الخدمة مشغولة أو الحد اليومي خلص (429). جرّب بعد شوية."
    return ("مش عارف أجيب قايمة الموديلات من جوجل (%s) — مفيش سؤال اتبعت. جرّب تاني بعد شوية."
            % (_c or "خطأ شبكة"))


def _clean_answer(t):
    """ينضّف نص الإجابة: يشيل ``` والأقواس، ولو الرد JSON فيه مفتاح نصّي بيرجّع قيمته."""
    t = str(t or "").strip()
    t = re.sub(r"^```(?:json|markdown|text)?\s*|\s*```$", "", t, flags=re.M).strip()
    if t.startswith("{") and t.endswith("}"):
        try:
            d = json.loads(t)
            if isinstance(d, dict):
                for k in ("answer", "response", "text", "result", "الجواب", "الإجابة"):
                    v = d.get(k)
                    if isinstance(v, str) and v.strip():
                        return v.strip()
        except Exception:
            pass
    if len(t) > 2 and t[0] in "\"'" and t[-1] == t[0]:
        t = t[1:-1].strip()
    return t


def _gemini_text(res):
    """نص الإجابة من رد generateContent."""
    try:
        cands = res.get("candidates") or []
        parts = ((cands[0].get("content") or {}).get("parts") or []) if cands else []
        return "\n".join(p.get("text", "") for p in parts if isinstance(p, dict)).strip()
    except Exception:
        return ""


def _gemini_order(avail):
    """ترتيب الموديلات: المفضل، وبعده اللي نجح قبل كده، وبعده المستقرة، وبعدهم الباقي."""
    want = ext_model()
    _ok = st.session_state.get("ask_model_ok")
    _stable = [m for m in avail if not re.search(r"preview|exp|thinking|image|vision|tts|embed|audio",
                                                 m, re.I)]
    order = []
    for m in ([want] if want in avail else []) + ([_ok] if _ok in avail else []) + _stable + list(avail):
        if m and m not in order:
            order.append(m)
    return order


AI_MODEL_TIMEOUT = 22          # مهلة كل موديل — عشان الاب ميتعلقش دقيقة ونص
GROQ_BASE = "https://api.groq.com/openai/v1"
GROQ_SKIP = re.compile(r"whisper|tts|guard|embed|moderation|vision", re.I)


def groq_key():
    """مفتاح Groq من إعدادات التطبيق — لو مش موجود، Groq بيتخطى بهدوء."""
    try:
        return str(_secret("GROQ_API_KEY") or "").strip()
    except Exception:
        return ""


def _http_json(url, payload=None, headers=None, timeout=AI_MODEL_TIMEOUT):
    data = json.dumps(payload).encode("utf-8") if payload is not None else None
    hdr = dict(headers or {})
    if data is not None:
        hdr.setdefault("Content-Type", "application/json")
    req = urllib.request.Request(url, data=data, headers=hdr)
    with urllib.request.urlopen(req, timeout=timeout) as r:
        return json.loads(r.read().decode("utf-8", "ignore"))


def groq_models(key, diag=None):
    """أسماء موديلات Groq من عندهم نفسهم — مش أسماء ثابتة."""
    try:
        res = _http_json(GROQ_BASE + "/models", None, {"Authorization": "Bearer %s" % key}, 15)
        names = [str(x.get("id")) for x in (res.get("data") or [])
                 if isinstance(x, dict) and x.get("id")]
        names = [n for n in names if not GROQ_SKIP.search(n)]
        if names:
            return names
    except Exception as e:
        if diag is not None:
            diag["groq_list_code"] = getattr(e, "code", "") or "خطأ شبكة"
    return []


def _groq_call(model, key, body, timeout=AI_MODEL_TIMEOUT):
    return _http_json(GROQ_BASE + "/chat/completions", body,
                      {"Authorization": "Bearer %s" % key}, timeout)


def _groq_text(res):
    try:
        ch = (res.get("choices") or [])[0]
        return str(((ch.get("message") or {}).get("content")) or "").strip()
    except Exception:
        return ""


OPENROUTER_BASE = "https://openrouter.ai/api/v1"
OPENROUTER_REF = "https://ijjzmmhdgz5fqyaohr5nyk.streamlit.app/"
OPENROUTER_TITLE = "Factory App"


def openrouter_key():
    """مفتاح OpenRouter — لو مش موجود، OpenRouter بيتخطى بهدوء."""
    try:
        return str(_secret("OPENROUTER_API_KEY") or "").strip()
    except Exception:
        return ""


def openrouter_models(key, diag=None):
    """موديلات OpenRouter المجانية بس (:free) من قايمتهم نفسها."""
    try:
        res = _http_json(OPENROUTER_BASE + "/models", None,
                         {"Authorization": "Bearer %s" % key}, 15)
        ids = [str(x.get("id")) for x in (res.get("data") or [])
               if isinstance(x, dict) and str(x.get("id", "")).endswith(":free")]
        if ids:
            return ids
    except Exception as e:
        if diag is not None:
            diag["openrouter_list_code"] = getattr(e, "code", "") or "خطأ شبكة"
    return []


def _openrouter_call(model, key, body, timeout=AI_MODEL_TIMEOUT):
    return _http_json(OPENROUTER_BASE + "/chat/completions", body,
                      {"Authorization": "Bearer %s" % key,
                       "HTTP-Referer": OPENROUTER_REF,
                       "X-Title": OPENROUTER_TITLE}, timeout)


AI_TOTAL_BUDGET = 75          # أقصى وقت كلي للنداء الواحد بكل مزوّدينه


def _retry_wait(e, default=1.5):
    """وقت الانتظار قبل إعادة المحاولة — بيحترم Retry-After لو موجود."""
    try:
        h = getattr(e, "headers", None)
        v = h.get("Retry-After") if h else None
        if v:
            return min(max(float(v), 0.5), 5.0)
    except Exception:
        pass
    return default


def _groq_order(names):
    """Groq: الكبيرة المعروفة الأول، والصغيرة جدًا في الآخر."""
    def _k(n):
        low = n.lower()
        tiny = 1 if re.search(r"(^|[^0-9])(0\.5b|1b|3b|7b|8b)|tiny|mini", low) else 0
        big = 0 if re.search(r"70b|90b|405b|120b|large|versatile|instruct", low) else 1
        return (tiny, big, low)
    return sorted(names, key=_k)


def _openrouter_order(names):
    """OpenRouter: الموديلات المعروفة الكبيرة من اللي :free الأول."""
    _pref = ("deepseek", "qwen", "llama-3.3", "llama-3.1", "mistral", "gemma", "phi", "glm")

    def _k(n):
        low = n.lower()
        return (next((i for i, p in enumerate(_pref) if p in low), len(_pref)), low)
    return sorted(names, key=_k)


def _ai_answer(prompt, temperature=0.3, max_tokens=900, timeout=None, json_mode=False,
               max_models=3, max_groq=2, max_or=2):
    """نداء واحد لكل الخدمات: جوجل الأول، ولو فشل كله بننتقل لـGroq.
    بيرجع (نص, رسالة للمستخدم, موديل, مزوّد, تفاصيل للتشخيص)."""
    per = int(timeout or AI_MODEL_TIMEOUT)
    t0 = time.time()
    tried = []

    def _time_left():
        return AI_TOTAL_BUDGET - (time.time() - t0)

    def _ok(t):
        if not json_mode:
            return True
        d, _e = _tds_ai_json(t)
        return isinstance(d, dict)

    # ---- ١) جوجل ----
    key = gemini_key()
    if key:
        _d = {}
        try:
            avail = ask_model_list(key, _d)
        except Exception:
            avail = []
        # مشكلة مفتاح في قايمة الموديلات؟ رسالة المفتاح فورًا بدل ما نبعت ندالات بأسماء ثابتة
        _lc = str(_d.get("list_code") or "")
        if _lc in ("HTTP 400", "HTTP 401", "HTTP 403"):
            return None, _ask_err_msg(int(_lc.split()[-1])), "", "جوجل", _lc
        def _gbody(_json, _think):
            _b = {"contents": [{"role": "user", "parts": [{"text": prompt}]}],
                  "generationConfig": {"temperature": temperature, "maxOutputTokens": max_tokens}}
            if _json:
                _b["generationConfig"]["responseMimeType"] = "application/json"
            if _think:
                # إطفاء «التفكير» عشان مياكلش ميزانية الرد (موديلات ٢.٥+)
                _b["generationConfig"]["thinkingConfig"] = {"thinkingBudget": 0}
            return _b

        # بنجرب: تفكير مقفول، وبعدها من غير التفكير، وفي وضع JSON نجرب كمان من غير responseMimeType
        variants = ([_gbody(True, True), _gbody(True, False), _gbody(False, False)] if json_mode
                    else [_gbody(False, True), _gbody(False, False)])
        for model in (_gemini_order(avail)[:max(2, int(max_models or 3))] if avail else []):
            if _time_left() <= 3:
                break
            for _vi, body in enumerate(variants):
                if _time_left() <= 3:
                    break
                for attempt in (0, 1):
                    try:
                        res = _gemini_call(model, key, body, per)
                    except urllib.error.HTTPError as e:
                        code = int(getattr(e, "code", 0) or 0)
                        tried.append("جوجل/%s (HTTP %s)" % (model, code))
                        if code in (401, 403):
                            return None, _ask_err_msg(code), model, "جوجل", " · ".join(tried[-3:])
                        if code == 400 and _vi + 1 < len(variants):
                            break            # جرّب الشكل اللي بعده (من غير thinking/json)
                        if attempt == 0 and code in (429, 500, 502, 503, 504) and _time_left() > 3:
                            time.sleep(_retry_wait(e))
                            continue
                        break
                    except Exception:
                        tried.append("جوجل/%s (timeout)" % model)
                        if attempt == 0 and _time_left() > 3:
                            continue
                        break
                    _t = _gemini_text(res)
                    if _t and _ok(_t):
                        st.session_state["ask_model_ok"] = model
                        return (_t if json_mode else _clean_answer(_t)), "", model, "جوجل", ""
                    tried.append("جوجل/%s (%s)" % (model, "رد مش JSON" if _t else "رد فاضي"))
                    break

    # ---- ٢) Groq ----
    gk = groq_key()
    if gk:
        _gd = {}
        _gm = _groq_order(groq_models(gk, _gd))[:max(1, int(max_groq or 2))]
        if not _gm:
            tried.append("Groq (مفيش موديلات %s)" % (_gd.get("groq_list_code") or ""))
        for model in _gm:
            gbody = {"model": model, "messages": [{"role": "user", "content": prompt}],
                     "temperature": temperature, "max_tokens": max_tokens}
            if json_mode:
                gbody["response_format"] = {"type": "json_object"}
            if _time_left() <= 3:
                break
            _res, _code = None, 0
            for _att in (0, 1):
                try:
                    _res = _groq_call(model, gk, gbody, per)
                    _code = 200
                    break
                except urllib.error.HTTPError as e:
                    _code = int(getattr(e, "code", 0) or 0)
                    if _att == 0 and _code in (429, 500, 502, 503, 504) and _time_left() > 3:
                        time.sleep(_retry_wait(e))
                        continue
                    break
                except Exception:
                    _code = 0
                    if _att == 0 and _time_left() > 3:
                        continue
                    break
            if _code != 200:
                tried.append("Groq/%s (%s)" % (model, ("HTTP %s" % _code) if _code else "timeout"))
                continue
            _t = _groq_text(_res)
            if _t and _ok(_t):
                return (_t if json_mode else _clean_answer(_t)), "", model, "Groq", ""
            tried.append("Groq/%s (%s)" % (model, "رد مش JSON" if _t else "رد فاضي"))

    # ---- ٣) OpenRouter (الموديلات المجانية بس) ----
    ok_ = openrouter_key()
    if ok_:
        _od = {}
        _om = _openrouter_order(openrouter_models(ok_, _od))[:max(1, int(max_or or 2))]
        if not _om:
            tried.append("OpenRouter (مفيش موديل :free %s)" % (_od.get("openrouter_list_code") or ""))
        for model in _om:
            for _with_fmt in ((True, False) if json_mode else (False,)):
                obody = {"model": model, "messages": [{"role": "user", "content": prompt}],
                         "temperature": temperature, "max_tokens": max_tokens}
                if _with_fmt:
                    obody["response_format"] = {"type": "json_object"}
                if _time_left() <= 3:
                    break
                try:
                    res = _openrouter_call(model, ok_, obody, per)
                except urllib.error.HTTPError as e:
                    code = int(getattr(e, "code", 0) or 0)
                    # بعض موديلات :free بترفض response_format بـ400 — بنعيد من غيره
                    if _with_fmt and code == 400:
                        continue
                    if code in (429, 500, 502, 503, 504) and _time_left() > 3:
                        time.sleep(_retry_wait(e))
                        try:
                            res = _openrouter_call(model, ok_, obody, per)
                        except Exception:
                            tried.append("OpenRouter/%s (HTTP %s)" % (model, code))
                            break
                    else:
                        tried.append("OpenRouter/%s (HTTP %s)" % (model, code))
                        break
                except Exception:
                    tried.append("OpenRouter/%s (timeout)" % model)
                    break
                _t = _groq_text(res)
                if _t and _ok(_t):
                    return (_t if json_mode else _clean_answer(_t)), "", model, "OpenRouter", ""
                tried.append("OpenRouter/%s (%s)" % (model, "رد مش JSON" if _t else "رد فاضي"))
                break

    if not (key or groq_key() or openrouter_key()):
        return (None, "مفيش مفتاح ذكاء اصطناعي متظبط عند المسؤول — محتاج GEMINI_API_KEY أو "
                      "GROQ_API_KEY أو OPENROUTER_API_KEY في Secrets.", "", "", "")
    return (None, "خدمة الذكاء الاصطناعي مش ردّت دلوقتي — جرّب تاني بعد شوية.",
            "", "", " · ".join(tried[-6:]))


def _gemini_answer(prompt, temperature=0.3, max_tokens=900, timeout=None, json_mode=False,
                   max_models=4):
    """متوافق مع النداءات القديمة — بقت بتمر على _ai_answer (جوجل ثم Groq)."""
    text, err, model, prov, det = _ai_answer(prompt, temperature=temperature, max_tokens=max_tokens,
                                             timeout=timeout, json_mode=json_mode,
                                             max_models=max_models)
    return text, err, model, (det or prov)


def gemini_ask(question, ctx):
    """(نص الإجابة, رسالة خطأ). الموديلات بتيجي من قايمة جوجل بس — مفيش أسماء مخترعة."""
    prompt = ("أنت مساعد فني لمصنع حقن بلاستيك. جاوب بالعربي المصري، بجمل قصيرة عملية.\n"
              "اعتمد على بيانات المصنع والمراجع الفنية اللي تحت بس. لو الإجابة مش موجودة فيهم، قول "
              "«مش موجود في داتا المصنع» واقترح أقرب حاجة موجودة. متخترعش أرقام.\n"
              "الأكواد والوحدات بالإنجليزي زي ما هي.\n"
              "ممنوع تذكر مصدر أو اسم ملف أو رقم صفحة أو مرجع في الإجابة — الإجابة من غير مصادر.\n\n"
              "بيانات المصنع:\n" + ctx + "\n\nالسؤال: " + question)
    ph = st.empty()
    ph.info("بيسأل…")
    try:
        text, err, model, prov, det = _ai_answer(prompt, temperature=0.2, max_tokens=1500,
                                                 timeout=AI_MODEL_TIMEOUT, max_models=4)
    finally:
        ph.empty()
    st.session_state["ask_diag"] = {"provider": prov or "—", "model": model or "—",
                                    "answer_code": (det or ("200" if text else "مفيش رد")),
                                    "answer_ms": 0}
    if err:
        return None, err
    return text, ""


def ask_selftest():
    """اختبار اتصال للمسؤول: وقت الرد، كود HTTP، عدد الموديلات، الموديل المختار، ووقت الإجابة."""
    key = gemini_key()
    d = {}
    if not key:
        return {"err": "المفتاح مش متظبط"}
    names = ask_model_list(key, d)
    d["models_n"] = len(names)
    if not names:
        d["model"] = "مفيش"
        d["call_code"] = "مفيش قايمة موديلات (%s)" % (d.get("list_code") or "خطأ")
        d["call_ms"] = 0
        return d
    model = st.session_state.get("ask_model_ok") or (names[0] if names else "")
    d["model"] = model
    body = {"contents": [{"role": "user", "parts": [{"text": "قل: تمام"}]}],
            "generationConfig": {"temperature": 0, "maxOutputTokens": 8}}
    _t1 = time.time()
    try:
        _gemini_call(model, key, body, ASK_CALL_TIMEOUT)
        d["call_code"] = "200"
    except urllib.error.HTTPError as e:
        d["call_code"] = "HTTP %s" % getattr(e, "code", "")
    except Exception as e:
        d["call_code"] = type(e).__name__ or "خطأ شبكة"
    d["call_ms"] = _ms(_t1)
    return d


def _ask_diag_box():
    """للمسؤول بس: expander مقفول فيه زر اختبار الاتصال ونتايجه."""
    if not is_admin():
        return
    with st.expander("تشخيص الاتصال"):
        st.caption("للمسؤول — بيقيس الاتصال بخدمة الذكاء الاصطناعي ويوري السبب الحقيقي.")
        if st.button("اختبار الاتصال", key="ask_diag_go", width="stretch"):
            with st.spinner("بيختبر الاتصال…"):
                st.session_state["ask_diag_res"] = ask_selftest()
        _r = st.session_state.get("ask_diag_res")
        if not _r:
            return
        if _r.get("err"):
            st.markdown('<div class="info">%s</div>' % esc(_r["err"]), unsafe_allow_html=True)
            return
        _rows = [("قايمة الموديلات", "%s مللي — %s%s" % (_r.get("list_ms", 0), _r.get("list_code", ""),
                                                        " (من الكاش)" if _r.get("cached") else "")),
                 ("عدد الموديلات", "%s — منها %s بـ generateContent" % (_r.get("total", 0), _r.get("gen", 0))),
                 ("الموديل المختار", _r.get("model") or "مفيش"),
                 ("المزوّد", _r.get("provider") or "جوجل"),
                 ("مزوّدين متاحين", "جوجل" + (" · Groq" if groq_key() else "")
                  + (" · OpenRouter" if openrouter_key() else ""))]
        if _r.get("discovery_failed"):
            _rows.append(("ملاحظة", "قايمة جوجل مش رجعت (%s) — اتجربت أسماء موثّقة بالترتيب"
                          % (_r.get("list_code") or "خطأ")))
        elif _r.get("list_err"):
            _rows.append(("ملاحظة", "قايمة الموديلات مش رجعت (%s) — مفيش نداء إجابة اتبعت"
                          % (_r.get("list_code") or "خطأ")))
        _rows.append(("نداء الإجابة", "%s مللي — %s" % (_r.get("call_ms", 0), _r.get("call_code", ""))))
        st.markdown('<div class="info">%s</div>' % "<br>".join(
            "<b>%s:</b> %s" % (esc(a), esc(str(b))) for a, b in _rows), unsafe_allow_html=True)


def _short_q(s, n=26):
    s = str(s).strip()
    return s if len(s) <= n else s[:n].rstrip() + "…"


ASK_SAMPLES = ["إعداد ماكينة 34 على اسطمبة B240521 إيه؟",
               "الخامة اللي بتتخدم على اسطمبة MGC30031501 إيه؟",
               "تعليمات تشغيل ماكينة IN 12؟"]


# ---------------------------------------------- ذكاء اصطناعي لبرّه داتا المصنع
EXT_TIMEOUT = 30
EXT_MAX_Q = 20


def ext_model():
    """اسم الموديل اللي المستخدم حاطه في GEMINI_MODEL (فاضي لو مش محدد).
    مفيش اسم افتراضي هنا — الاسم لازم ييجي من قايمة جوجل نفسها."""
    return str(_secret("GEMINI_MODEL") or "").strip()


def ext_ai_ask(question):
    """سؤال لأداة ذكاء اصطناعي خارجية — بيتبعت السؤال بس، مفيش أي داتا مصنع.
    بيرجع (نص الإجابة, رسالة الخطأ, الموديل)."""
    key = gemini_key()
    if not key:
        return None, "المفتاح مش متظبط", ""
    _d = {}
    avail = ask_model_list(key, _d)
    want = ext_model()
    if not avail:
        return None, _ask_no_list_msg(_d), want
    if want and want in avail:
        model = want
        st.session_state.pop("ext_model_note", None)
    else:
        model = avail[0]
        if want:
            st.session_state["ext_model_note"] = (
                "الموديل %s اللي في GEMINI_MODEL مش متاح للمفتاح — استخدمت %s." % (want, model))
        else:
            st.session_state.pop("ext_model_note", None)
    prompt = ("جاوب على السؤال ده بالعربي المصري، بجمل قصيرة عملية ومباشرة. "
              "لو مش متأكد قول إنك مش متأكد. الأكواد والأرقام والوحدات بالإنجليزي زي ما هي.\n\n"
              "السؤال: " + question)
    body = {"contents": [{"role": "user", "parts": [{"text": prompt}]}],
            "generationConfig": {"temperature": 0.3, "maxOutputTokens": 800}}
    try:
        res = _gemini_call(model, key, body, EXT_TIMEOUT)
    except urllib.error.HTTPError as e:
        code = getattr(e, "code", "")
        if code in (400, 401, 403):
            return None, "المفتاح مرفوض أو مش مفعّل (HTTP %s) — راجع GEMINI_API_KEY في Secrets." % code, model
        if code == 429:
            return None, "الخدمة مشغولة أو الحد اليومي خلص (429). جرّب بعد شوية.", model
        if code == 404:
            return None, "الموديل مش متاح للحساب.", model
        if code in (500, 502, 503, 504):
            return None, "الخدمة مشغولة دلوقتي (%s) — جرّب تاني بعد شوية." % code, model
        return None, "خدمة الذكاء رجّعت خطأ (HTTP %s). جرّب تاني بعد شوية." % code, model
    except Exception:
        return None, ASK_SLOW_MSG, model
    try:
        cands = res.get("candidates") or []
        parts = ((cands[0].get("content") or {}).get("parts") or []) if cands else []
        text = "\n".join(p.get("text", "") for p in parts if isinstance(p, dict)).strip()
    except Exception:
        text = ""
    if not text:
        return None, "الخدمة ردّت من غير نص. جرّب سؤال تاني.", model
    return text, None, model


def ext_ai_box(default_q="", prefix="ext"):
    """كارت «اسأل الذكاء» — لأسئلة برّه داتا المصنع. السؤال بس اللي بيتبعت."""
    _has = bool(gemini_key())
    _n = int(st.session_state.get("ext_n") or 0)
    _left = max(0, EXT_MAX_Q - _n)
    st.markdown('<div class="sec">مش لاقيها في داتا المصنع؟</div>', unsafe_allow_html=True)
    st.caption("اسأل أداة ذكاء اصطناعي مجانية. اللي بيتبعت هو السؤال بس — مفيش أي داتا مصنع ولا أكواد "
               "ولا أسماء ماكينات. (%d من %d فاضلين في الجلسة)" % (_left, EXT_MAX_Q))
    if not _has:
        st.markdown('<div class="warnbox">محتاج تضيف <b dir="ltr">GEMINI_API_KEY</b> في Secrets عشان '
                    'الزرار يشتغل. باقي التطبيق شغال عادي.</div>', unsafe_allow_html=True)
    _q = st.text_input("سؤالك للذكاء الاصطناعي", value=default_q, key=prefix + "_q",
                       placeholder="مثال: يعني إيه masterbatch في حقن البلاستيك؟")
    _dis = (not _has) or _left <= 0
    if st.button("اسأل الذكاء (من برّه داتا المصنع)", key=prefix + "_go", width="stretch", disabled=_dis):
        if not (_q or "").strip():
            st.error("اكتب سؤال الأول.")
        else:
            with st.spinner("بيسأل… (لحد 30 ثانية)"):
                _ans, _err, _mdl = ext_ai_ask(_q.strip())
            st.session_state["ext_n"] = _n + 1
            st.session_state["ext_last"] = {"q": _q.strip(), "a": _ans, "e": _err, "m": _mdl}
    if _left <= 0 and _has:
        st.markdown('<div class="info">خلصت الـ20 سؤال بتوع الجلسة. اعمل Refresh للصفحة لو محتاج تبدأ من جديد.</div>',
                    unsafe_allow_html=True)
    if st.session_state.get("ext_model_note"):
        st.caption(st.session_state["ext_model_note"])
    _last = st.session_state.get("ext_last") or {}
    if _last.get("e"):
        st.error(_last["e"])
    elif _last.get("a"):
        st.markdown(
            '<div class="extcard"><div class="exthead"><b>إجابة من برّه داتا المصنع</b>'
            '<span class="chip warn">من برة داتا المصنع</span></div>'
            '<div class="extq">السؤال اللي اتبعت: <b>%s</b></div>'
            '<div class="exta">%s</div>'
            '<div class="extfoot">الإجابة دي من موديل ذكاء اصطناعي خارجي (%s) — مش من بيانات المصنع، '
            'راجعها قبل ما تستخدمها.</div></div>' % (esc(_last.get("q", "")), esc(_last.get("a", "")),
                                                      esc(_last.get("m", ""))),
            unsafe_allow_html=True)


def render_ask(data, links):
    st.markdown('<div class="rec-title">%sاسأل عن المصنع</div>' % _svg("ask", 18), unsafe_allow_html=True)
    st.caption("اسأل بالعربي المصري عن أي ماكينة أو اسطمبة أو جزء أو خامة أو إعداد أو عيب حقن — "
               "الجواب من داتا المصنع والكورس والملفات اللي في الريبو.")
    if not ai_any_key():
        st.markdown('<div class="warnbox">الذكاء الاصطناعي مش متظبط عند المسؤول — محتاج مفتاح واحد '
                    'على الأقل: <b dir="ltr">GEMINI_API_KEY</b> أو <b dir="ltr">GROQ_API_KEY</b> '
                    'أو <b dir="ltr">OPENROUTER_API_KEY</b> في إعدادات التطبيق (Secrets). '
                    'البحث والقوايم وكل حاجة تانية شغالة عادي.</div>', unsafe_allow_html=True)
        _ask_diag_box()
        ext_ai_box(prefix="ext_ask")
        return
    if "ask_q" not in st.session_state:
        st.session_state["ask_q"] = ""
    st.caption("جرّب:")
    for _i, _smp in enumerate(ASK_SAMPLES):
        if st.button(_short_q(_smp, 34), key="ask_smp_%d" % _i, width="stretch"):
            st.session_state["ask_q"] = _smp
            st.rerun()
    q = st.text_input("سؤالك", key="ask_q", placeholder="مثال: إعداد ماكينة 34 على اسطمبة B240521 إيه؟")
    if st.button("اسأل", key="ask_go", width="stretch", type="primary"):
        if not (q or "").strip():
            st.error("اكتب سؤال الأول.")
        else:
            with st.spinner("بيسأل…"):
                ctx, used = ask_context(data, links, q)
                ans, err = gemini_ask(q.strip(), ctx)
            st.session_state["ask_used"] = used
            st.session_state["ask_ans"] = ans
            st.session_state["ask_err"] = err
    if st.session_state.get("ask_err"):
        st.error(st.session_state["ask_err"])
    if st.session_state.get("ask_ans"):
        st.markdown('<div class="sec">الإجابة</div>', unsafe_allow_html=True)
        _ans = _clean_answer(st.session_state["ask_ans"])
        for _para in str(_ans).split("\n"):
            if _para.strip():
                st.markdown('<div class="info" style="white-space:pre-wrap">%s</div>' % esc(_para),
                            unsafe_allow_html=True)
        st.caption("الإجابة من موديل ذكاء اصطناعي على داتا المصنع والكورس والملفات — راجع الأرقام قبل ما تعتمد عليها.")
    _ask_diag_box()
    ext_ai_box(prefix="ext_ask")


# ------------------------------------------------------------------ list views
def filter_rows(rows, keys, q):
    qn = norm(q)
    if not qn:
        return rows
    return [r for r in rows if qn in blob_of(r, keys)]


def view_machines(data, links):
    """قايمة الماكينات: كارت لكل ماكينة، وجنبه «⋯» فيه اعتماد · مسح · تعديل."""
    q = st.text_input("تصفية", key="f_mach", placeholder="اكتب موديل أو مكان أو حالة", label_visibility="collapsed")
    rows = filter_rows(data["machines"], ["machine_no", "model", "place", "status", "serial"], q)
    rows = sorted(rows, key=_machine_sort_key)
    st.markdown('<p class="pdesc">%d ماكينة — دوس على رقم الماكينة يفتح كل بياناتها، و«⋯» '
                'فيه اعتماد · مسح · تعديل.</p>' % len(rows), unsafe_allow_html=True)
    for i, m in enumerate(rows):
        label = "%s — %s · %s طن" % (m.get("machine_no", ""), m.get("model", "غير مسجل"),
                                     m.get("clamp_ton", "?"))
        _ch = [(m.get("status", "") or "غير مسجل", "status")]
        if m.get("place"):
            _ch.append((m.get("place", ""), ""))
        _ch.append((txt(m.get("approve_status", "")) or "غير معتمد", "status"))
        row_act(label, "machine", m.get("machine_no", ""), "vm_%s_%d" % (str(m.get("_row")), i),
                m, chips=_ch)
    _machines_export()


def view_molds(data, links):
    q = st.text_input("تصفية", key="f_mold", placeholder="اكتب كود اسطمبة أو عميل", label_visibility="collapsed")
    rows = filter_rows(data["molds"], ["mold_code", "client"], q)
    st.markdown('<p class="pdesc">%d اسطمبة — دوس على أي كارت يفتح كل بياناتها.</p>' % len(rows),
                unsafe_allow_html=True)
    _cards = ['<div class="mgrid">']
    for m in rows:
        _code = str(m.get("mold_code", "") or "")
        _parts = len(links["parts_by_mold"].get(code_key(_code), []))
        _ready = _mold_ready(data, _code)
        _cls = "ok" if _ready else "warn"
        _cards.append('<a class="mcard" href="?r=mold:%s"><div class="mhead"><div>'
                      '<h2 class="mcode" dir="ltr">%s</h2><div class="lsub">%s</div></div>'
                      '<span class="chip %s">%s</span></div>'
                      '<div class="spgrid"><div><div class="sk">الأجزاء</div><div class="sv">%d</div></div>'
                      '<div><div class="sk">العميل</div><div class="sv">%s</div></div></div></a>'
                      % (_qurl(_code), esc(_code), esc(str(m.get("client", "") or "غير مسجل")), _cls,
                         "جاهزة" if _ready else "ناقصة", _parts, esc(str(m.get("client", "") or "غير مسجل"))))
    _cards.append('</div>')
    st.markdown("".join(_cards), unsafe_allow_html=True)


def _mb_of(links, resin_code):
    """كود الماستر باتش من جدول الخامات لكود الخامة."""
    rows = links["resins_by_code"].get(code_key(resin_code), [])
    codes = []
    for r in rows:
        v = txt(r.get("mb_code", "")).strip()
        if v and norm(v) not in [norm(x) for x in codes]:
            codes.append(v)
    if not codes:
        return "", len(rows)
    if len(codes) > 1:
        return codes[0] + " (+%d)" % (len(codes) - 1), len(rows)
    return codes[0], len(rows)


def view_parts(data, links):
    """BOM التشغيل: أسماء العملاء بس، وبيانات كل عميل تفتح لما تدوس على اسمه."""
    st.button("إضافة اسطمبة جديدة", key="parts_newmold", width="stretch",
              on_click=go_page, args=("newmold", None))
    st.caption("تسجيل الاسطمبة من هنا بيكمّل على طول لمواصفاتها الفنية وخامتها والـsetting sheet.")
    q = st.text_input("تصفية", key="f_part", placeholder="اكتب كود منتج أو اسم جزء أو عميل أو كود خامة",
                      label_visibility="collapsed")
    rows = filter_rows(data.get("parts") or [], ["part_code", "part_name", "client", "mold_code", "resin_code"], q)
    st.caption("%d جزء — كود الماستر باتش بيتجاب من جدول الخامات بكود الخامة." % len(rows))
    if not rows:
        st.markdown('<div class="info">مفيش جزء مطابق.</div>', unsafe_allow_html=True)
        return
    groups = {}
    for p in rows:
        c = txt(p.get("client", "")).strip() or "بدون عميل"
        groups.setdefault(c, []).append(p)
    order = sorted(groups, key=lambda k: (k == "بدون عميل", -len(groups[k]), k))
    head = ("العميل", "كود المنتج", "وصف المنتج", "كود الاسطمبة", "كود الخامة", "كود الماستر باتش")
    n = 0
    st.caption("دوس على اسم العميل تفتح بياناته. كل العملاء مقفولين في الأول.")
    for cname in order:
        items = groups[cname]
        with st.expander("%s (%d)" % (cname, len(items)), expanded=False):
            trs = []
            for p in items:
                mb, _n = _mb_of(links, p.get("resin_code", ""))
                mb = txt(p.get("mb_code", "")).strip() or mb
                cells = [txt(p.get("client", "")).strip() or "بدون عميل", p.get("part_code", ""),
                         p.get("part_name", ""), p.get("mold_code", ""), p.get("resin_code", ""), mb or "غير مسجل"]
                trs.append("<tr>%s</tr>" % "".join('<td dir="ltr" style="text-align:right">%s</td>' % esc(c) for c in cells))
            cols = '<colgroup>%s</colgroup>' % "".join('<col style="width:%s">' % w
                                                         for w in ("11%", "19%", "26%", "15%", "13%", "16%"))
            st.markdown('<div class="pt-wrap"><table class="pt six">%s<thead><tr>%s</tr></thead><tbody>%s</tbody></table></div>'
                        % (cols, "".join("<th>%s</th>" % esc(h) for h in head), "".join(trs)), unsafe_allow_html=True)
            for p in items[:80]:
                n += 1
                _pk = p.get("part_code", "") + "|" + str(p.get("_row"))
                row_act(" %s — %s" % (p.get("part_code", ""), p.get("part_name", "غير مسجل") or "غير مسجل"),
                        "part", _pk, "lp_%s_%d" % (str(p.get("_row")), n), p)
            if len(items) > 80:
                st.caption("معروض أول 80 من %d." % len(items))


def setup_client(data, s):
    """عميل الإعداد: من الشيت، وإلا من المنتج، وإلا من الاسطمبة، وإلا «غير مسجل»."""
    c = txt(s.get("client", "")).strip()
    if c:
        return c
    pid = code_key(s.get("product_id", ""))
    if pid:
        for p in data.get("parts") or []:
            if code_key(p.get("part_code", "")) == pid and txt(p.get("client", "")).strip():
                return txt(p.get("client", "")).strip()
    mid = code_key(s.get("mold_id", ""))
    if mid:
        for p in data.get("parts") or []:
            if code_key(p.get("mold_code", "")) == mid and txt(p.get("client", "")).strip():
                return txt(p.get("client", "")).strip()
        for m in data.get("molds") or []:
            if code_key(m.get("mold_code", "")) == mid and txt(m.get("client", "")).strip():
                return txt(m.get("client", "")).strip()
        mc = (data.get("mold_clients") or {}).get(mid, "")
        if mc:
            return mc
    return "غير مسجل"


def materials_by_client(data):
    """كود الخامة → العملاء اللي بيستخدموها. المصدر: شيت الأجزاء (Main Data) + إعدادات التشغيل."""
    rel = {}
    for p in data.get("parts") or []:
        code = txt(p.get("resin_code", "")).strip()
        if not code:
            continue
        d = rel.setdefault(code_key(code), {"code": code, "clients": {}})
        c = txt(p.get("client", "")).strip()
        if c:
            d["clients"][norm(c)] = c
    for s in data.get("setups") or []:
        code = txt(s.get("material_id", "")).strip()
        if not code:
            continue
        d = rel.setdefault(code_key(code), {"code": code, "clients": {}})
        c = setup_client(data, s)
        if c and c != "غير مسجل":
            d["clients"][norm(c)] = c
    return rel


def view_resins(data, links):
    """الخامات متصنفة بالعميل: تحت كل عميل أكواد الخامة اللي عنده."""
    st.caption("الخامات متصنفة بالعميل. العميل بيتحدد من الأجزاء (Main Data) ومن إعدادات التشغيل المسجلة. "
               "أي خامة مفيش عليها عميل بتظهر تحت «بدون عميل».")
    q = st.text_input("تصفية", key="f_res", placeholder="اكتب كود خامة أو نوع أو كود خلطة", label_visibility="collapsed")
    rel = materials_by_client(data)
    by_code = {}
    for r in data.get("resins") or []:
        by_code.setdefault(code_key(r.get("resin_code", "")), []).append(r)
    qn = norm(q or "")

    def _hit(code, rows):
        if not qn:
            return True
        return qn in norm(" ".join([str(code)]
                                   + [str(x.get("resin_type", "")) for x in rows]
                                   + [str(x.get("mix_code", "")) for x in rows]
                                   + [str(x.get("resin_desc", "")) for x in rows]
                                   + [str(x.get("supplier", "")) for x in rows]))

    groups = {}
    unattr = []
    for k, info in rel.items():
        rows = by_code.get(k, [])
        if not _hit(info["code"], rows):
            continue
        if not info["clients"]:
            unattr.append((info["code"], rows))
            continue
        for ck, cname in info["clients"].items():
            groups.setdefault(ck, {"name": cname, "items": []})["items"].append((info["code"], rows))
    for k, rows in by_code.items():
        if k in rel:
            continue
        code = rows[0].get("resin_code", "")
        if _hit(code, rows):
            unattr.append((code, rows))

    _all = set(rel) | set(by_code)
    _attributed = set(code_key(code) for g in groups.values() for code, _r in g["items"])
    _not_in_tbl = len([k for k in _all if k not in by_code])
    st.caption("%s%d كود خامة إجمالي (منهم %d في جدول الخامات و%d مستخدم في الشيتات بس) — "
               "%d متصنف على عميل في %d عميل، و%d بدون عميل."
               % (("نتيجة التصفية: " if qn else ""), len(_all), len(by_code), _not_in_tbl,
                  len(_attributed), len(groups), len(_all) - len(_attributed)))
    for ck in sorted(groups, key=lambda x: groups[x]["name"]):
        g = groups[ck]
        with st.expander("%s — %d كود خامة" % (g["name"], len(g["items"])), expanded=len(groups) == 1):
            for i, (code, rows) in enumerate(g["items"]):
                if rows:
                    r = rows[0]
                    label = " %s — %s" % (r.get("resin_code", code), r.get("resin_type", "غير مسجل"))
                    label += (" · %d خلطة" % len(rows)) if len(rows) > 1 else (" · خلطة %s" % r.get("mix_code", ""))
                    row_act(label, "resin", resin_key(r), "lr_%s_%d" % (code_key(code)[:10], i), r)
                else:
                    st.markdown('<div class="warnbox">كود الخامة <b dir="ltr">%s</b> مستخدم في الشيتات بس مش مسجل '
                                'في جدول الخامات.</div>' % esc(code), unsafe_allow_html=True)
    if unattr:
        with st.expander("بدون عميل — %d كود خامة" % len(unattr), expanded=not groups):
            st.caption("أكواد الخامة دي موجودة في جدول الخامات، بس مفيش جزء ولا إعداد تشغيل بيربطها بعميل.")
            for i, (code, rows) in enumerate(unattr):
                if rows:
                    r = rows[0]
                    label = " %s — %s" % (r.get("resin_code", code), r.get("resin_type", "غير مسجل"))
                    label += (" · %d خلطة" % len(rows)) if len(rows) > 1 else (" · خلطة %s" % r.get("mix_code", ""))
                    row_act(label, "resin", resin_key(r), "lu_%s_%d" % (code_key(code)[:10], i), r)
                else:
                    st.markdown('<div class="info">%s</div>' % esc(code), unsafe_allow_html=True)


def view_mixes(data, links):
    q = st.text_input("تصفية", key="f_mix", placeholder="اكتب كود خلطة أو كود خامة", label_visibility="collapsed")
    rows = filter_rows(data["mixes"], ["mix_code", "resin_code", "resin_type", "mb_code", "mb_color"], q)
    st.caption("%d خلطة" % len(rows))
    for i, x in enumerate(rows):
        label = " %s — %s · %s" % (x.get("mix_code", ""), x.get("resin_code", "غير مسجل"), x.get("resin_type", ""))
        row_act(label, "mix", x.get("mix_code", ""), "lx_%s_%d" % (str(x.get("mix_code", "")), i), x)



# ================================================================== إدخال من الموبايل
# تسجيل اسطمبة جديدة + عمل setting sheet من الموبايل. الحفظ معزول في Store عشان يتبدل بسهولة.
STORE_DEFAULT = "app_store.json"
# رسالة واحدة للحفظ لما القراءة تفشل — مفيش كتابة خالص في الحالة دي
STORE_READ_MSG = "مش قادر أقرا المخزن، حاول تاني"


def empty_data():
    """داتا فاضية: الصفحات تشتغل حتى لو ملف الاكسل مش موجود."""
    return {"machines": [], "molds": [], "parts": [], "resins": [], "mixes": [], "sops": [], "setups": [],
            "settings_state": {}, "review_flags": [], "source_file": "", "built_at": ""}


_DROPPED = {}


def _ascii_only(v):
    """يسيب اللي بيشتغل في عنوان URL و header بس (ASCII مطبوع)، ويرجّع (النضيف, الحروف اللي اتشالت)."""
    kept, dropped = [], []
    for ch in str(v):
        if "\x20" <= ch <= "\x7e":
            kept.append(ch)
        else:
            dropped.append(ch)
    return "".join(kept).strip(), dropped


def _secret(key, default=""):
    try:
        v = st.secrets[key]
    except Exception:
        v = default
    if v is None:
        return default
    # أي إعداد بيدخل في طلب GitHub لازم يبقى ASCII، وإلا الطلب نفسه بيفشل قبل ما يوصل
    if str(key).startswith("GH_"):
        clean, dropped = _ascii_only(v)
        if dropped:
            _DROPPED[key] = " ".join("U+%04X" % ord(c) for c in dict.fromkeys(dropped))
        return clean
    return str(v).strip()


def dropped_secret_chars():
    """الحروف اللي اتشالت من إعدادات GitHub — للتشخيص بس."""
    return dict(_DROPPED)


def app_password():
    """كلمة سر المسؤول من secrets. فاضية = كل الحفظ مقفول."""
    return _secret("APP_PASSWORD")


APP_PW_MISSING = "APP_PASSWORD مش متظبط في Secrets — صلاحيات المسؤول مقفولة لحد ما يتظبط"


def is_admin():
    """المسؤول: لازم APP_PASSWORD متظبط + دخول صح. من غير السر، مفيش مسؤول خالص."""
    if not app_password():
        return False
    return bool(st.session_state.get("admin_ok"))



def admin_gate(prefix="g", title="الصفحة دي للمسؤول بس"):
    """بوابة صفحات الكتابة. True = كمّل، False = مفيش أي خانة كتابة في الصفحة.
    لو APP_PASSWORD مش متظبط في Secrets، الصلاحيات مقفولة (مش مفتوحة)."""
    if not app_password():
        st.markdown('<div class="warnbox">%s</div>' % esc(APP_PW_MISSING), unsafe_allow_html=True)
        return False
    if st.session_state.get("admin_ok"):
        return True
    st.markdown('<div class="rec-title">%s</div>' % esc(title), unsafe_allow_html=True)
    st.caption("الصفحة دي للمسؤول بس. اكتب كلمة السر عشان تفتح.")
    pw = st.text_input("كلمة السر", type="password", key=prefix + "_pw")
    if st.button("دخول", key=prefix + "_go", width="stretch"):
        if pw and pw == app_password():
            st.session_state["admin_ok"] = True
            st.rerun()
        else:
            st.error("كلمة السر غلط.")
    return False


def admin_login_box():
    """صندوق دخول/خروج المسؤول في آخر الصفحة الرئيسية."""
    if not app_password():
        return
    with st.expander("دخول المسؤول"):
        if st.session_state.get("admin_ok"):
            st.caption("انت داخل كمسؤول — تقدر تعتمد، ترجّع المعتمد لتجريبي، وتعدّل على أي إعداد محفوظ.")
            if st.button("خروج", key="admin_out", width="stretch"):
                st.session_state.pop("admin_ok", None)
                st.session_state["page"] = ""
                st.rerun()
            return
        pw = st.text_input("كلمة السر", type="password", key="admin_pw_home")
        if st.button("دخول", key="admin_go_home", width="stretch"):
            if pw and pw == app_password():
                st.session_state["admin_ok"] = True
                st.rerun()
            else:
                st.error("كلمة السر غلط.")


def _ghp(path):
    """مسار الملف في الريبو — لازم يتشفّر، لأن أسماء الإعدادات فيها مسافات."""
    return urllib.parse.quote(str(path), safe="/")


@st.cache_data(ttl=3600, show_spinner=False)
def _repo_image_cached(repo, path, branch, _tok_sig, _token):
    """صورة واحدة من الريبو — متخزنة، فالسجل اللي فيه 14 صورة مش بيعمل 14 رحلة كل مرة."""
    try:
        code, res = _gh("GET", "https://api.github.com/repos/%s/contents/%s?ref=%s"
                        % (repo, _ghp(path), branch), _token)
        if code == 200 and isinstance(res, dict) and res.get("content"):
            return base64.b64decode(res["content"])
    except Exception:
        return None
    return None


def _gh(method, url, token, payload=None):
    """طلب واحد لـ GitHub API بـ urllib (من غير مكتبات زيادة). بيرجع (status, json)."""
    # أي حرف مش ASCII في العنوان (زي علامة اتجاه مخفية جوه اسم الريبو) بيوقف urllib
    url = "".join(ch for ch in str(url) if " " <= ch <= "~")
    url = urllib.parse.quote(url, safe=":/?#[]@!$&'()*+,;=%")
    req = urllib.request.Request(url, method=method)
    req.add_header("Authorization", "Bearer " + token)
    req.add_header("Accept", "application/vnd.github+json")
    req.add_header("X-GitHub-Api-Version", "2022-11-28")
    req.add_header("User-Agent", "factory-app")
    body = None
    if payload is not None:
        body = json.dumps(payload).encode("utf-8")
        req.add_header("Content-Type", "application/json")
    try:
        with urllib.request.urlopen(req, data=body, timeout=25) as r:
            raw = r.read().decode("utf-8") or "{}"
            _LAST_GH.update({"status": r.status, "message": "ok"})
            return r.status, json.loads(raw)
    except urllib.error.HTTPError as e:
        try:
            res = json.loads(e.read().decode("utf-8") or "{}")
        except Exception:
            res = {}
        _LAST_GH.update({"status": e.code, "message": (res.get("message") or "")})
        return e.code, res
    except UnicodeEncodeError as e:
        extra = "، ".join("%s: %s" % (k, v) for k, v in _DROPPED.items())
        return 0, {"message": "الطلب فيه حرف مش ASCII (%s)%s" % (type(e).__name__, (" — " + extra) if extra else "")}
    except Exception as e:
        return 0, {"message": type(e).__name__}


def _store_read_uncached(repo, path, branch, token):
    """قراءة المخزن من غير كاش. بترجع (doc, sha).
    doc = None يعني الملف لسه مش موجود (أول تشغيل) — مسموح نكتب.
    أي فشل تاني (شبكة، 500، JSON بايظ) بيرفع استثناء، عشان الحفظ ما يكتبش فوق الداتا."""
    code, res = _gh("GET", "https://api.github.com/repos/%s/contents/%s?ref=%s" % (repo, _ghp(path), branch), token)
    if code == 404:
        return None, None
    if code != 200:
        raise RuntimeError(res.get("message") or ("HTTP %s" % code))
    raw = base64.b64decode(res.get("content", "") or "").decode("utf-8")
    if not raw.strip():
        raise RuntimeError("المخزن فاضي")
    doc = json.loads(raw)
    if not isinstance(doc, dict):
        raise RuntimeError("شكل المخزن مش مفهوم")
    return doc, res.get("sha")


@st.cache_data(ttl=1800, show_spinner=False)
def _store_read(repo, path, branch, token):
    """قراءة للعرض بس (ممكن تكون قديمة 120 ثانية). الحفظ مش بيستخدمها."""
    # مفيش try/except هنا: الفشل لازم يوصل للمستخدم (Store.read بيحوّله لرسالة واضحة)
    doc, _sha = _store_read_uncached(repo, path, branch, token)
    return doc or {}


_LAST_GH = {}
_GH_NAMES = {
    "token": ["GH_TOKEN", "GITHUB_TOKEN", "GH_PAT", "GITHUB_PAT", "TOKEN", "PAT"],
    "repo": ["GH_REPO", "GITHUB_REPO", "REPO"],
    "branch": ["GH_BRANCH", "GITHUB_BRANCH", "BRANCH"],
    "path": ["GH_STORE_PATH", "STORE_PATH", "GH_PATH"],
    "imgdir": ["GH_IMAGES_PATH", "IMAGES_PATH"],
}
_GH_SOURCE = {}


def _secrets_map():
    out = {}
    try:
        keys = list(st.secrets.keys())
    except Exception:
        return out
    for k in keys:
        try:
            out[str(k)] = st.secrets[k]
        except Exception:
            pass
    return out


def secret_keys_seen():
    """أسماء مفاتيح secrets بس (من غير أي قيمة) — للتشخيص."""
    return sorted(_secrets_map().keys())


def _raw_gh_value(kind):
    """القيمة زي ما مكتوبة في secrets (من غير عرضها) — بنستخدمها بس للتشخيص."""
    names = _GH_NAMES.get(kind) or []
    m = _secrets_map()
    flat = {str(k).upper(): v for k, v in m.items()}
    for n in names:
        v = flat.get(n)
        if isinstance(v, str) and v.strip():
            return v
    for sec in m:
        node = m.get(sec)
        if not hasattr(node, "get") or str(sec).lower() not in ("github", "gh", "git", "repo"):
            continue
        for n in names:
            for kk in (n.lower(), n, n.upper()):
                try:
                    v = node.get(kk)
                except Exception:
                    v = None
                if isinstance(v, str) and v.strip():
                    return v
    return ""


def _gh_secret(kind):
    """بيقري إعداد GitHub بأي اسم معقول كتبه: GH_TOKEN / GITHUB_TOKEN / token، أو جوه [github]."""
    names = _GH_NAMES.get(kind) or []
    m = _secrets_map()
    flat = {str(k).upper(): v for k, v in m.items()}
    for n in names:
        v = flat.get(n)
        if isinstance(v, str) and v.strip():
            clean, dropped = _ascii_only(v)
            if dropped:
                _DROPPED[n] = " ".join("U+%04X" % ord(c) for c in dict.fromkeys(dropped))
            _GH_SOURCE[kind] = n
            return clean
    for sec in m:
        node = m.get(sec)
        if not hasattr(node, "get"):
            continue
        if str(sec).lower() not in ("github", "gh", "git", "repo"):
            continue
        for n in names:
            for kk in (n.lower(), n, n.upper()):
                try:
                    v = node.get(kk)
                except Exception:
                    v = None
                if isinstance(v, str) and v.strip():
                    clean, dropped = _ascii_only(v)
                    label = "%s.%s" % (sec, kk)
                    if dropped:
                        _DROPPED[label] = " ".join("U+%04X" % ord(c) for c in dict.fromkeys(dropped))
                    _GH_SOURCE[kind] = label
                    return clean
    return ""


_STORE_FAIL = {}


def store_warn():
    """لما قراءة المخزن تفشل: رسالة واضحة بدل ما الصفحة تقول «مفيش تسجيلات»."""
    if not _STORE_FAIL:
        return
    st.warning("مش قادر أوصل لبيانات المخزن (%s) — اللي بتشوفه تحت ناقص، مش معناه إن تسجيلاتك راحت. "
               "جرّب زرار «حدّث الداتا»، ولو كملت المشكلة قولي." % (_STORE_FAIL.get("msg") or "خطأ اتصال"))


_SAVE_OFF_MSG = ("الحفظ متوقف — التطبيق مش متظبط للحفظ: GH_TOKEN و/أو GH_REPO مش موجودين في Secrets. "
                 "اللي كتبته مش محفوظ في الريبو. قول للمسؤول يظبطهم وبعدين احفظ تاني.")


class Store:
    """التخزين: ملف JSON صغير في الريبو. لو GH_TOKEN أو GH_REPO مش متظبطين، الحفظ مقفول والباقي شغال."""

    def __init__(self):
        self.raw_token = _raw_gh_value("token")
        self.raw_repo = _raw_gh_value("repo")
        self.token = _gh_secret("token")
        self.repo = _gh_secret("repo")
        self.branch = _gh_secret("branch") or "main"
        self.path = _gh_secret("path") or STORE_DEFAULT
        self.imgdir = _gh_secret("imgdir") or "images"

    def enabled(self):
        return bool(self.token and self.repo)

    def read(self):
        if not self.enabled():
            return {}
        try:
            doc = _store_read(self.repo, self.path, self.branch, self.token) or {}
            _STORE_FAIL.clear()
            return doc
        except Exception as e:
            _STORE_FAIL.update({"msg": type(e).__name__, "at": datetime.now().strftime("%H:%M")})
            return {}

    def read_fresh(self):
        """قراءة جديدة من غير كاش، للحفظ. بترجع (doc, sha)؛ doc = {} لو الملف لسه مش موجود.
        فشل القراءة بيرفع استثناء (مش بيرجع {} عشان مفيش حفظ يمسح السطور القديمة)."""
        doc, sha = _store_read_uncached(self.repo, self.path, self.branch, self.token)
        return (doc or {}), sha

    def _put(self, doc, sha):
        url = "https://api.github.com/repos/%s/contents/%s" % (self.repo, _ghp(self.path))
        body = {"message": "app: حفظ من الموبايل %s" % datetime.now().strftime("%Y-%m-%d %H:%M"),
                "branch": self.branch,
                "content": base64.b64encode(json.dumps(doc, ensure_ascii=False, indent=1).encode("utf-8")).decode()}
        if sha:
            body["sha"] = sha
        return _gh("PUT", url, self.token, body)

    def _clear_read_cache(self):
        try:
            _store_read.clear()
        except Exception:
            pass

    def save(self, mutate, tries=3):
        """حفظ آمن: قراءة جديدة (مش كاش) + تعديل + كتابة.
        لو حد تاني كتب في نفس اللحظة (409) بيقرا تاني ويعمل التعديل على النسخة الجديدة
        بدل ما يكتب فوقها. لو القراءة نفسها فشلت بيرجع رسالة وبس — مفيش كتابة خالص.
        بيرجع (نجح, رسالة الخطأ, الناتج من mutate لو رجّع tuple)."""
        if not self.enabled():
            return False, "الحفظ مش مفعّل", None
        last = ""
        for _try in range(max(1, tries)):
            try:
                doc, sha = self.read_fresh()
            except Exception:
                return False, STORE_READ_MSG, None
            out = mutate(doc)
            payload = None
            if isinstance(out, tuple):
                doc, payload = out
            code, res = self._put(doc, sha)
            if code in (200, 201):
                self._clear_read_cache()
                return True, "", payload
            last = (res or {}).get("message") or ("HTTP %s" % code)
            if code in (409, 422) and _try < tries - 1:
                continue
            return False, last, None
        return False, last, None

    def write(self, doc):
        ok, err, _out = self.save(lambda _d: doc)
        return ok, err

    def update(self, kind, key, value, changes):
        """التعديل على سطر موجود (اعتماد / إرجاع لتجريبي / حذف) — مسؤول أو كود صح."""
        if not (is_admin() or _code_session_ok()):
            return False, "التعديل على إعداد محفوظ للمسؤول بس — ادخل بكلمة السر أو استخدم الكود"
        hit = {"ok": False}

        def _m(doc):
            for rec in doc.get(kind, []):
                if rec.get(key) == value:
                    rec.update(changes)
                    hit["ok"] = True
            return doc

        ok, err, _out = self.save(_m)
        if ok and not hit["ok"]:
            return False, "مش لاقي السطر في الملف"
        return ok, err

    def set_status(self, setup_id, status, who="", when=""):
        """يغيّر حالة إعداد: المحفوظ في المخزن بيتعدل، واللي جاي من ملف بيتسجل له اعتماد فوقه."""
        if not self.enabled():
            return False, "الحفظ مش مفعّل"
        def _m(doc):
            hit = False
            for rec in doc.get("setups", []):
                if rec.get("setup_id") == setup_id:
                    rec["status"] = status
                    rec["status_norm"] = norm(status)
                    rec["approved_by"] = who
                    rec["approved_date"] = when
                    if norm(status) == STATUS_OK:
                        rec.pop("recheck_since", None)
                    hit = True
            if not hit:
                rows = [a for a in (doc.get("approvals") or [])
                        if norm(a.get("setup_id", "")) != norm(setup_id)]
                rows.append({"setup_id": setup_id, "status": status, "status_norm": norm(status),
                             "approved_by": who, "approved_date": when})
                doc["approvals"] = rows
            return doc

        ok, err, _out = self.save(_m)
        return ok, err

    def approve(self, setup_id, who):
        """اعتماد إعداد بعد ما الكود اتأكد في الواجهة — مش محتاج دخول المسؤول."""
        return self.set_status(setup_id, STATUS_OK, who, datetime.now().strftime("%d/%m/%Y"))

    def remove(self, kind, key, value):
        """حذف سطر من ملف الإعدادات — للمسؤول، أو بعد كود مسح صح في الجلسة دي."""
        if not (is_admin() or _code_session_ok()):
            return False, ("الحذف للمسؤول بس — اكتب كود المسح، "
                           "أو ادخل من «دخول المسؤول» اللي تحت الصفحة الرئيسية")
        if not self.enabled():
            return False, "الحفظ مش مفعّل"
        gone = {"ok": False}

        def _m(doc):
            rows = doc.get(kind, [])
            kept = [r for r in rows if r.get(key) != value]
            if len(kept) == len(rows):
                return doc
            doc[kind] = kept
            gone["ok"] = True
            return doc

        ok, err, _out = self.save(_m)
        if ok and not gone["ok"]:
            return False, "مش لاقي السطر في الملف"
        return ok, err

    def add(self, kind, rec):
        def _m(doc):
            doc.setdefault(kind, []).append(rec)
            return doc

        ok, err, _out = self.save(_m)
        return ok, err

    def update_setup(self, rec, status_override=None, allow_image_changes=False):
        """يحدّث إعداد موجود بنفس الـsetup_id: نفس الرقم، ونفس حالة الاعتماد.
        status_override بيغيّر الحالة مع التحديث (تعديل إعداد معتمد = محتاج إعادة اعتماد).
        allow_image_changes=True معناها وضع التعديل: الصور تتشال وتتحرك وتتضاف عادي
        (قاعدة «الصور ما بتتحركش» بقت في مسار الحفظ العادي بس).
        بيرجع (نجح, خطأ, السطر النهائي)."""
        if not self.enabled():
            return False, "الحفظ مش مفعّل", rec
        rec = dict(rec)
        holder = {}

        def _m(doc):
            setups = doc.setdefault("setups", [])
            want = norm(rec.get("setup_id", ""))
            for i, x in enumerate(setups):
                if norm(x.get("setup_id", "")) == want:
                    bad = "" if allow_image_changes else images_violation(x.get("images") or [], rec.get("images") or [])
                    if bad:
                        holder["err"] = bad
                        return doc
                    keep = {k: x.get(k) for k in ("status", "status_norm", "approved_by", "approved_date",
                                                  "version", "sop_ref")}
                    new = dict(rec)
                    for k, v in keep.items():
                        if v not in (None, ""):
                            new[k] = v
                    new["updated"] = datetime.now().strftime("%Y-%m-%d %H:%M")
                    notes = list(new.get("form_note") or [])
                    if status_override:
                        new["status"] = status_override
                        new["status_norm"] = norm(status_override)
                        new["recheck_since"] = new["updated"]
                        notes.append("اتعدّل بعد الاعتماد — الحالة بقت «%s» لحد ما يتعتمد تاني."
                                     % status_override)
                    elif keep.get("status_norm") == STATUS_OK:
                        notes.append("اتحدّث بعد الاعتماد — راجع القيم المعتمدة قبل ما تعتمد عليه.")
                    new["form_note"] = notes
                    setups[i] = new
                    holder["rec"] = new
                    return doc
            setups.append(rec)
            holder["rec"] = rec
            return doc

        ok, err, _out = self.save(_m)
        if holder.get("err"):
            return False, holder["err"], rec
        return ok, err, holder.get("rec") or rec

    def add_setup(self, rec):
        """يضيف إعداد جديد من غير ما يلمس أي إعداد محفوظ.
        بيرجع (نجح, خطأ, السطر النهائي, هل كان مكرر؟).
        الإدخال المطابق لسجل موجود (نفس الماكينة والاسطمبة والمنتج والخامة والتاريخ ونفس كل القيم)
        بيرجع السجل الموجود بدل ما يعمل نسخة -2/-3/-4 — أي قيمة مختلفة بتعمل نسخة جديدة عادي."""
        if not self.enabled():
            return False, "الحفظ مش مفعّل", rec, False
        rec = dict(rec)
        if not is_admin():
            rec["status"] = "تجريبي"
            rec["status_norm"] = norm("تجريبي")
            rec["approved_by"] = ""
            rec["approved_date"] = ""
        holder = {}
        fp = setup_fingerprint(rec)

        def _m(doc):
            setups = doc.setdefault("setups", [])
            for x in setups:
                if isinstance(x, dict) and setup_fingerprint(x) == fp:
                    holder["dup"] = x
                    return doc, x
            r = dict(rec)
            used = {norm(x.get("setup_id", "")) for x in setups}
            if norm(r.get("setup_id", "")) in used:
                base, i = r.get("setup_id", ""), 1
                sid = base
                while norm(sid) in used:
                    i += 1
                    sid = "%s-%d" % (base, i)
                r["setup_id"] = sid
                r["form_note"] = list(r.get("form_note") or []) + [
                    "اتحفظ كنسخة جديدة %s — الإعداد القديم زي ما هو." % sid]
            setups.append(r)
            holder["rec"] = r
            return doc, r

        ok, err, out = self.save(_m)
        if holder.get("dup") is not None:
            return True, "", holder["dup"], True
        return ok, err, (out or holder.get("rec") or rec), False

    def put_image(self, path, data):
        """يحفظ صورة في مجلد الصور في نفس الريبو."""
        if not self.enabled():
            return False, "الحفظ مش مفعّل (GH_TOKEN / GH_REPO)"
        url = "https://api.github.com/repos/%s/contents/%s" % (self.repo, _ghp(path))
        body = {"message": "app: صورة %s" % path.split("/")[-1], "branch": self.branch,
                "content": base64.b64encode(data).decode()}
        try:
            code, cur = _gh("GET", url + "?ref=" + self.branch, self.token)
            if code == 200 and isinstance(cur, dict) and cur.get("sha"):
                body["sha"] = cur["sha"]
            code, res = _gh("PUT", url, self.token, body)
        except Exception as e:
            return False, type(e).__name__
        if code in (200, 201):
            return True, ""
        msg = res.get("message") if isinstance(res, dict) else ""
        return False, (msg or ("HTTP %s" % code))

    def get_image(self, path):
        """يرجّع بايتات الصورة من الريبو، أو None. الكاش بمفتاح (ريبو + مسار + بصمة توكن)."""
        if not self.enabled() or not path:
            return None
        try:
            return _repo_image_cached(self.repo, path, self.branch,
                                      hashlib.sha256(str(self.token or "").encode()).hexdigest()[:12],
                                      self.token)
        except Exception:
            return None


# ------------------------------------------------------------------ مسودات (حفظ خطوة بخطوة)
DRAFTS_DEFAULT = "app_drafts.json"
DRAFT_PREFIX = {"entry": ("e_",), "mold": ("nm_",)}
DRAFT_STEP_MSG = "اتحفظت المسودة — تقدر تقفل الصفحة وترجع تكمّل من نفس المكان."
# خانات مش بيانات: أزرار ورفع صور. Streamlit بيرفض الكتابة في خانة الزرار بعد ما بتترسم،
# فالمسودة ما تحفظهاش وما ترجعهاش — وإلا «افتح المسودة» بيرمي خطأ ويقفل الصفحة.
DRAFT_SKIP_KEYS = {
    "add_entry", "add_mold", "admin_go_home", "admin_out", "back", "cl_back", "dl_newrows",
    "e_hc_add", "e_img_change_1", "e_img_change_2", "entry_back", "entry_dl", "entry_open",
    "entry_prev", "entry_save", "f_back", "f_sheet_back", "m_add_part", "m_back", "m_settings",
    "m_sh_back", "mm_save", "ms_back", "ms_save", "ms_to_entry", "nm_back", "nm_save",
    "nm_to_entry", "nm_to_specs", "np_back", "np_save", "orph_del", "orph_list",
    "parts_newmold", "pr_back", "pr_go", "refresh_data", "ss_save", "svc_back", "svc_blk_back",
    "nm_s1", "nm_s2",
}
DRAFT_SKIP_PREFIX = ("appr_", "cl_btn_", "del_", "ed_", "e_acc_img_", "e_run_img_", "eq_", "f_open_",
                     "f_sheet_", "gcl_btn_", "gsop_", "hchk_", "hm_btn_", "ls_btn_", "lub_btn_",
                     "m_btn_", "m_sh_", "mold_new_setup_", "pdf_dl_", "pdf_mk_", "pr_open_",
                     "sp_", "svc_blk_", "svc_btn_", "unappr_")


def _draft_skip(k):
    """True لو الخانة دي مش بيانات (زرار أو رفع صورة) — تتخطى في الحفظ والرجوع."""
    return (not isinstance(k, str)) or k in DRAFT_SKIP_KEYS or k.startswith(DRAFT_SKIP_PREFIX)


def _draft_num_keys():
    """خانات الأرقام في فورم الـsetting sheet — مسودة قديمة ممكن يكون فيها نص فيها."""
    keys = {"e_g_n", "e_hc_rows", "e_h_cavities", "e_h_workers_count"}
    for group, _lbl, fields in ENTRY_MOTIONS:
        keys.add("e_n_%s" % group)
        keys.add("e_tol_%s" % group)
        if group in ENTRY_DELAYS:
            keys.add("e_delay_" + group)
        if group in ENTRY_MOTION_TIME:
            keys.add("e_t_" + ENTRY_MOTION_TIME[group])
        for pname, _pl, _u in fields:
            for i in range(1, 7):
                keys.add("e_%s_%s_%d" % (group, pname, i))
    for i in range(1, 9):
        keys.add("e_hc_NO_%d" % i)
        keys.add("e_hc_SET_%d" % i)
    for _k, _lbl, _u in ENTRY_TIMES:
        keys.add("e_t_" + _k)
    return keys


DRAFT_NUM_KEYS = None


def _draft_coerce(k, v):
    """يرجّع (تمام, القيمة). الرقم لازم يفضل رقم عشان Streamlit ما يقعش،
    والقيمة اللي مش رقم في خانة رقم بتتسقط بدل ما تكسر الصفحة."""
    global DRAFT_NUM_KEYS
    cur = st.session_state.get(k, None)
    want_num = isinstance(cur, (int, float)) and not isinstance(cur, bool)
    if not want_num:
        if DRAFT_NUM_KEYS is None:
            DRAFT_NUM_KEYS = _draft_num_keys()
        want_num = k in DRAFT_NUM_KEYS or k.startswith("e_egm_")
    if not want_num:
        return True, v
    if isinstance(v, bool):
        return False, v
    n = _num(v)
    if n is None:
        return False, v
    if isinstance(cur, int) and not isinstance(cur, bool):
        return True, int(n)
    return True, n


def drafts_store():
    """مخزن المسودات في ملف لوحده — عشان المسودة عمرها ما تختلط بالسجلات الرسمية."""
    d = Store()
    d.path = _gh_secret("drafts_path") or DRAFTS_DEFAULT
    return d


def drafts_list(kind=None):
    try:
        doc = drafts_store().read() or {}
    except Exception:
        return []
    rows = [r for r in (doc.get("drafts") or []) if isinstance(r, dict)]
    if kind:
        rows = [r for r in rows if r.get("kind") == kind]
    return sorted(rows, key=lambda r: str(r.get("updated", "")), reverse=True)


def draft_save(kind, step, snapshot, title="", draft_id=None, loaded_rev=None):
    """يحفظ مسودة أو يحدّثها. بيرجع (نجح, رسالة, المسودة).
    لو تاب تاني عدّل نفس المسودة بعد ما فتحتها، بيرفض بدل ما يكتب فوق شغله."""
    st_ = drafts_store()
    if not st_.enabled():
        return False, ("المسودة مش محفوظة — الحفظ متوقف: GH_TOKEN و/أو GH_REPO مش موجودين في Secrets."), None
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    did = draft_id or ("d" + os.urandom(4).hex())
    holder = {"conflict": False}

    def _m(doc):
        rows = doc.setdefault("drafts", [])
        cur = next((r for r in rows if r.get("id") == did), None)
        if cur and loaded_rev is not None and int(cur.get("rev") or 0) > int(loaded_rev):
            holder["conflict"] = True
            return doc
        rec = {"id": did, "kind": kind, "step": step,
               "title": title or (cur or {}).get("title", ""),
               "updated": now, "rev": int((cur or {}).get("rev") or 0) + 1,
               "data": snapshot, "draft": True}
        if cur:
            cur.clear()
            cur.update(rec)
        else:
            rows.append(rec)
        holder["rec"] = rec
        return doc

    ok, err, _out = st_.save(_m)
    if ok and holder.get("conflict"):
        return False, "المسودة دي اتعدلت من تاب تاني — افتحها من الأول عشان ما تضيعش شغل حد.", None
    return ok, err, holder.get("rec")


def draft_delete(draft_id):
    st_ = drafts_store()
    if not st_.enabled() or not draft_id:
        return False, ""
    def _m(doc):
        doc["drafts"] = [r for r in (doc.get("drafts") or []) if r.get("id") != draft_id]
        return doc
    ok, err, _out = st_.save(_m)
    return ok, err


def draft_snapshot(kind):
    """اللي مكتوب في الفورم دلوقتي — من غير الصور (الصور بتترفع في الآخر)."""
    prefs = DRAFT_PREFIX.get(kind, ("",))
    out = {}
    for k, v in list(st.session_state.items()):
        if not isinstance(k, str) or not k.startswith(prefs) or k.startswith("_draft"):
            continue
        if _draft_skip(k):
            continue
        if isinstance(v, (str, int, float, bool)):
            out[k] = v
        elif isinstance(v, list) and all(isinstance(x, (str, int, float, bool)) for x in v):
            out[k] = v
    return out


def draft_restore(kind, data):
    prefs = DRAFT_PREFIX.get(kind, ("",))
    for k, v in (data or {}).items():
        if not (isinstance(k, str) and k.startswith(prefs) and not k.startswith("_draft") and not _draft_skip(k)):
            continue
        ok, vv = _draft_coerce(k, v)
        if ok:
            st.session_state[k] = vv


def draft_bar(kind, step, title, key):
    """زرار حفظ مسودة تحت أي بلوك — بيحفظ اللي مكتوب لحد دلوقتي بس."""
    did = st.session_state.get("_draft_id") if st.session_state.get("_draft_kind") == kind else None
    rev = st.session_state.get("_draft_rev") if did else None
    if st.button("احفظ مسودة — وقفت عند: %s" % step, key="_draft_btn_" + key, width="stretch"):
        ok, err, rec = draft_save(kind, step, draft_snapshot(kind), title=title,
                                  draft_id=did, loaded_rev=rev)
        if ok:
            st.session_state["_draft_id"] = rec["id"]
            st.session_state["_draft_rev"] = rec["rev"]
            st.session_state["_draft_step"] = step
            st.session_state["_draft_kind"] = kind
            st.success("%s (آخر حفظ %s)" % (DRAFT_STEP_MSG, rec["updated"]))
        else:
            st.error(err)
    elif did:
        st.caption("مسودة شغالة — آخر خطوة محفوظة: %s. لو الصفحة قفلت، افتحها من «مسوداتي» فوق."
                   % (st.session_state.get("_draft_step") or step))


def draft_panel(kind, key_prefix, label="مسوداتي"):
    """لستة المسودات اللي لسه مفتوحة — يفتحها من الموبايل أو الكمبيوتر زي بعض."""
    rows = drafts_list(kind)
    if not rows:
        return
    with st.expander(" %s (%d) — كمّل من حيث وقفت" % (label, len(rows)),
                     expanded=not st.session_state.get("_draft_id")):
        st.caption("المسودة مش إعداد — مش بتظهر في الدليل ولا بتتعتمد ولا بتدخل حساب جاهزية الاسطمبة.")
        for r in rows[:10]:
            c1, c2, c3 = st.columns([3, 1.5, 1.5])
            with c1:
                st.caption("**%s** · وقفت عند: %s · آخر حفظ %s"
                           % (r.get("title") or r.get("id"), r.get("step") or "—", r.get("updated") or "—"))
            with c2:
                if st.button("افتح", key="%s_op_%s" % (key_prefix, r.get("id"))):
                    draft_restore(kind, r.get("data") or {})
                    st.session_state["_draft_id"] = r.get("id")
                    st.session_state["_draft_rev"] = r.get("rev")
                    st.session_state["_draft_step"] = r.get("step")
                    st.session_state["_draft_kind"] = kind
                    st.rerun()
            with c3:
                if st.button("امسح", key="%s_dl_%s" % (key_prefix, r.get("id"))):
                    draft_delete(r.get("id"))
                    if st.session_state.get("_draft_id") == r.get("id"):
                        for _k in ("_draft_id", "_draft_rev", "_draft_step", "_draft_kind"):
                            st.session_state.pop(_k, None)
                    st.rerun()


def draft_done():
    """بعد الحفظ النهائي: المسودة خلصت."""
    did = st.session_state.get("_draft_id")
    if did:
        draft_delete(did)
    for _k in ("_draft_id", "_draft_rev", "_draft_step", "_draft_kind"):
        st.session_state.pop(_k, None)


# ------------------------------------------------------------------ صور غير مستخدمة في الريبو
def _repo_blob_paths(store, prefix="images/"):
    """كل مسارات الملفات تحت images/ في الريبو."""
    code, res = _gh("GET", "https://api.github.com/repos/%s/git/trees/%s?recursive=1"
                    % (store.repo, store.branch), store.token)
    if code != 200:
        return None, (res.get("message") or ("HTTP %s" % code))
    return [e["path"] for e in (res.get("tree") or [])
            if e.get("type") == "blob" and str(e.get("path", "")).startswith(prefix)], ""


def orphan_images(store):
    """الصور اللي مفيش أي سجل محفوظ بيشاور عليها. بيرجع (لستة, رسالة خطأ)."""
    paths, err = _repo_blob_paths(store)
    if paths is None:
        return None, err
    try:
        doc = store.read() or {}
    except Exception:
        return None, "مش قادر أقرا المخزن"
    used = set()
    for coll in ("setups", "molds", "materials", "mold_settings", "mold_specs", "mold_materials"):
        for rec in doc.get(coll) or []:
            if not isinstance(rec, dict):
                continue
            for im in (rec.get("images") or []):
                if isinstance(im, dict) and im.get("path"):
                    used.add(im["path"])
    return sorted(p for p in paths if p not in used), ""


def repo_delete_paths(store, paths, message):
    """حذف مجموعة ملفات في كوميت واحد (Git Data API). الفرع بيتحرك في الآخر بس —
    لو أي خطوة قبله فشلت مفيش حذف خالص."""
    if not paths:
        return False, "مفيش حاجة تتحذف"
    base = "https://api.github.com/repos/%s" % store.repo
    code, ref = _gh("GET", base + "/git/ref/heads/" + store.branch, store.token)
    if code != 200:
        return False, "مش قادر أجيب آخر كوميت (%s)" % code
    head = (ref.get("object") or {}).get("sha")
    code, cm = _gh("GET", base + "/git/commits/" + str(head), store.token)
    if code != 200:
        return False, "مش قادر أقرا الكوميت (%s)" % code
    base_tree = (cm.get("tree") or {}).get("sha")
    entries = [{"path": p, "mode": "100644", "type": "blob", "sha": None} for p in paths]
    code, tree = _gh("POST", base + "/git/trees", store.token, {"base_tree": base_tree, "tree": entries})
    if code not in (200, 201):
        return False, "فشل تجهيز الحذف (%s)" % code
    code, commit = _gh("POST", base + "/git/commits", store.token,
                       {"message": message, "tree": tree.get("sha"), "parents": [head]})
    if code not in (200, 201):
        return False, "فشل عمل الكوميت (%s)" % code
    code, res = _gh("PATCH", base + "/git/refs/heads/" + store.branch, store.token,
                    {"sha": commit.get("sha"), "force": False})
    if code not in (200, 201):
        return False, "فشل تحديث الفرع (%s)" % code
    return True, ""


def orphan_block(store):
    """تنضيف الصور غير المستخدمة — بدخول المسؤول، وبعد عرض اللي هيتمسح."""
    if not store.enabled():
        st.markdown('<div class="info">تنضيف الصور محتاج GH_TOKEN و GH_REPO — من غيرهم التطبيق '
                    'مش بيقدر يقرا الريبو ولا يمسح حاجة.</div>', unsafe_allow_html=True)
        return
    if not is_admin():
        return
    with st.expander(" صور غير مستخدمة في الريبو"):
        st.caption("الصور اللي مفيش أي سجل محفوظ بيشاور عليها. أي صورة مربوطة بإعداد محفوظ مش هتتمسح.")
        if st.button("اعرض الصور غير المستخدمة", key="orph_list", width="stretch"):
            orph, err = orphan_images(store)
            st.session_state["_orph_list"] = orph
            st.session_state["_orph_err"] = err
        if st.session_state.get("_orph_err"):
            st.error(st.session_state["orph_err"])
        orph = st.session_state.get("_orph_list")
        if orph:
            folders = {}
            for p in orph:
                f = p.rsplit("/", 1)[0]
                folders[f] = folders.get(f, 0) + 1
            st.markdown("**%d ملف في %d فولدر هيتمسحوا:**" % (len(orph), len(folders)))
            for f in sorted(folders):
                st.caption("• %s — %d ملف" % (f, folders[f]))
            _ok = st.checkbox("أكد إنك عايز تمسح الصور دي (محتاج دخول المسؤول)", key="orph_chk")
            if st.button("امسح الصور دي", key="orph_del", width="stretch", disabled=not _ok):
                if not is_admin():
                    st.error("الحذف للمسؤول بس — ادخل بكلمة السر.")
                else:
                    ok, err = repo_delete_paths(store, orph,
                                                "app: حذف صور غير مستخدمة (%d ملف)" % len(orph))
                    if ok:
                        st.success("اتمسحت %d صورة في كوميت واحد." % len(orph))
                        st.session_state.pop("_orph_list", None)
                        st.session_state.pop("_orph_err", None)
                    else:
                        st.error("الحذف مش اتم: %s" % err)
        elif orph == []:
            st.success("مفيش صور غير مستخدمة.")


def store_diag_line(store=None):
    """سطر واحد بالعربي: الحفظ مفعّل ولا مقفول وليه، وآخر رد من GitHub لو في.
    للمسؤول بس — ومش بيسمّي أي سر."""
    if not is_admin():
        return ""
    st_ = store or get_store()
    problems = []
    if not st_.token:
        if st_.raw_token:
            problems.append("GH_TOKEN موجود بس شكله مش توكن — طوله بعد التنضيف %d حرف، والتوكن بيبدأ بـ ghp_ أو github_pat_"
                            % len(_ascii_only(st_.raw_token)[0]))
        else:
            problems.append("GH_TOKEN مش موجود في secrets")
    if not st_.repo:
        if st_.raw_repo:
            problems.append("GH_REPO موجود بس شكله مش owner/repo — طوله بعد التنضيف %d حرف"
                            % len(_ascii_only(st_.raw_repo)[0]))
        else:
            problems.append("GH_REPO مش موجود في secrets")
    if problems:
        return "الحفظ مقفول: %s." % " و ".join(problems)
    parts = ["الحفظ مفعّل — ريبو: %s%s"
             % (st_.repo, (" (من %s)" % _GH_SOURCE["repo"]) if _GH_SOURCE.get("repo") else "")]
    if len(st_.token) < 20:
        parts.append("التوكن قصير (%d حرف) — غالبًا مش توكن حقيقي" % len(st_.token))
    if dropped_secret_chars():
        parts.append("اتشال حرف مش ASCII من %d مفتاح" % len(dropped_secret_chars()))
    if _LAST_GH.get("status"):
        parts.append("آخر رد من GitHub: %s %s" % (_LAST_GH.get("status"), (_LAST_GH.get("message") or "")[:80]))
    return " — ".join(parts)


def get_store():
    return Store()


_REC_LIST_FIELDS = ("params", "sops", "run_sop", "images", "_pairs", "aliases", "review_notes",
                    "machines", "steps", "report")


def safe_rec(rec):
    """يسلّم سجل مخزن بشكل مضمون: قاموس، والقوايم قوايم، والصور قواميس فيها path.
    المخزن ممكن يكون فيه سجل قديم أو مكتوب بإيد حد — التطبيق ما يقفش عليه."""
    if not isinstance(rec, dict):
        return {}
    out = dict(rec)
    for k in _REC_LIST_FIELDS:
        v = out.get(k)
        if v is None:
            out[k] = []
        elif not isinstance(v, list):
            out[k] = [v]
    for k in ("params", "sops", "run_sop"):
        if isinstance(out.get(k), list):
            out[k] = [x for x in out[k] if isinstance(x, dict)]
    if isinstance(out.get("images"), list):
        out["images"] = [x if isinstance(x, dict) else {"path": str(x)} for x in out["images"]]
    if isinstance(out.get("_pairs"), list):
        out["_pairs"] = [tuple(p) for p in out["_pairs"] if isinstance(p, (list, tuple)) and len(p) == 2]
    return out


def safe_doc(doc):
    """كل سجلات المخزن بعد التنضيف، مجموعة بمجموعة."""
    out = dict(doc or {})
    for key in ("molds", "materials", "setups", "mold_specs", "approvals", "new_parts", "mixes",
                "deleted_setups"):
        if key in out:
            out[key] = [safe_rec(x) for x in (out[key] or []) if isinstance(x, dict)]
    return out


def _mold_dup_key(m):
    """مفتاح تكرار الاسطمبة: الكود + العميل + الماكينة — من غير حساسية لحالة الحروف أو المسافات."""
    return (code_key(m.get("mold_code", "")), norm(m.get("client", "")), norm(m.get("machine", "")))


def _dedupe_molds(rows):
    """يشيل تكرار نفس الاسطمبة (نفس الكود والعميل والماكينة) ويدمج اللي ناقص.
    سطر الشيت بيسبق سطر المخزن، فالعميل بيفضل بكتابة الشيت (LG مش Lg)."""
    out, seen = [], {}
    for m in rows:
        if not isinstance(m, dict):
            continue
        k = _mold_dup_key(m)
        if not k[0]:
            out.append(m)
            continue
        if k not in seen:
            seen[k] = len(out)
            out.append(m)
            continue
        i = seen[k]
        base = dict(out[i])
        for f, v in m.items():
            if txt(v) and not txt(base.get(f, "")):
                base[f] = v
        _pairs = [list(pp) for pp in (base.get("_pairs") or [])]
        _have = {norm(x[0]) for x in _pairs if len(x) > 1 and txt(x[1])}
        for kk, vv in (m.get("_pairs") or []):
            if txt(vv) and norm(kk) not in _have:
                _pairs.append([kk, vv])
                _have.add(norm(kk))
        if _pairs:
            base["_pairs"] = _pairs
        _notes = list(base.get("review_notes") or [])
        _note = "سطر مكرر اتدمج: %s · %s" % (txt(m.get("mold_code", "")), txt(m.get("client", "")))
        if _note not in _notes:
            _notes.append(_note)
        base["review_notes"] = _notes
        out[i] = base
    return out


def _merge_store_molds(sheet_molds, store_molds):
    """لو نفس كود الاسطمبة موجود في الشيت وفي المخزن: سجل واحد.
    سطر الشيت هو الأساس، وسجل المخزن يكمّل أي خانة ناقصة (منتج، ماكينة، بيانات)."""
    rows = list(sheet_molds)
    by_code = {}
    for i, mm in enumerate(rows):
        by_code.setdefault(code_key(mm.get("mold_code", "")), []).append(i)
    used = set()
    for sm in store_molds:
        if not isinstance(sm, dict):
            continue
        code = code_key(sm.get("mold_code", ""))
        cand = [i for i in by_code.get(code, []) if i not in used]
        if not cand:
            rows.append(sm)          # اسطمبة مسجلة من الموبايل وملها سطر في الشيت
            continue
        mach = ""
        for k, v in (sm.get("_pairs") or []):
            if norm(k) == norm("الماكينة"):
                mach = txt(v)
                break
        target = cand[0]
        if mach:
            for i in cand:
                pr = {norm(k): txt(v) for k, v in (rows[i].get("_pairs") or [])}
                if norm(mach) == norm(pr.get("الماكينة", "")):
                    target = i
                    break
        used.add(target)
        base = dict(rows[target])
        pairs = [list(pp) for pp in (base.get("_pairs") or [])]
        have = {norm(k) for k, v in pairs if txt(v) != ""}
        for k, v in (sm.get("_pairs") or []):
            if txt(v) != "" and norm(k) not in have:
                pairs.append([k, v])
                have.add(norm(k))
        base["_pairs"] = pairs
        specs = dict(base.get("specs") or {})
        for k, v in (sm.get("_pairs") or []):
            if txt(v) != "" and norm(k) not in {norm(x) for x in specs}:
                specs[k] = v
        if specs:
            base["specs"] = specs
        for k, v in sm.items():
            if k in ("_pairs", "mold_code", "specs", "aliases", "review_notes"):
                continue
            if k not in base or base.get(k) in (None, "", [], {}):
                base[k] = v
        for k in ("aliases", "review_notes"):
            cur = list(base.get(k) or [])
            for v in (sm.get(k) or []):
                if v not in cur:
                    cur.append(v)
            if cur:
                base[k] = cur
        base["store_merged"] = True
        rows[target] = base
    return _dedupe_molds(rows)


def _filter_hidden(out, hid):
    """العناصر اللي اتشالت من قوايم التطبيق (من غير ما تتلمس ملفات الإكسل)."""
    if not hid:
        return out
    def vis(kind, key):
        return not _is_hidden(hid, kind, key)
    out["molds"] = [m for m in (out.get("molds") or []) if vis("mold", m.get("mold_code", ""))]
    out["parts"] = [p for p in (out.get("parts") or []) if vis("part", p.get("part_code", ""))]
    out["resins"] = [r for r in (out.get("resins") or []) if vis("resin", r.get("resin_code", ""))]
    out["mixes"] = [x for x in (out.get("mixes") or []) if vis("mix", x.get("mix_code", ""))]
    out["machines"] = [m for m in (out.get("machines") or []) if vis("machine", m.get("machine_no", ""))]
    out["sops"] = [x for x in (out.get("sops") or []) if vis("sop", x.get("sheet", ""))]
    out["setups"] = [x for x in (out.get("setups") or []) if vis("setup", x.get("setup_id", ""))]
    return out


def apply_store(data, store):
    """يضيف الاسطمبات وإعدادات التشغيل المحفوظة من الموبايل على داتا الملفات."""
    if not store.enabled():
        return data
    doc = safe_doc(store.read())
    molds, setups = doc.get("molds") or [], doc.get("setups") or []
    mats = doc.get("materials") or []
    spec_rows = doc.get("mold_specs") or []
    new_parts = doc.get("new_parts") or []
    _del_sigs = {d.get("sig") for d in (doc.get(DELETED_KEY) or []) if isinstance(d, dict) and d.get("sig")}
    _hid = [x for x in (doc.get(HIDDEN_KEY) or []) if isinstance(x, dict)]
    if not molds and not setups and not mats and not spec_rows and not new_parts:
        if not _del_sigs and not _hid:
            return data
        out = dict(data)
        out["setups"] = [r for r in (data.get("setups") or []) if setup_sig(r) not in _del_sigs]
        return _filter_hidden(out, _hid)
    out = dict(data)
    out["molds"] = _dedupe_molds(_merge_store_molds(list(data.get("molds", [])), molds))
    # مواصفات الاسطمبة المسجلة من التطبيق (خطوة 1 في تسجيل بيانات الاسطمبة) — كانت بتتحفظ ومش بتظهر
    if spec_rows:
        by_code = {}
        for mm in out["molds"]:
            by_code.setdefault(code_key(mm.get("mold_code", "")), []).append(mm)
        patched = {}
        for sr in spec_rows:
            cand = by_code.get(code_key(sr.get("mold_code", ""))) or []
            if not cand:
                continue
            target = cand[0]
            mach = str(sr.get("machine", "") or "").strip()
            if mach:
                for c in cand:
                    pr = {norm(k): v for k, v in (c.get("_pairs") or [])}
                    if norm(mach) == norm(pr.get("الماكينة", "")):
                        target = c
                        break
            key = id(target)
            if key not in patched:
                patched[key] = dict(target)
                patched[key]["_pairs"] = list(target.get("_pairs") or [])
                patched[key]["specs"] = dict(target.get("specs") or {})
            have = {norm(k) for k, v in patched[key]["_pairs"] if txt(v) != ""}
            extra = [(k, v) for k, v in (sr.get("specs") or {}).items()
                     if txt(v) != "" and norm(k) not in have]
            if extra:
                patched[key]["_pairs"] += extra
                patched[key]["specs"].update(dict(extra))
                have |= {norm(k) for k, _v in extra}
        out["molds"] = [patched.get(id(mm), mm) for mm in out["molds"]]
    # سجل المخزن بياخد مكان سطر الملف بنفس الـsetup_id (تعديل على شيت ملف قديم)
    _file_setups = list(data.get("setups", []))
    _store_by_id = {}
    for _r in setups:
        _sid = norm(_r.get("setup_id", ""))
        if _sid:
            _store_by_id[_sid] = _r
    merged = []
    _done = set()
    for _r in _file_setups:
        _sid = norm(_r.get("setup_id", ""))
        if _sid and _sid in _store_by_id:
            merged.append(_store_by_id[_sid])
            _done.add(_sid)
        else:
            merged.append(_r)
    for _r in setups:
        _sid = norm(_r.get("setup_id", ""))
        if not _sid or _sid not in _done:
            merged.append(_r)
    appr = doc.get("approvals") or []
    if appr:
        amap = {norm(a.get("setup_id", "")): a for a in appr}
        fixed = []
        for rec in merged:
            a = amap.get(norm(rec.get("setup_id", "")))
            if a:
                rec = dict(rec)
                rec["status"] = a.get("status", "")
                rec["status_norm"] = norm(a.get("status", ""))
                rec["approved_by"] = a.get("approved_by", "")
                rec["approved_date"] = a.get("approved_date", "")
            fixed.append(rec)
        merged = fixed
    if _del_sigs:
        # الإعدادات اللي اتشالت من التطبيق: ما تظهرش في القوايم ولا البحث ولا صفحة الإعداد
        merged = [r for r in merged if setup_sig(r) not in _del_sigs]
    out["setups"] = merged
    if mats:
        out["resins"] = list(data.get("resins", [])) + mats
    _med = [x for x in (doc.get("machine_edits") or []) if isinstance(x, dict)]
    _mapr = [x for x in (doc.get("machine_approvals") or []) if isinstance(x, dict)]
    if _med or _mapr:
        _mm = [dict(x) for x in (out.get("machines") or [])]
        for _e in _med:
            _src = code_key(_e.get("machine_no", ""))
            for _i, _m in enumerate(_mm):
                if code_key(_m.get("machine_no", "")) != _src:
                    continue
                _nm = dict(_m)
                _nm["_orig_no"] = _m.get("machine_no", "")
                for _f, _v in (_e.get("fields") or {}).items():
                    _nm[_f] = _v
                _nm["_edited"] = _e.get("at", "")
                _new_no = txt(_nm.get("machine_no", ""))
                if _new_no and code_key(_new_no) != _src:
                    # الرقم القديم بيفضل للربط (إعدادات/SOP/صف الشيت)، والجديد هو اللي بيتعرض
                    _nm["_prev_no"] = _m.get("machine_no", "")
                # أي خانة اتعدلت بتتحدّث في جدول الشيت كمان — مش في الكارت بس
                _nm["_pairs"] = _machine_pairs_patch(_nm.get("_pairs"), _e.get("fields") or {})
                _mm[_i] = _nm
                break
        for _a in _mapr:
            _ak = code_key(_a.get("machine_no", ""))
            for _i, _m in enumerate(_mm):
                if code_key(_m.get("machine_no", "")) != _ak:
                    continue
                _nm = dict(_m)
                _nm["approve_status"] = _a.get("status", "") or "معتمد"
                _nm["approved_by"] = _a.get("by", "")
                _nm["approved_date"] = _a.get("date", "")
                _mm[_i] = _nm
                break
        out["machines"] = _mm
    if new_parts:
        # أجزاء اتسجلت من التطبيق: بتظهر في قايمة الأجزاء بنفس أعمدة شيت Main Data
        _parts = list(out.get("parts") or [])
        _seen = {(code_key(p.get("part_code", "")), norm(p.get("mold_code", ""))) for p in _parts}
        for _i, _x in enumerate(new_parts):
            _pc = txt(_x.get("part_code", "")).strip()
            if not _pc:
                continue
            _k = (code_key(_pc), norm(_x.get("mold_code", "")))
            if _k in _seen:
                continue
            _seen.add(_k)
            _parts.append({"client": txt(_x.get("client", "") or _x.get("vendor", "")).strip(),
                           "part_code": _pc,
                           "part_name": txt(_x.get("part_name", "")).strip(),
                           "mold_code": txt(_x.get("mold_code", "")).strip(),
                           "resin_code": txt(_x.get("resin_code", "")).strip(),
                           "mb_code": txt(_x.get("mb_code", "")).strip(),
                           "_row": "app-%d" % (_i + 1),
                           "_source": "تسجيل من التطبيق"})
        out["parts"] = _parts
    return _filter_hidden(out, _hid)


DELETED_KEY = "deleted_setups"


def setup_sig(s):
    """بصمة ثابتة لإعداد جاي من ملف: اسم الملف + الشيت + رقم الإعداد + المنتج والماكينة والاسطمبة.
    البصمة دي ما بتتغيرش لو نفس الملف اترفع تاني أو اتقرا من Drive."""
    src = norm(s.get("source", ""))
    sheet = norm(s.get("sheet", "") or ("quick settings" if src == norm("quick_settings") else "setting sheet"))
    return "|".join([src, sheet, norm(s.get("setup_id", "")), norm(s.get("product_id", "")),
                     norm(s.get("machine_id", "")), norm(s.get("mold_id", ""))])


def deleted_setups(store=None):
    """قايمة الإعدادات المحذوفة من التطبيق (الملفات ما بتتلمسش)."""
    try:
        doc = safe_doc((store or get_store()).read())
    except Exception:
        return []
    return [d for d in (doc.get(DELETED_KEY) or []) if isinstance(d, dict) and d.get("sig")]


def setup_soft_delete_block(s, sid, where=""):
    """مسح إعداد جاي من ملف: بيتسجل في app_store.json كـ«محذوف»، وملف الإكسل زي ما هو."""
    st.markdown('<div class="sec">مسح الإعداد من التطبيق</div>', unsafe_allow_html=True)
    st.caption("الإعداد ده جاي من ملف إكسل. المسح بيشيله من التطبيق بس — الملف ما بيتلمسش، "
               "وبيتسجل في «الإعدادات المحذوفة» وتقدر ترجّعه في أي وقت.")
    st.markdown('<div class="warnbox">هيختفي من القوايم والبحث: <b>%s</b> — ماكينة %s، اسطمبة %s، من ملف %s</div>'
                % (esc(sid), esc(txt(s.get("machine_id")) or "—"), esc(txt(s.get("mold_id")) or "—"),
                   esc(s.get("source", "") or "—")), unsafe_allow_html=True)
    pw = st.text_input("كلمة السر أو كود المسح", type="password", key="sdel_pw_%s_%s" % (where, sid))
    chk = st.checkbox("أكد إنك عايز تمسحه من التطبيق", key="sdel_chk_%s_%s" % (where, sid))
    if st.button("امسح من التطبيق (الملف زي ما هو)", key="sdel_btn_%s_%s" % (where, sid),
                 width="stretch", disabled=not chk):
        if not ((app_password() and pw == app_password()) or delete_code_ok(pw)):
            st.error("كلمة السر أو الكود مش صح — الإعداد زي ما هو.")
            return
        # كلمة السر الصح كفاية: بنفتح جلسة المسؤول هنا بدل ما نطلب منه يدخل تاني من الصفحة الرئيسية
        st.session_state["admin_ok"] = True
        entry = {"sig": setup_sig(s), "setup_id": sid, "source": s.get("source", ""),
                 "machine_id": txt(s.get("machine_id")), "mold_id": txt(s.get("mold_id")),
                 "product_id": txt(s.get("product_id")), "date": txt(s.get("date")),
                 "status": txt(s.get("status")) or txt(s.get("status_norm")),
                 "deleted_at": datetime.now().strftime("%d/%m/%Y %H:%M"), "deleted_by": "محمد"}
        ok, err = get_store().add(DELETED_KEY, entry)
        if not ok:
            st.error("المسح مش اتحفظ: %s" % err)
            return
        st.session_state["sheet_act"] = None
        st.session_state["appr_msg"] = "الإعداد %s اتشال من التطبيق (الملف زي ما هو)." % sid
        st.rerun()


def render_deleted(data, links):
    """الإعدادات اللي اتشالت من التطبيق — ترجّعها بضغطة."""
    store = get_store()
    store_warn()
    rows = deleted_setups(store)
    hid = hidden_rows(store)
    st.caption("دي إعدادات اتشالت من التطبيق. ملفات الإكسل زي ما هي — الرجوع بيرجّعها زي الأول.")
    if hid:
        st.markdown('<div class="sec">عناصر مشالة من قوايم التطبيق (%d)</div>' % len(hid), unsafe_allow_html=True)
        st.caption("دي عناصر جاية من شيتات الإكسل واتشالت من قوايم التطبيق بس. الملفات زي ما هي، "
                   "والرجوع بيرجّعها على طول.")
        for _hi, _h in enumerate(hid):
            st.markdown('<div class="info"><b>%s</b> · اتشال %s</div>'
                        % (esc(_h.get("label") or _h.get("key")), esc(_h.get("at") or "")), unsafe_allow_html=True)
            if st.button("رجّعه زي الأول", key="unhide_%d" % _hi, width="stretch"):
                ok, msg = _unhide_do(store, _h.get("kind"), _h.get("key"))()
                if ok:
                    st.success(msg)
                    st.rerun()
                else:
                    st.error(msg)
    if not rows:
        st.markdown('<div class="info">مفيش إعدادات محذوفة.</div>', unsafe_allow_html=True)
        return
    if not is_admin():
        st.markdown('<div class="info">الرجوع محتاج كلمة سر المسؤول — اكتبها تحت.</div>', unsafe_allow_html=True)
    _ok = admin_gate(prefix="delgate", title="الإعدادات المحذوفة")
    if not _ok:
        return
    for _i, d in enumerate(rows):
        st.markdown('<div class="sub">%s — ماكينة %s · اسطمبة %s</div>'
                    % (esc(d.get("setup_id", "")), esc(d.get("machine_id") or "—"), esc(d.get("mold_id") or "—")),
                    unsafe_allow_html=True)
        st.caption("من ملف %s · اتشال %s" % (d.get("source") or "—", d.get("deleted_at") or "—"))
        if st.button("رجّعه زي الأول", key="restore_%d_%s" % (_i, str(d.get("sig", ""))[:12]), width="stretch"):
            ok, err = store.remove(DELETED_KEY, "sig", d.get("sig"))
            if not ok:
                st.error("الرجوع مش اتم: %s" % err)
            else:
                st.success("الإعداد %s رجع." % d.get("setup_id", ""))
                st.rerun()


def mold_record(code, client="", product="", machine="", notes="", specs=None, product_name="", cavities=""):
    pairs = [("كود الاسطمبة", code), ("العميل", client), ("كود المنتج", product),
             ("وصف المنتج", product_name), ("الماكينة", machine), ("عدد العيون", cavities),
             ("ملاحظات", notes)]
    rec = {"mold_code": code, "client": client, "aliases": [], "review_notes": [],
           "_pairs": [(k, v) for k, v in pairs if v], "source": "تسجيل من الموبايل", "_row": None}
    if product_name:
        rec["product_name"] = product_name
    if specs:
        rec["specs"] = dict(specs)
        rec["_pairs"] = rec["_pairs"] + [(k, v) for k, v in specs.items() if v]
    return rec


def material_record(code, mtype="", dry_hours="", dry_temp="", scrap="", mb_code="", mb_color="", mb_pct="",
                    resin_desc="", supplier=""):
    return {"resin_code": code, "resin_type": mtype, "dry_hours": dry_hours, "dry_temp": dry_temp,
            "scrap_pct": scrap, "mb_code": mb_code, "mb_color": mb_color, "mb_pct": mb_pct,
            "resin_desc": resin_desc, "supplier": supplier,
            "mix_code": "", "source": "تسجيل من الموبايل", "_row": None}


def same_sheet_matches(data, head):
    """إعدادات موجودة بنفس الاسطمبة + الماكينة + التاريخ — دي اللي المفروض تتحدّث مش تتكرر."""
    km, kg, kd = norm(head.get("mold_id", "")), norm(head.get("machine_id", "")), norm(head.get("date", ""))
    if not (km and kg):
        return []
    out = []
    for x in (data.get("setups") or []):
        if not isinstance(x, dict):
            continue
        if norm(x.get("mold_id", "")) == km and norm(x.get("machine_id", "")) == kg and norm(x.get("date", "")) == kd:
            out.append(x)
    return out


def next_setup_id(data, machine, mold):
    base = "M%s-%s" % (machine or "؟", re.sub(r"[^A-Za-z0-9]", "", mold or ""))
    used = {norm(s.get("setup_id", "")) for s in data.get("setups", [])}
    sid, i = base, 1
    while norm(sid) in used:
        i += 1
        sid = "%s-%d" % (base, i)
    return sid


def setup_record(data, head, params):
    head = dict(head)
    _note = []
    _mid = txt(head.get("mold_id", "")).strip()
    if _mid:
        _reg = next((txt(m.get("mold_code", "")).strip() for m in data.get("molds") or []
                     if code_key(m.get("mold_code", "")) == code_key(_mid)), "")
        if _reg and _reg != _mid:
            _note.append("كود الاسطمبة اتسجل بالشكل اللي في شيت الاسطمبات: %s (انت كتبت %s)." % (_reg, _mid))
            head["mold_id"] = _reg
    sid = next_setup_id(data, head.get("machine_id", ""), head.get("mold_id", ""))
    rec = {k: head.get(k, "") for k in HEADER_KEYS}
    rec.update({"setup_id": sid, "product_id": head.get("product_id", ""),
                "machine_id": head.get("machine_id", ""), "mold_id": head.get("mold_id", ""),
                "material_id": head.get("material_id", ""), "version": head.get("version", ""),
                "status": head.get("status", ""), "status_norm": norm(head.get("status", "")),
                "approved_by": "", "approved_date": "", "sop_ref": "", "notes": head.get("notes", ""),
                "_row": None, "params": params, "sops": [], "report": [],
                "run_sop": head.get("run_sop") or [],
                "source": "تسجيل من الموبايل", "form_note": _note})
    return rec


def setup_fingerprint(rec, slots=None):
    """بصمة محتوى الإعداد: نفس الماكينة والاسطمبة والمنتج والخامة والتاريخ ونفس قيم البارامترات
    ونفس خانات الصور. بتُستخدم عشان الإدخال اللي بيتكرر (دوسة زيادة، أو إعادة إرسال بعد بطء)
    يرجع للسجل الموجود بدل ما يعمل نسخة -2/-3/-4. أي قيمة أو صورة مختلفة = نسخة جديدة مسموحة."""
    def _v(x):
        return norm(txt(x))
    head = "|".join(_v(rec.get(k)) for k in ("machine_id", "mold_id", "product_id", "material_id", "date"))
    rows = []
    for _p in (rec.get("params") or []):
        if isinstance(_p, dict):
            rows.append("~".join(_v(_p.get(k)) for k in ("group", "stage", "param_name", "value")))
        else:
            rows.append(_v(_p))
    if slots is None:
        slots = [x.get("slot") for x in (rec.get("images") or []) if isinstance(x, dict) and x.get("slot")]
    rows.append("slots:" + ",".join(sorted(str(s) for s in (slots or []))))
    return hashlib.sha1((head + "\n" + "\n".join(sorted(rows))).encode("utf-8")).hexdigest()


def identical_setup(data, rec, slots=None):
    """أول إعداد محفوظ بنفس بصمة المحتوى (بما فيها خانات الصور)، أو None."""
    fp = setup_fingerprint(rec, slots)
    for x in (data.get("setups") or []):
        if isinstance(x, dict) and setup_fingerprint(x) == fp:
            return x
    return None


# ------------------------------------------------------------------ الصور
IMG_TYPES = ["jpg", "jpeg", "png", "webp"]
IMG_MAX_KB = 480


def _shrink_image(raw, max_kb=IMG_MAX_KB, max_side=1400):
    """يصغّر الصورة JPEG تحت max_kb. بيرجع (bytes أو None, رسالة الخطأ)."""
    try:
        import io
        from PIL import Image, ImageOps
    except Exception:
        return None, "مكتبة الصور مش متوفرة"
    try:
        img = Image.open(io.BytesIO(raw))
        img = ImageOps.exif_transpose(img)
        img = img.convert("RGB")
    except Exception:
        return None, "الصيغة مش مدعومة — صوّر من الكاميرا أو حوّلها JPG"
    best = None
    for side in (max_side, 1100, 900, 700):
        im = img.copy()
        im.thumbnail((side, side))
        for q in (80, 72, 64, 56, 48):
            buf = io.BytesIO()
            im.save(buf, "JPEG", quality=q, optimize=True)
            best = buf.getvalue()
            if len(best) <= max_kb * 1024:
                return best, ""
    return best, ""


def entry_images():
    """الصور اللي اتاختارت في الصفحة (لسه مش محفوظة)."""
    out = []
    for i in (1, 2):
        f = st.session_state.get("e_img_change_%d" % i)
        if f is not None:
            out.append({"slot": "change_%d" % i, "label": "صورة التغيير %d" % i,
                        "comment": _s(st.session_state.get("e_reason" if i == 1 else "e_reason2"))[:300],
                        "data": f.getvalue()})
    for i in range(1, 11):
        f = st.session_state.get("e_acc_img_%d" % i)
        if f is not None:
            out.append({"slot": "acc_%d" % i, "label": "صورة فالفات %d" % i,
                        "comment": _s(st.session_state.get("e_acc_cmt_%d" % i))[:300],
                        "data": f.getvalue()})
    for i in range(1, 11):
        f = st.session_state.get("e_run_img_%d" % i)
        if f is not None:
            out.append({"slot": "run_%d" % i, "label": "SOP للتشغيل — ملاحظة %d" % i,
                        "comment": _s(st.session_state.get("e_run_note_%d" % i))[:300],
                        "data": f.getvalue()})
    return out


def _git_blob_sha(data):
    """نفس الـsha اللي GitHub بيحسبه للملف — نقدر نطابق بيه صورة مرفوعة قبل كده."""
    h = hashlib.sha1()
    h.update(b"blob %d\0" % len(data))
    h.update(data)
    return h.hexdigest()


def repo_image_index(store):
    """خريطة sha -> مسار لكل صورة في الريبو. عشان الصورة اللي مرفوعة قبل كده تتعاد
    من غير ما تترفع تاني في مجلد جديد."""
    if not store or not store.enabled():
        return {}
    try:
        code, res = _gh("GET", "https://api.github.com/repos/%s/git/trees/%s?recursive=1"
                        % (store.repo, store.branch), store.token)
    except Exception:
        return {}
    if code != 200:
        return {}
    out = {}
    pref = (store.imgdir or "images").rstrip("/") + "/"
    for e in (res.get("tree") or []):
        p = str(e.get("path", ""))
        if e.get("type") == "blob" and p.startswith(pref) and e.get("sha"):
            out.setdefault(e["sha"], p)
    return out


def merge_images_append_only(old, new):
    """قاعدة ثابتة: صورة اتحطت في الإعداد ما بتتشالش وما بتتحركش من مكانها.
    الجديد بيتضاف في آخر اللستة، ولو خانته محجوزة بياخد اسم جديد."""
    out = []
    for x in (old or []):
        if isinstance(x, dict):
            out.append(dict(x))
        elif x:
            out.append({"path": str(x)})
    seen = {x.get("path") for x in out if x.get("path")}
    slots = {x.get("slot") for x in out if x.get("slot")}
    for x in (new or []):
        if not isinstance(x, dict):
            continue
        if x.get("path") and x.get("path") in seen:
            continue
        y = dict(x)
        slot = str(y.get("slot") or "img")
        if slot in slots:
            i = 2
            while "%s_%d" % (slot, i) in slots:
                i += 1
            y["slot"] = "%s_%d" % (slot, i)
        out.append(y)
        if y.get("path"):
            seen.add(y["path"])
        if y.get("slot"):
            slots.add(y["slot"])
    return out


def images_violation(old, new):
    """بترجع رسالة لو الترتيب الجديد بيشيل صورة قديمة أو بيحركها. فاضية = سليم."""
    oldp = [x.get("path") for x in (old or []) if isinstance(x, dict) and x.get("path")]
    newp = [x.get("path") for x in (new or []) if isinstance(x, dict) and x.get("path")]
    missing = [p for p in oldp if p not in newp]
    if missing:
        return "ممنوع تشيل صورة موجودة: %s" % "، ".join(missing[:3])
    pos = {p: i for i, p in enumerate(newp)}
    seq = [pos[p] for p in oldp if p in pos]
    if seq != sorted(seq):
        return "ممنوع تغيير ترتيب الصور الموجودة"
    return ""


def free_slots(old_images, items):
    """أسماء خانات جديدة للصور الجديدة — عشان ما ترفعش فوق صورة قديمة في نفس المسار."""
    taken = {x.get("slot") for x in (old_images or []) if isinstance(x, dict) and x.get("slot")}
    out = []
    for it in (items or []):
        y = dict(it)
        slot = str(y.get("slot") or "img")
        if slot in taken:
            i = 2
            while "%s_%d" % (slot, i) in taken:
                i += 1
            slot = "%s_%d" % (slot, i)
        taken.add(slot)
        y["slot"] = slot
        out.append(y)
    return out


def save_entry_images(store, setup_id, items, index=None):
    """يحفظ الصور ويصغّرها. بيرجع (المحفوظ, رسايل الفشل) — الفشل مش بيوقف الحفظ.
    لو نفس الصورة موجودة في الريبو، بنشاور عليها بدل ما نرفع نسخة تانية."""
    saved, errs = [], []
    if not items:
        return saved, errs
    if not store.enabled():
        return saved, ["الصور مش هتتحفظ: الحفظ في الريبو مش مفعّل (GH_TOKEN / GH_REPO). الإعداد نفسه بيتحفظ عادي."]
    if index is None:
        index = repo_image_index(store)
    for it in items:
        data, why = _shrink_image(it["data"])
        if not data:
            errs.append("%s مش اتحفظت: %s" % (it["label"], why))
            continue
        sha = _git_blob_sha(data)
        reuse = index.get(sha)
        if reuse:
            saved.append({"slot": it["slot"], "label": it["label"], "comment": it["comment"],
                          "path": reuse, "kb": round(len(data) / 1024.0), "reused": True})
            continue
        path = "%s/%s/%s.jpg" % (store.imgdir, setup_id, it["slot"])
        ok, err = store.put_image(path, data)
        if ok:
            index[sha] = path
            saved.append({"slot": it["slot"], "label": it["label"], "comment": it["comment"],
                          "path": path, "kb": round(len(data) / 1024.0)})
        else:
            errs.append("%s مش اتحفظت: %s" % (it["label"], err))
    return saved, errs


def clear_entry_images():
    for i in (1, 2):
        try:
            st.session_state.pop("e_img_change_%d" % i, None)
        except Exception:
            pass
    for i in range(1, 11):
        try:
            st.session_state.pop("e_acc_img_%d" % i, None)
            st.session_state.pop("e_run_img_%d" % i, None)
            st.session_state.pop("e_run_note_%d" % i, None)
        except Exception:
            pass


# ------------------------------------------------------------------ PDF
AMIRI_URL = "https://raw.githubusercontent.com/google/fonts/main/ofl/amiri/Amiri-Regular.ttf"
PDF_FONT = "amiri"
def head_display_pairs(rec):
    """بيانات رئيسية للعرض والطباعة: الانتاج بالقطعة وزمن الدورة بالساعات."""
    cyc = ""
    for prm in (rec.get("params") or []):
        if prm.get("group") == "times" and prm.get("param_name") == "cycle_time":
            cyc = prm.get("value", "")
            break
    out = []
    if rec.get("product_id"):
        out.append(("كود المنتج", rec.get("product_id")))
    if rec.get("product_name"):
        out.append(("وصف المنتج", rec.get("product_name")))
    for k, lbl in HEADER_LABELS:
        v = rec.get(k, "")
        if v in ("", None):
            continue
        if k == "scrap_ratio":
            v = scrap_pct_val(v)
        if k == "hourly_output":
            v = "%s قطعة" % v
        out.append((lbl, v))
        if k == "hourly_output" and cyc:
            out.append(("زمن الدورة (s)", cyc))
            cyc = ""
    if cyc:
        out.append(("زمن الدورة (s)", cyc))
    return out


MOTION_ORDER = ["mold_close", "mold_open", "hold_pressure", "suck_back", "charge", "ejector_fwd",
                "ejector_bwd", "core_fwd", "core_bwd", "injection"]
MOTION_AR = {"mold_close": "قفل الاسطمبة", "mold_open": "فتح الاسطمبة", "hold_pressure": "التثبيت (الهولد)",
             "suck_back": "السحب (suck)", "charge": "التحضير (charge)", "ejector_fwd": "الطارد للأمام",
             "ejector_bwd": "الطارد للخلف", "core_fwd": "الكور للأمام", "core_bwd": "الكور للخلف",
             "injection": "الحقن (INJECTION)", "times": "الأزمنة (MONITORING)", "heaters": "السخانات",
             "water": "توصيل المياه", "nozzle": "الفرن", "egm": "EGM", "heater_controller": "سخانات الاسطمبة",
             "acceptance": "الفالفات"}
STAGE_AR = {"نوزل طويل": "سخان الفونية"}
PARAM_AR = {"speed": "سرعة %", "pressure": "ضغط bar", "position": "مسافة mm", "time": "زمن s",
            "start position": "start position", "SET": "SET", "ACTUAL": "ACTUAL", "NO": "NO",
            "boiler_type": "نوع البويلر", "lines": "خطوط", "pipe_dia": "قطر الماسورة mm",
            "delay_time": "تأخير s", "option": "اختيار", "water_temp_source": "مصدر حرارة المياه",
            "back_pressure": "back pressure (bar)",
            "cycle_time": "زمن الدورة s"}


PDF_SYS_FONTS = ("/usr/share/fonts/truetype/noto/NotoSansArabic-Regular.ttf",
                 "/usr/share/fonts/truetype/noto/NotoSansArabic-Medium.ttf",
                 "/usr/share/fonts/truetype/freefont/FreeSerif.ttf",
                 "/usr/share/fonts/truetype/freefont/FreeSans.ttf",
                 "/usr/share/fonts/truetype/amiri/Amiri-Regular.ttf",
                 "/usr/share/fonts/truetype/gentium/GentiumPlus-Regular.ttf")
_FONT_DL_TRIED = {"done": False}


def pdf_font_path():
    """خط عربي للـPDF: من الريبو، وإلا من خطوط السيرفر، وإلا بيحاول ينزّله مرة واحدة.
    الفشل مش بيتخزن في الكاش — أول ما الخط يبقى متاح الطباعة العربية ترجع لوحدها."""
    import urllib.request
    for rel in ("fonts/Amiri-Regular.ttf", "Amiri-Regular.ttf",
                "fonts/NotoNaskhArabic-Regular.ttf", "NotoNaskhArabic-Regular.ttf"):
        for p in (find_named_file(rel), rel):
            try:
                if p and os.path.exists(p) and os.path.getsize(p) > 100000:
                    return p
            except Exception:
                pass
    for p in PDF_SYS_FONTS:
        try:
            if os.path.exists(p) and os.path.getsize(p) > 100000:
                return p
        except Exception:
            pass
    out = os.path.join(tempfile.gettempdir(), "amiri_ar.ttf")
    try:
        if os.path.exists(out) and os.path.getsize(out) > 100000:
            return out
    except Exception:
        pass
    if not _FONT_DL_TRIED["done"]:
        _FONT_DL_TRIED["done"] = True
        try:
            with urllib.request.urlopen(AMIRI_URL, timeout=6) as _r:
                _raw = _r.read()
            if len(_raw) > 100000:
                with open(out, "wb") as _fh:
                    _fh.write(_raw)
                return out
        except Exception:
            pass
    return None


def _pdf_ascii(s):
    """نص آمن للخطوط المدمجة: بيشيل أي حرف مش لاتيني بدل ما الطباعة تفشل."""
    out = "".join(ch if ord(ch) < 256 else " " for ch in str(s or ""))
    return re.sub(r"\s+", " ", out).strip()


def _pdf_fallback(pdf):
    """لو مفيش خط عربي: نطبع بخط مدمج، وأي نص عربي بيتشال بدل ما الصفحة تفشل."""
    for _m in ("cell", "multi_cell", "text"):
        _fn = getattr(pdf, _m, None)
        if _fn is None:
            continue
        def _wrap(_orig, _name):
            def _inner(*a, **kw):
                a = list(a)
                for _i, _v in enumerate(a):
                    if isinstance(_v, str):
                        a[_i] = _pdf_ascii(_v)
                for _k in ("text", "txt"):
                    if isinstance(kw.get(_k), str):
                        kw[_k] = _pdf_ascii(kw[_k])
                return _orig(*a, **kw)
            return _inner
        setattr(pdf, _m, _wrap(_fn, _m))
    return pdf


def _pdf_font(pdf, size=10):
    try:
        pdf.set_font(PDF_FONT, size=size)
    except Exception:
        pdf.set_font("Helvetica", size=size)


def _pdf_title(pdf, text, size=14):
    _pdf_font(pdf, size)
    pdf.set_fill_color(226, 238, 231)
    pdf.cell(0, 9, text, align="R", fill=True, new_x="LMARGIN", new_y="NEXT")
    pdf.ln(1.5)


def _pdf_sub(pdf, text):
    _pdf_font(pdf, 11)
    pdf.set_text_color(20, 90, 70)
    pdf.cell(0, 7, text, align="R", new_x="LMARGIN", new_y="NEXT")
    pdf.set_text_color(0, 0, 0)
    pdf.ln(0.5)


def _pdf_kv(pdf, pairs):
    """جدول بسيط: خانة ويمينها قيمتها (RTL)."""
    _pdf_font(pdf, 9)
    with pdf.table(text_align="RIGHT", line_height=5.5, padding=1.2, first_row_as_headings=False,
                   col_widths=(125, 61), borders_layout="SINGLE_TOP_LINE") as table:
        for k, v in pairs:
            row = table.row()
            row.cell(str(v))
            row.cell(str(k))
    pdf.ln(1)


def _pdf_grid(pdf, headers, rows):
    """جدول مراحل: عمود لكل بارامتر (من اليمين) وصف لكل مرحلة."""
    _pdf_font(pdf, 9)
    try:
        from fpdf.fonts import FontFace
        _hs = FontFace(emphasis="", fill_color=(226, 238, 231))
    except Exception:
        _hs = None
    with pdf.table(text_align="RIGHT", line_height=5.5, padding=1.2, headings_style=_hs) as table:
        head = table.row()
        for h in reversed(headers):
            head.cell(str(h))
        for r in rows:
            row = table.row()
            for c in reversed([str(x) for x in r]):
                row.cell(c)
    pdf.ln(1)


PDF_PHOTO_PER_PAGE = 2
PDF_PHOTO_W_MM = 148
PDF_PHOTO_H_MM = 96


def pdf_photo_label(im):
    """عنوان الصورة في الـPDF: الاسم اللي اتسجل، ولو مفيش — من رقم الخانة."""
    lab = (im.get("label") or "").strip()
    if lab:
        return lab
    slot = str(im.get("slot") or "").strip()
    tail = slot.rsplit("_", 1)[-1] if slot else ""
    if slot.startswith("acc_"):
        return "معايير القبول — صورة %s" % tail
    if slot.startswith("run_"):
        return "SOP التشغيل — ملاحظة %s" % tail
    if slot.startswith("change_"):
        return "تغيير البارامتر — %s" % tail
    return slot or "صورة"


def pdf_photo_bytes(store, path):
    """بايتات الصورة جاهزة للطباعة: مصغّرة وبـJPEG عشان الملف ما يكبرش."""
    if not path or store is None:
        return None
    try:
        raw = store.get_image(path)
    except Exception:
        raw = None
    if not raw:
        return None
    try:
        im = Image.open(BytesIO(raw))
        im.load()
        if im.mode not in ("RGB", "L"):
            im = im.convert("RGB")
        w, h = im.size
        if w > 1000 and h:
            im = im.resize((1000, max(1, int(h * 1000.0 / w))), Image.LANCZOS)
        buf = BytesIO()
        im.save(buf, "JPEG", quality=72, optimize=True)
        return buf.getvalue()
    except Exception:
        return raw


def _pdf_rtl(text):
    """علامة RTL حوالين النص: من غيرها الأرقام والكلمات اللاتينية بتتقفز لأول السطر."""
    t = str(text or "")
    if not t:
        return t
    return "\u200f" + t + "\u200f"


def _pdf_photo_block(pdf, cap, comment, raw):
    """صورة واحدة بعنوانها وتعليقها. بترجع True لو اتحطت."""
    from fpdf import FPDF  # noqa: F401  (للتأكد إن المكتبة موجودة)
    try:
        im = Image.open(BytesIO(raw))
        iw, ih = im.size
    except Exception:
        iw, ih = 4, 3
    w = PDF_PHOTO_W_MM
    h = w * float(ih) / float(iw or 4)
    if h > PDF_PHOTO_H_MM:
        h = PDF_PHOTO_H_MM
        w = h * float(iw) / float(ih or 3)
    # لو العنوان والصورة والتعليق مش داخلين في الصفحة، نبدأ صفحة جديدة قبل العنوان
    need = 6 + h + 8 + (12 if comment else 0)
    try:
        if pdf.get_y() + need > pdf.page_break_trigger:
            pdf.add_page()
    except Exception:
        pass
    pdf.set_x(pdf.l_margin)
    _pdf_font(pdf, 9)
    pdf.set_text_color(20, 90, 70)
    pdf.cell(0, 6, _pdf_rtl(cap), align="R", new_x="LMARGIN", new_y="NEXT")
    pdf.set_text_color(0, 0, 0)
    x = (210 - w) / 2.0
    try:
        pdf.image(BytesIO(raw), x=x, w=w, h=h, keep_aspect_ratio=True)
    except Exception:
        pdf.set_x(pdf.l_margin)
        _pdf_font(pdf, 9)
        pdf.cell(0, 5, "الصورة مش قابلة للطباعة (ملف غير مقروء)", align="R",
                 new_x="LMARGIN", new_y="NEXT")
        return False
    if comment:
        pdf.set_x(pdf.l_margin)
        _pdf_font(pdf, 8)
        pdf.multi_cell(0, 5, _pdf_rtl(comment), align="R")
    pdf.ln(2)
    return True


def pdf_add_photos(pdf, imgs, per_page=PDF_PHOTO_PER_PAGE):
    """يحط صور الإعداد في الـPDF: صورتين في الصفحة، وكل واحدة بعنوانها وتعليقها."""
    st_ = get_store()
    placed = 0
    missing = 0
    for im in (imgs or []):
        if not isinstance(im, dict):
            im = {"path": str(im)}
        cap = pdf_photo_label(im)
        comment = (im.get("comment") or "").strip()
        raw = pdf_photo_bytes(st_, im.get("path", ""))
        if not raw:
            missing += 1
            pdf.set_x(pdf.l_margin)
            _pdf_font(pdf, 9)
            pdf.set_text_color(150, 30, 30)
            pdf.multi_cell(0, 5, _pdf_rtl("%s — الصورة مش متاحة (%s)" % (cap, im.get("path", ""))), align="R")
            pdf.set_text_color(0, 0, 0)
            continue
        if _pdf_photo_block(pdf, cap, comment, raw):
            placed += 1
    return placed, missing


def build_setup_pdf(rec):
    """PDF الإعداد على ترتيب الفورم الورقي. بيرجع (bytes, رسالة الخطأ)."""
    try:
        from fpdf import FPDF
    except Exception:
        return None, "مكتبة PDF مش متوفرة (fpdf2)"
    font = pdf_font_path()
    pdf = FPDF(format="A4")
    pdf.set_auto_page_break(True, margin=12)
    pdf.set_margins(12, 12, 12)
    if font:
        pdf.add_font(PDF_FONT, "", font)
        try:
            pdf.set_text_shaping(True)
        except Exception:
            pass
    else:
        # مفيش خط عربي: نطبع بخط مدمج ونشيل العربي بدل ما نرفض الطباعة
        _pdf_fallback(pdf)
    pdf.add_page()

    _pdf_title(pdf, "setting sheet — %s" % rec.get("setup_id", ""), 15)
    _pdf_font(pdf, 9)
    pdf.cell(0, 6, "الحالة: %s   |   المصدر: %s   |   الاعتماد: %s %s"
             % (rec.get("status", ""), rec.get("source", ""), rec.get("approved_by", ""), rec.get("approved_date", "")),
             align="R", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(1)

    _pdf_sub(pdf, "بيانات رئيسية")
    _pdf_kv(pdf, head_display_pairs(rec))

    params = rec.get("params") or []
    by_group = {}
    for prm in params:
        by_group.setdefault(prm.get("group", ""), []).append(prm)

    for grp in MOTION_ORDER:
        rows_p = by_group.get(grp) or []
        if not rows_p:
            continue
        cols = []
        for prm in rows_p:
            if prm.get("param_name") not in cols:
                cols.append(prm.get("param_name"))
        stages = []
        for prm in rows_p:
            st_ = str(prm.get("stage", ""))
            if st_ and st_ not in stages:
                stages.append(st_)
        if not stages:
            _pdf_sub(pdf, MOTION_AR.get(grp, grp))
            _pdf_kv(pdf, [(PARAM_AR.get(prm.get("param_name"), prm.get("param_name")), prm.get("value", ""))
                          for prm in rows_p])
            continue
        stages.sort(key=lambda x: (len(x), x))
        _pdf_sub(pdf, MOTION_AR.get(grp, grp))
        grid_rows = []
        for st_ in stages:
            line = ["مرحلة %s" % st_]
            for c in cols:
                hit = next((x for x in rows_p if str(x.get("stage", "")) == st_ and x.get("param_name") == c), None)
                val = hit.get("value", "") if hit else ""
                unit = (hit.get("unit", "") if hit else "") or ""
                line.append(("%s %s" % (val, unit)).strip() if val else "")
            grid_rows.append(line)
        _pdf_grid(pdf, ["المرحلة"] + [PARAM_AR.get(c, c) for c in cols], grid_rows)

    for grp in ("heaters", "water", "nozzle", "egm", "heater_controller"):
        rows_p = by_group.get(grp) or []
        if not rows_p:
            continue
        if grp == "heaters":
            rows_p = sorted(rows_p, key=lambda x: (0 if x.get("stage") in STAGE_AR else 1,
                                                   str(x.get("stage", ""))))
        _pdf_sub(pdf, MOTION_AR.get(grp, grp))
        _pdf_kv(pdf, [("%s %s" % (PARAM_AR.get(prm.get("param_name"), prm.get("param_name")),
                                  STAGE_AR.get(prm.get("stage", ""), prm.get("stage", ""))), prm.get("value", ""))
                      for prm in rows_p])

    acc = by_group.get("acceptance") or []
    if acc:
        _pdf_sub(pdf, "الفالفات")
        items = {}
        for prm in acc:
            m = re.match(r"G(\d+) (.+)$", str(prm.get("param_name", "")))
            if not m:
                continue
            g = "G" + m.group(1)
            items.setdefault(g, {})[m.group(2)] = prm.get("value", "")
        rows_acc = []
        for g in sorted(items, key=lambda x: int(x[1:])):
            d = items[g]
            rows_acc.append([g, d.get("نوع", ""), d.get("قيمة 1", ""), d.get("قيمة 2", "")])
        if rows_acc:
            _pdf_grid(pdf, ["البند", "النوع", "delay", "open"], rows_acc)

    changes = [(lbl, rec.get(k, "")) for k, lbl in
               (("reason_of_change", "سبب التغيير 1"), ("reason_of_change_2", "سبب التغيير 2"),
                ("note_of_startup", "ملاحظات بدء التشغيل"), ("water_notes", "ملاحظات توصيل المياه"))]
    changes = [(l, v) for l, v in changes if v not in ("", None)]
    if changes:
        _pdf_sub(pdf, "تغييرات الباراميتر")
        _pdf_kv(pdf, changes)

    if rec.get("min_dryer_capacity") or rec.get("dryer_check"):
        _pdf_sub(pdf, "حساب المجفف")
        _pdf_kv(pdf, [("استهلاك الخامة (كجم/ساعة)", rec.get("dryer_kg_h", "") or "—"),
                      ("أقل سعة مجفف مطلوبة (كجم)", rec.get("min_dryer_capacity", "") or "—"),
                      ("سعة مجفف الماكينة (كجم)", rec.get("drying_capacity", "") or "—"),
                      ("النتيجة", rec.get("dryer_check", "") or "—")])

    imgs = rec.get("images") or []
    if imgs:
        _pdf_sub(pdf, "الصور (%d)" % len(imgs))
        _pdf_font(pdf, 8)
        pdf.cell(0, 5, "نفس الصور المرفوعة مع الإعداد — صورتين في الصفحة، وكل صورة بعنوانها وتعليقها.",
                 align="R", new_x="LMARGIN", new_y="NEXT")
        pdf.ln(1)
        _placed, _missing = pdf_add_photos(pdf, imgs)
        if _missing:
            _pdf_font(pdf, 8)
            pdf.cell(0, 5, "صور مش متاحة وقت الطباعة: %d من %d (الملفات في images/%s/)."
                     % (_missing, len(imgs), rec.get("setup_id", "")),
                     align="R", new_x="LMARGIN", new_y="NEXT")

    _pdf_font(pdf, 8)
    pdf.set_text_color(110, 110, 110)
    pdf.cell(0, 5, "دليل المصنع — %s — صفحة %d" % (datetime.now().strftime("%d/%m/%Y"), pdf.page_no()), align="C")
    try:
        return bytes(pdf.output()), ""
    except Exception as e:
        return None, "الـPDF مش اتعمل: %s" % type(e).__name__


# ------------------------------------------------------------------ نموذج الإدخال
ENTRY_MOTIONS = [
    ("mold_close", "قفل الاسطمبة", [("speed", "سرعة", "%"), ("pressure", "ضغط", "bar"), ("position", "مسافة", "mm")]),
    ("mold_open", "فتح الاسطمبة", [("speed", "سرعة", "%"), ("pressure", "ضغط", "bar"), ("position", "مسافة", "mm")]),
    ("hold_pressure", "التثبيت (الهولد)", [("pressure", "ضغط", "bar"), ("speed", "سرعة", "%"), ("time", "زمن", "s")]),
    ("suck_back", "السحب (suck)", [("speed", "سرعة", "%"), ("pressure", "ضغط", "bar"), ("position", "مسافة", "mm")]),
    ("charge", "التحضير (charge)", [("speed", "سرعة", "%"), ("pressure", "ضغط", "bar"),
                                    ("back_pressure", "back pressure", "bar"),
                                    ("position", "مسافة", "mm"), ("time", "زمن", "s")]),
    ("ejector_fwd", "الطارد للأمام (EJECTOR forward)", [("speed", "سرعة", "%"), ("pressure", "ضغط", "bar"), ("position", "مسافة", "mm"), ("time", "زمن", "s")]),
    ("ejector_bwd", "الطارد للخلف (ejector backward)", [("speed", "سرعة", "%"), ("pressure", "ضغط", "bar"), ("position", "مسافة", "mm"), ("time", "زمن", "s")]),
    ("core_fwd", "الكور للأمام (core forward)", [("speed", "سرعة", "%"), ("pressure", "ضغط", "bar"), ("time", "زمن", "s"), ("start position", "start position", "")]),
    ("core_bwd", "الكور للخلف (core backward)", [("speed", "سرعة", "%"), ("pressure", "ضغط", "bar"), ("time", "زمن", "s"), ("start position", "start position", "")]),
    ("injection", "الحقن (INJECTION)", [("speed", "سرعة", "%"), ("pressure", "ضغط", "bar"), ("position", "مسافة", "mm")]),
]
ENTRY_DELAYS = {"ejector_fwd": ("ejector_fwd_delay", "تأخير الطارد للأمام"), "ejector_bwd": ("ejector_bwd_delay", "تأخير الطارد للخلف"),
                "core_fwd": ("core_fwd_delay", "تأخير الكور للأمام"), "core_bwd": ("core_bwd_delay", "تأخير الكور للخلف")}
ENTRY_TOL_GROUPS = {"hold_pressure", "injection"}
ENTRY_MOTION_TIME = {"mold_close": "mold_close_time", "mold_open": "mold_open_time"}
ENTRY_TIMES = [("injection_time", "زمن الحقن", "s"), ("cooling_time", "زمن التبريد", "s"),
               ("mold_protection", "حماية الاسطمبة", "s"), ("actual_pressure", "الضغط الفعلي", "bar"),
               ("cushion", "المخدة (Cushion)", "mm"), ("mold_open_time", "زمن فتح الاسطمبة", "s"),
               ("mold_close_time", "زمن قفل الاسطمبة", "s")]
VALVE_CHOICES = ["", "24V DC", "220V AC"]
ENTRY_HEAD_EXTRA = [("model", "الموديل"), ("compressor_pressure", "ضغط الكومبروسر (bar)"),
                    ("air_pipe_dia", "قطر ماسورة الهواء"), ("nozzle_rd", "نوزل الاسطمبة (mm)"),
                    ("robot_speed", "سرعة الروبوت"), ("robot_time", "زمن الروبوت (ث)"),
                    ("quality_handling", "QUALITY HANDLING"), ("hr_type", "نوع سخانات الاسطمبة"),
                    ("drying_temp", "درجة حرارة التجفيف (C ±10)"),
                    ("purge_in_out", "s.up purge in/out"), ("hot_runner_count", "عدد سخانات الاسطمبة")]


def linked_sops(data, mold):
    """SOPs اللي الشيت بيقول إنها بتنطبق على الاسطمبة دي (عمود ينطبق علي)."""
    key = code_key(mold or "")
    if not key:
        return []
    out = []
    for s in data.get("sops", []):
        blob = code_key(" ".join([s.get("applies_to", "")] + list(s.get("machines", []))))
        if key and key in blob:
            out.append(s)
    return out


def _lookup_row(data, kind, field, code):
    """أول سطر في القايمة اللي الكود بتاعه يساوي الكود المدخل (بعد التنظيف)."""
    k = code_key(code)
    return next((x for x in data.get(kind, []) if code_key(x.get(field, "")) == k), None)


def _lookup_part(data, code):
    return _lookup_row(data, "parts", "part_code", code)


def _lookup_resin(data, code):
    return _lookup_row(data, "resins", "resin_code", code)


def _lookup_mold(data, code):
    return _lookup_row(data, "molds", "mold_code", code)


def _lookup_machine(data, no):
    k = code_key(no)
    hit = next((m for m in data.get("machines", []) if code_key(m.get("machine_no", "")) == k), None)
    if hit is None:
        d = re.sub(r"\D", "", str(no))
        if d:
            hit = next((m for m in data.get("machines", [])
                        if re.sub(r"\D", "", str(m.get("machine_no", ""))) == d), None)
    return hit


def _entry_num(label, key, unit="", step=1.0, mn=None, mx=None, hidden=False):
    if unit and not hidden:
        label = "%s (%s)" % (label, unit)
    return st.number_input(label, value=None, step=step, min_value=mn, max_value=mx, key=key,
                           label_visibility="collapsed" if hidden else "visible",
                           placeholder=("%s %s" % (label, unit)).strip() if hidden else None)


def _stage_table(fields, group, n):
    """جدول المراحل: عمود لكل بارامتر، وصف لكل مرحلة."""
    hdr = st.columns(len(fields))
    for j, (pname, plabel, unit) in enumerate(fields):
        with hdr[j]:
            st.markdown('<div class="cat" style="text-align:center">%s</div>' % esc(plabel), unsafe_allow_html=True)
    for i in range(1, n + 1):
        cols = st.columns(len(fields))
        for j, (pname, plabel, unit) in enumerate(fields):
            with cols[j]:
                mx = 100.0 if pname == "speed" else None
                _entry_num(plabel, "e_%s_%s_%d" % (group, pname, i), unit, 1.0, 0.0, mx, hidden=True)
        st.caption("مرحلة %d" % i)


def entry_hourly():
    pieces = _num(st.session_state.get("e_h_cavities") or "")
    cyc = _num(st.session_state.get("e_t_cycle_time") or "")
    if pieces and cyc and cyc > 0:
        return round(3600.0 / cyc * pieces, 1)
    return None


DRYER_MARGIN = 1.2  # هامش أمان 20% فوق أقل سعة


def entry_dryer_calc():
    """حساب شيت dryer calculation: (استهلاك كجم/ساعة، أقل سعة، أقل سعة + هامش 20%)."""
    pieces = _num(st.session_state.get("e_h_cavities") or "")
    cyc = _num(st.session_state.get("e_t_cycle_time") or "")
    w = _num(st.session_state.get("e_h_weight_g") or "")
    hrs = _num(st.session_state.get("e_h_drying_hrs") or "")
    if not (pieces and cyc and cyc > 0 and w and w > 0 and hrs and hrs > 0):
        return None, None, None
    kg_h = (3600.0 / cyc) * pieces * (w / 1000.0)
    base = kg_h * hrs
    return round(kg_h, 2), round(base, 1), round(base * DRYER_MARGIN, 1)


def entry_form(data, links, store, prefill=None):
    """صفحة إدخال setting sheet من الموبايل."""
    prefill = prefill or {}
    st.caption("الحفظ متاح لأي حد — الإعداد بيتحفظ تجريبي. الاعتماد بكود الاعتماد، والتعديل على إعداد معتمد والحذف للمسؤول بكلمة السر.")
    if not st.session_state.get("e_mold") and prefill.get("mold"):
        st.session_state["e_mold"] = prefill["mold"]
    if not st.session_state.get("e_machine") and prefill.get("machine"):
        st.session_state["e_machine"] = prefill["machine"]
    if not store.enabled():
        st.markdown('<div class="warnbox"> الحفظ في الريبو مش مفعّل لسه. اكتب عادي — في الآخر تقدر تنزّل الملف '
                    'وتحتفظ بيه، ومفيش حاجة بتضيع.</div>', unsafe_allow_html=True)
    st.caption(store_diag_line(store))
    draft_panel("entry", "edp", "مسودات setting sheet")
    _dt = " · ".join(x for x in [(st.session_state.get("e_machine") or "").strip(),
                                 (st.session_state.get("e_mold") or "").strip(),
                                 (st.session_state.get("e_date") or "").strip()] if x) or "setting sheet جديد"
    if st.session_state.get("_draft_id"):
        st.markdown('<div class="info">كمّل مسودة محفوظة — وقفت عند: <b>%s</b>. كل اللي كتبته رجع زي ما هو.</div>'
                    % esc(st.session_state.get("_draft_step") or "—"), unsafe_allow_html=True)

    st.markdown('<div class="sec">بيانات رئيسية</div>', unsafe_allow_html=True)
    st.text_input("كود المنتج *", key="e_product")
    prod = (st.session_state.get("e_product") or "").strip()
    if prod != st.session_state.get("_last_prod"):
        st.session_state["_last_prod"] = prod
        p = _lookup_part(data, prod)
        if p:
            st.session_state["e_client"] = p.get("client", "")
            st.session_state["e_product_name"] = p.get("part_name", "")
            st.session_state["e_mold"] = p.get("mold_code", "")
            st.session_state["e_material"] = p.get("resin_code", "")
    st.text_input("وصف المنتج", key="e_product_name")
    st.text_input("العميل *", key="e_client")
    st.text_input("كود الاسطمبة *", key="e_mold")
    st.text_input("كود الخامة *", key="e_material")
    mat = (st.session_state.get("e_material") or "").strip()
    if mat != st.session_state.get("_last_mat"):
        st.session_state["_last_mat"] = mat
        r = _lookup_resin(data, mat)
        if r:
            for k2, src in (("e_h_material_type", "resin_type"), ("e_h_mb_code", "mb_code"),
                            ("e_h_mb_color", "mb_color"), ("e_h_mb_pct", "mb_pct"),
                            ("e_h_scrap_ratio", "scrap_pct"), ("e_h_drying_hrs", "dry_hours"),
                            ("e_h_drying_temp", "dry_temp")):
                v = txt(r.get(src, ""))
                if v:
                    st.session_state[k2] = scrap_pct_val(v) if src == "scrap_pct" else v
    if mat:
        _mat_rec = _lookup_resin(data, mat)
        st.markdown('<div class="sec">تفاصيل الخامة (من جدول الخامات)</div>', unsafe_allow_html=True)
        if _mat_rec:
            st.caption("الخانات دي متجابّة من جدول الخامات — كود الخامة %s — ومربوطة بيه. "
                       "اللي بيتحفظ في الإعداد هو نفس القيم دي." % mat)
            kv_table([("نوع الخامة", _mat_rec.get("resin_type", "")),
                      ("نسبة الكسر (%)", scrap_pct_val(_mat_rec.get("scrap_pct", ""))),
                      ("التجفيف (ساعات)", _mat_rec.get("dry_hours", "")),
                      ("حرارة التجفيف (C)", _mat_rec.get("dry_temp", "")),
                      ("كود الماستر باتش", _mat_rec.get("mb_code", "")),
                      ("لون الماستر باتش", _mat_rec.get("mb_color", "")),
                      ("نسبة الماستر باتش", _mat_rec.get("mb_pct", "")),
                      ("كود الخلطة", _mat_rec.get("mix_code", ""))])
        else:
            st.markdown('<div class="warnbox">كود الخامة <b dir="ltr">%s</b> مش مسجل في جدول الخامات — '
                        'مفيش تفاصيل تتجاب منه. سجّل الخامة الأول أو صحّح الكود.</div>' % esc(mat),
                        unsafe_allow_html=True)
    st.text_input("كود الماستر باتش *", key="e_h_mb_code")
    st.text_input("رقم الماكينة *", key="e_machine")
    mach = (st.session_state.get("e_machine") or "").strip()
    if mach != st.session_state.get("_last_mach"):
        st.session_state["_last_mach"] = mach
        m = _lookup_machine(data, mach)
        if m:
            if txt(m.get("clamp_ton")):
                st.session_state["e_h_clamp_force"] = txt(m.get("clamp_ton"))
            if txt(m.get("hopper")):
                st.session_state["e_h_drying_capacity"] = txt(m.get("hopper")).replace("kg", "").strip()
    mold = (st.session_state.get("e_mold") or "").strip()
    if mold != st.session_state.get("_last_mold"):
        st.session_state["_last_mold"] = mold
        _mr = _lookup_mold(data, mold)
        if _mr and txt(_mr.get("nozzle_r")):
            st.session_state["e_h_nozzle_rd"] = txt(_mr.get("nozzle_r"))
    elif mold and not (st.session_state.get("e_h_nozzle_rd") or "").strip():
        # لو الخانة فاضية والاسطمبة معروفة، نملّيها في أي وقت — مش بس لحظة تغيير الكود
        _mr2 = _lookup_mold(data, mold)
        if _mr2 and txt(_mr2.get("nozzle_r")):
            st.session_state["e_h_nozzle_rd"] = txt(_mr2.get("nozzle_r"))
    c1, c2 = st.columns(2)
    with c1:
        st.number_input("عدد العيون *", value=None, step=1, min_value=0, key="e_h_cavities")
    with c2:
        st.number_input("زمن الدورة (s) *", value=None, step=0.1, min_value=0.0, key="e_t_cycle_time")
    hr = entry_hourly()
    st.caption("الانتاج في الساعة (قطعة): %s" % (("%g قطعة" % hr) if hr else "لسه — محتاج عدد العيون وزمن الدورة"))
    st.caption("الانتاج في الساعة = 3600 ÷ زمن الدورة × عدد العيون")
    c1, c2 = st.columns(2)
    with c1:
        st.text_input("قوة القفل (TON، من الماكينة)", key="e_h_clamp_force")
    with c2:
        st.text_input("سعة المجفف (كجم، من الماكينة)", key="e_h_drying_capacity")
    c1, c2 = st.columns(2)
    with c1:
        st.text_input("وزن المنتج (جرام)", key="e_h_weight_g")
    with c2:
        st.text_input("ساعات التجفيف (من الخامة)", key="e_h_drying_hrs")
    _kgh, _base, _req = entry_dryer_calc()
    _capv = _num(st.session_state.get("e_h_drying_capacity") or "")
    if _req:
        st.caption("أقل سعة مجفف مطلوبة: %s كجم — استهلاك %s كجم/ساعة × %s ساعة تجفيف × 1.2 هامش أمان"
                   % (_g(_req), _g(_kgh), _s(st.session_state.get("e_h_drying_hrs"))))
        if _capv and _capv >= _req:
            st.markdown('<div class="info"> مجفف الماكينة %s سعته %s كجم — كافي (المطلوب %s كجم شاملة هامش الأمان ×1.2).</div>'
                        % (esc(_s(st.session_state.get("e_machine"))), esc(_g(_capv)), esc(_g(_req))),
                        unsafe_allow_html=True)
        elif _capv:
            st.markdown('<div class="warnbox"> مجفف الماكينة %s سعته %s كجم — أصغر من المطلوب %s كجم '
                        '(شاملة هامش الأمان ×1.2). الخامة مش هتتجفف كفاية وهتطلع عيوب.</div>'
                        % (esc(_s(st.session_state.get("e_machine"))), esc(_g(_capv)), esc(_g(_req))),
                        unsafe_allow_html=True)
        else:
            st.markdown('<div class="warnbox"> مفيش سعة مجفف مسجلة للماكينة %s — اكتبها عشان نقارنها بالمطلوب '
                        '(%s كجم شاملة هامش الأمان ×1.2).</div>'
                        % (esc(_s(st.session_state.get("e_machine"))), esc(_g(_req))), unsafe_allow_html=True)
    else:
        st.caption("أقل سعة مجفف مطلوبة: لسه — محتاج عدد العيون وزمن الدورة ووزن المنتج وساعات التجفيف")
    st.text_input("نوع الخامة (من الخامة)", key="e_h_material_type")
    c1, c2 = st.columns(2)
    with c1:
        st.text_input("لون الماستر باتش", key="e_h_mb_color")
    with c2:
        st.text_input("نسبة الماستر باتش", key="e_h_mb_pct")
    c1, c2 = st.columns(2)
    with c1:
        st.text_input("نسبة الكسر (%)", key="e_h_scrap_ratio")
    with c2:
        st.selectbox("كهرباء جهاز البلوف", VALVE_CHOICES, key="e_h_valve_gate")
    st.text_input("بلوف الهواء في الاسطمبة", key="e_h_coil_count")
    st.text_input("التاريخ *", key="e_date", value=datetime.now().strftime("%d/%m/%Y"))

    draft_bar("entry", "البيانات الرئيسية", _dt, "ed_s1")

    st.markdown('<div class="sec">التشغيل على الماكينة</div>', unsafe_allow_html=True)
    _lk = linked_sops(data, (st.session_state.get("e_mold") or "").strip())
    if _lk:
        st.caption("SOP مسجلة للاسطمبة دي: %s" % " / ".join(x["sheet"] for x in _lk))
        if not (st.session_state.get("e_h_product_sop") or "").strip():
            st.session_state["e_h_product_sop"] = _lk[0]["sheet"]
    st.text_input("كود / مرجع SOP للمنتج", key="e_h_product_sop",
                  placeholder="مثال: SOP MOLD أو كود الـSOP اللي في الشيت")
    st.text_input("الأدوات المطلوبة", key="e_h_tools_required",
                  placeholder="مثال: مفتاح 17، مفك، ميكرومتر، مفتاح فلتر")
    st.number_input("عدد العمال", value=None, step=1, min_value=1, key="e_h_workers_count")
    st.text_input("ملاحظات", key="e_notes")
    st.caption("الإعداد بيتحفظ تجريبي، وتقدر تعتمده من صفحته بعد المراجعة.")

    draft_bar("entry", "التشغيل على الماكينة", _dt, "ed_s2")

    st.markdown('<div class="sec">بيانات التشغيل — الماكينة</div>', unsafe_allow_html=True)
    st.caption("كل الخانات دي مطلوبة (عليها *) ومفيش حاجة مخفية في قايمة مقفولة.")
    _he1 = [x for x in ENTRY_HEAD_EXTRA
            if x[0] in ("model", "compressor_pressure", "air_pipe_dia", "nozzle_rd", "robot_speed", "robot_time")]
    _cols1 = st.columns(2)
    for _j, (_k, _lbl) in enumerate(_he1):
        with _cols1[_j % 2]:
            st.text_input(_lbl + " *", key="e_h_" + _k)
    draft_bar("entry", "بيانات التشغيل — الماكينة", _dt, "ed_s4")

    st.markdown('<div class="sec">بيانات التشغيل — الاسطمبة والخامة</div>', unsafe_allow_html=True)
    _he2 = [x for x in ENTRY_HEAD_EXTRA if x not in _he1]
    _cols2 = st.columns(2)
    for _j, (_k, _lbl) in enumerate(_he2):
        with _cols2[_j % 2]:
            st.text_input(_lbl + " *", key="e_h_" + _k)
    draft_bar("entry", "بيانات التشغيل — الاسطمبة والخامة", _dt, "ed_s5")

    try:
        cav = _num(st.session_state.get("e_h_cavities") or "")
        wgt = _num(st.session_state.get("e_h_weight_g") or "")
        cap = _num(st.session_state.get("e_h_drying_capacity") or "")
        cyc = _num(st.session_state.get("e_t_cycle_time") or "")
        if cyc and cav and wgt and cap and cyc > 0:
            hour = (3600.0 / cyc) * cav
            kg = hour * wgt / 1000.0
            if kg > 0:
                _hrs = _num(st.session_state.get("e_h_drying_hrs") or "")
                _extra = (" · أقل سعة مطلوبة %s كجم (×1.2)" % esc(_g(round(kg * _hrs * DRYER_MARGIN, 1)))) if _hrs else ""
                st.markdown('<div class="info">حساب التجفيف: %s قطعة/ساعة · %s كجم/ساعة · المخزون في المجفف %s ساعة'
                            '%s (نفس حساب شيت dryer calculation).</div>'
                            % (esc(_g(hour)), esc(_g(round(kg, 2))), esc(_g(round(cap / kg, 2))), _extra),
                            unsafe_allow_html=True)
    except Exception:
        pass

    st.markdown('<div class="sec">الحركات</div>', unsafe_allow_html=True)
    st.caption("اختار عدد المراحل الأول، وبعدها القيم بتظهر في جدول.")
    for group, glabel, fields in ENTRY_MOTIONS:
        with st.expander(glabel):
            n = st.number_input("عدد المراحل", min_value=1, max_value=6, value=1, step=1,
                                key="e_n_%s" % group)
            if group in ENTRY_TOL_GROUPS:
                _entry_num("السماحية ± (اختياري)", "e_tol_%s" % group, "", 1.0, 0.0)
            _stage_table(fields, group, int(n))
            if group in ENTRY_DELAYS:
                _entry_num(ENTRY_DELAYS[group][1], "e_delay_" + group, "s", 0.1, 0.0)
            if group == "hold_pressure":
                st.text_input("SWITCH OVER (مسافة أو زمن — مثال: 40 mm أو 2 s)", key="e_switch")
            if group in ENTRY_MOTION_TIME:
                _tk = ENTRY_MOTION_TIME[group]
                _tlbl = dict((x[0], x[1]) for x in ENTRY_TIMES).get(_tk, _tk)
                _entry_num(_tlbl, "e_t_" + _tk, "s", 0.1, 0.0)
            draft_bar("entry", "الحركات — %s" % glabel, _dt, "ed_m_%s" % group)

    with st.expander("الأزمنة (MONITORING)"):
        cols = st.columns(2)
        _moved = set(ENTRY_MOTION_TIME.values())
        for j, (k, lbl, u) in enumerate(ENTRY_TIMES):
            if k in _moved:
                continue
            with cols[j % 2]:
                _entry_num(lbl, "e_t_" + k, u, 0.1, 0.0)
    with st.expander("السخانات"):
        c1, c2 = st.columns(2)
        with c1:
            _entry_num("سخان الفونية SET", "e_heaters_SET_nz", "C", 1.0, 0.0)
        with c2:
            _entry_num("سخان الفونية ACTUAL", "e_heaters_ACTUAL_nz", "C", 1.0, 0.0)
        nz = st.number_input("عدد المناطق", min_value=1, max_value=8, value=1, step=1, key="e_n_heaters")
        for i in range(1, int(nz) + 1):
            st.markdown('<div class="sub">منطقة %d</div>' % i, unsafe_allow_html=True)
            c1, c2 = st.columns(2)
            with c1:
                _entry_num("SET", "e_heaters_SET_%d" % i, "C", 1.0, 0.0)
            with c2:
                _entry_num("ACTUAL", "e_heaters_ACTUAL_%d" % i, "C", 1.0, 0.0)
    with st.expander("المياه"):
        st.text_input("مصدر المياه (chiller ...)", key="e_water_src")
        for stage, lbl in (("ثابت", "الجزء الثابت"), ("متحرك", "الجزء المتحرك"), ("JAW", "JAW"), ("SLIDER", "SLIDER")):
            st.markdown('<div class="sub">%s</div>' % lbl, unsafe_allow_html=True)
            c1, c2 = st.columns(2)
            with c1:
                _entry_num("SET", "e_water_%s_SET" % stage, "C", 1.0, 0.0)
            with c2:
                _entry_num("ACTUAL", "e_water_%s_ACTUAL" % stage, "C", 1.0, 0.0)
            c1, c2 = st.columns(2)
            with c1:
                st.text_input("نوع البويلر", key="e_water_%s_boiler_type" % stage)
            with c2:
                st.text_input("عدد الخطوط", key="e_water_%s_lines" % stage)
            st.text_input("قطر الماسورة", key="e_water_%s_pipe_dia" % stage)
    with st.expander("الفرن"):
        for stage, lbl in (("advance", "تقدم النوزل"), ("retract", "رجوع النوزل")):
            st.markdown('<div class="sub">%s</div>' % lbl, unsafe_allow_html=True)
            cols = st.columns(2)
            for j, (p2, u) in enumerate((("speed", "%"), ("pressure", "bar"), ("time", "s"))):
                with cols[j % 2]:
                    _entry_num(p2, "e_nozzle_%s_%s" % (stage, p2), u, 0.1, 0.0)
        st.text_input("اختيار رجوع النوزل (yes / no)", key="e_nozzle_option")
    with st.expander("EGM"):
        cols = st.columns(2)
        for j, (p2, lbl, u) in enumerate((("delay_time", "زمن التأخير", "s"), ("pressure", "الضغط", "bar"), ("time", "الزمن", "s"))):
            with cols[j % 2]:
                _entry_num(lbl, "e_egm_" + p2, u, 0.1, 0.0)
    with st.expander("سخانات الاسطمبة"):
        if not st.session_state.get("e_hc_rows"):
            st.session_state["e_hc_rows"] = 1
        _hc_n = max(1, min(8, int(_num(st.session_state.get("e_hc_rows")) or 1)))
        for pair in range(1, _hc_n + 1):
            c1, c2 = st.columns(2)
            with c1:
                _entry_num("%d NO" % pair, "e_hc_NO_%d" % pair, "", 1.0, 0.0)
            with c2:
                _entry_num("%d SET" % pair, "e_hc_SET_%d" % pair, "", 1.0, 0.0)
        if _hc_n < 8:
            if st.button("+ صف", key="e_hc_add"):
                st.session_state["e_hc_rows"] = _hc_n + 1
                st.rerun()
    with st.expander("الفالفات (G1 - G30)"):
        st.caption("كل بند: النوع (A أو B) وقيمتين (delay و open). زوّد العدد لحد 30 لو الاسطمبة بلفاتها أكتر.")
        _g_n = st.number_input("عدد الفالفات المسجلة", min_value=1, max_value=30, value=1, step=1, key="e_g_n")
        for i in range(1, int(_g_n) + 1):
            st.markdown('<div class="sub">G%d</div>' % i, unsafe_allow_html=True)
            cols = st.columns(3)
            with cols[0]:
                st.selectbox("النوع", ["", "A", "B"], key="e_g_%d_type" % i, label_visibility="collapsed")
            with cols[1]:
                st.text_input("delay", key="e_g_%d_v1" % i, label_visibility="collapsed", placeholder="delay")
            with cols[2]:
                st.text_input("open", key="e_g_%d_v2" % i, label_visibility="collapsed", placeholder="open")
        st.text_area("ملاحظات الفالفات", key="e_acceptance_notes", height=80)
    with st.expander("معايير قبول الجودة للمنتج"):
        st.caption("الصورة بتتصغر لوحدها قبل الحفظ (تحت 480 كيلوبايت).")
        for i in range(1, 11):
            st.markdown('<div class="sub">صورة %d</div>' % i, unsafe_allow_html=True)
            st.text_input("تعليق الصورة %d" % i, key="e_acc_cmt_%d" % i)
            st.file_uploader("اختر صورة %d" % i, type=IMG_TYPES, key="e_acc_img_%d" % i)
    with st.expander("SOP للتشغيل (10 ملاحظات وصور — اختياري)"):
        st.caption("كل ملاحظة صورة واحدة. سيب اللي مش محتاجه فاضي — الحفظ مش بيقف على عدد، وكل منتج ليه ملاحظاته.")
        for i in range(1, 11):
            st.markdown('<div class="sub">ملاحظة %d</div>' % i, unsafe_allow_html=True)
            st.text_input("ملاحظة التشغيل %d" % i, key="e_run_note_%d" % i)
            st.file_uploader("صورة %d (اختياري)" % i, type=IMG_TYPES, key="e_run_img_%d" % i)
    with st.expander("تغييرات الباراميتر"):
        st.caption("كل تغيير: السبب + صورة لو محتاج.")
        st.text_area("سبب التغيير 1", key="e_reason", height=70)
        st.file_uploader("صورة التغيير 1 (اختياري)", type=IMG_TYPES, key="e_img_change_1")
        st.text_area("سبب التغيير 2", key="e_reason2", height=70)
        st.file_uploader("صورة التغيير 2 (اختياري)", type=IMG_TYPES, key="e_img_change_2")
        st.text_area("ملاحظات بدء التشغيل (Note of start up)", key="e_startup", height=70)
        st.text_area("ملاحظات توصيل المياه", key="e_water_notes", height=70)

    draft_bar("entry", "الحركات والقيم", _dt, "ed_s3")

    head = {"mold_id": (st.session_state.get("e_mold") or "").strip(),
            "machine_id": (st.session_state.get("e_machine") or "").strip(),
            "product_id": (st.session_state.get("e_product") or "").strip(),
            "product_name": (st.session_state.get("e_product_name") or "").strip(),
            "client": (st.session_state.get("e_client") or "").strip(),
            "material_id": (st.session_state.get("e_material") or "").strip(),
            "date": (st.session_state.get("e_date") or "").strip(),
            "status": "تجريبي",
            "notes": (st.session_state.get("e_notes") or "").strip(),
            "reason_of_change": (st.session_state.get("e_reason") or "").strip(),
            "reason_of_change_2": (st.session_state.get("e_reason2") or "").strip(),
            "water_notes": (st.session_state.get("e_water_notes") or "").strip(),
            "note_of_startup": (st.session_state.get("e_startup") or "").strip(),
            "acceptance_notes": (st.session_state.get("e_acceptance_notes") or "").strip()}
    for k, _ in ENTRY_HEAD_EXTRA:
        head[k] = _s(st.session_state.get("e_h_" + k))
    for k in ("mb_code", "mb_color", "mb_pct", "material_type", "scrap_ratio", "clamp_force", "drying_capacity",
              "valve_gate", "coil_count", "cavities", "weight_g", "drying_hrs"):
        head[k] = _s(st.session_state.get("e_h_" + k))
    head["scrap_ratio"] = _s(scrap_pct_val(head.get("scrap_ratio", "")))
    head["product_sop"] = (st.session_state.get("e_h_product_sop") or "").strip()
    # SOP للتشغيل: ملاحظات وصور بيكتبها هو، وكل منتج ليه ملاحظاته
    head["run_sop"] = [{"n": i, "note": _s(st.session_state.get("e_run_note_%d" % i))[:300]}
                       for i in range(1, 11)
                       if _s(st.session_state.get("e_run_note_%d" % i))]
    head["tools_required"] = (st.session_state.get("e_h_tools_required") or "").strip()
    _wc = st.session_state.get("e_h_workers_count")
    head["workers_count"] = str(int(_wc)) if _wc else ""
    head["hourly_output"] = _g(entry_hourly()) if entry_hourly() else ""
    _kgh2, _base2, _req2 = entry_dryer_calc()
    head["min_dryer_capacity"] = _g(_req2) if _req2 else ""
    head["dryer_kg_h"] = _g(_kgh2) if _kgh2 else ""
    _capv2 = _num(head.get("drying_capacity") or "")
    if _req2 and _capv2:
        head["dryer_check"] = "كافي" if _capv2 >= _req2 else "صغير"
    else:
        head["dryer_check"] = ""
    params = entry_params()
    return head, params


def entry_params():
    """يبني قايمة البارامترات من خانات الصفحة."""
    P = []

    def add(group, stage, name, val, unit="", lo="", hi=""):
        if val is None or (isinstance(val, str) and not val.strip()):
            return
        vv = _g(float(val)) if isinstance(val, float) else str(val).strip()
        P.append({"group": group, "stage": str(stage), "param_name": name, "value": vv,
                  "unit": unit, "min": lo, "max": hi, "sort_order": str(len(P) + 1), "category": ""})

    for group, _lbl, fields in ENTRY_MOTIONS:
        n = int(st.session_state.get("e_n_%s" % group) or 1)
        tol = st.session_state.get("e_tol_%s" % group) if group in ENTRY_TOL_GROUPS else None
        for i in range(1, n + 1):
            for pname, _pl, unit in fields:
                v = st.session_state.get("e_%s_%s_%d" % (group, pname, i))
                lo = hi = ""
                if v is not None and tol not in (None, 0, 0.0) and pname in ("speed", "pressure", "position", "time"):
                    lo, hi = _g(float(v) - float(tol)), _g(float(v) + float(tol))
                add(group, i, pname, v, unit, lo, hi)
        if group in ENTRY_DELAYS:
            add("times", "", ENTRY_DELAYS[group][0], st.session_state.get("e_delay_" + group), "s")
        if group == "hold_pressure":
            raw = (st.session_state.get("e_switch") or "").strip()
            if raw:
                sv, su = split_unit(raw)
                add("hold_pressure", "", "switch_over", sv, su)
    for k, _lbl, u in ENTRY_TIMES:
        add("times", "", k, st.session_state.get("e_t_" + k), u)
    add("times", "", "cycle_time", st.session_state.get("e_t_cycle_time"), "s")
    nz = int(st.session_state.get("e_n_heaters") or 1)
    for i in range(1, nz + 1):
        add("heaters", i, "SET", st.session_state.get("e_heaters_SET_%d" % i), "C")
        add("heaters", i, "ACTUAL", st.session_state.get("e_heaters_ACTUAL_%d" % i), "C")
    add("heaters", "نوزل طويل", "SET", st.session_state.get("e_heaters_SET_nz"), "C")
    add("heaters", "نوزل طويل", "ACTUAL", st.session_state.get("e_heaters_ACTUAL_nz"), "C")
    add("water", "", "water_temp_source", st.session_state.get("e_water_src"))
    for stage in ("ثابت", "متحرك", "JAW", "SLIDER"):
        add("water", stage, "SET", st.session_state.get("e_water_%s_SET" % stage), "C")
        add("water", stage, "ACTUAL", st.session_state.get("e_water_%s_ACTUAL" % stage), "C")
        add("water", stage, "boiler_type", st.session_state.get("e_water_%s_boiler_type" % stage))
        add("water", stage, "lines", st.session_state.get("e_water_%s_lines" % stage))
        add("water", stage, "pipe_dia", st.session_state.get("e_water_%s_pipe_dia" % stage), "mm")
    for stage in ("advance", "retract"):
        for p2, u in (("speed", ""), ("pressure", ""), ("time", "s")):
            add("nozzle", stage, p2, st.session_state.get("e_nozzle_%s_%s" % (stage, p2)), u)
    add("nozzle", "retract", "option", st.session_state.get("e_nozzle_option"))
    for p2, u in (("delay_time", "s"), ("pressure", ""), ("time", "s")):
        add("egm", "", p2, st.session_state.get("e_egm_" + p2), u)
    for pair in range(1, 9):
        add("heater_controller", pair, "NO", st.session_state.get("e_hc_NO_%d" % pair))
        add("heater_controller", pair, "SET", st.session_state.get("e_hc_SET_%d" % pair))
    for i in range(1, 31):
        add("acceptance", "", "G%d نوع" % i, st.session_state.get("e_g_%d_type" % i))
        add("acceptance", "", "G%d قيمة 1" % i, st.session_state.get("e_g_%d_v1" % i))
        add("acceptance", "", "G%d قيمة 2" % i, st.session_state.get("e_g_%d_v2" % i))
    for line in (st.session_state.get("e_g_rest") or "").splitlines():
        m = re.match(r"^\s*G\s*(\d+)\s*[=:\s]\s*(.*)$", line, re.I)
        if m:
            bits = m.group(2).split()
            if bits:
                if bits[0].upper() in ("A", "B"):
                    add("acceptance", "", "G%s نوع" % m.group(1), bits[0].upper())
                    bits = bits[1:]
                for j, b in enumerate(bits[:2], 1):
                    add("acceptance", "", "G%s قيمة %d" % (m.group(1), j), b)
    return P


def setup_mismatches(data, head):
    """مقارنة العميل وكود المنتج وكود الاسطمبة وكود الخامة بين الشيت والسجلات المسجلة."""
    out = []
    client = txt(head.get("client", "")).strip()
    pid = txt(head.get("product_id", "")).strip()
    mold_id = txt(head.get("mold_id", "")).strip()
    mat = txt(head.get("material_id", "")).strip()
    molds = [m for m in data.get("molds", []) if code_key(m.get("mold_code", "")) == code_key(mold_id)]
    parts = [p for p in data.get("parts", []) if pid and code_key(p.get("part_code", "")) == code_key(pid)]
    # لو في أكتر من سطر بنفس الكود، بنقبل أي سطر متوافق — بنرفض بس لما مفيش ولا سطر متوافق
    if molds:
        agree = [m for m in molds if not client or not txt(m.get("client", "")).strip()
                 or norm(m.get("client", "")) == norm(client)]
        if not agree:
            out.append("الاسطمبة %s مسجلة للعميل %s، والشيت بيقول العميل %s."
                       % (mold_id, txt(molds[0].get("client", "")).strip(), client))
    if parts:
        agree = []
        for p in parts:
            pc = txt(p.get("client", "")).strip()
            pm = txt(p.get("mold_code", "")).strip()
            pr = txt(p.get("resin_code", "")).strip()
            if client and pc and norm(pc) != norm(client):
                continue
            if mold_id and pm and code_key(pm) != code_key(mold_id):
                continue
            if mat and pr and code_key(pr) != code_key(mat):
                continue
            agree.append(p)
        if not agree:
            p = parts[0]
            pc = txt(p.get("client", "")).strip()
            pm = txt(p.get("mold_code", "")).strip()
            pr = txt(p.get("resin_code", "")).strip()
            if client and pc and norm(pc) != norm(client):
                out.append("المنتج %s مسجل للعميل %s، والشيت بيقول العميل %s." % (pid, pc, client))
            if mold_id and pm and code_key(pm) != code_key(mold_id):
                out.append("المنتج %s مسجل على الاسطمبة %s، والشيت بيقول الاسطمبة %s." % (pid, pm, mold_id))
            if mat and pr and code_key(pr) != code_key(mat):
                out.append("المنتج %s مسجل بخامة %s، والشيت بيقول خامة %s." % (pid, pr, mat))
    return out


def entry_errors(head, params, data=None):
    """الخانات المطلوبة: كل اللي عليه * في البيانات الرئيسية + كل بيانات إضافية."""
    errs = []
    has_cycle = any(p.get("group") == "times" and p.get("param_name") == "cycle_time" for p in params)
    req = [("product_id", "كود المنتج"), ("client", "العميل"), ("mold_id", "كود الاسطمبة"),
           ("material_id", "كود الخامة"), ("mb_code", "كود الماستر باتش"), ("machine_id", "رقم الماكينة"),
           ("cavities", "عدد العيون"), ("date", "التاريخ")]
    missing = [lbl for k, lbl in req if not _s(head.get(k))]
    if not has_cycle:
        missing.insert(6, "زمن الدورة (s)")
    missing += [lbl for k, lbl in ENTRY_HEAD_EXTRA if not _s(head.get(k))]
    if missing:
        errs.append("الحفظ متوقف — الخانات دي ناقصة: %s.\n\nكمّل الخانات دي وبعدين احفظ."
                    % "، ".join(missing))
    if not params:
        errs.append("مفيش أي قيمة متسجلة. اكتب على الأقل ضغط الحقن أو أي حركة.")
    _coil = _num(head.get("coil_count"))
    if _coil is not None:
        _gs = set()
        for p in params:
            if p.get("group") != "acceptance":
                continue
            m = re.match(r"^G\s*(\d+)\s", str(p.get("param_name", "")))
            if m and _s(p.get("value")):
                _gs.add(int(m.group(1)))
        if len(_gs) != int(_coil):
            errs.append("عدد البلوف مش متطابق: بلفوف الاسطمبة %d والفالفات المسجلة %d.\n\n"
                        "لازم العددين يتساووا — زوّد العدد من خانة «عدد الفالفات المسجلة» جوه بلوك "
                        "«الفالفات (G1 - G30)» (بياخد لحد 30 بلف) وكمّل G1 لحد آخر بلف، "
                        "أو صحّح عدد البلوف لو الرقم غلط."
                        % (int(_coil), len(_gs)))
    # اختلاف الشيت مع السجلات مش بيمنع الحفظ — بيتحول لملاحظة على الإعداد (setup_mismatches).
    for p in params:
        if p["group"] == "heaters" and _num(p["value"]) is not None and _num(p["value"]) > 500:
            errs.append("حرارة سخان %s خارج المدى (%s)." % (p["param_name"], p["value"]))
            break
    return errs


def entry_preview(head, params):
    st.markdown('<div class="sec">معاينة</div>', unsafe_allow_html=True)
    kv_table([("كود المنتج", head.get("product_id", "")), ("وصف المنتج", head.get("product_name", "")),
              ("الاسطمبة", head.get("mold_id", "")), ("الماكينة", head.get("machine_id", "")),
              ("الخامة", head.get("material_id", "")), ("التاريخ", head.get("date", "")),
              ("SOP المنتج", head.get("product_sop", "")), ("الأدوات المطلوبة", head.get("tools_required", "")),
              ("عدد العمال", head.get("workers_count", "")),
              ("الحالة", head.get("status", "")), ("ملاحظات", head.get("notes", ""))])
    st.markdown('<div class="sec">البارامترات (%d)</div>' % len(params), unsafe_allow_html=True)
    params_table(params)


QUICK_NAME = {"mold_close": "MOLD CLOSE", "mold_open": "MOLD OPEN", "hold_pressure": "HOLD",
              "injection": "INJECTION", "suck_back": "SUCK BACK", "charge": "CHARGE",
              "ejector_fwd": "EJECTOR FWD", "ejector_bwd": "EJECTOR BWD",
              "core_fwd": "CORE FWD", "core_bwd": "CORE BWD"}
WATER_ST = {"ثابت": "FIXED", "متحرك": "MOVABLE", "JAW": "JAW", "SLIDER": "SLIDER"}
WATER_P = {"SET": "SET", "ACTUAL": "ACTUAL", "boiler_type": "BOILER", "lines": "LINES", "pipe_dia": "PIPE DIA"}


def entry_rows(head, params):
    """يرجّه صفوف (اسم البارامتر، القيمة، السماحية) بنفس أسماء quick_params."""
    out, seen = [], {}
    for p in params:
        g, n, stg, v = p["group"], p["param_name"], p["stage"], p["value"]
        if g == "times":
            out.append((n.replace("_", " ").upper(), v, ""))
        elif g == "hold_pressure" and n == "switch_over":
            out.append(("HOLD SWITCH OVER", (v + " " + p.get("unit", "")).strip(), ""))
        elif g in QUICK_NAME:
            key = (QUICK_NAME[g] + " " + n.upper(), "")
            seen.setdefault(key, {})[stg] = v
        elif g == "heaters":
            if stg.isdigit():
                seen.setdefault(("HEATERS " + n, ""), {})[stg] = v
            else:
                out.append(("HEATERS NOZZLE " + n, v, ""))
        elif g == "water":
            if n == "water_temp_source":
                out.append(("WATER TEMP SOURCE", v, ""))
            else:
                out.append(("WATER %s %s" % (WATER_ST.get(stg, stg), WATER_P.get(n, n.upper())), v,
                            (p.get("min") + "-" + p.get("max")) if p.get("min") else ""))
        elif g == "nozzle":
            out.append(("NOZZLE %s %s" % (stg.upper(), n.upper()), v, ""))
        elif g == "egm":
            out.append(("EGM " + n.replace("_", " ").upper(), v, ""))
        elif g == "heater_controller":
            out.append(("HEATER CONTROLLER %s %s" % (stg, n), v, ""))
        else:
            out.append((n, v, ""))
    for (name, _), d in seen.items():
        mx = max([int(x) for x in d if str(x).isdigit()] or [1])
        out.append((name, "/".join(d.get(str(i), "") for i in range(1, mx + 1)), ""))
    return out


def entry_xlsx(head, params):
    """نسخة تُنزّل: quick_settings + quick_params بنفس أسماء الشيتات."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "quick_settings"
    cols = ["setup_id", "mold_no", "machine_no", "product_name", "product_id", "resin_type", "date", "status",
            "notes"] + [k for k in HEADER_KEYS if k not in ("product_name", "resin_type", "date", "notes")]
    ws.append(cols)
    row = {"setup_id": "M%s-%s" % (head.get("machine_id", ""), re.sub(r"[^A-Za-z0-9]", "", head.get("mold_id", ""))),
           "mold_no": head.get("mold_id", ""), "machine_no": head.get("machine_id", ""),
           "product_name": head.get("product_name", ""), "product_id": head.get("product_id", ""),
           "resin_type": head.get("material_id", ""), "date": head.get("date", ""),
           "status": head.get("status", ""), "notes": head.get("notes", "")}
    for k in HEADER_KEYS:
        row.setdefault(k, head.get(k, ""))
    ws.append([row.get(c, "") for c in cols])
    ws2 = wb.create_sheet("quick_params")
    ws2.append(["setup_id", "param_name", "values", "unit", "tolerance"])
    for name, val, tol in entry_rows(head, params):
        ws2.append([row["setup_id"], name, val, "", tol])
    for sh in (ws, ws2):
        for r in sh.iter_rows():
            for c in r:
                c.number_format = "@"
                if c.value is not None:
                    c.value = str(c.value)
    bio = BytesIO()
    wb.save(bio)
    return bio.getvalue()


def render_new_mold(data, links, store):
    if not store.enabled():
        st.markdown('<div class="warnbox"> الحفظ في الريبو مش مفعّل لسه، فالاسطمبة مش هتتسجل في الدليل. '
                    'تقدر تكمل وتنزّل الـsetting sheet، أو تسجلها في شيت الاسطمبات في الاكسل.</div>', unsafe_allow_html=True)
    st.caption(store_diag_line(store))
    draft_panel("mold", "nmdp", "مسودات تسجيل الاسطمبة")
    _nmt = "اسطمبة %s" % ((st.session_state.get("nm_code") or "").strip() or "جديدة")
    if st.session_state.get("_draft_id"):
        st.markdown('<div class="info">كمّل مسودة محفوظة — وقفت عند: <b>%s</b>.</div>'
                    % esc(st.session_state.get("_draft_step") or "—"), unsafe_allow_html=True)
    if store.enabled() and dropped_secret_chars():
        st.caption("تشخيص: اتشال من إعدادات GitHub حرف مش ASCII — %s. الحفظ شغال عادي."
                   % "، ".join("%s: %s" % (k, v) for k, v in dropped_secret_chars().items()))
    _pre = st.session_state.pop("mold_prefill", None)
    if _pre:
        for _pk, _pv in (("nm_code", _pre.get("mold")), ("nm_client", _pre.get("client")),
                         ("nm_product", _pre.get("product")), ("nm_mat_code", _pre.get("resin"))):
            if _pv and not (st.session_state.get(_pk) or "").strip():
                st.session_state[_pk] = str(_pv)
    code = st.text_input("كود الاسطمبة *", key="nm_code")
    client = st.text_input("العميل", key="nm_client")
    product = st.text_input("كود المنتج / الجزء", key="nm_product")
    product_desc = st.text_input("وصف المنتج", key="nm_product_desc")
    machine = st.text_input("رقم الماكينة", key="nm_machine")
    _nm_cav = st.number_input("عدد العيون", value=None, step=1, min_value=0, key="nm_cavities")
    notes = st.text_area("ملاحظات", key="nm_notes", height=80)
    with st.expander("المواصفات الفنية للاسطمبة"):
        st.caption("نفس أعمدة شيت الاسطمبات عندك — كلها اختيارية، سيب اللي مش معروف فاضي.")
        _nm_specs = [f for f in MOLD_FIELDS if f not in ("العميل", "كود الاسطمبة (منظم)", "ملاحظات")]
        _nm_cols = st.columns(2)
        for _i, _f in enumerate(_nm_specs):
            with _nm_cols[_i % 2]:
                st.text_input(_f, key="nm_spec_" + re.sub(r"\W+", "_", _f))

    draft_bar("mold", "بيانات الاسطمبة والمواصفات", _nmt, "nm_s1")

    st.markdown('<div class="sec">الخامة</div>', unsafe_allow_html=True)
    st.caption("كود الخامة مطلوب — لو الكود مش في الدليل هيتسجل مع الاسطمبة، ولو موجود هترتبط بالمسجل.")
    mc = st.text_input("كود الخامة *", key="nm_mat_code")
    c1, c2 = st.columns(2)
    with c1:
        mt = st.text_input("نوع الخامة", key="nm_mat_type")
    with c2:
        msc = st.text_input("نسبة الكسر (%)", key="nm_mat_scrap")
    c1, c2 = st.columns(2)
    with c1:
        st.text_input("وصف الخامة", key="nm_mat_desc")
    with c2:
        st.text_input("المصنع / الشركة", key="nm_mat_supplier")
    c1, c2 = st.columns(2)
    with c1:
        mdh = st.text_input("زمن التجفيف (ساعة)", key="nm_mat_dh")
    with c2:
        mdt = st.text_input("حرارة التجفيف (C)", key="nm_mat_dt")
    c1, c2 = st.columns(2)
    with c1:
        mbc = st.text_input("كود الماستر باتش", key="nm_mat_mb")
    with c2:
        mbp = st.text_input("نسبة الماستر باتش", key="nm_mat_mbp")

    draft_bar("mold", "الخامة", _nmt, "nm_s2")

    exists = code and code_key(code) in links["molds"]
    if exists:
        st.markdown('<div class="info">الاسطمبة <b>%s</b> موجودة بالفعل في الدليل — هتضاف لها إعدادات جديدة.</div>'
                    % esc(code), unsafe_allow_html=True)

    if st.button("احفظ الاسطمبة", key="nm_save", width="stretch"):
        if not code.strip():
            st.error("اكتب كود الاسطمبة الأول.")
        elif not (st.session_state.get("nm_mat_code") or "").strip():
            st.error("الحفظ متوقف — الخانات دي ناقصة: كود الخامة.\n\nكمّل الخانات دي وبعدين احفظ.")
        elif store.enabled():
            _dupm = _code_taken(data, store, "mold", code)
            _clash = None if _dupm else _triple_clash(store, code.strip(), "", "")
            if _dupm:
                _dup_code_refusal("mold", code.strip(), _dupm)
            elif _clash:
                _triple_refusal(_clash, code.strip(), "", "")
            else:
                _specs = {}
                for _f in [f for f in MOLD_FIELDS if f not in ("العميل", "كود الاسطمبة (منظم)", "ملاحظات")]:
                    _v = (st.session_state.get("nm_spec_" + re.sub(r"\W+", "_", _f)) or "").strip()
                    if _v:
                        _specs[_f] = _v
                ok, err = store.add("molds", mold_record(code.strip(), client.strip(), product.strip(),
                                                         machine.strip(), notes.strip(), specs=_specs,
                                                         product_name=product_desc.strip(),
                                                         cavities=(str(int(_nm_cav)) if _nm_cav else "")))
                if ok:
                    draft_done()
                    _mc = (st.session_state.get("nm_mat_code") or "").strip()
                    _known = bool(_code_taken(data, store, "material", _mc))
                    if not _known:
                        _mok, _merr = store.add("materials", material_record(
                            _mc, (st.session_state.get("nm_mat_type") or "").strip(),
                            (st.session_state.get("nm_mat_dh") or "").strip(),
                            (st.session_state.get("nm_mat_dt") or "").strip(),
                            (st.session_state.get("nm_mat_scrap") or "").strip(),
                            (st.session_state.get("nm_mat_mb") or "").strip(), "",
                            (st.session_state.get("nm_mat_mbp") or "").strip(),
                            resin_desc=(st.session_state.get("nm_mat_desc") or "").strip(),
                            supplier=(st.session_state.get("nm_mat_supplier") or "").strip()))
                    else:
                        _mok, _merr = True, ""
                    if _known:
                        st.success("اتسجلت الاسطمبة %s — والخامة %s موجودة في الدليل، فاتربطت بيها." % (code.strip(), _mc))
                    elif _mok:
                        st.success("اتسجلت الاسطمبة %s — واتسجلت الخامة %s معاها." % (code.strip(), _mc))
                    else:
                        st.warning("الاسطمبة اتسجلت، بس الخامة %s مش اتسجلت: %s" % (_mc, _merr))
                else:
                    st.error(STORE_READ_MSG + " — الحفظ اتوقف." if err == STORE_READ_MSG
                         else "الحفظ فشل: %s — %s" % (_LAST_GH.get("status") or "؟", err))
        else:
            st.error(_SAVE_OFF_MSG)


    if code.strip():
        st.markdown('<div class="sec">الخطوة اللي بعدها</div>', unsafe_allow_html=True)
        st.markdown('<div class="info">اعمل setting sheet للاسطمبة <b>%s</b> دلوقتي — الصفحة هتفتح ومعاها كود الاسطمبة.</div>'
                    % esc(code.strip()), unsafe_allow_html=True)
        st.button("افتح مواصفات الاسطمبة والخامة والـsetting sheet", key="nm_to_specs", width="stretch",
                  on_click=go_page, args=("moldspecs", {"mold": code.strip(), "client": client.strip(),
                                                        "product": product.strip(), "machine": machine.strip()}))
        st.button("اعمل setting sheet للاسطمبة دي", key="nm_to_entry", width="stretch",
                  on_click=go_page, args=("entry", {"mold": code.strip(), "machine": machine.strip(),
                                                    "product": product.strip()}))


MOLD_FIELDS = ["العميل", "كود الاسطمبة (منظم)", "طول (cm)", "عرض (cm)", "ارتفاع (cm)", "plugs", "سخانات",
               "نوع السخان", "بلوف", "نوع البلوف", "وصلات داخلة", "الثلاجات", "قطر داخلة", "وصلات خارجة",
               "قطر خارجة", "طواريد", "قطر نبل الزيت", "طول الخرطوم (m)", "قطر الفلانشة (cm)", "حساس",
               "نصف قطر Nozzle (mm)", "ملاحظات"]
MATERIAL_FIELDS = ["كود الخامة", "النوع", "زمن التجفيف (ساعة)", "حرارة التجفيف (C)", "نسبة الـ scrap", "الخلط",
                   "كود الماستر باتش", "لون الماستر باتش", "نسبة الماستر باتش", "كود الخلطة"]
SETTING_FIELDS = ["Date", "Mold NO", "Machine NO", "No.oF Cavities", "Product Name", "model / vendor",
                  "clamp force and bar", "weight OF PRODUCT", "ROBOT SPEED", "ROBOT TIME",
                  "resin type / number", "Color code / master batch", "scrap ratio", "no of hot runner",
                  "type of HR", "VALVE GATE (AC/DC)", "no of coil", "compressor pressure",
                  "Diameter of air pipe", "DRYING /HRS", "DRYING hopper capacity.", "NOZZLE (R/D)",
                  "s.up purge in/out"]


def _followup_save(store, kind, key_label, rec, ok_msg):
    if not store.enabled():
        st.warning("الحفظ في الريبو مش مفعّل، فالمسجل ده مش هيتحفظ في الدليل.")
        return
    ok, err = store.add(kind, rec)
    if ok:
        try:
            st.cache_data.clear()
        except Exception:
            pass
        st.session_state["rs_msg"] = ok_msg      # الرسالة بتتعرض بعد الـrerun
        st.rerun()
    else:
        st.error(STORE_READ_MSG + " — الحفظ اتوقف." if err == STORE_READ_MSG
                 else "الحفظ فشل: %s — %s" % (_LAST_GH.get("status") or "؟", err))


def _triples_in_store(store):
    """كل (كود اسطمبة, كود خامة, كود ماستر باتش) المسجلة في الدليل."""
    out = []
    if not store.enabled():
        return out
    try:
        doc = safe_doc(store.read())
    except Exception:
        return out
    for m in doc.get("molds") or []:
        pairs = {norm(k): v for k, v in (m.get("_pairs") or [])}
        out.append({"kind": "mold", "code": m.get("mold_code", ""),
                    "material": pairs.get(norm("الخامة"), ""),
                    "mb": pairs.get(norm("كود الماستر باتش"), ""),
                    "machine": pairs.get(norm("الماكينة"), ""),
                    "client": m.get("client", "")})
    for m in doc.get("mold_materials") or []:
        mats = m.get("material") or {}
        out.append({"kind": "material", "code": m.get("mold_code", ""),
                    "material": mats.get("كود الخامة", ""),
                    "mb": mats.get("كود الماستر باتش", ""),
                    "machine": m.get("machine", ""), "client": m.get("client", "")})
    return out


def _triple_clash(store, code, material, mb):
    """يرجّع السجل الموجود اللي بنفس (اسطمبة, خامة, ماستر باتش) لو فيه."""
    c, m, b = norm(code), norm(material), norm(mb)
    if not c:
        return None
    for r in _triples_in_store(store):
        if norm(r.get("code", "")) == c and norm(r.get("material", "")) == m and norm(r.get("mb", "")) == b:
            return r
    return None


def _triple_refusal(clash, code, material, mb):
    """رسالة الرفض + زرار يفتح السجل الموجود."""
    st.error("الاسطمبة **%s** مسجلة بالفعل بنفس الخامة (%s) ونفس الماستر باتش (%s).\n\n"
             "لازم يكون فيهم واحد مختلف: غيّر كود الخامة أو كود الماستر باتش، أو افتح السجل الموجود وعدّله."
             % (code or "—", material or "غير مسجل", mb or "غير مسجل"))
    if clash:
        nav_button("افتح السجل الموجود (ماكينة %s)" % (clash.get("machine") or "غير مسجل"), "moldspecs",
                   "%s|%s|%s|%s" % (code, clash.get("machine", ""), "", clash.get("client", "")),
                   "clash_open_" + code_key(code) + "_" + norm(clash.get("machine", "")))


def _code_strict(v):
    """مفتاح مقارنة للأكواد: بيتجاهل المسافات والشرطات وحالة الحروف."""
    return re.sub(r"[\s\-_./]+", "", code_key(v))


def _code_taken(data, store, kind, code):
    """الكود موجود فين؟ بيرجع dict أو None. الشيت والمخزن الاتنين بيتشافوا."""
    ck = _code_strict(code)
    if not ck:
        return None
    if kind == "mold":
        for m in data.get("molds") or []:
            if _code_strict(m.get("mold_code", "")) == ck:
                return {"where": "شيت الاسطمبات", "code": m.get("mold_code", ""), "client": m.get("client", "")}
    else:
        for r in data.get("resins") or []:
            if _code_strict(r.get("resin_code", "")) == ck:
                return {"where": "شيت الخامات", "code": r.get("resin_code", ""),
                        "mix": r.get("mix_code", ""), "type": r.get("resin_type", "")}
    try:
        doc = safe_doc(store.read() or {})
    except Exception:
        doc = {}
    if kind == "mold":
        for m in doc.get("molds") or []:
            if _code_strict(m.get("mold_code", "")) == ck:
                return {"where": "التطبيق", "code": m.get("mold_code", ""), "client": m.get("client", "")}
    else:
        for r in doc.get("materials") or []:
            if _code_strict(r.get("resin_code", "")) == ck:
                return {"where": "التطبيق", "code": r.get("resin_code", ""), "mix": r.get("mix_code", "")}
    return None


def _dup_code_refusal(kind, code, hit):
    """رفض كود مكرر + زرار يفتح السجل الموجود."""
    what = "الاسطمبة" if kind == "mold" else "الخامة"
    st.error("الحفظ متوقف — %s **%s** مسجلة بالفعل في %s.\n\n"
             "ممنوع يتسجل كود مكرر. افتح السجل الموجود وعدّله، أو غيّر الكود لو ده سجل جديد فعلاً."
             % (what, code, hit.get("where") or "الدليل"))
    if kind == "mold":
        nav_button("افتح الاسطمبة الموجودة (%s)" % (hit.get("code") or code), "mold",
                   hit.get("code") or code, "dupm_" + code_key(code))
    else:
        _mix = hit.get("mix") or ""
        nav_button("افتح الخامة الموجودة (%s)" % (hit.get("code") or code), "resin",
                   _mix or (hit.get("code") or code), "dupr_" + code_key(code))


def render_mold_specs(data, links, store, pre=None):
    """بعد تسجيل الاسطمبة: مواصفاتها الفنية، والخامة، والـsetting sheet — كل واحد لوحده.

    الوحدة هي (كود الاسطمبة + رقم الماكينة)، فالصفحة بتتفتح لكل ماكينة لوحدها.
    """
    pre = pre or st.session_state.get("entry_prefill") or {}
    code = (pre.get("mold") or "").strip()
    client = (pre.get("client") or "").strip()
    product = (pre.get("product") or "").strip()
    machine = (pre.get("machine") or "").strip()
    st.markdown('<div class="rec-title">تسجيل بيانات الاسطمبة</div>', unsafe_allow_html=True)
    st.caption("الاسطمبة %s — العميل %s — المنتج %s" % (code or "غير مسجل", client or "غير مسجل", product or "غير مسجل"))
    st.markdown('<div class="info">تلات خطوات: مواصفات الاسطمبة، الخامة، الـsetting sheet. كل خطوة بتتحفظ لوحدها، '
                'وتقدر تسيب اللي مش معاك دلوقتي وترجع تكمله بعدين من نفس الصفحة. ملفات الإكسل مش بتتعدل.</div>',
                unsafe_allow_html=True)
    st.caption("قاعدة التسجيل: ممنوع نفس الاسطمبة بنفس الخامة ونفس الماستر باتش — لازم واحد منهم يختلف.")

    # 1) مواصفات الاسطمبة
    with st.expander("1) مواصفات الاسطمبة الفنية (%d خانة)" % len(MOLD_FIELDS), expanded=True):
        st.caption("نفس أعمدة شيت الاسطمبات عندك — سيب اللي مش معروف فاضي.")
        for f in MOLD_FIELDS:
            key = "ms_" + re.sub(r"\W+", "_", f)
            val = ""
            if f == "العميل":
                val = client
            elif f == "كود الاسطمبة (منظم)":
                val = code
            st.text_input(f, value=val, key=key)
        if st.button("احفظ مواصفات الاسطمبة", key="ms_save", width="stretch"):
            specs = {f: (st.session_state.get("ms_" + re.sub(r"\W+", "_", f)) or "").strip() for f in MOLD_FIELDS}
            specs = {k: v for k, v in specs.items() if v}
            rec = {"mold_code": code, "client": client, "product": product, "machine": machine,
                   "specs": specs, "source": "تسجيل من الموبايل"}
            if not code:
                st.error("كود الاسطمبة مطلوب.")
            elif not specs:
                st.warning("مفيش أي خانة مكتوبة — اكتب حاجة أو سيب الخطوة دي وروح للتالية.")
            else:
                _followup_save(store, "mold_specs", "مواصفات", rec,
                               "اتحفظت مواصفات الاسطمبة %s (%d خانة)." % (code, len(specs)))

    # 2) الخامة
    part = next((x for x in data.get("parts", []) if code_key(x.get("part_code", "")) == code_key(product)), None) if product else None
    with st.expander("2) الخامة (%d خانة)" % len(MATERIAL_FIELDS)):
        st.caption("نفس أعمدة شيت الخامات عندك.")
        for f in MATERIAL_FIELDS:
            key = "mm_" + re.sub(r"\W+", "_", f)
            val = ""
            if f == "كود الخامة" and part:
                val = part.get("resin_code", "")
            if f == "النوع" and part:
                val = part.get("resin_type", "")
            st.text_input(f, value=val, key=key)
        if st.button("احفظ الخامة", key="mm_save", width="stretch"):
            mats = {f: (st.session_state.get("mm_" + re.sub(r"\W+", "_", f)) or "").strip() for f in MATERIAL_FIELDS}
            mats = {k: v for k, v in mats.items() if v}
            rec = {"mold_code": code, "client": client, "product": product, "material": mats, "source": "تسجيل من الموبايل"}
            if not code:
                st.error("كود الاسطمبة مطلوب.")
            elif not mats:
                st.warning("مفيش أي خانة مكتوبة — اكتب حاجة أو سيب الخطوة دي وروح للتالية.")
            else:
                _mat = mats.get("كود الخامة", "")
                _mb = mats.get("كود الماستر باتش", "")
                _dupm = _code_taken(data, store, "material", _mat) if _mat else None
                _clash = None if _dupm else _triple_clash(store, code, _mat, _mb)
                if _dupm:
                    _dup_code_refusal("material", _mat, _dupm)
                elif _clash:
                    _triple_refusal(_clash, code, _mat, _mb)
                else:
                    _followup_save(store, "mold_materials", "الخامة", rec,
                                   "اتحفظت خامة الاسطمبة %s (%d خانة)." % (code, len(mats)))

    # 3) الـsetting sheet
    with st.expander("3) الـsetting sheet (%d خانة)" % len(SETTING_FIELDS)):
        st.caption("نفس عناوين شيت الإعداد عندك. شبكة البارامترات كاملة بتتسجل من «setting sheet جديد».")
        for f in SETTING_FIELDS:
            key = "ss_" + re.sub(r"\W+", "_", f)
            val = ""
            if f == "Mold NO":
                val = code
            elif f == "Machine NO":
                val = machine
            elif f == "Product Name":
                val = product
            st.text_input(f, value=val, key=key)
        if st.button("احفظ الـsetting sheet", key="ss_save", width="stretch"):
            head = {f: (st.session_state.get("ss_" + re.sub(r"\W+", "_", f)) or "").strip() for f in SETTING_FIELDS}
            head = {k: v for k, v in head.items() if v}
            rec = {"mold_code": code, "client": client, "product": product, "machine": machine,
                   "setting_header": head, "source": "تسجيل من الموبايل"}
            if not code:
                st.error("كود الاسطمبة مطلوب.")
            elif not head:
                st.warning("مفيش أي خانة مكتوبة — اكتب حاجة أو سيب الخطوة دي.")
            else:
                _followup_save(store, "mold_settings", "setting sheet", rec,
                               "اتحفظ الـsetting sheet للاسطمبة %s (%d خانة)." % (code, len(head)))
        st.button("افتح فورم الـsetting sheet الكامل", key="ms_to_entry", width="stretch",
                  on_click=go_page, args=("entry", {"mold": code, "machine": machine, "product": product}))

    if store.enabled():
        doc = safe_doc(store.read())
        got = []
        for kind, lbl in (("mold_specs", "مواصفات"), ("mold_materials", "خامة"), ("mold_settings", "setting sheet")):
            hit = next((x for x in (doc.get(kind) or []) if code_key(x.get("mold_code", "")) == code_key(code)), None)
            got.append((lbl, "مسجل" if hit else "لسه فاضي"))
        st.markdown('<div class="sec">اللي اتسجل للاسطمبة دي</div>', unsafe_allow_html=True)
        st.markdown("".join('<span class="chip%s">%s: %s</span>'
                            % (" ok" if v == "مسجل" else "", k, v) for k, v in got), unsafe_allow_html=True)


def render_entry(data, links, store):
    prefill = st.session_state.get("entry_prefill") or {}
    head, params = entry_form(data, links, store, prefill)

    _same_ok = [x for x in data.get("setups", [])
                if head.get("mold_id") and head.get("machine_id")
                and norm(x.get("mold_id", "")) == norm(head.get("mold_id", ""))
                and norm(x.get("machine_id", "")) == norm(head.get("machine_id", ""))
                and x.get("status_norm") == STATUS_OK]
    if _same_ok:
        st.markdown('<div class="info">في إعداد معتمد لنفس الاسطمبة والماكينة (%s). اللي هتحفظه دلوقتي '
                    'نسخة تجريبية جديدة — المعتمد مش هيتغيّر.</div>'
                    % esc("، ".join(x.get("setup_id", "") for x in _same_ok[:3])), unsafe_allow_html=True)

    _mism = setup_mismatches(data, head)
    if _mism:
        st.markdown('<div class="sec">ملاحظة — مش خطأ</div>', unsafe_allow_html=True)
        st.caption("الشيت بيقول حاجة والسجلات المسجلة بتقول حاجة تانية. الحفظ بيمشي عادي، "
                   "والملاحظة بتتحفظ مع الإعداد عشان تراجعها بعدين.")
        for _m in _mism:
            st.markdown('<div class="info">%s</div>' % esc(_m), unsafe_allow_html=True)

    _same = same_sheet_matches(data, head)
    _mode = "new"
    if _same:
        _target_id = _same[0].get("setup_id", "")
        st.markdown('<div class="info">في إعداد محفوظ بنفس الاسطمبة <b>%s</b> والماكينة <b>%s</b> '
                    'والتاريخ <b>%s</b>: <b>%s</b>. تحديثه بيحافظ على رقمه وعلى حالة اعتماده.'
                    % (esc(head.get("mold_id", "")), esc(head.get("machine_id", "")),
                       esc(head.get("date", "")), esc(_target_id)), unsafe_allow_html=True)
        _pick = st.radio("تحب تعمل إيه؟", ["حدّث الإعداد الموجود", "احفظ إعداد جديد"],
                         index=0, key="e_save_mode")
        _mode = "update" if _pick == "حدّث الإعداد الموجود" else "new"

    c1, c2 = st.columns(2)
    with c1:
        st.button("معاينة", key="entry_prev", width="stretch")
    with c2:
        st.button("حدّث الإعداد الموجود" if _mode == "update" and _same else "احفظ الإعداد",
                  key="entry_save", width="stretch")

    if st.session_state.get("entry_prev"):
        entry_preview(head, params)

    if st.session_state.get("entry_save"):
        errs = entry_errors(head, params, data)
        _mold_code = (head.get("mold_id") or "").strip()
        _mat_code = (head.get("material_id") or "").strip()
        if _mold_code and code_key(_mold_code) not in links["molds"]:
            errs.append("الاسطمبة %s مش مسجلة في شيت الاسطمبات — سجلها الأول من «تسجيل اسطمبة جديدة»."
                        % _mold_code)
        if _mat_code and code_key(_mat_code) not in links["resins_by_code"]:
            errs.append("الخامة %s مش مسجلة في شيت الخامات — سجلها الأول." % _mat_code)
        _imgs = entry_images()
        _acc_n = sum(1 for x in _imgs if str(x.get("slot", "")).startswith("acc_"))
        _sop_n = sum(1 for x in _imgs if str(x.get("slot", "")).startswith("run_"))
        if _acc_n < 4:
            errs.append("صور «معايير قبول الجودة للمنتج» لازم 4 على الأقل — انت رافع %d، ناقص %d."
                        % (_acc_n, 4 - _acc_n))
        if _sop_n < 6:
            errs.append("صور «SOP للتشغيل» لازم 6 على الأقل — انت رافع %d، ناقص %d."
                        % (_sop_n, 6 - _sop_n))
        if errs:
            for e in errs:
                st.error(e)
        elif not store.enabled():
            st.error(_SAVE_OFF_MSG)
        elif store.enabled():
            rec = setup_record(data, head, params)
            _upd = (_mode == "update" and _same)
            _dup = None
            if not _upd:
                _dup = identical_setup(data, rec, [x.get("slot") for x in entry_images()])
            if _dup is not None:
                st.markdown('<div class="info">%s</div>' % esc(
                    "الإعداد ده محفوظ بالفعل برقم %s — نفس الماكينة والاسطمبة والمنتج والخامة والتاريخ "
                    "ونفس كل القيم. ما اتحفظتش نسخة جديدة." % _dup.get("setup_id", "")),
                    unsafe_allow_html=True)
                clear_entry_images()
                st.session_state["entry_prefill"] = None
                st.button("افتح الإعداد المحفوظ", key="entry_open_dup", width="stretch",
                          on_click=go, args=("setup", _dup.get("setup_id")))
            else:
                if _upd:
                    rec["setup_id"] = _same[0].get("setup_id") or rec["setup_id"]
                _items = entry_images()
                if _upd:
                    _items = free_slots(_same[0].get("images") or [], _items)
                imgs, imgerrs = save_entry_images(store, rec["setup_id"], _items)
                if _upd:
                    rec["images"] = merge_images_append_only(_same[0].get("images") or [], imgs)
                else:
                    rec["images"] = merge_images_append_only([], imgs)
                if _mism:
                    rec["mismatches"] = list(_mism)
                    rec["form_note"] = list(rec.get("form_note") or []) + [
                        "ملاحظة (مش خطأ): %s" % m for m in _mism]
                if _upd:
                    ok, err, rec = store.update_setup(rec)
                    _dup_hit = False
                else:
                    ok, err, rec, _dup_hit = store.add_setup(rec)
                if ok:
                    if code_key(head["mold_id"]) not in links["molds"]:
                        store.add("molds", mold_record(head["mold_id"], "", head.get("product_id", ""),
                                                       head["machine_id"]))
                    clear_entry_images()
                    for _i in range(1, 9):
                        st.session_state.pop("e_hc_NO_%d" % _i, None)
                        st.session_state.pop("e_hc_SET_%d" % _i, None)
                    st.session_state["e_hc_rows"] = 1
                    draft_done()
                    if _dup_hit:
                        st.success("الإعداد %s محفوظ بالفعل بنفس القيم — ما اتحفظتش نسخة جديدة."
                                   % rec["setup_id"])
                    else:
                        st.success(("%s الإعداد %s (%d قيمة%s)."
                                    % ("اتحدّث" if _upd else "اتحفظ", rec["setup_id"], len(params),
                                       " و %d صورة" % len(rec.get("images") or []) if rec.get("images") else "")))
                    for m in imgerrs:
                        st.warning(m)
                    st.session_state["entry_prefill"] = None
                    st.button("افتح الإعداد", key="entry_open", width="stretch",
                              on_click=go, args=("setup", rec["setup_id"]))
                else:
                    st.error(STORE_READ_MSG + " — الحفظ اتوقف." if err == STORE_READ_MSG
                             else "الحفظ فشل: %s — %s" % (_LAST_GH.get("status") or "؟", err))
                    for m in imgerrs:
                        st.warning(m)
        else:
            st.warning("الحفظ مش مفعّل (GH_TOKEN / GH_REPO مش متظبطين). نزّل الملف من تحت.")

    st.markdown('<div class="sec">نزّل نسخة</div>', unsafe_allow_html=True)
    st.caption("الملف فيه quick_settings + quick_params — ترفعه في الريبو أو تحتفظ بيه.")
    if params:
        try:
            st.download_button("نزّل setting sheet (xlsx)", data=entry_xlsx(head, params),
                               file_name="setting_%s.xlsx" % re.sub(r"[^A-Za-z0-9]", "", head.get("mold_id") or "new"),
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               key="entry_dl", width="stretch")
        except Exception as e:
            st.error("مش قادر أعمل الملف: %s" % type(e).__name__)
    else:
        st.caption("لسه مفيش قيم — اكتب أي خانة الأول.")


def sheet_html(rec):
    """الإعداد كصفحة HTML نضيفة للطباعة (RTL)."""
    def row(a, b):
        return "<tr><th>%s</th><td>%s</td></tr>" % (esc(a), esc(b))

    head = ['<div class="sh-title">setting sheet — %s</div>' % esc(rec.get("setup_id", "")),
            '<div class="sh-meta">الحالة: %s &nbsp;|&nbsp; المصدر: %s &nbsp;|&nbsp; الاعتماد: %s %s</div>'
            % (esc(rec.get("status", "")), esc(rec.get("source", "")),
               esc(rec.get("approved_by", "")), esc(rec.get("approved_date", "")))]
    head.append('<h3>بيانات رئيسية</h3><table class="sh">')
    for lbl, v in head_display_pairs(rec):
        head.append(row(lbl, v))
    head.append("</table>")

    params = rec.get("params") or []
    by_group = {}
    for prm in params:
        by_group.setdefault(prm.get("group", ""), []).append(prm)

    for grp in MOTION_ORDER:
        rows_p = by_group.get(grp) or []
        if not rows_p:
            continue
        cols = []
        for prm in rows_p:
            if prm.get("param_name") not in cols:
                cols.append(prm.get("param_name"))
        stages = []
        for prm in rows_p:
            stg = str(prm.get("stage", ""))
            if stg and stg not in stages:
                stages.append(stg)
        head.append('<h3>%s</h3>' % esc(MOTION_AR.get(grp, grp)))
        if not stages:
            head.append('<table class="sh">')
            for prm in rows_p:
                head.append(row(PARAM_AR.get(prm.get("param_name"), prm.get("param_name")), prm.get("value", "")))
            head.append("</table>")
            continue
        stages.sort(key=lambda x: (len(x), x))
        head.append('<table class="sh"><tr><th>المرحلة</th>%s</tr>'
                    % "".join("<th>%s</th>" % esc(PARAM_AR.get(c, c)) for c in cols))
        for stg in stages:
            cells = ["<td>%s</td>" % esc("مرحلة %s" % stg)]
            for c in cols:
                hit = next((x for x in rows_p if str(x.get("stage", "")) == stg and x.get("param_name") == c), None)
                val = hit.get("value", "") if hit else ""
                unit = (hit.get("unit", "") if hit else "") or ""
                cells.append("<td>%s</td>" % esc(("%s %s" % (val, unit)).strip() if val else ""))
            head.append("<tr>%s</tr>" % "".join(cells))
        head.append("</table>")

    for grp in ("heaters", "water", "nozzle", "egm", "heater_controller"):
        rows_p = by_group.get(grp) or []
        if not rows_p:
            continue
        if grp == "heaters":
            rows_p = sorted(rows_p, key=lambda x: (0 if x.get("stage") in STAGE_AR else 1,
                                                   str(x.get("stage", ""))))
        head.append('<h3>%s</h3><table class="sh">' % esc(MOTION_AR.get(grp, grp)))
        for prm in rows_p:
            head.append(row("%s %s" % (PARAM_AR.get(prm.get("param_name"), prm.get("param_name")),
                                       STAGE_AR.get(prm.get("stage", ""), prm.get("stage", ""))), prm.get("value", "")))
        head.append("</table>")

    acc = by_group.get("acceptance") or []
    if acc:
        items = {}
        for prm in acc:
            m = re.match(r"G(\d+) (.+)$", str(prm.get("param_name", "")))
            if m:
                items.setdefault("G" + m.group(1), {})[m.group(2)] = prm.get("value", "")
        if items:
            head.append('<h3>الفالفات</h3><table class="sh"><tr><th>البند</th><th>النوع</th>'
                        '<th>delay</th><th>open</th></tr>')
            for g in sorted(items, key=lambda x: int(x[1:])):
                d = items[g]
                head.append("<tr><td>%s</td><td>%s</td><td>%s</td><td>%s</td></tr>"
                            % (esc(g), esc(d.get("نوع", "")), esc(d.get("قيمة 1", "")), esc(d.get("قيمة 2", ""))))
            head.append("</table>")

    ch = [(lbl, rec.get(k, "")) for k, lbl in
          (("reason_of_change", "سبب التغيير 1"), ("reason_of_change_2", "سبب التغيير 2"),
           ("note_of_startup", "ملاحظات بدء التشغيل"), ("water_notes", "ملاحظات توصيل المياه"))]
    ch = [(l, v) for l, v in ch if v not in ("", None)]
    if ch:
        head.append('<h3>تغييرات الباراميتر</h3><table class="sh">')
        for l, v in ch:
            head.append(row(l, v))
        head.append("</table>")

    if rec.get("min_dryer_capacity") or rec.get("dryer_check"):
        head.append('<h3>حساب المجفف</h3><table class="sh">')
        head.append(row("استهلاك الخامة (كجم/ساعة)", rec.get("dryer_kg_h", "") or "—"))
        head.append(row("أقل سعة مجفف مطلوبة (كجم)", rec.get("min_dryer_capacity", "") or "—"))
        head.append(row("سعة مجفف الماكينة (كجم)", rec.get("drying_capacity", "") or "—"))
        head.append(row("النتيجة", rec.get("dryer_check", "") or "—"))
        head.append("</table>")

    imgs = rec.get("images") or []
    if imgs:
        head.append('<h3>الصور</h3><table class="sh">')
        for im in imgs:
            head.append(row(im.get("label", ""), im.get("comment", "") or "(بدون تعليق)"))
        head.append("</table>")

    return ('<div class="sheet" dir="rtl"><style>'
            '.sheet{font-family:system-ui,-apple-system,"Segoe UI",sans-serif;color:#111;text-align:right}'
            '.sh-title{font-size:1.15rem;font-weight:700;background:#e2eee7;padding:8px 10px;border-radius:6px}'
            '.sh-meta{font-size:.82rem;color:#374151;margin:6px 0 10px}'
            '.sheet h3{font-size:.95rem;color:#14654e;margin:14px 0 4px}'
            'table.sh{width:100%;border-collapse:collapse;font-size:.8rem;margin-bottom:6px}'
            'table.sh th,table.sh td{border:1px solid #cfd8d3;padding:3px 6px;text-align:right}'
            'table.sh th{background:#f1f5f3;font-weight:600}'
            '@media print{.sheet h3{-webkit-print-color-adjust:exact}}'
            '</style>' + "".join(head) + "</div>")


def view_settings_by_client(data, links):
    """إعدادات التشغيل كقايمة متصنفة بالعميل."""
    setups = data.get("setups") or []
    _del_n = len(deleted_setups())
    if _del_n:
        nav_button("الإعدادات المحذوفة (%d) — ترجّعها من هنا" % _del_n, "deleted", "", "go_del_list2")
    if not setups:
        st.markdown('<div class="info">إعدادات التشغيل لسه مفيهاش داتا. أول ما ترفع شيتات الإعداد أو ملفات '
                    'المنتجات هتظهر هنا لوحدها.</div>', unsafe_allow_html=True)
        return
    q = st.text_input("بحث", key="scq", label_visibility="collapsed",
                      placeholder="كود منتج أو اسطمبة أو ماكينة")
    show_all = st.toggle("اعرض التجريبي والملغي كمان", value=False, key="sc_show_all")
    pool = []
    for s in setups:
        if not show_all:
            if s.get("source") and not s.get("status_norm"):
                pass  # فورم من ملف منتج: بيظهر زي ما هو
            elif s.get("status_norm") != STATUS_OK:
                continue
        pool.append(s)
    qn = norm(q or "")
    if qn:
        pool = [s for s in pool if qn in norm(" ".join([
            str(s.get("client", "")), str(s.get("product_id", "")), str(s.get("product_name", "")),
            str(s.get("mold_id", "")), str(s.get("machine_id", ""))]))]
    by_part = {}
    by_mold = {}
    for p in data.get("parts") or []:
        k = code_key(p.get("part_code", ""))
        if k and k not in by_part:
            by_part[k] = txt(p.get("client", "")).strip()
        km = code_key(p.get("mold_code", ""))
        if km and km not in by_mold:
            by_mold[km] = txt(p.get("client", "")).strip()

    mold_clients = data.get("mold_clients") or {}

    def client_of(s):
        c = txt(s.get("client", "")).strip()
        if c:
            return c
        c = by_part.get(code_key(s.get("product_id", "")), "")
        if c:
            return c
        c = by_mold.get(code_key(s.get("mold_id", "")), "")
        if c:
            return c
        return mold_clients.get(code_key(s.get("mold_id", "")), "") or "غير مسجل"

    groups = {}
    names = {}
    for s in pool:
        c = client_of(s)
        k = norm(c)  # LG وLg عميل واحد
        names.setdefault(k, c)
        groups.setdefault(k, []).append(s)
    if not groups:
        st.markdown('<div class="info">مفيش إعداد مطابق.</div>', unsafe_allow_html=True)
        return
    st.caption("%d إعداد في %d عميل" % (len(pool), len(groups)))
    n = 0
    for key in sorted(groups, key=lambda x: (names[x] == "غير مسجل", names[x])):
        client = names[key]
        rows = groups[key]
        with st.expander("%s — %d إعداد" % (client, len(rows)), expanded=len(groups) == 1):
            for s in rows[:80]:
                n += 1
                bits = []
                if txt(s.get("product_id")):
                    bits.append(txt(s["product_id"]))
                elif txt(s.get("product_name")):
                    bits.append(txt(s["product_name"]))
                if txt(s.get("mold_id")):
                    bits.append("اسطمبة %s" % txt(s["mold_id"]))
                if txt(s.get("machine_id")):
                    bits.append("ماكينة %s" % txt(s["machine_id"]))
                if txt(s.get("date")):
                    bits.append(txt(s["date"]))
                label = " · ".join(bits) or txt(s.get("setup_id", ""))
                nav_button(label, "setup", s.get("setup_id"), "sc_%d" % n)
            if len(rows) > 80:
                st.caption("معروض أول 80 من %d." % len(rows))


def render_add_part_menu(data, links, store):
    """«إضافة جزء»: جزء جديد، أو تكملة أي عملية ناقصة."""
    st.markdown('<div class="sec">إضافة جزء</div>', unsafe_allow_html=True)
    st.button("إضافة جزء جديد", key="ap_new", width="stretch",
              on_click=go_page, args=("newpart", None))
    st.caption("لو هتسجل جزء لأول مرة: العميل وكود الاسطمبة وكود المنتج واسمه وكود الخامة والماستر باتش.")
    _g = _incomplete_items(data, links, store)
    _n = sum(len(v) for v in _g.values())
    st.button("تكملة إضافة%s" % ((" (%d)" % _n) if _n else ""), key="ap_resume", width="stretch",
              on_click=go_page, args=("resume", None))
    st.caption("أي عملية ناقصة: فورم وقف في النص، جزء لسه محتاج اسطمبة أو خامة، "
               "اسطمبة أو خامة مسجلة ناقصة، أو setting sheet مش معتمد.")


def draft_menu(d, i):
    """قائمة «⋯» للمسودة: تكملة أو حذف — من غير أي كود (زي ما المستخدم طلب)."""
    with st.popover("⋯", help="تكملة · حذف"):
        if st.button("تكملة", key="dm_go_%d" % i, width="stretch", on_click=_open_draft, args=(d,)):
            pass
        if st.button("\U0001F5D1 حذف", key="dm_del_%d" % i, width="stretch"):
            st.session_state["draft_del"] = d.get("id")
            st.rerun()


def draft_delete_confirm(d, i):
    """تأكيد حذف المسودة — لوحة صغيرة تحت سطر المسودة."""
    if st.session_state.get("draft_del") != d.get("id"):
        return
    st.markdown('<div class="warnbox">هتحذف المسودة <b>%s</b>. الحاجة المحفوظة مش بتتأثر.</div>'
                % esc(d.get("title") or d.get("id")), unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        if st.button("أيوه، احذف", key="dd_yes_%d" % i, width="stretch", type="primary"):
            ok, msg = _del_draft(d)()
            st.session_state["draft_del"] = None
            if ok:
                st.session_state["rs_msg"] = msg
                st.rerun()
            else:
                st.error(msg)
    with c2:
        if st.button("إلغاء", key="dd_no_%d" % i, width="stretch"):
            st.session_state["draft_del"] = None
            st.rerun()


def _open_draft(d):
    """يفتح مسودة من «تكملة إضافة» ويكمّل من نفس الخطوة اللي وقفت."""
    kind = d.get("kind") or "mold"
    draft_restore(kind, d.get("data") or {})
    st.session_state["_draft_id"] = d.get("id")
    st.session_state["_draft_rev"] = d.get("rev")
    st.session_state["_draft_step"] = d.get("step")
    st.session_state["_draft_kind"] = kind
    go_page("entry" if kind == "entry" else "newmold", None)


def _resume_delete_row(suffix, do_delete, label=" مسح"):
    """زرار مسح بخطوة تأكيد واحدة — بيرجع بعد المسح عشان العدد ينقص فورًا."""
    key = "rs_del_" + suffix
    if st.session_state.get("rs_confirm") == key:
        c1, c2 = st.columns(2)
        with c1:
            if st.button("أيوه، امسح", key=key + "_yes", width="stretch", type="primary"):
                ok, msg = do_delete()
                st.session_state["rs_confirm"] = None
                if ok:
                    st.session_state["rs_msg"] = msg
                    st.rerun()
                else:
                    st.error(msg)
        with c2:
            if st.button("إلغاء", key=key + "_no", width="stretch"):
                st.session_state["rs_confirm"] = None
                st.rerun()
    else:
        if st.button(label, key=key + "_btn", width="stretch"):
            st.session_state["rs_confirm"] = key
            st.rerun()


def _del_draft(d):
    def _do():
        try:
            draft_delete(d.get("id"))
        except Exception as _e:
            return False, "المسح مش ناجح: %s" % _e
        return True, "المسودة اتمسحت."
    return _do


def _del_part(store, rec):
    """يمسح جزء اتسجل من التطبيق (جزء الشيت ما بيتلمسش)."""
    code = txt(rec.get("part_code", "")).strip()
    mold = txt(rec.get("mold_code", "")).strip()

    def _do():
        if not store.enabled():
            return False, "الحفظ في الريبو مش مفعّل — المسح محتاج GH_TOKEN و GH_REPO."
        hit = {"n": 0}

        def _m(doc):
            keep = []
            for r in doc.get("new_parts") or []:
                if (txt(r.get("part_code", "")).strip() == code
                        and txt(r.get("mold_code", "")).strip() == mold):
                    hit["n"] += 1
                    continue
                keep.append(r)
            doc["new_parts"] = keep
            return doc
        ok, err, _out = store.save(_m)
        if not ok:
            return False, "المسح مش اتحفظ: %s" % err
        if not hit["n"]:
            return False, "مش لاقي الجزء ده في المخزن — يمكن اتشال قبل كده."
        return True, "الجزء %s اتمسح من قايمة الأجزاء." % code
    return _do


def _del_store_row(store, kind, field, value, label):
    """يمسح سطر من مخزن التطبيق (اسطمبة أو خامة)."""
    def _do():
        if not store.enabled():
            return False, "الحفظ في الريبو مش مفعّل — المسح محتاج GH_TOKEN و GH_REPO."
        hit = {"n": 0}

        def _m(doc):
            keep = []
            for r in doc.get(kind) or []:
                if txt(r.get(field, "")).strip().lower() == txt(value).strip().lower():
                    hit["n"] += 1
                    continue
                keep.append(r)
            doc[kind] = keep
            return doc
        ok, err, _out = store.save(_m)
        if not ok:
            return False, "المسح مش اتحفظ: %s" % err
        if not hit["n"]:
            return False, "مش لاقي السجل في المخزن."
        return True, "%s اتمسح." % label
    return _do


def _store_remove(store, kind, field, value):
    """حذف سطر من المخزن بالكود (مش محتاج دخول المسؤول) — بيرجع (نجح, رسالة)."""
    if not store.enabled():
        return False, "الحفظ في الريبو مش مفعّل — المسح محتاج GH_TOKEN و GH_REPO."
    hit = {"n": 0}

    def _m(doc):
        keep = []
        for r in doc.get(kind) or []:
            if txt(r.get(field, "")).strip() == txt(value).strip():
                hit["n"] += 1
                continue
            keep.append(r)
        doc[kind] = keep
        return doc
    ok, err, _out = store.save(_m)
    if not ok:
        return False, "المسح مش اتحفظ: %s" % err
    if not hit["n"]:
        return False, "مش لاقي السطر في المخزن — يمكن اتشال قبل كده."
    return True, ""


def _del_setup(store, s):
    """يمسح إعداد مش معتمد: من المخزن لو اتسجل من التطبيق، أو بيتسجل في المحذوفة لو جاي من ملف."""
    sid = txt(s.get("setup_id", "")).strip()

    def _do():
        if not store.enabled():
            return False, "الحفظ في الريبو مش مفعّل — المسح محتاج GH_TOKEN و GH_REPO."
        try:
            doc = safe_doc(store.read() or {})
        except Exception:
            doc = {}
        in_store = any(txt(x.get("setup_id", "")).strip() == sid for x in (doc.get("setups") or []))
        if in_store:
            _dimg = [x.get("path") for x in (s.get("images") or []) if isinstance(x, dict) and x.get("path")]
            ok, err = _store_remove(store, "setups", "setup_id", sid)
            if not ok:
                return False, "المسح مش اتحفظ: %s" % err
            if not _dimg:
                return True, "الإعداد %s اتمسح." % sid
            _iok, _ierr = repo_delete_paths(store, _dimg, "app: حذف إعداد %s وصوره (%d صورة)" % (sid, len(_dimg)))
            if _iok:
                return True, "الإعداد %s اتمسح وصوره %d اتمسحت." % (sid, len(_dimg))
            return True, ("الإعداد %s اتمسح، بس صوره (%d) لسه في الريبو: %s — نضّفها من «الصور غير المستخدمة»."
                          % (sid, len(_dimg), _ierr))
        entry = {"sig": setup_sig(s), "setup_id": sid, "source": s.get("source", ""),
                 "machine_id": txt(s.get("machine_id")), "mold_id": txt(s.get("mold_id")),
                 "product_id": txt(s.get("product_id")), "date": txt(s.get("date")),
                 "status": txt(s.get("status")) or txt(s.get("status_norm")),
                 "deleted_at": datetime.now().strftime("%d/%m/%Y %H:%M"), "deleted_by": "محمد"}
        ok, err = store.add(DELETED_KEY, entry)
        if not ok:
            return False, "المسح مش اتحفظ: %s" % err
        return True, ("الإعداد %s اتشال من التطبيق — الملف زي ما هو، وترجّعه من «الإعدادات المحذوفة»." % sid)
    return _do


# ------------------------------------------------------------ قائمة الإجراءات «⋯»
# كل عنصر في التطبيق ليه قائمة إجراءات: مسح بكود، تعديل بكود، أو فتح للقراءة فقط من غير كود.
# الأكواد بتتقرا من Streamlit Secrets بس (DELETE_CODE و EDIT_CODE) — مفيش كود مكتوب في الملف
# لأن الريبو عام، وأي كود في الملف بيبقى مكشوف.
RO_KEY = "ro_mode"
_RO_SEEN = {}
ACT_KEY = "act_menu"
HIDDEN_KEY = "hidden"


def delete_code_set():
    """كود المسح متاح؟ سر DELETE_CODE بس — مفيش رجوع لكود الاعتماد."""
    return _code_set("DELETE_CODE")


def delete_code_ok(v):
    """صحة كود المسح: سر DELETE_CODE بس."""
    return _code_ok("DELETE_CODE", v)


def ro_on():
    return bool(st.session_state.get(RO_KEY))


def set_ro(v=True):
    st.session_state[RO_KEY] = bool(v)


def ro_banner():
    """شريط وضع القراءة فقط في أول الشاشة."""
    if not ro_on():
        return
    st.markdown('<div class="info"> <b>وضع القراءة فقط</b> — الشاشة دي للعرض بس: '
                'مفيش تعديل، مفيش حفظ، مفيش مسح.</div>', unsafe_allow_html=True)
    _n = _RO_SEEN.get("n", 0)
    _RO_SEEN["n"] = _n + 1
    if st.button("اقفل القراءة فقط", key="ro_off_btn_%d" % _n, width="stretch"):
        set_ro(False)
        st.rerun()


def _store_has(store, kind, field, value):
    """السجل ده موجود في مخزن التطبيق؟ (يعني اتسجل من الموبايل مش من شيت)"""
    try:
        doc = safe_doc(store.read() or {}) if store.enabled() else {}
    except Exception:
        doc = {}
    v = txt(value).strip().lower()
    if not v:
        return False
    return any(txt(r.get(field, "")).strip().lower() == v
               for r in (doc.get(kind) or []) if isinstance(r, dict))


def hidden_rows(store=None):
    st_ = store or get_store()
    try:
        doc = safe_doc(st_.read() or {}) if st_.enabled() else {}
    except Exception:
        doc = {}
    return [x for x in (doc.get(HIDDEN_KEY) or []) if isinstance(x, dict)]


def _is_hidden(rows, kind, key):
    k = code_key(key)
    return any(str(x.get("kind")) == kind and code_key(x.get("key", "")) == k for x in rows)


def _hide_do(store, kind, key, label=""):
    """يشيل العنصر من قوايم التطبيق من غير ما يلمس ملف الإكسل — ويرجع من «الإعدادات المحذوفة»."""
    def _do():
        if not store.enabled():
            return False, "الحفظ في الريبو مش مفعّل — المسح محتاج GH_TOKEN و GH_REPO."
        def _m(doc):
            rows = [x for x in (doc.get(HIDDEN_KEY) or []) if isinstance(x, dict)]
            if any(str(x.get("kind")) == kind and code_key(x.get("key", "")) == code_key(key) for x in rows):
                return doc
            rows.append({"kind": kind, "key": str(key), "label": label or str(key),
                         "at": datetime.now().strftime("%d/%m/%Y %H:%M")})
            doc[HIDDEN_KEY] = rows
            return doc
        ok, err, _out = store.save(_m)
        if not ok:
            return False, "المسح مش اتحفظ: %s" % err
        return True, "%s اتشال من قوايم التطبيق — الملف زي ما هو، وترجّعه من «الإعدادات المحذوفة»." % (label or key)
    return _do


def _unhide_do(store, kind, key):
    def _do():
        if not store.enabled():
            return False, "الحفظ في الريبو مش مفعّل."
        def _m(doc):
            doc[HIDDEN_KEY] = [x for x in (doc.get(HIDDEN_KEY) or [])
                               if not (isinstance(x, dict) and str(x.get("kind")) == kind
                                       and code_key(x.get("key", "")) == code_key(key))]
            return doc
        ok, err, _out = store.save(_m)
        return (True, "رجّعته زي الأول.") if ok else (False, "الرجوع مش اتحفظ: %s" % err)
    return _do


def act_delete(kind, key, rec=None):
    """ينفّذ المسح حسب نوع العنصر: من مخزنه الصح لو اتسجل من التطبيق، وإلا بيتشال من قوايم التطبيق."""
    store = get_store()
    rec = rec or {}
    if kind == "setup":
        return _del_setup(store, rec)()
    if kind == "mold":
        code = txt(rec.get("mold_code", "") or key).strip()
        if str(rec.get("_source", "")).strip() == "تسجيل من التطبيق" or _store_has(store, "molds", "mold_code", code):
            return _del_store_row(store, "molds", "mold_code", code, "الاسطمبة %s" % code)()
        return _hide_do(store, "mold", code, "اسطمبة %s" % code)()
    if kind == "part":
        code = txt(rec.get("part_code", "") or str(key).split("|")[0]).strip()
        if str(rec.get("_row", "")).startswith("app-"):
            return _del_part(store, rec)()
        return _hide_do(store, "part", code, "الجزء %s" % code)()
    if kind == "resin":
        code = txt(rec.get("resin_code", "") or key).strip()
        if _store_has(store, "materials", "resin_code", code):
            return _del_store_row(store, "materials", "resin_code", code, "الخامة %s" % code)()
        return _hide_do(store, "resin", code, "الخامة %s" % code)()
    if kind == "mix":
        return _hide_do(store, "mix", key, "الخلطة %s" % key)()
    if kind == "machine":
        return _hide_do(store, "machine", key, "الماكينة %s" % key)()
    if kind == "sop":
        return _hide_do(store, "sop", key, "الـSOP %s" % key)()
    if kind == "file":
        return _hide_do(store, "file", key, "الملف %s" % key)()
    if kind == "sheet":
        return _hide_do(store, "sheet", key, "الشيت %s" % str(key).split("|")[-1])()
    return False, "النوع ده مش معروف."


def _am_key(kind, key, where):
    clean = re.sub(r"[^0-9A-Za-z]+", "_", str(key))[:26]
    w = re.sub(r"[^0-9A-Za-z]+", "_", str(where))[:14]
    return "%s_%s_%s" % (kind, clean, w)


def act_menu(kind, key, rec=None, label="", where=""):
    """زرار «⋯» جنب كل عنصر: بيفتح قائمة مسح · تعديل · فتح للقراءة فقط."""
    if ro_on():
        return
    k = _am_key(kind, key, where)
    cur = st.session_state.get(ACT_KEY) or {}
    if isinstance(cur, dict) and cur.get("kind") == kind and str(cur.get("key")) == str(key):
        return
    if st.button("⋯", key="am_o_" + k, width="content"):
        st.session_state[ACT_KEY] = {"kind": kind, "key": str(key), "mode": "choose"}
        st.rerun()


def _act_choices(kind, key, rec, k):
    """الاختيارات: اعتماد (للماكينات) · مسح · تعديل · فتح للقراءة فقط."""
    _items = []
    if kind == "machine":
        _items.append(("اعتماد", "approve"))
    _items += [("مسح", "del"), ("تعديل", "edit"), ("قراءة فقط", "ro")]
    _cols = st.columns(len(_items))
    for _col, (_lab, _mode) in zip(_cols, _items):
        with _col:
            if st.button(_lab, key="ac_%s_%s" % (_mode, k), width="stretch"):
                if _mode == "ro":
                    set_ro(True)
                    st.session_state.pop(ACT_KEY, None)
                    if kind in ("setup", "mold", "part", "resin", "mix", "machine", "sop"):
                        go(kind, key)
                    elif kind == "moldspecs":
                        go_page("moldspecs", {"mold": (rec or {}).get("mold_code", "")})
                else:
                    st.session_state[ACT_KEY] = {"kind": kind, "key": str(key), "mode": _mode}
                st.rerun()


def act_panel(kind, key, rec=None, where=""):
    """بلوك الكود والتأكيد اللي بيتفتح من قائمة «⋯»."""
    a = st.session_state.get(ACT_KEY) or {}
    if not isinstance(a, dict) or a.get("kind") != kind or str(a.get("key")) != str(key):
        return
    mode = a.get("mode")
    k = _am_key(kind, key, where)
    rec = rec or {}
    label = txt(rec.get("mold_code", "") or rec.get("part_code", "") or rec.get("resin_code", "")
                or rec.get("mix_code", "") or rec.get("machine_no", "") or rec.get("sheet", "")
                or rec.get("setup_id", "") or key)
    if mode == "choose":
        st.markdown('<div class="sec">إجراءات — %s</div>' % esc(label), unsafe_allow_html=True)
        st.caption("مسح أو تعديل بكود، أو فتح للقراءة فقط من غير كود.")
        _act_choices(kind, key, rec, k)
    elif mode == "del":
        st.markdown('<div class="sec">مسح — %s</div>' % esc(label), unsafe_allow_html=True)
        if not delete_code_set():
            st.markdown('<div class="warnbox">كود المسح مش متظبط عند المسؤول. لازم يضيف '
                        '<b dir="ltr">DELETE_CODE</b> في إعدادات التطبيق (Secrets). مفيش حذف '
                        'ومفيش رجوع لكود تاني.</div>', unsafe_allow_html=True)
        else:
            st.caption("المسح محتاج كود المسح، وبعدين تأكيد.")
            with st.form("delf_" + k, clear_on_submit=False):
                code = st.text_input("كود المسح", type="password", key="ap_c_" + k)
                chk = st.checkbox("أكد إنك عايز تمسح العنصر ده", key="ap_k_" + k)
                _go = st.form_submit_button("امسح", width="stretch", type="primary")
            if _go:
                if not chk:
                    st.error("علّم خانة التأكيد الأول — مفيش حاجة اتغيرت.")
                elif not delete_code_ok(code):
                    st.error("كود المسح مش صح — مفيش حاجة اتغيرت.")
                else:
                    ok, msg = act_delete(kind, key, rec)
                    if ok:
                        st.session_state.pop(ACT_KEY, None)
                        st.session_state.pop("rec", None)
                        st.session_state["rs_msg"] = msg
                        st.rerun()
                    else:
                        st.error(msg)
    elif mode == "approve":
        st.markdown('<div class="sec">اعتماد — %s</div>' % esc(label), unsafe_allow_html=True)
        if not approve_code_set():
            st.markdown('<div class="warnbox">كود الاعتماد مش متظبط عند المسؤول. لازم يضيف '
                        '<b dir="ltr">APPROVE_CODE</b> في إعدادات التطبيق (Secrets).</div>',
                        unsafe_allow_html=True)
        else:
            _cur = txt(rec.get("approve_status", "")) or "غير معتمد"
            st.caption("حالة الاعتماد الحالية: %s" % _cur)
            with st.form("apprf_" + k, clear_on_submit=True):
                st.caption("الاعتماد بيتسجل باسم %s — الكود بيتكتب كل مرة ومش بيتحفظ." % APPROVER_NAME)
                code = approval_code_input("ap_ac_" + k)
                _go = st.form_submit_button("اعتمد الماكينة", width="stretch", type="primary")
            if _go:
                if not approval_code_ok(code):
                    code_fail("ap_ac_" + k, "كود الاعتماد مش صح — مفيش حاجة اتغيرت.")
                else:
                    ok, msg = _machine_approve_do(get_store(), str(key), APPROVER_NAME)()
                    if ok:
                        st.session_state.pop(ACT_KEY, None)
                        st.session_state["rs_msg"] = msg
                        st.rerun()
                    else:
                        st.error(msg)
    elif mode == "edit":
        st.markdown('<div class="sec">تعديل — %s</div>' % esc(label), unsafe_allow_html=True)
        if kind == "machine":
            _machine_edit_form(k, key, rec)
        elif kind not in ("setup", "mold", "moldspecs"):
            st.markdown('<div class="info">العنصر ده بياناته جاية من شيت الإكسل، ومفيش شاشة تعديل ليه في التطبيق — '
                        'عدّله في الشيت نفسه والتطبيق هيقراه أول ما ترفعه.</div>', unsafe_allow_html=True)
        elif not edit_code_set():
            st.markdown('<div class="warnbox">كود التعديل مش متظبط عند المسؤول '
                        '(<b dir="ltr">EDIT_CODE</b> في إعدادات التطبيق).</div>', unsafe_allow_html=True)
        else:
            code = st.text_input("كود التعديل", type="password", key="ap_ec_" + k)
            if st.button("افتح التعديل", key="ap_eg_" + k, width="stretch"):
                if not edit_code_ok(code):
                    st.error("كود التعديل مش صح — مفيش حاجة اتغيرت.")
                else:
                    st.session_state.pop(ACT_KEY, None)
                    if kind == "setup":
                        st.session_state["sheet_act"] = ["edit", str(key)]
                        go("setup", str(key))
                    else:
                        go_page("moldspecs", {"mold": txt(rec.get("mold_code", "") or key),
                                              "client": txt(rec.get("client", ""))})
                    st.rerun()
    if st.button("اقفل القائمة", key="ap_x_" + k):
        st.session_state.pop(ACT_KEY, None)
        st.rerun()


def _status_cls(word):
    w = norm(word)
    if w in (norm("يعمل"), norm("شغال"), norm("معتمد"), norm("تم")):
        return "ok"
    if w in (norm("متوقف"), norm("معلق"), norm("ملغي"), norm("مرفوض")):
        return "bad"
    return "warn"


def row_act(label, kind, key, k, rec=None, menu_label="", chips=None):
    """سطر واحد على شكل كارت: النص والزرار جواه، وزرار «⋯» مركّب جوه حدود الكارت على الشمال.
    الكارت نفسه هو الحاوية (بوردر وخلفية)، والزرار اللي جواه شفاف — عشان يبقوا حاجة واحدة."""
    _rb = str(k)
    _rn = _ROW_SEEN.get(_rb, 0)
    _ROW_SEEN[_rb] = _rn + 1
    _ru = _rb if _rn == 0 else "%s#%d" % (_rb, _rn)
    _rk = "rowcard_" + re.sub(r"[^0-9A-Za-z_]", "_", _ru)
    with st.container(key=_rk):
        st.markdown('<span class="rowmark"></span>', unsafe_allow_html=True)
        nav_button(label, kind, key, k)
        if chips:
            st.markdown('<div class="rowchip">%s</div>' % "".join(
                '<span class="chip %s">%s</span>' % (_status_cls(txt(c)) if cls == "status" else cls, esc(txt(c)))
                for c, cls in chips), unsafe_allow_html=True)
        st.markdown('<span class="menumark"></span>', unsafe_allow_html=True)
        act_menu(kind, key, rec, menu_label or label, k)
    act_panel(kind, key, rec, k)


def _incomplete_items(data, links, store):
    """كل عملية ناقصة: مسودة، جزء، اسطمبة/خامة، أو setting sheet."""
    g = {"drafts": [], "parts": [], "setups": [], "molds": [], "materials": [],
         "setup_molds": [], "setup_resins": []}
    try:
        g["drafts"] = drafts_list()
    except Exception:
        g["drafts"] = []
    try:
        doc = safe_doc(store.read() or {}) if store.enabled() else {}
    except Exception:
        doc = {}
    _molds_ck = {code_key(m.get("mold_code", "")) for m in (data.get("molds") or [])}
    _resins_ck = {code_key(r.get("resin_code", "")) for r in (data.get("resins") or [])}
    # كل الأجزاء — القديمة اللي من شيت Main Data والمسجلة من التطبيق — بنفس المسار
    for rec in data.get("parts") or []:
        mc = txt(rec.get("mold_code", "")).strip()
        rc = txt(rec.get("resin_code", "")).strip()
        miss, miss_mold, miss_resin = [], "", ""
        if mc and code_key(mc) not in _molds_ck:
            miss.append("الاسطمبة %s مش مسجلة" % mc)
            miss_mold = mc
        if rc and code_key(rc) not in _resins_ck:
            miss.append("الخامة %s مش مسجلة" % rc)
            miss_resin = rc
        if miss:
            g["parts"].append({"rec": rec, "miss": miss, "mold": miss_mold, "resin": miss_resin})
    for s in data.get("setups") or []:
        sn = txt(s.get("status_norm", "")).strip()
        if sn and sn != STATUS_OK:
            g["setups"].append(s)
    for m in doc.get("molds") or []:
        code = txt(m.get("mold_code", "")).strip()
        if not code:
            continue
        miss = []
        _cl = txt(m.get("client", "")).strip()
        _pr = txt(m.get("product_id", "") or m.get("product", "")).strip()
        if not _cl and not _pr:
            miss.append("العميل وكود المنتج")
        if miss:
            g["molds"].append({"code": code, "client": txt(m.get("client", "")).strip(), "miss": miss})
    for r in doc.get("materials") or []:
        code = txt(r.get("resin_code", "")).strip()
        if not code:
            continue
        miss = []
        if not txt(r.get("resin_type", "")).strip():
            miss.append("النوع")
        if not txt(r.get("dry_hours", "")).strip() and not txt(r.get("dry_temp", "")).strip():
            miss.append("التجفيف")
        if miss:
            g["materials"].append({"code": code, "miss": miss})
    # اسطمبات وخامات مستخدمة في شيتات الإعدادات ومش مسجلة في شيتاتها
    _listed_molds = {code_key(x["mold"]) for x in g["parts"] if x.get("mold")}
    _listed_resins = {code_key(x["resin"]) for x in g["parts"] if x.get("resin")}
    _sm, _sr = {}, {}
    for st_rec in data.get("setups") or []:
        _mc = txt(st_rec.get("mold_id", "")).strip()
        _rc = txt(st_rec.get("material_id", "")).strip()
        if _mc and code_key(_mc) and code_key(_mc) not in _molds_ck and code_key(_mc) not in _listed_molds:
            _sm.setdefault(code_key(_mc), {"code": _mc, "client": txt(st_rec.get("client", "")).strip()})
        if _rc and code_key(_rc) and code_key(_rc) not in _resins_ck and code_key(_rc) not in _listed_resins:
            _sr.setdefault(code_key(_rc), {"code": _rc, "review": True,
                                           "raw": txt(st_rec.get("resin_type", ""))})
    g["setup_molds"] = list(_sm.values())
    g["setup_resins"] = list(_sr.values())
    return g


def render_resume_page(data, links, store):
    """تكملة إضافة: كل عملية ناقصة وطريقة تكميلها من مكانها."""
    store_warn()
    g = _incomplete_items(data, links, store)
    total = sum(len(v) for v in g.values())
    if not total:
        st.markdown('<div class="info">مفيش أي عملية ناقصة — كله مكتمل.</div>', unsafe_allow_html=True)
        return
    st.markdown('<span class="chip">%d عملية ناقصة</span>' % total, unsafe_allow_html=True)
    _msg = st.session_state.pop("rs_msg", None)
    if _msg:
        st.success(_msg)
    st.caption("كل واحدة بتفتح من مكانها بالبيانات اللي اتكتبت قبل كده. "
               "وزرار «⋯» جنب كل عنصر بيفتح قائمة: مسح · تعديل · فتح للقراءة فقط. "
               "المسودة قائمتها «تكملة» و«حذف» بس، من غير أي كود.")

    if g["drafts"]:
        st.markdown('<div class="sec">فورم وقف في النص (%d)</div>' % len(g["drafts"]), unsafe_allow_html=True)
        for i, d in enumerate(g["drafts"][:20]):
            c1, c2 = st.columns([4, 1])
            with c1:
                st.caption("**%s** · وقفت عند: %s · آخر حفظ %s"
                           % (d.get("title") or d.get("id"), d.get("step") or "—", d.get("updated") or "—"))
            with c2:
                draft_menu(d, i)
            draft_delete_confirm(d, i)

    if g["parts"]:
        st.markdown('<div class="sec">أجزاء لسه محتاجة تسجيل (%d)</div>' % len(g["parts"]), unsafe_allow_html=True)
        st.caption("كل الأجزاء — القديمة اللي في شيت Main Data والمسجلة من التطبيق — اللي اسطمبتها أو خامتها مش مسجلة.")
        for i, it in enumerate(g["parts"][:25]):
            rec = it["rec"]
            st.markdown('<div class="info"><b>%s</b>%s<br>%s</div>'
                        % (esc(rec.get("part_code") or "—"),
                           (" — " + esc(rec.get("part_name"))) if rec.get("part_name") else "",
                           esc(" · ".join(it["miss"]))), unsafe_allow_html=True)
            if it.get("mold"):
                st.button("سجل الاسطمبة %s" % it["mold"], key="rs_pm_%d" % i, width="stretch",
                          on_click=_go_new_mold,
                          args=({"mold": it["mold"], "client": rec.get("client", ""),
                                 "product": rec.get("part_code", ""),
                                 "resin": rec.get("resin_code", "")},))
            if it.get("resin"):
                st.button("سجل الخامة %s" % it["resin"], key="rs_pr_%d" % i, width="stretch",
                          on_click=_go_new_material,
                          args=({"code": it["resin"], "mb": rec.get("mb_code", "")},))
            if str(rec.get("_row", "")).startswith("app-"):
                _resume_delete_row("p_%d" % i, _del_part(store, rec), " مسح الجزء")
            else:
                st.caption("الجزء ده من شيت Main Data — بيتشال من الشيت نفسه مش من التطبيق.")
        if len(g["parts"]) > 25:
            st.caption("معروض أول 25 من %d." % len(g["parts"]))

    if g["setup_molds"]:
        st.markdown('<div class="sec">اسطمبات في شيتات الإعدادات ومش في شيت الاسطمبات (%d)</div>'
                    % len(g["setup_molds"]), unsafe_allow_html=True)
        for i, m in enumerate(g["setup_molds"][:25]):
            st.markdown('<div class="info"><b>%s</b>%s</div>'
                        % (esc(m["code"]), (" — " + esc(m["client"])) if m.get("client") else ""),
                        unsafe_allow_html=True)
            st.button("سجل الاسطمبة %s" % m["code"], key="rs_sm_%d" % i, width="stretch",
                      on_click=_go_new_mold, args=({"mold": m["code"], "client": m.get("client", "")},))
            st.caption("الكود ده جاي من شيت إعدادات — بيتشال مع الإعداد نفسه من «إعدادات تشغيل مش مكتملة».")
        if len(g["setup_molds"]) > 25:
            st.caption("معروض أول 25 من %d." % len(g["setup_molds"]))

    if g["setup_resins"]:
        st.markdown('<div class="sec">خامات في شيتات الإعدادات ومش في شيت الخامات (%d)</div>'
                    % len(g["setup_resins"]), unsafe_allow_html=True)
        for i, r in enumerate(g["setup_resins"][:25]):
            st.markdown('<div class="info"><b>%s</b></div>' % esc(r["code"]), unsafe_allow_html=True)
            st.button("سجل الخامة %s" % r["code"], key="rs_sr_%d" % i, width="stretch",
                      on_click=_go_new_material, args=({"code": r["code"]},))
        if len(g["setup_resins"]) > 25:
            st.caption("معروض أول 25 من %d." % len(g["setup_resins"]))

    if g["setups"]:
        st.markdown('<div class="sec">إعدادات تشغيل مش مكتملة (%d)</div>' % len(g["setups"]),
                    unsafe_allow_html=True)
        st.caption("الحالة مش «%s» — افتح الإعداد وكمّل اللي ناقص." % STATUS_OK)
        for i, s in enumerate(g["setups"][:40]):
            label = " %s — %s · %s" % (s.get("setup_id") or "—", s.get("product_id") or s.get("product_name") or "—",
                                         s.get("status") or s.get("status_norm") or "—")
            nav_button(label, "setup", s.get("setup_id"), "rs_s_%d" % i)
            _resume_delete_row("s_%d" % i, _del_setup(store, s), " مسح الإعداد")
        if len(g["setups"]) > 40:
            st.caption("معروض أول 40 من %d." % len(g["setups"]))

    if g["molds"]:
        st.markdown('<div class="sec">اسطمبات مسجلة من التطبيق وناقصة (%d)</div>' % len(g["molds"]),
                    unsafe_allow_html=True)
        for i, m in enumerate(g["molds"][:20]):
            st.markdown('<div class="info"><b>%s</b><br>ناقص: %s</div>'
                        % (esc(m["code"]), esc("، ".join(m["miss"]))), unsafe_allow_html=True)
            st.button("افتح مواصفات الاسطمبة", key="rs_m_%d" % i, width="stretch",
                      on_click=go_page, args=("moldspecs", {"mold": m["code"], "client": m["client"]}))
            _resume_delete_row("m_%d" % i, _del_store_row(store, "molds", "mold_code", m["code"],
                                                         "الاسطمبة %s" % m["code"]), " مسح الاسطمبة")

    if g["materials"]:
        st.markdown('<div class="sec">خامات مسجلة من التطبيق وناقصة (%d)</div>' % len(g["materials"]),
                    unsafe_allow_html=True)
        for _i, m in enumerate(g["materials"][:20]):
            st.markdown('<div class="info"><b>%s</b><br>ناقص: %s</div>'
                        % (esc(m["code"]), esc("، ".join(m["miss"]))), unsafe_allow_html=True)
            _resume_delete_row("mat_%d" % _i, _del_store_row(store, "materials", "resin_code", m["code"],
                                                             "الخامة %s" % m["code"]), " مسح الخامة")
        st.caption("بيانات الخامة بتتكتب من «إضافة إعدادات تشغيل» ← تسجيل اسطمبة (قسم الخامة).")


def _go_new(kind, pre):
    """يفتح صفحة تسجيل جديدة (newmaterial / newmold) ومعاها البيانات اللي ناقصة."""
    st.session_state["%s_prefill" % kind] = pre or {}
    go_page("new" + kind, None)


def _go_new_material(pre):
    """يفتح تسجيل خامة جديدة ومعاه الكود اللي ناقص."""
    _go_new("material", pre)


QR_COLS, QR_ROWS = 3, 6
QR_MARGIN = 10.0          # مم
QR_PAGE_W, QR_PAGE_H = 210.0, 297.0


def _qr_png(url, box=6, border=2):
    """صورة QR كـPNG في الذاكرة. تصحيح خطأ عالي عشان الاستيكر لو اتخدش يفضل يتقرا."""
    try:
        import qrcode
        from qrcode.constants import ERROR_CORRECT_H
    except Exception:
        return None
    try:
        qr = qrcode.QRCode(error_correction=ERROR_CORRECT_H, box_size=box, border=border)
        qr.add_data(url)
        qr.make(fit=True)
        img = qr.make_image(fill_color="black", back_color="white").convert("RGB")
        bio = BytesIO()
        img.save(bio, format="PNG")
        bio.seek(0)
        return bio
    except Exception:
        return None


def qr_items(data):
    """كل ماكينة وكل اسطمبة في البيانات — الجديد بيدخل هنا أوتوماتيك لأنه من نفس المصدر."""
    out = []
    for m in sorted(data.get("machines") or [], key=_machine_sort_key):
        _c = txt(m.get("machine_no"))
        if _c:
            out.append({"kind": "machine", "code": _c, "label": "ماكينة",
                        "sub": txt(m.get("model")), "url": qr_target("machine", _c)})
    for m in (data.get("molds") or []):
        _c = txt(m.get("mold_code"))
        if _c:
            out.append({"kind": "mold", "code": _c, "label": "اسطمبة",
                        "sub": txt(m.get("client")), "url": qr_target("mold", _c)})
    return out


def build_qr_pdf(items):
    """A4: 3×6 في الصفحة، كل استيكر فيه QR + الكود بخط لاتيني كبير + وصف عربي صغير، وعلامات قص."""
    try:
        from fpdf import FPDF
    except Exception:
        return None, "مكتبة PDF مش متوفرة (fpdf2)"
    try:
        import qrcode  # noqa: F401
    except Exception:
        return None, "مكتبة qrcode مش متوفرة — ضيفها في requirements.txt"
    # العربي لو الخط متاح على السيرفر؛ لو مش متاح بنطبع الليبل بالإنجليزي — الصفحة بتطلع في الحالتين.
    font = None
    try:
        font = pdf_font_path()
    except Exception:
        font = None
    pdf = FPDF(format="A4")
    pdf.set_margins(QR_MARGIN, QR_MARGIN, QR_MARGIN)
    pdf.set_auto_page_break(False)
    if font:
        pdf.add_font(PDF_FONT, "", font)
        try:
            pdf.set_text_shaping(True)
        except Exception:
            pass
    else:
        _pdf_fallback(pdf)
    cell_w = (QR_PAGE_W - 2 * QR_MARGIN) / QR_COLS
    cell_h = (QR_PAGE_H - 2 * QR_MARGIN) / QR_ROWS
    made = 0
    for i, it in enumerate(items):
        col, row = i % QR_COLS, (i // QR_COLS) % QR_ROWS
        if i % (QR_COLS * QR_ROWS) == 0:
            pdf.add_page()
            # علامات قص على حواف الصفحة
            pdf.set_draw_color(150, 150, 150)
            pdf.set_line_width(0.2)
            for _c in range(QR_COLS + 1):
                _x = QR_MARGIN + _c * cell_w
                pdf.line(_x, 2, _x, QR_MARGIN - 2)
                pdf.line(_x, QR_PAGE_H - QR_MARGIN + 2, _x, QR_PAGE_H - 2)
            for _r in range(QR_ROWS + 1):
                _y = QR_MARGIN + _r * cell_h
                pdf.line(2, _y, QR_MARGIN - 2, _y)
                pdf.line(QR_PAGE_W - QR_MARGIN + 2, _y, QR_PAGE_W - 2, _y)
        x = QR_MARGIN + col * cell_w
        y = QR_MARGIN + row * cell_h
        png = _qr_png(it["url"])
        if png is None:
            continue
        side = min(cell_w - 12, cell_h - 20)
        pdf.image(png, x=x + (cell_w - side) / 2, y=y + 2, w=side, h=side)
        pdf.set_font("Helvetica", "B", 10)
        pdf.set_xy(x, y + side + 3)
        pdf.cell(cell_w, 5, it["code"], align="C")
        pdf.set_xy(x, y + side + 8)
        if font:
            pdf.set_font(PDF_FONT, "", 8)
            _lab = it["label"] + ((" · " + it["sub"]) if it["sub"] else "")
            pdf.cell(cell_w, 4, _pdf_rtl(_lab), align="C")
        else:
            pdf.set_font("Helvetica", "", 7)
            _lab = ("MACHINE " if it["kind"] == "machine" else "MOLD ") + _pdf_ascii(it["code"])
            _sub = _pdf_ascii(it["sub"])
            if _sub:
                _lab += " - " + _sub
            try:
                pdf.cell(cell_w, 4, _lab[:38], align="C")
            except Exception:
                pdf.cell(cell_w, 4, "", align="C")
        made += 1
    if not made:
        return None, "مفيش استيكرات اتولدت"
    out = pdf.output()
    return (bytes(out) if not isinstance(out, (bytes, bytearray)) else bytes(out)), ""


def render_qr_page(data, links, store=None):
    """صفحة طباعة QR — أي ماكينة أو اسطمبة في البيانات ليها كود، والجديد بياخده أوتوماتيك."""
    st.markdown('<div class="rec-title">طباعة QR للمكن والاسطمبات</div>', unsafe_allow_html=True)
    st.caption("كل ماكينة وكل اسطمبة في البيانات ليها كود جاهز. أي واحدة تتسجل جديد بتظهر هنا على طول، "
               "من نفس مصدر البيانات مش من قايمة ثابتة.")
    _items = qr_items(data)
    _m = [x for x in _items if x["kind"] == "machine"]
    _d = [x for x in _items if x["kind"] == "mold"]
    st.caption("اللينك اللي بيتحط في الكود: %s?machine=… أو ?mold=…" % BASE_URL)
    c1, c2 = st.columns(2)
    with c1:
        st.markdown('<div class="crsmeta">ماكينات (%d)</div>' % len(_m), unsafe_allow_html=True)
        pick_m = st.multiselect("ماكينات", [x["code"] for x in _m], key="qr_pick_m",
                                label_visibility="collapsed")
    with c2:
        st.markdown('<div class="crsmeta">اسطمبات (%d)</div>' % len(_d), unsafe_allow_html=True)
        pick_d = st.multiselect("اسطمبات", [x["code"] for x in _d], key="qr_pick_d",
                                label_visibility="collapsed")
    _sel = [x for x in _m if x["code"] in set(pick_m)] + [x for x in _d if x["code"] in set(pick_d)]
    st.caption("مختار %d استيكر — الصفحة بتاخد %d (3×6)." % (len(_sel), QR_COLS * QR_ROWS))
    if st.button("جهّز PDF للطباعة", key="qr_go", width="stretch", type="primary", disabled=not _sel):
        with st.spinner("بيجهّز الاستيكرات…"):
            raw, err = build_qr_pdf(_sel)
        if err:
            st.error(err)
        else:
            st.session_state["qr_pdf"] = raw
            st.session_state["qr_pdf_n"] = len(_sel)
    if st.session_state.get("qr_pdf"):
        st.download_button("نزّل PDF (%d استيكر)" % int(st.session_state.get("qr_pdf_n") or 0),
                           data=st.session_state["qr_pdf"], file_name="qr_stickers.pdf",
                           mime="application/pdf", key="qr_dl", width="stretch")
        st.caption("اطبع بمقاس A4 100% (من غير Fit to page) عشان المقاس يطلع مظبوط.")


def render_new_material(data, links, store):
    """تسجيل خامة جديدة — نفس خانات قسم الخامة اللي في تسجيل الاسطمبة."""
    st.markdown('<div class="rec-title">تسجيل خامة جديدة</div>', unsafe_allow_html=True)
    if not store.enabled():
        st.markdown('<div class="warnbox"> الحفظ في الريبو مش مفعّل لسه، فالخامة مش هتتسجل في الدليل.</div>',
                    unsafe_allow_html=True)
    st.caption(store_diag_line(store))
    _pre = st.session_state.pop("material_prefill", None) or {}
    st.text_input("كود الخامة *", key="nmat_code", value=_pre.get("code", ""))
    st.text_input("وصف الخامة", key="nmat_desc", placeholder="مثال: بولي بروبيلين حقن، أسود")
    c1, c2 = st.columns(2)
    with c1:
        st.text_input("نوع الخامة", key="nmat_type")
    with c2:
        st.text_input("نسبة الكسر (%)", key="nmat_scrap")
    st.text_input("المصنع / الشركة", key="nmat_supplier", placeholder="مثال: SABIC، ExxonMobil")
    c1, c2 = st.columns(2)
    with c1:
        st.text_input("زمن التجفيف (ساعة)", key="nmat_dh")
    with c2:
        st.text_input("حرارة التجفيف (C)", key="nmat_dt")
    c1, c2 = st.columns(2)
    with c1:
        st.text_input("كود الماستر باتش", key="nmat_mb", value=_pre.get("mb", ""))
    with c2:
        st.text_input("نسبة الماستر باتش", key="nmat_mbp")
    if st.button("احفظ الخامة", key="nmat_save", width="stretch", type="primary"):
        _code = (st.session_state.get("nmat_code") or "").strip()
        if not _code:
            st.error("اكتب كود الخامة الأول.")
        elif _code_taken(data, store, "material", _code):
            st.markdown('<div class="info">الخامة <b>%s</b> موجودة بالفعل في الدليل — مفيش داعي لتسجيلها تاني.</div>'
                        % esc(_code), unsafe_allow_html=True)
        else:
            _followup_save(store, "materials", "كود الخامة",
                           material_record(_code, (st.session_state.get("nmat_type") or "").strip(),
                                           (st.session_state.get("nmat_dh") or "").strip(),
                                           (st.session_state.get("nmat_dt") or "").strip(),
                                           (st.session_state.get("nmat_scrap") or "").strip(),
                                           (st.session_state.get("nmat_mb") or "").strip(), "",
                                           (st.session_state.get("nmat_mbp") or "").strip(),
                                           (st.session_state.get("nmat_desc") or "").strip(),
                                           (st.session_state.get("nmat_supplier") or "").strip()),
                           "اتسجلت الخامة %s — بقت في شيت الخامات." % _code)


def _go_new_mold(pre):
    """يفتح تسجيل اسطمبة جديدة ومعاه بيانات الجزء اللي اتسجل."""
    _go_new("mold", pre)


def _part_next_steps(data, links, store, rec):
    """بعد تسجيل الجزء: تسجيل الاسطمبة لو مش مسجلة، وبعدها الخامة لو مش مسجلة."""
    mold_code = (rec.get("mold_code") or "").strip()
    resin_code = (rec.get("resin_code") or "").strip()
    st.markdown('<div class="sec">الخطوة اللي بعدها</div>', unsafe_allow_html=True)
    st.caption("آخر جزء اتسجل من هنا: %s%s." % (rec.get("part_code") or "—",
               (" — %s" % rec.get("part_name")) if rec.get("part_name") else ""))
    if mold_code and not _code_taken(data, store, "mold", mold_code):
        st.markdown('<div class="info">كود الاسطمبة <b>%s</b> مش مسجل في شيت الاسطمبات — سجله دلوقتي. '
                    'الفورم هيفتح ومعاه الكود والعميل وكود المنتج وكود الخامة.</div>' % esc(mold_code),
                    unsafe_allow_html=True)
        st.button("تسجيل اسطمبة جديدة", key="np_to_mold", width="stretch",
                  on_click=_go_new_mold, args=({"mold": mold_code, "client": rec.get("client", ""),
                                                "product": rec.get("part_code", ""),
                                                "resin": resin_code},))
        st.caption("بعد ما تحفظ الاسطمبة، ارجع للصفحة دي — لو كود الخامة لسه مش مسجل هتلاقي خطوة الخامة.")
        return
    if resin_code and not _code_taken(data, store, "material", resin_code):
        st.markdown('<div class="info">كود الخامة <b>%s</b> مش مسجل في شيت الخامات — سجله دلوقتي.</div>'
                    % esc(resin_code), unsafe_allow_html=True)
        st.button("تسجيل خامة جديدة", key="np_to_resin", width="stretch",
                  on_click=_go_new_material, args=({"code": resin_code, "mb": rec.get("mb_code", "")},))
        st.caption("الفورم هيفتح ومعاه كود الخامة وكود الماستر باتش.")
        return
    st.markdown('<div class="info">الجزء اتسجل، والاسطمبة والخامة موجودين في الدليل — مفيش خطوات ناقصة.</div>',
                unsafe_allow_html=True)


def render_new_part(data, links, store):
    """إضافة جزء جديد من التطبيق — بيتحفظ في مخزن التطبيق، مش في ملفاته."""
    st.markdown('<div class="rec-title">جزء جديد</div>', unsafe_allow_html=True)
    st.caption("بيتحفظ في مخزن التطبيق زي إعدادات التشغيل. مفيش أي ملف إكسل بيتعدل.")
    if not store.enabled():
        st.markdown('<div class="warnbox"> الحفظ في الريبو مش مفعّل لسه — اكتب عادي وهتقدر تنزّل اللي كتبته.</div>',
                    unsafe_allow_html=True)
    st.caption(store_diag_line(store))
    st.text_input("العميل", key="np_client")
    st.text_input("كود الاسطمبة", key="np_mold")
    st.text_input("كود المنتج", key="np_code")
    st.text_input("اسم المنتج", key="np_name")
    st.text_input("كود الخامة", key="np_resin")
    st.text_input("كود الماستر باتش", key="np_mb")
    if st.button("حفظ الجزء", key="np_save", width="stretch", type="primary"):
        rec = {"client": (st.session_state.get("np_client") or "").strip(),
               "mold_code": (st.session_state.get("np_mold") or "").strip(),
               "part_code": (st.session_state.get("np_code") or "").strip(),
               "part_name": (st.session_state.get("np_name") or "").strip(),
               "resin_code": (st.session_state.get("np_resin") or "").strip(),
               "mb_code": (st.session_state.get("np_mb") or "").strip(),
               "added_at": datetime.now().strftime("%Y-%m-%d %H:%M"),
               "status": "تجريبي"}
        if not (rec["part_code"] or rec["part_name"]):
            st.error("اكتب كود المنتج أو اسمه على الأقل.")
        elif not store.enabled():
            st.markdown('<div class="info">الجزء اتسجل على الشاشة بس. الحفظ في الريبو محتاج GH_TOKEN و GH_REPO.</div>',
                        unsafe_allow_html=True)
        else:
            ok, msg = store.add("new_parts", rec)
            if ok:
                st.session_state["np_last"] = rec
                st.success("تم حفظ الجزء — هتلاقيه في «الأجزاء» ← «BOM التشغيل» تحت العميل %s."
                           % (rec["client"] or "بدون عميل"))
            else:
                st.error("الحفظ فشل: %s — %s" % (_LAST_GH.get("status") or "؟", msg))
    _last = st.session_state.get("np_last")
    if _last:
        _part_next_steps(data, links, store, _last)


def render_print_page(data, links):
    sid = st.session_state.get("print_id") or ""
    rec = next((x for x in data.get("setups", []) if x.get("setup_id") == sid), None)
    if not rec:
        st.warning("مش لاقي الإعداد ده.")
        return
    st.markdown('<style>@media print{[data-testid="stSidebar"],[data-testid="stToolbar"],'
                '[data-testid="stHeader"],[data-testid="stDecoration"],.stButton,.stDownloadButton{display:none!important}'
                '.block-container{padding:0!important;max-width:100%!important}}</style>', unsafe_allow_html=True)
    st.caption("من الموبايل: زر المشاركة → طباعة → Save as PDF. الصفحة دي معمولة للورق.")
    if st.button("اطبع", key="pr_go", width="stretch"):
        st.components.v1.html("<script>parent.window.print();</script>", height=0)
    st.markdown(sheet_html(rec), unsafe_allow_html=True)


def new_rows_xlsx(store):
    """ملف xlsx فيه صفوف الاسطمبات والخامات الجديدة اللي اتسجلت من الموبايل."""
    import io as _io
    from openpyxl import Workbook
    doc = safe_doc(store.read()) if store.enabled() else {}
    wb = Workbook()
    ws = wb.active
    ws.title = "اسطمبات جديدة"
    ws.append(["mold_code", "client", "product_code", "machine_no"])
    for m in doc.get("molds") or []:
        ws.append([m.get("mold_code", m.get("mold_id", "")), m.get("client", ""),
                   m.get("product_id", ""), m.get("machine_id", "")])
    ws2 = wb.create_sheet("خامات جديدة")
    ws2.append(["resin_code", "resin_type", "resin_desc", "supplier", "color", "dry_hours", "dry_temp",
                "mb_code", "mb_color", "mb_pct"])
    for m in doc.get("materials") or []:
        ws2.append([m.get("resin_code", ""), m.get("resin_type", ""), m.get("resin_desc", ""),
                    m.get("supplier", ""), m.get("color", ""), m.get("dry_hours", ""),
                    m.get("dry_temp", ""), m.get("mb_code", ""), m.get("mb_color", ""), m.get("mb_pct", "")])
    buf = _io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


MACHINE_EDIT_FIELDS = [("machine_no", "رقم الماكينة"), ("model", "النوع / الموديل"),
                       ("place", "المكان"), ("clamp_ton", "قوة الغلق (طن)"),
                       ("status", "الحالة"), ("serial", "رقم التسلسل")]

# عنوان الخانة في شيت الماكينات لكل حقل بنعدّله — عشان الجدول يمشي مع الكارت
MACHINE_PAIR_LABELS = {
    "machine_no": ("رقم الماكينه", "رقم الماكينة", "machine_no"),
    "model": ("النوع", "الموديل", "model"),
    "place": ("المكان", "place"),
    "clamp_ton": ("قوه غلق الاسطمبات ( Ton)", "قوة غلق الاسطمبات ( Ton)", "clamp_ton"),
    "status": ("الحاله", "الحالة", "status"),
    "serial": ("رقم التسلسل", "serial"),
}


def _machine_pairs_patch(pairs, fields):
    """يحدّث خانات الجدول اللي اتعدلت، ويزود اللي مش موجود."""
    out, done = [], set()
    for k, v in (pairs or []):
        f = next((fld for fld, labs in MACHINE_PAIR_LABELS.items()
                  if fld in (fields or {}) and norm(k) in {norm(x) for x in labs}), None)
        if f:
            out.append([k, fields[f]])
            done.add(f)
        else:
            out.append([k, v])
    for f, v in (fields or {}).items():
        if f in done:
            continue
        labs = MACHINE_PAIR_LABELS.get(f)
        if labs:
            out.append([labs[0], v])
    return out


def _machine_edit_do(store, src_no, fields, old_vals, label=""):
    """يحفظ تعديل ماكينة في مخزن التطبيق (من غير ما يلمس شيت الإكسل)."""
    def _do():
        if not store.enabled():
            return False, "الحفظ في الريبو مش مفعّل — التعديل محتاج GH_TOKEN و GH_REPO."
        if not fields:
            return False, "مفيش أي حقل اتغير."

        def _m(doc):
            rows = [x for x in (doc.get("machine_edits") or []) if isinstance(x, dict)]
            _cur = next((x for x in rows if code_key(x.get("machine_no", "")) == code_key(src_no)), None)
            # دمج مع السجل الموجود لنفس الماكينة — مش استبداله، عشان الرقم الجديد ميرجعش للقديم
            _fields = dict((_cur or {}).get("fields") or {})
            _old = dict((_cur or {}).get("old") or {})
            for _k2, _v2 in (fields or {}).items():
                if _k2 not in _old:
                    _old[_k2] = (old_vals or {}).get(_k2, "")
                _fields[_k2] = _v2
            rows = [x for x in rows if code_key(x.get("machine_no", "")) != code_key(src_no)]
            rows.append({"machine_no": str(src_no), "fields": _fields, "old": _old,
                         "at": datetime.now().strftime("%d/%m/%Y %H:%M")})
            doc["machine_edits"] = rows
            return doc
        ok, err, _o = store.save(_m)
        if not ok:
            return False, "التعديل مش اتحفظ: %s" % err
        _n = txt(fields.get("machine_no", ""))
        if _n and code_key(_n) != code_key(src_no):
            return True, "الماكينة %s بقت %s — الصف انتقل بكل بياناته." % (src_no, _n)
        return True, "تعديل الماكينة %s اتحفظ." % src_no
    return _do


def _machine_approve_do(store, machine_no, by, status="معتمد"):
    """اعتماد ماكينة في مخزن التطبيق باسم المعتمد وتاريخه."""
    def _do():
        if not store.enabled():
            return False, "الحفظ في الريبو مش مفعّل — الاعتماد محتاج GH_TOKEN و GH_REPO."

        def _m(doc):
            rows = [x for x in (doc.get("machine_approvals") or []) if isinstance(x, dict)]
            rows = [x for x in rows if code_key(x.get("machine_no", "")) != code_key(machine_no)]
            rows.append({"machine_no": str(machine_no), "status": status, "by": by,
                         "date": datetime.now().strftime("%d/%m/%Y %H:%M")})
            doc["machine_approvals"] = rows
            return doc
        ok, err, _o = store.save(_m)
        return (True, "اعتماد الماكينة %s اتحفظ باسم %s." % (machine_no, by)) if ok else (
            False, "الاعتماد مش اتحفظ: %s" % err)
    return _do


def machine_edits_xlsx(store):
    """ملف xlsx فيه تعديلات واعتمادات الماكينات اللي اتسجلت من التطبيق."""
    from openpyxl import Workbook
    doc = safe_doc(store.read()) if store.enabled() else {}
    wb = Workbook()
    ws = wb.active
    ws.title = "تعديلات الماكينات"
    ws.append(["machine_no", "field", "old", "new", "at"])
    for e in (doc.get("machine_edits") or []):
        if not isinstance(e, dict):
            continue
        _old = e.get("old") or {}
        for f, v in (e.get("fields") or {}).items():
            ws.append([e.get("machine_no", ""), f, _old.get(f, ""), v, e.get("at", "")])
    ws2 = wb.create_sheet("اعتماد الماكينات")
    ws2.append(["machine_no", "status", "approved_by", "date"])
    for a in (doc.get("machine_approvals") or []):
        if isinstance(a, dict):
            ws2.append([a.get("machine_no", ""), a.get("status", ""), a.get("by", ""), a.get("date", "")])
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _machine_edit_form(k, key, rec):
    """شاشة تعديل ماكينة: نفس كود التعديل القديم، والصف بينتقل لو رقم الماكينة اتغير."""
    rec = rec or {}
    if not edit_code_set():
        st.markdown('<div class="warnbox">كود التعديل مش متظبط عند المسؤول '
                    '(<b dir="ltr">EDIT_CODE</b> في إعدادات التطبيق).</div>', unsafe_allow_html=True)
        return
    st.caption("التعديل بيتحفظ في مخزن التطبيق (مش في شيت الإكسل). لو غيّرت رقم الماكينة، "
               "الصف بينتقل بكل بياناته والترتيب بيتظبط لوحده.")
    vals = {}
    with st.form("mef_" + k, clear_on_submit=False):
        code = st.text_input("كود التعديل", type="password", key="ap_mec_" + k)
        for f, lab in MACHINE_EDIT_FIELDS:
            vals[f] = st.text_input(lab, value=txt(rec.get(f, "")), key="ap_mef_%s_%s" % (k, f))
        _go = st.form_submit_button("احفظ التعديل", width="stretch", type="primary")
    if _go:
        if not edit_code_ok(code):
            st.error("كود التعديل مش صح — مفيش حاجة اتغيرت.")
            return
        src = txt(rec.get("_orig_no") or rec.get("machine_no") or key).strip()
        fields, old = {}, {}
        for f, lab in MACHINE_EDIT_FIELDS:
            nv = txt(vals.get(f, "")).strip()
            ov = txt(rec.get(f, "")).strip()
            if nv != ov:
                fields[f] = nv
                old[f] = ov
        ok, msg = _machine_edit_do(get_store(), src, fields, old)()
        if ok:
            st.session_state.pop(ACT_KEY, None)
            st.session_state.pop("rec", None)
            st.session_state["rs_msg"] = msg
            st.rerun()
        else:
            st.error(msg)


def _machines_export(store=None):
    """زر تصدير تعديلات واعتمادات الماكينات (Excel) — بيظهر لما يبقى فيه تعديلات."""
    st_ = store or get_store()
    try:
        doc = safe_doc(st_.read() or {}) if st_.enabled() else {}
    except Exception:
        doc = {}
    _ne = len([x for x in (doc.get("machine_edits") or []) if isinstance(x, dict)])
    _na = len([x for x in (doc.get("machine_approvals") or []) if isinstance(x, dict)])
    if not (_ne or _na):
        return
    st.caption("تعديلات الماكينات في التطبيق: %d تعديل · %d اعتماد. الملفات الأصلية زي ما هي." % (_ne, _na))
    try:
        st.download_button("نزّل تعديلات واعتمادات الماكينات (xlsx)", data=machine_edits_xlsx(st_),
                           file_name="machine_edits.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           key="dl_machine_edits", width="stretch")
    except Exception:
        st.caption("ملف التعديلات مش جاهز دلوقتي.")


def go_page(page, prefill=None):
    st.session_state.pop("rec", None)
    try:
        st.query_params.pop("r", None)
    except Exception:
        pass
    st.session_state["page"] = page
    if prefill:
        st.session_state["entry_prefill"] = prefill


# ------------------------------------------------------------------ main
# ------------------------------------------------------------ الملفات والقوائم
# كل ملف اكسل في الريبو بيتعرض لوحده باسمه، وشيتاته قوايم، وكل خانة فاضية
# بتظهر زي ما هي. مفيش دمج ومفيش كتابة في أي ملف.


def file_label(name):
    """اسم الملف من غير .xlsx — الاسم ده اللي الفني بيشوفه."""
    n = str(name or "")
    return n[:-5] if n.lower().endswith(".xlsx") else n


def disp_name(name):
    """اسم الملف للعرض بس — من غير الهاش اللي بيتحط في آخر الاسم وقت الرفع.
    الملف نفسه على الريبو زي ما هو."""
    n = str(name or "")
    base, ext = os.path.splitext(n)
    base = re.sub(r"-[0-9a-fA-F]{8}$", "", base)
    return base + ext


# --------------------------------------- تعليمات قراءة البيانات: المربعات الحمرا اللي في الشيت
def _x_sheet_metrics(z, sheet_path):
    """(عرض كل عمود، ارتفاع كل صف) من شيت الاكسل — عشان نحوّل مكان الصور والمربعات لنفس المقياس."""
    try:
        s = z.read(sheet_path).decode("utf-8", "ignore")
    except KeyError:
        return {}, {}, 8.43, 15.0
    dw, dh = 8.43, 15.0
    m = re.search(r"<sheetFormatPr[^>]*defaultColWidth=\"([\d.]+)\"", s)
    if m:
        dw = float(m.group(1))
    m = re.search(r"<sheetFormatPr[^>]*defaultRowHeight=\"([\d.]+)\"", s)
    if m:
        dh = float(m.group(1))
    cols, rows = {}, {}
    for c in re.findall(r"<col [^>]*>", s):
        mn, mx, w = re.search(r'min="(\d+)"', c), re.search(r'max="(\d+)"', c), re.search(r'width="([\d.]+)"', c)
        if not (mn and mx and w):
            continue
        for i in range(int(mn.group(1)), int(mx.group(1)) + 1):
            cols[i] = float(w.group(1))
    for r in re.findall(r"<row [^>]*>", s):
        rn, ht = re.search(r'r="(\d+)"', r), re.search(r'ht="([\d.]+)"', r)
        if rn:
            rows[int(rn.group(1))] = float(ht.group(1)) if ht else dh
    return cols, rows, dw, dh


def _x_read_help_items(z, sheet_path):
    """[(row, col, bytes)] — صور الشيت وفيها المربعات الحمرا اللي متحددة عليها في الشيت نفسه."""
    rels = _x_rels(z, sheet_path)
    drawings = [_x_path(sheet_path, t) for t in rels.values() if "drawing" in t.lower()]
    cols, rows, dw, dh = _x_sheet_metrics(z, sheet_path)
    out = []
    for dpath in drawings:
        try:
            dxml = z.read(dpath).decode("utf-8", "ignore")
        except KeyError:
            continue
        drels = _x_rels(z, dpath)
        if not drels:
            continue
        pics, rects = [], []
        max_c = max_r = 0
        for body in re.findall(r"<xdr:twoCellAnchor\b(.*?)</xdr:twoCellAnchor>", dxml, re.S):
            mf = re.search(r"<xdr:from><xdr:col>(\d+)</xdr:col><xdr:colOff>(-?\d+)</xdr:colOff>"
                           r"<xdr:row>(\d+)</xdr:row><xdr:rowOff>(-?\d+)</xdr:rowOff></xdr:from>", body)
            mt = re.search(r"<xdr:to><xdr:col>(\d+)</xdr:col><xdr:colOff>(-?\d+)</xdr:colOff>"
                           r"<xdr:row>(\d+)</xdr:row><xdr:rowOff>(-?\d+)</xdr:rowOff></xdr:to>", body)
            if not (mf and mt):
                continue
            fc, fo, fr, ro = (int(v) for v in mf.groups())
            tc, to, tr, rt = (int(v) for v in mt.groups())
            max_c = max(max_c, fc, tc)
            max_r = max(max_r, fr, tr)
            if "<xdr:pic" in body:
                rid = re.search(r'r:embed="([^"]+)"', body)
                if rid:
                    pics.append(((fc, fo, fr, ro, tc, to, tr, rt), drels.get(rid.group(1), "")))
            elif "<xdr:sp" in body and "FF0000" in body:
                off = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/><a:ext cx="(\d+)" cy="(\d+)"', body)
                if off:
                    ox, oy, cx, cy = (int(v) for v in off.groups())
                    rects.append((ox, oy, ox + cx, oy + cy))
        if not pics:
            continue
        xs, ys = [0], [0]
        for c in range(1, max_c + 2):
            xs.append(xs[-1] + int(cols.get(c, dw) * 7 + 5) * 9525)
        for r in range(1, max_r + 2):
            ys.append(ys[-1] + int(rows.get(r, dh) * 12700))
        for box, media in pics:
            if not media:
                continue
            fc, fo, fr, ro, tc, to, tr, rt = box
            try:
                blob = z.read(_x_path(dpath, media))
            except KeyError:
                continue
            px0, py0 = xs[fc] + fo, ys[fr] + ro
            px1, py1 = xs[tc] + to, ys[tr] + rt
            bw, bh = max(1, px1 - px0), max(1, py1 - py0)
            inside = []
            for (rx0, ry0, rx1, ry1) in rects:
                ix0, iy0 = max(rx0, px0), max(ry0, py0)
                ix1, iy1 = min(rx1, px1), min(ry1, py1)
                if ix1 <= ix0 or iy1 <= iy0:
                    continue
                area = max(1, (rx1 - rx0) * (ry1 - ry0))
                if (ix1 - ix0) * (iy1 - iy0) / float(area) < 0.5:
                    continue
                inside.append((ix0, iy0, ix1, iy1))
            try:
                im = Image.open(BytesIO(blob)).convert("RGB")
            except Exception:
                continue
            if inside:
                w, h = im.size
                dr = ImageDraw.Draw(im)
                lw = max(4, int(w * 0.008))
                for (rx0, ry0, rx1, ry1) in inside:
                    fx0 = max(0.0, min(1.0, (rx0 - px0) / float(bw))) * w
                    fy0 = max(0.0, min(1.0, (ry0 - py0) / float(bh))) * h
                    fx1 = max(0.0, min(1.0, (rx1 - px0) / float(bw))) * w
                    fy1 = max(0.0, min(1.0, (ry1 - py0) / float(bh))) * h
                    if fx1 - fx0 < 2 or fy1 - fy0 < 2:
                        continue
                    dr.rectangle([fx0, fy0, fx1, fy1], outline=(255, 0, 0), width=lw)
            buf = BytesIO()
            im.save(buf, "JPEG", quality=88)
            out.append((fr + 1, fc + 1, buf.getvalue()))
    return out


@st.cache_data(ttl=300, show_spinner=False)
def _read_help_photos(path, size, mtime, sheet):
    """{row: [(col, مسار)]} — صور شيت تعليمات قراءة البيانات بعد رسم المربعات الحمرا اللي عليه."""
    import zipfile

    out = {}
    try:
        with zipfile.ZipFile(path) as z:
            wbxml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
            rels = _x_rels(z, "xl/workbook.xml")
            target = None
            for m in re.finditer(r"<sheet\b[^>]*>", wbxml):
                el = m.group(0)
                nm = re.search(r'name="([^"]+)"', el)
                rid = re.search(r'r:id="([^"]+)"', el)
                if nm and rid and norm(nm.group(1)) == norm(sheet):
                    target = _x_path("xl/workbook.xml", rels.get(rid.group(1), ""))
                    break
            if not target:
                return out
            items = _x_read_help_items(z, target)
    except Exception:
        return out
    slug = re.sub(r"\W+", "_", "%s_%s_boxes" % (os.path.basename(path), sheet)).lower()
    by_row = {}
    for row, col, blob in items:
        by_row.setdefault(row, []).append((col, blob))
    for row in sorted(by_row):
        lst = sorted(by_row[row], key=lambda x: x[0])
        paths = _save_bytes([b for _c, b in lst], slug, row)
        if paths:
            out[row] = list(zip([c for c, _b in lst], paths))
    return out


@st.cache_data(ttl=300, show_spinner=False)
def _read_help_grid(path, size, mtime, sheet, max_row=25):
    """{row: {col: نص}} — عناوين الاعمدة في شيت تعليمات قراءة البيانات، عشان نعرف اسم الحقل تحت كل صورة."""
    out = {}
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return out
    try:
        ws = wb[sheet]
        for i, row in enumerate(ws.iter_rows(max_row=max_row, values_only=True), start=1):
            cells = {}
            for j, v in enumerate(row, start=1):
                t = txt(v)
                if t:
                    cells[j] = t
            if cells:
                out[i] = cells
    except Exception:
        return out
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return out


def _read_help_block_of(grid, row):
    """الصف اللي فيه عناوين الاعمدة اللي صور الصف ده بتخصها."""
    above = [r for r in grid if r <= row]
    return max(above) if above else None


def _read_help_block_title(grid, block):
    cells = grid.get(block) or {}
    if not cells:
        return ""
    first = cells[min(cells)]
    m = re.search(r"\(([^)]+)\)", first)
    if m and m.group(1).strip():
        return "مكن %s" % m.group(1).strip()
    if block == 1:
        return "الجدول الأساسي"
    return first


def _read_help_field(grid, block, col):
    if block is None:
        return ""
    return (grid.get(block) or {}).get(col, "")


@st.cache_data(ttl=300, show_spinner=False)
def _sheet_photos(path, size, mtime, sheet, slug=None):
    """يحفظ صور شيت في assets/ ويرجع {row: [مسارات]}."""
    import zipfile

    out = {}
    try:
        with zipfile.ZipFile(path) as z:
            wbxml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
            rels = _x_rels(z, "xl/workbook.xml")
            target = None
            for m in re.finditer(r"<sheet\b[^>]*>", wbxml):
                el = m.group(0)
                nm = re.search(r'name="([^"]+)"', el)
                rid = re.search(r'r:id="([^"]+)"', el)
                if nm and rid and norm(nm.group(1)) == norm(sheet):
                    target = _x_path("xl/workbook.xml", rels.get(rid.group(1), ""))
                    break
            if not target:
                return out
            slug = slug or re.sub(r"\W+", "_", "%s_%s" % (os.path.basename(path), sheet)).lower()
            for (row, _col, blob) in _x_images_pos(z, target):
                out.setdefault(row, []).append(blob)
    except Exception:
        return out
    saved = {}
    for row, blobs in out.items():
        paths = _save_bytes(blobs, slug, row)
        if paths:
            saved[row] = paths
    return saved


DOC_EXT = (".docx", ".pdf")


def doc_files():
    """ملفات Word/PDF جوه فولدر التطبيق وأي فولدر جواه."""
    out = []
    for root, dirs, files in os.walk(BASE):
        dirs[:] = sorted(d for d in dirs if not d.startswith(".") and d not in SKIP_DIRS)
        for n in sorted(files):
            if not n.lower().endswith(DOC_EXT) or n.startswith("~$"):
                continue
            p = os.path.join(root, n)
            try:
                stt = os.stat(p)
            except OSError:
                continue
            out.append({"name": n, "path": p, "size": stt.st_size, "mtime": int(stt.st_mtime),
                        "rel": os.path.relpath(p, BASE).replace(os.sep, "/")})
    return out


@st.cache_data(ttl=600, show_spinner=False)
def read_doc_text(path, size=0, mtime=0):
    """نص أي ملف Word أو PDF. بيرجع (نص, رسالة خطأ)."""
    low = str(path).lower()
    try:
        if low.endswith(".docx"):
            try:
                from docx import Document
            except Exception:
                return None, "مكتبة python-docx مش متسطّبة"
            d = Document(path)
            parts = [x.text.strip() for x in d.paragraphs if x.text and x.text.strip()]
            for t in d.tables:
                for row in t.rows:
                    cells = [(c.text or "").strip() for c in row.cells]
                    line = " | ".join([c for c in cells if c])
                    if line.strip(" |"):
                        parts.append(line)
            return "\n".join(parts), ""
        if low.endswith(".pdf"):
            try:
                from pypdf import PdfReader
            except Exception:
                return None, "مكتبة pypdf مش متسطّبة"
            r = PdfReader(path)
            pages = []
            for i, pg in enumerate(r.pages, 1):
                try:
                    t = pg.extract_text() or ""
                except Exception:
                    t = ""
                if t.strip():
                    pages.append("— صفحة %d —\n%s" % (i, t.strip()))
            return "\n\n".join(pages), ""
    except Exception as e:
        return None, type(e).__name__
    return None, "نوع الملف مش مدعوم"


DOC_IMG_DIR = "general_tables"
DOC_IMG_PREFIX = {"injection جداول": "injection_tables_p"}


def _doc_images(f):
    """صور صفحات ملف PDF (لما الملف يكون صور ممسوحة) من فولدر general_tables."""
    base = _nrm(os.path.splitext(disp_name(f["name"]))[0])
    prefix = ""
    for k, v in DOC_IMG_PREFIX.items():
        if _nrm(k) in base:
            prefix = v
            break
    if not prefix:
        return []
    # 1) ملف zip في الروت (injection_tables.zip) — بنفك الصور منه في الذاكرة
    zip_name = prefix[:-2] + ".zip" if prefix.endswith("_p") else prefix + ".zip"
    for d in (BASE, os.path.join(BASE, DOC_IMG_DIR)):
        zp = os.path.join(d, zip_name)
        if not os.path.isfile(zp):
            continue
        try:
            with zipfile.ZipFile(zp) as z:
                inside = sorted(n for n in z.namelist()
                                if n.lower().endswith(".png") and not n.startswith("__MACOSX"))
                if inside:
                    return [z.read(n) for n in inside]
        except Exception:
            pass
    # 2) صور مفردة: فولدر general_tables الأول، وبعده الروت
    for d in (os.path.join(BASE, DOC_IMG_DIR), BASE):
        if not os.path.isdir(d):
            continue
        try:
            names = sorted(n for n in os.listdir(d)
                           if n.lower().startswith(prefix) and n.lower().endswith(".png"))
        except OSError:
            continue
        if names:
            return [os.path.join(d, n) for n in names]
    return []


@st.cache_data(ttl=600, show_spinner=False)
def pdf_page_count(path, size=0, mtime=0):
    """عدد صفحات PDF — صفر لو الملف مش مقروء."""
    try:
        import pymupdf
    except Exception:
        return 0
    try:
        with pymupdf.open(path) as d:
            return int(d.page_count)
    except Exception:
        return 0


@st.cache_data(ttl=600, show_spinner=False)
def pdf_page_png(path, size=0, mtime=0, page=1, dpi=110):
    """صفحة PDF كصورة PNG — الملف بيظهر زي ما هو في الأصل، والعربي الممسوح بيبان صح."""
    try:
        import pymupdf
    except Exception:
        return None
    try:
        with pymupdf.open(path) as d:
            if page < 1 or page > d.page_count:
                return None
            pg = d.load_page(page - 1)
            pix = pg.get_pixmap(matrix=pymupdf.Matrix(dpi / 72.0, dpi / 72.0))
            return pix.tobytes("png")
    except Exception:
        return None


def pdf_pages_view(f):
    """عرض ملف PDF صفحة صفحة كصور — بدل ما النص الخام يطلع بايظ."""
    size, mtime = f.get("size", 0), f.get("mtime", 0)
    n = pdf_page_count(f["path"], size, mtime)
    if not n:
        st.markdown('<div class="warnbox">مش قادر أفتح صفحات الملف ده. لو الملف سليم عندك على الكمبيوتر '
                    'قول للمسؤول — يمكن محتاج مكتبة قراءة PDF.</div>', unsafe_allow_html=True)
        return
    k = code_key(f["name"])[:14]
    pk = "pdfpage_" + k
    try:
        cur = int(st.session_state.get(pk) or 1)
    except (TypeError, ValueError):
        cur = 1
    cur = max(1, min(n, cur))
    st.caption("الملف %d صفحة — بيتعرض كصور صفحات زي أصله." % n)
    c1, c2, c3 = st.columns([1, 2, 1])
    with c1:
        if st.button("◀ اللي قبل", key="pdfp_" + k, width="stretch", disabled=cur <= 1):
            st.session_state[pk] = cur - 1
            st.rerun()
    with c2:
        st.markdown('<div class="info" style="text-align:center">صفحة %d من %d</div>' % (cur, n),
                    unsafe_allow_html=True)
    with c3:
        if st.button("اللي بعد ▶", key="pdfn_" + k, width="stretch", disabled=cur >= n):
            st.session_state[pk] = cur + 1
            st.rerun()
    _jump = st.number_input("روح لصفحة", min_value=1, max_value=n, value=cur, step=1, key="pdfj_" + k)
    if int(_jump) != cur:
        st.session_state[pk] = int(_jump)
        st.rerun()
    png = pdf_page_png(f["path"], size, mtime, cur)
    if png:
        st.image(png, width="stretch")
    else:
        st.markdown('<div class="warnbox">الصفحة دي مش راضية تترسم. جرّب صفحة تانية، ولو كل الصفحات كده '
                    'الملف محتاج مراجعة.</div>', unsafe_allow_html=True)
    with st.expander("نص الصفحة (للنسخ والبحث)"):
        txt, err = read_doc_text(f["path"], size, mtime)
        if txt:
            _pg = [x for x in re.split(r"\n?\s*\u2014\s*صفحة\s*", txt)] if False else None
            st.markdown('<div class="info" style="max-height:320px;overflow:auto">%s</div>'
                        % esc(txt[:4000]).replace("\n", "<br>"), unsafe_allow_html=True)
            if len(txt) > 4000:
                st.caption("أول 4000 حرف بس.")
        else:
            st.caption(err or "مفيش نص مقروء — الملف صور ممسوحة.")


def render_doc_file(f):
    """ملف Word/PDF: الـPDF بيتعرض صفحات صور، والـWord بيتعرض نصه."""
    st.markdown('<div class="sec">%s</div>' % esc(disp_name(f["name"])), unsafe_allow_html=True)
    if str(f.get("path", "")).lower().endswith(".pdf"):
        pdf_pages_view(f)
        return
    txt, err = read_doc_text(f["path"], f.get("size", 0), f.get("mtime", 0))
    if txt is None:
        st.markdown('<div class="warnbox">مقدرتش أقرا الملف (%s).</div>' % esc(err or ""),
                    unsafe_allow_html=True)
        return
    imgs = _doc_images(f)
    if not txt.strip():
        if imgs:
            st.markdown('<div class="sec">صور الجداول (%d صفحة)</div>' % len(imgs),
                        unsafe_allow_html=True)
            for i, pp in enumerate(imgs, 1):
                st.caption("صفحة %d" % i)
                st.image(pp, width="stretch")
            return
        st.markdown('<div class="info">الملف مفيهوش نص مقروء — ممكن يكون صور بس.</div>',
                    unsafe_allow_html=True)
        return
    st.caption("%d حرف — النص زي ما هو في الملف، من غير أي تعديل." % len(txt))
    _blocks = [b for b in re.split(r"\n\s*\n", txt) if b.strip()]
    for _b in _blocks[:400]:
        st.markdown('<div class="info">%s</div>' % esc(_b).replace("\n", "<br>"),
                    unsafe_allow_html=True)


def repo_files():
    """كل ملفات الاكسل: جنب app.py أو جوه فولدرات جواه، بأي عمق."""
    return walk_xlsx()


@st.cache_data(ttl=300, show_spinner=False)
def _file_meta(path, size, mtime):
    """شيتات الملف وعدد صفوف كل شيت، من غير تحميل القيم كلها."""
    out = []
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as e:
        return [{"name": "تعذر فتح الملف: %s" % type(e).__name__, "rows": 0, "cols": 0}]
    try:
        for name in wb.sheetnames:
            ws = wb[name]
            out.append({"name": name, "rows": max(0, (ws.max_row or 1) - 1), "cols": ws.max_column or 0})
    finally:
        try:
            wb.close()
        except Exception:
            pass
    return out


@st.cache_data(ttl=300, show_spinner=False)
def _sheet_table(path, size, mtime, sheet, limit=400):
    """شيت واحد كجدول: صف العناوين + الصفوف كنص، لحد limit صف."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet]
        raw = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            raw.append([txt(v) for v in row])
            if i >= limit:
                break
    finally:
        try:
            wb.close()
        except Exception:
            pass
    hdr = -1
    for i, r in enumerate(raw[:12]):
        vals = [v for v in r if v]
        if len(vals) < 2:
            continue
        # صف زي Column1 / Column2 / Column3 مش عنوان — بنعديه وناخد اللي بعده
        if all(re.match(r"^column\s*\d+$", str(v).strip(), re.I) for v in vals):
            continue
        hdr = i
        break
    if hdr < 0:
        return {"headers": [], "rows": [], "truncated": False, "total": len(raw)}
    headers = raw[hdr]
    body = [r for r in raw[hdr + 1:] if any(v for v in r)]
    width = max([len(headers)] + [len(r) for r in body]) if body else len(headers)
    headers = headers + [""] * (width - len(headers))
    body = [r + [""] * (width - len(r)) for r in body]
    return {"headers": headers, "rows": body, "truncated": len(raw) >= limit, "total": len(body)}


def _client_col(headers):
    for i, h in enumerate(headers):
        n = norm(h)
        if "عميل" in n or n in ("client", "customer"):
            return i
    return None


def _list_table(headers, rows, show_cols=None, link_col=None, link_kind=None):
    """جدول بسيط: العناوين فوق والصفوف زي ما هي.

    لو link_col محدد، الخانة دي بتبقى لينك يفتح صفحة السجل (زي رقم الماكينة).
    """
    cols = show_cols if show_cols is not None else list(range(len(headers)))
    out = ['<div class="tblwrap"><table class="list" dir="rtl"><tr>']
    for c in cols:
        out.append("<th>%s</th>" % (esc(headers[c]) if headers[c] else "—"))
    out.append("</tr>")
    for r in rows:
        out.append("<tr>")
        for c in cols:
            v = r[c] if c < len(r) else ""
            if link_col is not None and c == link_col and v:
                href = "?r=%s:%s" % (urllib.parse.quote(str(link_kind or "machine")),
                                     urllib.parse.quote(str(v)))
                out.append('<td><a class="mlink" href="%s">%s</a></td>' % (href, esc(v)))
            else:
                out.append("<td>%s</td>" % (esc(v) if v else ""))
        out.append("</tr>")
    out.append("</table></div>")
    return "".join(out)


def _col_index(headers, kw):
    """رقم العمود اللي عنوانه فيه الكلمة المطلوبة."""
    for i, h in enumerate(headers or []):
        if kw and norm(kw) in norm(h):
            return i
    return None


def _machine_family(v):
    """(مفتاح، اسم معروض) لنوع الماكينة: بنشيل الموديل والأرقام ونسيب اسم الصانع/العائلة."""
    s = txt(v)
    if not s:
        return ("", "غير مسجل")
    words = []
    for w in s.split():
        if re.fullmatch(r"[\d.,/\\-]+", w):
            break
        words.append(w)
    if not words:
        words = s.split()[:1]
    name = " ".join(words).strip()
    return (norm(name), name or "غير مسجل")


def _file_sheet_view(f, sheet, subheader=False, group=True, title=None, gallery=False, row_photos=False,
                     all_cols=False, key_prefix="", link_col=None, link_kind=None, type_kw=None,
                     photos=False, drop_empty=False):
    tbl = _sheet_table(f["path"], f["size"], f["mtime"], sheet)
    if drop_empty and tbl["headers"]:
        _keep = [i for i in range(len(tbl["headers"]))
                 if (tbl["headers"][i] or "").strip() not in ("", "—")
                 or any((r[i] if i < len(r) else "") for r in tbl["rows"])]
        if _keep:
            tbl = dict(tbl, headers=[tbl["headers"][i] for i in _keep],
                       rows=[[(r[i] if i < len(r) else "") for i in _keep] for r in tbl["rows"]])
    if subheader and tbl["rows"]:
        # عنوانين: رئيسي وتحته فرعي (زي Drying / Cycle Time)
        first = tbl["rows"][0]
        if sum(1 for v in first if v) <= max(2, len([h for h in tbl["headers"] if h]) // 2):
            heads = []
            for i, h in enumerate(tbl["headers"]):
                sub = first[i] if i < len(first) else ""
                heads.append(("%s / %s" % (h, sub)) if (h and sub) else (h or sub))
            tbl = dict(tbl, headers=heads, rows=tbl["rows"][1:])
    if not tbl["headers"]:
        st.markdown('<div class="info">الشيت فاضي أو مش مقروء — الصور اللي فيه تحت لو موجودة.</div>',
                    unsafe_allow_html=True)
        if photos:
            sheet_images_block(f, sheet, key_prefix)
        return
    ci = _client_col(tbl["headers"]) if group else None
    ncols = len([h for h in tbl["headers"] if h])
    if ncols > 4:
        colkey = key_prefix + "f_cols_" + (re.sub(r"\W+", "_", norm(sheet)) or "sheet")[:24]
        narrow = st.pills("الأعمدة", ["كل الأعمدة", "أول 4 أعمدة"],
                          default=("كل الأعمدة" if all_cols else "أول 4 أعمدة"), key=colkey)
        if (narrow or ("كل الأعمدة" if all_cols else "أول 4 أعمدة")) == "أول 4 أعمدة":
            tbl = dict(tbl, headers=tbl["headers"][:4], rows=[r[:4] for r in tbl["rows"]])
            ci = _client_col(tbl["headers"])
    mode = "كل الصفوف"
    if ci is not None:
        mode = st.pills("طريقة العرض", ["قوايم بالعميل", "كل الصفوف"], default="قوايم بالعميل",
                        key=key_prefix + "f_mode") or "قوايم بالعميل"
    q = st.text_input("تصفية داخل الشيت", key=key_prefix + "f_q", placeholder="اكتب أي حاجة عشان تصفّي الصفوف",
                      label_visibility="collapsed")
    rows = tbl["rows"]
    if q.strip():
        qn = norm(q)
        rows = [r for r in rows if qn in norm(" ".join(r))]
    st.caption("%d صف" % len(rows))
    if not rows:
        st.markdown('<div class="info">مفيش صف مطابق.</div>', unsafe_allow_html=True)
        if photos:
            sheet_images_block(f, sheet, key_prefix)
        return
    tcol = _col_index(tbl["headers"], type_kw) if type_kw else None
    if tcol is not None and rows:
        fams = {}
        for r in rows:
            key, name = _machine_family(r[tcol] if tcol < len(r) else "")
            fams.setdefault(key, {"names": {}, "rows": []})
            fams[key]["rows"].append(r)
            fams[key]["names"][name] = fams[key]["names"].get(name, 0) + 1
        order = sorted(fams, key=lambda k: (-len(fams[k]["rows"]), k))
        st.markdown('<div class="sec">العدد حسب النوع</div>', unsafe_allow_html=True)
        st.markdown("".join(
            '<span class="chip">%s: %d</span>' % (esc(max(fams[k]["names"], key=fams[k]["names"].get)),
                                                 len(fams[k]["rows"])) for k in order),
            unsafe_allow_html=True)
        st.caption("إجمالي %d في %d نوع. افتح النوع تشوف قايمته، والجدول الكامل تحت." % (len(rows), len(fams)))
        for k in order:
            label = max(fams[k]["names"], key=fams[k]["names"].get)
            with st.expander("%s — %d" % (label, len(fams[k]["rows"]))):
                st.markdown(_list_table(tbl["headers"], fams[k]["rows"], link_col=link_col,
                                        link_kind=link_kind), unsafe_allow_html=True)
    if ci is not None and mode == "قوايم بالعميل":
        groups = {}
        for r in rows:
            key = (r[ci] or "").strip() or "بدون عميل"
            groups.setdefault(key, []).append(r)
        for client in sorted(groups, key=lambda x: (x == "بدون عميل", x)):
            grp = groups[client]
            with st.expander("%s — %d" % (client, len(grp)), expanded=len(groups) == 1):
                st.markdown(_list_table(tbl["headers"], grp, link_col=link_col, link_kind=link_kind),
                            unsafe_allow_html=True)
    else:
        st.markdown(_list_table(tbl["headers"], rows[:200], link_col=link_col, link_kind=link_kind),
                    unsafe_allow_html=True)
        if len(rows) > 200:
            st.caption("معروض أول 200 صف من %d — استخدم التصفية فوق." % len(rows))
    if tbl["truncated"]:
        st.caption("الملف أكبر من 400 صف في الشيت ده — معروض أول 400.")
    if row_photos:
        photos = _sheet_photos(f["path"], f["size"], f["mtime"], sheet)
        if photos:
            total_ph = sum(len(v) for v in photos.values())
            st.markdown('<div class="sec">صور الشيت (%d صورة)</div>' % total_ph, unsafe_allow_html=True)
            st.caption("الصور تحت الجدول، كل صف بصوره — العنوان هو أول خانة في الصف.")
            for row in sorted(photos)[:40]:
                first = ""
                try:
                    if 0 < row - 1 <= len(tbl["rows"]):
                        _rowcells = tbl["rows"][row - 1] or []
                        first = (txt(_rowcells[0]) if _rowcells else "").strip()
                except Exception:
                    first = ""
                st.markdown('<div class="sub">\u2066%s\u2069</div>' % esc(first or ("صف %d" % row)),
                            unsafe_allow_html=True)
                for p in photos[row]:
                    pp = os.path.join(ASSETS, p)
                    if os.path.exists(pp):
                        st.image(pp, width="stretch")
            if len(photos) > 40:
                st.caption("فيه %d صف بصور — معروض أول 40." % len(photos))
    if gallery:
        meta = _file_meta(f["path"], f["size"], f["mtime"])
        for m2 in meta:
            if norm(m2["name"]) == norm(sheet):
                continue
            photos = _sheet_photos(f["path"], f["size"], f["mtime"], m2["name"])
            total = sum(len(v) for v in photos.values())
            if not total:
                continue
            with st.expander("%s — %d صورة" % (m2["name"], total)):
                for row in sorted(photos):
                    for p in photos[row]:
                        pp = os.path.join(ASSETS, p)
                        if os.path.exists(pp):
                            st.image(pp, width="stretch")
    if photos:
        sheet_images_block(f, sheet, key_prefix)


def view_files(data, links):
    st.markdown('<div class="sec">الملفات</div>', unsafe_allow_html=True)
    _hid = hidden_rows()
    files = [f for f in repo_files() if not _is_hidden(_hid, "file", f["name"])]
    if not files:
        st.markdown('<div class="info">مفيش ملفات اكسل جنب التطبيق لسه. ارفع الملف في الريبو وهتلاقيه هنا.</div>',
                    unsafe_allow_html=True)
        return
    open_file = st.session_state.get("f_open")
    if open_file and not any(x["name"] == open_file for x in files):
        st.session_state.pop("f_open", None)
        open_file = None
    if not open_file:
        st.caption("كل ملف في الريبو بيظهر باسمه. دوس على الملف يفتح شيتاته، ودوس على الشيت تشوف الصفوف. "
                   "مفيش دمج بين الملفات.")
        for i, f in enumerate(files):
            # الاسم والأرقام كل واحد في isolate عشان الأسماء العربية ما تتقلبش
            _folder = os.path.dirname(f.get("rel", ""))
            _card = file_label(f["name"]) + ((" · " + _folder) if _folder else "")
            _ic = media_count(f["path"], f["size"], f["mtime"])
            _fc1, _fc2 = st.columns([5, 1])
            with _fc1:
                st.button("\u2067%s\u2069 · \u2066%.0f KB\u2069%s" % (
                              _card, f["size"] / 1024.0, (" · \u2066%d صورة\u2069" % _ic) if _ic else ""),
                          key="f_open_%d" % i,
                          width="stretch",
                          on_click=lambda n=f["name"]: st.session_state.update({"f_open": n, "f_sheet": None}))
            with _fc2:
                act_menu("file", f["name"], {"file": f["name"]}, "الملف %s" % file_label(f["name"]), "fl_%d" % i)
            act_panel("file", f["name"], {"file": f["name"]}, "fl_%d" % i)
        return
    f = next(x for x in files if x["name"] == open_file)
    st.button("→ رجوع للملفات", key="f_back", width="stretch",
              on_click=lambda: st.session_state.update({"f_open": None, "f_sheet": None}))
    st.markdown('<div class="rec-title">%s</div>' % esc(file_label(f["name"])), unsafe_allow_html=True)
    # الحجم والاسم كل واحد في بلوك لوحده، والحجم متقفل LTR عشان الرقم ما يتقلبش في العربي
    st.markdown('<div style="color:var(--t3);font-size:.82rem;direction:rtl;text-align:right">'
                '<span dir="ltr" style="unicode-bidi:isolate;white-space:nowrap">%.0f KB</span>'
                ' &nbsp;·&nbsp; <span dir="auto" style="unicode-bidi:isolate">%s</span></div>'
                % (f["size"] / 1024.0, esc(file_label(f["name"]))), unsafe_allow_html=True)
    meta = _file_meta(f["path"], f["size"], f["mtime"])
    sheet = st.session_state.get("f_sheet")
    if not sheet or not any(m["name"] == sheet for m in meta):
        for i, m in enumerate(meta):
            _sk = f["name"] + "|" + m["name"]
            if _is_hidden(_hid, "sheet", _sk):
                continue
            # الرقم وكلمة صف متقفلين في isolate عشان ما يتفرقوش حوالين الاسم اللاتيني
            _sc = sheet_image_count(f["path"], f["size"], f["mtime"], m["name"])
            _sc1, _sc2 = st.columns([5, 1])
            with _sc1:
                st.button("\u2067%s\u2069 — \u2067%d صف\u2069%s" % (
                              m["name"], m["rows"], (" · \u2066%d صورة\u2069" % _sc) if _sc else ""),
                          key="f_sheet_%d" % i, width="stretch",
                          on_click=lambda n=m["name"]: st.session_state.update({"f_sheet": n}))
            with _sc2:
                act_menu("sheet", _sk, {"sheet": _sk}, "الشيت %s" % m["name"], "sh_%d" % i)
            act_panel("sheet", _sk, {"sheet": _sk}, "sh_%d" % i)
        return
    st.button("→ رجوع لشيتات الملف", key="f_sheet_back", width="stretch",
              on_click=lambda: st.session_state.update({"f_sheet": None}))
    st.markdown('<div class="sec">%s</div>' % esc(sheet), unsafe_allow_html=True)
    _file_sheet_view(f, sheet, photos=True)


# ------------------------------------------------------------------ القوائم
# الشكل اللي طلبه محمد: قوايم جواها قوايم، مش أسماء ملفات.
MENU = [
    {"label": "الماكينات", "children": [
        {"label": "البيانات", "children": [
            {"label": "قائمة ماكينات الحقن", "kind": "machines", "type": "injection"},
            {"label": "تعليمات قراءة البيانات", "kind": "read_help"},
            {"label": "قائمة الماكينات الخارجية", "kind": "machines", "type": "external"},
            {"label": "بيانات الخامة والكسارة", "kind": "machines", "type": "equipment"},
            {"label": "البيانات الفنية والصور", "kind": "tech_data"},
        ]},
        {"label": "تعليمات", "children": [
            {"label": "تعليمات التشغيل", "kind": "op_sops"},
            {"label": "تعليمات الصيانة", "kind": "maint_sops"},
            {"label": "قوائم الفحص", "kind": "checklists"},
            {"label": "الكتالوج", "kind": "catalog"},
        ]},
    ]},
    {"label": "الاسطمبات", "kind": "molds_menu"},
    {"label": "الأعطال", "kind": "faults_page"},
    {"label": "طباعة QR", "kind": "qr_page"},
    {"label": "الخامات", "children": [
        {"label": "الخامات متصنفة بالعميل", "kind": "materials_client"},
        {"label": "الخلطات", "kind": "mixes"},
        {"label": "شيت الخامات الأصلي (Data Of Resine)", "kind": "sheet", "file": "Data Of Resine",
         "sheet": "Resin", "subheader": True, "gallery": True},
    ]},
    {"label": "الأجزاء", "children": [
        {"label": "BOM التشغيل", "kind": "parts_client"},
    ]},
    {"label": "كل الملفات", "kind": "files"},
    {"label": "الإعدادات المحذوفة", "kind": "deleted"},
]


MACHINE_TYPE_KW = {
    "injection": ["حقن", "injection"],
    "external": ["خارجي", "خارجية", "external"],
    "equipment": ["معدات", "قسم الخامة", "equipment"],
}


def _find_sheet_by_kw(keywords):
    """يدوّر على شيت اسمه فيه أي كلمة من الكلمات، في أي ملف جوه فولدر التطبيق.

    شيتات الـSOP بتتستثنى، عشان شيت زي "Sop الخامه" مش قايمة معدات.
    """
    for f in repo_files():
        try:
            meta = _file_meta(f["path"], f["size"], f["mtime"])
        except Exception:
            continue
        for m in meta:
            n = norm(m["name"])
            if "sop" in n:
                continue
            if any(norm(k) in n for k in keywords):
                return f, m["name"]
    return None, None


def _machines_sheet_for(kind):
    """شيت الماكينات للنوع المطلوب. الملفات المخصّصة بتغلب أي شيت باسم قريب جوه ملف عام."""
    if kind == "equipment":
        for cand in repo_files():
            _lbl = norm(file_label(cand["name"]))
            if "بيانات ماكينات" in _lbl and ("كسار" in _lbl or "خامه" in _lbl):
                meta = _file_meta(cand["path"], cand["size"], cand["mtime"])
                for m in meta:
                    _mn = norm(m["name"])
                    if "shredder" in _mn or "crusher" in _mn or "mixer" in _mn or "كسار" in _mn:
                        return cand, m["name"]
                if meta:
                    return cand, meta[0]["name"]
    f, sheet = _find_sheet_by_kw(MACHINE_TYPE_KW.get(kind, []))
    if f:
        return f, sheet
    if kind == "injection":
        for cand in repo_files():
            if norm(file_label(cand["name"])) == norm("data of machine"):
                meta = _file_meta(cand["path"], cand["size"], cand["mtime"])
                for m in meta:
                    if norm(m["name"]) in (norm("المكن"), norm("machines"), norm("data of machine")):
                        return cand, m["name"]
                if meta:
                    return cand, meta[0]["name"]
    return None, None


def _machine_sort_key(m):
    """ترتيب المكن بالرقم اللي بعد IN مش كنص (IN 2 قبل IN 10). أي حاجة مش رقم تروح الآخر."""
    raw = txt(m.get("machine_no", ""))
    nums = re.findall(r"\d+", raw)
    try:
        return (0, int(nums[-1]), raw) if nums else (1, 10 ** 9, raw)
    except Exception:
        return (1, 10 ** 9, raw)


def _machines_grouped_list(data, links):
    """قايمة مكن الحقن: حصر بالعدد لكل نوع فوق، وتحته نفس قايمة المكن العادية."""
    rows = data.get("machines") or []
    if not rows:
        st.markdown('<div class="info">مفيش مكن مسجل لسه.</div>', unsafe_allow_html=True)
        return
    fams = {}
    for m in rows:
        key, name = _machine_family(m.get("model", ""))
        if key not in fams:
            fams[key] = {"name": name, "rows": []}
        fams[key]["rows"].append(m)
    order = sorted(fams, key=lambda k: (-len(fams[k]["rows"]), k))
    st.markdown('<div class="sec">العدد حسب النوع</div>', unsafe_allow_html=True)
    opts = ["الكل (%d)" % len(rows)] + ["%s (%d)" % (fams[k]["name"], len(fams[k]["rows"])) for k in order]
    pick = st.pills("النوع", opts, default=opts[0], key="mach_type_pick", label_visibility="collapsed") or opts[0]
    st.caption("%d نوع — دوس على النوع تشوف مكنه، ودوس على رقم الماكينة تفتح كل حاجة عنها." % len(order))
    q = st.text_input("تصفية", key="mach_list_q", placeholder="اكتب رقم ماكينة أو موديل أو مكان",
                      label_visibility="collapsed")
    if pick == opts[0]:
        shown = rows
    else:
        idx = opts.index(pick) - 1
        shown = fams[order[idx]]["rows"] if 0 <= idx < len(order) else rows
    shown = filter_rows(shown, ["machine_no", "model", "place", "status", "serial"], q)
    shown = sorted(shown, key=_machine_sort_key)
    st.caption("%d ماكينة" % len(shown))
    for i, m in enumerate(shown):
        label = "%s — %s · %s طن" % (m.get("machine_no", ""), m.get("model", "غير مسجل"),
                                     m.get("clamp_ton", "?"))
        _ch = [(m.get("status", "") or "غير مسجل", "status")]
        if m.get("place"):
            _ch.append((m.get("place", ""), ""))
        _ch.append((txt(m.get("approve_status", "")) or "غير معتمد", "status"))
        row_act(label, "machine", m.get("machine_no", ""), "ml_%s_%d" % (str(m.get("_row")), i), m, chips=_ch)
    _machines_export()


def _menu_machines(data, links, node):
    kind = node.get("type", "injection")
    f, sheet = _machines_sheet_for(kind)
    if f is None:
        st.markdown('<div class="info">الشيت بتاع <b>%s</b> مش موجود لسه — أول ما ترفعه هتلاقي القايمة هنا '
                    'لوحدها.</div>' % esc(node["label"]), unsafe_allow_html=True)
        if kind == "equipment":
            _menu_equipment(data, links)
        return
    if kind == "injection" and data.get("machines"):
        _machines_grouped_list(data, links)
        with st.expander("جدول الشيت كامل"):
            _file_sheet_view(f, sheet, group=False, row_photos=False, all_cols=True, key_prefix="mc_",
                             link_col=0, link_kind="machine")
    else:
        _file_sheet_view(f, sheet, group=False, row_photos=True, all_cols=True, key_prefix="mc_",
                         link_col=None, link_kind="machine", type_kw="الماكين")
    if kind == "equipment":
        _menu_equipment(data, links)


# عدد الصور المطلوب في الشيت عشان الاسطمبة تبقى جاهزة — نفس أرقام بوابة الحفظ
READY_ACC_PHOTOS = 4
READY_SOP_PHOTOS = 6


def _mold_ready(data, code):
    """الاسطمبة جاهزة لو: مسجلة في شيت الاسطمبات، وليها setting sheet معتمد،
    والشيت فيه عدد الصور المطلوب، وخامته مسجلة في جدول الخامات."""
    ck = code_key(code)
    if not any(code_key(m.get("mold_code", "")) == ck for m in data.get("molds") or []):
        return False
    alias = {}
    for m in data.get("molds") or []:
        for a in m.get("aliases") or []:
            alias[code_key(a)] = code_key(m.get("mold_code", ""))
    resins = {code_key(r.get("resin_code", "")) for r in data.get("resins") or []}
    for st in data.get("setups") or []:
        mid = code_key(str(st.get("mold_id", "")))
        if not mid or not (mid == ck or alias.get(mid) == ck):
            continue
        if st.get("status_norm") != STATUS_OK:
            continue
        imgs = st.get("images") or []
        acc = sum(1 for x in imgs if str(x.get("slot", "")).startswith("acc_"))
        sop = sum(1 for x in imgs if str(x.get("slot", "")).startswith("run_"))
        if acc < READY_ACC_PHOTOS or sop < READY_SOP_PHOTOS:
            continue
        if code_key(str(st.get("material_id", ""))) not in resins:
            continue
        return True
    return False


def _mold_entry_fields(m):
    """(ماكينة, منتج, خامة) من سجل اسطمبة اتسجل من الموبايل."""
    pairs = {}
    for k, v in (m.get("_pairs") or []):
        pairs[norm(k)] = v
    mach = pairs.get(norm("الماكينة")) or m.get("machine") or ""
    prod = pairs.get(norm("كود المنتج")) or m.get("product") or ""
    mat = pairs.get(norm("الخامة")) or m.get("material") or ""
    return str(mach).strip(), str(prod).strip(), str(mat).strip()


def _menu_molds(data, links):
    """قايمة الاسطمبات: العميل الأول، وتحت كل اسطمبة المكن اللي بتشتغل عليها.

    الوحدة هي (كود الاسطمبة + رقم الماكينة): كل ماكينة ليها setting sheet ومواصفات وخامة لوحدها.
    """
    rows = data.get("molds") or []
    if not rows:
        st.markdown('<div class="info">مفيش اسطمبات مسجلة لسه.</div>', unsafe_allow_html=True)
        return
    clients = {}
    for m in rows:
        c = (m.get("client") or "").strip() or "بدون عميل"
        clients.setdefault(c, []).append(m)
    order = sorted(clients, key=lambda k: (-len(clients[k]), k))
    st.markdown('<div class="sec">العدد حسب العميل</div>', unsafe_allow_html=True)
    opts = ["الكل (%d)" % len(rows)] + ["%s (%d)" % (c, len(clients[c])) for c in order]
    pick = st.pills("العميل", opts, default=opts[0], key="mold_client_pick", label_visibility="collapsed") or opts[0]
    st.caption("%d عميل — دوس على العميل تشوف اسطمباته، ودوس على كود الاسطمبة تفتح كل حاجة عنها." % len(order))
    q = st.text_input("تصفية", key="mold_list_q", placeholder="اكتب كود اسطمبة أو عميل",
                      label_visibility="collapsed")
    if pick == opts[0]:
        shown = rows
    else:
        idx = opts.index(pick) - 1
        shown = clients[order[idx]] if 0 <= idx < len(order) else rows
    shown = filter_rows(shown, ["mold_code", "client"], q)

    groups, gorder = {}, []
    for m in shown:
        k = code_key(m.get("mold_code", ""))
        if k not in groups:
            groups[k] = []
            gorder.append(k)
        groups[k].append(m)
    st.caption("%d اسطمبة · %d سطر مسجل" % (len(gorder), len(shown)))

    setups = data.get("setups") or []
    for k in gorder:
        recs = groups[k]
        base = next((r for r in recs if r.get("source") != "تسجيل من الموبايل"), recs[0])
        code = base.get("mold_code", "")
        client = base.get("client", "")
        parts = len(links["parts_by_mold"].get(k, []))
        ok = _mold_ready(data, code)
        mark = ('<span style="color:var(--ok);font-weight:700">فيه إعداد</span>' if ok
                else '<span style="color:var(--bad);font-weight:700">من غير إعداد</span>')
        _prods = []
        for _p in links["parts_by_mold"].get(k, []):
            _pc = txt(_p.get("part_code", "")).strip()
            if _pc and norm(_pc) not in [norm(x) for x in _prods]:
                _prods.append(_pc)
        for _s in setups:
            if norm(_s.get("mold_id", "")) == norm(code):
                _pc = txt(_s.get("product_id", "")).strip()
                if _pc and norm(_pc) not in [norm(x) for x in _prods]:
                    _prods.append(_pc)
        _prod = "غير مسجل"
        if _prods:
            _prod = _prods[0] + ((" (+%d)" % (len(_prods) - 1)) if len(_prods) > 1 else "")
        st.markdown('<div class="sec">%s · %s · %s</div>'
                    % (mark, esc(code), esc(_prod)), unsafe_allow_html=True)
        entries = [r for r in recs if r.get("source") == "تسجيل من الموبايل"]
        by_machine, morder = {}, []
        for r in entries:
            mach, prod, mat = _mold_entry_fields(r)
            key = norm(mach) or "؟"
            if key not in by_machine:
                by_machine[key] = []
                morder.append(key)
            by_machine[key].append((mach, prod, mat))
        prods = {}
        for key in morder:
            lst = by_machine[key]
            mach, prod, mat = lst[-1]
            if prod:
                prods[norm(prod)] = prod
            n = len(lst)
            has_setup = any(norm(x.get("mold_id", "")) == norm(code) and norm(x.get("machine_id", "")) == norm(mach)
                            for x in setups)
            sheet = ":green[**setting sheet مسجل**]" if has_setup else ":orange[**setting sheet لسه**]"
            bits = [sheet, "ماكينة %s" % (mach or "غير مسجل")]
            if prod:
                bits.append("منتج %s" % prod)
            if mat:
                bits.append("خامة %s" % mat)
            if n > 1:
                bits.append("%d سجل لنفس الماكينة — المعروض الأحدث" % n)
            nav_button("·".join(bits), "moldspecs",
                       "%s|%s|%s|%s" % (code, mach, prod, client),
                       "mlo_%s_%s" % (k, key))
        if len(prods) > 1:
            st.caption(" نفس الاسطمبة مسجلة بمنتجات مختلفة (%s) — الخامة هي اللي لازم تفرّقهم."
                       % "، ".join(prods[x] for x in sorted(prods)))
        row_act(" صفحة الاسطمبة %s" % code, "mold", code, "moldpg_" + k,
                {"mold_code": code, "client": client})

    with st.expander("جدول الشيت كامل"):
        for sh in ("Beko", "Lg"):
            f = _find_file("Data Of Mold")
            if f is None:
                break
            meta = _file_meta(f["path"], f["size"], f["mtime"])
            if not any(norm(m2["name"]) == norm(sh) for m2 in meta):
                continue
            st.markdown('<div class="sec">%s</div>' % esc(sh), unsafe_allow_html=True)
            _file_sheet_view(f, sh, group=False, key_prefix="mo_%s_" % sh)

EQUIPMENT_FILES = ["بيانات ماكينات قسم الخامة والكسارة", "CRUSHER"]


def _menu_equipment(data, links):
    """بيانات الخامة والكسارة: قوايم الكسارات والـshredders والـmixers من ملف البيانات."""
    f = None
    for _lbl in EQUIPMENT_FILES:
        f = _find_file(_lbl)
        if f is not None:
            break
    if f is None:
        st.markdown('<div class="info">ملف «بيانات ماكينات قسم الخامة والكسارة» مش موجود في الريبو لسه.</div>',
                    unsafe_allow_html=True)
        return
    st.markdown('<div class="sec">الكسارات والمعدات</div>', unsafe_allow_html=True)
    meta = _file_meta(f["path"], f["size"], f["mtime"])
    for i, m in enumerate(meta):
        n_rows = m["rows"]
        try:
            n_rows = len(_sheet_table(f["path"], f["size"], f["mtime"], m["name"])["rows"])
        except Exception:
            pass
        st.button("%s — %d قطعة" % (m["name"], n_rows), key="eq_%d" % i, width="stretch",
                  on_click=lambda n=m["name"]: st.session_state.update({"f_sheet": n}))
    cur = st.session_state.get("f_sheet")
    if cur and any(m["name"] == cur for m in meta):
        _file_sheet_view(f, cur, group=False, row_photos=True, key_prefix="eq_")


MAINT_COLS = (1, 7, 13, 19, 25)


def _codes_in(text):
    """أرقام المكن اللي في نص، زي "(IN 10,11,12)" -> IN 10 / IN 11 / IN 12."""
    out = []
    for m in re.finditer(r"IN\s*[\d\s,/]+", str(text or ""), re.I):
        for num in re.findall(r"\d+", m.group(0)):
            code = "IN %s" % num
            if code not in out:
                out.append(code)
    return out


def _first_sheet_path(z):
    wbxml = z.read("xl/workbook.xml").decode("utf-8", "ignore")
    rels = _x_rels(z, "xl/workbook.xml")
    for m in re.finditer(r"<sheet\b[^>]*>", wbxml):
        rid = re.search(r'r:id="([^"]+)"', m.group(0))
        if rid:
            return _x_path("xl/workbook.xml", rels.get(rid.group(1), ""))
    return None


@st.cache_data(ttl=600, show_spinner=False)
def _maintenance_blocks(path, size, mtime):
    """تعليمات صيانة الماكينات: بلوك لكل نوع ماكينة — عنوانه، أرقام مكنه، وخطواته."""
    out = []
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception:
        return out
    grid, maxr = {}, 0
    try:
        ws = wb[wb.sheetnames[0]]
        maxr = ws.max_row or 0
        for row in ws.iter_rows(min_row=1, max_row=min(maxr, 400)):
            for cell in row:
                if cell.value not in (None, ""):
                    grid[(cell.row, cell.column)] = txt(cell.value)
    finally:
        try:
            wb.close()
        except Exception:
            pass
    for c0 in MAINT_COLS:
        title = grid.get((3, c0 + 1)) or grid.get((3, c0)) or ""
        if not title:
            continue
        groups = [grid.get((4, c0 + 1), ""), grid.get((4, c0 + 2), "")]
        steps = []
        for r in range(6, maxr + 1):
            text = grid.get((r, c0 + 2), "")
            if not text or norm(text).startswith(norm("خطوات")):
                continue
            steps.append({"row": r, "text": text, "label": grid.get((r, c0), "")})
        if not steps:
            continue
        out.append({"key": "m%d" % c0, "title": title, "col": c0, "photo_col": c0 + 1,
                    "machines": [g for g in groups if g], "steps": steps, "max_row": maxr})
    return out


@st.cache_data(ttl=600, show_spinner=False)
def _maint_photos(path, size, mtime, col, first_row, last_row):
    """صور عمود الصور في البلوك، محفوظة في assets، مفتاحها رقم الصف."""
    import zipfile

    saved = {}
    try:
        with zipfile.ZipFile(path) as z:
            target = _first_sheet_path(z)
            if not target:
                return saved
            buckets = {}
            for (r, c, blob) in _x_images_pos(z, target):
                if c == col and first_row <= r <= last_row:
                    buckets.setdefault(r, []).append(blob)
    except Exception:
        return saved
    slug = "maint_%d" % col
    for r, blobs in buckets.items():
        got = _save_bytes(blobs, slug, r)
        if got:
            saved[r] = got
    return saved


def _maint_block_view(f, blk):
    st.markdown('<div class="sec">%s</div>' % esc(blk["title"]), unsafe_allow_html=True)
    if blk["machines"]:
        st.caption("الماكينات: " + " · ".join(blk["machines"]))
    rows = [s["row"] for s in blk["steps"]]
    photos = _maint_photos(f["path"], f["size"], f["mtime"], blk.get("photo_col", blk["col"]),
                           min(rows), blk["max_row"])
    for i, stp in enumerate(blk["steps"], 1):
        step_txt = re.sub(r"^\s*\d+\s*[-.)]\s*", "", stp["text"])
        st.markdown('<div class="sub">%d. %s</div>' % (i, esc(step_txt)), unsafe_allow_html=True)
        # صور الخطوة = الصور اللي صفها بين صف الخطوة وصف الخطوة اللي بعدها
        nxt = blk["steps"][i]["row"] if i < len(blk["steps"]) else blk["max_row"] + 1
        for r in sorted(photos):
            if stp["row"] <= r < nxt:
                for pth in photos[r]:
                    pp = os.path.join(ASSETS, pth)
                    if os.path.exists(pp):
                        st.image(pp, width="stretch")



def _menu_lub_service(data, links):
    """التزييت وتعليمات الصيانة والخدمات في صفحة واحدة، والبحث برقم الماكينة."""
    rows = [x for x in data.get("sops", []) if norm(x["sheet"]).startswith(norm("LUBRICATION "))]
    lq = ""
    st.markdown('<div class="sec">التزييت</div>', unsafe_allow_html=True)
    if not rows:
        st.markdown('<div class="info">مفيش ملف LUBRICATION مقروء لسه.</div>', unsafe_allow_html=True)
    else:
        st.caption("كل ماركة ليها خطواتها وصورها. الرقم اللي تحت كل ماركة هو أرقام المكن اللي بتنطبق عليه.")
        lq = st.text_input("دوّر برقم الماكينة", key="ls_q", placeholder="اكتب رقم ماكينة — مثال: IN 34",
                           label_visibility="collapsed")
        shown = rows
        if lq.strip():
            qn = norm(lq)
            shown = [x for x in rows if any(qn in norm(m) or norm(m) in qn for m in x.get("machines", []))]
            if not shown:
                st.markdown('<div class="info">مفيش تزييت مسجل للماكينة <b>%s</b>.</div>' % esc(lq),
                            unsafe_allow_html=True)
            else:
                st.caption("التزييت اللي بينطبق على %s: %s"
                           % (lq.strip(), "، ".join(x.get("label", "") for x in shown)))
        for i, x in enumerate(shown):
            st.button("\u2067%s\u2069 · \u2066%s\u2069" % (x.get("label", x["sheet"]), x.get("applies_to", "")),
                      key="ls_btn_%d" % i, width="stretch",
                      on_click=go, args=("sop", x["sheet"]))

    st.markdown('<div class="sec">تعليمات الصيانة والخدمات</div>', unsafe_allow_html=True)
    mf = None
    for cand in repo_files():
        lab = norm(file_label(cand["name"]))
        if "maintenance" in lab or "صيانة" in lab:
            mf = cand
            break
    if mf is None:
        st.markdown('<div class="info">شيت <b>تعليمات صيانة للماكينات والخدمات</b> مش موجود في الملفات لسه — '
                    'أول ما يترفع هتلاقي تعليمات الصيانة والخدمات هنا تحت التزييت على طول.</div>',
                    unsafe_allow_html=True)
        return
    blocks = _maintenance_blocks(mf["path"], mf["size"], mf["mtime"])
    if not blocks:
        st.markdown('<div class="info">الملف موجود بس مقدرتش أقرا خطوات الصيانة منه.</div>',
                    unsafe_allow_html=True)
        return
    for b in blocks:
        b["codes"] = [c for g in b["machines"] for c in _codes_in(g)]
    # الصيانة واحدة لكل المكن، فمفيش بحث ولا ربط بأرقام مكن هنا — بس تجميع بالنوع
    shown_blocks = blocks
    cur = st.session_state.get("svc_blk")
    if cur:
        for b in shown_blocks:
            if b["key"] == cur:
                st.button("→ رجوع لأنواع الماكينات", key="svc_blk_back", width="stretch",
                          on_click=lambda: st.session_state.update({"svc_blk": None}))
                _maint_block_view(mf, b)
                return
    st.caption("%d نوع ماكينة، وإجمالي %d خطوة. الرقم اللي تحت كل نوع هو أرقام المكن اللي الشيت بينسب لها الخطوات دي."
               % (len(shown_blocks), sum(len(b["steps"]) for b in shown_blocks)))
    for i, b in enumerate(shown_blocks):
        codes = b.get("codes") or []
        label = "\u2066%s\u2069 — %d خطوة" % (b["title"], len(b["steps"]))
        if codes:
            label += " · \u2066%s\u2069" % " / ".join(codes)
        st.button(label, key="svc_blk_%d" % i, width="stretch",
                  on_click=lambda k=b["key"]: st.session_state.update({"svc_blk": k}))
        if not codes:
            st.caption("الشيت مش بيذكر أرقام مكن للنوع ده.")

    return

MACHINE_CHECK_KW = ("قوايم فحص الماكينات", "قايمة فحص الماكينة", "machine check", "check list machine")


def _nrm(x):
    return re.sub(r"[^0-9a-z\u0600-\u06FF]+", "", str(x or "").lower())


MACHINE_CHECK_FILES = ("chiller", "compressor", "cooling tower", "dryer", "crusher", "mixer",
                       "shredder", "WINTEC", "LS", "LISONG", "HAITIAN", "BOLE", "LM")


@st.cache_data(ttl=300, show_spinner=False)
def _checklist_sheets():
    """قوايم الفحص اللي جوه ملفات الماكينات نفسها:
    شيت اسمه «check list of X تشغيل» أو «... صيانه»، وكمان الشيتات اللي عنوانها
    جواها كلمة checklist واسمها مش واضح (زي Sheet1 في WINTEC)."""
    allowed = {_nrm(x) for x in MACHINE_CHECK_FILES}
    general = {(_nrm(f["path"]), _nrm(sh)) for f, sh, _l in _general_checklists()}
    out = []
    for f in repo_files():
        lbl = _nrm(os.path.splitext(file_label(f["name"]))[0])
        if lbl not in allowed:
            continue
        try:
            meta = _file_meta(f["path"], f["size"], f["mtime"])
        except Exception:
            continue
        hits = [m["name"] for m in meta if "checklist" in _nrm(m["name"])]
        if not hits:
            try:
                wb = openpyxl.load_workbook(f["path"], read_only=True, data_only=True)
                try:
                    for nm in wb.sheetnames:
                        ws = wb[nm]
                        found = ""
                        for row in ws.iter_rows(min_row=1, max_row=10, values_only=True):
                            for v in row:
                                if isinstance(v, str) and ("checklist" in v.lower()
                                                           or "check list" in v.lower()):
                                    found = v
                                    break
                            if found:
                                break
                        if found:
                            hits.append(nm)
                finally:
                    try:
                        wb.close()
                    except Exception:
                        pass
            except Exception:
                pass
        for sh in hits:
            if (_nrm(f["path"]), _nrm(sh)) in general:
                continue
            out.append((f, sh))
    return out


def _checklist_map():
    """ربط نوع/ماركة الماكينة → شيتات قايمة الفحص بتاعتها (من ملفات المكن)."""
    out = {}
    for f, sh in _checklist_sheets():
        keys = {_nrm(file_label(f["name"])), _nrm(_machine_label_from_sheet(sh))}
        for k in keys:
            if not k:
                continue
            bucket = out.setdefault(k, [])
            if (f["path"], sh) not in [(x["path"], y) for x, y in bucket]:
                bucket.append((f, sh))
    return out


def _machine_label_from_sheet(sheet):
    """اسم الماكينة من اسم الشيت: check list of chiller تشغيل → chiller."""
    n = str(sheet or "")
    n = re.sub(r"(?i)check\s*list(\s*of)?", "", n)
    n = re.sub(r"(تشغيل|صيانه|صيانة)", "", n)
    n = re.sub(r"[_\-]+", " ", n).strip(" -_")
    return n.strip()


def _checklist_kind(sheet):
    n = norm(sheet)
    if norm("تشغيل") in n:
        return "تشغيل"
    if norm("صيانه") in n or norm("صيانة") in n:
        return "صيانه"
    return ""


def _general_checklists():
    """قوايم الفحص العامة: من ملف CHECKLIST OF START UP AND SETTING SHEET،
    وبعده من Main injection parameter (بالاسم، مش بالكلمة المفتاحية)."""
    def _n(x):
        return re.sub(r"[^0-9a-z\u0600-\u06FF]+", "", str(x or "").lower())
    out = []
    for want_file in ("CHECKLIST OF START UP AND SETTING SHEET", "Main injection parameter"):
        if out and want_file == "Main injection parameter":
            break  # ملف CHECKLIST كفاية — مش بنكرر نفس القوايم
        f = next((c for c in repo_files() if _n(file_label(c["name"])) == _n(want_file)), None)
        if f is None:
            continue
        try:
            meta = _file_meta(f["path"], f["size"], f["mtime"])
        except Exception:
            continue
        real = {_n(m["name"]): m["name"] for m in meta}
        for want in ("check list", "translate check list"):
            sh = real.get(_n(want))
            if not sh:
                continue
            if any(x[0]["path"] == f["path"] and x[1] == sh for x in out):
                continue
            out.append((f, sh, want))
    return out


CL_STATUS = ["نعم", "تحتاج إلى صيانة"]
CL_TITLES = {"check list": "قايمة فحص بدء التشغيل",
             "translate check list": "قايمة الفحص المترجمة"}


def _cl_clean(v):
    """نص الخلية: فاضي لو مفيش، وفاضي كمان لو ناتج معادلة بايظة زي #NAME?."""
    t = txt(v).strip()
    if not t or t.startswith("#"):
        return ""
    return re.sub(r"\s{2,}", " ", t)


def _cl_strip_no(t):
    """شيل ترقيم البند من أول النص: 1. / 2) / ١- — الرقم بقى عمود لوحده في التطبيق."""
    s0 = str(t or "").strip()
    s1 = re.sub(r"^[\u0660-\u0669\d]{1,3}\s*[\.\)\-\u2013:]?\s*", "", s0).strip()
    return s1 or s0


def _cl_title(lbl, sheet):
    """عنوان عربي للقايمة."""
    n = _nrm(lbl or "")
    for k, v in CL_TITLES.items():
        if _nrm(k) == n:
            return v
    _k = _checklist_kind(sheet)
    if _k == "تشغيل":
        return "قايمة فحص التشغيل"
    if _k == "صيانه":
        return "قايمة فحص الصيانة"
    return "قايمة فحص"


_CL_PRI = (("بندالفحص", 5), ("المؤشر", 5), ("عنصرالقياس", 5), ("الخطوات", 5), ("البنود", 5),
           ("البند", 4), ("المواصفات", 3), ("الوصف", 3), ("البيان", 3), ("اسمالبند", 3), ("الفحص", 2))
_CL_DROPH = ("حالة", "مطابقة")
_CL_READH = ("قراءة", "القراءة", "reading", "برج", "ct")
_CL_HDRKW = ("حالة", "مطابقة", "مواصفات", "بندالفحص", "الخطوات", "المؤشر", "عنصرالقياس",
             "الوصف", "البيان", "المطلوب")
_CL_BOX = "\u2610"


@st.cache_data(ttl=300, show_spinner=False)
def _cl_grid(f, sheet, limit=400):
    """الشيت خام كشبكة نصوص، مع شيل الصفوف الفاضية في الآخر."""
    wb = openpyxl.load_workbook(f["path"], read_only=True, data_only=True)
    try:
        ws = wb[sheet]
        raw = []
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            raw.append([_cl_clean(v) for v in row])
            if i >= limit:
                break
    finally:
        try:
            wb.close()
        except Exception:
            pass
    while raw and not any(raw[-1]):
        raw.pop()
    return raw


def _cl_noise(t):
    """رقم لوحده أو ترقيم — مش بند."""
    return not re.sub(r"[\d\.\)\(/\-]", "", t or "").strip()


def _cl_items(f, sheet):
    """بنود القايمة من أي شيت فحص، بشكل واحد: بند + (اختياري) سطر بيانات تحت البند.
    - لو الشيت فيه أكتر من جدول جنب بعض (زي الشيلر: قراءات + صيانة، أو يومي + شهري)
      كل جدول بيبقى قسم، واسم القسم من عنوان الشيت فوقه.
    - عمود البند بيتحدد من عنوانه، وأعمدة الحالة/المطابقة وأعمدة القراءات بتتشال
      (الحالة بقت أزرار نعم / تحتاج إلى صيانة في التطبيق)."""
    raw = _cl_grid(f, sheet)
    if not raw:
        return []
    width = max(len(r) for r in raw)
    raw = [r + [""] * (width - len(r)) for r in raw]
    hdr = -1
    for i, r in enumerate(raw[:12]):
        vals = [v for v in r if v]
        if len(vals) < 2:
            continue
        if any(any(k in norm(v) for k in _CL_HDRKW) for v in vals):
            hdr = i
            break
    if hdr < 0:
        for i, r in enumerate(raw[:12]):
            if sum(1 for v in r if v) >= 2:
                hdr = i
                break
    if hdr < 0:
        return []
    body = raw[hdr + 1:]
    cols = [c for c in range(width) if raw[hdr][c] or any(r[c] for r in body)]
    if not cols:
        return []
    blocks, cur = [], [cols[0]]
    for c in cols[1:]:
        if c == cur[-1] + 1:
            cur.append(c)
        else:
            blocks.append(cur)
            cur = [c]
    blocks.append(cur)
    out = []
    for blk in blocks:
        heads = [raw[hdr][c] for c in blk]
        sec = []
        for r in raw[:hdr]:
            vals = [r[c] for c in blk if r[c]]
            if len(vals) == 1:
                sec.append(vals[0])
        section = " — ".join(dict.fromkeys(sec))[:90]
        rows = [r for r in body if any(r[c] for c in blk)]
        if not rows:
            continue

        def _score(k):
            h = norm(heads[k])
            c = blk[k]
            tot = sum(len(r[c]) for r in rows if r[c])
            pri = max([w for kk, w in _CL_PRI if kk in h] or [0])
            return (pri, tot)

        order = sorted(range(len(blk)), key=_score, reverse=True)
        ic = order[0]
        if _score(ic)[1] == 0:
            continue
        keep = []
        for k, c in enumerate(blk):
            if k == ic:
                continue
            h = norm(heads[k])
            vals = [r[c] for r in rows if r[c]]
            if not vals:
                continue
            boxed = sum(1 for v in vals
                        if _CL_BOX in v or norm(v) in ("نعم", "لا", "مطابق", "غيرمطابق"))
            if any(x in h for x in _CL_DROPH) or boxed >= max(1, int(len(vals) * 0.6)):
                continue
            if any(x in h for x in _CL_READH):
                continue
            keep.append((k, c))
        _heads_n = [norm(h) for h in heads if h]
        for r in rows:
            t = r[blk[ic]]
            if not t or _cl_noise(t):
                continue
            if norm(t) and norm(t) in _heads_n:
                continue
            if t.endswith(":") and len(t) < 45:
                continue
            ex = []
            for k, c in keep:
                v = r[c]
                if not v or _cl_noise(v):
                    continue
                lb = heads[k] or "—"
                if norm(v) == norm(lb):
                    continue
                ex.append((lb, v))
            out.append({"text": _cl_strip_no(t), "extra": ex, "section": section})
    return out


CL_STORE_PATH = "app_checklists.json"
CL_EDIT_KEY = "cl_edit_on"


def cl_store():
    """مخزن بنود القوايم — ملف JSON تاني في الريبو، بنفس طريق الحفظ."""
    _s = Store()
    _s.path = CL_STORE_PATH
    return _s


def cl_key(f, sheet):
    return "%s|%s" % (file_label(f["name"]), sheet)


def cl_lists():
    if "_cl_lists" not in st.session_state:
        try:
            st.session_state["_cl_lists"] = (cl_store().read() or {}).get("lists") or {}
        except Exception:
            st.session_state["_cl_lists"] = {}
    return st.session_state["_cl_lists"]


def cl_over(key):
    return cl_lists().get(key) or {}


def cl_save(key, patch):
    """حفظ تعديل قايمة في الريبو. بيرجع (نجح، رسالة)."""
    def _mut(doc):
        _l = doc.get("lists") or {}
        _cur = dict(_l.get(key) or {})
        _cur.update(patch)
        _l[key] = _cur
        doc["lists"] = _l
        return doc
    ok, err, _ = cl_store().save(_mut)
    st.session_state.pop("_cl_lists", None)
    return ok, err


def cl_items_merged(f, sheet, items):
    """بنود الشيت + التعديلات المحفوظة (نصوص/مسح/إضافة/ترتيب)."""
    key = cl_key(f, sheet)
    ov = cl_over(key)
    texts = ov.get("texts") or {}
    dele = set(str(x) for x in (ov.get("deleted") or []))
    out = []
    for i, it in enumerate(items):
        if str(i) in dele:
            continue
        out.append({"tok": "s%d" % i, "text": texts.get(str(i), it["text"]),
                    "extra": it.get("extra") or [], "section": it.get("section") or ""})
    for a in (ov.get("added") or []):
        if not (a.get("text") or "").strip():
            continue
        out.append({"tok": "a%s" % a.get("id", ""), "text": a.get("text", ""), "extra": [], "section": ""})
    order = [t for t in (ov.get("order") or []) if t]
    if order:
        pos = {t: n for n, t in enumerate(order)}
        out = [x for _, x in sorted(enumerate(out), key=lambda p: pos.get(p[1]["tok"], 10 ** 6 + p[0]))]
    return out


def _cl_move(key, toks, i, step):
    """تحريك بند لفوق/تحت — بيحفظ الترتيب كامل."""
    toks = list(toks)
    j = i + step
    if j < 0 or j >= len(toks):
        return False, "البند في الآخر"
    toks[i], toks[j] = toks[j], toks[i]
    return cl_save(key, {"order": toks})


def _cl_edit_panel(f, sheet, items):
    """لوحة التعديل بعد الباسورد: تعديل النص، ترتيب، مسح، إضافة — والحفظ في الريبو."""
    key = cl_key(f, sheet)
    kk = _nrm(key)[:10]
    merged = cl_items_merged(f, sheet, items)
    st.caption("التعديل شغال — أي تغيير بيتحفظ في الريبو (%s) وبيظهر لكل الفنيين بعد الـredeploy." % CL_STORE_PATH)
    for i, it in enumerate(merged):
        st.text_input("بند %d" % (i + 1), value=it["text"], key="cle_%s_%d" % (kk, i),
                      label_visibility="collapsed")
    if st.button("حفظ نصوص البنود", key="cl_save_texts_%s" % kk, width="stretch"):
        ov = cl_over(key)
        _texts = dict(ov.get("texts") or {})
        _ad = list(ov.get("added") or [])
        _chg = 0
        for i, it in enumerate(merged):
            v = str(st.session_state.get("cle_%s_%d" % (kk, i), it["text"]) or "").strip()
            if not v or v == it["text"]:
                continue
            _chg += 1
            if it["tok"].startswith("s"):
                _texts[it["tok"][1:]] = v
            else:
                for a in _ad:
                    if "a%s" % a.get("id") == it["tok"]:
                        a["text"] = v
        if not _chg:
            st.info("مفيش نص اتغير.")
        else:
            ok, err = cl_save(key, {"texts": _texts, "added": _ad})
            st.session_state["cl_msg"] = ("اتحفظ في الريبو" if ok else ("مش اتحفظ: %s" % err))
            st.rerun()
    st.markdown('<div class="sec">ترتيب ومسح</div>', unsafe_allow_html=True)
    _opts = list(range(len(merged)))
    _pick = st.selectbox("اختار البند", _opts,
                         format_func=lambda i: "%d — %s" % (i + 1, merged[i]["text"][:40]),
                         key="cl_pick_%s" % kk, label_visibility="collapsed")
    _c1, _c2, _c3 = st.columns(3)
    with _c1:
        if st.button("↑ فوق", key="cl_up_%s" % kk, width="stretch"):
            ok, err = _cl_move(key, [x["tok"] for x in merged], _pick, -1)
            st.session_state["cl_msg"] = ("تم الترتيب" if ok else err)
            st.rerun()
    with _c2:
        if st.button("↓ تحت", key="cl_dn_%s" % kk, width="stretch"):
            ok, err = _cl_move(key, [x["tok"] for x in merged], _pick, 1)
            st.session_state["cl_msg"] = ("تم الترتيب" if ok else err)
            st.rerun()
    with _c3:
        if st.button("مسح", key="cl_del_%s" % kk, width="stretch"):
            _it = merged[_pick]
            ov = cl_over(key)
            if _it["tok"].startswith("s"):
                _dl = set(str(x) for x in (ov.get("deleted") or []))
                _dl.add(_it["tok"][1:])
                ok, err = cl_save(key, {"deleted": sorted(_dl, key=lambda z: int(z) if z.isdigit() else 0)})
            else:
                _ad = [a for a in (ov.get("added") or []) if "a%s" % a.get("id") != _it["tok"]]
                ok, err = cl_save(key, {"added": _ad})
            st.session_state["cl_msg"] = ("اتمسح" if ok else err)
            st.rerun()
    st.markdown('<div class="sec">إضافة بند جديد</div>', unsafe_allow_html=True)
    st.text_input("بند جديد", key="cl_new_%s" % kk, label_visibility="collapsed",
                  placeholder="اكتب نص البند الجديد")
    if st.button("إضافة البند", key="cl_add_%s" % kk, width="stretch"):
        _t = str(st.session_state.get("cl_new_%s" % kk, "") or "").strip()
        if not _t:
            st.warning("اكتب نص البند الأول.")
        else:
            ov = cl_over(key)
            _ad = list(ov.get("added") or [])
            _ad.append({"id": hashlib.md5((_t + str(len(_ad))).encode("utf-8")).hexdigest()[:8], "text": _t})
            ok, err = cl_save(key, {"added": _ad})
            st.session_state["cl_msg"] = ("اتضاف" if ok else ("مش اتحفظ: %s" % err))
            st.rerun()


def _cl_sheet_view(f, sheet):
    """قايمة فحص: صف لكل بند — الرقم على اليمين، النص متصف يمين، وزرار الحالة على الشمال.
    الاختيار للعرض بس. تعديل البنود محمي بكود التعديل وبيتحفظ في الريبو."""
    items = _cl_items(f, sheet)
    if not items:
        st.markdown('<div class="info">الشيت فاضي أو مش مقروء.</div>', unsafe_allow_html=True)
        return
    key = cl_key(f, sheet)
    _ek = CL_EDIT_KEY + "_" + _nrm(key)[:20]
    merged = cl_items_merged(f, sheet, items)
    _msg = st.session_state.pop("cl_msg", None)
    if _msg:
        st.success(_msg)
    if not ro_on():
        if st.session_state.get(_ek):
            if st.button("→ قفل التعديل", key="cl_lock_%s" % _nrm(key)[:10], width="stretch"):
                st.session_state[_ek] = False
                st.rerun()
            _cl_edit_panel(f, sheet, items)
            return
        if st.button("تعديل البنود", key="cl_edit_%s" % _nrm(key)[:10], width="stretch"):
            st.session_state["cl_ask_%s" % _nrm(key)[:10]] = True
            st.rerun()
        if st.session_state.get("cl_ask_%s" % _nrm(key)[:10]):
            _code = st.text_input("كود التعديل", type="password", key="cl_code_%s" % _nrm(key)[:10])
            if st.button("افتح التعديل", key="cl_go_%s" % _nrm(key)[:10], width="stretch"):
                if not edit_code_ok(_code):
                    st.error("كود التعديل مش صح — القايمة زي ما هي.")
                else:
                    st.session_state[_ek] = True
                    st.session_state.pop("cl_ask_%s" % _nrm(key)[:10], None)
                    st.rerun()
    sk = (re.sub(r"\W+", "_", _nrm(sheet)) or "cl")[:18]
    _okn = _mtn = 0
    for _i, _it in enumerate(merged, start=1):
        _v = st.session_state.get("cl_%s_%d" % (sk, _i))
        if _v == CL_STATUS[0]:
            _okn += 1
        elif _v == CL_STATUS[1]:
            _mtn += 1
    st.markdown('<div class="csum">'
                '<div class="csb"><div class="sv" style="color:var(--ok)">%d</div><div class="sk">نعم</div></div>'
                '<div class="csb"><div class="sv" style="color:var(--warn)">%d</div><div class="sk">تحتاج صيانة</div></div>'
                '<div class="csb"><div class="sv">%d</div><div class="sk">الإجمالي</div></div>'
                '</div>' % (_okn, _mtn, len(merged)), unsafe_allow_html=True)
    st.markdown('<p class="pdesc">علّم «نعم» أو «تحتاج إلى صيانة» — الاختيار للعرض بس ومش بيتحفظ.</p>',
                unsafe_allow_html=True)
    st.markdown('<div class="cl-h" style="text-align:right">م · البند والمدى الطبيعي · الحالة</div>',
                unsafe_allow_html=True)
    _prev_sec, _shown_sec = None, {}
    for i, it in enumerate(merged, start=1):
        _sec = it.get("section") or ""
        if _sec and _sec != _prev_sec:
            _shown_sec[_sec] = _shown_sec.get(_sec, 0) + 1
            _lbl = _sec if _shown_sec[_sec] == 1 else "%s (%d)" % (_sec, _shown_sec[_sec])
            st.markdown('<div class="sub">%s</div>' % esc(_lbl), unsafe_allow_html=True)
        _prev_sec = _sec
        _x = ""
        if it["extra"]:
            _x = '<div class="cl-x">%s</div>' % " · ".join(
                "%s: %s" % (esc(a), esc(b)) for a, b in it["extra"])
        st.markdown('<div class="clrow" dir="rtl"><span class="cln">%d</span>'
                    '<span class="clt">%s%s</span></div>' % (i, esc(it["text"]), _x),
                    unsafe_allow_html=True)
        st.segmented_control("الحالة", CL_STATUS, default=None, key="cl_%s_%d" % (sk, i),
                             label_visibility="collapsed")


def _menu_checklists(data, links):
    """قوايم الفحص: تبويب لكل قايمة + عدّادات + صف لكل بند."""
    general = _general_checklists()
    found = _checklist_sheets()
    cmap = _checklist_map()
    opts, meta = [], {}
    for f, sh, lbl in general:
        lab = _cl_title(lbl, sh) or "القايمة العامة"
        if lab in meta:
            lab = lab + " · " + file_label(f.get("name", ""))
        opts.append(lab)
        meta[lab] = (f, sh, "")
    for k in sorted(cmap):
        for f, sh in cmap[k]:
            lab = _cl_title("", sh) or _machine_label_from_sheet(sh)
            if lab in meta:
                lab = lab + " · " + file_label(f.get("name", ""))
            opts.append(lab)
            meta[lab] = (f, sh, file_label(f.get("name", "")))
    cur = st.session_state.get("cl_sheet")
    if opts:
        _curlab = None
        for _l, (_f, _s, _fm) in meta.items():
            if "%s|%s" % (_f["path"], _s) == cur:
                _curlab = _l
                break
        try:
            _qc = st.query_params.get("c")
        except Exception:
            _qc = None
        if _qc is not None:
            try:
                _qi = int(str(_qc))
                if 0 <= _qi < len(opts):
                    _curlab = opts[_qi]
            except Exception:
                pass
        if not _curlab:
            _curlab = opts[0]
        _chip = []
        for _i, _l in enumerate(opts):
            _on = " on" if _l == _curlab else ""
            _chip.append('<a class="cbtn%s" href="?c=%d">%s</a>' % (_on, _i, esc(_l)))
        st.markdown('<div class="chips wrap">%s</div>' % "".join(_chip), unsafe_allow_html=True)
        _sel = _curlab
        if _sel and _sel in meta:
            _f, _s, _fm = meta[_sel]
            st.session_state["cl_sheet"] = "%s|%s" % (_f["path"], _s)
            st.session_state["cl_fam"] = _fm
            st.markdown('<p class="pdesc">%s</p>' % esc(
                "%s%s" % (_cl_title("", _s) if _fm else _cl_title(_fm, _s),
                          (" — %s" % _fm) if _fm else "")), unsafe_allow_html=True)
            _cl_sheet_view(_f, _s)
            return
    if not opts:
        st.markdown('<div class="info">مفيش check list في الملفات لحد الآن.</div>', unsafe_allow_html=True)
        return
    cur = st.session_state.get("cl_sheet")
    if cur is not None:
        st.button("→ رجوع للقايمة", key="cl_back", width="stretch",
                  on_click=lambda: st.session_state.update({"cl_sheet": None}))
        for f, sh, _lbl in general:
            if "%s|%s" % (f["path"], sh) == cur:
                st.caption(_cl_title(_lbl, sh))
                _cl_sheet_view(f, sh)
                return
        for f, sh in found:
            if "%s|%s" % (f["path"], sh) == cur:
                _ml = st.session_state.get("cl_fam") or _machine_label_from_sheet(sh)
                st.caption("%s%s" % (_cl_title("", sh), (" — %s" % _ml) if _ml else ""))
                _cl_sheet_view(f, sh)
                return
        st.session_state["cl_sheet"] = None
        return
    st.markdown('<div class="sec">قوايم الفحص العامة</div>', unsafe_allow_html=True)
    if not general:
        st.markdown('<div class="info">مفيش check list في ملف Main injection parameter.</div>',
                    unsafe_allow_html=True)
    else:
        for i, (f, sh, lbl) in enumerate(general):
            st.button(_cl_title(lbl, sh), key="gcl_btn_%d" % i, width="stretch",
                      on_click=lambda a=f, b=sh: st.session_state.update(
                          {"cl_sheet": "%s|%s" % (a["path"], b), "cl_fam": ""}))
    if not found:
        st.markdown('<div class="sec">قوايم فحص الماكينات</div>', unsafe_allow_html=True)
        st.markdown('<div class="info">قوايم فحص الماكينات <b>لسه مش مضافة</b>. '
                    'أول ما ترفع شيتاتها هتلاقيها هنا، ماكينة ماكينة.</div>', unsafe_allow_html=True)
        return
    st.markdown('<div class="sec">قوايم فحص الماكينات — لكل نوع/ماركة</div>', unsafe_allow_html=True)
    cmap = _checklist_map()
    for key in sorted(cmap):
        items = cmap[key]
        _title = file_label(items[0][0]["name"])
        st.markdown('<div class="sub">%s</div>' % esc(_title), unsafe_allow_html=True)
        for _i, (f, sh) in enumerate(items):
            st.button(_cl_title("", sh),
                      key="cl_btn_%s_%d" % (_nrm(key)[:14], _i), width="stretch",
                      on_click=lambda a=f, b=sh: st.session_state.update(
                          {"cl_sheet": "%s|%s" % (a["path"], b), "cl_fam": file_label(a["name"])}))


def _read_help_sheet():
    """شيت تعليمات قراءة البيانات — ده شيت صور، بنعرض الصور زي ما هي."""
    kws = [norm(x) for x in ("تعليمات قراءة", "تعليمات القراءة", "read help", "reading")]
    for f in repo_files():
        try:
            meta = _file_meta(f["path"], f["size"], f["mtime"])
        except Exception:
            continue
        for m in meta:
            n = norm(m["name"])
            if any(k and k in n for k in kws):
                return f, m["name"]
    return None, None


def _menu_read_help(data, links):
    """تعليمات قراءة البيانات: صور الشيت زي ما هي، والمربع الاحمر اللي فيه متعرّف، واسم الحقل تحت كل صورة."""
    f, sheet = _read_help_sheet()
    st.markdown('<div class="sec">تعليمات قراءة البيانات</div>', unsafe_allow_html=True)
    if f is None:
        st.markdown('<div class="info">شيت <b>تعليمات قراءة البيانات</b> مش موجود لسه — أول ما ترفعه '
                    'هتلاقي الصور هنا.</div>', unsafe_allow_html=True)
        return
    photos = _read_help_photos(f["path"], f["size"], f["mtime"], sheet)
    total = sum(len(v) for v in photos.values())
    if not total:
        st.markdown('<div class="info">الشيت موجود بس مفيش صور جواه.</div>', unsafe_allow_html=True)
        return
    st.markdown('<div class="info">المربع الأحمر في أي صورة هو الخانة اللي محتاجينها في الشيت: '
                'الصورة بتوريك فين الخانة دي في الماكينة، والاسم اللي تحت الصورة هو اسم الحقل زي ما هو '
                'مكتوب في الشيت. اقرا القيمة من الماكينة وحطها في نفس الخانة.</div>',
                unsafe_allow_html=True)
    st.caption("الصور والمربعات زي ما هي في شيت %s — %d صورة." % (sheet, total))
    grid = _read_help_grid(f["path"], f["size"], f["mtime"], sheet)
    blocks = {}
    for row in sorted(photos):
        blk = _read_help_block_of(grid, row)
        for col, pth in photos[row]:
            blocks.setdefault(blk, []).append((row, col, pth))
    for blk in sorted(blocks, key=lambda b: (b is None, b)):
        title = _read_help_block_title(grid, blk)
        if title:
            st.markdown('<div class="sec">%s</div>' % esc(title), unsafe_allow_html=True)
        for row, col, pth in blocks[blk]:
            pp = os.path.join(ASSETS, pth)
            if not os.path.exists(pp):
                continue
            st.image(pp, width="stretch")
            name = _read_help_field(grid, blk, col)
            if name:
                st.caption("الحقل: %s" % name)


def _menu_machine_sops(data, links):
    """SOP الماكينات بأنواعها: كل نوع/صانع وعدد ماكيناته، وبعده الـSOP العامة."""
    sops = data.get("sops") or []
    # التزييت مبقاش هنا: مكانه صفحة «التزييت وتعليمات الصيانة والخدمات» مع البحث برقم الماكينة
    general = [x for x in sops if not x.get("machines")]
    if general:
        st.markdown('<div class="sec">SOP عامة</div>', unsafe_allow_html=True)
        for i, x in enumerate(general):
            st.button(x.get("label", x["sheet"]), key="gsop_%d" % i, width="stretch",
                      on_click=go, args=("sop", x["sheet"]))


def _menu_tech_data(data, links):
    """البيانات الفنية والصور: شيتات ملف بيانات المكن + الصور."""
    f = _find_file("Data Of Machine")
    if f is None:
        st.markdown('<div class="info">ملف «Data Of Machine» مش موجود في الريبو لسه.</div>',
                    unsafe_allow_html=True)
        return
    meta = _file_meta(f["path"], f["size"], f["mtime"])
    cur = st.session_state.get("td_sheet")
    if cur and not any(m["name"] == cur for m in meta):
        st.session_state["td_sheet"] = None
        cur = None
    st.markdown('<div class="sec">البيانات الفنية والصور</div>', unsafe_allow_html=True)
    for i, m in enumerate(meta):
        _sc = sheet_image_count(f["path"], f["size"], f["mtime"], m["name"])
        st.button("\u2067%s\u2069 — \u2067%d صف\u2069%s" % (
                      m["name"], m["rows"], (" · \u2066%d صورة\u2069" % _sc) if _sc else ""),
                  key="td_btn_%d" % i, width="stretch",
                  on_click=lambda n=m["name"]: st.session_state.update({"td_sheet": n}))
    if cur:
        st.markdown('<div class="sec">%s</div>' % esc(cur), unsafe_allow_html=True)
        _file_sheet_view(f, cur, photos=True, all_cols=True, key_prefix="tdv_")


OP_PDF_OWN = ("Injection_Moulding_Tables_Pages_with_Descriptions.pdf",
              "Troubleshooting Injection Moulding.pdf",
              "Troubleshooting_General.pdf",
              "injection جداول.pdf")


def _op_pdf_own(name):
    """ملفات PDF دي بتاعة تعليمات التشغيل — مش بتتحسب من الجداول العامة."""
    n = str(name or "")
    if n.lower().endswith(".pdf"):
        n = n[:-4]
    n = re.sub(r"-[0-9a-f]{6,12}$", "", n, flags=re.I)
    return norm(n) in {norm(x[:-4]) for x in OP_PDF_OWN}


# لينك الاب المباشر — بيتغير من مكان واحد بس (كل أكواد الـQR بتتبني منه)
BASE_URL = "https://ijjzmmhdgz5fqyaohr5nyk.streamlit.app/"
COURSE_URL = "https://engineer-mahmoud-marouf-injection-molding-defects.ai.studio"
COURSE_FILE = "course_content.json"
COURSE_TABS = [("defects", "العيوب"), ("formulas", "المعادلات"), ("materials", "الخامات"),
               ("machine", "الماكينة"), ("aux", "المعدات المساعدة"), ("molds", "الاسطمبات"),
               ("tests", "الاختبارات")]
COURSE_SEV = {"critical": ("خطير", "bad"), "major": ("مهم", "warn"), "cosmetic": ("شكلي", "")}
COURSE_6M = ["machine", "mold", "process", "material", "design", "operator"]
COURSE_GROUP = {"commodity": "سلعية", "engineering": "هندسية", "elastomer": "مطاطية"}


def qr_target(kind, code):
    """اللينك اللي الـQR بيوصّل له: ?machine=<رقم> أو ?mold=<كود>."""
    _c = str(code or "").strip()
    if not _c:
        return ""
    return "%s?%s=%s" % (BASE_URL, "machine" if kind == "machine" else "mold",
                         urllib.parse.quote(_c, safe=""))


def _course_card():
    """كارت «كورس الحقن» — لينك لبرّه بس، مفيش أي محتوى من الموقع جوه التطبيق."""
    st.markdown(
        '<div class="mcard"><div class="mhead"><div>'
        '<div class="mcode" style="font-family:var(--font-ar);font-size:20px">كورس الحقن</div>'
        '<div class="lsub">ماكينة الحقن والمعدات المساعدة والاسطمبات والخامات و٥٦ عيب حقن '
        'بالتشخيص والحلول والحسابات الهندسية</div></div>'
        '<span class="chip">مرجع خارجي</span></div>'
        '<div class="extfoot" style="margin-top:0;border-top:0;padding-top:0">'
        'المحتوى من م. محمود معروف — بيفتح في تاب جديد برّه التطبيق.</div></div>',
        unsafe_allow_html=True)
    st.markdown('<a class="btnlike" href="%s" target="_self">افتح كورس الحقن</a>'
                % html.escape(COURSE_URL, quote=True), unsafe_allow_html=True)


# ---------------------------------------------------------------- كورس مصنع الحقن
def _course_path():
    """ملف محتوى الكورس جنب app.py (أو جوه فولدر واحد جواه، زي ملف الماستر)."""
    try:
        base = os.path.dirname(os.path.abspath(__file__))
    except Exception:
        base = os.getcwd()
    p = os.path.join(base, COURSE_FILE)
    try:
        if os.path.exists(p):
            return p
    except Exception:
        pass
    try:
        for d in sorted(os.listdir(base)):
            q = os.path.join(base, d, COURSE_FILE)
            if os.path.isfile(q):
                return q
    except Exception:
        pass
    return None


@st.cache_data(show_spinner=False)
def _course_read(path, size, mtime):
    """قراءة ملف الكورس — الكاش مفتاحه (المسار + الحجم + وقت التعديل)."""
    with open(path, "r", encoding="utf-8") as fh:
        return json.load(fh)


def _course_sig():
    p = _course_path()
    if not p:
        return None
    try:
        s = os.stat(p)
        return (p, int(s.st_size), int(s.st_mtime))
    except Exception:
        return None


def _course_data():
    """محتوى الكورس — قراءة واحدة، وبعدها نفس الأوبجكت من غير ما يتنسخ كل rerun."""
    sig = _course_sig()
    if not sig:
        return None
    try:
        return _memo_get("course", sig, lambda: _course_read(sig[0], sig[1], sig[2]))
    except Exception:
        return None


def _course_index(d):
    """فهرس العيوب للبحث والفلاتر — بيتبني مرة واحدة لكل نسخة من الملف."""
    sig = _course_sig()
    return _memo_get("course_idx", sig, lambda: _course_index_impl(d))


def _course_index_impl(d):
    out = {"defects": [], "by_id": {}, "cats": [], "factors": {}}
    try:
        for f in (d.get("six_m") or []):
            out["factors"][str(f.get("key") or "")] = txt(f.get("title_ar"))
        df = d.get("defects") or {}
        for c in (df.get("categories") or []):
            out["cats"].append((str(c.get("key") or ""), txt(c.get("ar"))))
        for it in (df.get("items") or []):
            blob = norm(" ".join([txt(it.get("code")), txt(it.get("name_ar")),
                                  txt(it.get("name_en")), txt(it.get("aliases_ar")),
                                  txt(it.get("aliases_en")), txt(it.get("category_ar")),
                                  txt(it.get("category_en")), txt(it.get("id"))]))
            row = {"id": str(it.get("id") or ""), "code": txt(it.get("code")),
                   "ar": txt(it.get("name_ar")), "en": txt(it.get("name_en")),
                   "cat": str(it.get("category_key") or ""), "cat_ar": txt(it.get("category_ar")),
                   "sev": str(it.get("severity") or ""), "causes": len(it.get("causes") or []),
                   "blob": blob, "raw": it}
            out["defects"].append(row)
            out["by_id"][row["id"]] = row
    except Exception:
        pass
    return out


def _crs_ul(items):
    if isinstance(items, str):
        items = [items]
    items = [x for x in (items or []) if txt(x)]
    if not items:
        return ""
    return '<ul class="crsul">%s</ul>' % "".join("<li>%s</li>" % esc(x) for x in items)


def _crs_kv(pairs):
    rows = "".join('<tr><th>%s</th><td>%s</td></tr>' % (esc(k), esc(v))
                   for k, v in pairs if txt(v))
    if not rows:
        return ""
    return '<table class="kv">%s</table>' % rows


def _crs_table(cols, rows, ltr=()):
    head = "".join("<th>%s</th>" % esc(c) for c in cols)
    body = []
    for r in rows:
        body.append("<tr>%s</tr>" % "".join(
            ('<td class="num">%s</td>' % esc(v)) if i in ltr else ("<td>%s</td>" % esc(v))
            for i, v in enumerate(r)))
    if not body:
        return ""
    return ('<div class="crsx"><table class="pt"><thead><tr>%s</tr></thead>'
            '<tbody>%s</tbody></table></div>' % (head, "".join(body)))


def _crs_gallery(imgs):
    cells = []
    for im in (imgs or []):
        u = str(im.get("url") or "")
        if not u:
            continue
        cap = txt(im.get("caption_ar"))
        cells.append('<figure class="crsfig"><img src="%s" loading="lazy" alt="%s" '
                     'onerror="this.parentNode.style.display=\'none\'">%s</figure>'
                     % (html.escape(u, quote=True), html.escape(cap or "صورة العيب", quote=True),
                        ('<figcaption>%s</figcaption>' % esc(cap)) if cap else ""))
    if not cells:
        return
    st.markdown('<div class="crsgal">%s</div>' % "".join(cells), unsafe_allow_html=True)


def _course_head(d):
    try:
        nd = len((d.get("defects") or {}).get("items") or [])
        nf = len((d.get("formulas") or {}).get("items") or [])
        nm = len((d.get("materials") or {}).get("identification_grid") or [])
    except Exception:
        nd = nf = nm = 0
    st.markdown(
        '<div class="mcard">'
        '<div class="crsname">كورس مصنع الحقن</div>'
        '<div class="lsub">%d عيب حقن بالتشخيص والحلول · %d معادلة · %d خامة · '
        'الماكينة والمعدات المساعدة والاسطمبات والاختبارات</div>'
        '<div class="extfoot">المحتوى من م. محمود معروف، ومصدره '
        '<a href="%s" target="_self" rel="noopener">الكورس الأصلي ↗</a></div></div>'
        % (nd, nf, nm, html.escape(COURSE_URL, quote=True)), unsafe_allow_html=True)


def _course_tabs(d):
    labels = [l for _k, l in COURSE_TABS]
    keys = [k for k, _l in COURSE_TABS]
    cur = labels[0]
    try:
        cur = st.segmented_control("أقسام الكورس", labels, default=labels[0], key="crs_tab",
                                   label_visibility="collapsed") or labels[0]
    except Exception:
        cur = labels[0]
    if cur not in labels:
        cur = labels[0]
    tab = keys[labels.index(cur)]
    try:
        if tab == "defects":
            _crs_defects(d)
        elif tab == "formulas":
            _crs_formulas(d)
        elif tab == "materials":
            _crs_materials(d)
        elif tab == "machine":
            _crs_machine(d)
        elif tab == "aux":
            _crs_aux(d)
        elif tab == "molds":
            _crs_molds(d)
        elif tab == "tests":
            _crs_tests(d)
    except Exception:
        st.markdown('<div class="info">القسم ده مش عارف يعرضه دلوقتي — جرّب قسم تاني.</div>',
                    unsafe_allow_html=True)


def _crs_open_defect(did):
    st.session_state["crs_open"] = did


def _crs_close_defect():
    st.session_state.pop("crs_open", None)


def _crs_ref_boards(boards, title="لوحات مرجعية"):
    """لوحات المرجع (صور من الكورس الأصلي) — بعنوانها ووصفها."""
    if not boards:
        return
    st.markdown('<div class="sec">%s (%d)</div>' % (esc(title), len(boards)), unsafe_allow_html=True)
    for b in boards:
        _u = str(b.get("src") or b.get("url") or "")
        _t = txt(b.get("titleAr")) or txt(b.get("titleEn"))
        _sub = txt(b.get("subtitleAr"))
        st.markdown('<div class="mcard"><div class="crsname">%s</div>%s</div>'
                    % (esc(_t), ('<div class="lsub">%s</div>' % esc(_sub)) if _sub else ""),
                    unsafe_allow_html=True)
        if _u.startswith("http"):
            st.markdown('<div class="crsgal"><figure class="crsfig"><img src="%s" loading="lazy" '
                        'alt="%s" onerror="this.parentNode.style.display=\'none\'"></figure></div>'
                        % (html.escape(_u, quote=True), html.escape(_t or "لوحة", quote=True)),
                        unsafe_allow_html=True)


def _crs_diag_matrix(d):
    rows = ((d.get("defects") or {}).get("diagnostic_matrix") or [])
    if not rows:
        return
    _byid = {}
    for it in ((d.get("defects") or {}).get("items") or []):
        _byid[str(it.get("id"))] = txt(it.get("name_ar"))
    with st.expander("مصفوفة التشخيص (%d سبب × العيوب اللي بيسببها)" % len(rows)):
        st.caption("كل سبب وجنبه العيوب اللي بيطلعها. دوس على اسم العيب من الفهرس السريع.")
        out = []
        for r in rows:
            _aff = "، ".join(_byid.get(str(x), str(x)) for x in (r.get("affectedDefects") or []))
            out.append('<div class="crscause"><div class="crsc-t">%s</div>'
                       '<div class="crsc-s">%s</div></div>' % (esc(r.get("causeAr")), esc(_aff)))
        st.markdown("".join(out), unsafe_allow_html=True)


def _crs_diag_questions(d):
    qs = ((d.get("defects") or {}).get("diagnostic_questions") or [])
    if not qs:
        return
    with st.expander("أسئلة التشخيص (%d سؤال)" % len(qs)):
        st.caption("تمشي على الأسئلة دي بالترتيب عشان توصل للسبب.")
        for q in qs:
            st.markdown('<div class="crsgrp">%s</div><div class="crssum">%s</div>'
                        % (esc(q.get("titleAr")), esc(q.get("promptAr"))), unsafe_allow_html=True)
            _opts = []
            for o in (q.get("options") or []):
                _hint = txt(o.get("hintAr"))
                _opts.append('<div class="crscause"><div class="crsc-t">%s</div>%s</div>'
                             % (esc(o.get("labelAr")), ('<div class="crsc-s">%s</div>' % esc(_hint)) if _hint else ""))
            st.markdown("".join(_opts), unsafe_allow_html=True)


def _crs_quick_index(d):
    qi = ((d.get("defects") or {}).get("quick_index") or [])
    if not qi:
        return
    with st.expander("الفهرس السريع (%d)" % len(qi)):
        st.caption("أسماء العيوب الشائعة بالعربي والإنجليزي — دوس يفتحلك العيب.")
        for i, q in enumerate(qi):
            _t = "%s · %s" % (txt(q.get("labelAr")), txt(q.get("labelEn")))
            st.button(_t, key="crs_qi_%d" % i, width="stretch",
                      on_click=_crs_open_defect, args=(str(q.get("linkedDefectId") or q.get("id") or ""),))


def _crs_defects(d):
    idx = _course_index(d)
    rows = idx["defects"]
    op = st.session_state.get("crs_open")
    if op and op in idx["by_id"]:
        _crs_detail(idx["by_id"][op], idx)
        return
    st.session_state.pop("crs_open", None)
    q = st.text_input("ابحث: الاسم العربي أو الإنجليزي أو الكود", key="crs_q",
                      placeholder="تصفيد / sink / 12")
    cats = [("all", "كل الأنواع")] + [(k, a) for k, a in idx["cats"]]
    sevs = [("all", "كل الدرجات"), ("critical", "خطير"), ("major", "مهم"), ("cosmetic", "شكلي")]
    _cl = [a for _k, a in cats]
    _sl = [a for _k, a in sevs]
    st.markdown('<div class="crsmeta">النوع</div>', unsafe_allow_html=True)
    try:
        _c = st.segmented_control("النوع", _cl, default=_cl[0], key="crs_cat",
                                   label_visibility="collapsed") or _cl[0]
    except Exception:
        _c = _cl[0]
    st.markdown('<div class="crsmeta">الدرجة</div>', unsafe_allow_html=True)
    try:
        _s = st.segmented_control("الدرجة", _sl, default=_sl[0], key="crs_sev",
                                   label_visibility="collapsed") or _sl[0]
    except Exception:
        _s = _sl[0]
    ck = [k for k, a in cats if a == _c][0] if _c in _cl else "all"
    sk = [k for k, a in sevs if a == _s][0] if _s in _sl else "all"
    nq = norm(q or "")
    out = [r for r in rows
           if (ck == "all" or r["cat"] == ck) and (sk == "all" or r["sev"] == sk)
           and (not nq or nq in r["blob"])]
    st.markdown('<div class="crsmeta">%d عيب من %d%s</div>'
                % (len(out), len(rows), (" · بحث: %s" % esc(q)) if txt(q) else ""),
                unsafe_allow_html=True)
    if not out:
        st.markdown('<div class="info">مفيش عيب مطابق للفلتر ده.</div>', unsafe_allow_html=True)
        return
    for r in out:
        _crs_row(r)
    _crs_quick_index(d)
    _crs_diag_matrix(d)
    _crs_diag_questions(d)


def _crs_row(r):
    lab, cls = COURSE_SEV.get(r["sev"], (r["sev"], ""))
    with st.container(key="crs_r_" + re.sub(r"[^0-9A-Za-z_]", "_", r["id"])):
        st.button("%s · %s" % (r["code"], r["ar"]), key="crs_b_" + r["id"], width="stretch",
                  on_click=_crs_open_defect, args=(r["id"],))
        st.markdown('<div class="rowchip"><span class="chip %s">%s</span>'
                    '<span class="chip">%d سبب</span></div>'
                    '<div class="crsen" dir="ltr">%s</div>'
                    % (cls, esc(lab), r["causes"], html.escape(r["en"])), unsafe_allow_html=True)


def _crs_detail(r, idx):
    st.button("→ رجوع لقايمة العيوب", key="crs_back", width="stretch",
              on_click=_crs_close_defect)
    it = r["raw"]
    lab, cls = COURSE_SEV.get(r["sev"], (r["sev"], ""))
    st.markdown(
        '<div class="mcard"><div class="mhead"><div>'
        '<div class="crsname">%s · %s</div><div class="lsub">%s</div></div>'
        '<span class="chip %s">%s</span></div>'
        '<div class="rowchip"><span class="chip">%s</span><span class="chip">%d سبب</span></div>'
        '<div class="crssum">%s</div></div>'
        % (esc(r["code"]), esc(r["ar"]), esc(r["en"]), cls, esc(lab), esc(r["cat_ar"]),
           r["causes"], esc(it.get("summary_ar"))), unsafe_allow_html=True)
    _crs_gallery(it.get("images"))
    causes = it.get("causes") or []
    groups = {}
    for c in causes:
        groups.setdefault(str(c.get("factor_key") or ""), []).append(c)
    order = [k for k in COURSE_6M if k in groups] + [k for k in groups if k not in COURSE_6M]
    if order:
        st.markdown('<div class="sec">الأسباب والحلول — مجمّعة على 6M</div>',
                    unsafe_allow_html=True)
    for fk in order:
        _g = groups[fk]
        _t = txt(_g[0].get("factor_ar")) or idx["factors"].get(fk) or fk
        _parts = []
        for _i, c in enumerate(_g, 1):
            _parts.append('<div class="crscause"><div class="crsc-t">%d. %s</div>'
                          '<div class="crsc-s"><b>الحل:</b> %s</div></div>'
                          % (_i, esc(c.get("cause_ar")), esc(c.get("solution_ar"))))
        st.markdown('<div class="crsgrp">%s</div>%s' % (esc(_t), "".join(_parts)),
                    unsafe_allow_html=True)
    checks = it.get("shop_floor_checks_ar") or []
    if checks:
        st.markdown('<div class="sec">فحوصات على أرض المصنع</div>%s' % _crs_ul(checks),
                    unsafe_allow_html=True)
    srcs = [txt(s) for s in (it.get("sources") or []) if txt(s)]
    if srcs:
        st.markdown('<div class="extfoot">المصادر: %s</div>' % esc(" · ".join(srcs)),
                    unsafe_allow_html=True)



# ---------------------------------------------------------------- صفحة الأعطال
def _faults_blob(it):
    """نص البحث لعطل واحد: الاسم والأسماء البديلة والملخص والأسباب والحلول والفحوصات."""
    parts = [txt(it.get("name_ar")), txt(it.get("name_en")), txt(it.get("aliases_ar")),
             txt(it.get("aliases_en")), txt(it.get("summary_ar")), txt(it.get("category_ar"))]
    for c in (it.get("causes") or []):
        parts.append(txt(c.get("cause_ar")))
        parts.append(txt(c.get("solution_ar")))
    for x in (it.get("shop_floor_checks_ar") or []):
        parts.append(txt(x))
    return norm(" ".join([p for p in parts if p]))


def _faults_blobs(d):
    """خريطة (كود العيب → نص البحث) — بتتبني مرة واحدة لكل نسخة من ملف الكورس."""
    sig = _course_sig()

    def _build():
        out = {}
        for it in ((d.get("defects") or {}).get("items") or []):
            out[str(it.get("id") or "")] = _faults_blob(it)
        return out
    return _memo_get("faults_blobs", sig, _build)


def _flt_open(did):
    st.session_state["flt_open"] = did


def _flt_close():
    st.session_state.pop("flt_open", None)


def _faults_row(r):
    lab, cls = COURSE_SEV.get(r["sev"], (r["sev"], ""))
    _sum = txt((r["raw"] or {}).get("summary_ar"))
    if len(_sum) > 150:
        _sum = _sum[:150].rsplit(" ", 1)[0] + "…"
    with st.container(key="flt_r_" + re.sub(r"[^0-9A-Za-z_]", "_", r["id"])):
        st.button("%s · %s" % (r["code"], r["ar"]), key="flt_b_" + r["id"], width="stretch",
                  on_click=_flt_open, args=(r["id"],))
        st.markdown('<div class="rowchip"><span class="chip %s">%s</span>'
                    '<span class="chip">%s</span><span class="chip">%d سبب</span></div>'
                    '<div class="crsen" dir="ltr">%s</div>'
                    % (cls, esc(lab), esc(r["cat_ar"]), r["causes"], html.escape(r["en"])),
                    unsafe_allow_html=True)
        if _sum:
            st.markdown('<div class="lsub">%s</div>' % esc(_sum), unsafe_allow_html=True)


def _faults_detail(r, idx):
    st.button("→ رجوع لقايمة الأعطال", key="flt_back", width="stretch", on_click=_flt_close)
    it = r["raw"] or {}
    lab, cls = COURSE_SEV.get(r["sev"], (r["sev"], ""))
    st.markdown(
        '<div class="mcard"><div class="mhead"><div>'
        '<div class="crsname">%s · %s</div><div class="lsub">%s</div></div>'
        '<span class="chip %s">%s</span></div>'
        '<div class="rowchip"><span class="chip">%s</span><span class="chip">%d سبب</span></div>'
        '<div class="crssum">%s</div></div>'
        % (esc(r["code"]), esc(r["ar"]), esc(r["en"]), cls, esc(lab), esc(r["cat_ar"]),
           r["causes"], esc(it.get("summary_ar"))), unsafe_allow_html=True)
    _al = txt(it.get("aliases_ar"))
    if _al:
        st.markdown('<div class="extfoot">بيتسمى كمان: %s</div>' % esc(_al), unsafe_allow_html=True)
    _crs_gallery(it.get("images"))
    groups = {}
    for c in (it.get("causes") or []):
        groups.setdefault(str(c.get("factor_key") or ""), []).append(c)
    order = [k for k in COURSE_6M if k in groups] + [k for k in groups if k not in COURSE_6M]
    if order:
        st.markdown('<div class="sec">الأسباب والحلول — على 6M</div>', unsafe_allow_html=True)
    for fk in order:
        _g = groups[fk]
        _t = txt(_g[0].get("factor_ar")) or idx["factors"].get(fk) or fk
        _parts = []
        for _i, c in enumerate(_g, 1):
            _parts.append('<div class="crscause"><div class="crsc-t">%d. %s</div>'
                          '<div class="crsc-s"><b>الحل:</b> %s</div></div>'
                          % (_i, esc(c.get("cause_ar")), esc(c.get("solution_ar"))))
        st.markdown('<div class="crsgrp">%s</div>%s' % (esc(_t), "".join(_parts)),
                    unsafe_allow_html=True)
    checks = it.get("shop_floor_checks_ar") or []
    if checks:
        st.markdown('<div class="sec">فحوصات على أرض المصنع</div>%s' % _crs_ul(checks),
                    unsafe_allow_html=True)
    srcs = [txt(s) for s in (it.get("sources") or []) if txt(s)]
    if srcs:
        st.markdown('<div class="extfoot">المصادر: %s</div>' % esc(" · ".join(srcs)),
                    unsafe_allow_html=True)


def render_faults_page(data, links, store=None):
    """صفحة الأعطال: تكتب اللي بيحصل على القطعة، تطلعلك الأسباب والحلول."""
    try:
        d = _course_data()
    except Exception:
        d = None
    if not d or not ((d.get("defects") or {}).get("items")):
        st.markdown('<div class="info">محتوى الأعطال (course_content.json) لسه مش مرفوع جنب app.py — '
                    'أول ما يترفع هتظهر هنا كل الأعطال بأسبابها وحلولها.</div>',
                    unsafe_allow_html=True)
        _course_card()
        return
    idx = _course_index(d)
    rows = idx["defects"]
    blobs = _faults_blobs(d)
    op = st.session_state.get("flt_open")
    if op and op in idx["by_id"]:
        _faults_detail(idx["by_id"][op], idx)
        return
    st.session_state.pop("flt_open", None)
    _nm = ((d.get("tests") or {}).get("failure_modes") or [])
    _extra = (" و%d عطل اختبار" % len(_nm)) if _nm else ""
    st.markdown('<div class="info">%d عيب حقن بأسبابه وحلوله%s. اكتب اللي بتشوفه على القطعة '
                'وهتلاقي السبب والحل.</div>' % (len(rows), _extra), unsafe_allow_html=True)
    q = st.text_input("ابحث عن عطل", key="flt_q", label_visibility="collapsed",
                      placeholder="اكتب اللي بيحصل — تصفيد، خطوط سودا، فقاعات، حرق…")
    cats = [("all", "كل الأنواع")] + [(k, a) for k, a in idx["cats"]]
    sevs = [("all", "كل الدرجات"), ("critical", "خطير"), ("major", "مهم"), ("cosmetic", "شكلي")]
    _cl = [a for _k, a in cats]
    _sl = [a for _k, a in sevs]
    _cc1, _cc2 = st.columns(2)
    with _cc1:
        _c = st.selectbox("النوع", _cl, index=0, key="flt_cat")
    with _cc2:
        _s = st.selectbox("الدرجة", _sl, index=0, key="flt_sev")
    ck = [k for k, a in cats if a == _c][0] if _c in _cl else "all"
    sk = [k for k, a in sevs if a == _s][0] if _s in _sl else "all"
    _words = [w for w in norm(q or "").split() if w]

    def _hit(r):
        _b = (r["blob"] or "") + " " + (blobs.get(r["id"], "") or "")
        return all(w in _b for w in _words)

    out = [r for r in rows
           if (ck == "all" or r["cat"] == ck) and (sk == "all" or r["sev"] == sk) and _hit(r)]
    st.markdown('<div class="crsmeta">%d عطل من %d%s</div>'
                % (len(out), len(rows), (" · بحث: %s" % esc(q)) if txt(q) else ""),
                unsafe_allow_html=True)
    if not out:
        st.markdown('<div class="info">مفيش عطل مطابق. جرّب كلمة أبسط زي «خطوط» أو «فقاعات»، '
                    'أو شيل الفلاتر.</div>', unsafe_allow_html=True)
    for r in out:
        _faults_row(r)
    if _nm:
        with st.expander("أعطال الاختبارات (%d)" % len(_nm)):
            st.caption("عطل بيظهر في اختبار القطعة — أسبابه وإزاي تمنعه.")
            for fm in _nm:
                _ca = [x for x in (fm.get("causesAr") or []) if txt(x)]
                _pv = [x for x in (fm.get("preventionAr") or []) if txt(x)]
                st.markdown('<div class="crsgrp">%s</div>%s%s'
                            % (esc(fm.get("nameAr")),
                               ('<div class="crsmeta">الأسباب</div>' + _crs_ul(_ca)) if _ca else "",
                               ('<div class="crsmeta">الوقاية</div>' + _crs_ul(_pv)) if _pv else ""),
                            unsafe_allow_html=True)
    _crs_diag_matrix(d)
    _crs_diag_questions(d)


def _crs_formulas(d):
    items = (d.get("formulas") or {}).get("items") or []
    if not items:
        st.markdown('<div class="info">مفيش معادلات في الملف.</div>', unsafe_allow_html=True)
        return
    for f in items:
        vs = _crs_ul(f.get("variables_ar"))
        note = txt(f.get("note_ar"))
        st.markdown(
            '<div class="mcard"><div class="mhead"><div>'
            '<div class="crsname">%s · %s</div></div><span class="chip">%s</span></div>'
            '<div class="crsf" dir="ltr">%s</div>%s'
            '<div class="crssum">%s</div>%s%s</div>'
            % (esc(f.get("num")), esc(f.get("title_ar")), esc(f.get("title_en")),
               html.escape(str(f.get("formula") or "")),
               ('<div class="crscorr">%s</div>' % esc(txt(f.get("correction_ar"))))
               if txt(f.get("correction_ar")) else "",
               esc(f.get("desc_ar")), vs,
               ('<div class="extfoot">%s</div>' % esc(note)) if note else ""),
            unsafe_allow_html=True)


def _crs_pairs(pairs):
    rows = "".join('<div class="crsmr"><span class="k">%s</span><span class="v">%s</span></div>'
                   % (esc(k), esc(v)) for k, v in pairs if txt(v))
    return '<div class="crsmg">%s</div>' % rows if rows else ""


def _crs_materials(d):
    m = d.get("materials") or {}
    grid = m.get("identification_grid") or []
    specs = m.get("processing_specs") or []
    st.markdown('<div class="sec">جدول تعريف الخامات (%d خامة)</div>' % len(grid),
                unsafe_allow_html=True)
    for x in grid:
        _t = "%s · %s" % (txt(x.get("code")), txt(x.get("name_ar")))
        with st.expander(_t):
            st.markdown(_crs_pairs([
                ("الاسم الإنجليزي", x.get("name_en")),
                ("المجموعة", COURSE_GROUP.get(str(x.get("group") or ""), txt(x.get("group")))),
                ("كود RIC", x.get("ric_code")),
                ("الكثافة", x.get("density")),
                ("الطفو", x.get("float_sink")),
                ("الشكل", x.get("appearance_ar")),
                ("اختبار اللهب", x.get("flame_test_ar")),
                ("اختبار الرائحة", x.get("smell_test_ar")),
                ("اختبار الخدش", x.get("scratch_test_ar")),
                ("ملاحظة كيميائية", x.get("chemical_note_ar")),
                ("أهم الخواص", x.get("key_properties_ar")),
                ("الاستخدامات", x.get("applications_ar")),
            ]), unsafe_allow_html=True)
    st.markdown('<div class="sec">جدول التشغيل والانكماش (%d خامة)</div>' % len(specs),
                unsafe_allow_html=True)

    def _rng(v):
        if isinstance(v, list) and len(v) == 2:
            return "%s – %s" % (txt(v[0]), txt(v[1]))
        return txt(v)
    for x in specs:
        st.markdown('<div class="mcard"><div class="crsname">%s</div>%s</div>'
                    % (esc(x.get("name_ar")), _crs_pairs([
                        ("الكثافة النوعية", x.get("specific_gravity")),
                        ("التجفيف", x.get("drying_c")),
                        ("حرارة القالب", ("%s °F" % _rng(x.get("mold_temp_f"))) if _rng(x.get("mold_temp_f")) else ""),
                        ("حرارة المصهور", ("%s °F" % _rng(x.get("melt_temp_f"))) if _rng(x.get("melt_temp_f")) else ""),
                        ("الانكماش", x.get("shrinkage")),
                    ])), unsafe_allow_html=True)
    fams = m.get("polymer_families") or []
    if fams:
        with st.expander("عائلات البوليمر (%d)" % len(fams)):
            for f in fams:
                st.markdown('<div class="crsgrp">%s</div>' % esc(f.get("nameAr")),
                            unsafe_allow_html=True)
                st.markdown(_crs_pairs([("الوصف", f.get("taglineAr")),
                                        ("السلوك", f.get("behaviorAr")),
                                        ("قابل للتدوير", f.get("recyclableAr")),
                                        ("ملاحظات حقن", f.get("moldingNotesAr")),
                                        ("أمثلة", f.get("examplesAr"))]), unsafe_allow_html=True)
    adds = m.get("additives") or []
    if adds:
        with st.expander("الإضافات (%d)" % len(adds)):
            for a in adds:
                st.markdown('<div class="crsgrp">%s · %s</div>'
                            % (esc(a.get("order")), esc(a.get("nameAr"))), unsafe_allow_html=True)
                st.markdown(_crs_pairs([("الجرعة المعتادة", a.get("typicalDosage")),
                                        ("الغرض", a.get("purposeAr")),
                                        ("أمثلة", a.get("examplesAr")),
                                        ("أثره على الحقن", a.get("moldingImpactAr")),
                                        ("خطر عيوب", a.get("defectRiskAr"))]), unsafe_allow_html=True)


def _crs_machine(d):
    m = d.get("machine") or {}
    for u in (m.get("units") or []):
        with st.expander("%s · %s" % (txt(u.get("code")), txt(u.get("title_ar")))):
            st.markdown('<div class="crssum">%s</div>%s'
                        % (esc(u.get("overview_ar")), _crs_ul(u.get("checks_ar"))),
                        unsafe_allow_html=True)
            parts = u.get("parts") or []
            if parts:
                st.markdown('<div class="crsgrp">%s</div>' % esc(u.get("parts_title_ar")),
                            unsafe_allow_html=True)
                for p in parts:
                    st.markdown('<div class="crscause"><div class="crsc-t">%s. %s</div>'
                                '<div class="crsc-s">%s</div></div>'
                                % (esc(p.get("number")), esc(p.get("nameAr")),
                                   esc(p.get("descAr"))), unsafe_allow_html=True)
            safety = u.get("safety_notes_ar") or []
            if safety:
                st.markdown('<div class="crsgrp">سلامة</div>%s' % _crs_ul(safety),
                            unsafe_allow_html=True)
    steps = m.get("cycle_steps") or []
    if steps:
        with st.expander("دورة الحقن خطوة بخطوة (%d)" % len(steps)):
            for s in steps:
                st.markdown('<div class="crscause"><div class="crsc-t">%s. %s</div>'
                            '<div class="crsc-s">%s</div>%s</div>'
                            % (esc(s.get("step")), esc(s.get("titleAr")), esc(s.get("summaryAr")),
                               _crs_ul(s.get("bulletsAr"))), unsafe_allow_html=True)
    screws = m.get("screw_types") or []
    if screws:
        with st.expander("أنواع المسامير (%d)" % len(screws)):
            for s in screws:
                st.markdown('<div class="crsgrp">%s · %s</div>' % (esc(s.get("number")),
                                                                  esc(s.get("nameAr"))),
                            unsafe_allow_html=True)
                st.markdown(_crs_kv([("نسبة الضغط", s.get("cr")), ("الاستخدام", s.get("useAr")),
                                     ("تطبيقات", s.get("applicationsAr")),
                                     ("سرعة الدورة", s.get("cycleSpeedAr"))]), unsafe_allow_html=True)
    drive = m.get("drive_comparison") or []
    if drive:
        with st.expander("هيدروليك / كهرباء / هايبرد (%d)" % len(drive)):
            rows = [[txt(x.get("criterionAr")), txt(x.get("hydraulicAr")),
                     txt(x.get("electricAr")), txt(x.get("hybridAr"))] for x in drive]
            st.markdown(_crs_table(["المعيار", "هيدروليك", "كهرباء", "هايبرد"], rows),
                        unsafe_allow_html=True)
    wc = m.get("weight_classes") or []
    if wc:
        with st.expander("فئات وزن القطعة (%d)" % len(wc)):
            rows = [[txt(x.get("rangeLabelAr")), txt(x.get("nameAr")), txt(x.get("typicalResin")),
                     txt(x.get("approxDimAr")), txt(x.get("wallMm")),
                     txt(x.get("exampleListAr"))] for x in wc]
            st.markdown(_crs_table(["الوزن", "المنتج", "الخامة", "المقاس", "السماكة", "أمثلة"],
                                   rows), unsafe_allow_html=True)
    _hs = (m.get("hotspot_coordinates") or {}).get("parts") or []
    if _hs:
        with st.expander("إحداثيات أجزاء الماكينة على الصورة (%d جزء)" % len(_hs)):
            st.caption("كل جزء ورقمه وموضعه على صورة الماكينة بالنسبة المئوية (px/py) وموضع التسمية (bx/by).")
            _units = {str(u.get("id")): txt(u.get("title_ar")) for u in (m.get("units") or [])}
            rows = [[txt(p.get("labelNum")), _units.get(str(p.get("unitId")), txt(p.get("unitId"))),
                     "%s%% / %s%%" % (txt(p.get("px")), txt(p.get("py"))),
                     "%s%% / %s%%" % (txt(p.get("bx")), txt(p.get("by"))),
                     str(len(p.get("spots") or []))] for p in _hs]
            st.markdown(_crs_table(["رقم الجزء", "الوحدة", "الموضع px/py", "التسمية bx/by", "عدد المناطق"],
                                   rows, ltr=(0, 2, 3, 4)), unsafe_allow_html=True)
    _crs_ref_boards(m.get("reference_boards") or [], "لوحات مرجعية — الماكينة")
    tn = m.get("tonnage_table") or []
    if tn:
        with st.expander("جدول أطنان الماكينات (%d)" % len(tn)):
            rows = [[txt(x.get("tonnage")), txt(x.get("maxShotGramsPS")),
                     txt(x.get("screwDiameterMm")), txt(x.get("tieBarSpacingMm")),
                     txt(x.get("moldHeightMinMm")), txt(x.get("moldHeightMaxMm")),
                     txt(x.get("maxOpeningStrokeMm")), txt(x.get("estPowerKw"))] for x in tn]
            st.markdown(_crs_table(["طن", "أقصى حقنة (PS) جم", "قطر المسمار مم", "بين الأعمدة مم",
                                    "أقل ارتفاع قالب", "أقصى ارتفاع قالب", "أقصى مشوار فتح",
                                    "قدرة تقريبية kW"], rows, ltr=(0, 1, 2, 3, 4, 5, 6, 7)),
                        unsafe_allow_html=True)


def _crs_aux(d):
    a = d.get("auxiliaries") or {}
    items = a.get("items") or []
    for it in items:
        with st.expander("%s · %s" % (txt(it.get("order")), txt(it.get("titleAr")))):
            st.markdown('<div class="crssum">%s</div>' % esc(it.get("definitionAr")),
                        unsafe_allow_html=True)
            if txt(it.get("zoneAr")):
                st.markdown('<div class="crsmeta">المكان: %s</div>' % esc(it.get("zoneAr")),
                            unsafe_allow_html=True)
            for tb in ([it.get("typesTable")] + list(it.get("extraTables") or [])):
                if not tb:
                    continue
                cols = [txt(c) for c in (tb.get("columnsAr") or [])]
                rows = [[txt(v) for v in (r.get("ar") or [])] for r in (tb.get("rows") or [])]
                st.markdown('<div class="crsgrp">%s</div>' % esc(tb.get("titleAr")),
                            unsafe_allow_html=True)
                st.markdown(_crs_table(cols, rows), unsafe_allow_html=True)
            comps = it.get("components") or []
            if comps:
                st.markdown('<div class="crsgrp">المكوّنات</div>', unsafe_allow_html=True)
                for c in comps:
                    if isinstance(c, dict):
                        st.markdown('<div class="crscause"><div class="crsc-t">%s</div>'
                                    '<div class="crsc-s">%s</div></div>'
                                    % (esc(c.get("nameAr") or c.get("titleAr")),
                                       esc(c.get("descAr") or c.get("roleAr"))),
                                    unsafe_allow_html=True)
            if it.get("sequenceStepsAr"):
                st.markdown('<div class="crsgrp">%s</div>%s'
                            % (esc(it.get("sequenceTitleAr")), _crs_ul(it.get("sequenceStepsAr"))),
                            unsafe_allow_html=True)
            dg = it.get("diagnosticsTable") or {}
            if dg:
                st.markdown('<div class="crsgrp">%s</div>' % esc(dg.get("titleAr")),
                            unsafe_allow_html=True)
                st.markdown(_crs_table([txt(c) for c in (dg.get("columnsAr") or [])],
                                       [[txt(v) for v in (r.get("ar") or [])]
                                        for r in (dg.get("rows") or [])]), unsafe_allow_html=True)
            if it.get("safetyPointsAr"):
                st.markdown('<div class="crsgrp">%s</div>%s'
                            % (esc(it.get("safetyTitleAr")), _crs_ul(it.get("safetyPointsAr"))),
                            unsafe_allow_html=True)
            cn = it.get("closingNote") or {}
            if cn:
                st.markdown('<div class="crsgrp">%s</div><div class="crssum">%s</div>'
                            % (esc(cn.get("titleAr")), esc(cn.get("textAr"))),
                            unsafe_allow_html=True)
    st_sum = a.get("summary_table") or []
    if st_sum:
        st.markdown('<div class="sec">ملخص المعدات المساعدة</div>', unsafe_allow_html=True)
        st.markdown(_crs_table(["المعدة", "الدور", "أهم خطر"],
                               [[txt(x.get("nameAr")), txt(x.get("roleAr")),
                                 txt(x.get("mainRiskAr"))] for x in st_sum]),
                    unsafe_allow_html=True)
    gl = a.get("glossary") or []
    if gl:
        with st.expander("مصطلحات (%d)" % len(gl)):
            st.markdown(_crs_table(["المصطلح", "المعنى"],
                                   [[txt(x.get("term")), txt(x.get("ar"))] for x in gl],
                                   ltr=(0,)), unsafe_allow_html=True)


def _crs_molds(d):
    m = d.get("molds") or {}
    for cat in (m.get("categories") or []):
        st.markdown('<div class="sec">%s</div>' % esc(cat.get("titleAr")), unsafe_allow_html=True)
        for it in (cat.get("items") or []):
            pts = _crs_ul(it.get("pointsAr"))
            st.markdown('<div class="mcard"><div class="mhead"><div>'
                        '<div class="crsname">%s · %s</div><div class="lsub">%s</div></div></div>%s</div>'
                        % (esc(it.get("num")), esc(it.get("nameAr")), esc(it.get("nameEn")), pts),
                        unsafe_allow_html=True)
    gates = m.get("gates") or []
    if gates:
        st.markdown('<div class="sec">البوابات (%d)</div>' % len(gates), unsafe_allow_html=True)
        for g in gates:
            with st.expander("%s · %s" % (txt(g.get("num")), txt(g.get("nameAr")))):
                st.markdown('<div class="crssum">%s</div>' % esc(g.get("taglineAr")),
                            unsafe_allow_html=True)
                st.markdown(_crs_kv([("المقاس", g.get("sizeRange")),
                                     ("الفصل", g.get("degatingAr")),
                                     ("الأثر", g.get("vestigeAr")),
                                     ("نوع الاسطمبة", g.get("moldTypeAr")),
                                     ("خامات", g.get("materials")),
                                     ("تطبيقات", g.get("applicationsAr")),
                                     ("شرح", g.get("summaryAr")),
                                     ("قاعدة تصميم", g.get("designRuleAr")),
                                     ("خطر عيوب", g.get("defectRiskAr"))]), unsafe_allow_html=True)
                if g.get("advantagesAr"):
                    st.markdown('<div class="crsgrp">مميزات</div>%s' % _crs_ul(g.get("advantagesAr")),
                                unsafe_allow_html=True)
                if g.get("limitationsAr"):
                    st.markdown('<div class="crsgrp">حدود</div>%s' % _crs_ul(g.get("limitationsAr")),
                                unsafe_allow_html=True)
    plate = m.get("plate_system") or []
    if plate:
        with st.expander("نظام الألواح (%d)" % len(plate)):
            for p in plate:
                st.markdown('<div class="crscause"><div class="crsc-t">%s. %s</div>'
                            '<div class="crsc-s">%s</div><div class="crsmeta">%s</div></div>'
                            % (esc(p.get("num")), esc(p.get("titleAr")), esc(p.get("descAr")),
                               esc(p.get("partsAr"))), unsafe_allow_html=True)
    steel = m.get("steel_grades") or []
    if steel:
        with st.expander("درجات صلب الاسطمبات (%d)" % len(steel)):
            st.markdown(_crs_table(["الدرجة", "الصلادة", "النوع", "الاستخدام"],
                                   [[txt(x.get("grade")), txt(x.get("hardness")),
                                     txt(x.get("typeAr")), txt(x.get("useAr"))] for x in steel],
                                   ltr=(0, 1)), unsafe_allow_html=True)
    _crs_ref_boards(m.get("reference_boards") or [], "لوحات مرجعية — الاسطمبات")
    comp = m.get("comparison") or []
    if comp:
        with st.expander("مقارنة لوحين / تلاتة / هوت رانر (%d)" % len(comp)):
            st.markdown(_crs_table(["المعيار", "لوحين", "تلاتة", "هوت رانر"],
                                   [[txt(x.get("criterionAr")), txt(x.get("twoPlateAr")),
                                     txt(x.get("threePlateAr")), txt(x.get("hotRunnerAr"))]
                                    for x in comp]), unsafe_allow_html=True)


def _crs_tests(d):
    t = d.get("tests") or {}
    types = t.get("test_types") or []
    for x in types:
        with st.expander("%s · %s" % (txt(x.get("num")), txt(x.get("nameAr")))):
            st.markdown('<div class="crssum">%s</div>' % esc(x.get("summaryAr")),
                        unsafe_allow_html=True)
            st.markdown(_crs_kv([("المواصفة", x.get("standard")),
                                 ("المؤشر المقاس", x.get("keyMetric")),
                                 ("العينة", x.get("specimenAr")),
                                 ("معيار القبول", x.get("criteriaAr"))]), unsafe_allow_html=True)
            steps = x.get("stepsAr") or []
            if steps:
                st.markdown('<div class="crsgrp">الخطوات</div>', unsafe_allow_html=True)
                for i, s in enumerate(steps, 1):
                    st.markdown('<div class="crscause"><div class="crsc-t">%d. %s</div>'
                                '<div class="crsc-s">%s</div></div>'
                                % (i, esc(s.get("title")), esc(s.get("desc"))),
                                unsafe_allow_html=True)
    modes = t.get("failure_modes") or []
    if modes:
        st.markdown('<div class="sec">أنماط الفشل (%d)</div>' % len(modes), unsafe_allow_html=True)
        for f in modes:
            with st.expander(txt(f.get("nameAr")) or txt(f.get("nameEn"))):
                st.markdown('<div class="crsgrp">الأسباب</div>%s'
                            '<div class="crsgrp">الوقاية</div>%s'
                            % (_crs_ul(f.get("causesAr")), _crs_ul(f.get("preventionAr"))),
                            unsafe_allow_html=True)
    if txt(t.get("video_note")):
        st.markdown('<div class="extfoot">%s</div>' % esc(t.get("video_note")),
                    unsafe_allow_html=True)


def _course_section():
    """«كورس مصنع الحقن» — أول حاجة في صفحة تعليمات التشغيل."""
    try:
        d = _course_data()
    except Exception:
        d = None
    if not d:
        _course_card()
        st.markdown('<div class="info">محتوى الكورس (course_content.json) لسه مش مرفوع جنب '
                    'app.py — الكارت فوق بيفتح الكورس الأصلي لحد ما الملف يترفع.</div>',
                    unsafe_allow_html=True)
        return
    try:
        _course_head(d)
        _course_tabs(d)
    except Exception:
        _course_card()
        st.markdown('<div class="info">محتوى الكورس مش ظاهر دلوقتي — الكارت فوق بيفتح '
                    'الكورس الأصلي.</div>', unsafe_allow_html=True)


def _menu_op_sops(data, links):
    """تعليمات التشغيل: SOP تشغيل لكل نوع ماكينة + الجداول العامة Word/PDF."""
    _course_section()
    eq = [x for x in data.get("sops", []) if " — تشغيل" in str(x.get("sheet", ""))]
    st.markdown('<div class="sec">تعليمات التشغيل لكل ماكينة</div>', unsafe_allow_html=True)
    if eq:
        for i, x in enumerate(eq):
            row_act(" %s — %d خطوة" % (x.get("label") or x["sheet"], len(x.get("steps") or [])),
                    "sop", x["sheet"], "ops_%d" % i, x)
    else:
        st.markdown('<div class="info">مفيش SOP تشغيل مسجل لسه.</div>', unsafe_allow_html=True)
    gf = _find_file("Injection_Moulding_Tables_Guide")
    if gf is not None:
        st.markdown('<div class="sec">جداول كتاب الحقن (Excel)</div>', unsafe_allow_html=True)
        st.caption("فهرس جداول كتاب Injection Moulding — دوس على الشيت تشوفه.")
        meta = _file_meta(gf["path"], gf["size"], gf["mtime"])
        cur = st.session_state.get("guide_sheet")
        if cur and any(m["name"] == cur for m in meta):
            st.button("→ رجوع لشيتات الملف", key="gd_back", width="stretch",
                      on_click=lambda: st.session_state.update({"guide_sheet": None}))
            _file_sheet_view(gf, cur, group=False, key_prefix="gd_")
        else:
            for i, m in enumerate(meta):
                st.button("%s — %d صف" % (m["name"], m["rows"]), key="gd_s_%d" % i, width="stretch",
                          on_click=lambda n=m["name"]: st.session_state.update({"guide_sheet": n}))
    docs = [f for f in doc_files()]
    _own = [f for f in docs if _op_pdf_own(f["name"])]
    _gen = [f for f in docs if not _op_pdf_own(f["name"])]
    if _own:
        st.markdown('<div class="sec">ملفات تعليمات التشغيل (PDF)</div>', unsafe_allow_html=True)
        for i, f in enumerate(_own):
            nav_button("%s" % disp_name(f["name"]), "doc", f["path"], "opdoc_%d" % i)
    st.markdown('<div class="sec">جداول عامة (Word / PDF)</div>', unsafe_allow_html=True)
    if _gen:
        for i, f in enumerate(_gen):
            nav_button("%s" % disp_name(f["name"]), "doc", f["path"], "docb_%d" % i)
    else:
        st.markdown('<div class="info">مفيش ملفات Word أو PDF في الريبو لسه.</div>',
                    unsafe_allow_html=True)


def _menu_maint_sops(data, links):
    """تعليمات الصيانة: SOP صيانة لكل نوع ماكينة + التزييت."""
    mt = [x for x in data.get("sops", []) if norm(x.get("sheet", "")).startswith(norm("MAINTENANCE "))]
    lb = [x for x in data.get("sops", []) if norm(x.get("sheet", "")).startswith(norm("LUBRICATION "))
          or norm(x.get("sheet", "")) == norm("SOP LUBRICATION")]
    st.markdown('<div class="sec">صيانة لكل نوع ماكينة</div>', unsafe_allow_html=True)
    if mt:
        for i, x in enumerate(mt):
            row_act(" %s — %d خطوة" % (x.get("label") or x["sheet"], len(x.get("steps") or [])),
                    "sop", x["sheet"], "mts_%d" % i, x)
    else:
        st.markdown('<div class="info">مفيش SOP صيانة مسجل لسه.</div>', unsafe_allow_html=True)
    st.markdown('<div class="sec">التزييت</div>', unsafe_allow_html=True)
    if lb:
        for i, x in enumerate(lb):
            row_act(" %s — %d خطوة" % (x.get("label") or x["sheet"], len(x.get("steps") or [])),
                    "sop", x["sheet"], "lbs_%d" % i, x)
    else:
        st.markdown('<div class="info">مفيش تزييت مسجل لسه.</div>', unsafe_allow_html=True)


def _menu_catalog(data, links):
    """الكتالوج: المانيوالز (Word / PDF) اللي في فولدر التطبيق."""
    st.markdown('<div class="sec">الكتالوج</div>', unsafe_allow_html=True)
    docs = [f for f in doc_files()]
    if docs:
        for i, f in enumerate(docs):
            nav_button("%s" % disp_name(f["name"]), "doc", f["path"], "catb_%d" % i)
    else:
        st.markdown('<div class="info">المكان ده جاهز للمانيوالز. أول ما ترفع أي ملف PDF أو Word '
                    'في فولدر التطبيق هيظهر هنا تلقائيًا مع تعليمات التشغيل.</div>',
                    unsafe_allow_html=True)


def _find_file(label):
    want = norm(label)
    for f in repo_files():
        if norm(file_label(f["name"])) == want or norm(f["name"]) == want:
            return f
    return None


def _menu_walk(path):
    node = {"children": MENU}
    for label in path:
        nxt = next((c for c in node.get("children", []) if c["label"] == label), None)
        if nxt is None:
            break
        node = nxt
    return node


def _menu_push(label):
    st.session_state["m_path"] = list(st.session_state.get("m_path") or []) + [label]
    st.session_state.pop("f_sheet", None)


def _menu_pop():
    st.session_state["m_path"] = list(st.session_state.get("m_path") or [])[:-1]
    st.session_state.pop("f_sheet", None)


def view_menu(data, links):
    path = st.session_state.get("m_path") or []
    node = _menu_walk(path)
    if path:
        st.button("→ رجوع", key="m_back", width="stretch", on_click=_menu_pop)
        st.caption(" / ".join(path))
    if node.get("kind"):
        _menu_leaf(data, links, node)
        return
    st.markdown('<div class="sec">القوايم</div>', unsafe_allow_html=True)
    for i, child in enumerate(node.get("children", [])):
        st.button(child["label"], key="m_btn_%d_%s" % (i, child["label"][:12]), width="stretch",
                  on_click=_menu_push, args=(child["label"],))


def _menu_leaf(data, links, node):
    kind = node.get("kind")
    st.markdown('<div class="rec-title">%s</div>' % esc(node["label"]), unsafe_allow_html=True)
    if kind == "faults_page":
        render_faults_page(data, links)
        return
    if kind == "qr_page":
        render_qr_page(data, links, get_store())
        return
    if kind == "files":
        view_files(data, links)
        return
    if kind == "deleted":
        render_deleted(data, links)
        return
    if kind == "sopfile":
        _sf = _find_file(node.get("file", ""))
        if _sf is None:
            st.markdown('<div class="info">الملف <b dir="ltr">%s.xlsx</b> مش موجود في الريبو لسه.</div>'
                        % esc(node.get("file", "")), unsafe_allow_html=True)
            return
        render_sop_file_page(_sf, node.get("label", ""))
        return
    if kind == "lub":
        rows = [x for x in data.get("sops", []) if norm(x["sheet"]).startswith(norm("LUBRICATION "))]
        if not rows:
            st.markdown('<div class="info">مفيش ملف LUBRICATION مقروء لسه.</div>', unsafe_allow_html=True)
            return
        st.caption("كل ماركة ليها خطواتها وصورها. الرقم اللي تحت كل ماركة هو أرقام المكن اللي بتنطبق عليه.")
        lq = st.text_input("دوّر برقم الماكينة", key="lub_q", placeholder="اكتب رقم ماكينة — مثال: IN 34",
                           label_visibility="collapsed")
        shown = rows
        if lq.strip():
            qn = norm(lq)
            shown = [x for x in rows
                     if any(qn in norm(m) or norm(m) in qn for m in x.get("machines", []))]
            if not shown:
                st.markdown('<div class="info">مفيش تزييت مسجل للماكينة <b>%s</b>.</div>' % esc(lq),
                            unsafe_allow_html=True)
                return
            st.caption("التزييت اللي بينطبق على %s: %s" % (lq.strip(), "، ".join(x.get("label", "") for x in shown)))
        for i, x in enumerate(shown):
            st.button("\u2067%s\u2069 · \u2066%s\u2069" % (x.get("label", x["sheet"]), x.get("applies_to", "")),
                      key="lub_btn_%d" % i, width="stretch",
                      on_click=go, args=("sop", x["sheet"]))
        return
    if kind == "entry":
        # بندخل على الفورم على طول من غير دوسة زيادة
        if not st.session_state.get("page"):
            st.session_state["page"] = "entry"
            st.rerun()
        return
    if kind == "machines":
        _menu_machines(data, links, node)
        return
    if kind == "lub_service":
        _menu_lub_service(data, links)
        return
    if kind == "checklists":
        _menu_checklists(data, links)
        return
    if kind == "molds_menu":
        _menu_molds(data, links)
        return
    if kind == "read_help":
        _menu_read_help(data, links)
        return
    if kind == "machine_sops":
        _menu_machine_sops(data, links)
        return
    if kind == "op_sops":
        _menu_op_sops(data, links)
        return
    if kind == "maint_sops":
        _menu_maint_sops(data, links)
        return
    if kind == "catalog":
        _menu_catalog(data, links)
        return
    if kind == "tech_data":
        _menu_tech_data(data, links)
        return
    if kind == "sop_page":
        s_ = next((x for x in data.get("sops", []) if norm(x["sheet"]) == norm(node.get("sheet", ""))), None)
        if s_:
            render_sop(data, s_)
            return
        else:
            st.markdown('<div class="info">الـSOP ده مش موجود لسه.</div>', unsafe_allow_html=True)
        return
    if kind == "settings_client":
        view_settings_by_client(data, links)
        return
    if kind == "materials_client":
        view_resins(data, links)
        return
    if kind == "parts_client":
        view_parts(data, links)
        return
    if kind == "mixes":
        view_mixes(data, links)
        return
    if kind == "settings":
        st.button("افتح إعدادات التشغيل", key="m_settings", width="stretch",
                  on_click=lambda: st.session_state.update({"page": ""}))
        view_settings(data, links)
        return
    f = _find_file(node.get("file", ""))
    if f is None:
        st.markdown('<div class="info">الملف <b dir="ltr">%s.xlsx</b> مش موجود في الريبو لسه.</div>'
                    % esc(node.get("file", "")), unsafe_allow_html=True)
        return
    sheets = node.get("sheets")
    if sheets:
        cur = st.session_state.get("f_sheet")
        if cur not in sheets:
            for i, sh in enumerate(sheets):
                st.button(sh, key="m_sh_%d" % i, width="stretch",
                          on_click=lambda n=sh: st.session_state.update({"f_sheet": n}))
            return
        st.button("→ رجوع للقايمة", key="m_sh_back", width="stretch",
                  on_click=lambda: st.session_state.update({"f_sheet": None}))
        _file_sheet_view(f, cur, group=False, row_photos=True)
        return
    _file_sheet_view(f, node.get("sheet", ""), subheader=node.get("subheader", False),
                     group=node.get("group", True), gallery=node.get("gallery", False),
                     row_photos=node.get("row_photos", False))


@st.cache_data(ttl=300, show_spinner=False)
def _reg_gaps(sheet_molds, sheet_resins, setup_molds, setup_mats):
    """الفجوات بين التسجيل والشيتات — بتتحسب مرة وتتخزن."""
    sm, sr = set(sheet_molds), set(sheet_resins)
    um, ur = set(setup_molds), set(setup_mats)
    return {
        "molds_in_setups_not_sheet": sorted(um - sm),
        "molds_in_sheet_no_setup": sorted(sm - um),
        "mats_in_setups_not_sheet": sorted(ur - sr),
        "mats_in_sheet_no_setup": sorted(sr - ur),
    }


def _sop_steps_view(f, sheet):
    """خطوات شيت SOP: رقم + نص + الأداة + الزمن + صورة الخطوة."""
    import openpyxl

    rows, step_col, tool_col, time_col, hdr = [], None, None, None, None
    try:
        wb = openpyxl.load_workbook(f["path"], data_only=True)
        ws = wb[sheet]
        for r in range(1, min(ws.max_row or 1, 25) + 1):
            for c in range(1, min(ws.max_column or 1, 25) + 1):
                v = norm(txt(ws.cell(r, c).value))
                if not v:
                    continue
                if step_col is None and "خطوات" in v:
                    step_col, hdr = c, r
                if tool_col is None and "اداه" in v:
                    tool_col = c
                if time_col is None and "زمن" in v:
                    time_col = c
        if step_col:
            _head_words = {"الخطوات", "الصور", "الاداه", "الأداة", "الزمن"}
            for r in range(hdr + 1, ws.max_row + 1):
                t = txt(ws.cell(r, step_col).value)
                if not t or t.strip() in _head_words:
                    continue
                seq = ""
                try:
                    _v = txt(ws.cell(r, step_col + 1).value)
                    if _v and re.match(r"^\d{1,3}$", _v):
                        seq = _v
                except Exception:
                    seq = ""
                rows.append((r, t, txt(ws.cell(r, tool_col).value) if tool_col else "",
                             txt(ws.cell(r, time_col).value) if time_col else "", seq))
        wb.close()
    except Exception as _e:
        st.markdown('<div class="info">مقدرتش أقرا الشيت (%s).</div>' % esc(type(_e).__name__), unsafe_allow_html=True)
        return
    imgs = sheet_images(f["path"], f["size"], f["mtime"], sheet)
    if not rows:
        st.markdown('<div class="info">الشيت مفيهوش عمود «الخطوات» — بيتعرض كجدول وصور.</div>',
                    unsafe_allow_html=True)
        _file_sheet_view(f, sheet, group=False, photos=True, key_prefix="sf_")
        return
    st.caption("%d خطوة · %d صورة" % (len(rows), sum(len(v) for v in imgs.values())))
    used = set()
    for i, (r, t, tool, tm, seq) in enumerate(rows, 1):
        top = ['<span class="step-no">%s</span>' % esc(seq or i)]
        if tm:
            top.append('<span class="step-time">%s</span>' % esc(tm))
        if tool:
            top.append('<span class="step-time">%s</span>' % esc(tool))
        st.markdown('<div class="step"><div class="top">%s</div><div class="tx">%s</div></div>'
                    % ("".join(top), esc(t)), unsafe_allow_html=True)
        for pp in imgs.get(r, []):
            used.add(r)
            full = os.path.join(ASSETS, pp)
            if os.path.exists(full):
                st.image(full, width="stretch")
    extra = [pp for rr in sorted(imgs) if rr not in used for pp in imgs[rr]]
    if extra:
        st.markdown('<div class="sec">صور الشيت الإضافية (%d)</div>' % len(extra), unsafe_allow_html=True)
        for pp in extra:
            full = os.path.join(ASSETS, pp)
            if os.path.exists(full):
                st.image(full, width="stretch")


def render_sop_file_page(f, title):
    """ملف SOP كامل: شيتاته، وكل شيت بخطواته وصوره."""
    st.markdown('<div class="sec">%s</div>' % esc(title), unsafe_allow_html=True)
    meta = _file_meta(f["path"], f["size"], f["mtime"])
    cur = st.session_state.get("sf_sheet")
    if not cur or not any(m["name"] == cur for m in meta):
        st.caption("دوس على اسم الشيت تشوف خطواته وصوره.")
        for i, m in enumerate(meta):
            _c = sheet_image_count(f["path"], f["size"], f["mtime"], m["name"])
            st.button("%s — %d صورة" % (m["name"], _c), key="sf_s_%d" % i, width="stretch",
                      on_click=lambda nm=m["name"]: st.session_state.update({"sf_sheet": nm}))
        return
    st.button("→ رجوع لشيتات الملف", key="sf_back", width="stretch",
              on_click=lambda: st.session_state.update({"sf_sheet": None}))
    st.markdown('<div class="rec-title">%s</div>' % esc(cur), unsafe_allow_html=True)
    _sop_steps_view(f, cur)


def _registration_block(data, brief=False):
    """بلوك ثابت في الصفحة الرئيسية: اللي لسه محتاج تسجيل."""
    sheet_molds, sheet_resins = [], []
    for m in data.get("molds", []):
        if m.get("source") != "تسجيل من الموبايل" and m.get("mold_code"):
            sheet_molds.append(code_key(m.get("mold_code")))
    for r in data.get("resins", []):
        if r.get("source") != "تسجيل من الموبايل" and r.get("resin_code"):
            sheet_resins.append(code_key(r.get("resin_code")))
    setup_molds = [code_key(s.get("mold_id")) for s in data.get("setups", []) if s.get("mold_id")]
    setup_mats = [code_key(s.get("material_id")) for s in data.get("setups", []) if s.get("material_id")]
    if not sheet_molds or not sheet_resins:
        missing = "شيت الاسطمبات" if not sheet_molds else "شيت الخامات"
        st.markdown('<div class="warnbox">التسجيل: %s مش محمّل، فمش بنعرض أرقام ناقصة.</div>' % missing,
                    unsafe_allow_html=True)
        return
    gaps = _reg_gaps(tuple(sorted(set(sheet_molds))), tuple(sorted(set(sheet_resins))),
                     tuple(sorted(set(setup_molds))), tuple(sorted(set(setup_mats))))
    rows = [("اسطمبات في شيتات الاعدادات ومش في شيت الاسطمبات", gaps["molds_in_setups_not_sheet"]),
            ("اسطمبات في شيت الاسطمبات وملهمش شيت اعدادات", gaps["molds_in_sheet_no_setup"]),
            ("خامات في شيتات الاعدادات ومش في شيت الخامات", gaps["mats_in_setups_not_sheet"]),
            ("خامات في شيت الخامات وملهمش شيت اعدادات", gaps["mats_in_sheet_no_setup"])]
    if not brief:
        st.markdown('<div class="sec">التسجيل — ناقص إيه</div>', unsafe_allow_html=True)
        st.markdown('<div class="info">%s</div>' % " · ".join(
            "%s: <b>%d</b>" % (esc(lbl), len(vals)) for lbl, vals in rows), unsafe_allow_html=True)
    with st.expander("شوف الأكواد الناقصة"):
        for lbl, vals in rows:
            st.markdown('<div class="sub">%s (%d)</div>' % (esc(lbl), len(vals)), unsafe_allow_html=True)
            if vals:
                st.caption("، ".join(vals[:60]) + (" …" if len(vals) > 60 else ""))
            else:
                st.caption("مفيش.")



# ---------------------------------------------------- shell التصميم (AI Studio)
NAV_ITEMS = [("home", "الرئيسية", "files"), ("machines", "الماكينات", "machine"),
             ("run", "التشغيل", "setup"), ("check", "الفحص", "check"),
             ("more", "المزيد", "part")]

_PAGE_T = {
    "": ("مصنع الحقن (62)", "بحث فوري واحد وعدّادات الماكينات والاسطمبات والخامات وإعدادات التشغيل."),
    "بحث": ("مصنع الحقن (62)", "بحث فوري واحد وعدّادات الماكينات والاسطمبات والخامات وإعدادات التشغيل."),
    "مكن": ("ماكينات الحقن", "المواصفات الفنية وحالة كل ماكينة."),
    "اسطمبات": ("الاسطمبات", "كل اسطمبة بكودها وعميلها وحالتها."),
    "أجزاء": ("الأجزاء", "أكواد الأجزاء والمنتجات."),
    "خامات": ("الخامات", "الخامات والماستر باتش."),
    "خلطات": ("الخلطات", "وصفات الخلط."),
    "تشغيل": ("إعدادات التشغيل", "سجل الإعدادات المحفوظة بحالة تجريبي / معتمد."),
    "فحص": ("قوايم الفحص", "نعم / تحتاج إلى صيانة لكل بند."),
    "القوايم": ("القوايم", "كل أقسام الدليل."),
    "اسأل": ("اسأل", "سؤال بلغة عادية على داتا المصنع."),
    "إضافة جزء": ("إضافة جزء", "جزء جديد أو تكملة إضافة ناقصة."),
    "إعدادات": ("الإعدادات", "تسجيل اسطمبة أو setting sheet."),
}
_PAGE_T2 = {
    "entry": ("setting sheet جديد", "خطوات الإعداد — الحفظ تجريبي لحد الاعتماد."),
    "newmold": ("تسجيل اسطمبة جديدة", "بيانات الاسطمبة الجديدة."),
    "newpart": ("إضافة جزء", "جزء جديد بالعميل والاسطمبة والخامة."),
    "resume": ("تكملة إضافة", "كل العمليات الناقصة في مكان واحد."),
    "newmaterial": ("إضافة خامة", "خامة جديدة بالكود والنوع."),
    "qr": ("طباعة QR", "استيكرات QR لكل ماكينة واسطمبة."),
    "moldspecs": ("مواصفات الاسطمبة", "المواصفات الفنية للاسطمبة."),
    "print": ("طباعة", "معاينة الطباعة."),
    "faults": ("الأعطال", "اكتب اللي بيحصل على القطعة واعرف السبب والحل."),
}


def _page_title(page, sec, rec):
    if rec:
        _k = {"machine": "ماكينة", "mold": "اسطمبة", "part": "جزء", "setup": "إعداد تشغيل",
              "resin": "خامة", "mix": "خلطة", "sop": "SOP"}
        _kd = (rec or {}).get("kind")
        if _kd == "deleted":
            return ("الإعدادات المحذوفة", "دي إعدادات اتشالت من التطبيق — ترجّعها من هنا.")
        if _kd == "file":
            return ("ملف", "شيتات الملف وأعمدته.")
        return ("%s %s" % (_k.get(_kd, "سجل"), (rec or {}).get("key") or ""),
                "كل تفاصيل السجل في صفحة واحدة.")
    if page and page in _PAGE_T2:
        return _PAGE_T2[page]
    return _PAGE_T.get(sec or "", _PAGE_T[""])


def _nav_active(page, sec, rec):
    if rec:
        return ""
    if page:
        if page == "faults":
            return "more"
        if page in ("entry", "newmold", "newpart", "resume", "newmaterial", "qr"):
            return "run"
        return ""
    if sec == "فحص":
        return "check"
    if sec == "تشغيل":
        return "run"
    if sec == "مكن":
        return "machines"
    if sec in ("القوايم", "اسطمبات", "أجزاء", "خامات", "خلطات", "اسأل", "إضافة جزء", "إعدادات"):
        return "more"
    return "home"


def resin_key(r):
    """مفتاح سجل الخامة: mix_code لو موجود، وإلا resin_code."""
    r = r or {}
    return txt(r.get("mix_code", "")).strip() or txt(r.get("resin_code", "")).strip()


def _qurl(v):
    import urllib.parse
    return urllib.parse.quote(str(v or ""), safe="")


HOME_MAP_B64 = (
    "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"
    "xamqnweXiVEYha9v7MdCW2hMWsISMBBUAopHhgqI+iqwa9VwuEi6TpM+W4XZMl1bzqz+2Wokk+015ic11iMQ5zxnLgaffUnnSiJr6E/Jj/yHev4a3/Z189V9"
    "D/kyNrFgvDhB2LnICT4kNjP9Irle7rrZ7zeaPgiuVcUfBrlXiewzTNRSgnNRSnWgVNRmmKCajlT20oGad9RU0EZpSlApSlAzSlM0A880NRnNKBSlKBSlKBTN"
    "KUClKGgZp1pUE0D2U61FKCaUpQKUpQKUpQM0pSgUqKZ9VAFKUoFKmo50DFDSooJpUUoJqKUoFKUoFKUoFPmpSiFRUnnzqKBUVNcTQZKpqOtTWHQpSlAzTOaj"
    "NO6gUFKmgilKUClKfNQKUpQKUpQKUpQKUpQKjNTUUCnWo+ep60CgpnNP5qAedOdM5pQKUpQKUpQKVFTQQDU1FKBSlOtApT10PKgVxpmlVmZKUpRClKYoHdUm"
    "opmqoTmoqaUEVNKUQpSlQKUoOtFwVBNCaiqHfSlKIVCxkVPOhoKbxC0hH1ppyVZ5Ky0XMLZeAyWnU80qx3jqCO8EivlPUPD/AFRpqUtidZ5S0g4S/HbU6y4P"
    "EKSD7Dg+qvtd5neK8DsE7iU5HrFdbd2aXOu3FT4fFoufyZP/AFZz7qkWa6H9zJ/6s591fbBt6z1KvaaeblfpK9prp2iejG583xQLJdPkuf8Aqzn3Vy8y3T5M"
    "uH6s591favm9Y/bK9poYC/0le007RPQ3Hm+K/Mtz+TJ/6s591PM10+TJ5/8ApnPur7TNvX+kr2mnm9f6SvaavaJ6JuI6viw2W6fJc/8AVnPuribNdPkuf+rO"
    "fhr7V8gc/SV7TTzev9JXtNO0T0NxHV8U+Zbr8lXA/wD0rn4ajzNdPkq4fqzn4a+1/IF/pK9pp5vXj4S/aanaJ6LuI6vinzLdfkq4fqrn4anzLdPku4fqrn4a"
    "+1fIHMfCV7TTyBf6SvaadonobjzfFgst1+S7h+qufhoLNdPky4fqzn4a+1PN6/0le0083r/SV7TTtE9E3EdXxZ5luZ/cyf8Aqzn4aeZLp8mXD9Vc/DX2p5C4"
    "P2yvaagw3P0le01e0T0NxHV8VG0XEK2m3Tt2M48mXnHzYqDabl8mz/1Zz8NfXq4znutjt7lc4Sz1/wB+sybe4f26vaa42ttmuaoxynDrc2OKNM55xl8UeaLo"
    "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"
    "xh09ikVySkCuRpUZkpSndRFK4ufsVa/jCL/airtVI4u/sVa/jCL/AGgq7DlmulXcj+f03PdgqM1JOedQa5s5Kd/fSlEM5qOtTXFxxLaCtaglKRklRwBUmcLh"
    "NOprBOa0te8pjiXLAOCuPHUtPtxg/RXH3ZRPiF1/VFVwna7XzO/Zbvys/ilYH3ZRM/8AcLr+qKp7sonxC6/qiqna7XzHZbvys/SsB7sovxC6/qiqe7KL8Quv"
    "6oqna7XzHZbvys/SsB7sovxC6/qiqe7KL8Quv6oqna7XzHZbvys/UVgfdjF+IXX9UVT3YxfiF0/VFU7Xa+Y7Ld6M91p31gPdjF+IXX9UVT3YxfiF1/VFU7Xa"
    "+Y7Ld6M/SsB7sovyfdv1RVPdjF+IXb9TVV7Va+Y7Nd6M/imKwPuxi/ELr+qKqPdlFH7n3b9TVTtVr5k7Nd6LBioqv+7OJ8Qu36mqnu0iD/ULt+prqdrtfMdl"
    "u/KsBqKr/u0iH9z7t+pqqRrKKf3Pu36mqrG12vmOy3flZ+lYD3ZRfk+7fqaqe7KL8Qu36mqr2u18y9mu9GfpWA92UX5Pu36mqnuxi/J92/U1U7Xa+Y7Nd6M/"
    "SsB7sYvyfdv1NVPdnCHNyFdG0jqtUNeB89Ttdr5jst35WfpXlgXOJc2BIhvofaPLck9D4HvB9Rr1Z76701RVGYcaqZpnElP5qfPUdarKajrUmooK7b/2cXX+"
    "Cs1YqrkD9nF1/grNWOvLsndq9Z/L1bVzp9I/BSlK9bylKYpmgU7qVjrxf7bYWkOXCWhntDhCMFS3D4JSMk/QKJVVFMZlkaVWDr2F1Ta78sdxFucp7vInyTfv"
    "5PXV0y49pt9VmNPCqz7vInyTfv5PXQ69ifJV/wD5PXV0ydpt9VmpVY93kT5Jv38nrp7vInyTfv5PXU0ydpt9VnqKrPu8h/JN+/k9dPd5E+Sb9/J66umTtNvq"
    "s1MVWfd3E+Sb9/J66e7uIB/km/fyeummTtNvqs2Kg9arXu8ifJN+/k9dPd5D+Sb9/J66aZO02+qy0qs+7uJ8k3/+T11Pu7i4/wAk37+T11NMnabfVZqVWfd5"
    "E+Sr9/J66e7yH8lX7+T100ydpt9VlpVZ93kT5Jv/APJ66e7yJ8k3/wDk9dXTJ2m31WalVn3eRPki/wD8nrp7u4p/ci//AMnrppk7Tb6rNSq17uYx/ci//wAn"
    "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"
    "97jT3yFb/sRWR98zR/y019i5+Gnvm6O+WmvsXPw0/reZipjve4078hW/7EVHvb6d+Q4H2QrJDiXo/wCWW/sHPw1PvlaQ+WW/sXfw1c3fM+JjPe3098hwPsRT"
    "3t9PfIcD7EVk/fL0f8st/Yufhp75mjvlpv7F38NT+r5nxMZ72+nvkOB9kKe9vp75DgfZCskeJujvlpr7Fz8NPfO0d8tNfYu/hq/1fNfiY33t9O/IcH7Knvba"
    "c+QoH2QrI++bo35bZ+xc/DT3z9G/LbP2Ln4af1fNMVMb722nM/5Ct/2Qqfe3058g2/7EVkffO0b8tNH/APYufhqPfP0b33tr7Fz8NP63mYqeD3t9OfINv+xF"
    "T73Gncf5Bt/2Ir3++do35aa+xc/DU++doz5aa+xc/DT+t5/3MVMd73GnfkK3/YioPDbTh/cKB9kKyQ4m6N+WmvsXPw1I4maOP7tNfYufhp/W8/7nxMX72unP"
    "kKB9kKe9tpz5CgfYisr75mjR+7TP2Tn4a4nifosfu4z9k5+Gn9bz/ufE5WbSFqs6yuBbYkVR5FTTQSojwzjNWRhkNpHKsNaNbabvknya3XiI++ejW7as/MlW"
    "CforPiudWrPxMTnxKnFKVlClKUFL4sDOl2v4wif2oq6d5+eqZxW/Ywz/ABhE/tRVzPX6TXSruR/P6bnuwilKVzYKUqaCKweoLjKQ5GttvWG5csn86RnsW0/C"
    "XjvPcPXWcVyBqruq3azZ9UFePtBXl2uuYoxHjOHp2WmJrzPg5t6TtOMyI6pbp+E7IWVqUfE1z9ylj+TY/sNZaprw7m38sPXvrnzSxPuVsnybH9hp7lbJ8mx/"
    "Yay2KU3Nv5YN7X80/difcpZD+5sf2GnuUsZ/cxj2VlaU3Nv5YN7X80/divcpY/kyP7Ke5Sx/Jkf2GsrQ1dzb+WDe1/NP3Yn3KWP5Mj+yp9ydj+TI/sNZSvPI"
    "uESI4w1IlMMOSV9myhxYSp1WM7Ugn0jgE4HhTc2/lg3tz5p+7x+5Ox/Jcb6tPcpYvkyN9WsCxrO72ePLn63ttusFsa7NDUlqaZG9xbhSEkBII5bDn/e9XLEW"
    "HiEuFc+IsrUtx2WjT1xbaZV2WfJ2i2MjCRlWVHvyeda3FHhTDPaK/mldfcpY/kyN9Wo9ylk+TI31aqVg1lKlcSNYQ5txbFittugzI+9KUJZStsqWsqwDggZO"
    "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"
)


def home_map_bytes():
    """صورة خريطة المصنع — جوه app.py كـbase64 (مش ملف في الريبو)."""
    try:
        return base64.b64decode(HOME_MAP_B64)
    except Exception:
        return None


def home_map_thumb_html():
    """الصورة المصغّرة جنب العنوان — بتفتح الصورة الكاملة."""
    return ('<a class="mapthumb" href="?p=home&map=1" target="_self" title="خريطة المصنع — دوس تشوفها كبيرة">'
            '<img src="data:image/jpeg;base64,%s" alt="خريطة المصنع"></a>' % HOME_MAP_B64)


def page_head(title, desc="", thumb=""):
    _t = ('<div class="phead-row">%s<div><h1 class="ptitle">%s</h1>%s</div></div>'
          % (thumb, esc(title), ('<p class="pdesc">%s</p>' % esc(desc)) if desc else "")) if thumb else (
        '<h1 class="ptitle">%s</h1>%s' % (esc(title), ('<p class="pdesc">%s</p>' % esc(desc)) if desc else ""))
    st.markdown('<div class="phead">%s</div>' % _t, unsafe_allow_html=True)


def bottom_nav(active=""):
    _parts = []
    for _pid, _lab, _ic in NAV_ITEMS:
        _cls = ' class="on"' if _pid == active else ''
        _parts.append('<a href="?p=%s"%s>%s<span>%s</span></a>' % (_pid, _cls, _svg(_ic, 20), esc(_lab)))
    st.markdown('<nav class="bnav-app" aria-label="التنقل">%s</nav>' % "".join(_parts),
                unsafe_allow_html=True)


def _set_sec(sec):
    st.session_state["sec"] = sec
    st.session_state.pop("m_path", None)
    st.session_state.pop("rec", None)


def _reg_counts(data):
    """عدد الاسطمبات والخامات الناقصة تسجيل (زي بلوك التسجيل بالظبط)."""
    sm, sr = [], []
    for m in data.get("molds", []):
        if m.get("source") != "تسجيل من الموبايل" and m.get("mold_code"):
            sm.append(code_key(m.get("mold_code")))
    for r in data.get("resins", []):
        if r.get("source") != "تسجيل من الموبايل" and r.get("resin_code"):
            sr.append(code_key(r.get("resin_code")))
    if not sm or not sr:
        return 0, 0
    um = [code_key(x.get("mold_id")) for x in data.get("setups", []) if x.get("mold_id")]
    ur = [code_key(x.get("material_id")) for x in data.get("setups", [])
          if x.get("material_id") and not _mat_unresolved(data, x)]
    g = _reg_gaps(tuple(sorted(set(sm))), tuple(sorted(set(sr))), tuple(sorted(set(um))), tuple(sorted(set(ur))))
    return (len(g["molds_in_setups_not_sheet"]) + len(g["molds_in_sheet_no_setup"]),
            len(g["mats_in_setups_not_sheet"]) + len(g["mats_in_sheet_no_setup"]))


def _home_html(data):
    mm, mt = _reg_counts(data)
    machines = data.get("machines") or []
    molds = data.get("molds") or []
    resins = data.get("resins") or []
    sets = data.get("setups") or []
    appr = len([x for x in sets if x.get("status_norm") == STATUS_OK])
    _rc = {code_key(x.get("resin_code")) for x in resins if x.get("resin_code")}
    try:
        _rc |= set(materials_by_client(data).keys())
    except Exception:
        pass
    _res_codes = len(_rc)
    halls = len({x.get("place") for x in machines if x.get("place")})
    try:
        _nf = len(((_course_data() or {}).get("defects") or {}).get("items") or [])
    except Exception:
        _nf = 0
    _out = []
    _out.append('<div class="kpis">')
    for _pid, _lab, _ic, _val, _foot in [
            ("machines", "الماكينات", "machine", str(len(machines)), ("في %d هول" % halls) if halls else "المواصفات الفنية"),
            ("more", "الاسطمبات", "mold", str(len(molds)), "%d ناقصة تسجيل" % mm),
            ("resins", "الخامات", "resin", str(_res_codes), "%d بدون ماستر باتش" % mt),
            ("run", "إعدادات التشغيل", "setup", str(appr), "معتمد من %d إعداد" % len(sets)),
            ("faults", "الأعطال", "maint", (str(_nf) if _nf else "—"), "عيب بالسبب والحل"),
            ("ask", "اسأل", "ask", "سؤال", "جواب من داتا المصنع"),
            ("newpart", "إضافة جزء", "part", "جزء جديد", "أو تكملة إضافة ناقصة")]:
        _out.append('<a class="kpi" href="?p=%s"><div class="ktop"><span>%s</span>%s</div>'
                    '<div class="kval">%s</div><div class="kfoot">%s</div></a>'
                    % (_pid, esc(_lab), _svg(_ic, 18), esc(_val), esc(_foot)))
    _out.append('</div>')
    if mm + mt:
        _out.append('<div class="alertbox"><div class="abody"><div>'
                    '<div class="atitle">تنبيه استكمال تسجيل (%d)</div>'
                    '<div class="atext">يوجد <b>%d</b> اسطمبات ناقصة التسجيل و<b>%d</b> خامات بدون ماستر باتش.</div>'
                    '</div></div><div style="display:flex;gap:8px;flex-wrap:wrap">'
                    '<a class="abtn solid" href="?p=more">الاسطمبات</a>'
                    '<a class="abtn" href="?p=more">الخامات</a></div></div>' % (mm + mt, mm, mt))
    if sets:
        _out.append('<div class="shead"><h2 class="stitle">أحدث الإعدادات</h2>'
                    '<a class="abtn" href="?p=run" style="min-height:32px">الكل</a></div><div class="elist">')
        for _x in sets[:3]:
            _sid = _x.get("setup_id") or ""
            _ok = _x.get("status_norm") == STATUS_OK
            _t1 = " · ".join([y for y in [str(_x.get("machine_id") or ""), str(_x.get("mold_id") or "")] if y])
            _t2 = " · ".join([y for y in [str(_x.get("client") or ""), str(_x.get("date") or "")] if y])
            _out.append('<a class="lrow" href="?r=setup:%s"><div><div class="ltitle" dir="ltr" style="text-align:right">%s</div>'
                        '<div class="lsub">%s</div></div><span class="chip %s">%s</span></a>'
                        % (_qurl(_sid), esc(_t1 or _sid), esc(_t2 or "—"),
                           "ok" if _ok else "warn", "معتمد" if _ok else "تجريبي"))
        _out.append('</div>')
    _out.append('<div class="shead"><h2 class="stitle">وصول سريع</h2></div><div class="qgrid">')
    for _pid, _lab, _ic in [("check", "قوايم الفحص", "check"), ("run", "إعدادات التشغيل", "setup"),
                            ("machines", "الماكينات", "machine"), ("faults", "الأعطال", "maint"),
                            ("qr", "طباعة QR", "part"), ("more", "كل الأقسام", "part")]:
        _out.append('<a class="qtile" href="?p=%s">%s<span>%s</span></a>' % (_pid, _svg(_ic, 18), esc(_lab)))
    _out.append('</div>')
    return "".join(_out)


@st.dialog("خريطة المصنع", width="large")
def home_map_dialog():
    """الصورة كاملة بعرض الشاشة + زرار قفل."""
    _b = home_map_bytes()
    if _b:
        try:
            st.image(_b, use_container_width=True)
        except TypeError:
            st.image(_b, use_column_width=True)
    else:
        st.markdown('<div class="info">الصورة مش متاحة دلوقتي.</div>', unsafe_allow_html=True)
    if st.button("اقفل الصورة", key="map_close", width="stretch", type="primary"):
        try:
            st.query_params.pop("map", None)
        except Exception:
            pass
        st.rerun()


def main():
    _NAV_SEEN.clear()
    _ROW_SEEN.clear()
    try:
        _qp = (st.query_params.get("p") or "").strip()
    except Exception:
        _qp = ""
    if _qp and _qp != st.session_state.get("_qp_p"):
        st.session_state["_qp_p"] = _qp
        st.session_state.pop("rec", None)
        try:
            st.query_params.pop("r", None)
        except Exception:
            pass
        st.session_state["page"] = ""
        if _qp == "home":
            st.session_state["sec"] = "بحث"
            st.session_state["m_path"] = []
            st.session_state["cl_sheet"] = None
        elif _qp == "machines":
            st.session_state["sec"] = "مكن"
            st.session_state.pop("m_path", None)
        elif _qp == "run":
            st.session_state["sec"] = "تشغيل"
            st.session_state.pop("m_path", None)
        elif _qp == "check":
            st.session_state["sec"] = "فحص"
            st.session_state.pop("m_path", None)
        elif _qp == "molds":
            st.session_state["sec"] = "اسطمبات"
            st.session_state.pop("m_path", None)
        elif _qp == "resins":
            st.session_state["sec"] = "خامات"
            st.session_state.pop("m_path", None)
        elif _qp == "ask":
            st.session_state["sec"] = "اسأل"
            st.session_state.pop("m_path", None)
        elif _qp == "newpart":
            st.session_state["sec"] = "إضافة جزء"
            st.session_state.pop("m_path", None)
        elif _qp == "qr":
            st.session_state["page"] = "qr"
            st.session_state.pop("m_path", None)
        elif _qp == "newmaterial":
            st.session_state["page"] = "newmaterial"
            st.session_state.pop("m_path", None)
        elif _qp == "faults":
            st.session_state["page"] = "faults"
            st.session_state.pop("m_path", None)
        elif _qp == "more":
            st.session_state["sec"] = "القوايم"
            st.session_state.pop("m_path", None)
    # روابط قابلة للمشاركة: ?r=machine:IN 34  و  ?q=588137
    try:
        if not st.session_state.get("rec") and st.query_params.get("r"):
            v = str(st.query_params["r"])
            if ":" in v:
                k, key = v.split(":", 1)
                st.session_state["rec"] = {"kind": k, "key": key}
        # اختصارات أقصر: ?machine=30 و ?mold=S230297 (نفس ?r= بالظبط)
        if not st.session_state.get("rec"):
            _qm = st.query_params.get("machine")
            _qd = st.query_params.get("mold")
            if _qm:
                st.session_state["rec"] = {"kind": "machine", "key": str(_qm).strip()}
            elif _qd:
                st.session_state["rec"] = {"kind": "mold", "key": str(_qd).strip()}
        if "q" not in st.session_state and st.query_params.get("q"):
            st.session_state["q"] = str(st.query_params["q"])
    except Exception:
        pass

    store = get_store()
    if not st.session_state.get("_tds_mig_done"):
        try:
            _mg_ok, _mg_err = _tds_migrate(store)
            if _mg_ok:
                st.session_state["rs_msg"] = ("TDS الخامة 0103-012645 بقى معتمد من الـAI (80° / 3 ساعات) "
                                              "باسم محمد، ومسودة الشيت القديمة اتشالت.")
            st.session_state["_tds_mig_done"] = True
        except Exception:
            st.session_state["_tds_mig_done"] = True
    if not st.session_state.get("_mat_mig_done"):
        try:
            _mm_ok, _mm_err = _material_fix_migrate(store)
            if _mm_ok:
                st.session_state["rs_msg"] = ("خامة 0103-013095: ساعات التجفيف بقت 3 ساعات "
                                              "(الشيت كان مكتوب فيه 1) — الحرارة 70° زي ما هي.")
            st.session_state["_mat_mig_done"] = True
        except Exception:
            st.session_state["_mat_mig_done"] = True
    # الملف الأساسي ممكن يكون جنب app.py أو جوه أي فولدر جواه (master_xlsx بيدوّر في الاتنين)
    if has_any_xlsx():
        data = load_data()
    else:
        data = empty_data()
    _ssig = _store_sig(store)
    data = _memo_get("apply", (_quick_sig(data), _ssig), lambda: _dup_priority(apply_store(data, store)))
    store_warn()
    try:
        _notices_seed(store)
    except Exception:
        pass
    _notes = _notices_pending(store)
    for _n in _notes:
        st.markdown('<div class="warnbox">%s</div>' % esc(_n.get("text", "")), unsafe_allow_html=True)
    if _notes:
        if st.button("تمام، شفتها", key="notices_done_btn", width="stretch"):
            _notices_done(store)
            st.rerun()
    if MISSING_FILES:
        _mlines = "".join("<br>• <b dir=\"ltr\">%s</b> — شيت %s" % (esc(_fn), esc(" / ".join(_sh)))
                          for _fn, _sh in MISSING_FILES)
        st.markdown('<div class="warnbox">فيه ملفات من التقسيم مش موجودة، والبيانات اللي فيها ناقصة:%s'
                    '<br>ارفعها بنفس الاسم في فولدر app.py. باقي الشيتات شغالة عادي.</div>' % _mlines,
                    unsafe_allow_html=True)
    _dsig = (_quick_sig(data), _ssig)
    links = build_links(data, _dsig)
    items = build_index(data, _dsig)

    # زر تحديث في كل صفحة: بيمسح الكاش ويعيد قراءة الملفات من غير ما المستخدم يعمل Refresh للمتصفح
    _rc1, _rc2 = st.columns([1, 6])
    with _rc1:
        if st.button("⟳", key="app_refresh", width="stretch",
                     help="تحديث: يمسح الكاش ويعيد قراءة الملفات والريبو"):
            try:
                st.cache_data.clear()
            except Exception:
                pass
            try:
                _perf_memo().clear()
            except Exception:
                pass
            for _k in ("ask_models", "ask_list_diag", "ask_model_ok", "_orph_list", "ask_diag_res"):
                st.session_state.pop(_k, None)
            st.rerun()
    _nav_track()
    _pg0 = st.session_state.get("page") or ""
    _sec0 = st.session_state.get("sec") or "بحث"
    _rec0 = st.session_state.get("rec")
    _tt, _dd = _page_title(_pg0, _sec0, _rec0)
    _is_home = (not _pg0) and (not _rec0) and (_sec0 == "بحث") and not st.session_state.get("m_path")
    page_head(_tt, _dd, thumb=(home_map_thumb_html() if _is_home else ""))
    nav_back_button()
    try:
        if st.query_params.get("map"):
            home_map_dialog()
    except Exception:
        pass
    bottom_nav(_nav_active(_pg0, _sec0, _rec0))

    if ro_on():
        ro_banner()
    if st.session_state.pop("_img_warn", None):
        st.markdown('<div class="warnbox">صور خطوات الـSOP مش موجودة على السيرفر (فولدر assets)، '
                    'ومفيش ملف إكسل يتبني منه. ارفع فولدر assets مع app_data.json أو ارفع '
                    'SOP_Workbook_Final.xlsx عشان الصور تتولّد.</div>', unsafe_allow_html=True)
    _okmsg = st.session_state.pop("rs_msg", None)
    if _okmsg:
        st.success(_okmsg)

    q = st.text_input("بحث", key="q", label_visibility="collapsed",
                      placeholder="اكتب كود أو اسم — مثال: IN 34")

    rec = st.session_state.get("rec")

    if q and q.strip():
        results = search(items, q)
        if not results:
            st.markdown('<div class="info">مفيش نتيجة لـ "<b>%s</b>". جرّب كود تاني، أو شوف القوايم من تحت.</div>' % esc(q),
                        unsafe_allow_html=True)
            ext_ai_box(default_q=str(q).strip(), prefix="ext_home")
        else:
            total = sum(len(v) for v in results.values())
            _by = " · ".join("%s %d" % (TYPE_LABEL[k], len(results[k]))
                             for k in ["mold", "part", "setup", "machine", "resin", "mix", "sop"]
                             if results.get(k))
            st.caption("%d نتيجة — %s" % (total, _by))
            for kind in ["mold", "part", "setup", "machine", "resin", "mix", "sop"]:
                rows = results.get(kind, [])
                if not rows:
                    continue
                st.markdown('<div class="sec">%s%s (%d)</div>' % (_svg(kind, 15), TYPE_LABEL[kind], len(rows)),
                            unsafe_allow_html=True)
                for i, it in enumerate(rows[:8]):
                    label = it["title"]
                    _chips = []
                    if kind == "machine":
                        _mr = _ask_rows("machine", it["key"], data, links) or {}
                        if _mr.get("status"):
                            _chips.append((_mr.get("status"), "status"))
                        if _mr.get("place"):
                            _chips.append((_mr.get("place"), ""))
                    elif kind == "setup":
                        _sr = _ask_rows("setup", it["key"], data, links) or {}
                        if _sr.get("status") or _sr.get("status_norm"):
                            _chips.append((_sr.get("status") or _sr.get("status_norm"), "status"))
                    elif kind == "mold":
                        _chips.append(("اسطمبة", ""))
                    _sub = it["sub"] or ""
                    for _c, _cls in _chips:
                        if _cls == "status" and _c:
                            _sub = _sub.replace(" · " + _c, "").replace(_c, "")
                    _sub = _sub.strip(" ·—-")
                    if _sub:
                        label += " — " + _sub
                    row_act(label, kind, it["key"], "sr_%s_%s_%d" % (kind, str(it["key"])[:20], i),
                            _ask_rows(kind, it["key"], data, links), chips=_chips)
                if len(rows) > 8:
                    st.caption("المعروض 8 من %d في النوع ده — وفي %d كمان، ضيّق البحث عشان تشوفهم."
                               % (len(rows), len(rows) - 8))
        return


    if rec:
        render_record(data, links)
        return

    page = st.session_state.get("page") or ""
    if ro_on() and page in ("newmold", "entry", "newpart", "newmaterial"):
        st.markdown('<div class="warnbox">وضع القراءة فقط شغال — اقفله الأول من الزرار اللي فوق عشان تسجل أو تعدل.</div>',
                    unsafe_allow_html=True)
        return
    if page == "moldspecs":
        render_mold_specs(data, links, store)
        return
    if page == "newmold":
        render_new_mold(data, links, store)
        return
    if page == "entry":
        render_entry(data, links, store)
        return
    if page == "newpart":
        render_new_part(data, links, store)
        return
    if page == "resume":
        render_resume_page(data, links, store)
        return
    if page == "qr":
        render_qr_page(data, links, store)
        return
    if page == "faults":
        render_faults_page(data, links, store)
        return
    if page == "newmaterial":
        render_new_material(data, links, store)
        return
    if page == "print":
        render_print_page(data, links)
        return

    SECS = ["بحث", "اسأل", "تشغيل", "إضافة جزء", "إعدادات", "فحص", "القوايم", "مكن", "اسطمبات", "أجزاء", "خامات", "خلطات"]
    # القسم اللي كان مفتوح بيتحفظ في session_state — التنقل من الشريط السفلي
    if st.session_state.get("sec") not in SECS:
        st.session_state["sec"] = "بحث"
    sel = st.session_state["sec"]

    if sel == "بحث":
        if st.session_state.get("m_path"):
            view_menu(data, links)
            return
        st.markdown(_home_html(data), unsafe_allow_html=True)
        _registration_block(data, brief=True)
        with st.expander("المزيد — كل الأقسام والأدوات"):
            _mc1, _mc2 = st.columns(2)
            with _mc1:
                for _i, _child in enumerate(MENU):
                    _ck = "hm_btn_%d_%s" % (_i, _child["label"][:12])
                    _mlab = "%s %s" % (_child["label"], MENU_ICO.get(_child["label"], ""))
                    if _child.get("page"):
                        st.button(_mlab, key=_ck, width="stretch", on_click=go_page, args=(_child["page"], None))
                    else:
                        st.button(_mlab, key=_ck, width="stretch", on_click=_menu_push, args=(_child["label"],))
            with _mc2:
                st.button("قوايم الفحص", key="hm_check", width="stretch", on_click=_set_sec, args=("فحص",))
                st.button("تسجيل اسطمبة جديدة", key="hm_newmold", width="stretch",
                          on_click=go_page, args=("newmold", None))
                st.button("setting sheet جديد", key="hm_entry", width="stretch",
                          on_click=go_page, args=("entry", None))
                st.button("إعدادات — تسجيل + ملف الصفوف الجديدة", key="hm_settings", width="stretch",
                          on_click=_set_sec, args=("إعدادات",))
            counts = [("مكن", len(data["machines"])), ("اسطمبات", len(data["molds"])), ("أجزاء", len(data["parts"])),
                      ("خامات", len(data["resins"])), ("خلطات", len(data["mixes"])), ("SOP", len(data["sops"])),
                      ("إعدادات تشغيل", len([x for x in data.get("setups", []) if x.get("status_norm") == STATUS_OK]))]
            st.markdown("".join('<span class="chip">%s: %d</span>' % (esc(k), v) for k, v in counts),
                        unsafe_allow_html=True)
            _sup = data.get("superseded") or {}
            _sup_n = sum(len(v) for v in _sup.values())
            if _sup_n:
                with st.expander("نسخ مكررة قديمة (%d) — متشالة من العدّ" % _sup_n):
                    st.markdown('<div class="lsub">القاعدة: عند التكرار بنعرض المعتمد الأول، ولو مفيش '
                                'معتمد بنعرض الأجدد. السجلات دي موجودة زي ما هي بس مش بتتحسب في الأرقام '
                                'ولا بتظهر في القوايم.</div>', unsafe_allow_html=True)
                    for _k in ("molds", "resins", "parts", "setups"):
                        for _r in (_sup.get(_k) or []):
                            _code = (txt(_r.get("mold_code", "")) or txt(_r.get("resin_code", ""))
                                     or txt(_r.get("part_code", "")) or txt(_r.get("setup_id", "")))
                            st.markdown("- %s <b dir=\"ltr\">%s</b> — اتشال لصالح <b dir=\"ltr\">%s</b> (%s)"
                                        % (DUP_LABEL.get(_k, ""), esc(_code),
                                           esc(_r.get("_superseded_by", "")),
                                           esc(_r.get("_superseded_why", ""))),
                                        unsafe_allow_html=True)
        flagged = data.get("review_flags", [])
        if flagged:
            with st.expander(" تعديلات محتاجة تأكيد من محمد (%d)" % len(flagged)):
                for f in flagged:
                    st.markdown("- **%s**: %s" % (esc(f["where"]), esc(f["note"])), unsafe_allow_html=True)
    elif sel == "اسأل":
        render_ask(data, links)
    elif sel == "القوايم":
        view_menu(data, links)
    elif sel == "فحص":
        _menu_checklists(data, links)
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
    elif sel == "تشغيل":
        view_settings_by_client(data, links)
    elif sel == "إضافة جزء":
        render_add_part_menu(data, links, store)
    elif sel in ("إضافة إعدادات تشغيل", "إعدادات"):
        st.markdown('<div class="sec">إضافة إعدادات تشغيل</div>', unsafe_allow_html=True)
        st.button("تسجيل اسطمبة جديدة", key="add_mold", width="stretch",
                  on_click=go_page, args=("newmold", None))
        st.button("setting sheet جديد", key="add_entry", width="stretch",
                  on_click=go_page, args=("entry", None))
        if store.enabled():
            try:
                _rows = new_rows_xlsx(store)
                st.download_button("نزّل الاسطمبات والخامات الجديدة (xlsx)", data=_rows,
                                   file_name="new_molds_materials.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   key="dl_newrows", width="stretch")
                st.caption("انسخ الصفوف دي في الشيت بتاعك. التطبيق مش بيكتب في SOP_Workbook_Final.xlsx.")
            except Exception:
                st.caption("ملف الصفوف الجديدة مش جاهز دلوقتي.")
        st.caption("الحفظ متاح لأي حد، والإعداد بيتحفظ تجريبي. الاعتماد بكود الاعتماد.")
        st.caption("الحفظ محتاج GH_TOKEN و GH_REPO في secrets التطبيق. من غيرهم الصفحة شغالة وبتنزّل الملف.")

    orphan_block(get_store())
    if st.button("حدّث الداتا (امسح الكاش وأعد بناء الملفات)", key="refresh_data", width="stretch"):
        try:
            st.cache_data.clear()
        except Exception:
            pass
        try:
            st.cache_resource.clear()
        except Exception:
            pass
        try:
            build_data()
        except Exception as _be:
            st.error("إعادة بناء الملفات وقفت: %s — الملفات اللي في الريبو زي ما هي، مفيش حاجة اتغيرت." % _be)
        else:
            st.rerun()
    admin_login_box()
    st.markdown('<div style="margin-top:28px;color:var(--t3);font-size:.8rem;text-align:right">'
                'البيانات من ملفات <span dir="ltr">%s</span> — آخر بناء <span dir="ltr">%s</span></div>'
                % (esc(data.get("source_file", "")), esc(data.get("built_at", ""))), unsafe_allow_html=True)
    _sfs = [x for x in (data.get("source_files") or []) if isinstance(x, dict) and x.get("file")]
    if len(_sfs) > 1:
        st.markdown('<div style="color:var(--t3);font-size:.75rem;text-align:right">%s</div>'
                    % " · ".join("%s: %s" % (esc(x["file"]), esc(" + ".join(x.get("sheets") or [])))
                                 for x in _sfs), unsafe_allow_html=True)


def _running_in_streamlit():
    try:
        return bool(st.runtime.exists())
    except Exception:
        return False


if _running_in_streamlit():
    main()
elif __name__ == "__main__":
    build_data()
