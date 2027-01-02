#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""يبني data/app_data.json من ملفات الإكسل اللي في الريبو — للاستخدام في GitHub Action.

الفكرة: البناء بيتم على السيرفر مرة واحدة، فالموقع بيفتح بسرعة عند المستخدم
بدل ما يبني 235 ميجا إكسل في كل تشغيل.

الأمان: لو البناء فشل أو طلع ملف ناقص، الملف القديم ما بيتمسحش خالص.
بيتحفظ في data/app_data.json وبيتقال الخطأ، والباقي زي ما هو.

الاستخدام:
    python build_data.py            # بناء عادي
    python build_data.py --check    # يتحقق من الملف الموجود بس
"""
import json
import os
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "data", "app_data.json")
TMP = OUT + ".new"

# أقل عدد صفوف مقبول لكل جدول — لو البناء طلع أقل من كده يعتبره فاشل
MIN_ROWS = {"machines": 40, "molds": 40, "parts": 20, "resins": 40, "mixes": 20, "sops": 20}


def _load(path):
    with open(path, encoding="utf-8") as fh:
        return json.load(fh)


def check(path):
    """يتحقق إن الملف سليم وفيه الجداول المطلوبة. بيرجع (ok, reason)."""
    if not os.path.exists(path):
        return False, "الملف مش موجود"
    if os.path.getsize(path) < 100000:
        return False, "الملف صغير أوي (%d بايت)" % os.path.getsize(path)
    try:
        doc = _load(path)
    except Exception as exc:
        return False, "الملف مش JSON سليم (%s)" % type(exc).__name__
    if not isinstance(doc, dict):
        return False, "المحتوى مش قاموس"
    short = []
    for key, minimum in MIN_ROWS.items():
        got = len(doc.get(key) or [])
        if got < minimum:
            short.append("%s=%d<%d" % (key, got, minimum))
    if short:
        return False, "جداول ناقصة: " + ", ".join(short)
    return True, "تمام (%d بايت)" % os.path.getsize(path)


def _stub_streamlit():
    """يمنع st.set_page_config من الفشل بره تشغيل Streamlit (زي الـAction)."""
    try:
        import streamlit as _st
    except Exception:
        return
    try:
        running = _st.runtime.exists()
    except Exception:
        running = False
    if not running:
        _st.set_page_config = lambda *a, **k: None


def main():
    os.makedirs(os.path.dirname(OUT), exist_ok=True)
    if "--check" in sys.argv:
        ok, reason = check(OUT)
        print(("OK " if ok else "FAIL ") + reason)
        return 0 if ok else 1

    started = time.time()
    sys.argv = [sys.argv[0]]
    _stub_streamlit()
    try:
        import app
    except Exception as exc:
        print("BUILD FAILED (import): %s: %s" % (type(exc).__name__, exc), file=sys.stderr)
        return 1

    builder = getattr(app, "build_data", None)
    if builder is None:
        print("BUILD FAILED: app.py مفيهوش دالة build_data", file=sys.stderr)
        return 1
    try:
        builder()
    except Exception as exc:
        print("BUILD FAILED (build_data): %s: %s" % (type(exc).__name__, exc), file=sys.stderr)
        return 1
    took = time.time() - started

    # المكان اللي app بيكتب فيه هو BASE/data/app_data.json — نتأكد إنه هو نفسه OUT
    if not os.path.exists(OUT):
        alt = os.path.join(os.path.dirname(getattr(app, "__file__", "")), "data", "app_data.json")
        if os.path.exists(alt) and os.path.abspath(alt) != os.path.abspath(OUT):
            os.makedirs(os.path.dirname(OUT), exist_ok=True)
            with open(alt, "rb") as src, open(OUT, "wb") as dst:
                dst.write(src.read())

    ok, reason = check(OUT)
    if not ok:
        print("BUILD FAILED: %s — الملف القديم زي ما هو" % reason, file=sys.stderr)
        return 1

    doc = _load(OUT)
    print("BUILD OK in %.0fs — %s" % (took, reason))
    for key in MIN_ROWS:
        print("  %-10s %d" % (key, len(doc.get(key) or [])))
    return 0


if __name__ == "__main__":
    sys.exit(main())
