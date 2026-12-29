#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""شغّله من جذر الريبو: python verify_assets.py
بيتأكد إن صور الـSOP كلها موجودة في مكانها، وإن app.py و data/app_data.json نسخة الرفع.
"""
import hashlib
import json
import os
import sys

MANIFEST = os.path.join(os.path.dirname(os.path.abspath(__file__)), "manifest_sop_images.txt")
if not os.path.exists(MANIFEST):
    MANIFEST = "manifest_sop_images.txt"

wanted = []
for line in open(MANIFEST, encoding="utf-8"):
    line = line.strip()
    if line and not line.startswith("#"):
        wanted.append(line)

missing = [p for p in wanted if not os.path.exists(p)]
size = sum(os.path.getsize(p) for p in wanted if os.path.exists(p))
print("صور مطلوبة: %d — موجودة: %d — ناقصة: %d — الحجم: %.1f ميجا"
      % (len(wanted), len(wanted) - len(missing), len(missing), size / 1048576.0))
for p in missing[:20]:
    print("  ناقص:", p)
if len(missing) > 20:
    print("  ... و%d كمان" % (len(missing) - 20))

if os.path.exists("data/app_data.json"):
    d = json.load(open("data/app_data.json", encoding="utf-8"))
    print("app_data.json: %d بايت — بصمة الملفات %s — بناء %s"
          % (os.path.getsize("data/app_data.json"), (d.get("source_sha256") or "")[:16], d.get("built_at")))
    print("  الأرقام:", {k: len(d.get(k) or []) for k in ("machines", "molds", "parts", "resins", "mixes", "sops")})
else:
    print("data/app_data.json مش موجود — شغّل python app.py الأول")

if os.path.exists("app.py"):
    h = hashlib.sha256(open("app.py", "rb").read()).hexdigest()
    print("app.py: %d بايت — sha256 %s" % (os.path.getsize("app.py"), h[:16]))

sys.exit(1 if missing else 0)
