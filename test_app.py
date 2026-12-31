# -*- coding: utf-8 -*-
"""اختبار سريع للتطبيق قبل أي رفع: python3 test_app.py
بيطبع PASS/FAIL لكل بند، وبيرجع كود خروج 1 لو فيه أي FAIL.
بيشتغل من جذر الريبو (جنب app.py و app_data.json)."""
import io
import json
import os
import sys
import traceback

ROOT = os.path.dirname(os.path.abspath(__file__))
APP = os.path.join(ROOT, "app.py")
PAGES = ["بحث", "مكن", "اسطمبات", "أجزاء", "خامات", "خلطات", "تعليمات التشغيل", "تعديلات", "فحص"]
EDIT_KINDS = ["machines", "sops", "setups", "clients", "rows"]
fails = []


def ok(name, cond, detail=""):
    print("%s  %s%s" % ("PASS" if cond else "FAIL", name, ("  — " + detail) if detail else ""))
    if not cond:
        fails.append(name + (("  — " + detail) if detail else ""))
    return cond


def _secrets(at):
    at.secrets["APP_PASSWORD"] = "test"
    at.secrets["APPROVE_CODE"] = "1111"
    at.secrets["EDIT_CODE"] = "2222"
    at.secrets["GH_TOKEN"] = ""
    at.secrets["GH_REPO"] = ""


def test_pages():
    """١) كل صفحة أساسية بتفتح بصفر exceptions، والقارئ مفيهوش خانات كتابة."""
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_file(APP, default_timeout=300)
    _secrets(at)
    at.run()
    ok("boot بصفر exceptions", len(at.exception) == 0,
       "" if not at.exception else str(at.exception[0].value)[:200])
    for sec in PAGES:
        at.session_state["sec"] = sec
        at.run()
        ok("صفحة «%s»" % sec, len(at.exception) == 0,
           "" if not at.exception else str(at.exception[0].value)[:200])
    at.session_state["sec"] = "تعديلات"
    for k in EDIT_KINDS:
        at.session_state["ed_kind"] = k
        at.run()
        _enabled = [t for t in at.text_input if not getattr(t, "disabled", False)]
        ok("القارئ في «%s» مفيهوش خانات كتابة" % k, len(at.exception) == 0 and len(_enabled) <= 3,
           "خانات مفتوحة: %d" % len(_enabled))
    at.session_state["_editor_ok"] = True
    at.session_state["ed_kind"] = "clients"
    at.run()
    _ed = [t for t in at.text_input if not getattr(t, "disabled", False)]
    ok("المعدل في «العملاء» عنده خانات كتابة", len(at.exception) == 0 and len(_ed) > 2,
       "خانات مفتوحة: %d" % len(_ed))


def test_layers_write():
    """٢) الحفظ في الطبقات بيكتب فعلاً على مخزن وهمي (حتى لو الملف مش موجود)."""
    import importlib.util
    spec = importlib.util.spec_from_file_location("appmod", APP)
    m = importlib.util.module_from_spec(spec)
    sys.modules["appmod"] = m
    spec.loader.exec_module(m)

    class FakeStore(object):
        """بيقلّد Store.save بالحرف: بيتجاهل أي return غير tuple."""
        def __init__(self):
            self.doc, self.puts = {}, []

        def enabled(self):
            return True

        def read(self):
            return json.loads(json.dumps(self.doc))

        def save(self, mutate, tries=3):
            doc = json.loads(json.dumps(self.doc))
            before = json.dumps(doc, sort_keys=True, ensure_ascii=False)
            out = mutate(doc)
            payload = None
            if isinstance(out, tuple):
                doc, payload = out
            if json.dumps(doc, sort_keys=True, ensure_ascii=False) == before:
                return True, "", payload
            self.puts.append(json.loads(json.dumps(doc)))
            self.doc = doc
            return True, "", payload

    fs = FakeStore()
    m.layers_store = lambda store=None: fs
    m.layers_rename_client(fs, "Beko", "Beko Group", "editor")
    ok("إعادة تسمية عميل كتبت على المخزن", len(fs.puts) == 1 and "clients" in fs.doc)
    m.layers_rename_client(fs, "Beko", "Beko Group", "editor")
    ok("نفس الاسم تاني ما بيكتبش", len(fs.puts) == 1)
    m.layers_del_row(fs, "molds", "M9", "editor")
    ok("حذف صف كتب tombstone", len(fs.puts) == 2 and fs.doc.get("deleted", {}).get("molds", {}).get("M9"))
    m.layers_save_setup(fs, "S1", {"machine_id": ("30", "31")}, {}, "editor")
    ok("تعديل إعداد تشغيل اتكتب", len(fs.puts) == 3 and fs.doc.get("setups", {}).get("S1"))
    _out = m.apply_layers({"molds": [{"mold_code": "M1", "client": "Beko"}], "parts": [],
                           "machines": [], "resins": [], "mixes": [], "setups": [],
                           "mold_clients": {"M1": "Beko"}}, fs)
    ok("إعادة التسمية بتتطبق على الأجزاء/الاسطمبات/mold_clients",
       _out["molds"][0]["client"] == "Beko Group" and _out["mold_clients"]["M1"] == "Beko Group")


def test_export():
    """٣) التصدير («نزّل نسخة محدثة») بيفتح بـ openpyxl وفيه الشيتات الأساسية."""
    import importlib.util
    import openpyxl
    spec = importlib.util.spec_from_file_location("appmod2", APP)
    m = importlib.util.module_from_spec(spec)
    sys.modules["appmod2"] = m
    spec.loader.exec_module(m)
    m.edits_read = lambda store=None: {"machines|IN 1|model": {"v": "X", "base": "Y", "by": "معدل", "at": "t"}}
    m.layers_read = lambda store=None: {
        "clients": {"Beko": {"v": "Beko Group", "base": "Beko", "by": "معدل", "at": "t"}},
        "setups": {"S1": {"fields": {"machine_id": {"v": "31", "base": "30", "by": "معدل", "at": "t"}}}},
        "deleted": {"molds": {"M9": {"by": "معدل", "at": "t"}}},
        "history": [{"at": "t", "by": "معدل", "what": "حذف صف", "key": "molds|M9",
                     "old": "M9", "new": "محذوف"}]}
    bio = m.edits_xlsx({"sops": [], "machines": [], "molds": [], "resins": [], "parts": [], "mixes": []})
    wb = openpyxl.load_workbook(io.BytesIO(bio), read_only=True)
    need = ["الماكينات", "خطوات SOP", "إعدادات التشغيل", "تغييرات العملاء", "سجل التعديلات"]
    ok("الملف بيفتح وفيه %d شيت" % len(wb.sheetnames), len(wb.sheetnames) >= 8, "، ".join(wb.sheetnames))
    ok("شيتات الطبقات موجودة", all(x in wb.sheetnames for x in need),
       "الناقص: " + "، ".join(x for x in need if x not in wb.sheetnames))


def test_sop_images():
    """٤) صور SOP: كل صورة مطلوبة في الداتا موجودة على السيرفر، والمسار بيتقرا."""
    import importlib.util
    import json as _json
    spec = importlib.util.spec_from_file_location("appmod3", APP)
    m = importlib.util.module_from_spec(spec)
    sys.modules["appmod3"] = m
    spec.loader.exec_module(m)
    _p = os.path.join(ROOT, "data", "app_data.json")
    if not os.path.exists(_p):
        _p = os.path.join(ROOT, "app_data.json")
    d = _json.load(io.open(_p, encoding="utf-8"))
    refs = m._iter_sop_images(d)
    if not refs:
        ok("صور SOP — مفيش صور في الداتا", True, "مفيش صور مسجلة")
        return
    local = m.sop_images_local(refs)
    ok("صور SOP مطلوبة = موجودة على السيرفر", len(local) == len(refs),
       "%d مطلوبة · %d موجودة" % (len(refs), len(local)))
    _sample = refs[:20]
    _hit = sum(1 for r in _sample if os.path.exists(str(m._img_src(r))))
    ok("مسار الصور بيتقرا", _hit == len(_sample), "%d من %d" % (_hit, len(_sample)))


def main():
    print("=== اختبار التطبيق ===")
    for fn in (test_pages, test_layers_write, test_export, test_sop_images):
        try:
            fn()
        except Exception:
            ok(fn.__name__, False, traceback.format_exc(limit=2).replace("\n", " | ")[:300])
    print("=== النتيجة: %s ===" % ("كله تمام ✅" if not fails else "%d فشل ❌" % len(fails)))
    for f in fails:
        print("  - " + f)
    return 0 if not fails else 1


if __name__ == "__main__":
    sys.exit(main())
