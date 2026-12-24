#!/usr/bin/env python3
"""يفحص config.json ويولّد ملف كود Apps Script جاهز للصق.
الاستخدام: python make_code.py config.json form-code.txt"""
import json, re, sys
from pathlib import Path

QUESTIONS = {"text", "paragraph", "choice", "checkbox", "dropdown", "scale", "date"}
LAYOUT = {"page", "section", "image"}
KEYS = {"type", "title", "help", "required", "choices", "other", "goto", "check",
        "max", "labels", "drive", "id", "after"}

def strings(x):
    if isinstance(x, str): return [x]
    if isinstance(x, dict): x = x.values()
    return [s for v in x for s in strings(v)] if not isinstance(x, (int, float, bool, type(None))) else []

def check(c):
    e = []
    if not c.get("title"): e.append("العنوان ناقص")
    items = c.get("items") or []
    if not items: e.append("لا توجد أسئلة")
    ids = [q["id"] for q in items if q.get("type") == "page" and q.get("id")]
    if len(ids) != len(set(ids)): e.append("معرّف صفحة مكرر")
    seen = set()
    for n, q in enumerate(items, 1):
        t, name = q.get("type"), f"العنصر {n} ({q.get('title', '')})"
        if t not in QUESTIONS | LAYOUT: e.append(f"{name}: نوع غير مدعوم {t}"); continue
        if set(q) - KEYS: e.append(f"{name}: خصائص غير معروفة {sorted(set(q) - KEYS)}")
        if t in QUESTIONS:
            if not q.get("title"): e.append(f"{name}: بلا عنوان")
            if q.get("title") in seen: e.append(f"{name}: عنوان مكرر")
            seen.add(q.get("title"))
        if t in {"choice", "checkbox", "dropdown"}:
            ch = q.get("choices") or []
            if not ch: e.append(f"{name}: بلا خيارات")
            if len(ch) != len(set(ch)): e.append(f"{name}: خيارات مكررة")
        if q.get("other") and t not in {"choice", "checkbox"}: e.append(f"{name}: 'أخرى' تعمل مع choice وcheckbox فقط")
        if q.get("check") and (t != "text" or q["check"] not in {"email", "mobile", "digits"}): e.append(f"{name}: check غير صالح")
        if t == "image" and not q.get("drive"): e.append(f"{name}: رابط Drive ناقص")
        if q.get("after") and (t != "page" or q["after"] not in ids + ["submit"]): e.append(f"{name}: after غير صالح")
        if q.get("goto"):
            if t not in {"choice", "dropdown"}: e.append(f"{name}: goto يعمل مع choice وdropdown فقط")
            if q.get("other"): e.append(f"{name}: لا تجمع goto مع 'أخرى'")
            for k, v in q["goto"].items():
                if k not in q.get("choices", []): e.append(f"{name}: goto لخيار غير موجود {k}")
                if v not in ids + ["submit"]: e.append(f"{name}: goto لصفحة غير موجودة {v}")
            if n < len(items) and items[n]["type"] != "page": e.append(f"{name}: سؤال التفرّع يجب أن يكون آخر سؤال في صفحته")
    left = sorted({m for t in strings(c) for m in re.findall(r"\[[^\]]*[\u0600-\u06FF][^\]]*\]", t)})
    if left: e.append("نصوص لم تُعبأ: " + "، ".join(left))
    return e

def main():
    if len(sys.argv) != 3: sys.exit(__doc__)
    c = json.loads(Path(sys.argv[1]).read_text(encoding="utf-8"))
    errors = check(c)
    if errors: sys.exit("أصلح التالي:\n- " + "\n- ".join(errors))
    src = (Path(__file__).parent.parent / "references" / "form-builder.gs").read_text(encoding="utf-8")
    block = "/*CONFIG_START*/\nconst CONFIG = " + json.dumps(c, ensure_ascii=False, indent=2) + ";\n/*CONFIG_END*/"
    out = re.sub(r"/\*CONFIG_START\*/.*?/\*CONFIG_END\*/", lambda _: block, src, flags=re.S)
    Path(sys.argv[2]).write_text(out, encoding="utf-8")
    print(f"تم: {sys.argv[2]} ({sum(q['type'] in QUESTIONS for q in c['items'])} سؤال)")

main()
