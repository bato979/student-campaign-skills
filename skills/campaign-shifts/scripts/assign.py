#!/usr/bin/env python3
"""توزيع المسجلين على الشفتات.
  python assign.py inspect ردود.xlsx            يعرض الأعمدة وقيمها
  python assign.py build config.json مجلد_الناتج   يوزع ويكتب الملف
"""
import csv, json, re, sys
from collections import Counter
from pathlib import Path

VACANT, BACKUP = "شاغر", "باك اب"
WAIT, HERE, OUT = "ما حضر", "حضر", "اعتذر"
TYPES = {"speaker": "المتحدثين", "organizer": "المنظمين"}
DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩۰۱۲۳۴۵۶۷۸۹", "01234567890123456789")


def norm(v):
    s = "" if v is None else str(v)
    s = re.sub(r"[\u064b-\u0652\u0640\u200e\u200f]", "", s.translate(DIGITS)).lower()
    for a, b in (("أ", "ا"), ("إ", "ا"), ("آ", "ا"), ("ة", "ه"), ("ى", "ي")):
        s = s.replace(a, b)
    return re.sub(r"\s+", " ", s).strip()


def clean(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return re.sub(r"\s+", " ", str(v)).strip()


def die(msg):
    sys.exit("خطأ: " + msg)


def read(path, sheet=None):
    path = Path(path)
    if path.suffix.lower() == ".csv":
        with open(path, encoding="utf-8-sig", newline="") as f:
            rows = list(csv.reader(f))
    else:
        import openpyxl
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb[sheet] if sheet else wb.worksheets[0]
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
    rows = [r for r in rows if any(clean(c) for c in r)]
    if not rows:
        die(f"الملف فارغ: {path}")
    head = [clean(h) for h in rows[0]]
    return head, [list(r) + [None] * (len(head) - len(r)) for r in rows[1:]]


def phone(v):
    """يرجع (الرقم للعرض، الرقم الدولي أو None)."""
    raw = clean(v).translate(DIGITS)
    d = re.sub(r"\D", "", raw)
    d = re.sub(r"^(00966|966)", "", d).lstrip("0")
    if len(d) == 9 and d[0] == "5":
        return "0" + d, "966" + d
    return raw, None


def seniority(v):
    s = norm(v)
    if not s:
        return None
    for keys, n in ((("خريج", "graduate"), 8), (("امتياز", "intern"), 7), (("تحضير", "prep"), 0),
                    (("سادس", "sixth"), 6), (("خامس", "fifth"), 5), (("رابع", "fourth"), 4),
                    (("ثالث", "third"), 3), (("ثاني", "second"), 2), (("اول", "first"), 1)):
        if any(k in s for k in keys):
            return n
    m = re.search(r"\d+", s)
    return int(m.group()) if m and int(m.group()) <= 8 else None


def yes(v, words=None):
    s = norm(v)
    if words:
        return any(norm(w) in s for w in words)
    return bool(s) and not re.match(r"^(لا|ليس|لم|ما|no|not|none|never|false|0|-|\.)(\W|$)", s) and s != "لايوجد"


def gender(v):
    s = norm(v)
    if any(k in s for k in ("انثي", "female", "طالبه", "بنت", "نساء")):
        return "f"
    if any(k in s for k in ("ذكر", "male", "طالب", "ولد", "رجال")):
        return "m"
    return None


def hits(cell, items):
    """العناصر المذكورة في الخلية، مع تفضيل الاسم الأطول عند التداخل."""
    s = norm(cell)
    found = {}
    for it in items:
        ks = [k for k in (norm(x) for x in [it["name"], *it.get("match", [])]) if k and k in s]
        if ks:
            found[it["name"]] = max(ks, key=len)
    return {n for n, k in found.items() if not any(k != o and k in o for o in found.values())}


def flat(v):
    """أسماء الأعمدة سواء كانت اسمًا أو قائمة أو قوائم حسب النوع."""
    if isinstance(v, dict):
        return [x for w in v.values() for x in flat(w)]
    return list(v) if isinstance(v, list) else [v]


def kinds(cell):
    t = norm(cell)
    return {k for k, w in (("speaker", ("متحدث", "speaker", "شرح")), ("organizer", ("منظم", "تنظيم", "organi")))
            if any(x in t for x in w)}


def best_match(gain):
    """أفضل توزيع (Hungarian). gain[خانة][شخص] أو None إذا غير ممكن. يرجع {خانة: شخص}."""
    n = len(gain)
    if not n:
        return {}
    real = len(gain[0])
    m = real + n                       # أعمدة وهمية تعني "شاغر"
    cost = [[(-g if g is not None else 10**25) for g in row] + [0] * n for row in gain]
    INF = float("inf")
    u, v, p, way = [0] * (n + 1), [0] * (m + 1), [0] * (m + 1), [0] * (m + 1)
    for i in range(1, n + 1):
        p[0], j0 = i, 0
        minv, used = [INF] * (m + 1), [False] * (m + 1)
        while True:
            used[j0] = True
            i0, delta, j1 = p[j0], INF, 0
            for j in range(1, m + 1):
                if not used[j]:
                    c = cost[i0 - 1][j - 1] - u[i0] - v[j]
                    if c < minv[j]:
                        minv[j], way[j] = c, j0
                    if minv[j] < delta:
                        delta, j1 = minv[j], j
            for j in range(m + 1):
                if used[j]:
                    u[p[j]] += delta
                    v[j] -= delta
                else:
                    minv[j] -= delta
            j0 = j1
            if p[j0] == 0:
                break
        while j0:
            p[j0] = p[way[j0]]
            j0 = way[j0]
    return {p[j] - 1: j - 1 for j in range(1, real + 1) if p[j]}


# ---------------------------------------------------------------- قراءة المسجلين
def load(cfg, base, alerts):
    shifts, roles, people = cfg["shifts"], cfg["roles"], []
    home = [k for k in (norm(x) for x in flat(cfg.get("home_university") or [])) if k]
    both = [norm(x) for x in cfg.get("both_shifts_words", ["كلا", "الاثنين", "الفترتين", "الشفتين", "اي وقت", "both", "any"])]
    bad_shift, bad_pref, seen_cols = Counter(), Counter(), set()
    for src in cfg["sources"]:
        path = Path(src["file"])
        head, rows = read(path if path.is_absolute() else base / path, src.get("sheet"))
        cols = {k: c for k, c in src["columns"].items() if c}
        for c in [x for v in cols.values() for x in flat(v)]:
            if clean(c) not in head:
                die(f"العمود «{c}» غير موجود. الأعمدة: " + " | ".join(head))
        if "name" not in cols:
            die("لازم تحدد عمود الاسم name")
        seen_cols |= set(cols)
        for row in rows:
            def get(k):
                return clean(row[head.index(clean(cols[k]))]) if k in cols else ""
            if not get("name"):
                continue
            num, intl = phone(get("phone"))
            p = dict(name=get("name"), phone=num, intl=intl, uid=norm(get("university_id")), notes=[],
                     gender=gender(get("gender")), college=get("college"), year=get("year"), order=len(people),
                     senior=None, team=yes(get("team"), src.get("team_yes")), prefs={}, pref_text=[])
            if "phone" in cols and not intl:
                p["notes"].append("تأكد من رقم الجوال")
            m = re.search(r"\d+", get("age").translate(DIGITS))
            p["age"] = int(m.group()) if m and 14 <= int(m.group()) <= 80 else None
            p["senior"] = p["age"] if "age" in cols else seniority(get("year"))
            uni = norm(get("university"))
            p["university"] = any(k in uni for k in home)
            p["org"] = yes(get("structure"), src.get("structure_yes"))
            p["exp"] = yes(get("experience"), src.get("experience_yes"))
            # النوع
            if src.get("type"):
                p["types"] = {src["type"]}
            elif "type" in cols:
                p["types"] = kinds(get("type")) or {"speaker", "organizer"}
            else:
                p["types"] = {"speaker", "organizer"}
            # الشفت
            s = norm(get("shift"))
            if "participation" in cols:
                # رغبات مشاركة مرتبة، كل خلية فيها النوع والشفت معًا
                p["part"] = {}
                for rank, c in enumerate(flat(cols["participation"])):
                    cell = clean(row[head.index(clean(c))])
                    if not cell:
                        continue
                    p["pref_text"].append(cell)
                    ks, hs = kinds(cell), hits(cell, shifts)
                    if not ks or not hs:
                        bad_shift[cell] += 1
                    for k in ks:
                        for h in hs:
                            p["part"].setdefault((k, h), rank)
                if "accept_next" in cols and norm(get("accept_next")) and not yes(get("accept_next")):
                    p["part"] = {k: v for k, v in p["part"].items() if v == 0}
                    p["notes"].append("ما يقبل إلا رغبته الأولى")
                p["types"], p["shifts"] = {k for k, _ in p["part"]}, {h for _, h in p["part"]}
                if not p["part"]:
                    p["notes"].append("ما له رغبة مشاركة مفهومة")
            elif not s:
                p["shifts"] = {x["name"] for x in shifts}
                p["notes"].append("ما حدد وقته، تأكد منه")
            elif any(b in s for b in both):
                p["shifts"] = {x["name"] for x in shifts}
            else:
                p["shifts"] = hits(s, shifts)
                if not p["shifts"]:
                    bad_shift[get("shift")] += 1
            # الرغبات بالترتيب
            pc = cols.get("preferences", [])
            for t, cs in (pc.items() if isinstance(pc, dict) else [(None, pc)]):
                for rank, c in enumerate(flat(cs)):
                    cell = clean(row[head.index(clean(c))])
                    if cell:
                        p["pref_text"].append(cell)
                        h = hits(cell, [r for r in roles if t in (None, r["type"])])
                        if not h:
                            bad_pref[cell] += 1
                        for r in h:
                            p["prefs"].setdefault(r, rank)
            people.append(p)
    if bad_shift:
        alerts.append("إجابات وقت ما انفهمت، وأصحابها ما توزعوا: " + "، ".join(f"«{k}» ({n})" for k, n in bad_shift.items()))
    if bad_pref:
        alerts.append("رغبات ما تطابق أي ركن أو مهمة: " + "، ".join(f"«{k}» ({n})" for k, n in bad_pref.most_common(8)))
    for k, label in (("team", "عضوية الفريق"), ("university", "الجامعة"), ("experience", "الخبرة")):
        if k not in seen_cols:
            alerts.append(f"ما فيه عمود لـ{label}، فما دخل في الأولوية")
    if "age" not in seen_cols:
        alerts.append("ما فيه عمود للعمر، فاستخدمنا السنة الدراسية بداله" if "year" in seen_cols else "ما فيه عمر ولا سنة دراسية، فما دخل السن في الأولوية")
    # التكرار: آخر تسجيل هو المعتمد
    kept, idx, dup = [], {}, 0
    for p in reversed(people):
        keys = [k for k in (p["intl"], p["uid"] and "u" + p["uid"]) if k]
        if any(k in idx for k in keys):
            dup += 1
            continue
        idx.update({k: 1 for k in keys})
        kept.append(p)
    if dup:
        alerts.append(f"حذفنا {dup} تسجيل مكرر (نفس الجوال أو الرقم الجامعي) واعتمدنا الأخير")
    kept.reverse()
    out = {phone(x)[1] or norm(x) for x in cfg.get("exclude", [])}
    return [p for p in kept if p["intl"] not in out and norm(p["name"]) not in out]


def score(people, w):
    vals = [p["senior"] for p in people if p["senior"] is not None]
    lo, hi = (min(vals), max(vals)) if vals else (0, 0)
    # الهيكلة أعلى من مجموع كل الأولويات الأخرى، إلا إذا حدد المستخدم لها رقمًا
    top = w.get("structure", sum(w[k] for k in ("age", "team", "university", "experience")) + 1)
    for p in people:
        s = 0 if p["senior"] is None or hi == lo else (p["senior"] - lo) / (hi - lo)
        p["pts"] = {"age": round(w["age"] * s, 1), "team": w["team"] * p["team"],
                    "university": w["university"] * p["university"], "experience": w["experience"] * p["exp"],
                    "structure": top * p["org"]}
        p["score"] = round(sum(p["pts"].values()), 1)


# ---------------------------------------------------------------- التوزيع
def allowed(p, slot):
    r, s = slot["role"], slot["shift"]
    if r["type"] not in p["types"] or s["name"] not in p["shifts"]:
        return False
    if "part" in p and (r["type"], s["name"]) not in p["part"]:
        return False
    for g in (r.get("gender"), s.get("gender")):
        if g and gender(g) != p["gender"]:
            return False
    need = r.get("colleges")
    return not need or any(norm(c) in norm(p["college"]) for c in need)


def fill(slots, people, total):
    if not slots or not people:
        return {}
    ranked = any("part" in p for p in people)
    def gain(p, slot):
        if not allowed(p, slot):
            return None
        rank = p["prefs"].get(slot["role"]["name"])
        want = 0 if rank is None else max(10 - 3 * rank, 1)
        if ranked:
            # تعبئة الخانات، ثم الأولوية، ثم رغبة المشاركة، ثم الركن، ثم الأسبق
            first = max(8 - p.get("part", {}).get((slot["role"]["type"], slot["shift"]["name"]), 0), 1)
            return int(10**21 + p["score"] * 10**15 + first * (100 + p["score"]) * 10**8
                       + want * (100 + p["score"]) * 1000 + (total - p["order"]))
        # أولًا تعبئة الخانات، ثم الأعلى أولوية، ثم الرغبة، ثم الأسبق تسجيلًا
        return int(10**14 + p["score"] * 10**8 + want * (100 + p["score"]) * 1000 + (total - p["order"]))
    return best_match([[gain(p, s) for p in people] for s in slots])


def assign(cfg, people, alerts):
    slots = []
    for s in cfg["shifts"]:
        for r in cfg["roles"]:
            if r.get("shifts") and s["name"] not in r["shifts"]:
                continue
            n = r["count"][s["name"]] if isinstance(r["count"], dict) else r["count"]
            slots += [dict(shift=s, role=r, person=None, backup=False) for _ in range(n)]
    for f in cfg.get("fixed", []):
        key = phone(f["person"])[1] or norm(f["person"])
        p = next((p for p in people if key in (p["intl"], norm(p["name"]))), None)
        sl = next((x for x in slots if not x["person"] and x["shift"]["name"] == f["shift"] and x["role"]["name"] == f["role"]), None)
        if not p or not sl:
            die(f"تثبيت غير ممكن: {f}")
        sl["person"] = p
    total = len(people)
    def run(targets, pool):
        for i, j in fill(targets, pool, total).items():
            targets[i]["person"] = pool[j]
    def busy():
        return {id(x["person"]) for x in slots if x["person"]}
    if "structure" not in cfg.get("weights", {}):
        # الهيكلة تختار أولًا، ثم يوزع الباقون على ما تبقى
        run([x for x in slots if not x["person"]], [p for p in people if p["org"] and id(p) not in busy()])
    run([x for x in slots if not x["person"]], [p for p in people if id(p) not in busy()])
    if cfg.get("allow_both_shifts"):
        for s in cfg["shifts"]:
            here = {id(x["person"]) for x in slots if x["person"] and x["shift"] is s}
            run([x for x in slots if not x["person"] and x["shift"] is s], [p for p in people if id(p) not in here])
    bk = cfg.get("backup", {"speaker": 4, "organizer": 4})
    extra = [dict(shift=s, role=dict(name=BACKUP, type=t), person=None, backup=True)
             for s in cfg["shifts"] for t in TYPES for _ in range(bk.get(t, 0))]
    run(extra, [p for p in people if id(p) not in busy()])
    for s in cfg["shifts"]:
        for r in cfg["roles"]:
            v = sum(1 for x in slots if x["shift"] is s and x["role"] is r and not x["person"])
            if v:
                alerts.append(f"{s['name']}: ناقص {v} في «{r['name']}»")
        for t, label in TYPES.items():
            got = sum(1 for x in extra if x["shift"] is s and x["role"]["type"] == t and x["person"])
            if got < bk.get(t, 0):
                alerts.append(f"{s['name']}: باك اب {label} {got} من {bk[t]}")
    return slots + [x for x in extra if x["person"]]


# ---------------------------------------------------------------- الكتابة
def write(cfg, people, slots, alerts, outdir):
    import xlsxwriter
    outdir.mkdir(parents=True, exist_ok=True)
    title = re.sub(r"[^\w .-]", " ", cfg.get("event", "الحملة")).strip()
    color = cfg.get("color", "#1F5C57")
    shifts, roles = cfg["shifts"], cfg["roles"]

    def book(path):
        wb = xlsxwriter.Workbook(str(path), {"strings_to_formulas": False, "strings_to_urls": False})
        def F(**k):
            return wb.add_format({"font_name": "Arial", "font_size": 11, "valign": "vcenter", "align": "right",
                                  "reading_order": 2, **k})
        line = dict(border=1, border_color="#D9DEDD")
        return wb, dict(title=F(bold=True, font_size=16, font_color=color), sub=F(font_color="#5B6664"),
                        head=F(bold=True, bg_color=color, font_color="#FFFFFF", text_wrap=True, **line),
                        cell=F(text_wrap=True, **line), mid=F(align="center", **line), bold=F(bold=True, text_wrap=True, **line),
                        phone=F(align="center", num_format="@", font_color="#1155CC", underline=1, **line),
                        band=F(bold=True, bg_color="#E8EFEE", font_color=color, **line),
                        bandb=F(bold=True, bg_color="#F3E9D8", font_color="#7A5A1E", **line),
                        pick=F(align="center", bold=True, bg_color="#DDE3E2", font_color="#33403E", num_format='@"  ▼"', border=2, border_color="#9AA8A5"),
                        on=F(bg_color="#1E8E3E", font_color="#FFFFFF"), off=F(bg_color="#C5221F", font_color="#FFFFFF"),
                        bad=F(bg_color="#FCE8E6", font_color="#A50E0E"), good=F(bg_color="#E3F3E6"),
                        vac=F(bg_color="#FFF3CD"), warn=F(text_wrap=True, valign="top"))

    def page(ws, widths, land=False):
        ws.right_to_left(); ws.hide_gridlines(2); ws.set_paper(9); ws.fit_to_pages(1, 0); ws.set_margins(.4, .4, .5, .5)
        if land:
            ws.set_landscape()
        for i, w in enumerate(widths):
            ws.set_column(i, i, w)

    main = outdir / f"توزيع {title}.xlsx"
    wb, f = book(main)
    summ, dist = wb.add_worksheet("الملخص"), wb.add_worksheet("التوزيع")
    lead = {t: wb.add_worksheet(f"ليدر {n}") for t, n in TYPES.items()}
    rank = wb.add_worksheet("ترتيب الأولوية")
    lists = wb.add_worksheet("قوائم")
    lists.hide()
    # صفحات الليدرز
    last = {}
    for ci, (t, ws) in enumerate(lead.items()):
        opts = [r["name"] for r in roles if r["type"] == t] + [BACKUP]
        for i, o in enumerate(opts):
            lists.write_string(i, ci, o)
        page(ws, [5, 17, 28, 30, 16, 18, 28])
        ws.write_string(0, 0, f"تحضير {TYPES[t]}", f["title"])
        ws.write_string(1, 0, f"اضغط خانة الحضور واختر من القائمة. لو اعتذر أحد، غيّر ركن شخص من {BACKUP} تحت إلى الركن الناقص.", f["sub"])
        ws.set_row(0, 28)
        for c, h in enumerate(["م", "الشفت", "الركن / المهمة", "الاسم", "الجوال", "الحضور (اضغط)", "ملاحظات"]):
            ws.write_string(3, c, h, f["head"])
        rows = [x for x in slots if x["role"]["type"] == t]
        order = {o: i for i, o in enumerate(opts)}
        rows.sort(key=lambda x: (order[x["role"]["name"]], -(x["person"] or {"score": -1})["score"]))
        r, spans = 4, []
        # الأساسيون لكل شفت أولًا، ثم الباك اب في قسم مستقل أسفل الصفحة
        for backup in (False, True):
            for s in shifts:
                part = [x for x in rows if x["shift"] is s and x["backup"] == backup]
                if not part:
                    continue
                if r > 4:
                    r += 1
                info = f"{BACKUP} {s['name']}" if backup else " | ".join(x for x in (s["name"], s.get("time", ""), s.get("place", "")) if x)
                bf = f["bandb"] if backup else f["band"]
                ws.merge_range(r, 0, r, 6, "", bf)
                ws.write_string(r, 0, info, bf)
                ws.set_row(r, 26)
                r += 1
                start = r
                for i, x in enumerate(part, 1):
                    p = x["person"]
                    ws.write_number(r, 0, i, f["mid"])
                    ws.write_string(r, 1, s["name"], f["cell"])
                    ws.write_string(r, 2, x["role"]["name"], f["bold"])
                    ws.write_string(r, 3, p["name"] if p else VACANT, f["cell"])
                    if p and p["intl"]:
                        ws.write_url(r, 4, "https://wa.me/" + p["intl"], f["phone"], p["phone"])
                    else:
                        ws.write_string(r, 4, p["phone"] if p else "", f["mid"])
                    ws.write_string(r, 5, WAIT if p else "", f["pick"])
                    ws.write_string(r, 6, "، ".join(p["notes"]) if p else "", f["cell"])
                    ws.set_row(r, 26)
                    r += 1
                spans.append((start, r - 1))
        end = max(r - 1, 4)
        last[t] = end + 1
        for a, z in spans:
            ws.data_validation(a, 5, z, 5, {"validate": "list", "source": [HERE, WAIT, OUT], "error_title": "اختر من القائمة",
                                            "error_message": f"الخيارات: {HERE}، {WAIT}، {OUT}"})
            ws.data_validation(a, 2, z, 2, {"validate": "list", "source": f"='قوائم'!${'AB'[ci]}$1:${'AB'[ci]}${len(opts)}"})
            for val, fm in ((HERE, "on"), (OUT, "off")):
                ws.conditional_format(a, 5, z, 5, {"type": "formula", "criteria": f'=$F{a+1}="{val}"', "format": f[fm], "stop_if_true": True})
            for crit, fm in ((f'=$D{a+1}="{VACANT}"', "vac"), (f'=$F{a+1}="{HERE}"', "good"), (f'=$F{a+1}="{OUT}"', "bad")):
                ws.conditional_format(a, 0, z, 6, {"type": "formula", "criteria": crit, "format": f[fm], "stop_if_true": True})
        ws.freeze_panes(4, 0)
        ws.repeat_rows(3)
    # الملخص
    page(summ, [28, 14, 12, 12, 12, 12])
    summ.set_row(0, 30)
    summ.write_string(0, 0, cfg.get("event", "الحملة"), f["title"])
    summ.write_string(1, 0, " | ".join(x for x in (cfg.get("date", ""), cfg.get("place", "")) if x), f["sub"])
    r = 3
    for s in shifts:
        info = " | ".join(x for x in (s["name"], s.get("time", ""), s.get("place", "")) if x)
        summ.merge_range(r, 0, r, 5, "", f["band"]); summ.write_string(r, 0, info, f["band"]); summ.set_row(r, 24)
        for c, h in enumerate(["الركن / المهمة", "النوع", "المطلوب", "الموزع", "حضر", "الناقص"]):
            summ.write_string(r + 1, c, h, f["head"])
        r += 2
        first = r
        for ro in roles:
            here = [x for x in slots if x["shift"] is s and x["role"] is ro]
            if not here:
                continue
            q = f"'ليدر {TYPES[ro['type']]}'!"
            e = last[ro["type"]]
            esc = lambda z: z.replace('"', '""')
            b = f'{q}$B$5:$B${e},"{esc(s["name"])}",{q}$C$5:$C${e},$A{r+1}'
            got = sum(1 for x in here if x["person"])
            summ.write_string(r, 0, ro["name"], f["bold"])
            summ.write_string(r, 1, "متحدث" if ro["type"] == "speaker" else "منظم", f["mid"])
            summ.write_number(r, 2, len(here), f["mid"])
            summ.write_formula(r, 3, f'=COUNTIFS({b},{q}$D$5:$D${e},"<>{VACANT}",{q}$F$5:$F${e},"<>{OUT}")', f["mid"], got)
            summ.write_formula(r, 4, f'=COUNTIFS({b},{q}$F$5:$F${e},"{HERE}")', f["mid"], 0)
            summ.write_formula(r, 5, f"=MAX(0,C{r+1}-D{r+1})", f["mid"], len(here) - got)
            r += 1
        tot = [x for x in slots if x["shift"] is s and not x["backup"]]
        got = sum(1 for x in tot if x["person"])
        summ.write_string(r, 0, "المجموع", f["band"]); summ.write_string(r, 1, "", f["band"])
        for c, v in ((2, len(tot)), (3, got), (4, 0), (5, len(tot) - got)):
            L = "ABCDEF"[c]
            summ.write_formula(r, c, f"=SUM({L}{first+1}:{L}{r})", f["band"], v)
        summ.conditional_format(first, 5, r, 5, {"type": "cell", "criteria": ">", "value": 0, "format": f["bad"]})
        r += 2
    # التوزيع
    page(dist, [28] + [38] * len(shifts), True)
    dist.set_row(0, 30)
    dist.write_string(0, 0, f"توزيع {cfg.get('event', 'الحملة')}", f["title"])
    dist.write_string(2, 0, "الركن / المهمة", f["head"])
    for c, s in enumerate(shifts):
        dist.write_string(2, c + 1, "\n".join(x for x in (s["name"], s.get("time", ""), s.get("place", "")) if x), f["head"])
    dist.set_row(2, 52)
    r = 3
    groups = [(label, "band", [(ro["name"], [x for x in slots if x["role"] is ro]) for ro in roles if ro["type"] == t])
              for t, label in TYPES.items()]
    groups.append((BACKUP, "bandb", [(f"{BACKUP} {label}", [x for x in slots if x["backup"] and x["role"]["type"] == t])
                                     for t, label in TYPES.items()]))
    for label, fm, lines in groups:
        if not any(xs for _, xs in lines):
            continue
        if fm == "bandb":
            r += 1
        dist.merge_range(r, 0, r, len(shifts), "", f[fm]); dist.write_string(r, 0, label, f[fm]); dist.set_row(r, 22); r += 1
        for name, xs in lines:
            cols = [[x["person"]["name"] if x["person"] else VACANT for x in xs if x["shift"] is s] for s in shifts]
            dist.write_string(r, 0, name, f["bold"])
            for c, ns in enumerate(cols):
                dist.write_string(r, c + 1, "\n".join(ns) or "-", f["cell"])
            dist.set_row(r, 16 * max(1, *map(len, cols)) + 8)
            r += 1
    dist.set_portrait(); dist.fit_to_pages(1, 1)
    dist.freeze_panes(3, 1)

    # ترتيب الأولوية: من الأعلى إلى الأقل
    ws = rank
    pts = [("age", "السن"), ("team", "الفريق"), ("university", "الجامعة"), ("experience", "الخبرة")]
    if any("structure" in s["columns"] for s in cfg["sources"]):
        pts.insert(0, ("structure", "الهيكلة"))
    tc = 4 + len(pts)                  # عمود المجموع
    page(ws, [9, 30, 15, 13, *[10] * len(pts), 10, 34, 40, 28], True)
    ws.set_row(0, 30)
    ws.write_string(0, 0, "ترتيب الأعضاء حسب الأولوية", f["title"])
    ws.write_string(1, 0, "من الأعلى أولوية إلى الأقل. الأرقام نقاط، وعند التساوي يتقدم الأسبق تسجيلًا.", f["sub"])
    heads = ["الترتيب", "الاسم", "الجوال", "العمر / السنة", *[n for _, n in pts], "المجموع", "الرغبات", "النتيجة", "ملاحظات"]
    for c, h in enumerate(heads):
        ws.write_string(3, c, h, f["head"])
    where = {}
    for x in slots:
        if x["person"]:
            where.setdefault(id(x["person"]), []).append(x)
    for i, p in enumerate(sorted(people, key=lambda p: (-p["score"], p["order"])), 1):
        xs = where.get(id(p), [])
        res = " + ".join(f"{x['shift']['name']}: {x['role']['name']}" for x in xs) or "ما توزع"
        notes = list(p["notes"])
        if not p["shifts"]:
            notes.append("وقته ما انفهم")
        if p["prefs"] and any(not x["backup"] and x["role"]["name"] not in p["prefs"] for x in xs):
            notes.append("خارج رغباته")
        for x in xs:
            k = p.get("part", {}).get((x["role"]["type"], x["shift"]["name"]))
            if k:
                notes.append(f"أخذ رغبة المشاركة رقم {k + 1}")
        r = i + 3
        ws.write_number(r, 0, i, f["mid"])
        for c, v in ((1, p["name"]), (2, p["phone"]), (3, str(p["age"] or p["year"])), (tc + 1, "، ".join(p["pref_text"])), (tc + 2, res), (tc + 3, "، ".join(notes))):
            ws.write_string(r, c, v, f["cell"])
        for c, (k, _) in enumerate(pts, 4):
            ws.write_number(r, c, p["pts"][k], f["mid"])
        ws.write_formula(r, tc, f"=SUM(E{r+1}:{chr(64 + tc)}{r+1})", f["mid"], p["score"])
        ws.set_row(r, 24)
    ws.freeze_panes(4, 2)
    ws.autofilter(3, 0, len(people) + 3, len(heads) - 1)
    wb.close()
    return [main]


def check(slots):
    per = Counter((x["shift"]["name"], id(x["person"])) for x in slots if x["person"])
    if any(n > 1 for n in per.values()):
        die("شخص مكرر في نفس الشفت")
    if any(x["person"] and not x["backup"] and not allowed(x["person"], x) for x in slots):
        print("تنبيه: فيه تثبيت يخالف وقت الشخص أو شروط المهمة")


def main():
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    if sys.argv[1] == "inspect":
        import openpyxl
        p = Path(sys.argv[2])
        if p.suffix.lower() != ".csv":
            print("الصفحات:", openpyxl.load_workbook(p, read_only=True).sheetnames)
        head, rows = read(p, sys.argv[3] if len(sys.argv) > 3 else None)
        print("عدد الردود:", len(rows))
        for i, h in enumerate(head):
            c = Counter(clean(r[i]) for r in rows)
            top = " | ".join(f"{k or '(فارغ)'} ×{n}" for k, n in c.most_common(12)) if len(c) <= 25 else "مثال: " + " | ".join(list(c)[:3])
            print(f"- {h}  [{len(c)} قيمة]  {top}")
        return
    cp = Path(sys.argv[2])
    cfg = json.loads(cp.read_text(encoding="utf-8"))
    for r in cfg["roles"]:
        if r.get("type") not in TYPES or r["name"] == BACKUP:
            die(f"نوع المهمة لازم speaker أو organizer: {r}")
    if len({r["name"] for r in cfg["roles"]}) < len(cfg["roles"]):
        die("فيه اسمين متشابهين في roles")
    alerts = []
    people = load(cfg, cp.parent, alerts)
    score(people, {**dict(age=25, team=25, university=25, experience=25), **cfg.get("weights", {})})
    if any("university" in s["columns"] for s in cfg["sources"]) and cfg.get("weights", {}).get("university", 25) and not any(p["university"] for p in people):
        alerts.append("ما طابق أحد home_university، فأولوية الجامعة ما انحسبت لأحد. راجع الكلمات في الإعدادات")
    slots = assign(cfg, people, alerts)
    check(slots)
    files = write(cfg, people, slots, alerts, Path(sys.argv[3] if len(sys.argv) > 3 else "."))
    core = [x for x in slots if not x["backup"]]
    placed = {id(x["person"]) for x in slots if x["person"]}
    ranked = [x for x in core if x["person"] and x["person"]["prefs"]]
    print(f"المسجلين بعد التنظيف: {len(people)} | الخانات: {len(core)} | المعبأ: {sum(1 for x in core if x['person'])}"
          f" | باك اب: {len(slots) - len(core)} | ما توزعوا: {sum(1 for p in people if id(p) not in placed)}")
    print(f"أخذوا الرغبة الأولى: {sum(1 for x in ranked if x['person']['prefs'].get(x['role']['name']) == 0)}"
          f" | أي رغبة: {sum(1 for x in ranked if x['role']['name'] in x['person']['prefs'])} | من أصل {len(ranked)}")
    part = Counter(x["person"]["part"].get((x["role"]["type"], x["shift"]["name"])) for x in core if x["person"] and "part" in x["person"])
    if part:
        print("رغبات المشاركة: " + " | ".join(f"رقم {k + 1}: {n}" for k, n in sorted(part.items(), key=lambda z: (z[0] is None, z[0])) if k is not None))
    print("تنبيهات:", *(alerts or ["لا يوجد"]), sep="\n- ")
    print("الملفات:", *files, sep="\n")


if __name__ == "__main__":
    main()
