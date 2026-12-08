"""
Builds excel/OfferBoard.xlsx from scratch.

I got tired of fixing the sheet by hand every time I wanted to move a chart,
so the whole thing lives here now. Run it, open the file, done.

    python scripts/make_art.py      # only if you change the leaves
    python scripts/build_excel.py
"""

import datetime as dt
import json
import os
import sys
import re
from collections import defaultdict
from pathlib import Path

import xlsxwriter
from xlsxwriter.utility import xl_range, xl_rowcol_to_cell

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "excel" / "OfferBoard.xlsx"
ART = ROOT / "docs" / "art"

SANS = "Aptos"
SERIF = "Georgia"
FIRST, LAST = 5, 10004  # task rows on the Tasks sheet (header on row 4). room for 10,000 tasks

# ------------------------------------------------------------------ palette
# warm paper + garden colours. light is the base look; dark gets layered on
# with conditional formatting so the theme switch works with macros off too.
L = dict(bg="#EFE9DC", panel="#FBF8F1", text="#2F3A28", muted="#857F6E", line="#E6DECD")
D = dict(bg="#13160F", panel="#1D2119", text="#EEEADB", muted="#A6A991", line="#30372A")

# name: (light tint, light deep, dark tint, dark deep, chart colour)
# dark mode isn't just "light but black": each hue gets a deep moss-tinted
# background and a brighter text colour so the cards still feel like a set
HUES = {
    "sage":    ("#E4E9D5", "#557043", "#28341F", "#B7D69B", "#82A566"),
    "blue":    ("#E2E8EF", "#4C6C95", "#212C38", "#A8C6EC", "#7FA0CC"),
    "mustard": ("#F4E7C5", "#9A6F17", "#393015", "#F0CF7A", "#DDAE45"),
    "terra":   ("#F3DED1", "#A9553A", "#3C2619", "#F2AA88", "#D27B52"),
    "lilac":   ("#ECE5F3", "#7A62A0", "#2C2639", "#D0BDEE", "#AE97D0"),
    "stone":   ("#ECE7DC", "#77715F", "#262A20", "#CAC6B0", "#B7B09D"),
}
TINT = {k: v[0] for k, v in HUES.items()}
DEEP = {k: v[1] for k, v in HUES.items()}
CHART = {k: v[4] for k, v in HUES.items()}
AXIS = "#8E8877"  # readable on both backgrounds

# every light colour -> its dark twin. anything not in here stays as is
DARKMAP = {L[k]: D[k] for k in L}
for _, (lt, ld, dt_, dd, _c) in HUES.items():
    DARKMAP[lt] = dt_
    DARKMAP[ld] = dd

CATEGORIES = ["Internship", "Job", "Project", "Profile", "Learning", "Extra"]
STAGES = ["Not started", "In progress", "Applied", "OA / Test",
          "Interview", "Offer", "Rejected", "Done"]
PRIORITY = ["High", "Medium", "Low"]
HEALTH = ["Overdue", "Due soon", "On track", "No date", "Closed"]

STAGE_HUE = {"Not started": "stone", "In progress": "mustard", "Applied": "blue", "OA / Test": "lilac",
             "Interview": "sage", "Offer": "sage", "Rejected": "terra", "Done": "lilac"}
HEALTH_HUE = {"Overdue": "terra", "Due soon": "mustard", "On track": "sage", "No date": "blue", "Closed": "lilac"}
PRIORITY_HUE = {"High": "terra", "Medium": "mustard", "Low": "stone"}
CATEGORY_HUE = ["sage", "blue", "mustard", "terra", "lilac", "stone"]

FUNNEL = ["Not started", "In progress", "Applied", "OA / Test", "Interview", "Offer"]

# one line per week of the year. wrote these myself, cheesy on purpose
QUOTES = [
    "Small steps still move you forward.", "One good application beats ten rushed ones.",
    "You're allowed to be a work in progress.", "Rejections are just redirections with bad manners.",
    "Show up today. Future you is watching.", "The inbox is quiet until it isn't.",
    "Done is a skill. Practice it.", "Your projects talk when you're not in the room.",
    "Ship the thing, then make it pretty.", "Consistency is louder than talent.",
    "Every no gets you closer to the yes.", "Curiosity got you here. Let it take you further.",
    "Build things you'd want to read about.", "Learn it, build it, explain it.",
    "Nobody starts ready. They just start.", "Your pace is still a pace.",
    "Make it work, make it right, then make it yours.", "Today's tiny task is tomorrow's interview story.",
    "Doubt less, apply more.", "Update the resume now, thank yourself later.",
    "A clear README opens more doors than you think.", "Discipline is remembering what you want.",
    "Keep the streak, not the stress.", "Plant now. Harvest later.",
    "Be the candidate you'd hire.", "Hard weeks build good stories.",
    "You don't need permission to build.", "Following up isn't annoying, it's professional.",
    "Rest is part of the plan.", "Stack small wins until they look like luck.",
    "Write the cover letter you'd want to read.", "Measure progress, not perfection.",
    "Every expert had a week one.", "Brave is clicking apply anyway.",
    "Your GitHub is a quiet portfolio. Keep it tidy.", "Just focus on the next right step.",
    "Momentum loves a to-do list.", "If it scares you a little, apply.",
    "Grow where you're planted, then repot.", "The work you skip shows up later.",
    "Celebrate the attempts, not just the offers.", "Better questions make better interviews.",
    "Let your projects do the bragging.", "Keep going. The plot is getting good.",
    "Show your thinking, not just your answers.", "Ten focused minutes still count.",
    "Learn loudly, share often.", "The goal isn't busy, it's better.",
    "Bloom on your own schedule.", "Finish strong, even if you started slow.",
    "Look how far the list has come.", "New year, same fire.",
]
FOCUS = [
    "send 3 tailored applications", "follow up on anything older than a week",
    "polish one project README", "a few practice problems every day",
    "refresh your LinkedIn headline + about", "ask one senior for a referral",
    "a mock interview with a friend", "add screenshots to one project",
    "clear out the oldest overdue tasks", "learn one tool from a JD you liked",
    "post once about something you built", "tidy your pinned GitHub repos",
]

# keyword -> platform name. LOOKUP(2,1/...) takes the last hit, so the
# generic ones go on top and the specific ones at the bottom
PLATFORMS = [
    ("myworkdayjobs", "Workday"), ("greenhouse", "Greenhouse"), ("lever.co", "Lever"),
    ("github.com", "GitHub"), ("glassdoor", "Glassdoor"), ("instahyre", "Instahyre"),
    ("cutshort", "Cutshort"), ("wellfound", "Wellfound"), ("unstop", "Unstop"),
    ("indeed", "Indeed"), ("naukri", "Naukri"), ("internshala", "Internshala"),
    ("aicte", "AICTE"), ("amazon.jobs", "Amazon Jobs"), ("careers.google", "Google Careers"),
    ("microsoft.com", "Microsoft Careers"), ("sony", "Sony Careers"), ("linkedin", "LinkedIn"),
]

# the public file ships empty: whoever downloads it starts at zero.
# (my real list lives in my_tasks.json on my laptop, never in the repo)
TODAY = dt.date.today()


def this_row(formula):
    # spell out Tasks[[#This Row],[Col]] in full. the [@Col] shorthand works in
    # excel but libreoffice chokes on it, and I want the file to open anywhere
    formula = re.sub(r"\[@\[([^\]]+)\]\]", r"Tasks[[#This Row],[\1]]", formula)
    return re.sub(r"\[@([^\[\]]+)\]", r"Tasks[[#This Row],[\1]]", formula)


def demo_rows():
    # fake history for the readme screenshots only (OFFERBOARD_DEMO=1).
    # the real file ships with just my tasks
    import random
    rnd = random.Random(7)
    today = dt.date.today()
    mon = today - dt.timedelta(days=today.weekday())
    out = []
    firms = ["Acme Labs", "Northwind", "Globex", "Initech", "Umbrella AI", "Stark Data", "Wayne Analytics"]
    roles = ["Data Science Intern", "ML Intern", "Data Analyst Intern", "AI Research Intern", "BI Intern"]
    for w in range(12):
        for _ in range(1 + w // 2 + rnd.randint(0, 2)):
            added = mon - dt.timedelta(days=7 * (12 - w) - rnd.randint(0, 6))
            stage = rnd.choice(["Applied"] * 4 + ["OA / Test", "Interview", "Rejected", "Done", "In progress"])
            closed = added + dt.timedelta(days=rnd.randint(5, 30)) if stage in ("Rejected", "Done") else None
            if closed and closed > today:
                closed = today
            out.append([None, "", "", rnd.choice(firms), rnd.choice(roles), None, "", "Internship", stage,
                        rnd.choice(PRIORITY), added, None, added + dt.timedelta(days=rnd.randint(7, 40)),
                        None, None, "", closed, None])
    return out


def col_px(width):
    # rough excel char-width -> pixel conversion, good enough for placing things
    return int(width * 7 + 5)


class Painter:
    """
    Writes cells in the light look and remembers what each one should turn
    into in dark mode. At the end it spits out one conditional format per
    (font, fill) pair. libreoffice only applies the first matching rule, so
    every cell gets exactly one complete dark rule instead of several layered ones.
    """

    def __init__(self, wb, ws):
        self.wb, self.ws = wb, ws
        self.cache = {}
        self.dark = defaultdict(list)       # single cells / merges
        self.dark_boxes = defaultdict(list)  # big background blocks, applied last

    def fmt(self, **kw):
        props = {"font_name": SANS, "font_size": 10, "valign": "vcenter",
                 "bg_color": L["panel"], "font_color": L["text"]}
        props.update(kw)
        key = tuple(sorted(props.items()))
        if key not in self.cache:
            self.cache[key] = self.wb.add_format(props)
        return self.cache[key], props

    def _remember(self, ref, props):
        font = DARKMAP.get(props["font_color"], props["font_color"])
        fill = DARKMAP.get(props["bg_color"], props["bg_color"])
        line = DARKMAP.get(props.get("bottom_color"), None)
        self.dark[(font, fill, line)].append(ref)

    def cell(self, ref, value="", formula=False, url=None, **kw):
        fm, props = self.fmt(**kw)
        if ":" in ref:
            self.ws.merge_range(ref, "", fm)
            first = ref.split(":")[0]
        else:
            first = ref
        if url:
            # HYPERLINK() instead of a real link so the text keeps my colours
            # (real links get painted blue in some apps no matter what)
            target = url.replace("internal:", "#")
            self.ws.write_formula(first, f'=HYPERLINK("{target}","{value}")', fm, value)
        elif formula:
            self.ws.write_formula(first, value, fm)
        elif value != "":
            self.ws.write(first, value, fm)
        elif ":" not in ref:
            self.ws.write_blank(first, None, fm)
        self._remember(ref, props)
        return fm

    def box(self, r1, c1, r2, c2, **kw):
        fm, props = self.fmt(**kw)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                self.ws.write_blank(r, c, None, fm)
        font = DARKMAP.get(props["font_color"], props["font_color"])
        fill = DARKMAP.get(props["bg_color"], props["bg_color"])
        self.dark_boxes[(font, fill, None)].append(xl_range(r1, c1, r2, c2))

    def flush(self, theme_ref="Theme"):
        for (font, fill, line), refs in list(self.dark.items()) + list(self.dark_boxes.items()):
            look = {"font_color": font, "bg_color": fill}
            if line:
                look.update(bottom=1, bottom_color=line)
            self.ws.conditional_format(refs[0], {
                "type": "formula", "criteria": f'={theme_ref}="Dark"', "multi_range": " ".join(refs),
                "format": self.wb.add_format(look)})


def load_mine(path):
    # my_tasks.json: a list of {"company":..., "role":..., ...}. dates as yyyy-mm-dd
    def day(v):
        return dt.date.fromisoformat(v) if v else None
    rows = []
    for t in json.loads(Path(path).read_text(encoding="utf-8")):
        rows.append((t.get("done", ""), t.get("link", ""), t.get("company", ""), t.get("role", ""),
                     t.get("location", ""), t.get("category", ""), t.get("stage", ""), t.get("priority", ""),
                     day(t.get("due")), t.get("notes", ""), day(t.get("closed")), day(t.get("added"))))
    return rows


def build(seed=None, out=OUT, name=""):
    seed = seed or []
    OUT = out
    OUT.parent.mkdir(parents=True, exist_ok=True)
    # links stay plain text, the Platform column is the clickable one
    wb = xlsxwriter.Workbook(str(OUT), {"strings_to_urls": False})
    wb.set_properties({"title": "OfferBoard", "author": "OfferBoard"})

    def f(base_kw=None, **kw):
        base = {"font_name": SANS, "font_size": 10, "valign": "vcenter"}
        base.update(base_kw or {})
        base.update(kw)
        return wb.add_format(base)

    dash = wb.add_worksheet("Dashboard")
    tasks = wb.add_worksheet("Tasks")
    data = wb.add_worksheet("_data")

    # ------------------------------------------------------------ _data
    # lists for dropdowns + every number the dashboard shows. hidden.
    hdr = f(bold=True)
    data.write("A1", "Theme", hdr)
    data.write_column("A3", ["Light", "Dark"])
    data.write("B1", "Category", hdr)
    data.write_column("B3", CATEGORIES)
    data.write("C1", "Stage", hdr)
    data.write_column("C3", STAGES)
    data.write("D1", "Priority", hdr)
    data.write_column("D3", PRIORITY)
    data.write("E1", "Done", hdr)
    data.write("E3", "✔")
    data.write("G1", "Platform key", hdr)
    data.write("H1", "Platform", hdr)
    for i, (k, v) in enumerate(PLATFORMS):
        data.write(2 + i, 6, k)
        data.write(2 + i, 7, v)
    pk_end = 2 + len(PLATFORMS)

    def rng(c):
        return f"Tasks!${c}${FIRST}:${c}${LAST}"

    STAGE, HEALTHC, CAT, ADDED, DUE = rng("I"), rng("O"), rng("H"), rng("K"), rng("M")

    data.write("J1", "Stage count", hdr)
    for i, _ in enumerate(STAGES):
        data.write_formula(2 + i, 9, f"=C{3 + i}")
        data.write_formula(2 + i, 10, f'=COUNTIF({STAGE},J{3 + i})')

    data.write("J12", "Health count", hdr)
    for i, h in enumerate(HEALTH):
        data.write(12 + i, 9, h)
        data.write_formula(12 + i, 10, f'=COUNTIF({HEALTHC},J{13 + i})')

    data.write("J19", "Category count", hdr)
    for i, _ in enumerate(CATEGORIES):
        data.write_formula(19 + i, 9, f"=B{3 + i}")
        data.write_formula(19 + i, 10, f'=COUNTIF({CAT},J{20 + i})')

    pct = f(num_format="0%")
    totals = [
        ("Total", f'=SUMPRODUCT((LEN({rng("C")})+LEN({rng("D")})+LEN({rng("E")})>0)*1)', None),
        ("Closed", "=K17", None),
        ("Open", "=N3-N4", None),
        ("Overdue", "=K13", None),
        ("Due in 7 days", f'=COUNTIFS({DUE},">="&TODAY(),{DUE},"<="&TODAY()+7,{HEALTHC},"<>Closed")', None),
        ("Interview+", "=K7+K8", None),
        ("Applied+", "=SUM(K5:K9)", None),
        ("Progress", "=IF(N3=0,0,N4/N3)", pct),
        ("Open (chart)", "=1-N10", pct),
        ("Interview rate", "=IF(N9=0,0,N8/N9)", pct),
        ("Added this week", f'=COUNTIFS({ADDED},">="&(TODAY()-WEEKDAY(TODAY(),3)))', None),
    ]
    # last 8 weeks, monday start (sparkline on the first card)
    data.write("J27", "Week of", hdr)
    datef = f(num_format="d mmm")
    for i in range(8):
        r = 27 + i
        data.write_formula(r, 9, f"=TODAY()-WEEKDAY(TODAY(),3)-{7 * (7 - i)}", datef)
        data.write_formula(r, 10, f'=TEXT(J{r + 1},"d mmm")')
        data.write_formula(r, 11, f'=COUNTIFS({ADDED},">="&J{r + 1},{ADDED},"<"&J{r + 1}+7)')

    data.write("Q1", "Weekly note", hdr)
    data.write_column("Q3", QUOTES)
    data.write("R1", "Focus", hdr)
    data.write_column("R3", FOCUS)

    # heatmap: 56 days -> x = week, y = weekday (monday on top). each level
    # column holds y only for its own days, -5 (off the chart) for the rest
    for c, h in zip("TUVWX", ["Day", "x", "y", "Added", "L0"]):
        data.write(f"{c}1", h, hdr)
    data.write("Y1", "L1", hdr)
    data.write("Z1", "L2", hdr)
    data.write("AA1", "L3+", hdr)
    for i in range(56):
        r = 3 + i
        data.write_formula(f"T{r}", f"=TODAY()-WEEKDAY(TODAY(),3)-49+{i}", datef)
        data.write(f"U{r}", i // 7 + 1)
        data.write(f"V{r}", 7 - i % 7)
        data.write_formula(f"W{r}", f'=COUNTIF({ADDED},T{r})')
        live = f"T{r}<=TODAY()"
        data.write_formula(f"X{r}", f"=IF(AND({live},W{r}=0),V{r},-5)")
        data.write_formula(f"Y{r}", f"=IF(AND({live},W{r}=1),V{r},-5)")
        data.write_formula(f"Z{r}", f"=IF(AND({live},W{r}=2),V{r},-5)")
        data.write_formula(f"AA{r}", f"=IF(AND({live},W{r}>=3),V{r},-5)")

    # funnel: padding pushes every bar to the centre
    data.write("AC1", "Funnel", hdr)
    data.write("AD1", "pad", hdr)
    data.write("AE1", "count", hdr)
    nfun = len(FUNNEL)
    for i, st in enumerate(FUNNEL):
        r = 3 + i
        data.write(f"AC{r}", st)
        data.write_formula(f"AE{r}", f"=COUNTIF({STAGE},AC{r})")
        data.write_formula(f"AD{r}", f"=(MAX($AE$3:$AE${2 + nfun})-AE{r})/2")

    # ---- forecasting
    # holt's linear exponential smoothing on tasks added per week.
    # rows 3-14 = the last 12 *finished* weeks (the model learns from these),
    # row 15 = this week (still filling up), rows 16-18 = the next 3 weeks.
    # alpha = how fast the level reacts, beta = how fast the trend reacts.
    # 80% band = forecast +/- 1.28 * error spread * sqrt(weeks ahead)
    CLOSED = rng("Q")
    mon = "(TODAY()-WEEKDAY(TODAY(),3))"
    for c, h in zip(["AG", "AH", "AI", "AJ", "AK", "AL", "AM", "AN", "AO", "AP", "AQ", "AR"],
                    ["Week of", "label", "added", "level", "trend", "fitted", "err^2",
                     "forecast", "high", "low", "chart actual", "chart forecast"]):
        data.write(f"{c}1", h, hdr)
    for i in range(16):
        r = 3 + i
        data.write_formula(f"AG{r}", f"={mon}+7*({i}-12)", datef)
        data.write_formula(f"AH{r}", f'=TEXT(AG{r},"d mmm")')
        h = i - 11  # weeks ahead, counted from the last finished week
        if i <= 12:
            data.write_formula(f"AI{r}", f'=COUNTIFS({ADDED},">="&AG{r},{ADDED},"<"&AG{r}+7)')
        else:
            data.write_formula(f"AI{r}", '=""')
        if i == 0:
            data.write_formula("AJ3", "=AI3")
            data.write("AK3", 0)
        elif i <= 11:
            data.write_formula(f"AJ{r}", f"=$AT$3*AI{r}+(1-$AT$3)*(AJ{r - 1}+AK{r - 1})")
            data.write_formula(f"AK{r}", f"=$AT$4*(AJ{r}-AJ{r - 1})+(1-$AT$4)*AK{r - 1}")
            data.write_formula(f"AL{r}", f"=AJ{r - 1}+AK{r - 1}")
            data.write_formula(f"AM{r}", f"=(AI{r}-AL{r})^2")
        if i <= 11:
            data.write_formula(f"AN{r}", '=""')
            data.write_formula(f"AO{r}", f"=AI{r}")
            data.write_formula(f"AP{r}", f"=AI{r}")
            data.write_formula(f"AR{r}", '=""')
        else:
            data.write_formula(f"AN{r}", f"=IF($AT$8,MAX(0,$AJ$14+{h}*$AK$14),$AT$16)")
            data.write_formula(f"AO{r}", f"=AN{r}+IF($AT$8,$AT$5*$AT$6*SQRT({h}),0)")
            data.write_formula(f"AP{r}", f"=MAX(0,AN{r}-IF($AT$8,$AT$5*$AT$6*SQRT({h}),0))")
            data.write_formula(f"AR{r}", f"=AN{r}")
        data.write_formula(f"AQ{r}", f"=AI{r}" if i <= 12 else '=""')

    open_ = "_data!$N$5"
    params = [
        ("alpha (level)", 0.5, None),
        ("beta (trend)", 0.3, None),
        ("z for 80% band", 1.28, None),
        ("error spread", "=SQRT(SUM(AM4:AM14)/9)", None),
        ("finished weeks of data", f'=IF(COUNT({ADDED})=0,0,MAX(0,INT(({mon}-MIN({ADDED}))/7)))', None),
        ("enough data?", "=AT7>=4", None),
        ("this week (forecast)", "=AN15", None),
        ("pace diff so far", "=ROUND(AI15-AN15*WEEKDAY(TODAY(),2)/7,0)", None),
        ("pace text", '=IF(NOT(AT8),"pace check unlocks after 4 weeks of data",'
                      'IF(AT10>=1,AT10&" ahead of pace this week",IF(AT10<=-1,-AT10&" behind pace, keep going",'
                      '"right on pace this week")))', None),
        ("forecast note", '=IF(AT8,"next week ≈ "&TEXT(AN16,"0.0")&"   ·   80%: "&TEXT(AP16,"0")&"–"&TEXT(AO16,"0"),'
                          '"rough guess for now · real forecast in "&(4-AT7)&" week"&IF(4-AT7=1,"","s"))', None),
        ("closed last 28 days", f'=COUNTIFS({CLOSED},">="&(TODAY()-28),{CLOSED},"<="&TODAY())', None),
        ("closing rate / week", "=AT13/4", None),
        ("clear-by date", f'=IF(AND(AT14>0,{open_}>0),TODAY()+7*{open_}/AT14,"")', datef),
        ("naive fallback", '=IFERROR(AVERAGEIF(AI3:AI14,">0"),0)', None),
        ("clear-by text", f'=IF(_data!$N$3=0,"add your first task to start",IF({open_}=0,"board is clear ✓",IF(AT14=0,"close a few to get a finish date",'
                          '"clear by ~"&TEXT(AT15,"d mmm"))))', None),
    ]
    data.write("AS1", "Forecast settings", hdr)
    for i, (label, v, nfm) in enumerate(params):
        r = 3 + i
        data.write(f"AS{r}", label)
        if isinstance(v, str):
            data.write_formula(f"AT{r}", v, nfm)
        else:
            data.write(f"AT{r}", v)
    data.write_comment("AT3", "0-1. higher = trusts the latest week more")
    data.write_comment("AT4", "0-1. higher = trend changes direction faster")

    data.write("M1", "Totals", hdr)
    for i, (label, fm_, nf) in enumerate(totals):
        data.write(2 + i, 12, label)
        data.write_formula(2 + i, 13, fm_, nf)
    data.hide()

    wb.define_name("Theme", "=Dashboard!$C$6")
    wb.define_name("Stages", f"=_data!$C$3:$C${2 + len(STAGES)}")
    wb.define_name("Categories", f"=_data!$B$3:$B${2 + len(CATEGORIES)}")
    wb.define_name("Priorities", "=_data!$D$3:$D$5")

    # ------------------------------------------------------------ Tasks
    tasks.hide_gridlines(2)
    # no frozen panes: the table header already replaces the A/B/C letters when
    # you scroll, and the freeze line shows up as an ugly white bar in dark mode
    tasks.set_default_row(24)
    tasks_bg = f(bg_color=L["bg"])
    tasks.set_column("A:Z", 10, tasks_bg)
    tasks.set_row(0, 38)
    tasks.set_row(1, 20)
    tasks.set_row(2, 10)
    tasks.set_row(3, 28)
    for r in range(FIRST - 1, FIRST - 1 + max(1, len(seed))):
        tasks.set_row(r, 24)

    tasks.write("B1", "Tasks", f(font_name=SERIF, font_size=24, font_color=L["text"], bg_color=L["bg"]))
    tasks.write("E1", "paste a job link → company, role, platform, date & time fill in by themselves",
                f(italic=True, font_color=L["muted"], bg_color=L["bg"]))
    tasks.write("B2", "stage / category / priority are dropdowns  ·  ✔ in Done closes a task  ·  "
                      "new rows join the table on their own",
                f(font_color=L["muted"], bg_color=L["bg"], font_size=9))

    head = f(bold=True, font_size=9, font_color=L["muted"], bg_color=L["panel"], align="left", indent=1,
             bottom=1, bottom_color=L["line"])
    body = dict(font_color=L["text"], bg_color=L["panel"], bottom=1, bottom_color=L["line"])
    fb = f(body, indent=1)
    fb_c = f(body, align="center")
    fb_link = f(body, font_color=L["muted"], font_size=9)
    fb_date = f(body, num_format="dd mmm yyyy", align="center")
    fb_time = f(body, num_format="hh:mm AM/PM", align="center")
    fb_days = f(body, num_format='+0"d";-0"d";"today"', align="center")
    fb_muted = f(body, font_color=L["muted"], indent=1)
    fb_bold = f(body, bold=True, indent=1)
    fb_plat = f(body, font_color=DEEP["sage"], bold=True, indent=1)

    platform = (
        '=IF([@Link]="","—",HYPERLINK([@Link],IFERROR(LOOKUP(2,1/ISNUMBER(SEARCH(_data!$G$3:$G$' + str(pk_end)
        + ',[@Link])),_data!$H$3:$H$' + str(pk_end) + '),'
        'LEFT(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE([@Link],"https://",""),"http://",""),"www.","")&"/",'
        'FIND("/",SUBSTITUTE(SUBSTITUTE(SUBSTITUTE([@Link],"https://",""),"http://",""),"www.","")&"/")-1))&"  ↗"))'
    )
    health = (
        '=IF(AND([@Link]="",[@Company]="",[@[Role / Task]]=""),"",'
        'IF(OR([@Done]="✔",[@Stage]="Done",[@Stage]="Offer",[@Stage]="Rejected"),"Closed",'
        'IF([@[Due Date]]="","No date",IF([@[Due Date]]<TODAY(),"Overdue",'
        'IF([@[Due Date]]-TODAY()<=3,"Due soon","On track")))))'
    )
    columns = [
        ("No.", 5, fb_c, '=IF(AND([@Link]="",[@Company]="",[@[Role / Task]]=""),"",ROW()-4)'),
        ("Done", 6, fb_c, None),
        ("Link", 28, fb_link, None),
        ("Company", 16, fb_bold, None),
        ("Role / Task", 30, fb, None),
        ("Platform", 16, fb_plat, platform),
        ("Location", 14, fb_muted, None),
        ("Category", 12, fb, None),
        ("Stage", 13, fb_c, None),
        ("Priority", 10, fb_c, None),
        ("Added On", 12, fb_date, None),
        ("Added At", 10, fb_time, None),
        ("Due Date", 12, fb_date, None),
        ("Days Left", 10, fb_days, '=IF(OR([@[Due Date]]="",[@Health]="Closed"),"",[@[Due Date]]-TODAY())'),
        ("Health", 11, fb_c, health),
        ("Notes", 34, fb_muted, None),
        ("Closed On", 12, fb_date, None),
        ("Key", 4, fb_muted, '=IF(OR([@Health]="Closed",[@Health]="",[@[Due Date]]=""),"",[@[Due Date]]+ROW()/100000)'),
    ]

    rows = [[None, done, link, comp, role, None, loc, cat, stage, prio, added or TODAY, None, due, None, None,
             notes, closed, None]
            for done, link, comp, role, loc, cat, stage, prio, due, notes, closed, added in seed]
    if os.environ.get("OFFERBOARD_DEMO"):
        rows += demo_rows()
    if not rows:
        # an excel table always needs one row, so start with a single blank one
        rows = [[None] * len(columns)]

    tasks.add_table(FIRST - 2, 0, FIRST - 2 + len(rows), len(columns) - 1, {
        "name": "Tasks",
        "style": "Table Style Light 1",
        "data": rows,
        "columns": [{"header": h, "format": fm, "header_format": head,
                     **({"formula": this_row(fx)} if fx else {})} for h, _, fm, fx in columns],
    })
    for i, (h, w, _, _) in enumerate(columns):
        tasks.set_column(i, i, w, tasks_bg, {"hidden": h == "Key"})

    end = LAST
    tasks.data_validation(f"B{FIRST}:B{end}", {"validate": "list", "source": ["✔"]})
    tasks.data_validation(f"H{FIRST}:H{end}", {"validate": "list", "source": "=Categories"})
    tasks.data_validation(f"I{FIRST}:I{end}", {"validate": "list", "source": "=Stages"})
    tasks.data_validation(f"J{FIRST}:J{end}", {"validate": "list", "source": "=Priorities"})
    for rng_ in (f"K{FIRST}:M{end}", f"Q{FIRST}:Q{end}"):
        tasks.data_validation(rng_, {"validate": "any", "input_title": "tip",
                                     "input_message": "Ctrl+; puts today's date in"})

    def pill_rules(ws, ref, anchor, mapping, extra_cond=""):
        # one rule per value per theme, soft tint behind deep text
        for text, hue in mapping.items():
            for theme in ("Light", "Dark"):
                tint, deep = (TINT[hue], DEEP[hue]) if theme == "Light" else (DARKMAP[TINT[hue]], DARKMAP[DEEP[hue]])
                ws.conditional_format(ref, {
                    "type": "formula",
                    "criteria": f'=AND(Theme="{theme}",{anchor}="{text}"{extra_cond})',
                    "format": wb.add_format({"font_color": deep, "bg_color": tint, "bold": True,
                                             "bottom": 1, "bottom_color": L["line"] if theme == "Light" else D["line"]})})

    pill_rules(tasks, f"O{FIRST}:O{end}", f"$O{FIRST}", HEALTH_HUE)
    pill_rules(tasks, f"I{FIRST}:I{end}", f"$I{FIRST}", STAGE_HUE)
    pill_rules(tasks, f"J{FIRST}:J{end}", f"$J{FIRST}", PRIORITY_HUE)

    def themed(ref, cond, fmt_light):
        for theme in ("Dark", "Light"):
            props = dict(fmt_light)
            if theme == "Dark":
                props = {k: DARKMAP.get(v, v) if "color" in k else v for k, v in props.items()}
                props["bg_color"] = D["panel"]
            props.update(bottom=1, bottom_color=D["line"] if theme == "Dark" else L["line"])
            tasks.conditional_format(ref, {"type": "formula", "criteria": f'=AND(Theme="{theme}",{cond})',
                                           "format": wb.add_format(props)})

    themed(f"C{FIRST}:G{end}", f'$O{FIRST}="Closed"', {"font_strikeout": True, "font_color": L["muted"]})
    themed(f"N{FIRST}:N{end}", f'ISNUMBER($N{FIRST}),$N{FIRST}<0', {"font_color": DEEP["terra"], "bold": True})
    themed(f"B{FIRST}:B{end}", f'$B{FIRST}="✔"', {"font_color": DEEP["sage"], "bold": True})
    themed(f"F{FIRST}:F{end}", f'$F{FIRST}<>""', {"font_color": DEEP["sage"], "bold": True})

    tasks.conditional_format(f"A{FIRST - 1}:R{FIRST - 1}", {
        "type": "formula", "criteria": '=Theme="Dark"',
        "format": wb.add_format({"bg_color": D["panel"], "font_color": D["muted"],
                                 "bottom": 1, "bottom_color": D["line"]})})
    tasks.conditional_format(f"A{FIRST}:R{end}", {
        "type": "formula", "criteria": f'=AND(Theme="Dark",$F{FIRST}<>"")',
        "format": wb.add_format({"bg_color": D["panel"], "font_color": D["text"],
                                 "bottom": 1, "bottom_color": D["line"]})})
    tasks.conditional_format("A1:AD1100", {
        "type": "formula", "criteria": '=Theme="Dark"',
        "format": wb.add_format({"bg_color": D["bg"], "font_color": D["text"]})})

    # ------------------------------------------------------------ Dashboard
    # layout, top to bottom:
    #   hero (title + nav)            | this week's note (changes every week)
    #   five cards, each with a tiny visual
    #   pipeline funnel | 8-week activity heatmap | health ring
    #   up next table               | forecast (holt + 80% band)
    #   3d category pie | the garden | quick actions
    p = Painter(wb, dash)
    dash.hide_gridlines(2)
    dash.hide_row_col_headers()
    dash.set_zoom(90)
    dash.activate()

    CW, GAP = 9.5, 2.5
    groups = ["BCD", "FGH", "JKL", "NOP", "RST"]
    widths = {"A": 2, "U": 2}
    for grp in groups:
        for c in grp:
            widths[c] = CW
    for c in "EIMQ":
        widths[c] = GAP
    bgf = f(bg_color=L["bg"])
    dash.set_column("A:AD", 10, bgf)
    for c, w in widths.items():
        dash.set_column(f"{c}:{c}", w, bgf)
    cpx, gpx = col_px(CW), col_px(GAP)
    one = 3 * cpx              # one group
    two = 6 * cpx + gpx        # two groups + the gap between

    heights = {0: 10, 1: 18, 2: 40, 3: 20, 4: 24, 5: 22, 6: 14,
               7: 22, 8: 22, 9: 22, 10: 22, 11: 8, 12: 14,
               13: 28, 28: 10, 29: 14,
               30: 28, 31: 20, 38: 10, 39: 14,
               40: 28, 53: 10, 54: 14, 55: 34}
    for r in range(56):
        default = 21 if 14 <= r <= 27 else 24 if 32 <= r <= 37 else 22 if 41 <= r <= 52 else 20
        dash.set_row(r, heights.get(r, default))

    on_bg = dict(bg_color=L["bg"])
    WEEK = "WEEKNUM(TODAY(),2)"

    # hero
    p.cell("B2:H2", f'="✿  OFFERBOARD   ·   WEEK "&{WEEK}&"   ·   "&UPPER(TEXT(TODAY(),"ddd d mmm"))',
           formula=True, font_size=8, bold=True, font_color=DEEP["sage"], **on_bg)
    p.cell("B3:H3", "Internship Hunt Tracker", font_name=SERIF, font_size=28, **on_bg)
    who = f", {name}" if name else ""
    p.cell("B4:H4", '=IF(HOUR(NOW())<12,"Good morning",IF(HOUR(NOW())<17,"Good afternoon","Good evening"))'
                    f'&"{who}. Paste a link, the board does the rest."', formula=True,
           font_color=L["muted"], **on_bg)
    p.cell("B5", "⌂  Overview", bold=True, font_size=9, align="center",
           font_color=DEEP["sage"], bg_color=TINT["sage"])
    p.cell("C5", "☰  Tasks", url="internal:'Tasks'!A1", font_size=9, align="center", bg_color=L["panel"])
    p.cell("D5", "◷  Up next", url="internal:'Dashboard'!B31", font_size=9, align="center",
           bg_color=L["panel"])
    p.cell("F5:G5", "⚡  Actions", url="internal:'Dashboard'!N41", font_size=9, align="center",
           bg_color=L["panel"])
    p.cell("B6", "◐  theme", font_size=8, font_color=L["muted"], **on_bg)
    p.cell("C6", os.environ.get("OFFERBOARD_THEME", "Light"), bold=True, font_size=9, align="center",
           font_color=DEEP["mustard"], bg_color=TINT["mustard"])
    dash.data_validation("C6", {"validate": "list", "source": "=_data!$A$3:$A$4",
                                "input_title": "Light or Dark", "input_message": "flip it, everything follows"})
    p.cell("D6:H6", "← switch me", font_size=8, italic=True, font_color=L["muted"], **on_bg)

    # this week's note. picks a new line + focus every monday from the lists in _data
    nq, nf = len(QUOTES), len(FOCUS)
    p.cell("J2:T2", f'="THIS WEEK\'S NOTE   ·   WEEK "&{WEEK}', formula=True, font_size=8, bold=True,
           font_color=DEEP["lilac"], bg_color=TINT["lilac"], indent=2)
    p.cell("J3:Q5", f'="“"&INDEX(_data!$Q$3:$Q${2 + nq},MOD({WEEK}-1,{nq})+1)&"”"', formula=True,
           font_name=SERIF, font_size=17, italic=True, text_wrap=True, font_color=L["text"],
           bg_color=TINT["lilac"], indent=2)
    p.cell("J6:Q6", f'="focus  →  "&INDEX(_data!$R$3:$R${2 + nf},MOD({WEEK}-1,{nf})+1)', formula=True,
           font_size=9, bold=True, font_color=DEEP["lilac"], bg_color=TINT["lilac"], indent=2)
    p.box(1, 17, 5, 19, bg_color=TINT["lilac"])
    dash.insert_image("R2", str(ART / "branch.png"),
                      {"x_scale": 0.36, "y_scale": 0.36, "x_offset": one - 100, "y_offset": 2,
                       "object_position": 1})

    # cards, each with its own little visual on the last line
    bar = lambda v: f'REPT("▰",ROUND({v}*10,0))&REPT("▱",10-ROUND({v}*10,0))'
    cards = [
        ("B", "D", "sage", '="TOTAL TASKS   ·   +"&_data!N13&" THIS WEEK"', "=_data!N3", "0", None, "spark"),
        ("F", "H", "blue", "IN PLAY", "=_data!N5", "0", "=_data!AT17", None),
        ("J", "L", "terra", "OVERDUE", "=_data!N6", "0",
         '=IF(_data!N6=0,"all clear ✓",REPT("●",MIN(_data!N6,10))&IF(_data!N6>10,"+",""))', None),
        ("N", "P", "lilac", "PROGRESS", "=_data!N10", "0%", f'={bar("_data!N10")}', None),
        ("R", "T", "mustard", "INTERVIEW RATE", "=_data!N12", "0%", f'={bar("_data!N12")}', None),
    ]
    for c1, c2, hue, label, fx, nfmt, visual, kind in cards:
        tint, deep = TINT[hue], DEEP[hue]
        p.cell(f"{c1}8:{c2}8", label, formula=label.startswith("="), font_size=8, bold=True, font_color=deep, bg_color=tint, indent=1)
        p.cell(f"{c1}9:{c2}10", fx, formula=True, font_name=SERIF, font_size=28, font_color=L["text"],
               bg_color=tint, num_format=nfmt, indent=1)
        if kind == "spark":
            p.cell(f"{c1}11:{c2}11", "", bg_color=tint)
            dash.add_sparkline(f"{c1}11", {"range": "_data!$L$28:$L$35", "type": "column",
                                           "series_color": CHART["sage"], "high_point": True,
                                           "high_color": CHART["mustard"], "max": "group"})
        else:
            p.cell(f"{c1}11:{c2}11", visual, formula=True, font_size=9, font_color=deep, bg_color=tint, indent=1)
        p.cell(f"{c1}12:{c2}12", "", bg_color=tint)

    def panel(c1, c2, r1, r2, title="", note="", icon_hue="sage"):
        p.box(r1, c1, r2, c2)
        if title:
            first = xl_rowcol_to_cell(r1, c1)
            p.cell(first, title, font_name=SERIF, font_size=13, indent=1)
        if note:
            p.cell(xl_rowcol_to_cell(r1, c2), note, font_size=8, align="right", font_color=L["muted"])

    panel(1, 7, 13, 28, "Pipeline funnel", "from idea to offer")
    panel(9, 15, 13, 28, "Activity", "last 8 weeks · one square = one day")
    panel(17, 19, 13, 28, "Health", "right now")
    panel(1, 11, 30, 38, "Up next", "")
    panel(13, 19, 30, 38, "Forecast", "")
    p.cell("P31:T31", "=_data!AT12", formula=True, font_size=8, align="right", font_color=DEEP["mustard"])
    panel(1, 7, 40, 53, "Where my time goes", "by category")
    panel(9, 11, 40, 53, "The garden", "")
    panel(13, 19, 40, 53, "Quick actions", "")

    # heatmap legend under the squares
    p.cell("J28:P28", "less  ░  ▒  ▓  █  more", font_size=8, align="right", font_color=L["muted"])

    # up next table
    KEY, ROLE, COMP, STG, HLT = rng("R"), rng("E"), rng("D"), rng("I"), rng("O")
    p.cell("K31:L31", "view all  →", url="internal:'Tasks'!A1", font_size=8, align="right",
           font_color=DEEP["sage"])
    hdr_kw = dict(font_size=8, bold=True, font_color=L["muted"], bottom=1, bottom_color=L["line"])
    p.cell("B32", "DUE", indent=1, **hdr_kw)
    p.cell("C32:F32", "TASK", indent=1, **hdr_kw)
    p.cell("G32:H32", "COMPANY", indent=1, **hdr_kw)
    p.cell("I32:J32", "STAGE", align="center", **hdr_kw)
    p.cell("K32", "HEALTH", align="center", **hdr_kw)
    p.cell("L32", "LEFT", align="center", **hdr_kw)
    row_kw = dict(bottom=1, bottom_color=L["line"])
    for k in range(1, 7):
        r = 32 + k
        key = f"SMALL({KEY},{k})"
        pos = f"MATCH({key},{KEY},0)"
        p.cell(f"B{r}", f'=IFERROR(INT({key}),"")', formula=True, num_format="dd mmm",
               font_color=L["muted"], indent=1, **row_kw)
        p.cell(f"C{r}:F{r}", f'=IFERROR(INDEX({ROLE},{pos}),"")', formula=True, indent=1, **row_kw)
        p.cell(f"G{r}:H{r}", f'=IFERROR(INDEX({COMP},{pos}),"")', formula=True, indent=1,
               font_color=L["muted"], **row_kw)
        p.cell(f"I{r}:J{r}", f'=IFERROR(INDEX({STG},{pos}),"")', formula=True, align="center", **row_kw)
        p.cell(f"K{r}", f'=IFERROR(INDEX({HLT},{pos}),"")', formula=True, align="center", **row_kw)
        p.cell(f"L{r}", f'=IFERROR(INT({key})-TODAY(),"")', formula=True, align="center", bold=True,
               num_format='+0"d";-0"d";"today"', **row_kw)
    pill_rules(dash, "I33:J38", "$I33", STAGE_HUE)
    pill_rules(dash, "K33:K38", "$K33", HEALTH_HUE)
    for theme in ("Light", "Dark"):
        tint, deep = (TINT["terra"], DEEP["terra"]) if theme == "Light" else (DARKMAP[TINT["terra"]], DARKMAP[DEEP["terra"]])
        dash.conditional_format("L33:L38", {
            "type": "formula", "criteria": f'=AND(Theme="{theme}",ISNUMBER($L33),$L33<0)',
            "format": wb.add_format({"font_color": deep, "bg_color": tint, "bold": True, "bottom": 1,
                                     "bottom_color": L["line"] if theme == "Light" else D["line"]})})

    # the garden: grows with how much of the board is closed
    stage = ('IF(_data!N10<0.1,{a},IF(_data!N10<0.3,{b},IF(_data!N10<0.6,{c},IF(_data!N10<0.9,{d},{e}))))')
    p.cell("J43:L47", "=" + stage.format(a='"🌰"', b='"🌱"', c='"🌿"', d='"🌷"', e='"🌳"'), formula=True,
           font_size=44, align="center")
    p.cell("J48:L48", "=" + stage.format(a='"just a seed"', b='"sprouting"', c='"growing"', d='"blooming"',
                                         e='"full garden"'),
           formula=True, font_name=SERIF, font_size=14, italic=True, align="center", font_color=DEEP["sage"])
    p.cell("J49:L50", '=_data!N4&" of "&_data!N3&" closed. close more to help it grow."', formula=True,
           font_size=8, align="center", text_wrap=True, font_color=L["muted"])
    p.cell("J51:L51", "=_data!AT11", formula=True, font_size=8, italic=True, align="center",
           font_color=DEEP["mustard"])
    p.cell("J52:L52", f'={bar("_data!N10")}', formula=True, font_size=10, align="center",
           font_color=DEEP["sage"])

    # quick actions as a 2x2 grid of soft buttons
    next_row = f"_data!$N$3+{FIRST}"
    btn = dict(font_size=10, indent=1)
    p.cell("N43:P44", f'=HYPERLINK("#\'Tasks\'!C"&{next_row},"＋  Add a task")', formula=True,
           bg_color=TINT["sage"], font_color=DEEP["sage"], bold=True, **btn)
    p.cell("R43:T44", "☰  All tasks", url="internal:'Tasks'!A1", bg_color=TINT["blue"],
           font_color=DEEP["blue"], bold=True, **btn)
    p.cell("N46:P47", "◐  Switch theme", url="internal:'Dashboard'!C6", bg_color=TINT["lilac"],
           font_color=DEEP["lilac"], bold=True, **btn)
    p.cell("R46:T47", "⇪  To Tableau", bg_color=TINT["mustard"], font_color=DEEP["mustard"], bold=True, **btn)
    dash.write_comment("R46", "Alt+F8 → ExportForTableau\nwrites tableau/tasks.csv", {"author": "OfferBoard"})
    p.cell("N49:Q52", "tip: paste any LinkedIn, Internshala or Naukri link on the Tasks tab and the row "
                      "fills itself. Alt+F8 lists every macro.", font_size=8, italic=True, text_wrap=True,
           font_color=L["muted"], indent=1, valign="top")
    dash.insert_image("S49", str(ART / "sprig-3.png"),
                      {"x_scale": 0.42, "y_scale": 0.42, "x_offset": 20, "y_offset": -6, "object_position": 1})

    # footer with a little vine
    p.cell("B56:T56", "OfferBoard  ·  made by Renaissance  ·  everything here updates on its own",
           font_size=8, align="center", font_color=L["muted"], **on_bg)
    dash.insert_image("B56", str(ART / "vine.png"),
                      {"x_scale": 0.5, "y_scale": 0.5, "x_offset": 0, "y_offset": 2, "object_position": 1})
    dash.insert_image("Q56", str(ART / "vine.png"),
                      {"x_scale": 0.5, "y_scale": 0.5, "x_offset": 0, "y_offset": 2, "object_position": 1})

    # dark layer: pills first so they win, then every painted cell, then the page
    p.flush()
    dash.conditional_format("A1:AD80", {"type": "formula", "criteria": '=Theme="Dark"',
                                        "format": wb.add_format({"bg_color": D["bg"]})})

    # ------------------------------------------------------------ charts
    # every chart is see-through so the panel colour underneath shows. that's
    # the whole trick that lets one set of charts work in both themes
    axis_font = {"name": SANS, "size": 9, "color": AXIS}
    clear = {"none": True}
    grid = {"visible": True, "line": {"color": AXIS, "transparency": 82, "width": 0.5}}

    def chart_base(ch, legend=False):
        ch.set_chartarea({"border": clear, "fill": clear})
        ch.set_plotarea({"border": clear, "fill": clear})
        if not legend:
            ch.set_legend({"none": True})
        return ch

    tall = 14 * 21

    # funnel: an invisible padding bar pushes each stage to the middle
    nfun = len(FUNNEL)
    ch = chart_base(wb.add_chart({"type": "bar", "subtype": "stacked"}))
    ch.add_series({"categories": f"=_data!$AC$3:$AC${2 + nfun}", "values": f"=_data!$AD$3:$AD${2 + nfun}",
                   "fill": clear, "border": clear})
    ch.add_series({"categories": f"=_data!$AC$3:$AC${2 + nfun}", "values": f"=_data!$AE$3:$AE${2 + nfun}",
                   "points": [{"fill": {"color": CHART[STAGE_HUE[s]]}, "border": clear} for s in FUNNEL],
                   "gap": 25,
                   "data_labels": {"value": True, "position": "center", "num_format": "0;;;",
                                   "font": {"name": SANS, "size": 9, "bold": True, "color": "#FFFFFF"}}})
    ch.set_x_axis({"visible": False, "major_gridlines": {"visible": False}})
    ch.set_y_axis({"num_font": axis_font, "reverse": True, "line": clear, "major_tick_mark": "none"})
    ch.set_size({"width": two, "height": tall})
    dash.insert_chart("B15", ch, {"object_position": 1})

    # heatmap: a scatter plot of square markers, one series per intensity.
    # days that don't belong to a level sit at y=-5, outside the visible range
    ch = chart_base(wb.add_chart({"type": "scatter"}))
    for col, color, transp in (("X", "#8E8877", 72), ("Y", "#A9C48E", 0), ("Z", CHART["sage"], 0),
                               ("AA", CHART["mustard"], 0)):
        ch.add_series({
            "categories": "=_data!$U$3:$U$58", "values": f"=_data!${col}$3:${col}$58",
            "marker": {"type": "square", "size": 17,
                       "fill": {"color": color, "transparency": transp}, "border": clear},
            "line": clear,
        })
    ch.set_x_axis({"min": 0.4, "max": 8.6, "visible": False, "major_gridlines": {"visible": False}})
    ch.set_y_axis({"min": 0.4, "max": 7.6, "visible": False, "major_gridlines": {"visible": False}})
    ch.set_plotarea({"border": clear, "fill": clear,
                     "layout": {"x": 0.04, "y": 0.04, "width": 0.92, "height": 0.86}})
    ch.set_size({"width": two, "height": tall})
    dash.insert_chart("J15", ch, {"object_position": 1})

    # health ring with the legend underneath
    ch = chart_base(wb.add_chart({"type": "doughnut"}), legend=True)
    ch.add_series({
        "categories": "=_data!$J$13:$J$17", "values": "=_data!$K$13:$K$17",
        "points": [{"fill": {"color": CHART[HEALTH_HUE[h]]}, "border": clear} for h in HEALTH],
    })
    ch.set_hole_size(62)
    ch.set_legend({"position": "bottom", "font": axis_font})
    ch.set_size({"width": one, "height": tall})
    dash.insert_chart("R15", ch, {"object_position": 1})

    # forecast: faded bars = what the model expects, solid bars = what
    # actually happened, dashed lines = the 80% band fanning out
    ch = chart_base(wb.add_chart({"type": "column"}), legend=True)
    ch.add_series({"name": "forecast", "categories": "=_data!$AH$3:$AH$18", "values": "=_data!$AR$3:$AR$18",
                   "fill": {"color": CHART["mustard"], "transparency": 60},
                   "border": {"color": CHART["mustard"], "dash_type": "dash", "width": 1}})
    ch.add_series({"name": "actual", "categories": "=_data!$AH$3:$AH$18", "values": "=_data!$AQ$3:$AQ$18",
                   "fill": {"color": CHART["sage"]}, "border": clear, "gap": 45, "overlap": 100})
    band = wb.add_chart({"type": "line"})
    for name, col in (("80% band", "AO"), ("", "AP")):
        band.add_series({"name": name or "low", "categories": "=_data!$AH$3:$AH$18",
                         "values": f"=_data!${col}$3:${col}$18",
                         "line": {"color": CHART["terra"], "dash_type": "dash", "width": 1.25},
                         "marker": {"type": "none"}})
    ch.combine(band)
    ch.set_x_axis({"num_font": {**axis_font, "size": 7}, "line": clear, "major_tick_mark": "none",
                   "interval_unit": 2})
    ch.set_y_axis({"num_font": axis_font, "major_gridlines": grid, "line": clear, "min": 0,
                   "major_tick_mark": "none"})
    ch.set_legend({"position": "top", "font": {**axis_font, "size": 8}, "delete_series": [3]})
    ch.set_size({"width": two, "height": 7 * 24 + 20})
    dash.insert_chart("N32", ch, {"object_position": 1})

    # category pie (also goes 3d)
    ch = chart_base(wb.add_chart({"type": "pie"}), legend=True)
    ch.add_series({
        "categories": f"=_data!$J$20:$J${19 + len(CATEGORIES)}",
        "values": f"=_data!$K$20:$K${19 + len(CATEGORIES)}",
        "points": [{"fill": {"color": CHART[h]}, "border": clear} for h in CATEGORY_HUE],
        "data_labels": {"value": True, "font": {"name": SANS, "size": 9, "bold": True, "color": "#FFFFFF"}},
    })
    ch.set_legend({"position": "right", "font": axis_font})
    ch.set_size({"width": two, "height": 12 * 22})
    dash.insert_chart("B42", ch, {"object_position": 1})

    dash.set_landscape()
    dash.fit_to_pages(1, 1)
    dash.print_area("A1:U56")
    tasks.set_landscape()
    tasks.fit_to_pages(1, 0)

    wb.close()
    make_3d(OUT)
    print("wrote", Path(OUT).relative_to(ROOT))


def make_3d(path):
    """
    xlsxwriter only does flat charts, so after saving I open the file and
    swap the pie chart xml for its 3d version. the rest of each
    chart (colours, labels, axes) stays exactly as built above.
    """
    import shutil
    import zipfile

    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            xml = zin.read(item.filename)
            if item.filename.startswith("xl/charts/chart"):
                s = xml.decode("utf-8")
                if "<c:pieChart>" in s:
                    s = s.replace("<c:pieChart>", "<c:pie3DChart>").replace("</c:pieChart>", "</c:pie3DChart>")
                    s = re.sub(r"<c:firstSliceAng [^>]*/>", "", s)
                    s = s.replace("<c:plotArea>", '<c:view3D><c:rotX val="40"/><c:rotY val="20"/>'
                                                  '<c:rAngAx val="0"/></c:view3D><c:plotArea>', 1)
                xml = s.encode("utf-8")
            zout.writestr(item, xml)
    shutil.move(tmp, path)


if __name__ == "__main__":
    # python scripts/build_excel.py                          -> excel/OfferBoard.xlsx with example rows
    # python scripts/build_excel.py my_tasks.json Renaissance -> excel/MyBoard.xlsx with my own list
    if len(sys.argv) > 1:
        build(load_mine(sys.argv[1]), ROOT / "excel" / "MyBoard.xlsx", sys.argv[2] if len(sys.argv) > 2 else "")
    else:
        build()
