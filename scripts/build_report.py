# -*- coding: utf-8 -*-
"""Generates the PBIR report (theme + 2 pages) for the Hospital Case-Mix & Revenue dashboard."""
import os, json, hashlib

ROOT = r"C:\Users\user\Desktop\Instant tasks\Graduation_project\PowerBI\HospitalCaseMix_v4"
RPT = os.path.join(ROOT, "HospitalCaseMix.Report")
DEF = os.path.join(RPT, "definition")
VC_SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/visualContainer/2.4.0/schema.json"
PAGE_SCHEMA = "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/page/2.1.0/schema.json"
THEME_FILE = "HospitalCaseMix_Theme.json"

# ---------------------------------------------------------------- palette (light: one calm blue + slate + red for risk)
BG, SIDEBAR, CARD, BORDER, GRID = "#F5F7FB", "#FFFFFF", "#FFFFFF", "#E2E8F0", "#E5E9F0"
INK, MUTED, SOFT = "#0F172A", "#475569", "#94A3B8"
ORANGE, ORANGE_LIGHT, ORANGE_DEEP = "#2563EB", "#93C5FD", "#1D4ED8"   # primary blue / tint / text-safe blue
DIM = "#CBD5E1"                                              # non-highlighted bars
NEUTRAL = "#64748B"                                          # comparison series (slate)
RISK = "#DC2626"                                             # the only warning color
TEAL = ORANGE
NAVY, NAVY_2, NAVY_3 = SIDEBAR, "#EEF2F7", "#E2E8F0"
CANVAS, ACCENT = BG, ORANGE
CASES = REVENUE = CMI = ORANGE
ALERT, WARN = RISK, NEUTRAL
CASE_TYPE_COLORS = {"Inpatient (IP)": ORANGE, "Day-Case (DC)": ORANGE_LIGHT, "Outpatient (OP)": NEUTRAL}
SEVERITY_COLORS = {"1 - Low": ORANGE_LIGHT, "2 - Moderate": ORANGE, "3 - High": RISK}
PAYER_MIX_COLORS = {"Insurance": ORANGE, "Corporate": NEUTRAL}
FONT, FONT_SB, FONT_B = "Segoe UI", "Segoe UI Semibold", "Segoe UI Bold"

def vid(key):  # stable 20-char ids
    return hashlib.sha1(key.encode()).hexdigest()[:20]

def w(path, obj):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(json.dumps(obj, indent=2, ensure_ascii=False) if not isinstance(obj, str) else obj)

# ---------------------------------------------------------------- expression helpers
def lit(v): return {"expr": {"Literal": {"Value": v}}}
def S(x): return lit("'" + str(x).replace("'", "''") + "'")
def D(x): return lit(f"{x}D")
def L(x): return lit(f"{x}L")
def B(x): return lit("true" if x else "false")
def C(hexv): return {"solid": {"color": S(hexv)}}
def M(name): return {"Measure": {"Expression": {"SourceRef": {"Entity": "_Measures"}}, "Property": name}}
def COL(ent, prop): return {"Column": {"Expression": {"SourceRef": {"Entity": ent}}, "Property": prop}}
def MC(name): return {"solid": {"color": {"expr": M(name)}}}
def MT(name): return {"expr": M(name)}

def proj(field, display=None):
    k = "Measure" if "Measure" in field else "Column"
    ent = field[k]["Expression"]["SourceRef"]["Entity"]
    prop = field[k]["Property"]
    p = {"field": field, "queryRef": f"{ent}.{prop}", "nativeQueryRef": prop}
    if k == "Column":
        p["active"] = True
    if display:
        p["displayName"] = display
    return p

def qref(field):
    k = "Measure" if "Measure" in field else "Column"
    return f'{field[k]["Expression"]["SourceRef"]["Entity"]}.{field[k]["Property"]}'

def props(**kw): return [{"properties": kw}]

def value_selector(field, value):
    return {"data": [{"scopeId": {"Comparison": {"ComparisonKind": 0, "Left": field,
                                                  "Right": {"Literal": {"Value": "'" + value + "'"}}}}}]}

def color_by_value(field, mapping):
    return [{"properties": {"fill": C(c)}, "selector": value_selector(field, v)} for v, c in mapping.items()]

def color_by_measure(measure):
    return [{"properties": {"fill": MC(measure)}, "selector": {"data": [{"dataViewWildcard": {"matchingOption": 1}}]}}]

# ---------------------------------------------------------------- container formatting
def card_container(title, subtitle=None, subtitle_measure=None, subtitle_color_measure=None, title_size=18):
    vco = {
        "title": props(show=B(True), text=S(title), fontColor=C(INK), fontSize=D(title_size),
                       fontFamily=S(FONT_SB), alignment=S("left")),
        "background": props(show=B(True), color=C(CARD), transparency=D(0)),
        "border": props(show=B(True), color=C(BORDER), radius=D(14), width=D(1)),
        "dropShadow": props(show=B(True), preset=S("Custom"), position=S("Outer"), color=C("#0F172A"),
                            transparency=D(92), shadowBlur=D(14), shadowDistance=D(3), shadowSpread=D(0), angle=D(90)),
        "padding": props(top=D(14), bottom=D(10), left=D(18), right=D(18)),
        "visualHeader": props(show=B(True), transparency=D(100), foreground=C(SOFT)),
    }
    if subtitle_measure:   # charts no longer carry a static subtitle line
        st = dict(show=B(True), fontColor=C(MUTED), fontSize=D(13), fontFamily=S(FONT), alignment=S("left"))
        st["text"] = MT(subtitle_measure) if subtitle_measure else S(subtitle)
        if subtitle_color_measure:
            st["fontColor"] = MC(subtitle_color_measure)
        vco["subTitle"] = [{"properties": st}]
    return vco

def bare_container():
    return {
        "title": props(show=B(False)),
        "background": props(show=B(False)),
        "border": props(show=B(False)),
        "dropShadow": props(show=B(False)),
        "visualHeader": props(show=B(False)),
        "padding": props(top=D(0), bottom=D(0), left=D(0), right=D(0)),
    }

def container(name, x, y, wd, ht, z, visual):
    return {"$schema": VC_SCHEMA, "name": name,
            "position": {"x": x, "y": y, "z": z, "height": ht, "width": wd, "tabOrder": z},
            "visual": visual}

# ---------------------------------------------------------------- common chart objects
def axis_objects(show_value_axis=False, horizontal=True):
    cat = props(show=B(True), showAxisTitle=B(False), fontSize=D(13), labelColor=C(MUTED), fontFamily=S(FONT))
    val = props(show=B(show_value_axis), showAxisTitle=B(False), fontSize=D(13), labelColor=C(MUTED),
                gridlineShow=B(show_value_axis), gridlineColor=C(GRID), gridlineStyle=S("dotted"),
                labelDisplayUnits=D(0))
    return {"categoryAxis": cat, "valueAxis": val}

def data_labels(color=INK, size=13, units=0, precision=None):
    p = dict(show=B(True), color=C(color), fontSize=D(size), fontFamily=S(FONT_SB), labelDisplayUnits=D(units))
    if precision is not None:
        p["labelPrecision"] = L(precision)
    return props(**p)

# ---------------------------------------------------------------- visual builders
ICON_SIZE = 64

def image_visual(name, pos, item):
    x, y, wd, ht, z = pos
    visual = {"visualType": "image",
              "objects": {"general": [{"properties": {"imageUrl": {"expr": {"ResourcePackageItem": {
                              "PackageName": "RegisteredResources", "PackageType": 1, "ItemName": item}}}}}],
                          "imageScaling": [{"properties": {"imageScalingType": S("Fit")}}]},
              "visualContainerObjects": bare_container(),
              "drillFilterOtherVisuals": True}
    return container(name, x, y, wd, ht, z, visual)

def kpi_card(name, pos, title, measure, color, subtitle_measure, subtitle_color_measure=None, value_size=44, icon=None):
    """Returns 3 visuals: frame (title + dynamic subtitle), sticker on the left, value to its right."""
    x, y, wd, ht, z = pos
    frame = {
        "visualType": "card",
        "query": {"queryState": {"Values": {"projections": [proj(M(measure))]}}},
        "objects": {
            "labels": props(color=C(CARD), fontSize=D(8), labelDisplayUnits=D(0)),   # value is drawn by the card below
            "categoryLabels": props(show=B(False)),
        },
        "visualContainerObjects": card_container(title, subtitle_measure=subtitle_measure,
                                                 subtitle_color_measure=subtitle_color_measure, title_size=14),
        "drillFilterOtherVisuals": True,
    }
    val_x = x + 18 + ICON_SIZE + 6
    value = {
        "visualType": "card",
        "query": {"queryState": {"Values": {"projections": [proj(M(measure))]}}},
        "objects": {
            "labels": props(color=C(ALERT if color == ALERT else INK), fontSize=D(value_size), fontFamily=S(FONT_SB), labelDisplayUnits=D(0),
                            **({"labelPrecision": L(2)} if measure == "Total Revenue" else {})),   # 8.52M, not a rounded 9M
            "categoryLabels": props(show=B(False)),
        },
        "visualContainerObjects": bare_container(),
        "drillFilterOtherVisuals": True,
    }
    out = [container(name, x, y, wd, ht, z, frame)]
    if icon:
        out.append(image_visual(vid(name + "-icon"), (x + 18, y + ht - ICON_SIZE - 16, ICON_SIZE, ICON_SIZE, z + 10), icon))
    out.append(container(vid(name + "-value"), val_x, y + 64, x + wd - 10 - val_x, ht - 70, z + 20, value))
    return out

def bar_chart(name, pos, title, subtitle, category, value, fill=None, fill_measure=None, sort_desc=True,
              tooltips=(), visual_type="clusteredBarChart", series=None, series_colors=None, label_units=0,
              label_precision=None, legend=False, sort_field=None, sort_dir="Descending"):
    x, y, wd, ht, z = pos
    qs = {"Category": {"projections": [proj(category)]}, "Y": {"projections": [proj(value)]}}
    if series is not None:
        qs["Series"] = {"projections": [proj(series)]}
    if tooltips:
        qs["Tooltips"] = {"projections": [proj(t) for t in tooltips]}
    objects = axis_objects()
    objects["labels"] = data_labels(units=label_units, precision=label_precision)
    if fill_measure:
        objects["dataPoint"] = color_by_measure(fill_measure)
    elif series_colors:
        objects["dataPoint"] = color_by_value(series, series_colors)
    elif fill:
        objects["dataPoint"] = props(fill=C(fill))
    objects["legend"] = props(show=B(legend), position=S("TopRight"), fontSize=D(13), labelColor=C(MUTED), showTitle=B(False))
    visual = {
        "visualType": visual_type,
        "query": {"queryState": qs,
                  "sortDefinition": {"sort": [{"field": sort_field or value, "direction": sort_dir}], "isDefaultSort": False}},
        "objects": objects,
        "visualContainerObjects": card_container(title, subtitle=subtitle),
        "drillFilterOtherVisuals": True,
    }
    return container(name, x, y, wd, ht, z, visual)

def donut(name, pos, title, subtitle, category, value, colors):
    x, y, wd, ht, z = pos
    visual = {
        "visualType": "donutChart",
        "query": {"queryState": {"Category": {"projections": [proj(category)]}, "Y": {"projections": [proj(value)]}}},
        "objects": {
            "dataPoint": color_by_value(category, colors),
            "labels": props(show=B(True), labelStyle=S("Percent of total"), color=C(INK), fontSize=D(13),
                            fontFamily=S(FONT_SB), labelPosition=S("outside")),
            "legend": props(show=B(True), position=S("Bottom"), fontSize=D(13), labelColor=C(MUTED), showTitle=B(False)),
            "slices": props(innerRadiusRatio=D(68)),
        },
        "visualContainerObjects": card_container(title, subtitle=subtitle),
        "drillFilterOtherVisuals": True,
    }
    return container(name, x, y, wd, ht, z, visual)

def line_chart(name, pos, title, subtitle, category, main, secondary, sort_field):
    x, y, wd, ht, z = pos
    visual = {
        "visualType": "lineChart",
        "query": {"queryState": {"Category": {"projections": [proj(category)]},
                                 "Y": {"projections": [proj(main), proj(secondary)]}},
                  "sortDefinition": {"sort": [{"field": sort_field, "direction": "Ascending"}], "isDefaultSort": False}},
        "objects": {
            **axis_objects(show_value_axis=True),
            "dataPoint": [{"properties": {"fill": C(CASES)}, "selector": {"metadata": qref(main)}},
                          {"properties": {"fill": C(WARN)}, "selector": {"metadata": qref(secondary)}}],
            "lineStyles": [{"properties": {"strokeWidth": D(3), "showMarker": B(True), "markerSize": D(5),
                                           "lineChartType": S("smooth")}},
                           {"properties": {"lineStyle": S("dashed"), "strokeWidth": D(2), "showMarker": B(False)},
                            "selector": {"metadata": qref(secondary)}}],
            "labels": [{"properties": {"show": B(True), "color": C(INK), "fontSize": D(13), "fontFamily": S(FONT_SB)}},
                       {"properties": {"showSeries": B(False)}, "selector": {"metadata": qref(secondary)}}],
            "legend": props(show=B(True), position=S("TopRight"), fontSize=D(13), labelColor=C(MUTED), showTitle=B(False)),
        },
        "visualContainerObjects": card_container(title, subtitle=subtitle),
        "drillFilterOtherVisuals": True,
    }
    return container(name, x, y, wd, ht, z, visual)

def scatter(name, pos, title, subtitle, details, legend_field, xm, ym, colors):
    x, y, wd, ht, z = pos
    visual = {
        "visualType": "scatterChart",
        "query": {"queryState": {
            "Category": {"projections": [proj(details)]},
            "Series": {"projections": [proj(legend_field)]},
            "X": {"projections": [proj(xm)]},
            "Y": {"projections": [proj(ym)]}}},
        "objects": {
            "categoryAxis": props(show=B(True), showAxisTitle=B(True), titleText=S("Length of stay (days)"),
                                  fontSize=D(13), labelColor=C(MUTED), titleColor=C(MUTED), gridlineShow=B(False)),
            "valueAxis": props(show=B(True), showAxisTitle=B(True), titleText=S("Revenue per case"),
                               fontSize=D(13), labelColor=C(MUTED), titleColor=C(MUTED), gridlineShow=B(True),
                               gridlineColor=C(GRID), gridlineStyle=S("dotted"), labelDisplayUnits=D(0)),
            "dataPoint": color_by_value(legend_field, colors),
            "markers": props(transparency=D(25)),
            "bubbles": props(bubbleSize=D(-8)),
            "legend": props(show=B(True), position=S("TopRight"), fontSize=D(13), labelColor=C(MUTED), showTitle=B(False)),
        },
        "visualContainerObjects": card_container(title, subtitle=subtitle),
        "drillFilterOtherVisuals": True,
    }
    return container(name, x, y, wd, ht, z, visual)

def slicer(name, pos, field, display, group, mode="Dropdown"):
    x, y, wd, ht, z = pos
    objects = {
        "data": props(mode=S(mode)),
        "header": props(show=B(True), fontColor=C(MUTED), textSize=D(11), fontFamily=S(FONT_SB), outline=S("None")),
        "items": props(fontColor=C(INK), background=C(BG), textSize=D(12), fontFamily=S(FONT), outline=S("None")),
    }
    if mode == "Dropdown":
        objects["selection"] = props(selectAllCheckboxEnabled=B(True), singleSelect=B(False))
    else:
        objects["date"] = props(fontColor=C(INK), background=C(BG), textSize=D(12))
        objects["slider"] = props(show=B(True), color=C(ACCENT))
    visual = {
        "visualType": "slicer",
        "query": {"queryState": {"Values": {"projections": [proj(field, display)]}}},
        "objects": objects,
        "visualContainerObjects": {**bare_container(), "padding": props(top=D(2), bottom=D(2), left=D(4), right=D(4))},
        "syncGroup": {"groupName": group, "fieldChanges": True, "filterChanges": True},
        "drillFilterOtherVisuals": True,
    }
    return container(name, x, y, wd, ht, z, visual)

def textbox(name, pos, paragraphs):
    x, y, wd, ht, z = pos
    visual = {"visualType": "textbox",
              "objects": {"general": [{"properties": {"paragraphs": paragraphs}}]},
              "visualContainerObjects": bare_container(),
              "drillFilterOtherVisuals": True}
    return container(name, x, y, wd, ht, z, visual)

def run(text, size, color, weight=None, family=FONT):
    st = {"fontFamily": family, "fontSize": f"{size}pt", "color": color}
    if weight:
        st["fontWeight"] = weight
    return {"value": text, "textStyle": st}

def para(*runs, align="left"):
    return {"textRuns": list(runs), "horizontalTextAlignment": align}

def shape(name, pos, fill, radius=0):
    x, y, wd, ht, z = pos
    visual = {"visualType": "shape",
              "objects": {
                  "shape": props(tileShape=S("rectangleRounded" if radius else "rectangle"), **({"roundEdge": D(radius)} if radius else {})),
                  "fill": [{"properties": {"show": B(True), "fillColor": C(fill), "transparency": D(0)}, "selector": {"id": "default"}}],
                  "outline": [{"properties": {"show": B(False)}, "selector": {"id": "default"}}]},
              "visualContainerObjects": bare_container(),
              "drillFilterOtherVisuals": True}
    return container(name, x, y, wd, ht, z, visual)

def nav_button(name, pos, label, target_page, active):
    x, y, wd, ht, z = pos
    fill = ORANGE if active else NAVY_2
    txt = "#FFFFFF" if active else INK
    visual = {"visualType": "actionButton",
              "objects": {
                  "icon": [{"properties": {"shapeType": S("blank")}, "selector": {"id": "default"}}],
                  "text": [{"properties": {"show": B(True)}},
                           {"properties": {"text": S(label), "fontColor": C(txt), "fontSize": D(12),
                                           "fontFamily": S(FONT_SB), "horizontalAlignment": S("left"),
                                           "leftMargin": D(18)}, "selector": {"id": "default"}},
                           {"properties": {"fontColor": C("#FFFFFF" if active else INK)}, "selector": {"id": "hover"}}],
                  "fill": [{"properties": {"show": B(True)}},
                           {"properties": {"fillColor": C(fill), "transparency": D(0)}, "selector": {"id": "default"}},
                           {"properties": {"fillColor": C(ORANGE if active else NAVY_3)}, "selector": {"id": "hover"}}],
                  "outline": [{"properties": {"show": B(False)}, "selector": {"id": "default"}}],
                  "shape": props(tileShape=S("rectangleRounded"), roundEdge=D(10)),
              },
              "visualContainerObjects": {
                  **bare_container(),
                  "visualLink": props(show=B(True), type=S("PageNavigation"), navigationSection=S(target_page)),
              },
              "drillFilterOtherVisuals": True}
    return container(name, x, y, wd, ht, z, visual)

# ---------------------------------------------------------------- fields
F_SPEC = COL("Dim_Specialty", "Specialty")
F_DOC = COL("Dim_Doctor", "Doctor_Name")
F_DOCTYPE = COL("Dim_Doctor", "Doctor_Type")
F_CASETYPE = COL("Dim_CaseType", "Case_Type_Name")
F_PAYER = COL("Dim_Payer", "Payer_Name")
F_PAYERMIX = COL("Dim_Payer", "Payer_Mix")
F_MONTHYEAR = COL("Dim_Date", "Month_Year")
F_MONTHSTART = COL("Dim_Date", "Month_Start")
F_GENDER = COL("Fact_Cases", "Gender_Label")
F_SEV = COL("Fact_Cases", "Severity_Label")
F_NAT = COL("Fact_Cases", "Nationality")
F_CASEKEY = COL("Fact_Cases", "Case_Key")

# ---------------------------------------------------------------- layout grid (1920 x 1080)
# BRD 4.1: global slicers fixed at the top of each page -> top bar (brand + page tabs) and a filter bar.
W, H = 1920, 1080
LEFT, RIGHT_MARGIN, GAP = 32, 32, 20
CONTENT_W = W - LEFT - RIGHT_MARGIN            # 1856
TOPBAR_H = 76
FILTER_Y, FILTER_H = 92, 88
KPI_Y, KPI_H = 196, 150
ROW1_Y, ROW1_H = KPI_Y + KPI_H + GAP, 340      # 366
ROW2_Y = ROW1_Y + ROW1_H + GAP                 # 726
ROW2_H = H - ROW2_Y - 24                       # 330
PAYER_COLORS = {"PureWin Insurance": ORANGE, "Goodhealth Insurance": "#60A5FA", "TotalHealth Insurance": "#1E3A8A",
                "Nextcare Insurance": ORANGE_LIGHT, "BlueMedic Charity": NEUTRAL, "Self-Pay Corporate": "#CBD5E1"}

def kpi_positions():
    wd = (CONTENT_W - 5 * GAP) / 6
    return [(round(LEFT + i * (wd + GAP)), KPI_Y, round(wd), KPI_H) for i in range(6)]

def row(y, h, widths):
    out, x = [], LEFT
    for wd in widths:
        out.append((x, y, wd, h))
        x += wd + GAP
    return out

PAGES = [
    {"id": vid("page-operational"), "name": "Operational Overview", "nav": "01   Operational Overview",
     "subtitle": "Case volume, specialty & doctor activity, case mix"},
    {"id": vid("page-financial"), "name": "Financial & Clinical Quality", "nav": "02   Financial & Clinical Quality",
     "subtitle": "Revenue, CMI-based complexity, care efficiency"},
]

def chrome(page_idx):
    """Top bar (brand + page tabs), page title and the 5 global BRD slicers - identical on every page."""
    p = PAGES[page_idx]
    pre = f"p{page_idx}-"
    v = []
    z = 0
    def nz():
        nonlocal z
        z += 100
        return z
    v.append(shape(vid(pre + "topbar"), (0, 0, W, TOPBAR_H, nz()), SIDEBAR))
    v.append(textbox(vid(pre + "brand"), (LEFT - 6, 10, 330, 60, nz()), [
        para(run("✚  CASE-MIX", 18, INK, "bold", FONT_B)),
        para(run("Hospital Revenue & Quality · 2025", 11, MUTED)),
    ]))
    nav_x = 380
    for i, pg in enumerate(PAGES):
        wd = 290 if i == 0 else 350
        v.append(nav_button(vid(pre + f"nav{i}"), (nav_x, 14, wd, 48, nz()), pg["nav"], pg["id"], i == page_idx))
        nav_x += wd + 12
    v.append(textbox(vid(pre + "legend"), (W - RIGHT_MARGIN - 600, 10, 600, 60, nz()), [
        para(run("●  Performance     ", 12, ORANGE_DEEP, "bold", FONT_SB), run("●  Comparison     ", 12, NEUTRAL, "bold", FONT_SB),
             run("●  Risk / gaps", 12, RISK, "bold", FONT_SB), align="right"),
    ]))
    v.append(textbox(vid(pre + "title"), (LEFT - 6, FILTER_Y, 600, FILTER_H, nz()), [
        para(run(p["name"], 26, INK, "bold", FONT_B)),
        para(run(p["subtitle"], 13, MUTED)),
    ]))
    # filter bar panel + slicers (BRD 4.1 order)
    fx = 648
    v.append(shape(vid(pre + "filterbar"), (fx - 12, FILTER_Y - 4, W - RIGHT_MARGIN - fx + 12, FILTER_H + 8, nz()), CARD, radius=12))
    slicers = [
        (F_MONTHSTART, "Date range (Month)", "sync_month", "Between"),
        (F_SPEC, "Specialty", "sync_specialty", "Dropdown"),
        (F_CASETYPE, "Case type", "sync_casetype", "Dropdown"),
        (F_PAYER, "Payer / Insurance type", "sync_payer", "Dropdown"),
        (F_GENDER, "Gender", "sync_gender", "Dropdown"),
    ]
    date_w = 330
    sw = (W - RIGHT_MARGIN - fx - date_w - 4 * 16) / 4
    sx = fx
    for i, (fld, disp, grp, mode) in enumerate(slicers):
        wd = date_w if i == 0 else sw
        v.append(slicer(vid(pre + grp), (round(sx), FILTER_Y + 4, round(wd), FILTER_H - 8, nz()), fld, disp, grp, mode))
        sx += wd + 16
    return v, z

def page_operational():
    v, z = chrome(0)
    k = kpi_positions()
    cards = [  # BRD 4.2 cards, same order
        ("TOTAL CASES", "Total Cases", INK, "Label Cases Trend", "CF Cases Trend Color", 40, "kpi_cases.png"),
        ("AVG LENGTH OF STAY", "Avg LOS (IP/DC)", INK, "Label LOS Split", None, 40, "kpi_calendar.png"),
        ("AVG CMI VALUE", "Avg CMI", INK, "Label CMI Range", None, 40, "kpi_gauge.png"),
        ("CASE MIX  IP · OP · DC", "Case Mix Label", INK, "Label Case Mix", None, 15, "kpi_pie.png"),
        ("AVG SEVERITY (1-3)", "Avg Severity", INK, "Label Severity", None, 40, "kpi_severity.png"),
        ("% DISCHARGED BY 12PM", "% Discharged Before 12PM", INK, "Label Before Noon", None, 40, "kpi_clock.png"),
    ]
    for i, (t, m, c, sub, subc, size, icon) in enumerate(cards):
        z += 100
        v.extend(kpi_card(vid(f"op-kpi{i}"), (*k[i], z), t, m, c, sub, subc, value_size=size, icon=icon))
    r1 = row(ROW1_Y, ROW1_H, [800, 560, 456])
    r2 = row(ROW2_Y, ROW2_H, [605, 606, 605])
    z += 100
    v.append(line_chart(vid("op-trend"), (*r1[0], z), "Monthly Case Trend",
                        "Case volume growth / decline across 2025 · dashed = 3-month average", F_MONTHYEAR,
                        M("Total Cases"), M("Cases 3M Moving Avg"), COL("Dim_Date", "Month_Year")))
    z += 100
    v.append(bar_chart(vid("op-spec"), (*r1[1], z), "Cases by Specialty", "Busiest specialties · top 3 highlighted",
                       F_SPEC, M("Total Cases"), fill_measure="CF Specialty Cases Color",
                       tooltips=[M("% of Total Cases"), M("Avg LOS (IP/DC)")]))
    z += 100
    v.append(donut(vid("op-donut"), (*r1[2], z), "Case Type Distribution", "Share of Inpatient / Outpatient / Day-Case",
                   F_CASETYPE, M("Total Cases"), CASE_TYPE_COLORS))
    z += 100
    v.append(bar_chart(vid("op-doctor"), (*r2[0], z), "Cases by Doctor",
                       "Case load across the 10 doctors · management view only (BRD §2.5)", F_DOC, M("Total Cases"),
                       fill=TEAL, tooltips=[F_DOCTYPE, M("Avg Severity")]))
    z += 100
    v.append(bar_chart(vid("op-sev"), (*r2[1], z), "Severity Distribution", "Share of severity levels 1 / 2 / 3",
                       F_SEV, M("% Severity Share"), tooltips=[M("Total Cases")], sort_field=F_SEV, sort_dir="Ascending"))
    v[-1]["visual"]["objects"]["dataPoint"] = color_by_value(F_SEV, SEVERITY_COLORS)
    v[-1]["visual"]["objects"]["labels"] = data_labels(precision=1)
    z += 100
    v.append(bar_chart(vid("op-los"), (*r2[2], z), "Average LOS by Specialty",
                       "IP/DC cases only · red = 3 longest average stays", F_SPEC, M("Avg LOS (IP/DC)"),
                       fill_measure="CF LOS Color", tooltips=[M("Admitted Cases (IP/DC)"), M("Avg LOS (All Cases)")], label_precision=1))
    return v

def page_financial():
    v, z = chrome(1)
    k = kpi_positions()
    cards = [  # BRD 4.3 cards, same order
        ("TOTAL REVENUE", "Total Revenue", INK, "Label Revenue Trend", "CF Revenue Trend Color", 40, "kpi_revenue.png"),
        ("AVG REVENUE PER CASE", "Avg Revenue per Case", INK, "Label Revenue per Case Split", None, 40, "kpi_receipt.png"),
        ("AVG CMI VALUE", "Avg CMI", INK, "Label CMI Adjusted", None, 40, "kpi_gauge.png"),
        ("% SURGICAL CASES", "% Surgical Cases", INK, "Label Surgical", None, 40, "kpi_surgery.png"),
        ("TOP REVENUE SPECIALTY", "Highest-Revenue Specialty", INK, "Label Top Specialty", None, 17, "kpi_trophy.png"),
        ("% MISSING DISCHARGE", "% Missing Discharge Time (IP/DC)", ALERT, "Label Missing Discharge", None, 40, "kpi_warning.png"),
    ]
    for i, (t, m, c, sub, subc, size, icon) in enumerate(cards):
        z += 100
        v.extend(kpi_card(vid(f"fin-kpi{i}"), (*k[i], z), t, m, c, sub, subc, value_size=size, icon=icon))
    r1 = row(ROW1_Y, ROW1_H, [560, 616, 640])
    r2 = row(ROW2_Y, ROW2_H, [605, 606, 605])
    z += 100
    v.append(bar_chart(vid("fin-spec"), (*r1[0], z), "Total Revenue by Specialty", "Highest-revenue specialties · top 3 highlighted",
                       F_SPEC, M("Total Revenue"), fill_measure="CF Specialty Revenue Color",
                       tooltips=[M("% of Total Revenue"), M("Avg Revenue per Case"), M("Avg CMI")], label_precision=2))
    z += 100
    v.append(scatter(vid("fin-scatter"), (*r1[1], z), "Length of Stay vs. Revenue",
                     "Each dot is one case · high dots at short stays = unusually high revenue",
                     F_CASEKEY, F_CASETYPE, M("Avg LOS (All Cases)"), M("Total Revenue"), CASE_TYPE_COLORS))
    z += 100
    v.append(donut(vid("fin-payer"), (*r1[2], z), "Revenue by Payer / Insurance Type",
                   "Financial mix by payer · grey = Corporate", F_PAYER, M("Total Revenue"), PAYER_COLORS))
    v[-1]["visual"]["objects"]["legend"] = props(show=B(True), position=S("Right"), fontSize=D(10), labelColor=C(MUTED), showTitle=B(False))
    z += 100
    v.append(bar_chart(vid("fin-casetype"), (*r2[0], z), "Revenue by Case Type", "Revenue contribution of IP vs. OP vs. DC",
                       F_CASETYPE, M("Total Revenue"), tooltips=[M("Total Cases"), M("Avg Revenue per Case")],
                       label_precision=2, sort_field=F_CASETYPE, sort_dir="Ascending"))
    v[-1]["visual"]["objects"]["dataPoint"] = color_by_value(F_CASETYPE, CASE_TYPE_COLORS)
    z += 100
    v.append(bar_chart(vid("fin-cmi"), (*r2[1], z), "Average CMI Value by Specialty",
                       "Case complexity · blue = above hospital average", F_SPEC, M("Avg CMI"),
                       fill_measure="CF CMI vs Hospital Color", tooltips=[M("Revenue per CMI Unit"), M("Total Cases")],
                       label_precision=2))
    z += 100
    v.append(bar_chart(vid("fin-nat"), (*r2[2], z), "Top 10 Nationalities by Case Count",
                       "Patient population mix for planning", F_NAT, M("Cases (Top 10 Nationalities)"),
                       fill=TEAL, tooltips=[M("Total Revenue"), M("Avg Patient Age")]))
    return v

# ---------------------------------------------------------------- write pages
def write_page(p, visuals):
    pdir = os.path.join(DEF, "pages", p["id"])
    w(os.path.join(pdir, "page.json"), {
        "$schema": PAGE_SCHEMA, "name": p["id"], "displayName": p["name"], "displayOption": "FitToPage",
        "height": H, "width": W,
        "objects": {
            "background": props(color=C(CANVAS), transparency=D(0)),
            "outspace": props(color=C(CANVAS), transparency=D(0)),
            "outspacePane": props(backgroundColor=C(CARD), foregroundColor=C(INK), checkboxAndApplyColor=C(ACCENT), borderColor=C(BORDER)),
        }})
    for v in visuals:
        w(os.path.join(pdir, "visuals", v["name"], "visual.json"), v)

write_page(PAGES[0], page_operational())
write_page(PAGES[1], page_financial())
w(os.path.join(DEF, "pages", "pages.json"), {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/pagesMetadata/1.1.0/schema.json",
    "pageOrder": [p["id"] for p in PAGES], "activePageName": PAGES[0]["id"]})

# ---------------------------------------------------------------- theme
theme = {
    "name": "Hospital Case-Mix Premium",
    "dataColors": [ORANGE, NEUTRAL, ORANGE_LIGHT, "#1E3A8A", "#60A5FA", "#94A3B8", "#DBEAFE", DIM, RISK, "#334155", "#1D4ED8", "#E2E8F0"],
    "foreground": INK, "foregroundNeutralSecondary": MUTED, "foregroundNeutralTertiary": SOFT,
    "background": CARD, "backgroundLight": "#F8FAFC", "backgroundNeutral": BORDER, "secondaryBackground": CANVAS,
    "tableAccent": CASES, "good": TEAL, "neutral": WARN, "bad": ALERT,
    "maximum": "#1E3A8A", "center": ORANGE, "minimum": "#DBEAFE", "null": SOFT,
    "textClasses": {
        "callout": {"fontSize": 40, "fontFace": FONT_SB, "color": INK},
        "title": {"fontSize": 15, "fontFace": FONT_SB, "color": INK},
        "header": {"fontSize": 12, "fontFace": FONT_SB, "color": INK},
        "label": {"fontSize": 13, "fontFace": FONT, "color": MUTED},
    },
    "visualStyles": {
        "*": {"*": {
            "background": [{"show": True, "color": {"solid": {"color": CARD}}, "transparency": 0}],
            "border": [{"show": True, "color": {"solid": {"color": BORDER}}, "radius": 14}],
            "dropShadow": [{"show": True, "preset": "Custom", "position": "Outer", "color": {"solid": {"color": "#0F172A"}},
                            "transparency": 92, "shadowBlur": 14, "shadowDistance": 3, "shadowSpread": 0, "angle": 90}],
            "title": [{"show": True, "fontColor": {"solid": {"color": INK}}, "fontSize": 18, "fontFamily": FONT_SB}],
            "subTitle": [{"fontColor": {"solid": {"color": MUTED}}, "fontSize": 13, "fontFamily": FONT}],
            "padding": [{"top": 14, "bottom": 10, "left": 18, "right": 18}],
            "categoryAxis": [{"gridlineShow": False, "labelColor": {"solid": {"color": MUTED}}, "showAxisTitle": False}],
            "valueAxis": [{"gridlineColor": {"solid": {"color": GRID}}, "gridlineStyle": "dotted",
                           "labelColor": {"solid": {"color": MUTED}}, "showAxisTitle": False}],
            "legend": [{"labelColor": {"solid": {"color": MUTED}}, "fontSize": 11, "showTitle": False}],
        }},
        "page": {"*": {
            "background": [{"color": {"solid": {"color": CANVAS}}, "transparency": 0}],
            "outspace": [{"color": {"solid": {"color": CANVAS}}, "transparency": 0}],
        }},
        "slicer": {"*": {"background": [{"show": False}], "border": [{"show": False}], "dropShadow": [{"show": False}]}},
        "textbox": {"*": {"background": [{"show": False}], "border": [{"show": False}], "dropShadow": [{"show": False}]}},
        "shape": {"*": {"background": [{"show": False}], "border": [{"show": False}], "dropShadow": [{"show": False}]}},
        "actionButton": {"*": {"background": [{"show": False}], "border": [{"show": False}], "dropShadow": [{"show": False}]}},
    },
}
w(os.path.join(RPT, "StaticResources", "RegisteredResources", THEME_FILE), theme)

# ---------------------------------------------------------------- KPI stickers (transparent PNG)
import shutil
ICON_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "icons")
ICON_FILES = sorted(f for f in os.listdir(ICON_DIR) if f.endswith(".png"))
for f in ICON_FILES:
    shutil.copy(os.path.join(ICON_DIR, f), os.path.join(RPT, "StaticResources", "RegisteredResources", f))

# ---------------------------------------------------------------- report.json / pbir / platform / pbip
report = {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/report/3.3.0/schema.json",
    "themeCollection": {
        "baseTheme": {"name": "Fluent2-CY26SU08",
                      "reportVersionAtImport": {"visual": "2.12.0", "report": "3.4.0", "page": "2.3.1"},
                      "type": "SharedResources"},
        "customTheme": {"name": THEME_FILE,
                        "reportVersionAtImport": {"visual": "2.12.0", "report": "3.4.0", "page": "2.3.1"},
                        "type": "RegisteredResources"},
    },
    "objects": {"section": [{"properties": {"verticalAlignment": {"expr": {"Literal": {"Value": "'Middle'"}}}}}]},
    "resourcePackages": [
        {"name": "SharedResources", "type": "SharedResources",
         "items": [{"name": "Fluent2-CY26SU08", "path": "BaseThemes/Fluent2-CY26SU08.json", "type": "BaseTheme"}]},
        {"name": "RegisteredResources", "type": "RegisteredResources",
         "items": [{"name": THEME_FILE, "path": THEME_FILE, "type": "CustomTheme"}] +
                  [{"name": f, "path": f, "type": "Image"} for f in ICON_FILES]},
    ],
    "settings": {
        "useStylableVisualContainerHeader": True, "exportDataMode": "AllowSummarized",
        "defaultDrillFilterOtherVisuals": True, "allowChangeFilterTypes": True,
        "useEnhancedTooltips": True, "useDefaultAggregateDisplayName": True,
    },
}
w(os.path.join(DEF, "report.json"), report)
w(os.path.join(DEF, "version.json"), {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definition/versionMetadata/1.0.0/schema.json",
    "version": "2.0.0"})
w(os.path.join(RPT, "definition.pbir"), {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
    "version": "4.0", "datasetReference": {"byPath": {"path": "../HospitalCaseMix.SemanticModel"}}})
w(os.path.join(RPT, ".platform"), {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
    "metadata": {"type": "Report", "displayName": "HospitalCaseMix"},
    "config": {"version": "2.0", "logicalId": "4f0c6a8e-2d1b-4e7a-9c3f-8b5d6e7f9a01"}})
w(os.path.join(ROOT, "HospitalCaseMix.pbip"), {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
    "version": "1.0", "artifacts": [{"report": {"path": "HospitalCaseMix.Report"}}],
    "settings": {"enableAutoRecovery": True}})
w(os.path.join(ROOT, ".gitignore"), "**/.pbi/localSettings.json\n**/.pbi/cache.abf\n")
print("report ok")
