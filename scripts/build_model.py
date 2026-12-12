# -*- coding: utf-8 -*-
"""Generates the TMDL semantic model for the Hospital Case-Mix & Revenue dashboard."""
import os, uuid, json, textwrap

ROOT = r"C:\Users\user\Desktop\Instant tasks\Graduation_project\PowerBI\HospitalCaseMix_v4"
SM = os.path.join(ROOT, "HospitalCaseMix.SemanticModel")
DEF = os.path.join(SM, "definition")
DATA_FILE = r"C:\Users\user\Desktop\Instant tasks\Graduation_project\PowerBI\Hospital Cases.xlsx"

NS = uuid.UUID("7b3c2f1e-0d4a-4c9b-9e21-5a6b7c8d9e0f")
def tag(key):  # deterministic lineage tags so re-running the script is stable
    return str(uuid.uuid5(NS, key))

def w(path, text):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    with open(path, "w", encoding="utf-8", newline="\n") as f:
        f.write(text)

def q(name):  # TMDL object-name quoting
    return name if name.replace("_", "").isalnum() and not name[0].isdigit() else "'" + name.replace("'", "''") + "'"

def indent(block, n):
    # blank lines are dropped so TMDL never sees an ambiguous end of a multi-line expression
    return "\n".join("\t" * n + line for line in textwrap.dedent(block).strip("\n").split("\n") if line.strip())

# --------------------------------------------------------------------------------------------
# Power Query (M)
# --------------------------------------------------------------------------------------------
M_STAGING = r'''
let
    Source = Excel.Workbook(File.Contents(DataFilePath), null, true),
    RawSheet = Source{[Item = "Hospital Cases", Kind = "Sheet"]}[Data],
    PromotedHeaders = Table.PromoteHeaders(RawSheet, [PromoteAllScalars = true]),

    // BRD §3 - single rename-mapping step: one naming convention, no spaces or slashes
    RenamedColumns = Table.RenameColumns(PromotedHeaders, {
        {"DOB", "Birth_Year"}, {"DoctorLicense", "Doctor_License"}, {"DoctorName", "Doctor_Name"},
        {"Doctor Type", "Doctor_Type"}, {"Doctor Status", "Doctor_Status"}, {"CMI Value", "CMI_Value"},
        {"Insurance/Payer", "Payer_Name"}, {"InsurancePlanName", "Insurance_Plan_Name"},
        {"Payer Mix", "Payer_Mix"}, {"Case type", "Case_Type"}, {"Surgical Mix", "Surgical_Mix"},
        {"Discharge Time", "Discharge_Time"}, {"Discharge Before 12PM", "Discharge_Before_12PM"}}),

    TypedColumns = Table.TransformColumnTypes(RenamedColumns, {
        {"Month", type date}, {"Case_No", Int64.Type}, {"Birth_Year", Int64.Type},
        {"Nationality", type text}, {"Gender", type text}, {"Doctor_License", type text},
        {"Doctor_Name", type text}, {"Doctor_Type", type text}, {"Doctor_Status", type text},
        {"CMI_Value", type number}, {"Specialty", type text}, {"Payer_Name", type text},
        {"Insurance_Plan_Name", type text}, {"Payer_Mix", type text}, {"Case_Type", type text},
        {"LOS", Int64.Type}, {"Severity", Int64.Type}, {"Surgical_Mix", type text},
        {"Discharge_Before_12PM", type text}, {"Revenue", type number}}),

    TextColumns = {"Nationality", "Gender", "Doctor_License", "Doctor_Name", "Doctor_Type", "Doctor_Status",
        "Specialty", "Payer_Name", "Insurance_Plan_Name", "Payer_Mix", "Case_Type", "Surgical_Mix", "Discharge_Before_12PM"},
    TrimmedText = Table.TransformColumns(TypedColumns,
        List.Transform(TextColumns, (c) => {c, each if _ = null then null else Text.Trim(_), type nullable text})),

    // Excel stores discharge as a time-of-day; keep it as a real time value
    DischargeAsTime = Table.TransformColumns(TrimmedText,
        {{"Discharge_Time", each if _ = null or _ = "" then null else Time.From(_), type nullable time}}),

    // BRD §2.1 - blank plan names are a business rule (Charity / Self-Pay), not missing data
    PlanTagged = Table.TransformColumns(DischargeAsTime,
        {{"Insurance_Plan_Name", each if _ = null or _ = "" then "N/A - Self-Pay/Charity" else _, type text}}),

    // BRD §2.1 - OP blanks are "Not Applicable (OP)"; IP/DC blanks are genuine gaps -> "Unspecified"
    AddDischargeStatus = Table.AddColumn(PlanTagged, "Discharge_Time_Status", each
        if [Discharge_Time] <> null then "Recorded"
        else if [Case_Type] = "OP" then "Not Applicable (OP)"
        else "Unspecified", type text),
    AddBeforeNoonTagged = Table.AddColumn(AddDischargeStatus, "Before_Noon_Tagged", each
        if [Discharge_Before_12PM] = null or [Discharge_Before_12PM] = "" then [Discharge_Time_Status]
        else [Discharge_Before_12PM], type text),
    DropRawBeforeNoon = Table.RemoveColumns(AddBeforeNoonTagged, {"Discharge_Before_12PM"}),
    RenameBeforeNoon = Table.RenameColumns(DropRawBeforeNoon, {{"Before_Noon_Tagged", "Discharge_Before_12PM"}}),

    // BRD §2.2 - composite unique key (Case_No + Month) for the 2 repeated Case_No pairs
    AddCaseKey = Table.AddColumn(RenameBeforeNoon, "Case_Key", each
        Text.From([Case_No]) & "-" & Date.ToText([Month], "yyyyMM"), type text),

    // BRD §3 - Age = YEAR(Month) - Birth_Year
    AddAge = Table.AddColumn(AddCaseKey, "Age", each
        if [Birth_Year] = null or [Month] = null then null else Date.Year([Month]) - [Birth_Year], Int64.Type),
    AddAgeGroup = Table.AddColumn(AddAge, "Age_Group", each
        if [Age] = null then "Unknown"
        else if [Age] < 18 then "Under 18"
        else if [Age] < 30 then "18-29"
        else if [Age] < 45 then "30-44"
        else if [Age] < 60 then "45-59"
        else "60+", type text),
    AddAgeGroupSort = Table.AddColumn(AddAgeGroup, "Age_Group_Sort", each
        if [Age] = null then 9 else if [Age] < 18 then 0 else if [Age] < 30 then 1
        else if [Age] < 45 then 2 else if [Age] < 60 then 3 else 4, Int64.Type),

    AddGenderLabel = Table.AddColumn(AddAgeGroupSort, "Gender_Label", each
        if [Gender] = "M" then "Male" else if [Gender] = "F" then "Female" else "Unknown", type text),
    AddSeverityLabel = Table.AddColumn(AddGenderLabel, "Severity_Label", each
        if [Severity] = 1 then "1 - Low" else if [Severity] = 2 then "2 - Moderate"
        else if [Severity] = 3 then "3 - High" else "Unknown", type text),

    // BRD §3 - validation rules: flag (never drop) records that break them
    AddQualityFlag = Table.AddColumn(AddSeverityLabel, "DQ_Flag", each
        if [Severity] = null or [Severity] < 1 or [Severity] > 3 then "Review"
        else if [CMI_Value] = null or [CMI_Value] <= 0 then "Review"
        else if [Revenue] = null or [Revenue] < 0 then "Review"
        else if [LOS] = null or [LOS] < 0 then "Review"
        else if [Age] = null or [Age] < 0 or [Age] > 120 then "Review"
        else "Valid", type text)
in
    AddQualityFlag
'''

M_FACT = r'''
let
    Source = Stg_Cases,
    // Doctor & payer attributes live in their dimensions (star schema)
    RemovedDimAttributes = Table.RemoveColumns(Source, {"Doctor_Name", "Doctor_Type", "Payer_Mix"})
in
    RemovedDimAttributes
'''

M_DATE = r'''
let
    MinMonth = List.Min(Stg_Cases[Month]),
    MaxMonth = List.Max(Stg_Cases[Month]),
    StartDate = Date.StartOfYear(MinMonth),
    EndDate = Date.EndOfYear(MaxMonth),
    DayCount = Duration.Days(EndDate - StartDate) + 1,
    Dates = List.Dates(StartDate, DayCount, #duration(1, 0, 0, 0)),
    DateTable = Table.FromList(Dates, Splitter.SplitByNothing(), type table [Date = date]),
    AddYear = Table.AddColumn(DateTable, "Year", each Date.Year([Date]), Int64.Type),
    AddQuarter = Table.AddColumn(AddYear, "Quarter", each "Q" & Text.From(Date.QuarterOfYear([Date])), type text),
    AddMonthNo = Table.AddColumn(AddQuarter, "Month_No", each Date.Month([Date]), Int64.Type),
    AddMonthName = Table.AddColumn(AddMonthNo, "Month_Name", each Date.ToText([Date], "MMMM", "en-US"), type text),
    AddMonthShort = Table.AddColumn(AddMonthName, "Month_Short", each Date.ToText([Date], "MMM", "en-US"), type text),
    AddMonthStart = Table.AddColumn(AddMonthShort, "Month_Start", each Date.StartOfMonth([Date]), type date),
    AddYearMonthKey = Table.AddColumn(AddMonthStart, "Year_Month_Key", each Date.Year([Date]) * 100 + Date.Month([Date]), Int64.Type),
    AddMonthYear = Table.AddColumn(AddYearMonthKey, "Month_Year", each Date.ToText([Date], "MMM yy", "en-US"), type text)
in
    AddMonthYear
'''

M_SPECIALTY = r'''
let
    Source = Table.Distinct(Table.SelectColumns(Stg_Cases, {"Specialty"})),
    Sorted = Table.Sort(Source, {{"Specialty", Order.Ascending}})
in
    Sorted
'''

M_DOCTOR = r'''
let
    Grouped = Table.Group(Stg_Cases, {"Doctor_License"}, {
        {"Doctor_Name", each List.First([Doctor_Name]), type text},
        {"Doctor_Type", each List.First([Doctor_Type]), type text},
        {"Home_Specialty", each List.First([Specialty]), type text}}),
    Sorted = Table.Sort(Grouped, {{"Doctor_Name", Order.Ascending}})
in
    Sorted
'''

M_PAYER = r'''
let
    Grouped = Table.Group(Stg_Cases, {"Payer_Name"}, {
        {"Payer_Mix", each List.First([Payer_Mix]), type text}}),
    Sorted = Table.Sort(Grouped, {{"Payer_Name", Order.Ascending}})
in
    Sorted
'''

M_CASETYPE = r'''
let
    Source = #table(
        type table [Case_Type = text, Case_Type_Name = text, Sort_Order = Int64.Type],
        {
            {"IP", "Inpatient (IP)", 1},
            {"DC", "Day-Case (DC)", 2},
            {"OP", "Outpatient (OP)", 3}
        })
in
    Source
'''

M_MEASURES = r'''
let
    Source = #table(type table [Measure_Anchor = text], {})
in
    Source
'''

# --------------------------------------------------------------------------------------------
# Columns: (name, dataType, formatString, summarizeBy, extra lines)
# --------------------------------------------------------------------------------------------
FACT_COLS = [
    ("Case_Key", "string", None, "none", ["isHidden"]),
    ("Case_No", "int64", "0", "none", []),
    ("Month", "dateTime", "mmm yyyy", "none", ["isHidden"]),
    ("Birth_Year", "int64", "0", "none", []),
    ("Age", "int64", "0", "average", []),
    ("Age_Group", "string", None, "none", ["sortByColumn: Age_Group_Sort"]),
    ("Age_Group_Sort", "int64", "0", "none", ["isHidden"]),
    ("Nationality", "string", None, "none", []),
    ("Gender", "string", None, "none", ["isHidden"]),
    ("Gender_Label", "string", None, "none", []),
    ("Doctor_License", "string", None, "none", ["isHidden"]),
    ("Doctor_Status", "string", None, "none", []),
    ("CMI_Value", "double", "0.000", "average", []),
    ("Specialty", "string", None, "none", ["isHidden"]),
    ("Payer_Name", "string", None, "none", ["isHidden"]),
    ("Insurance_Plan_Name", "string", None, "none", []),
    ("Case_Type", "string", None, "none", ["isHidden"]),
    ("LOS", "int64", "0", "sum", []),
    ("Severity", "int64", "0", "none", []),
    ("Severity_Label", "string", None, "none", ["sortByColumn: Severity"]),
    ("Surgical_Mix", "string", None, "none", []),
    ("Discharge_Time", "dateTime", "hh:mm", "none", []),
    ("Discharge_Time_Status", "string", None, "none", []),
    ("Discharge_Before_12PM", "string", None, "none", []),
    ("Revenue", "double", "#,0", "sum", []),
    ("DQ_Flag", "string", None, "none", []),
]
DATE_COLS = [
    ("Date", "dateTime", "dd mmm yyyy", "none", ["isKey"]),
    ("Year", "int64", "0", "none", []),
    ("Quarter", "string", None, "none", []),
    ("Month_No", "int64", "0", "none", ["isHidden"]),
    ("Month_Name", "string", None, "none", ["sortByColumn: Month_No"]),
    ("Month_Short", "string", None, "none", ["sortByColumn: Month_No"]),
    ("Month_Start", "dateTime", "mmm yyyy", "none", []),
    ("Year_Month_Key", "int64", "0", "none", ["isHidden"]),
    ("Month_Year", "string", None, "none", ["sortByColumn: Year_Month_Key"]),
]
SPEC_COLS = [("Specialty", "string", None, "none", [])]
DOC_COLS = [
    ("Doctor_License", "string", None, "none", []),
    ("Doctor_Name", "string", None, "none", []),
    ("Doctor_Type", "string", None, "none", []),
    ("Home_Specialty", "string", None, "none", []),
]
PAYER_COLS = [("Payer_Name", "string", None, "none", []), ("Payer_Mix", "string", None, "none", [])]
CASETYPE_COLS = [
    ("Case_Type", "string", None, "none", []),
    ("Case_Type_Name", "string", None, "none", ["sortByColumn: Sort_Order"]),
    ("Sort_Order", "int64", "0", "none", ["isHidden"]),
]

# --------------------------------------------------------------------------------------------
# DAX measures: (name, folder, formatString, expression, description)
# --------------------------------------------------------------------------------------------
ADMITTED = 'KEEPFILTERS ( Dim_CaseType[Case_Type] IN { "IP", "DC" } )'
MEASURES = [
    # ---------------- 01 Volume
    ("Total Cases", "01 Volume", "#,0", "DISTINCTCOUNT ( Fact_Cases[Case_Key] )",
     "Unique cases on the composite key Case_No + Month (BRD 4.2)."),
    ("Total Records", "01 Volume", "#,0", "COUNTROWS ( Fact_Cases )", "Raw row count."),
    ("Repeat Case_No Records", "01 Volume", "#,0",
     "[Total Records] - DISTINCTCOUNT ( Fact_Cases[Case_No] )",
     "Rows whose Case_No re-appears in another month (documented duplicate pairs)."),
    ("IP Cases", "01 Volume", "#,0", 'CALCULATE ( [Total Cases], KEEPFILTERS ( Dim_CaseType[Case_Type] = "IP" ) )', ""),
    ("OP Cases", "01 Volume", "#,0", 'CALCULATE ( [Total Cases], KEEPFILTERS ( Dim_CaseType[Case_Type] = "OP" ) )', ""),
    ("DC Cases", "01 Volume", "#,0", 'CALCULATE ( [Total Cases], KEEPFILTERS ( Dim_CaseType[Case_Type] = "DC" ) )', ""),
    ("Admitted Cases (IP/DC)", "01 Volume", "#,0", f"CALCULATE ( [Total Cases], {ADMITTED} )", ""),
    ("% Inpatient", "01 Volume", "0.0%",
     "DIVIDE ( [IP Cases], CALCULATE ( [Total Cases], REMOVEFILTERS ( Dim_CaseType ) ) )", ""),
    ("% Outpatient", "01 Volume", "0.0%",
     "DIVIDE ( [OP Cases], CALCULATE ( [Total Cases], REMOVEFILTERS ( Dim_CaseType ) ) )", ""),
    ("% Day-Case", "01 Volume", "0.0%",
     "DIVIDE ( [DC Cases], CALCULATE ( [Total Cases], REMOVEFILTERS ( Dim_CaseType ) ) )", ""),
    ("% of Total Cases", "01 Volume", "0.0%",
     "DIVIDE ( [Total Cases], CALCULATE ( [Total Cases], ALLSELECTED () ) )", "Share of the visible total."),
    ("Cases (Top 10 Nationalities)", "01 Volume", "#,0", """
VAR _Rank =
    RANKX ( ALLSELECTED ( Fact_Cases[Nationality] ), [Total Cases], , DESC, SKIP )
RETURN
    IF ( _Rank <= 10, [Total Cases] )""", "Returns cases only for the top 10 nationalities (BRD 4.3)."),

    # ---------------- 02 Clinical & Quality
    ("Avg LOS (All Cases)", "02 Clinical Quality", "0.00", "AVERAGE ( Fact_Cases[LOS] )",
     "Blended LOS - read together with Case_Type (OP is always 0)."),
    ("Avg LOS (IP/DC)", "02 Clinical Quality", "0.00",
     f"CALCULATE ( AVERAGE ( Fact_Cases[LOS] ), {ADMITTED} )", "Meaningful LOS: admitted cases only (BRD 2.3)."),
    ("Specialty LOS Rank", "02 Clinical Quality", "0",
     "IF ( HASONEVALUE ( Dim_Specialty[Specialty] ), RANKX ( ALLSELECTED ( Dim_Specialty[Specialty] ), [Avg LOS (IP/DC)], , DESC, DENSE ) )", ""),
    ("Avg LOS IP", "02 Clinical Quality", "0.00",
     'CALCULATE ( AVERAGE ( Fact_Cases[LOS] ), KEEPFILTERS ( Dim_CaseType[Case_Type] = "IP" ) )', ""),
    ("Avg LOS DC", "02 Clinical Quality", "0.00",
     'CALCULATE ( AVERAGE ( Fact_Cases[LOS] ), KEEPFILTERS ( Dim_CaseType[Case_Type] = "DC" ) )', ""),
    ("Avg Severity", "02 Clinical Quality", "0.00", "AVERAGE ( Fact_Cases[Severity] )", ""),
    ("% High Severity", "02 Clinical Quality", "0.0%",
     "DIVIDE ( CALCULATE ( [Total Cases], KEEPFILTERS ( Fact_Cases[Severity] = 3 ) ), [Total Cases] )", ""),
    ("% Severity Share", "02 Clinical Quality", "0.0%",
     "DIVIDE ( [Total Cases], CALCULATE ( [Total Cases], REMOVEFILTERS ( Fact_Cases[Severity_Label], Fact_Cases[Severity] ) ) )",
     "Share of each severity level."),
    ("Avg CMI", "02 Clinical Quality", "0.000", "AVERAGE ( Fact_Cases[CMI_Value] )", "Case complexity indicator."),
    ("Avg CMI (All Specialties)", "02 Clinical Quality", "0.000",
     "CALCULATE ( [Avg CMI], ALLSELECTED ( Dim_Specialty ) )", "Hospital benchmark for the specialty CMI chart."),
    ("Avg Patient Age", "02 Clinical Quality", "0.0", "AVERAGE ( Fact_Cases[Age] )", ""),
    ("Surgical Cases", "02 Clinical Quality", "#,0",
     'CALCULATE ( [Total Cases], KEEPFILTERS ( Fact_Cases[Surgical_Mix] = "Surgery" ) )', ""),
    ("% Surgical Cases", "02 Clinical Quality", "0.0%", "DIVIDE ( [Surgical Cases], [Total Cases] )", ""),
    ("Discharged Before Noon", "02 Clinical Quality", "#,0",
     'CALCULATE ( [Total Cases], KEEPFILTERS ( Fact_Cases[Discharge_Before_12PM] = "Yes" ) )', ""),
    ("Discharges With Recorded Time", "02 Clinical Quality", "#,0",
     'CALCULATE ( [Total Cases], KEEPFILTERS ( Fact_Cases[Discharge_Before_12PM] IN { "Yes", "No" } ) )',
     "Denominator of the before-noon KPI: excludes Not Applicable (OP) and Unspecified."),
    ("% Discharged Before 12PM", "02 Clinical Quality", "0.0%",
     "DIVIDE ( [Discharged Before Noon], [Discharges With Recorded Time] )", "BRD 4.2 discharge-timing efficiency."),
    ("Missing Discharge Time (IP/DC)", "02 Clinical Quality", "#,0",
     f'CALCULATE ( [Total Cases], KEEPFILTERS ( Fact_Cases[Discharge_Time_Status] = "Unspecified" ), {ADMITTED} )', ""),
    ("% Missing Discharge Time (IP/DC)", "02 Clinical Quality", "0.0%",
     "DIVIDE ( [Missing Discharge Time (IP/DC)], [Admitted Cases (IP/DC)] )", "BRD 4.3 data-quality KPI."),
    ("Records Flagged for Review", "02 Clinical Quality", "#,0",
     'CALCULATE ( COUNTROWS ( Fact_Cases ), KEEPFILTERS ( Fact_Cases[DQ_Flag] = "Review" ) )',
     "Validation-rule violations (BRD 3)."),

    # ---------------- 03 Financial
    ("Total Revenue", "03 Financial", "#,0", "SUM ( Fact_Cases[Revenue] )", ""),
    ("Avg Revenue per Case", "03 Financial", "#,0", "DIVIDE ( [Total Revenue], [Total Cases] )", ""),
    ("Avg Revenue per Case IP", "03 Financial", "#,0",
     'CALCULATE ( [Avg Revenue per Case], KEEPFILTERS ( Dim_CaseType[Case_Type] = "IP" ) )', ""),
    ("Avg Revenue per Case OP", "03 Financial", "#,0",
     'CALCULATE ( [Avg Revenue per Case], KEEPFILTERS ( Dim_CaseType[Case_Type] = "OP" ) )', ""),
    ("Avg Revenue per Case DC", "03 Financial", "#,0",
     'CALCULATE ( [Avg Revenue per Case], KEEPFILTERS ( Dim_CaseType[Case_Type] = "DC" ) )', ""),
    ("Revenue per CMI Unit", "03 Financial", "#,0", "DIVIDE ( [Avg Revenue per Case], [Avg CMI] )",
     "CMI-adjusted revenue per case."),
    ("% of Total Revenue", "03 Financial", "0.0%",
     "DIVIDE ( [Total Revenue], CALCULATE ( [Total Revenue], ALLSELECTED () ) )", ""),
    ("Specialty Revenue Rank", "03 Financial", "0",
     "IF ( HASONEVALUE ( Dim_Specialty[Specialty] ), RANKX ( ALLSELECTED ( Dim_Specialty[Specialty] ), [Total Revenue], , DESC, DENSE ) )", ""),
    ("Specialty Case Rank", "01 Volume", "0",
     "IF ( HASONEVALUE ( Dim_Specialty[Specialty] ), RANKX ( ALLSELECTED ( Dim_Specialty[Specialty] ), [Total Cases], , DESC, DENSE ) )", ""),
    ("Highest-Revenue Specialty", "03 Financial", None, """
VAR _Top =
    TOPN ( 1, ADDCOLUMNS ( VALUES ( Dim_Specialty[Specialty] ), "@Revenue", [Total Revenue] ), [@Revenue], DESC )
RETURN
    MAXX ( _Top, Dim_Specialty[Specialty] )""", "BRD 4.3: MAX(SUM(Revenue) by Specialty)."),
    ("Highest-Revenue Specialty Value", "03 Financial", "#,0",
     "MAXX ( VALUES ( Dim_Specialty[Specialty] ), [Total Revenue] )", ""),

    # ---------------- 04 Time Intelligence
    ("Cases 3M Moving Avg", "04 Time Intelligence", "#,0.0", """
VAR _Period =
    DATESINPERIOD ( Dim_Date[Date], MAX ( Dim_Date[Date] ), -3, MONTH )
VAR _MonthsWithData =
    CALCULATE ( DISTINCTCOUNT ( Fact_Cases[Month] ), _Period )
RETURN
    DIVIDE ( CALCULATE ( [Total Cases], _Period ), _MonthsWithData )""", ""),
    ("Latest Month", "04 Time Intelligence", "mmm yyyy", "CALCULATE ( MAX ( Fact_Cases[Month] ) )", ""),
    ("Cases Latest Month", "04 Time Intelligence", "#,0", """
VAR _Month = [Latest Month]
RETURN
    CALCULATE ( [Total Cases], REMOVEFILTERS ( Dim_Date ), Dim_Date[Month_Start] = _Month )""", ""),
    ("Cases Prior Month", "04 Time Intelligence", "#,0", """
VAR _Month = EDATE ( [Latest Month], -1 )
RETURN
    CALCULATE ( [Total Cases], REMOVEFILTERS ( Dim_Date ), Dim_Date[Month_Start] = _Month )""", ""),
    ("Revenue Latest Month", "04 Time Intelligence", "#,0", """
VAR _Month = [Latest Month]
RETURN
    CALCULATE ( [Total Revenue], REMOVEFILTERS ( Dim_Date ), Dim_Date[Month_Start] = _Month )""", ""),
    ("Revenue Prior Month", "04 Time Intelligence", "#,0", """
VAR _Month = EDATE ( [Latest Month], -1 )
RETURN
    CALCULATE ( [Total Revenue], REMOVEFILTERS ( Dim_Date ), Dim_Date[Month_Start] = _Month )""", ""),
    ("Cases Latest MoM %", "04 Time Intelligence", "+0.0%;-0.0%;0.0%",
     "DIVIDE ( [Cases Latest Month] - [Cases Prior Month], [Cases Prior Month] )", ""),
    ("Revenue Latest MoM %", "04 Time Intelligence", "+0.0%;-0.0%;0.0%",
     "DIVIDE ( [Revenue Latest Month] - [Revenue Prior Month], [Revenue Prior Month] )", ""),

    # ---------------- 05 KPI Labels (card subtitles - data storytelling)
    ("Label Cases Trend", "05 KPI Labels", None, """
VAR _Month = [Latest Month]
VAR _Pct = [Cases Latest MoM %]
RETURN
    IF (
        ISBLANK ( _Month ),
        "No data in selection",
        FORMAT ( _Month, "mmm" ) & ": " & FORMAT ( [Cases Latest Month], "#,0" ) & " cases   "
            & IF ( ISBLANK ( _Pct ), "", IF ( _Pct >= 0, "▲ ", "▼ " ) & FORMAT ( ABS ( _Pct ), "0.0%" ) & " MoM" )
    )""", ""),
    ("Label Revenue Trend", "05 KPI Labels", None, """
VAR _Month = [Latest Month]
VAR _Pct = [Revenue Latest MoM %]
RETURN
    IF (
        ISBLANK ( _Month ),
        "No data in selection",
        FORMAT ( _Month, "mmm" ) & ": " & FORMAT ( [Revenue Latest Month] / 1000, "#,0" ) & "K   "
            & IF ( ISBLANK ( _Pct ), "", IF ( _Pct >= 0, "▲ ", "▼ " ) & FORMAT ( ABS ( _Pct ), "0.0%" ) & " MoM" )
    )""", ""),
    ("Label LOS Split", "05 KPI Labels", None,
     '"IP " & FORMAT ( [Avg LOS IP], "0.0" ) & "d  ·  DC " & FORMAT ( [Avg LOS DC], "0.0" ) & "d  ·  OP n/a"', ""),
    ("Label CMI Range", "05 KPI Labels", None,
     '"Range " & FORMAT ( MIN ( Fact_Cases[CMI_Value] ), "0.00" ) & " – " & FORMAT ( MAX ( Fact_Cases[CMI_Value] ), "0.00" )', ""),
    ("Case Mix Label", "01 Volume", None,
     'FORMAT ( [% Inpatient], "0%" ) & " · " & FORMAT ( [% Outpatient], "0%" ) & " · " & FORMAT ( [% Day-Case], "0%" )',
     "BRD 4.2 card: % Inpatient / Outpatient / Day-Case mix, shown side by side."),
    ("Label Case Mix", "05 KPI Labels", None,
     'FORMAT ( [IP Cases], "#,0" ) & " IP  ·  " & FORMAT ( [OP Cases], "#,0" ) & " OP  ·  " & FORMAT ( [DC Cases], "#,0" ) & " DC cases"', ""),
    ("Label Severity", "05 KPI Labels", None,
     '"High severity (3): " & FORMAT ( [% High Severity], "0.0%" )', ""),
    ("Label Before Noon", "05 KPI Labels", None,
     'FORMAT ( [Discharged Before Noon], "#,0" ) & " of " & FORMAT ( [Discharges With Recorded Time], "#,0" ) & " recorded discharges"', ""),
    ("Label Revenue per Case Split", "05 KPI Labels", None,
     '"IP " & FORMAT ( [Avg Revenue per Case IP] / 1000, "#,0.0" ) & "K  ·  DC " & FORMAT ( [Avg Revenue per Case DC] / 1000, "#,0.0" ) & "K  ·  OP " & FORMAT ( [Avg Revenue per Case OP] / 1000, "#,0.0" ) & "K"', ""),
    ("Label CMI Adjusted", "05 KPI Labels", None,
     '"Revenue per CMI unit: " & FORMAT ( [Revenue per CMI Unit] / 1000, "#,0.0" ) & "K"', ""),
    ("Label Surgical", "05 KPI Labels", None,
     'FORMAT ( [Surgical Cases], "#,0" ) & " surgical of " & FORMAT ( [Total Cases], "#,0" ) & " cases"', ""),
    ("Label Top Specialty", "05 KPI Labels", None,
     'FORMAT ( [Highest-Revenue Specialty Value] / 1000000, "0.00" ) & "M  ·  " & FORMAT ( DIVIDE ( [Highest-Revenue Specialty Value], [Total Revenue] ), "0.0%" ) & " of revenue"', ""),
    ("Label Missing Discharge", "05 KPI Labels", None,
     'FORMAT ( [Missing Discharge Time (IP/DC)], "#,0" ) & " of " & FORMAT ( [Admitted Cases (IP/DC)], "#,0" ) & " IP/DC cases (follow-up)"', ""),

    # ---------------- 99 Formatting (conditional colors)
    ("CF Cases Trend Color", "99 Formatting", None, """
VAR _Pct = [Cases Latest MoM %]
RETURN
    SWITCH ( TRUE (), ISBLANK ( _Pct ), "#94A3B8", _Pct >= 0, "#1D4ED8", "#DC2626" )""", ""),
    ("CF Revenue Trend Color", "99 Formatting", None, """
VAR _Pct = [Revenue Latest MoM %]
RETURN
    SWITCH ( TRUE (), ISBLANK ( _Pct ), "#94A3B8", _Pct >= 0, "#1D4ED8", "#DC2626" )""", ""),
    ("CF Specialty Cases Color", "99 Formatting", None,
     'IF ( [Specialty Case Rank] <= 3, "#2563EB", "#CBD5E1" )', "Top-3 busiest specialties highlighted."),
    ("CF Specialty Revenue Color", "99 Formatting", None,
     'IF ( [Specialty Revenue Rank] <= 3, "#2563EB", "#CBD5E1" )', "Top-3 revenue specialties highlighted."),
    ("CF CMI vs Hospital Color", "99 Formatting", None,
     'IF ( [Avg CMI] >= [Avg CMI (All Specialties)], "#2563EB", "#CBD5E1" )', "Above-average complexity highlighted."),
    ("CF LOS Color", "99 Formatting", None,
     'IF ( [Specialty LOS Rank] <= 3, "#DC2626", "#CBD5E1" )', "The 3 specialties with the longest admitted stays."),
]

# --------------------------------------------------------------------------------------------
def column_block(table, c):
    name, dtype, fmt, summ, extra = c
    lines = [f"\tcolumn {q(name)}", f"\t\tdataType: {dtype}"]
    for e in extra:
        if e in ("isHidden", "isKey"):
            lines.append(f"\t\t{e}")
    if fmt:
        lines.append(f"\t\tformatString: {fmt}")
    lines.append(f"\t\tlineageTag: {tag(table + '.' + name)}")
    lines.append(f"\t\tsummarizeBy: {summ}")
    lines.append(f"\t\tsourceColumn: {name}")
    for e in extra:
        if e.startswith("sortByColumn"):
            lines.append(f"\t\t{e}")
    lines.append("")
    lines.append("\t\tannotation SummarizationSetBy = User")
    if dtype == "dateTime" and name in ("Month", "Date", "Month_Start"):
        lines.append("")
        lines.append("\t\tannotation UnderlyingDateTimeDataType = Date")
    if dtype == "dateTime" and name == "Discharge_Time":
        lines.append("")
        lines.append("\t\tannotation UnderlyingDateTimeDataType = Time")
    return "\n".join(lines) + "\n"

def table_file(name, cols, m, extra_header=None, measures=None, hidden=False):
    out = [f"table {q(name)}"]
    if hidden:
        out.append("\tisHidden")
    for h in (extra_header or []):
        out.append(f"\t{h}")
    out.append(f"\tlineageTag: {tag('table.' + name)}")
    out.append("")
    for (mn, folder, fmt, expr, desc) in (measures or []):
        expr = expr.strip("\n")
        if desc:
            out.append(f"\t/// {desc}")
        if "\n" in expr:
            out.append(f"\tmeasure {q(mn)} =")
            out.append(indent(expr, 3))
        else:
            out.append(f"\tmeasure {q(mn)} = {expr}")
        if fmt:
            out.append(f"\t\tformatString: {fmt}")
        out.append(f"\t\tdisplayFolder: {folder}")
        out.append(f"\t\tlineageTag: {tag('measure.' + mn)}")
        out.append("")
    for c in cols:
        out.append(column_block(name, c))
    out.append(f"\tpartition {q(name)} = m")
    out.append("\t\tmode: import")
    out.append("\t\tsource =")
    out.append(indent(m, 4))
    out.append("")
    out.append("\tannotation PBI_ResultType = Table")
    out.append("")
    return "\n".join(out)

TABLES = [
    ("_Measures", [("Measure_Anchor", "string", None, "none", ["isHidden"])], M_MEASURES, None, MEASURES),
    ("Fact_Cases", FACT_COLS, M_FACT, None, None),
    ("Dim_Date", DATE_COLS, M_DATE, ["dataCategory: Time"], None),
    ("Dim_Specialty", SPEC_COLS, M_SPECIALTY, None, None),
    ("Dim_Doctor", DOC_COLS, M_DOCTOR, None, None),
    ("Dim_Payer", PAYER_COLS, M_PAYER, None, None),
    ("Dim_CaseType", CASETYPE_COLS, M_CASETYPE, None, None),
]

for (name, cols, m, hdr, meas) in TABLES:
    w(os.path.join(DEF, "tables", name + ".tmdl"), table_file(name, cols, m, hdr, meas))

# roles: BRD 3 / 2.5 - doctor-level detail restricted to management (object-level security)
w(os.path.join(DEF, "roles", "Management.tmdl"),
  "/// Hospital management: full access, including doctor-level detail.\n"
  "role Management\n"
  "\tmodelPermission: read\n")
w(os.path.join(DEF, "roles", "General Staff.tmdl"),
  "/// Everyone else: doctor names and types are hidden (visuals using them show as restricted).\n"
  "role 'General Staff'\n"
  "\tmodelPermission: read\n"
  "\n"
  "\ttablePermission Dim_Doctor\n"
  "\t\tcolumnPermission Doctor_Name = none\n"
  "\t\tcolumnPermission Doctor_Type = none\n")

# expressions: parameter + staging query (not loaded)
expr = []
expr.append(f'expression DataFilePath = "{DATA_FILE}" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]')
expr.append(f"\tlineageTag: {tag('expr.DataFilePath')}")
expr.append("")
expr.append("\tannotation PBI_ResultType = Text")
expr.append("")
expr.append("expression Stg_Cases =")
expr.append(indent(M_STAGING, 2))
expr.append(f"\tlineageTag: {tag('expr.Stg_Cases')}")
expr.append("")
expr.append("\tannotation PBI_ResultType = Table")
expr.append("")
w(os.path.join(DEF, "expressions.tmdl"), "\n".join(expr))

RELS = [
    ("Fact_Cases", "Month", "Dim_Date", "Date"),
    ("Fact_Cases", "Specialty", "Dim_Specialty", "Specialty"),
    ("Fact_Cases", "Doctor_License", "Dim_Doctor", "Doctor_License"),
    ("Fact_Cases", "Payer_Name", "Dim_Payer", "Payer_Name"),
    ("Fact_Cases", "Case_Type", "Dim_CaseType", "Case_Type"),
]
rel = []
for (ft, fc, tt, tc) in RELS:
    rel.append(f"relationship {tag('rel.' + ft + fc)}")
    rel.append(f"\tfromColumn: {ft}.{fc}")
    rel.append(f"\ttoColumn: {tt}.{tc}")
    rel.append("")
w(os.path.join(DEF, "relationships.tmdl"), "\n".join(rel))

order = ["DataFilePath", "Stg_Cases"] + [t[0] for t in TABLES]
model = f"""model Model
	culture: en-US
	defaultPowerBIDataSourceVersion: powerBI_V3
	discourageImplicitMeasures
	sourceQueryCulture: en-US
	valueFilterBehavior: independent
	dataAccessOptions
		legacyRedirects
		returnErrorValuesAsNull

annotation __PBI_TimeIntelligenceEnabled = 0

annotation PBI_QueryOrder = {json.dumps(order)}

annotation PBI_ProTooling = ["DevMode"]

""" + "".join(f"ref table {q(t[0])}\n" for t in TABLES) + "\nref role Management\nref role 'General Staff'\n\nref cultureInfo en-US\n"
w(os.path.join(DEF, "model.tmdl"), model)

w(os.path.join(SM, "definition.pbism"), json.dumps({
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/item/semanticModel/definitionProperties/1.0.0/schema.json",
    "version": "4.2", "settings": {}}, indent=2))
w(os.path.join(SM, ".platform"), json.dumps({
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/gitIntegration/platformProperties/2.0.0/schema.json",
    "metadata": {"type": "SemanticModel", "displayName": "HospitalCaseMix"},
    "config": {"version": "2.0", "logicalId": tag("logical.sm")}}, indent=2))

print("model ok:", len(MEASURES), "measures")
