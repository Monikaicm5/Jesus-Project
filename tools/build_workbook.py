"""
Builds MAN3506_SmartForecast_Application.xlsx (formula-based, no macros).

Usage:  python tools/build_workbook.py [output.xlsx] [test_results.json]
All calculations in the workbook are live Excel formulas; Python only lays them out.
"""
import json
import os
import sys

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference, ScatterChart, Series
from openpyxl.chart.layout import Layout, ManualLayout
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, os.path.dirname(__file__))
import reference_model as ref  # noqa: E402

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "MAN3506_SmartForecast_Application.xlsx")
RESULTS = sys.argv[2] if len(sys.argv) > 2 else os.path.join(ROOT, "tests", "test_results.json")

MAXN = 500          # maximum historical observations
DATA0 = 6           # first data row on Historical Data
M0 = 17             # first data row on model sheets (period 1); rows M0..M0+500 = periods 1..501
MLAST = M0 + MAXN   # row of period 501
LIBN = 24           # periods in each library dataset

# ---------------------------------------------------------------- styles
NAVY, NAVY2, LBLUE, LGRAY, GREEN, LGREEN, RED, LRED, ORANGE, YELLOW = (
    "1F3864", "2F5597", "DDEBF7", "F2F2F2", "548235", "E2EFDA", "C00000", "FCE4E4", "ED7D31", "FFF2CC")
FONT = "Arial"


def F(size=10, bold=False, color="000000", italic=False):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic)


def fill(c):
    return PatternFill("solid", start_color=c, end_color=c)


thin = Side(style="thin", color="BFBFBF")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
NUM = "#,##0.00"
PCT = "0.00%"

wb = Workbook()
wb.remove(wb.active)
S_DASH, S_DATA, S_MA, S_WMA, S_ES, S_LR, S_CMP, S_TEST = (
    "Dashboard", "Historical Data", "Moving Average", "Weighted Moving Average",
    "Exponential Smoothing", "Linear Regression", "Model Comparison", "Instructions & Testing")
sheets = {n: wb.create_sheet(n) for n in (S_DASH, S_DATA, S_MA, S_WMA, S_ES, S_LR, S_CMP, S_TEST)}
for ws in sheets.values():
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = NAVY
sheets[S_DASH].sheet_properties.tabColor = GREEN
sheets[S_CMP].sheet_properties.tabColor = GREEN
sheets[S_DATA].sheet_properties.tabColor = "5B9BD5"


def q(sheet):
    return "'" + sheet + "'"


def name(nm, sheet, ref_):
    wb.defined_names[nm] = DefinedName(nm, attr_text=f"{q(sheet)}!{ref_}")


def put(ws, ref_, value, font=None, fill_=None, fmt=None, align=None, border=None):
    c = ws[ref_]
    c.value = value
    c.font = font or F()
    if fill_:
        c.fill = fill(fill_)
    if fmt:
        c.number_format = fmt
    if align:
        c.alignment = align
    if border:
        c.border = border
    return c


def banner(ws, rng, text, size=11, color=NAVY, height=None, fcolor="FFFFFF"):
    ws.merge_cells(rng)
    first = rng.split(":")[0]
    put(ws, first, text, F(size, True, fcolor), color, align=Alignment(vertical="center", indent=1))
    if height:
        ws.row_dimensions[ws[first].row].height = height


def input_cell(c):
    c.fill = fill(LBLUE)
    c.font = F(10, True, "1F4E79")
    c.border = BOX


def title(ws, text, sub, width_to="N"):
    banner(ws, f"A1:{width_to}1", text, 16, NAVY, 30)
    banner(ws, f"A2:{width_to}2", sub, 10, NAVY2, 18)


def chart_common(ch, title_, xt, yt, w=18, h=9):
    ch.title = title_
    ch.x_axis.title = xt
    ch.y_axis.title = yt
    ch.width, ch.height = w, h
    ch.roundedCorners = False
    ch.legend.position = "b"
    ch.legend.overlay = False
    ch.x_axis.delete = False
    ch.y_axis.delete = False
    ch.visible_cells_only = False   # helper columns are hidden
    ch.display_blanks = "gap"
    ch.x_axis.majorGridlines = None


def scatter_series(ch, ws, xcol, ycol, r1, r2, title_, color, marker="none", width=22000, dash=None):
    s = Series(Reference(ws, min_col=ycol, min_row=r1, max_row=r2),
               Reference(ws, min_col=xcol, min_row=r1, max_row=r2), title=title_)
    s.marker.symbol = marker
    if marker != "none":
        s.marker.size = 8
        s.marker.graphicalProperties.solidFill = color
        s.marker.graphicalProperties.line.solidFill = color
    s.graphicalProperties.line.solidFill = color
    s.graphicalProperties.line.width = width
    if dash:
        s.graphicalProperties.line.dashStyle = dash
    if marker != "none" and width == 0:
        s.graphicalProperties.line.noFill = True
    s.smooth = False
    ch.series.append(s)


SOURCES = ["My data (Historical Data sheet)"] + list(ref.DATASETS.keys())
FREQS = ["Days", "Weeks", "Months", "Quarters", "Years"]

# =====================================================================================
# DASHBOARD
# =====================================================================================
d = sheets[S_DASH]
for col, w in {"A": 2, "B": 36, "C": 17, "D": 52, "E": 3, "F": 30, "G": 13, "H": 13, "I": 13,
               "J": 13, "K": 15, "L": 13}.items():
    d.column_dimensions[col].width = w
banner(d, "B1:L1", "SmartForecast – Demand Forecasting & Decision Support", 20, NAVY, 38)
banner(d, "B2:L2", "AI-Developed Operations Management Application | MAN3506", 11, NAVY2, 20)
d.merge_cells("B3:L3")
put(d, "B3", "Welcome! SmartForecast builds four classic time-series forecasting models (simple moving average, "
    "weighted moving average, exponential smoothing and linear regression), backtests them on your historical "
    "demand using the same evaluation periods, and recommends the most accurate one. Work top-to-bottom: "
    "light-blue cells are inputs; everything else updates automatically. Example data: simulated monthly "
    "demand for automotive brake-pad sets.", F(10, False, "1F3864"), LGRAY, align=WRAP)
d.row_dimensions[3].height = 54


def step(rng, text):
    banner(d, rng, text, 11, NAVY, 20)


# ---- STEP 1 models
step("B5:D5", "STEP 1 – SELECT FORECASTING MODELS")
for c, t in zip("BCD", ["Forecasting model", "Include?", "Forecasting starts in period… (minimum history)"]):
    put(d, f"{c}6", t, F(9, True, NAVY), LGRAY, border=BOX)
model_rows = {"MA": 7, "WMA": 8, "ES": 9, "LR": 10}
start_desc = {
    "MA": '=IF(ISNUMBER(Start_MA),"Period "&Start_MA&"  (needs the "&MA_n&" previous periods)","Check the moving average window")',
    "WMA": '=IF(ISNUMBER(Start_WMA),"Period "&Start_WMA&"  (needs the "&WMA_k&" previous periods)","Check the number of weighted periods")',
    "ES": '="Period 2  (initial forecast = first actual demand)"',
    "LR": '="Period 3  (needs at least 2 previous periods to fit a line)"',
}
for k, r in model_rows.items():
    put(d, f"B{r}", ref.MODELS[ref.KEYS.index(k)], F(10, True), border=BOX)
    c = put(d, f"C{r}", "Yes", align=CENTER)
    input_cell(c)
    put(d, f"D{r}", start_desc[k], F(9, False, "595959"), border=BOX)
    name(f"Sel_{k}", S_DASH, f"$C${r}")
dv_yes = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False, showErrorMessage=True,
                        errorTitle="Yes or No", error="Choose Yes or No.")
d.add_data_validation(dv_yes)
dv_yes.add("C7:C10")

# ---- STEP 2 data
step("B12:D12", "STEP 2 – DATA SIZE, FREQUENCY & SOURCE")
rows2 = [
    (13, "Number of historical observations (N)", 24, "N_Input",
     '="Whole number from 1 to 500. Minimum for the selected models: "&MinN&" observations."'),
    (14, "Period frequency", "Months", "Freq", '="Used for labels only (e.g. Next "&LOWER(PeriodWord)&" forecast)."'),
    (15, "Data source", SOURCES[0], "Data_Source",
     '=IF(SrcCustom,"Paste demand (oldest first) into the blue column C of the Historical Data sheet.",'
     '"Built-in simulated test dataset ("&DS_Len&" periods) – see the Instructions & Testing sheet.")'),
]
for r, lab, val, nm, note in rows2:
    put(d, f"B{r}", lab, F(10, True), border=BOX)
    c = put(d, f"C{r}", val, align=CENTER)
    input_cell(c)
    put(d, f"D{r}", note, F(9, False, "595959"), border=BOX, align=Alignment(wrap_text=True, vertical="center"))
    name(nm, S_DASH, f"$C${r}")
d.row_dimensions[15].height = 26
put(d, "B16", "Observations found in the data source", F(10), border=BOX)
put(d, "C16", "=DS_Len", F(10, True), align=CENTER, border=BOX)
put(d, "D16", '=IF(SrcCustom,"Last filled row of column C on the Historical Data sheet.","Fixed length of the sample dataset.")',
    F(9, False, "595959"), border=BOX)
dv_n = DataValidation(type="whole", operator="between", formula1="1", formula2=str(MAXN), showErrorMessage=True,
                      errorTitle="Invalid observation count", error="Please enter a whole number from 1 to 500.")
dv_f = DataValidation(type="list", formula1='"' + ",".join(FREQS) + '"', showErrorMessage=True)
dv_s = DataValidation(type="list", formula1='"' + ",".join(SOURCES) + '"', showErrorMessage=True)
for dv, c in ((dv_n, "C13"), (dv_f, "C14"), (dv_s, "C15")):
    d.add_data_validation(dv)
    dv.add(c)

# ---- STEP 3 parameters
step("B18:D18", "STEP 3 – FORECASTING PARAMETERS (defaults work well)")
put(d, "B19", "Moving average window n (periods)", F(10, True), border=BOX)
input_cell(put(d, "C19", 3, align=CENTER))
put(d, "D19", '="Default 3. Whole number from 1 to "&MAX(N_Eff-1,1)&"."', F(9, False, "595959"), border=BOX)
name("MA_n", S_DASH, "$C$19")
put(d, "B20", "Weighted moving average: number of periods k", F(10, True), border=BOX)
input_cell(put(d, "C20", 3, align=CENTER))
put(d, "D20", "Default 3. Whole number from 2 to 6. Only the first k weights below are used.",
    F(9, False, "595959"), border=BOX)
name("WMA_k", S_DASH, "$C$20")
wlabels = ["Weight – period t−1 (most recent)", "Weight – period t−2", "Weight – period t−3",
           "Weight – period t−4", "Weight – period t−5", "Weight – period t−6 (oldest possible)"]
wdefaults = [0.5, 0.3, 0.2, 0, 0, 0]
for j in range(6):
    r = 21 + j
    put(d, f"B{r}", wlabels[j], F(10), border=BOX)
    input_cell(put(d, f"C{r}", wdefaults[j], fmt="0.0%", align=CENTER))
    put(d, f"D{r}",
        f'=IF(NOT(ISNUMBER(WMA_k)),"—",IF({j + 1}<=WMA_k,IF(AND(ISNUMBER(C{r}),C{r}>=0),"Used",'
        f'"INVALID"),"Not used"))&IF(AND({j + 1}<=WMA_k,{j + 1}=WMA_k),"  ← oldest period in use","")',
        F(9, False, "595959"), border=BOX)
    name(f"W_{j + 1}", S_DASH, f"$C${r}")
put(d, "B27", "Sum of weights in use (must be 100%)", F(10, True), border=BOX)
put(d, "C27", "=W_Sum", F(10, True), fmt="0.0%", align=CENTER, border=BOX)
put(d, "D27", '=IF(Weights_OK,"OK – weights are valid.","Weights must be nonnegative and add up to 100%.")',
    F(9, True), border=BOX)
put(d, "B28", "Exponential smoothing constant α (alpha)", F(10, True), border=BOX)
input_cell(put(d, "C28", 0.3, fmt="0.00", align=CENTER))
put(d, "D28", "Default 0.30. Between 0 and 1 (higher = reacts faster to recent demand).",
    F(9, False, "595959"), border=BOX)
name("Alpha", S_DASH, "$C$28")
put(d, "B29", "Recommendation criterion", F(10, True), border=BOX)
input_cell(put(d, "C29", "MAD", align=CENTER))
put(d, "D29", "Default MAD. Options: MAD, MSE, RMSE, MAPE, Absolute MFE (lower is better).",
    F(9, False, "595959"), border=BOX)
name("Criterion", S_DASH, "$C$29")
dv_w = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", showErrorMessage=True,
                      errorTitle="Invalid weight", error="Weights must be between 0% and 100%.")
dv_k = DataValidation(type="whole", operator="between", formula1="2", formula2="6", showErrorMessage=True,
                      error="Enter a whole number from 2 to 6.")
dv_ma = DataValidation(type="whole", operator="between", formula1="1", formula2="499", showErrorMessage=True,
                       error="Enter a whole number of periods (at least 1).")
dv_a = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", showErrorMessage=True,
                      errorTitle="Invalid alpha", error="Alpha must be between 0 and 1.")
dv_c = DataValidation(type="list", formula1='"' + ",".join(ref.CRITERIA) + '"', showErrorMessage=True)
for dv, rng in ((dv_w, "C21:C26"), (dv_k, "C20"), (dv_ma, "C19"), (dv_a, "C28"), (dv_c, "C29")):
    d.add_data_validation(dv)
    dv.add(rng)

# ---- STEP 4 run
step("B31:D31", "STEP 4 – RUN FORECAST")
d.merge_cells("B32:D33")
put(d, "B32", "No Run button is needed. This is a formula-based application: every model, error measure, chart and "
    "the recommendation recalculate instantly whenever you change a light-blue input. If your Excel is set to "
    "Manual calculation, press F9. (Optional: an import-ready VBA wizard that adds the pop-up workflow is "
    "supplied separately – see the Instructions & Testing sheet.)", F(9, False, "1F3864"), LGREEN, align=WRAP)
d.row_dimensions[32].height = 30
d.row_dimensions[33].height = 30

# ---- STEP 5 navigation
step("B35:D35", "STEP 5 – REVIEW RESULTS (click to navigate)")
nav = [(S_DATA, "Enter or review historical demand, statistics and chart"),
       (S_MA, "Simple moving average calculations, errors and chart"),
       (S_WMA, "Weighted moving average calculations, weights and chart"),
       (S_ES, "Exponential smoothing calculations and chart"),
       (S_LR, "Expanding-window linear regression, equation, R² and chart"),
       (S_CMP, "Side-by-side comparison, rankings, charts and recommendation"),
       (S_TEST, "Instructions, formulas, sample datasets and test results")]
for i, (sh, desc) in enumerate(nav):
    r = 36 + i
    c = put(d, f"B{r}", "→ " + sh, F(10, True, "0563C1"), border=BOX)
    c.hyperlink = f"#{q(sh)}!A1"
    put(d, f"D{r}", desc, F(9, False, "595959"), border=BOX)
    d.merge_cells(f"B{r}:C{r}")

# ---- right panel: validation
banner(d, "F5:L5", "DATA VALIDATION STATUS", 11, NAVY, 20)
d.merge_cells("F6:L6")
put(d, "F6", '=IF(AllOK,"✔ All inputs are valid – results below are up to date.","⚠ "&INDEX(H8:H21,MATCH("ERROR",G8:G21,0)))',
    F(11, True), align=Alignment(wrap_text=True, vertical="center", indent=1))
d.row_dimensions[6].height = 34
for c, t in zip("FGH", ["Check", "Result", "Details"]):
    put(d, f"{c}7", t, F(9, True, NAVY), LGRAY, border=BOX)
d.merge_cells("H7:L7")
checks = [
    ("Model selection", "NumSelected>=1", None, '"At least one model is selected."',
     '"Please select at least one forecasting model."'),
    ("Data source", "SrcValid", None, '"Data source recognised."', '"Please choose a valid data source from the list."'),
    ("Observation count", "N_Eff>0", None, '"N = "&N_Eff&" observations."',
     '"Number of observations must be a whole number from 1 to 500."'),
    ("Enough observations", "N_Eff>=MinN", None, '"Enough history for the selected models."',
     '"Please enter at least "&MinN&" historical observations for the selected models."'),
    ("Dataset length", "Check_Len", None, '"Dataset covers all N periods."',
     '"The selected sample dataset has only "&DS_Len&" observations. Reduce N or choose My data."'),
    ("Missing values", "Cnt_Missing=0", None, '"No blank demand cells in periods 1 to N."',
     '"Historical demand contains missing or invalid observations ("&Cnt_Missing&" blank cell(s) in periods 1 to "&N_Eff&")."'),
    ("Text values", "Cnt_Text=0", None, '"All demand values are numbers."',
     '"Historical demand contains missing or invalid observations ("&Cnt_Text&" text value(s)). Enter numbers only."'),
    ("Negative values", "Cnt_Neg=0", None, '"No negative demand."',
     '"Demand cannot be negative ("&Cnt_Neg&" negative value(s) found)."'),
    ("Data outside N", "Cnt_Beyond=0", None, '"No data below the declared N periods."',
     '"Historical data outside the declared observation count: "&Cnt_Beyond&" value(s) below period "&N_Eff&". Clear them or increase N."'),
    ("Moving average window", "Param_MA_OK", "Sel_MA", '"Window n = "&MA_n&"."',
     '"Moving average window must be a whole number from 1 to "&MAX(N_Eff-1,1)&" (it cannot exceed the data)."'),
    ("Weighted MA periods", "Param_WMA_k_OK", "Sel_WMA", '"k = "&WMA_k&" periods."',
     '"Weighted moving average periods must be a whole number from 2 to 6 and less than N."'),
    ("Weighted MA weights", "Weights_OK", "Sel_WMA", '"Weights are nonnegative and add up to 100%."',
     '"Weighted moving average weights must be nonnegative and add up to 100% (currently "&TEXT(W_Sum,"0.0%")&")."'),
    ("Alpha", "Param_ES_OK", "Sel_ES", '"Alpha = "&Alpha&"."', '"Alpha must be between 0 and 1."'),
    ("Recommendation criterion", "CritValid", None, '"Criterion: "&Criterion&"."',
     '"Please choose a criterion: MAD, MSE, RMSE, MAPE or Absolute MFE."'),
]
for i, (lab, cond, sel, okmsg, errmsg) in enumerate(checks):
    r = 8 + i
    put(d, f"F{r}", lab, F(9), border=BOX)
    if sel:
        res = f'=IF({sel}<>"Yes","n/a",IF({cond},"OK","ERROR"))'
    else:
        res = f'=IF({cond},"OK","ERROR")'
    put(d, f"G{r}", res, F(9, True), align=CENTER, border=BOX)
    d.merge_cells(f"H{r}:L{r}")
    put(d, f"H{r}", f'=IF(G{r}="ERROR",{errmsg},IF(G{r}="n/a","Model not selected – check skipped.",{okmsg}))',
        F(9), border=BOX)
d.conditional_formatting.add("G8:G21", CellIsRule(operator="equal", formula=['"OK"'], fill=fill(LGREEN), font=F(9, True, GREEN)))
d.conditional_formatting.add("G8:G21", CellIsRule(operator="equal", formula=['"ERROR"'], fill=fill(LRED), font=F(9, True, RED)))
d.conditional_formatting.add("F6", FormulaRule(formula=["AllOK"], fill=fill(LGREEN), font=F(11, True, GREEN)))
d.conditional_formatting.add("F6", FormulaRule(formula=["NOT(AllOK)"], fill=fill(LRED), font=F(11, True, RED)))

# ---- right panel: recommendation (values come from Model Comparison)
banner(d, "F23:L23", "RECOMMENDATION", 11, GREEN, 20)
rec_rows = [
    (24, "Recommended model", '=IF(Rec_Row>0,Rec_Model,"No recommendation")', None, 13),
    (25, "Evaluation criterion", '=Criterion&" (lowest value wins)"', None, 10),
    (26, "Winning accuracy value", '=Rec_ValueText', None, 10),
    (27, "Recommended next-period forecast", '=IF(Rec_Row>0,Rec_Next,"—")', NUM, 13),
    (28, "Forecast is for", '=IF(Rec_Row>0,PeriodWord&" "&(N_Eff+1),"—")', None, 10),
    (29, "Common evaluation window", '=IF(AllOK,"Periods "&EvalStart&" to "&N_Eff,"—")', None, 10),
    (30, "Evaluated forecasts / valid MAPE obs.", '=IF(AllOK,Eval_Count&" forecasts / "&Eval_MAPE_n&" for MAPE","—")', None, 10),
]
for r, lab, f_, fmt, size in rec_rows:
    put(d, f"F{r}", lab, F(10, True), LGRAY, border=BOX)
    d.merge_cells(f"G{r}:L{r}")
    put(d, f"G{r}", f_, F(size, True, NAVY), fmt=fmt, border=BOX, align=Alignment(horizontal="left", indent=1))
d.merge_cells("F31:L32")
put(d, "F31", "=Rec_Text", F(10, True, GREEN), LGREEN, align=Alignment(wrap_text=True, vertical="center", indent=1))
d.row_dimensions[31].height = 24
d.row_dimensions[32].height = 24
d.merge_cells("F33:L33")
put(d, "F33", "=Tie_Text", F(9, False, "7F6000"), align=WRAP)
d.merge_cells("F34:L34")
put(d, "F34", "Note: the recommendation is based on historical backtesting; past forecasting accuracy does not "
    "guarantee future performance.", F(8, False, "595959", italic=True), align=WRAP)
d.row_dimensions[34].height = 24
d.conditional_formatting.add("F31", FormulaRule(formula=["Rec_Row=0"], fill=fill(LRED), font=F(10, True, RED)))

# ---- right panel: accuracy summary
banner(d, "F36:L36", "ACCURACY SUMMARY (common evaluation window)", 11, NAVY, 20)
for c, t in zip("FGHIJKL", ["Model", "Selected", "MAD", "RMSE", "MAPE", "Next forecast", "Rank"]):
    put(d, f"{c}37", t, F(9, True, NAVY), LGRAY, border=BOX, align=CENTER)
for i, k in enumerate(ref.KEYS):
    r, cr = 38 + i, 14 + i
    put(d, f"F{r}", ref.MODELS[i], F(9, True), border=BOX)
    for c, src, fmt in (("G", "C", None), ("H", "E", NUM), ("I", "G", NUM), ("J", "H", PCT), ("K", "L", NUM),
                        ("L", "N", None)):
        put(d, f"{c}{r}", f"={q(S_CMP)}!{src}{cr}", F(9), fmt=fmt, border=BOX, align=CENTER)
d.conditional_formatting.add("F38:L41", FormulaRule(formula=["$L38=1"], fill=fill(LGREEN), font=F(9, True, GREEN)))

# ---- engine block
banner(d, "B45:D45", "CALCULATION ENGINE (automatic – do not edit)", 10, "7F7F7F", 18)
put(d, "B46", "These transparent helper values drive the validation checks and the models.",
    F(8, False, "7F7F7F", italic=True))
IDX = f"(ROW(DemandUsed)-ROW({q(S_DATA)}!$D${DATA0})+1)"
IDXI = f"(ROW(DemandInput)-ROW({q(S_DATA)}!$C${DATA0})+1)"
engine = [
    ("N_Eff", "Usable N (0 if N is invalid)",
     "=IF(ISNUMBER(N_Input),IF(AND(N_Input=INT(N_Input),N_Input>=1,N_Input<=500),N_Input,0),0)", None),
    ("SrcCustom", "Source is My data?", f'=Data_Source="{SOURCES[0]}"', None),
    ("SrcValid", "Source valid?", "=ISNUMBER(MATCH(Data_Source,Src_List,0))", None),
    ("DS_Len", "Observations in source",
     f"=IF(SrcCustom,SUMPRODUCT(MAX((LEN(DemandInput)>0)*{IDXI})),IF(SrcValid,{LIBN},0))", None),
    ("Check_Len", "Source long enough?", "=IF(SrcCustom,TRUE,N_Eff<=DS_Len)", None),
    ("Cnt_Missing", "Blank cells in periods 1..N", f"=SUMPRODUCT(({IDX}<=N_Eff)*(LEN(DemandUsed)=0))", None),
    ("Cnt_Text", "Text cells in periods 1..N",
     f"=SUMPRODUCT(({IDX}<=N_Eff)*ISTEXT(DemandUsed)*(LEN(DemandUsed)>0))", None),
    ("Cnt_Neg", "Negative values in periods 1..N",
     f"=SUMPRODUCT(({IDX}<=N_Eff)*ISNUMBER(DemandUsed)*(DemandUsed<0))", None),
    ("Cnt_Beyond", "Values below period N (My data)",
     f"=IF(SrcCustom,SUMPRODUCT(({IDXI}>N_Eff)*(LEN(DemandInput)>0)),0)", None),
    ("Param_MA_OK", "MA window valid?",
     "=IF(ISNUMBER(MA_n),AND(MA_n=INT(MA_n),MA_n>=1,MA_n<=N_Eff-1),FALSE)", None),
    ("Param_WMA_k_OK", "WMA periods valid?",
     "=IF(ISNUMBER(WMA_k),AND(WMA_k=INT(WMA_k),WMA_k>=2,WMA_k<=6,WMA_k<=N_Eff-1),FALSE)", None),
    ("W_Sum", "Sum of weights in use", '=SUMIFS(Dashboard!$C$21:$C$26,Dashboard!$D$21:$D$26,"Used*")', "0.0%"),
    ("Weights_OK", "Weights valid?",
     '=AND(Param_WMA_k_OK,COUNTIF(Dashboard!$D$21:$D$26,"INVALID*")=0,ABS(W_Sum-1)<=0.000001)', None),
    ("Param_WMA_OK", "WMA parameters valid?", "=AND(Param_WMA_k_OK,Weights_OK)", None),
    ("Param_ES_OK", "Alpha valid?", "=IF(ISNUMBER(Alpha),AND(Alpha>=0,Alpha<=1),FALSE)", None),
    ("Start_MA", "MA first forecast period", '=IF(Param_MA_OK,MA_n+1,"")', None),
    ("Start_WMA", "WMA first forecast period", '=IF(Param_WMA_k_OK,WMA_k+1,"")', None),
    ("Start_ES", "ES first forecast period", "=2", None),
    ("Start_LR", "LR first forecast period", "=3", None),
    ("EvalStart", "Common evaluation start period",
     '=MAX(IF(Sel_MA="Yes",N(Start_MA),0),IF(Sel_WMA="Yes",N(Start_WMA),0),IF(Sel_ES="Yes",Start_ES,0),'
     'IF(Sel_LR="Yes",Start_LR,0))', None),
    ("MinN", "Minimum observations required", "=MAX(EvalStart,4)", None),
    ("OK_Data", "Data valid?",
     "=AND(N_Eff>0,SrcValid,Check_Len,Cnt_Missing=0,Cnt_Text=0,Cnt_Neg=0,Cnt_Beyond=0)", None),
    ("OK_MA", "MA can be calculated?", "=AND(OK_Data,Param_MA_OK)", None),
    ("OK_WMA", "WMA can be calculated?", "=AND(OK_Data,Param_WMA_OK)", None),
    ("OK_ES", "ES can be calculated?", "=AND(OK_Data,Param_ES_OK)", None),
    ("OK_LR", "LR can be calculated?", "=OK_Data", None),
    ("NumSelected", "Models selected", '=COUNTIF(Dashboard!$C$7:$C$10,"Yes")', None),
    ("CritValid", "Criterion valid?", "=ISNUMBER(MATCH(Criterion,Crit_List,0))", None),
    ("AllOK", "All checks passed?", '=COUNTIF(Dashboard!$G$8:$G$21,"ERROR")=0', None),
    ("PeriodWord", "Period word",
     '=IF(ISNUMBER(MATCH(Freq,Freq_List,0)),LEFT(Freq,LEN(Freq)-1),"Period")', None),
]
for i, (nm, lab, f_, fmt) in enumerate(engine):
    r = 47 + i
    put(d, f"B{r}", lab, F(8, False, "7F7F7F"))
    put(d, f"C{r}", f_, F(8, False, "7F7F7F"), fmt=fmt, align=Alignment(horizontal="center"))
    put(d, f"D{r}", nm, F(8, False, "A6A6A6", italic=True))
    name(nm, S_DASH, f"$C${r}")
ENGINE_END = 47 + len(engine)
# lists for validation / matching
put(d, f"B{ENGINE_END + 1}", "Lists:", F(8, True, "7F7F7F"))
for j, s_ in enumerate(SOURCES):
    put(d, f"F{ENGINE_END + 1 + j}", s_, F(8, False, "A6A6A6"))
for j, s_ in enumerate(ref.CRITERIA):
    put(d, f"G{ENGINE_END + 1 + j}", s_, F(8, False, "A6A6A6"))
for j, s_ in enumerate(FREQS):
    put(d, f"H{ENGINE_END + 1 + j}", s_, F(8, False, "A6A6A6"))
name("Src_List", S_DASH, f"$F${ENGINE_END + 1}:$F${ENGINE_END + len(SOURCES)}")
name("Crit_List", S_DASH, f"$G${ENGINE_END + 1}:$G${ENGINE_END + len(ref.CRITERIA)}")
name("Freq_List", S_DASH, f"$H${ENGINE_END + 1}:$H${ENGINE_END + len(FREQS)}")
d.freeze_panes = "A4"

# =====================================================================================
# HISTORICAL DATA
# =====================================================================================
h = sheets[S_DATA]
for col, w in {"A": 10, "B": 16, "C": 18, "D": 18, "E": 22, "F": 3, "G": 30, "H": 16}.items():
    h.column_dimensions[col].width = w
title(h, "Historical Data", "Paste demand in chronological order (oldest first) into the blue column C. "
      "Period numbers are generated automatically.", "P")
h.merge_cells("A3:E3")
put(h, "A3", '="Frequency: "&Freq&"   |   Declared observations N: "&IF(N_Eff>0,N_Eff,"invalid")&'
    '"   |   Source in use: "&Data_Source', F(9, True, NAVY), align=WRAP)
h.merge_cells("A4:E4")
put(h, "A4", "Default data: SIMULATED monthly demand (units) for automotive brake-pad sets, Jan-2024 to Dec-2025. "
    "Column D shows the values the models actually use.", F(8, False, "7F7F7F", italic=True), align=WRAP)
h.row_dimensions[4].height = 24
for c, t in zip("ABCDE", ['="Period ("&Freq&")"', "Label (optional)", "Demand – INPUT", "Demand used by models",
                          "Row check"]):
    put(h, f"{c}5", t, F(9, True, "FFFFFF"), NAVY, align=CENTER, border=BOX)
h.row_dimensions[5].height = 28
months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
for i in range(1, MAXN + 1):
    r = DATA0 + i - 1
    put(h, f"A{r}", f'=IF({i}<=N_Eff,{i},"")', align=Alignment(horizontal="center"))
    c = h[f"B{r}"]
    c.font = F(9)
    if i <= len(ref.DEFAULT_DATA):
        c.value = f"{months[(i - 1) % 12]}-{2024 + (i - 1) // 12}"
    c = h[f"C{r}"]
    c.fill = fill(LBLUE)
    c.font = F(10, False, "1F4E79")
    c.number_format = "General"
    if i <= len(ref.DEFAULT_DATA):
        c.value = ref.DEFAULT_DATA[i - 1]
    put(h, f"D{r}", f'=IF(SrcCustom,IF(C{r}="","",C{r}),IF(AND(SrcValid,{i}<={LIBN}),'
        f'INDEX(Lib_Data,{i},MATCH(Data_Source,Lib_Names,0)),""))', fmt="General",
        align=Alignment(horizontal="right"))
    put(h, f"E{r}", f'=IF({i}<=N_Eff,IF(LEN(D{r})=0,"Missing",IF(ISTEXT(D{r}),"Text – not a number",'
        f'IF(D{r}<0,"Negative","OK"))),IF(AND(SrcCustom,LEN(C{r})>0),"Outside declared N",""))',
        F(9), align=Alignment(horizontal="center"))
    put(h, f"P{r}", f"=IF(ISNUMBER(A{r}),A{r},NA())", F(8, False, "A6A6A6"))
    put(h, f"Q{r}", f"=IF(AND(ISNUMBER(A{r}),ISNUMBER(D{r})),D{r},NA())", F(8, False, "A6A6A6"))
name("DemandInput", S_DATA, f"$C${DATA0}:$C${DATA0 + MAXN - 1}")
name("DemandUsed", S_DATA, f"$D${DATA0}:$D${DATA0 + MAXN - 1}")
last = DATA0 + MAXN - 1
h.conditional_formatting.add(f"E{DATA0}:E{last}", CellIsRule(operator="equal", formula=['"OK"'], font=F(9, False, GREEN)))
h.conditional_formatting.add(f"E{DATA0}:E{last}", FormulaRule(formula=[f'AND(E{DATA0}<>"",E{DATA0}<>"OK")'],
                                                             fill=fill(LRED), font=F(9, True, RED)))
dv_d = DataValidation(type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
                      showErrorMessage=True, errorTitle="Invalid demand",
                      error="Demand must be a number greater than or equal to 0.")
h.add_data_validation(dv_d)
dv_d.add(f"C{DATA0}:C{last}")
h.freeze_panes = f"A{DATA0}"
h["C5"].comment = Comment("Paste numeric demand here, oldest period first. Pasting bypasses Excel's input "
                          "validation, so the Row check column and the Dashboard re-validate every value.", "SmartForecast")
# stats
banner(h, "G5:H5", "DESCRIPTIVE STATISTICS (periods 1..N)", 10, NAVY)
RNG = "INDEX(DemandUsed,1):INDEX(DemandUsed,N_Eff)"
stats = [("Number of observations", "=IF(OK_Data,N_Eff,\"—\")", "#,##0"),
         ("Total demand", f'=IF(OK_Data,SUM({RNG}),"—")', NUM),
         ("Mean (average) demand", f'=IF(OK_Data,AVERAGE({RNG}),"—")', NUM),
         ("Median demand", f'=IF(OK_Data,MEDIAN({RNG}),"—")', NUM),
         ("Standard deviation (sample)", f'=IF(AND(OK_Data,N_Eff>=2),STDEV({RNG}),"—")', NUM),
         ("Minimum", f'=IF(OK_Data,MIN({RNG}),"—")', NUM),
         ("Maximum", f'=IF(OK_Data,MAX({RNG}),"—")', NUM),
         ("Coefficient of variation", f'=IF(AND(OK_Data,N_Eff>=2),IF(AVERAGE({RNG})<>0,STDEV({RNG})/AVERAGE({RNG}),"N/A"),"—")', PCT),
         ("Zero-demand periods", f'=IF(OK_Data,COUNTIF({RNG},0),"—")', "#,##0"),
         ("Data status", '=IF(OK_Data,"✔ Valid","⚠ Fix data – see Dashboard")', None)]
for i, (lab, f_, fmt) in enumerate(stats):
    r = 6 + i
    put(h, f"G{r}", lab, F(9), LGRAY, border=BOX)
    put(h, f"H{r}", f_, F(9, True), fmt=fmt, border=BOX, align=Alignment(horizontal="right"))
ch = ScatterChart()
chart_common(ch, "Historical demand (values used by the models)", "Period", "Demand (units)", 17, 8.5)
ch.style = 13
scatter_series(ch, h, 16, 17, DATA0, last, "Actual demand", NAVY2, marker="circle", width=19050)
ch.series[0].marker.size = 5
h.add_chart(ch, "G17")
for col in "PQ":
    h.column_dimensions[col].hidden = True
put(h, "P5", "Chart X", F(8, False, "A6A6A6"))
put(h, "Q5", "Chart Y", F(8, False, "A6A6A6"))


# =====================================================================================
# MODEL SHEETS
# =====================================================================================
def model_sheet(key, sheet_name, subtitle, fc_cols, fcol, ok_name, start_name, extra_param_block):
    """fc_cols: list of (header, formula_template, fmt) for the model-specific columns before/including the
    forecast column. Templates use {r} (row), {p} (previous row) and {A} (period cell)."""
    ws = sheets[sheet_name]
    ncols = 2 + len(fc_cols) + 7
    lastcol = L(ncols)
    title(ws, sheet_name, subtitle, L(ncols + 12))
    sel = f"Sel_{key}"
    ws.merge_cells(f"A3:{lastcol}3")
    put(ws, "A3", f'=IF({sel}<>"Yes","ⓘ This model is NOT selected on the Dashboard – it is shown for reference but '
        f'excluded from the comparison and recommendation.",IF({ok_name},"✔ Selected – included in the model '
        f'comparison.","⚠ Results unavailable – "&INDEX(Dashboard!$H$8:$H$21,MATCH("ERROR",Dashboard!$G$8:$G$21,0))))',
        F(10, True), align=Alignment(vertical="center", indent=1))
    ws.row_dimensions[3].height = 22
    ws.conditional_formatting.add("A3", FormulaRule(formula=[f'AND({sel}="Yes",{ok_name})'], fill=fill(LGREEN), font=F(10, True, GREEN)))
    ws.conditional_formatting.add("A3", FormulaRule(formula=[f'{sel}<>"Yes"'], fill=fill(LGRAY), font=F(10, True, "595959")))
    ws.conditional_formatting.add("A3", FormulaRule(formula=[f'NOT({ok_name})'], fill=fill(LRED), font=F(10, True, RED)))

    c_fc = L(2 + len(fc_cols))           # forecast column (last of fc_cols)
    c_err, c_abs, c_sq, c_ape, c_dir, c_win, c_note = [L(2 + len(fc_cols) + j) for j in range(1, 8)]
    R = f"{M0}:{{c}}{MLAST}"

    def col(c):
        return f"${c}${M0}:${c}${MLAST}"

    # ---- key results block
    banner(ws, "A5:D5", "KEY RESULTS", 10, NAVY)
    key_rows = [
        ("Next-period forecast", f'=IF(AND({ok_name},N_Eff>0),INDEX({col(c_fc)},N_Eff+1),"N/A")', NUM),
        ("Forecast is for", '=IF(N_Eff>0,PeriodWord&" "&(N_Eff+1),"—")', None),
        ("First forecast period", f"={start_name}", None),
        ("Common evaluation window", '=IF(AllOK,"Periods "&EvalStart&" to "&N_Eff,"— (see Dashboard)")', None),
        ("Included in comparison?", f'=IF(AND({sel}="Yes",AllOK),"Yes",IF({sel}<>"Yes","No – not selected","No – inputs invalid"))', None),
    ]
    for i, (lab, f_, fmt) in enumerate(key_rows):
        r = 6 + i
        ws.merge_cells(f"A{r}:B{r}")
        put(ws, f"A{r}", lab, F(9, True), LGRAY, border=BOX)
        ws.merge_cells(f"C{r}:D{r}")
        put(ws, f"C{r}", f_, F(10 if i else 12, True, NAVY), fmt=fmt, border=BOX, align=Alignment(horizontal="right"))
        ws[f"D{r}"].border = BOX
    ws.merge_cells("A11:D14")
    put(ws, "A11", "Positive error = actual above forecast (UNDER-forecasting); negative error = actual below "
        "forecast (OVER-forecasting). Blank forecasts (not enough history) are excluded from all accuracy measures; "
        "the next-period forecast row is never included because its actual demand is unknown.",
        F(8, False, "595959", italic=True), align=WRAP)

    # ---- metrics block
    banner(ws, "E5:G5", "FORECAST ACCURACY", 10, NAVY)
    put(ws, "E6", "Measure", F(9, True, NAVY), LGRAY, border=BOX)
    put(ws, "F6", "All available forecasts", F(9, True, NAVY), LGRAY, border=BOX, align=CENTER)
    put(ws, "G6", "Common window (used for comparison)", F(9, True, NAVY), LGRAY, border=BOX, align=CENTER)
    ws.row_dimensions[6].height = 30
    E, A_, S_, AP, W = col(c_err), col(c_abs), col(c_sq), col(c_ape), col(c_win)
    met = [
        ("Evaluated forecasts", f"=COUNT({E})", f"=SUM({W})", "#,##0"),
        ("CFE (cumulative error)", f'=IF(F7>0,SUM({E}),"N/A")', f'=IF(G7>0,SUMIFS({E},{W},1),"N/A")', NUM),
        ("MFE (bias)", '=IF(F7>0,F8/F7,"N/A")', '=IF(G7>0,G8/G7,"N/A")', NUM),
        ("MAD", f'=IF(F7>0,SUM({A_})/F7,"N/A")', f'=IF(G7>0,SUMIFS({A_},{W},1)/G7,"N/A")', NUM),
        ("MSE", f'=IF(F7>0,SUM({S_})/F7,"N/A")', f'=IF(G7>0,SUMIFS({S_},{W},1)/G7,"N/A")', NUM),
        ("RMSE", '=IF(F7>0,SQRT(F11),"N/A")', '=IF(G7>0,SQRT(G11),"N/A")', NUM),
        ("MAPE", f'=IF(COUNT({AP})>0,SUM({AP})/COUNT({AP}),"N/A")',
         f'=IF(COUNTIFS({W},1,{AP},">=0")>0,SUMIFS({AP},{W},1)/COUNTIFS({W},1,{AP},">=0"),"N/A")', PCT),
        ("Excluded from MAPE (zero demand)", f"=F7-COUNT({AP})", f'=G7-COUNTIFS({W},1,{AP},">=0")', "#,##0"),
        ("Bias interpretation", '=IF(ISNUMBER(F9),IF(F9>0,"Under-forecasting",IF(F9<0,"Over-forecasting","No bias")),"—")',
         '=IF(ISNUMBER(G9),IF(G9>0,"Under-forecasting",IF(G9<0,"Over-forecasting","No bias")),"—")', None),
    ]
    for i, (lab, f1, f2, fmt) in enumerate(met):
        r = 7 + i
        put(ws, f"E{r}", lab, F(9), border=BOX)
        put(ws, f"F{r}", f1, F(9), fmt=fmt, border=BOX, align=Alignment(horizontal="right"))
        put(ws, f"G{r}", f2, F(9, True), fmt=fmt, border=BOX, align=Alignment(horizontal="right"))

    # ---- parameter block (model-specific)
    extra_param_block(ws)

    # ---- table headers
    hdr = ["Period", "Actual demand"] + [h_[0] for h_ in fc_cols] + [
        "Error (A − F)", "|Error|", "Error²", "|% Error|", "Direction", "In common window (1/0)", "Note"]
    for j, t in enumerate(hdr):
        put(ws, f"{L(j + 1)}{M0 - 1}", t, F(9, True, "FFFFFF"), NAVY, align=CENTER, border=BOX)
    ws.row_dimensions[M0 - 1].height = 30
    for i in range(1, MAXN + 2):
        r = M0 + i - 1
        p = r - 1
        ws[f"A{r}"].value = i
        ws[f"A{r}"].font = F(9)
        ws[f"A{r}"].alignment = Alignment(horizontal="center")
        put(ws, f"B{r}", f'=IF(A{r}<=N_Eff,INDEX(DemandUsed,A{r}),"")', F(9), fmt=NUM)
        for j, (_, tmpl, fmt) in enumerate(fc_cols):
            cl = L(3 + j)
            t = tmpl(i) if callable(tmpl) else tmpl
            put(ws, f"{cl}{r}", t.format(r=r, p=p, A=f"A{r}", i=i), F(9, cl == c_fc), fmt=fmt)
        put(ws, f"{c_err}{r}", f'=IF(AND(A{r}<=N_Eff,ISNUMBER({c_fc}{r})),B{r}-{c_fc}{r},"")', F(9), fmt=NUM)
        put(ws, f"{c_abs}{r}", f'=IF(ISNUMBER({c_err}{r}),ABS({c_err}{r}),"")', F(9), fmt=NUM)
        put(ws, f"{c_sq}{r}", f'=IF(ISNUMBER({c_err}{r}),{c_err}{r}^2,"")', F(9), fmt=NUM)
        put(ws, f"{c_ape}{r}", f'=IF(ISNUMBER({c_err}{r}),IF(B{r}<>0,{c_abs}{r}/B{r},""),"")', F(9), fmt=PCT)
        put(ws, f"{c_dir}{r}", f'=IF(ISNUMBER({c_err}{r}),IF({c_err}{r}>0,"Under-forecast",IF({c_err}{r}<0,'
            f'"Over-forecast","Exact")),"")', F(8))
        put(ws, f"{c_win}{r}", f'=IF(AND(ISNUMBER({c_err}{r}),EvalStart>0,A{r}>=EvalStart),1,0)', F(8, False, "7F7F7F"),
            align=Alignment(horizontal="center"))
        put(ws, f"{c_note}{r}", f'=IF(A{r}=N_Eff+1,IF(ISNUMBER({c_fc}{r}),"◄ NEXT-PERIOD FORECAST",""),'
            f'IF(AND(A{r}<=N_Eff,NOT(ISNUMBER({c_fc}{r})),{ok_name}),"Not enough history",'
            f'IF(AND(A{r}<=N_Eff,ISNUMBER({c_ape}{r})=FALSE,ISNUMBER({c_err}{r})),"Zero demand – excluded from MAPE","")))', F(8, True, ORANGE))
    rng = f"A{M0}:{c_note}{MLAST}"
    ws.conditional_formatting.add(rng, FormulaRule(formula=[f"$A{M0}=N_Eff+1"], fill=fill(YELLOW)))
    ws.conditional_formatting.add(f"A{M0}:A{MLAST}", FormulaRule(formula=[f"$A{M0}>N_Eff+1"], font=F(9, False, "D9D9D9")))
    ws.conditional_formatting.add(f"{c_err}{M0}:{c_err}{MLAST}", FormulaRule(formula=[f'AND(ISNUMBER({c_err}{M0}),{c_err}{M0}<0)'], font=F(9, False, RED)))
    ws.conditional_formatting.add(f"{c_err}{M0}:{c_err}{MLAST}", FormulaRule(formula=[f'AND(ISNUMBER({c_err}{M0}),{c_err}{M0}>0)'], font=F(9, False, "2F5597")))
    ws.conditional_formatting.add(f"{c_win}{M0}:{c_win}{MLAST}", CellIsRule(operator="equal", formula=["1"], fill=fill(LGREEN)))
    ws.conditional_formatting.add(f"{c_win}{M0}:{c_win}{MLAST}", CellIsRule(operator="equal", formula=["0"], font=F(8, False, "D9D9D9")))
    for j in range(1, ncols + 1):
        cl = L(j)
        if cl not in ("E", "F", "G"):
            ws.column_dimensions[cl].width = 13
    ws.column_dimensions["A"].width = 9
    ws.column_dimensions["E"].width = 24
    ws.column_dimensions["F"].width = 15
    ws.column_dimensions["G"].width = 17
    ws.column_dimensions[c_note].width = 30
    ws.column_dimensions[c_dir].width = 14
    if ncols < 11:
        ws.column_dimensions["K"].width = 34
    ws.freeze_panes = f"B{M0}"

    # ---- chart helpers (hidden) and chart
    hx = ncols + 14   # helper columns start
    hcols = [L(hx + j) for j in range(5)]
    for j, t in enumerate(["X", "Actual", "Forecast", "Next", "Extra"]):
        put(ws, f"{hcols[j]}{M0 - 1}", "Chart " + t, F(8, False, "A6A6A6"))
    for i in range(1, MAXN + 2):
        r = M0 + i - 1
        ws[f"{hcols[0]}{r}"] = f"=IF(A{r}<=N_Eff+1,A{r},NA())"
        ws[f"{hcols[1]}{r}"] = f"=IF(ISNUMBER(B{r}),B{r},NA())"
        ws[f"{hcols[2]}{r}"] = f"=IF(AND(ISNUMBER({c_fc}{r}),A{r}<=N_Eff),{c_fc}{r},NA())"
        ws[f"{hcols[3]}{r}"] = f"=IF(AND(A{r}=N_Eff+1,ISNUMBER({c_fc}{r})),{c_fc}{r},NA())"
    for c in hcols:
        ws.column_dimensions[c].hidden = True
    ch = ScatterChart()
    chart_common(ch, f"{sheet_name}: actual vs forecast demand", "Period", "Demand (units)", 19, 10)
    ch.style = 13
    scatter_series(ch, ws, hx, hx + 1, M0, MLAST, "Actual demand", NAVY, marker="circle", width=19050)
    scatter_series(ch, ws, hx, hx + 2, M0, MLAST, "Forecast (one-step-ahead)", ORANGE, marker="none", width=25400)
    scatter_series(ch, ws, hx, hx + 3, M0, MLAST, "Next-period forecast", GREEN, marker="diamond", width=0)
    ch.series[0].marker.size = 5
    ch.series[2].marker.size = 11
    ws.add_chart(ch, f"{L(ncols + 2)}5")
    return ws, {"fc": c_fc, "err": c_err, "win": c_win, "ape": c_ape, "hx": hx, "ncols": ncols}


def param_block(rows, title_="PARAMETERS (edit on the Dashboard)", start_col="I"):
    def _f(ws):
        c1 = start_col
        c2 = L(ws[start_col + "1"].column + 1)
        c3 = L(ws[start_col + "1"].column + 2)
        banner(ws, f"{c1}5:{c3}5", title_, 10, NAVY)
        for i, (lab, f_, fmt) in enumerate(rows):
            r = 6 + i
            ws.merge_cells(f"{c1}{r}:{c2}{r}")
            put(ws, f"{c1}{r}", lab, F(9, True), LGRAY, border=BOX)
            put(ws, f"{c3}{r}", f_, F(9, True, "1F4E79"), fmt=fmt, border=BOX, align=Alignment(horizontal="right"))
    return _f


# ---- Moving average
MA_FC = ('=IF(AND(OK_MA,{A}>MA_n,{A}<=N_Eff+1),AVERAGE(INDEX(DemandUsed,{A}-MA_n):INDEX(DemandUsed,{A}-1)),"")')
ma_ws, ma_info = model_sheet(
    "MA", S_MA, "Forecast(t) = [Actual(t−1) + … + Actual(t−n)] ÷ n   – uses only the n most recent past periods",
    [("Forecast (MA)", MA_FC, NUM)], "C", "OK_MA", "Start_MA",
    param_block([("Window n (periods)", "=MA_n", None), ("Parameter valid?", '=IF(Param_MA_OK,"Yes","No")', None),
                 ("Formula", '="Average of the previous "&MA_n&" actual values"', None)]))

# ---- Weighted moving average
def wma_formula(i):
    terms = "+".join(f"IF(WMA_k>={j},W_{j}*INDEX(DemandUsed,{{A}}-{j}),0)" for j in range(1, 7))
    return '=IF(AND(OK_WMA,{A}>WMA_k,{A}<=N_Eff+1),' + terms + ',"")'


wma_rows = [("Number of periods k", "=WMA_k", None)] + [
    (wlabels[j].replace("Weight – ", "Weight "), f'=IF(AND(ISNUMBER(WMA_k),{j + 1}<=WMA_k),W_{j + 1},"not used")', "0.0%")
    for j in range(6)] + [("Sum of weights in use", "=W_Sum", "0.0%"), ("Weights valid?", '=IF(Weights_OK,"Yes","No – must be ≥0 and total 100%")', None)]
wma_ws, wma_info = model_sheet(
    "WMA", S_WMA, "Forecast(t) = Σ weight(j) × Actual(t−j), j = 1 (most recent) … k (oldest); weights ≥ 0 and sum to 100%",
    [("Forecast (WMA)", wma_formula, NUM)], "C", "OK_WMA", "Start_WMA", param_block(wma_rows))

# ---- Exponential smoothing
def es_formula(i):
    if i == 1:
        return '=""'
    if i == 2:
        return '=IF(AND(OK_ES,N_Eff>=1),INDEX(DemandUsed,1),"")'
    return '=IF(AND(OK_ES,{A}<=N_Eff+1,ISNUMBER(C{p})),C{p}+Alpha*(B{p}-C{p}),"")'


es_ws, es_info = model_sheet(
    "ES", S_ES, "Forecast(t) = Forecast(t−1) + α × [Actual(t−1) − Forecast(t−1)];  initial forecast for period 2 = actual demand of period 1",
    [("Forecast (ES)", es_formula, NUM)], "C", "OK_ES", "Start_ES",
    param_block([("Smoothing constant α", "=Alpha", "0.00"), ("Alpha valid?", '=IF(Param_ES_OK,"Yes","No")', None),
                 ("Initialisation", "F(2) = A(1)", None),
                 ("Equivalent form", '="F(t) = "&Alpha&"×A(t−1) + "&(1-Alpha)&"×F(t−1)"', None)]))

# ---- Linear regression (expanding window)
XR = f"INDEX($A${M0}:$A${MLAST},1):INDEX($A${M0}:$A${MLAST},{{A}}-1)"
YR = "INDEX(DemandUsed,1):INDEX(DemandUsed,{A}-1)"
LR_COND = "AND(OK_LR,{A}>=3,{A}<=N_Eff+1)"
lr_cols = [
    ("Slope b (periods 1..t−1)", f'=IF({LR_COND},SLOPE({YR},{XR}),"")', "0.0000"),
    ("Intercept a (periods 1..t−1)", f'=IF({LR_COND},INTERCEPT({YR},{XR}),"")', NUM),
    ("Forecast a + b×t", '=IF(ISNUMBER(C{r}),D{r}+C{r}*{A},"")', NUM),
]
FX = f"INDEX($A${M0}:$A${MLAST},1):INDEX($A${M0}:$A${MLAST},N_Eff)"
FY = "INDEX(DemandUsed,1):INDEX(DemandUsed,N_Eff)"
lr_params = [
    ("Observations used", '=IF(AND(OK_LR,N_Eff>=2),N_Eff,"N/A")', None),
    ("Slope b", f'=IF(AND(OK_LR,N_Eff>=2),SLOPE({FY},{FX}),"N/A")', "0.0000"),
    ("Intercept a", f'=IF(AND(OK_LR,N_Eff>=2),INTERCEPT({FY},{FX}),"N/A")', NUM),
    ("R-squared", f'=IF(AND(OK_LR,N_Eff>=3),IF(DEVSQ({FY})>0,RSQ({FY},{FX}),"N/A (constant demand)"),"N/A")', "0.0000"),
    ("Equation", '=IF(ISNUMBER(K7),"Demand = "&TEXT(K8,"#,##0.00")&IF(K7<0," − "," + ")&TEXT(ABS(K7),"#,##0.0000")&" × Period","N/A")', None),
    ("Next-period forecast (all data)", '=IF(ISNUMBER(K7),K8+K7*(N_Eff+1),"N/A")', NUM),
]
lr_ws, lr_info = model_sheet(
    "LR", S_LR, "Forecast(t) = a + b × t, where a and b are re-estimated each period from periods 1..t−1 only (expanding window – no look-ahead bias)",
    lr_cols, "E", "OK_LR", "Start_LR",
    param_block(lr_params, "FULL-SAMPLE DIAGNOSTICS (periods 1..N)"))
lr_ws.merge_cells("I12:K14")
put(lr_ws, "I12", "Full-sample slope, intercept and R² describe the overall trend only. Historical accuracy uses the "
    "expanding-window one-step-ahead forecasts in the table (each fitted only on earlier periods). The next-period "
    "forecast uses all N periods and equals the table's last forecast.", F(8, False, "595959", italic=True), align=WRAP)
lr_ws.column_dimensions["K"].width = 34
# full-sample fitted trend (diagnostic) in helper col 5 → extra chart series
hx = lr_info["hx"]
for i in range(1, MAXN + 2):
    r = M0 + i - 1
    lr_ws[f"{L(hx + 4)}{r}"] = f"=IF(AND(A{r}<=N_Eff,ISNUMBER($K$7)),$K$8+$K$7*A{r},NA())"
lr_ch = lr_ws._charts[0]
scatter_series(lr_ch, lr_ws, hx, hx + 4, M0, MLAST, "Full-sample trend line (diagnostic only)", "7F7F7F",
               marker="none", width=15875, dash="dash")

# =====================================================================================
# MODEL COMPARISON
# =====================================================================================
cm = sheets[S_CMP]
title(cm, "Model Comparison & Recommendation",
      "All selected models are evaluated on the SAME historical periods (common evaluation window) – fair, look-ahead-free backtesting", "T")
for col, w in {"A": 2, "B": 26, "C": 10, "D": 18, "E": 11, "F": 12, "G": 11, "H": 10, "I": 11, "J": 11,
               "K": 17, "L": 14, "M": 12, "N": 8}.items():
    cm.column_dimensions[col].width = w
banner(cm, "B4:F4", "COMMON EVALUATION WINDOW", 10, NAVY)
win = [
    ("First evaluation period", '=IF(AllOK,EvalStart,"—")', "Eval_First"),
    ("Last evaluation period", '=IF(AllOK,N_Eff,"—")', "Eval_Last"),
    ("Number of evaluated forecasts", '=IF(AllOK,N_Eff-EvalStart+1,"—")', "Eval_Count"),
    ("Valid MAPE observations", f'=IF(AllOK,SUMPRODUCT(({IDX}>=EvalStart)*({IDX}<=N_Eff)*ISNUMBER(DemandUsed)*(DemandUsed<>0)),"—")', "Eval_MAPE_n"),
    ("Excluded from MAPE (zero demand)", '=IF(AllOK,Eval_Count-Eval_MAPE_n,"—")', "Eval_MAPE_excl"),
]
for i, (lab, f_, nm) in enumerate(win):
    r = 5 + i
    cm.merge_cells(f"B{r}:D{r}")
    put(cm, f"B{r}", lab, F(9, True), LGRAY, border=BOX)
    cm.merge_cells(f"E{r}:F{r}")
    put(cm, f"E{r}", f_, F(10, True, NAVY), border=BOX, align=Alignment(horizontal="center"))
    name(nm, S_CMP, f"$E${r}")
cm.merge_cells("H4:N9")
put(cm, "H4", "How the window is set: each model needs a minimum history before its first forecast (MA: n+1, "
    "WMA: k+1, ES: 2, LR: 3). The comparison starts at the LATEST of those periods among the selected models and "
    "ends at period N, so every model is scored on exactly the same actual demand values. Every historical forecast "
    "uses only data available before that period. This is historical backtesting – it does not guarantee future accuracy.",
    F(9, False, "1F3864"), LGRAY, align=WRAP)

banner(cm, "B12:N12", "MODEL COMPARISON TABLE (common evaluation window – lower error is better)", 10, NAVY)
hdrs = ["Model", "Selected", "Status", "MAD", "MSE", "RMSE", "MAPE", "MFE", "CFE", "Bias",
        "Next-period forecast", '="Criterion: "&Criterion', "Rank"]
for j, t in enumerate(hdrs):
    put(cm, f"{L(2 + j)}13", t, F(9, True, "FFFFFF"), NAVY, align=CENTER, border=BOX)
for j, t in enumerate(["Eligible", "Primary score", "Tie-break score", "Model order", "Chart: criterion", "Chart: next"]):
    put(cm, f"{L(16 + j)}13", t, F(8, False, "A6A6A6"), align=CENTER)
cm.row_dimensions[13].height = 30
model_sheet_names = [S_MA, S_WMA, S_ES, S_LR]
oks = ["OK_MA", "OK_WMA", "OK_ES", "OK_LR"]
for i, k in enumerate(ref.KEYS):
    r = 14 + i
    sh = q(model_sheet_names[i])
    put(cm, f"B{r}", ref.MODELS[i], F(10, True), border=BOX)
    put(cm, f"B{r}", ref.MODELS[i], F(10, True), border=BOX).hyperlink = f"#{sh}!A1"
    put(cm, f"C{r}", f"=Sel_{k}", F(9), border=BOX, align=CENTER)
    put(cm, f"D{r}", f'=IF(Sel_{k}<>"Yes","Not selected",IF(NOT(AllOK),"Waiting for valid inputs",IF({sh}!$G$7>0,"Evaluated","No forecasts")))',
        F(9), border=BOX, align=CENTER)
    show = f'AND(Sel_{k}="Yes",AllOK)'
    for c, src, fmt in (("E", "G10", NUM), ("F", "G11", NUM), ("G", "G12", NUM), ("H", "G13", PCT),
                        ("I", "G9", NUM), ("J", "G8", NUM)):
        put(cm, f"{c}{r}", f'=IF({show},{sh}!${src[0]}${src[1:]},"—")', F(9), fmt=fmt, border=BOX, align=CENTER)
    put(cm, f"K{r}", f'=IF({show},{sh}!$G$15,"—")', F(9), border=BOX, align=CENTER)
    put(cm, f"L{r}", f'=IF(AND(Sel_{k}="Yes",{oks[i]}),{sh}!$C$6,"—")', F(9, True), fmt=NUM, border=BOX, align=CENTER)
    put(cm, f"M{r}", f'=IF(AND(ISNUMBER(E{r}),CritValid),CHOOSE(MATCH(Criterion,Crit_List,0),E{r},F{r},G{r},H{r},ABS(I{r})),"—")',
        F(9, True), border=BOX, align=CENTER)
    put(cm, f"N{r}", f'=IF(P{r}=1,1+SUMPRODUCT($P$14:$P$17*($Q$14:$Q$17<Q{r}))+SUMPRODUCT($P$14:$P$17*($Q$14:$Q$17=Q{r})*($R$14:$R$17<R{r}))'
        f'+SUMPRODUCT($P$14:$P$17*($Q$14:$Q$17=Q{r})*($R$14:$R$17=R{r})*($S$14:$S$17<S{r})),"—")',
        F(10, True), border=BOX, align=CENTER)
    put(cm, f"P{r}", f'=IF(AND(AllOK,Sel_{k}="Yes",ISNUMBER(M{r})),1,0)', F(8, False, "A6A6A6"), align=CENTER)
    put(cm, f"Q{r}", f"=IF(P{r}=1,ROUND(M{r},6),0)", F(8, False, "A6A6A6"))
    put(cm, f"R{r}", f'=IF(P{r}=1,ROUND(IF(Criterion="MAD",G{r},E{r}),6),0)', F(8, False, "A6A6A6"))
    put(cm, f"S{r}", i + 1, F(8, False, "A6A6A6"), align=CENTER)
    put(cm, f"T{r}", f"=IF(P{r}=1,M{r},NA())", F(8, False, "A6A6A6"))
    put(cm, f"U{r}", f"=IF(ISNUMBER(L{r}),L{r},NA())", F(8, False, "A6A6A6"))
# formats for criterion column depend on criterion → conditional number format via two rules not supported widely; use general
for r in range(14, 18):
    cm[f"M{r}"].number_format = "#,##0.0000"
cm.conditional_formatting.add("B14:N17", FormulaRule(formula=["$N14=1"], fill=fill(LGREEN), font=F(10, True, GREEN)))
cm.conditional_formatting.add("B14:N17", FormulaRule(formula=['$C14<>"Yes"'], font=F(9, False, "A6A6A6")))
cm.merge_cells("B18:N18")
put(cm, "B18", "Rank 1 = best. Only selected models with valid inputs are ranked. Ties (equal to 6 decimals) are broken "
    "by a secondary measure (RMSE when the criterion is MAD, otherwise MAD), then by model simplicity "
    "(MA → WMA → ES → LR). MAPE and MSE are in different units from MAD, so they are never plotted together.",
    F(8, False, "595959", italic=True), align=WRAP)
cm.row_dimensions[18].height = 26

# recommendation
banner(cm, "B20:N20", "AUTOMATIC RECOMMENDATION", 11, GREEN, 20)
rec = [
    ("Rec_Row", "Winning row (engine)", "=IFERROR(MATCH(1,$N$14:$N$17,0),0)", None),
    ("Rec_Model", "Recommended model", '=IF(Rec_Row>0,INDEX($B$14:$B$17,Rec_Row),"No recommendation")', None),
    ("Rec_Value", "Winning accuracy value", '=IF(Rec_Row>0,INDEX($M$14:$M$17,Rec_Row),"—")', "#,##0.0000"),
    ("Rec_ValueText", "Winning value (formatted)",
     '=IF(Rec_Row>0,Criterion&" = "&IF(Criterion="MAPE",TEXT(Rec_Value,"0.00%"),TEXT(Rec_Value,"#,##0.00")),"—")', None),
    ("Rec_Next", "Recommended next-period forecast", '=IF(Rec_Row>0,INDEX($L$14:$L$17,Rec_Row),"—")', NUM),
    ("Tie_Count", "Models sharing the best value", "=IF(Rec_Row>0,SUMPRODUCT($P$14:$P$17*($Q$14:$Q$17=INDEX($Q$14:$Q$17,Rec_Row))),0)", None),
]
for i, (nm, lab, f_, fmt) in enumerate(rec):
    r = 21 + i
    cm.merge_cells(f"B{r}:D{r}")
    put(cm, f"B{r}", lab, F(9, True), LGRAY, border=BOX)
    cm.merge_cells(f"E{r}:G{r}")
    put(cm, f"E{r}", f_, F(11 if nm in ("Rec_Model", "Rec_Next") else 9, True, NAVY), fmt=fmt, border=BOX,
        align=Alignment(horizontal="left", indent=1))
    name(nm, S_CMP, f"$E${r}")
tied_names = "&".join(f'IF(AND($P${r}=1,$Q${r}=INDEX($Q$14:$Q$17,Rec_Row)),"  • "&$B${r},"")' for r in range(14, 18))
cm.merge_cells("I21:N23")
put(cm, "I21", '=IF(NOT(AllOK),"No recommendation yet – "&INDEX(Dashboard!$H$8:$H$21,MATCH("ERROR",Dashboard!$G$8:$G$21,0)),'
    'IF(Rec_Row=0,IF(Criterion="MAPE","No recommendation – MAPE cannot be calculated because every actual demand '
    'value in the evaluation window is zero. Choose another criterion.","No recommendation – no selected model could be evaluated."),'
    'Rec_Model&" is recommended because it produced the lowest "&Criterion&" ("&IF(Criterion="MAPE",TEXT(Rec_Value,"0.00%"),'
    'TEXT(Rec_Value,"#,##0.00"))&") across the common historical evaluation periods "&EvalStart&" to "&N_Eff&" ("&Eval_Count&'
    '" forecasts). Its forecast for "&LOWER(PeriodWord)&" "&(N_Eff+1)&" is "&TEXT(Rec_Next,"#,##0.00")&" units."))',
    F(10, True, GREEN), LGREEN, align=Alignment(wrap_text=True, vertical="center", indent=1))
name("Rec_Text", S_CMP, "$I$21")
cm.conditional_formatting.add("I21", FormulaRule(formula=["Rec_Row=0"], fill=fill(LRED), font=F(10, True, RED)))
cm.merge_cells("I24:N25")
put(cm, "I24", f'=IF(Tie_Count>1,"Tie: "&Tie_Count&" models share the best "&Criterion&" value:"&{tied_names}&'
    f'". Tie broken by "&IF(Criterion="MAD","RMSE","MAD")&", then by model simplicity (MA → WMA → ES → LR).",'
    f'IF(Rec_Row>0,"No tie – the recommended model is the unique best performer.",""))',
    F(9, False, "7F6000"), align=WRAP)
name("Tie_Text", S_CMP, "$I$24")
cm.merge_cells("I26:N26")
put(cm, "I26", "Historical forecasting accuracy does not guarantee future performance. Re-run the analysis as new "
    "demand data become available.", F(8, False, "595959", italic=True), align=WRAP)

# comparison helper data for chart of all forecasts
CX = 23  # column W
labels = ["X", "Actual"] + ["MA", "WMA", "ES", "LR"]
for j, t in enumerate(labels):
    put(cm, f"{L(CX + j)}{M0 - 1}", "Chart " + t, F(8, False, "A6A6A6"))
for i in range(1, MAXN + 2):
    r = M0 + i - 1
    cm[f"{L(CX)}{r}"] = f"=IF({i}<=N_Eff+1,{i},NA())"
    cm[f"{L(CX + 1)}{r}"] = f'=IF({i}<=N_Eff,IF(ISNUMBER(INDEX(DemandUsed,{i})),INDEX(DemandUsed,{i}),NA()),NA())'
    for j, (k, shn, inf) in enumerate(zip(ref.KEYS, model_sheet_names, [ma_info, wma_info, es_info, lr_info])):
        cm[f"{L(CX + 2 + j)}{r}"] = (f'=IF(AND(Sel_{k}="Yes",ISNUMBER({q(shn)}!{inf["fc"]}{r})),'
                                     f'{q(shn)}!{inf["fc"]}{r},NA())')
for j in range(len(labels)):
    cm.column_dimensions[L(CX + j)].hidden = True
for c in "PQRSTU":
    cm.column_dimensions[c].hidden = True

b1 = BarChart()
b1.type = "col"
chart_common(b1, "Selected criterion by model (lower is better)", "Model", "Criterion value (see Dashboard)", 15, 8)
b1.add_data(Reference(cm, min_col=20, min_row=14, max_row=17), titles_from_data=False)
b1.set_categories(Reference(cm, min_col=2, min_row=14, max_row=17))
b1.series[0].graphicalProperties.solidFill = NAVY2
b1.legend = None
b1.y_axis.majorGridlines = None
cm.add_chart(b1, "B28")
b2 = BarChart()
b2.type = "col"
chart_common(b2, "Next-period forecast by selected model", "Model", "Forecast demand (units)", 15, 8)
b2.add_data(Reference(cm, min_col=21, min_row=14, max_row=17), titles_from_data=False)
b2.set_categories(Reference(cm, min_col=2, min_row=14, max_row=17))
b2.series[0].graphicalProperties.solidFill = GREEN
b2.legend = None
cm.add_chart(b2, "H28")
s3 = ScatterChart()
chart_common(s3, "Actual demand vs. one-step-ahead forecasts of the selected models", "Period", "Demand (units)", 30, 10)
s3.style = 13
scatter_series(s3, cm, CX, CX + 1, M0, MLAST, "Actual demand", NAVY, marker="circle", width=22225)
s3.series[0].marker.size = 5
for j, (nm_, colr) in enumerate(zip(ref.MODELS, [ORANGE, "70AD47", "7030A0", "C00000"])):
    scatter_series(s3, cm, CX, CX + 2 + j, M0, MLAST, nm_, colr, marker="none", width=19050)
cm.add_chart(s3, "B45")
cm.freeze_panes = "A4"

# =====================================================================================
# INSTRUCTIONS & TESTING
# =====================================================================================
t = sheets[S_TEST]
for col, w in {"A": 2, "B": 30, "C": 30, "D": 30, "E": 24, "F": 18, "G": 18, "H": 14, "I": 40, "J": 18}.items():
    t.column_dimensions[col].width = w
title(t, "Instructions, Model Definitions, Sample Datasets & Testing", "Everything a user or grader needs to operate and verify SmartForecast", "I")
row = 4


def section(text):
    global row
    row += 1
    banner(t, f"B{row}:I{row}", text, 11, NAVY, 20)
    row += 1


def para(text, h_=None, bold=False, color="000000"):
    global row
    t.merge_cells(f"B{row}:I{row}")
    put(t, f"B{row}", text, F(9, bold, color), align=WRAP)
    t.row_dimensions[row].height = h_ or max(15, 13 * (1 + len(text) // 150))
    row += 1


def table(headers, rows_, widths=None, fmts=None, height=None):
    global row
    for j, hd in enumerate(headers):
        put(t, f"{L(2 + j)}{row}", hd, F(9, True, "FFFFFF"), NAVY2, align=CENTER, border=BOX)
    row += 1
    for rr in rows_:
        for j, v in enumerate(rr):
            c = put(t, f"{L(2 + j)}{row}", v, F(9), border=BOX, align=WRAP)
            if fmts and fmts[j]:
                c.number_format = fmts[j]
        longest = max(len(str(v)) / max(1, ((t.column_dimensions[L(2 + j)].width or 12) - 2)) for j, v in enumerate(rr))
        t.row_dimensions[row].height = height or max(15, 12.5 * (1 + int(longest)))
        row += 1


section("1. STEP-BY-STEP OPERATING INSTRUCTIONS")
steps = [
    "1. Dashboard → STEP 1: choose Yes/No for each forecasting model you want to run (at least one).",
    "2. Dashboard → STEP 2: type how many historical observations (rows) you have (N, up to 500) and pick the period frequency.",
    "3. Historical Data sheet: paste your demand values (numbers only, oldest first) into the blue column C starting at row 6. "
    "Period numbers are created automatically. Keep Data source = 'My data (Historical Data sheet)'. To try the built-in test "
    "datasets instead, pick one in the Data source list (they have 24 periods, so N must be 24 or less).",
    "4. Dashboard → STEP 3: optionally change the moving-average window, weighted-moving-average periods/weights (must total 100%), "
    "alpha, and the recommendation criterion. Defaults: n = 3, weights 50%/30%/20% (most recent → oldest), α = 0.30, criterion MAD.",
    "5. STEP 4: there is no Run button – results recalculate automatically (press F9 if Excel is in Manual calculation mode).",
    "6. Check DATA VALIDATION STATUS (top right of the Dashboard). If any check shows ERROR, fix the input described.",
    "7. Read the RECOMMENDATION and accuracy summary, then open each model sheet and the Model Comparison sheet for details and charts.",
    "8. To start another analysis: paste a new dataset (clear old values first – values below row N are flagged), change N, "
    "parameters or model selection. Nothing has to be rebuilt.",
]
for s_ in steps:
    para(s_)

section("2. FORECASTING MODELS AND FORMULAS (A = actual demand, F = forecast, t = period)")
table(["Model", "Formula", "Details", "First forecast"], [
    ["Simple moving average", "F(t) = [A(t−1)+…+A(t−n)] ÷ n", "Window n adjustable (default 3). Uses only previous periods.", "Period n+1"],
    ["Weighted moving average", "F(t) = Σ w(j)·A(t−j), j = 1…k", "w(1) = most recent period, w(k) = oldest. Defaults 0.50, 0.30, 0.20. Weights ≥ 0 and total 100%.", "Period k+1"],
    ["Exponential smoothing", "F(t) = F(t−1) + α[A(t−1) − F(t−1)] = αA(t−1) + (1−α)F(t−1)", "Initialisation: F(2) = A(1). α between 0 and 1 (default 0.30).", "Period 2"],
    ["Linear regression (trend)", "F(t) = a + b·t", "Expanding window: a and b for period t are estimated from periods 1..t−1 only "
     "(no look-ahead bias). Next-period forecast uses all N periods. Full-sample slope, intercept and R² are shown as diagnostics only.", "Period 3"],
])

section("3. ACCURACY MEASURES (computed only where both an actual and a forecast exist)")
table(["Measure", "Formula", "Interpretation", ""], [
    ["Forecast error", "e = A − F", "Positive = under-forecast (demand higher than forecast); negative = over-forecast.", ""],
    ["CFE", "Σ e", "Cumulative bias. Near 0 = errors cancel out.", ""],
    ["MFE", "Σ e ÷ n", "Positive MFE = under-forecasting on average; negative MFE = over-forecasting.", ""],
    ["MAD", "Σ |e| ÷ n", "Average size of an error in units (default recommendation criterion).", ""],
    ["MSE", "Σ e² ÷ n", "Penalises large errors heavily (units²).", ""],
    ["RMSE", "√MSE", "Typical error size in units, sensitive to large misses.", ""],
    ["MAPE", "Σ |e|/A ÷ (valid n)", "Average percentage error. Periods with zero actual demand are excluded from MAPE only; "
     "the number excluded is displayed. If no valid periods remain, MAPE shows N/A.", ""],
])
para("Fair comparison: all selected models are scored on the same periods – from the latest first-forecast period among "
     "the selected models to period N. Next-period forecasts are never included in accuracy measures. Results are a "
     "historical backtest, not a guarantee of future accuracy. Ranking ties (equal to 6 decimals) are broken by RMSE "
     "(or MAD when another criterion is chosen), then by model simplicity (MA, WMA, ES, LR).", 40)

section("4. SAMPLE TESTING DATASETS (all SIMULATED – select them via Dashboard → Data source)")
para("Simulated with a fixed random seed (3506): default = monthly automotive brake-pad set demand with mild upward trend "
     "and seasonality; A = stable around 500; B = increasing ≈ +11 units/period; C = irregular large swings around 450; "
     "D = decreasing ≈ −14 units/period; Edge case = slow-moving specialty part with zero-demand months.", 28)
lib_hdr = row
put(t, f"B{row}", "Period", F(9, True, "FFFFFF"), NAVY2, align=CENTER, border=BOX)
lib_names = list(ref.DATASETS.keys())
for j, nm in enumerate(lib_names):
    put(t, f"{L(3 + j)}{row}", nm, F(9, True, "FFFFFF"), NAVY2, align=CENTER, border=BOX)
t.row_dimensions[row].height = 28
row += 1
for i in range(LIBN):
    put(t, f"B{row}", i + 1, F(9), border=BOX, align=Alignment(horizontal="center"))
    for j, nm in enumerate(lib_names):
        put(t, f"{L(3 + j)}{row}", ref.DATASETS[nm][i], F(9), border=BOX, align=Alignment(horizontal="center"))
    row += 1
name("Lib_Names", S_TEST, f"$C${lib_hdr}:${L(2 + len(lib_names))}${lib_hdr}")
name("Lib_Data", S_TEST, f"$C${lib_hdr + 1}:${L(2 + len(lib_names))}${lib_hdr + LIBN}")

# expected results per dataset (Python reference, default parameters, all models)
section("5. EXPECTED RESULTS – independent Python calculation (default parameters, all four models, N = 24)")
para("Computed outside Excel by an independent Python implementation (tools/reference_model.py) at full precision. "
     "Common evaluation window = periods 4–24 (21 forecasts). Compare with the Model Comparison sheet after selecting each dataset.", 26)
results = None
if os.path.exists(RESULTS):
    with open(RESULTS) as fh_:
        results = json.load(fh_)
exp_rows = []
for nm in lib_names:
    rr = ref.analyse(ref.DATASETS[nm])
    for k in ref.KEYS:
        m = rr["models"][k]["metrics"]
        exp_rows.append([nm, ref.MODELS[ref.KEYS.index(k)], m["MAD"], m["MSE"], m["RMSE"],
                         m["MAPE"] if m["MAPE"] is not None else "N/A", m["MFE"],
                         rr["models"][k]["next"], "◄ Recommended" if rr["winner"] == k else ""])
hdr_exp = ["Dataset", "Model", "MAD", "MSE", "RMSE", "MAPE", "MFE", "Next forecast", "Recommendation (MAD)"]
for j, hd in enumerate(hdr_exp):
    put(t, f"{L(2 + j)}{row}", hd, F(9, True, "FFFFFF"), NAVY2, align=CENTER, border=BOX)
row += 1
for er in exp_rows:
    for j, v in enumerate(er):
        c = put(t, f"{L(2 + j)}{row}", v, F(9, er[-1] != ""), border=BOX)
        if j in (2, 3, 4, 6, 7):
            c.number_format = "#,##0.0000"
        if j == 5 and not isinstance(v, str):
            c.number_format = "0.0000%"
    row += 1
t.column_dimensions["B"].width = 30

section("6. TEST LOG")
para("Test categories: [MATH] independent Python verification; [RECALC] workbook recalculated by a spreadsheet engine "
     "(LibreOffice Calc, headless) after changing inputs, outputs compared with Python at tolerance 1e-6; [STRUCT] inspection of "
     "the saved .xlsx file (sheets, names, charts, formulas); [EXCEL] interactive testing in Microsoft Excel. "
     "No test was performed in Microsoft Excel itself – those items are marked NOT TESTED and should be checked by the student.", 40,
     color="7F6000", bold=True)
log = (results or {}).get("tests", [])
if not log:
    log = [{"id": "—", "cat": "—", "desc": "Test results not yet generated", "expected": "", "actual": "", "status": "NOT TESTED", "notes": ""}]
for col_, hd in zip("BCDEHI", ["Test ID / category", "Description", "Expected result", "Actual observed result", "Status", "Notes"]):
    put(t, f"{col_}{row}", hd, F(9, True, "FFFFFF"), NAVY2, align=CENTER, border=BOX)
for col_ in "FG":
    put(t, f"{col_}{row}", None, fill_=NAVY2, border=BOX)
t.merge_cells(f"E{row}:G{row}")
row += 1
log_start = row
for tst in log:
    vals = [tst["id"] + "  " + tst["cat"], tst["desc"], tst["expected"], tst["actual"], tst["status"], tst["notes"]]
    for col_, v in zip("BCDEHI", vals):
        put(t, f"{col_}{row}", v, F(9, col_ == "H"), border=BOX, align=WRAP)
    for col_ in "FG":
        t[f"{col_}{row}"].border = BOX
    t.merge_cells(f"E{row}:G{row}")
    longest = max(len(tst["desc"]) / 28, len(tst["expected"]) / 28, len(tst["actual"]) / 70, len(tst["notes"]) / 38)
    t.row_dimensions[row].height = max(15, 12.5 * (1 + int(longest)))
    row += 1
t.conditional_formatting.add(f"H{log_start}:H{row}", CellIsRule(operator="equal", formula=['"PASS"'], fill=fill(LGREEN), font=F(9, True, GREEN)))
t.conditional_formatting.add(f"H{log_start}:H{row}", CellIsRule(operator="equal", formula=['"FAIL"'], fill=fill(LRED), font=F(9, True, RED)))
t.conditional_formatting.add(f"H{log_start}:H{row}", CellIsRule(operator="equal", formula=['"NOT TESTED"'], fill=fill(YELLOW), font=F(9, True, "7F6000")))

section("7. COMPATIBILITY")
for s_ in [
    "• File type: standard .xlsx (no macros, no ActiveX, no add-ins, no internet, no external data connections, no API keys).",
    "• Functions used: IF, AND, OR, NOT, INDEX, MATCH, SUM, SUMIFS, COUNTIFS, COUNTIF, SUMPRODUCT, AVERAGE, SLOPE, INTERCEPT, RSQ, "
    "DEVSQ, MEDIAN, STDEV, ABS, SQRT, ROUND, TEXT, CHOOSE, ISNUMBER, ISTEXT, NA, IFERROR – all available in Excel 2010 or later "
    "(Windows and Mac, including Microsoft 365) and in LibreOffice Calc. No dynamic-array functions are required.",
    "• Workbook recalculates automatically on open and on every input change (calculation mode Automatic).",
    "• Charts are standard XY-scatter and column charts; #N/A values in hidden helper columns are intentional chart gaps.",
]:
    para(s_)

section("8. DESIGN DECISIONS, KNOWN LIMITATIONS AND DIFFERENCES FROM THE SUGGESTED POP-UP WORKFLOW")
for s_ in [
    "• Formula-based instead of VBA: a genuine macro-enabled (.xlsm) VBA project could not be created and tested in the "
    "development environment, so – as the assignment brief permits – this is a fully functional formula-based workbook. "
    "Pop-up prompts are replaced by the Dashboard's Step 1–5 input panel; the four model worksheets are pre-created and the "
    "model selection controls which models are compared and recommended (unselected sheets show a 'not selected' banner).",
    "• Optional add-on: SmartForecast_Wizard.bas (supplied with this workbook in the project’s vba folder) is a VBA module that reproduces the "
    "professor's pop-up workflow (ask models → ask number of rows → select/copy data → run → show/hide model sheets). "
    "It must be imported via Alt+F11 → File → Import File and saved as .xlsm. It was NOT tested in Microsoft Excel.",
    "• Up to 500 observations. Each built-in sample dataset has 24 periods.",
    "• Weighted moving average supports 2–6 periods. Moving average window must be smaller than N.",
    "• Linear regression models a straight-line trend only (no seasonality). Exponential smoothing is simple (level-only).",
    "• Minimum N = max(4, common evaluation start period) so that every selected model has at least one evaluated forecast.",
    "• Ties are resolved by a documented secondary criterion; values equal to 6 decimal places are treated as ties.",
    "• Excel's input validation cannot stop pasted values; pasted data are therefore re-validated by formulas (Dashboard checks and "
    "the Row check column) and invalid data block the recommendation instead of producing misleading results.",
    "• Not verified in Microsoft Excel: visual appearance of charts and conditional formatting, hyperlinks, data-validation pop-ups. "
    "Please open the file in Excel, confirm the Dashboard shows '✔ All inputs are valid' and spot-check against Section 5.",
]:
    para(s_)

section("9. QUALITY ASSURANCE CHECKLIST")
qa = (results or {}).get("qa", [])
if qa:
    table(["Item", "Result", "How verified", ""], [[x["item"], x["result"], x["how"], ""] for x in qa])
else:
    para("QA results will be filled in after automated testing.")

section("10. ACKNOWLEDGMENT OF AI USE")
para("This application was designed, built and tested with the assistance of an AI model (Claude, by Anthropic), as "
     "explicitly permitted by the course instructor. The AI generated the workbook structure, formulas, simulated sample data, "
     "the independent Python verification and the test log. All sample data are simulated. The student is responsible for "
     "reviewing the workbook in Microsoft Excel before submission.", 40)

# ---------------------------------------------------------------- finish
for ws in wb.worksheets:
    ws.sheet_view.zoomScale = 90
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
sheets[S_DASH].print_area = "A1:L43"
sheets[S_CMP].print_area = "A1:N66"
wb.active = 0
wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print("saved", OUT)
