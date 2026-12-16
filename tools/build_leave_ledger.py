import sys, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, Reference

OUT = sys.argv[1] if len(sys.argv) > 1 else "/home/user/test/有給・リフレッシュ休暇 使用台帳.xlsx"
TEST = "--test" in sys.argv
FONT = "Meiryo UI"
NAVY, NAVY2, GRAY_H, CALC_BG, LINE, INPUT_BG = "1F3864", "2F5496", "595959", "EDEDED", "BFBFBF", "FFFFFF"
RED = ("FFC7CE", "9C0006"); YEL = ("FFEB9C", "7F6000"); GRN = ("C6EFCE", "006100"); GRY = ("D9D9D9", "404040")
def f(size=10, bold=False, color="000000", u=None): return Font(name=FONT, size=size, bold=bold, color=color, underline=u)
def fill(c): return PatternFill("solid", start_color=c, end_color=c)
thin = Side(style="thin", color=LINE); BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
TOP = Alignment(vertical="top", wrap_text=True)
q = lambda s: f"'{s}'"
S_G, S_S, S_U, S_A, S_C = "使い方", "サマリー", "取得記録", "付与管理", "設定"

wb = Workbook()
wg = wb.active; wg.title = S_G
ws_s = wb.create_sheet(S_S); wu = wb.create_sheet(S_U); wa = wb.create_sheet(S_A); wc = wb.create_sheet(S_C)
for w, c in ((wg, "808080"), (ws_s, NAVY), (wu, NAVY2), (wa, NAVY2), (wc, "A6A6A6")):
    w.sheet_view.showGridLines = False; w.sheet_properties.tabColor = c

def cf(ws, rng, first, rules):
    for cond, (fc, tc) in rules:
        if isinstance(cond, list):
            frm = "OR(" + ",".join(f'{first}="{v}"' for v in cond) + ")"
        else:
            frm = cond.replace("{c}", first)
        ws.conditional_formatting.add(rng, FormulaRule(formula=[frm], fill=fill(fc), font=Font(name=FONT, bold=True, color=tc)))

def header(ws, row, specs):
    for i, (key, head, w, kind, *_r) in enumerate(specs, start=1):
        c = ws.cell(row, i, head); c.alignment = CENTER; c.border = BOX
        if kind == "calc": c.fill = fill(GRAY_H); c.font = f(9, True, "FFFFFF")
        elif kind == "dv": c.fill = fill("DDEBF7"); c.font = f(9, True, NAVY)
        else: c.fill = fill("B4C6E7"); c.font = f(9, True, NAVY)
        ws.column_dimensions[CL(i)].width = w
    ws.row_dimensions[row].height = 36

def legend(ws, row):
    ws.cell(row, 1, "凡例：").font = f(9, True)
    for col, txt, c in ((2, "白＝手入力", "FFFFFF"), (3, "水色見出し＝選択", "DDEBF7"), (4, "灰色＝自動計算", CALC_BG)):
        x = ws.cell(row, col, txt); x.fill = fill(c); x.border = BOX; x.font = f(8); x.alignment = CENTER

# ================================================================ 設定
w = wc
w.column_dimensions["A"].width = 2
w["B1"] = "設定"; w["B1"].font = f(15, True, NAVY)
w["B2"] = "黄色セルを自分の状況に合わせて入力してください。"; w["B2"].font = f(9, color=GRAY_H)
basic = [("氏名", "", None), ("所定労働時間（時間/日）", 8, "0.0"),
         ("基準日", "=TODAY()", "yyyy/mm/dd"), ("年5日取得義務の対象（付与日数がこの日数以上）", 10, "0")]
notes = ["任意", "時間単位取得の日数換算に使用（例：7.5）", "通常はTODAY()のまま。過去・将来時点の残日数を見たいときに日付を入力",
         "労働基準法：年10日以上付与される有給は付与日から1年以内に5日取得が必要"]
for i, (lab, v, nf) in enumerate(basic):
    r = 4 + i
    a = w.cell(r, 2, lab); a.font = f(10, True, NAVY); a.fill = fill("D9E1F2"); a.border = BOX
    b = w.cell(r, 3, v); b.fill = fill("FFF2CC"); b.border = BOX; b.font = f(10, True); b.alignment = Alignment(horizontal="center")
    if nf: b.number_format = nf
    w.cell(r, 4, notes[i]).font = f(8, color=GRAY_H)
w.column_dimensions["B"].width = 34; w.column_dimensions["C"].width = 16; w.column_dimensions["D"].width = 16
wb.defined_names["所定時間"] = DefinedName("所定時間", attr_text=f"{q(S_C)}!$C$5")
wb.defined_names["基準日"] = DefinedName("基準日", attr_text=f"{q(S_C)}!$C$6")
wb.defined_names["義務基準日数"] = DefinedName("義務基準日数", attr_text=f"{q(S_C)}!$C$7")

# leave types
w["B10"] = "■ 休暇種別ごとのルール"; w["B10"].font = f(11, True, NAVY)
th = ["休暇種別", "有効期間（月）", "時間単位取得", "時間単位の年間上限（日）", "備考"]
for j, h in enumerate(th):
    c = w.cell(11, 2 + j, h); c.font = f(9, True, "FFFFFF"); c.fill = fill(NAVY); c.alignment = CENTER; c.border = BOX
w.column_dimensions["E"].width = 14; w.column_dimensions["F"].width = 52
types = [("有給休暇", 24, "可", 5, "法定：付与から2年で時効。時間単位は年5日まで（会社の労使協定による）"),
         ("リフレッシュ休暇", None, "不可", None, "【要入力】会社規程の有効期間（月）を入力。空欄＝期限なし扱い（付与管理で個別に期限入力も可）"),
         ("", None, None, None, "その他の休暇を管理したい場合は追加（例：夏季休暇）"),
         ("", None, None, None, "")]
for i, row in enumerate(types):
    r = 12 + i
    for j, v in enumerate(row):
        c = w.cell(r, 2 + j, v); c.border = BOX; c.font = f(9 if j == 4 else 10)
        c.fill = fill("FFF2CC" if j < 4 else "FFFFFF")
        c.alignment = TOP if j == 4 else Alignment(horizontal="center", vertical="top")
    w.row_dimensions[r].height = 30
wb.defined_names["lst_type"] = DefinedName("lst_type", attr_text=f"OFFSET({q(S_C)}!$B$12,0,0,MAX(1,COUNTA({q(S_C)}!$B$12:$B$15)),1)")
TYPE_RNG = f"{q(S_C)}!$B$12:$B$15"
dvyn = DataValidation(type="list", formula1='"可,不可"', allow_blank=True); w.add_data_validation(dvyn); dvyn.add("D12:D15")

# fixed lists
w["H10"] = "■ 選択肢（固定）"; w["H10"].font = f(11, True, NAVY)
lists = {"取得単位": ["全日", "午前半休", "午後半休", "時間単位"],
         "ステータス": ["予定", "申請中", "承認済", "取得済", "取消"]}
col = 8
for k, vals in lists.items():
    c = w.cell(11, col, k); c.font = f(9, True, "FFFFFF"); c.fill = fill(GRAY_H); c.alignment = CENTER; c.border = BOX
    for i, v in enumerate(vals):
        x = w.cell(12 + i, col, v); x.border = BOX; x.font = f(10)
    w.column_dimensions[CL(col)].width = 12
    wb.defined_names["lst_" + k] = DefinedName("lst_" + k, attr_text=f"{q(S_C)}!${CL(col)}$12:${CL(col)}${11 + len(vals)}")
    col += 1
w.cell(18, 8, "予定・申請中・承認済＝予定分（残日数から差し引いて予約）／取得済＝消化済／取消＝集計対象外").font = f(8, color=GRAY_H)

# holidays
w["B19"] = "■ 祝日・会社休日（全日取得の日数計算で除外。土日は自動除外）"; w["B19"].font = f(11, True, NAVY)
c = w.cell(20, 2, "日付"); c.font = f(9, True, "FFFFFF"); c.fill = fill(NAVY); c.border = BOX; c.alignment = CENTER
c = w.cell(20, 3, "名称"); c.font = f(9, True, "FFFFFF"); c.fill = fill(NAVY); c.border = BOX; c.alignment = CENTER
HOL = [("2026-01-01", "元日"), ("2026-01-12", "成人の日"), ("2026-02-11", "建国記念の日"), ("2026-02-23", "天皇誕生日"),
       ("2026-03-20", "春分の日"), ("2026-04-29", "昭和の日"), ("2026-05-04", "みどりの日"), ("2026-05-05", "こどもの日"),
       ("2026-05-06", "振替休日"), ("2026-07-20", "海の日"), ("2026-08-11", "山の日"), ("2026-09-21", "敬老の日"),
       ("2026-09-22", "国民の休日"), ("2026-09-23", "秋分の日"), ("2026-10-12", "スポーツの日"), ("2026-11-03", "文化の日"),
       ("2026-11-23", "勤労感謝の日"), ("2027-01-01", "元日"), ("2027-01-11", "成人の日"), ("2027-02-11", "建国記念の日"),
       ("2027-02-23", "天皇誕生日"), ("2027-03-22", "振替休日（春分の日）"), ("2027-04-29", "昭和の日"), ("2027-05-03", "憲法記念日"),
       ("2027-05-04", "みどりの日"), ("2027-05-05", "こどもの日"), ("2027-07-19", "海の日"), ("2027-08-11", "山の日"),
       ("2027-09-20", "敬老の日"), ("2027-09-23", "秋分の日"), ("2027-10-11", "スポーツの日"), ("2027-11-03", "文化の日"),
       ("2027-11-23", "勤労感謝の日")]
HOL_N = 120
for i in range(HOL_N):
    r = 21 + i
    a = w.cell(r, 2); b = w.cell(r, 3)
    if i < len(HOL):
        a.value = dt.date.fromisoformat(HOL[i][0]); b.value = HOL[i][1]
    a.number_format = "yyyy/mm/dd(aaa)"; a.border = BOX; b.border = BOX; a.font = f(9); b.font = f(9)
w.cell(20, 4, "2026・2027年の国民の祝日を登録済み（2027年は内閣府の正式公表後に要確認）。年末年始・会社休日は空欄行に追加。").font = f(8, color=GRAY_H)
wb.defined_names["休日"] = DefinedName("休日", attr_text=f"{q(S_C)}!$B$21:$B${20 + HOL_N}")
w.freeze_panes = "A4"

# ================================================================ 付与管理
A0, AN = 6, 55          # grant rows
U0, UN = 6, 305         # usage rows
ASPEC = [
 ("id", "付与ID", 11, "in"), ("type", "休暇種別", 14, "dv"), ("gdate", "付与日", 11, "in"), ("days", "付与日数", 8, "in"),
 ("expm", "有効期限（手動）", 11, "in"), ("exp", "有効期限（自動）", 11, "calc"), ("init", "台帳開始前の使用済日数", 10, "in"),
 ("used", "使用済（取得済）", 9, "calc"), ("plan", "予定・申請中", 9, "calc"), ("rem", "残日数", 9, "calc"),
 ("remp", "残日数（予定込み）", 9, "calc"), ("st", "状態", 9, "calc"), ("lost", "失効日数", 8, "calc"),
 ("hour", "時間単位使用（日換算）", 9, "calc"), ("ob5", "年5日義務 取得日数", 9, "calc"), ("ob5j", "年5日義務 判定", 14, "calc"),
 ("memo", "備考", 24, "in"),
]
AC = {s[0]: CL(i + 1) for i, s in enumerate(ASPEC)}
UC = {}  # filled below
USPEC = [
 ("no", "No", 5, "calc"), ("type", "休暇種別", 14, "dv"), ("s", "開始日", 15, "in"), ("e", "終了日（連続取得時）", 15, "in"),
 ("unit", "取得単位", 9, "dv"), ("h", "時間数（時間単位のみ）", 8, "in"), ("auto", "日数（自動）", 8, "calc"),
 ("man", "日数（手動補正）", 8, "in"), ("d", "使用日数（確定）", 8, "calc"), ("st", "ステータス", 9, "dv"),
 ("gm", "充当先付与ID（手動）", 11, "in"), ("ga", "充当先付与ID（自動）", 13, "calc"), ("g", "充当先（確定）", 11, "calc"),
 ("why", "事由・メモ", 26, "in"), ("chk", "チェック", 26, "calc"),
]
UC = {s[0]: CL(i + 1) for i, s in enumerate(USPEC)}
UR = lambda k, r1=UN: f"{q(S_U)}!${UC[k]}${U0}:${UC[k]}${r1}"
AR = lambda k: f"{q(S_A)}!${AC[k]}${A0}:${AC[k]}${AN}"
ACT = ["予定", "申請中", "承認済"]

w = wa
w["A1"] = "付与管理（休暇の付与ごとに1行）"; w["A1"].font = f(15, True, NAVY)
w["A2"] = ("付与（毎年の有給付与、リフレッシュ休暇の付与）ごとに1行登録します。繰越分は前年の付与行がそのまま有効期限まで残るため、別途の繰越入力は不要です。"
           "台帳を途中から使い始める場合は、過去の付与行を登録し『台帳開始前の使用済日数』に既に使った日数を入力してください。")
w["A2"].font = f(9, color=GRAY_H); w["A2"].alignment = TOP; w.merge_cells("A2:Q2"); w.row_dimensions[2].height = 30
legend(w, 3)
w["F3"] = "記入例：付与ID＝有給-2026／休暇種別＝有給休暇／付与日＝2026/04/01／付与日数＝20"; w["F3"].font = f(8, color=GRAY_H)
header(w, 5, ASPEC)
for r in range(A0, AN + 1):
    c = lambda k: f"{AC[k]}{r}"
    A = f"$A{r}"
    sumst = lambda sts: "+".join(f'SUMIFS({UR("d")},{UR("g")},{A},{UR("st")},"{s}")' for s in sts)
    F = {
     "exp": f'=IF(OR({A}="",{c("gdate")}=""),"",IF({c("expm")}<>"",{c("expm")},IFERROR(IF(INDEX({q(S_C)}!$C$12:$C$15,MATCH({c("type")},{TYPE_RNG},0))="",DATE(9999,12,31),EDATE({c("gdate")},INDEX({q(S_C)}!$C$12:$C$15,MATCH({c("type")},{TYPE_RNG},0)))-1),DATE(9999,12,31))))',
     "used": f'=IF({A}="","",N({c("init")})+{sumst(["取得済"])})',
     "plan": f'=IF({A}="","",{sumst(ACT)})',
     "rem": f'=IF({A}="","",N({c("days")})-{c("used")})',
     "remp": f'=IF({A}="","",{c("rem")}-{c("plan")})',
     "st": f'=IF(OR({A}="",{c("gdate")}=""),"",IF({c("gdate")}>基準日,"付与前",IF({c("exp")}<基準日,"失効","有効")))',
     "lost": f'=IF({c("st")}="失効",MAX(0,{c("rem")}),"")',
     "hour": f'=IF({A}="","",SUMIFS({UR("d")},{UR("g")},{A},{UR("unit")},"時間単位",{UR("st")},"<>取消"))',
     "ob5": f'=IF(OR({A}="",{c("type")}<>"有給休暇",N({c("days")})<義務基準日数),"",SUMIFS({UR("d")},{UR("type")},"有給休暇",{UR("st")},"取得済",{UR("s")},">="&{c("gdate")},{UR("s")},"<="&(EDATE({c("gdate")},12)-1)))',
     "ob5j": f'=IF({c("ob5")}="",IF({A}="","","対象外"),IF({c("ob5")}>=5,"達成",IF(EDATE({c("gdate")},12)-1<基準日,IF(N({c("init")})>0,"期間終了（台帳開始前の取得分は未集計）","未達（期間終了）"),"あと"&TEXT(5-{c("ob5")},"0.0#")&"日（〜"&TEXT(EDATE({c("gdate")},12)-1,"yyyy/m/d")&"）")))',
    }
    for i, (key, head, wd, kind) in enumerate(ASPEC, start=1):
        x = w.cell(r, i); x.border = BOX; x.font = f(9); x.alignment = Alignment(horizontal="center" if wd <= 14 else None, vertical="top", wrap_text=True)
        if kind == "calc": x.value = F[key]; x.fill = fill(CALC_BG)
        if key in ("gdate", "expm", "exp"): x.number_format = "yyyy/mm/dd"
        if key in ("days", "init", "used", "plan", "rem", "remp", "lost", "hour", "ob5"): x.number_format = '0.0#;-0.0#;0'
    w[f"{AC['exp']}{r}"].number_format = '[=2958465]"期限なし";yyyy/mm/dd'
d = DataValidation(type="list", formula1="=lst_type", allow_blank=True); w.add_data_validation(d); d.add(f"{AC['type']}{A0}:{AC['type']}{AN}")
dn = DataValidation(type="decimal", operator="between", formula1="0", formula2="100", allow_blank=True)
dn.error = "0〜100の数値を入力してください"; dn.showErrorMessage = True; w.add_data_validation(dn)
dn.add(f"{AC['days']}{A0}:{AC['days']}{AN}"); dn.add(f"{AC['init']}{A0}:{AC['init']}{AN}")
rr = lambda k: f"{AC[k]}{A0}:{AC[k]}{AN}"
cf(w, rr("st"), f"{AC['st']}{A0}", [(["有効"], GRN), (["失効"], GRY), (["付与前"], YEL)])
cf(w, rr("rem"), f"{AC['rem']}{A0}", [('AND({c}<>"",{c}<0)', RED)])
cf(w, rr("remp"), f"{AC['remp']}{A0}", [('AND({c}<>"",{c}<0)', RED)])
cf(w, rr("lost"), f"{AC['lost']}{A0}", [('AND({c}<>"",{c}>0)', RED)])
cf(w, rr("ob5j"), f"{AC['ob5j']}{A0}", [(["達成"], GRN), ('LEFT({c},2)="未達"', RED), ('LEFT({c},2)="あと"', YEL)])
cf(w, rr("hour"), f"{AC['hour']}{A0}", [(f'AND({{c}}<>"",{{c}}>IFERROR(INDEX({q(S_C)}!$E$12:$E$15,MATCH(${AC["type"]}{A0},{TYPE_RNG},0)),999))', RED)])
w.cell(5, len(ASPEC)).comment = None
w[f"{AC['exp']}5"].comment = Comment("有効期限（手動）が空欄なら、設定シートの『有効期間（月）』から自動計算。有効期間も空欄なら『期限なし』。", "台帳")
w[f"{AC['init']}5"].comment = Comment("この台帳を使い始める前に、この付与分から既に使った日数。", "台帳")
w.freeze_panes = "C6"; w.auto_filter.ref = f"A5:{CL(len(ASPEC))}{AN}"

# ================================================================ 取得記録
w = wu
w["A1"] = "取得記録（休暇を取る・予定するたびに1行）"; w["A1"].font = f(15, True, NAVY)
w["A2"] = ("日付の古い順に入力してください（自動充当は有効期限の近い付与から順に使います）。連続した全日休暇は開始日〜終了日で1行（土日・祝日は自動除外）。"
           "半休・時間単位は1日1行。2つの付与にまたがる場合は行を分けてください。予定も登録すると『残日数（予定込み）』で計画できます。")
w["A2"].font = f(9, color=GRAY_H); w["A2"].alignment = TOP; w.merge_cells("A2:O2"); w.row_dimensions[2].height = 30
legend(w, 3)
w["F3"] = "記入例：有給休暇／2026/05/07／（終了日）2026/05/08／全日／ステータス＝取得済 → 日数2.0が自動計算"; w["F3"].font = f(8, color=GRAY_H)
header(w, 5, USPEC)
for r in range(U0, UN + 1):
    c = lambda k: f"{UC[k]}{r}"
    pr = r - 1
    # candidate grants: same type, period covers date, enough balance after previous rows (excluding 取消)
    prevuse = (f'SUMIFS(${UC["d"]}${U0 - 1}:{UC["d"]}{pr},${UC["g"]}${U0 - 1}:{UC["g"]}{pr},{AR("id")},'
               f'${UC["st"]}${U0 - 1}:{UC["st"]}{pr},"<>取消")')
    cond = (f'({AR("type")}={c("type")})*({AR("gdate")}<={c("s")})*({AR("exp")}>={c("s")})*'
            f'(({AR("days")}-{AR("init")}-{prevuse})>={c("d")}-0.0001)*({AR("id")}<>"")')
    auto_g = (f'=IF(OR({c("type")}="",{c("s")}="",{c("d")}="",{c("st")}="取消"),"",'
              f'IFERROR(INDEX({AR("id")},MATCH(1,{cond}*({AR("exp")}=MIN(IF({cond},{AR("exp")}))),0)),"⚠残不足／対象付与なし"))')
    F = {
     "no": f'=IF({c("s")}="","",COUNT(${UC["s"]}${U0}:{c("s")}))',
     "auto": (f'=IF({c("s")}="","",IF({c("unit")}="全日",NETWORKDAYS({c("s")},IF({c("e")}="",{c("s")},{c("e")}),休日),'
              f'IF(OR({c("unit")}="午前半休",{c("unit")}="午後半休"),0.5,IF({c("unit")}="時間単位",IF({c("h")}="","",{c("h")}/所定時間),""))))'),
     "d": f'=IF({c("man")}<>"",{c("man")},{c("auto")})',
     "ga": auto_g,
     "g": f'=IF({c("st")}="取消","",IF({c("gm")}<>"",{c("gm")},IF(LEFT({c("ga")},1)="⚠","",{c("ga")})))',
     "chk": (f'=IF(AND({c("s")}="",{c("type")}=""),"",TRIM('
             f'IF({c("type")}="","⚠種別未入力 ","")&IF({c("s")}="","⚠開始日未入力 ","")&IF({c("unit")}="","⚠取得単位未入力 ","")'
             f'&IF({c("st")}="","⚠ステータス未入力 ","")'
             f'&IF(AND({c("e")}<>"",{c("s")}<>"",{c("e")}<{c("s")}),"⚠終了日が開始日より前 ","")'
             f'&IF(AND({c("unit")}="時間単位",{c("h")}=""),"⚠時間数未入力 ","")'
             f'&IF(AND({c("unit")}="時間単位",{c("type")}<>"",IFERROR(INDEX({q(S_C)}!$D$12:$D$15,MATCH({c("type")},{TYPE_RNG},0)),"")<>"可"),"⚠この休暇は時間単位不可 ","")'
             f'&IF(AND({c("st")}<>"取消",{c("gm")}="",LEFT({c("ga")},1)="⚠"),{c("ga")}&" ","")'
             f'&IF(AND({c("gm")}<>"",{c("s")}<>"",COUNTIFS({AR("id")},{c("gm")},{AR("type")},{c("type")},{AR("gdate")},"<="&{c("s")},{AR("exp")},">="&{c("s")})=0),"⚠手動充当先が種別・期間と不一致 ","")'
             f'&IF(AND(OR({c("st")}="予定",{c("st")}="申請中",{c("st")}="承認済"),{c("s")}<>"",IF({c("e")}="",{c("s")},{c("e")})<基準日),"⚠日付経過：取得済に更新 ","")'
             f'&IF(AND({c("d")}<>"",{c("d")}=0),"⚠日数0（休日のみ） ","")))'),
    }
    for i, (key, head, wd, kind) in enumerate(USPEC, start=1):
        x = w.cell(r, i); x.border = BOX; x.font = f(9); x.alignment = Alignment(horizontal="center" if wd <= 14 else None, vertical="top", wrap_text=True)
        if kind == "calc":
            x.fill = fill(CALC_BG)
            if key == "ga":
                x.value = ArrayFormula(f"{c('ga')}", F[key])
            else:
                x.value = F[key]
        if key in ("s", "e"): x.number_format = "yyyy/mm/dd(aaa)"
        if key in ("auto", "man", "d"): x.number_format = '0.0##;-0.0##;0'
for k in ("type", "unit", "st"):
    lst = {"type": "lst_type", "unit": "lst_取得単位", "st": "lst_ステータス"}[k]
    d = DataValidation(type="list", formula1=f"={lst}", allow_blank=True); w.add_data_validation(d); d.add(f"{UC[k]}{U0}:{UC[k]}{UN}")
dg = DataValidation(type="list", formula1=f"={q(S_A)}!$A${A0}:$A${AN}", allow_blank=True); w.add_data_validation(dg); dg.add(f"{UC['gm']}{U0}:{UC['gm']}{UN}")
ru = lambda k: f"{UC[k]}{U0}:{UC[k]}{UN}"
cf(w, ru("st"), f"{UC['st']}{U0}", [(["取得済"], GRN), (["予定", "申請中", "承認済"], YEL), (["取消"], GRY)])
cf(w, ru("chk"), f"{UC['chk']}{U0}", [('LEFT({c},1)="⚠"', RED)])
cf(w, ru("ga"), f"{UC['ga']}{U0}", [('LEFT({c},1)="⚠"', RED)])
w.conditional_formatting.add(f"A{U0}:{UC['why']}{UN}", FormulaRule(formula=[f'${UC["st"]}{U0}="取消"'], font=Font(name=FONT, color="A6A6A6", strike=True)))
w.freeze_panes = "C6"; w.auto_filter.ref = f"A5:{CL(len(USPEC))}{UN}"

# ================================================================ サマリー
w = ws_s
w.column_dimensions["A"].width = 2
for k in range(2, 16): w.column_dimensions[CL(k)].width = 11
w["B1"] = "休暇 残日数サマリー"; w["B1"].font = f(18, True, NAVY)
w["B2"] = "基準日："; w["B2"].font = f(10, True, GRAY_H)
w["C2"] = "=基準日"; w["C2"].number_format = "yyyy/mm/dd"; w["C2"].font = f(10, True, GRAY_H)
w["E2"] = f'=IF({q(S_C)}!$C$4="","","氏名："&{q(S_C)}!$C$4)'; w["E2"].font = f(10, True, GRAY_H)
for k in range(2, 15): w.cell(3, k).border = Border(top=Side(style="medium", color=NAVY))

# big tiles for the two main types
def tile(r0, c0, label, formula, color, sub, nf='0.0#"日"'):
    w.merge_cells(start_row=r0, start_column=c0, end_row=r0, end_column=c0 + 2)
    w.merge_cells(start_row=r0 + 1, start_column=c0, end_row=r0 + 2, end_column=c0 + 2)
    w.merge_cells(start_row=r0 + 3, start_column=c0, end_row=r0 + 3, end_column=c0 + 2)
    h = w.cell(r0, c0, label); h.font = f(10, True, "FFFFFF"); h.alignment = CENTER
    v = w.cell(r0 + 1, c0, formula); v.font = f(24, True, color); v.alignment = CENTER; v.number_format = nf
    s = w.cell(r0 + 3, c0, sub); s.font = f(8, color=GRAY_H); s.alignment = CENTER
    for rr_ in range(r0, r0 + 4):
        for cc in range(c0, c0 + 3):
            w.cell(rr_, cc).fill = fill(color if rr_ == r0 else "FFFFFF")
            w.cell(rr_, cc).border = Border(left=Side(style="thin", color=color) if cc == c0 else None,
                                            right=Side(style="thin", color=color) if cc == c0 + 2 else None,
                                            bottom=Side(style="thin", color=color) if rr_ == r0 + 3 else None)
    w.row_dimensions[r0 + 1].height = 22; w.row_dimensions[r0 + 2].height = 22

def rem_of(t, col="rem"): return f'SUMIFS({AR(col)},{AR("type")},"{t}",{AR("st")},"有効")'
def next_exp(t): return f'_xlfn.MINIFS({AR("exp")},{AR("type")},"{t}",{AR("st")},"有効",{AR("rem")},">0")'
for i, (t, color) in enumerate((("有給休暇", NAVY), ("リフレッシュ休暇", "548235"))):
    r0 = 5 + i * 6
    w.cell(r0 - 1 if i == 0 else r0 - 1, 2).value = None
    tile(r0, 2, f"{t}　残日数", f"={rem_of(t)}", color, "有効な付与分の残り（取得済ベース）")
    tile(r0, 5, "予定を差し引いた残日数", f"={rem_of(t, 'remp')}", color, "予定・申請中・承認済を差し引き")
    tile(r0, 8, "次に失効する日", f'=IF({next_exp(t)}=0,"—",IF({next_exp(t)}=DATE(9999,12,31),"期限なし",{next_exp(t)}))', color,
         "残がある付与のうち最も早い期限", nf="yyyy/mm/dd")
    tile(r0, 11, "その日に失効する残日数",
         f'=IF({next_exp(t)}=0,0,SUMIFS({AR("rem")},{AR("type")},"{t}",{AR("st")},"有効",{AR("exp")},{next_exp(t)}))', color,
         "期限までに使わないと消える日数")
    a = f"{CL(11)}{r0 + 1}"
    w.conditional_formatting.add(a, FormulaRule(formula=[f'AND({a}>0,ISNUMBER({CL(8)}{r0 + 1}),{CL(8)}{r0 + 1}-基準日<=90)'], fill=fill(RED[0]), font=Font(name=FONT, bold=True, color=RED[1], size=24)))
    a = f"{CL(5)}{r0 + 1}"
    w.conditional_formatting.add(a, FormulaRule(formula=[f"{a}<0"], fill=fill(RED[0])))
w["B16"] = "※『その日に失効する残日数』は、失効日まで90日以内になると赤く表示されます。"; w["B16"].font = f(8, color=GRAY_H)

# 年5日義務
r = 18
w.cell(r, 2, "■ 有給休暇の年5日取得義務（現在対象の付与）").font = f(12, True, NAVY)
for k in range(2, 15): w.cell(r, k).border = Border(bottom=Side(style="medium", color=NAVY))
OBL = (f'_xlfn.MAXIFS({AR("gdate")},{AR("type")},"有給休暇",{AR("days")},">="&義務基準日数,{AR("gdate")},"<="&基準日)')
labs = [("対象付与日", f'=IF({OBL}=0,"対象付与なし",{OBL})', "yyyy/mm/dd"),
        ("義務期間の終了日", f'=IF({OBL}=0,"",EDATE({OBL},12)-1)', "yyyy/mm/dd"),
        ("期間内の取得日数", f'=IF({OBL}=0,"",SUMIFS({UR("d")},{UR("type")},"有給休暇",{UR("st")},"取得済",{UR("s")},">="&{OBL},{UR("s")},"<="&(EDATE({OBL},12)-1)))', '0.0#"日"'),
        ("期間内の予定日数", f'=IF({OBL}=0,"",' + "+".join(f'SUMIFS({UR("d")},{UR("type")},"有給休暇",{UR("st")},"{s}",{UR("s")},">="&{OBL},{UR("s")},"<="&(EDATE({OBL},12)-1))' for s in ACT) + ")", '0.0#"日"'),
        ("判定", f'=IF({OBL}=0,"—",IF(D22>=5,"達成",IF(D22+D23>=5,"予定どおり取得すれば達成","あと"&TEXT(5-D22-D23,"0.0#")&"日 計画が必要")))', None)]
for i, (lab, fm, nf) in enumerate(labs):
    rr_ = r + 2 + i
    a = w.cell(rr_, 2, lab); a.font = f(10, True, NAVY); a.fill = fill("D9E1F2"); a.border = BOX
    w.merge_cells(start_row=rr_, start_column=2, end_row=rr_, end_column=3)
    v = w.cell(rr_, 4, fm); v.border = BOX; v.font = f(11, True); v.alignment = Alignment(horizontal="center")
    w.merge_cells(start_row=rr_, start_column=4, end_row=rr_, end_column=6)
    if nf: v.number_format = nf
# (rows: 20 対象付与日, 21 終了日, 22 取得, 23 予定, 24 判定)
cf(w, "D24", "$D$24", [(["達成"], GRN), ('LEFT({c},2)="予定"', YEL), ('LEFT({c},2)="あと"', RED)])
w["H20"] = "年10日以上付与される有給休暇は、付与日から1年以内に5日以上の取得が必要です（労働基準法第39条第7項）。"
w["H20"].font = f(8, color=GRAY_H); w["H20"].alignment = TOP; w.merge_cells("H20:N22")

# by type table
r = 27
w.cell(r, 2, "■ 休暇種別ごとの集計（有効な付与分）").font = f(12, True, NAVY)
for k in range(2, 15): w.cell(r, k).border = Border(bottom=Side(style="medium", color=NAVY))
th = ["休暇種別", "", "有効付与日数", "使用済", "予定", "残日数", "残（予定込）", "失効済み日数（累計）", "時間単位使用（日換算）"]
for j, h in enumerate(th):
    c = w.cell(r + 1, 2 + j, h); c.font = f(9, True, "FFFFFF"); c.fill = fill(NAVY); c.alignment = CENTER; c.border = BOX
w.merge_cells(start_row=r + 1, start_column=2, end_row=r + 1, end_column=3)
w.row_dimensions[r + 1].height = 30
for i in range(4):
    rr_ = r + 2 + i
    t = w.cell(rr_, 2, f'=IF({q(S_C)}!$B${12 + i}="","",{q(S_C)}!$B${12 + i})'); t.font = f(10, True, NAVY)
    w.merge_cells(start_row=rr_, start_column=2, end_row=rr_, end_column=3)
    x = f"$B{rr_}"
    vals = [f'SUMIFS({AR("days")},{AR("type")},{x},{AR("st")},"有効")',
            f'SUMIFS({AR("used")},{AR("type")},{x},{AR("st")},"有効")',
            f'SUMIFS({AR("plan")},{AR("type")},{x},{AR("st")},"有効")',
            f'SUMIFS({AR("rem")},{AR("type")},{x},{AR("st")},"有効")',
            f'SUMIFS({AR("remp")},{AR("type")},{x},{AR("st")},"有効")',
            f'SUMIFS({AR("lost")},{AR("type")},{x})',
            f'SUMIFS({AR("hour")},{AR("type")},{x},{AR("st")},"有効")']
    for j, v in enumerate(vals):
        cc = w.cell(rr_, 4 + j, f'=IF({x}="","",{v})'); cc.alignment = Alignment(horizontal="center"); cc.number_format = '0.0#;-0.0#;"-"'
    for k in range(2, 11): w.cell(rr_, k).border = BOX
cf(w, f"I{r + 2}:I{r + 5}", f"I{r + 2}", [('AND(ISNUMBER({c}),{c}>0)', RED)])
cf(w, f"H{r + 2}:H{r + 5}", f"H{r + 2}", [('AND(ISNUMBER({c}),{c}<0)', RED)])

# monthly table
r = 35
w.cell(r, 2, "■ 月別取得日数（取得済）").font = f(12, True, NAVY)
for k in range(2, 15): w.cell(r, k).border = Border(bottom=Side(style="medium", color=NAVY))
w.cell(r + 1, 2, "対象年").font = f(9, True, NAVY)
y = w.cell(r + 1, 3, "=YEAR(基準日)"); y.fill = fill("FFF2CC"); y.border = BOX; y.font = f(10, True); y.alignment = Alignment(horizontal="center")
w.cell(r + 1, 4, "←年を変更すると表示が切り替わります（数値を直接入力可）").font = f(8, color=GRAY_H)
hr = r + 2
c = w.cell(hr, 2, "休暇種別"); c.font = f(9, True, "FFFFFF"); c.fill = fill(NAVY); c.border = BOX; c.alignment = CENTER
for m in range(1, 13):
    c = w.cell(hr, 2 + m, f"{m}月"); c.font = f(9, True, "FFFFFF"); c.fill = fill(NAVY); c.border = BOX; c.alignment = CENTER
c = w.cell(hr, 15, "年計"); c.font = f(9, True, "FFFFFF"); c.fill = fill(NAVY2); c.border = BOX; c.alignment = CENTER
w.column_dimensions["O"].width = 10
rows_m = [("有給休暇", "取得済"), ("リフレッシュ休暇", "取得済")]
for i, (t, s) in enumerate(rows_m):
    rr_ = hr + 1 + i
    a = w.cell(rr_, 2, t); a.font = f(9, True, NAVY); a.border = BOX
    for m in range(1, 13):
        fm = (f'=SUMIFS({UR("d")},{UR("type")},$B{rr_},{UR("st")},"{s}",{UR("s")},">="&DATE($C${r + 1},{m},1),'
              f'{UR("s")},"<"&DATE($C${r + 1},{m + 1 if m < 12 else 1},1){"+366*0" if m < 12 else ""})')
        if m == 12:
            fm = (f'=SUMIFS({UR("d")},{UR("type")},$B{rr_},{UR("st")},"{s}",{UR("s")},">="&DATE($C${r + 1},12,1),'
                  f'{UR("s")},"<"&DATE($C${r + 1}+1,1,1))')
        x = w.cell(rr_, 2 + m, fm); x.border = BOX; x.alignment = Alignment(horizontal="center"); x.number_format = '0.0#;-0.0#;"-"'
    x = w.cell(rr_, 15, f"=SUM(C{rr_}:N{rr_})"); x.border = BOX; x.font = f(10, True); x.alignment = Alignment(horizontal="center"); x.number_format = '0.0#;-0.0#;"-"'
rr_ = hr + 3
a = w.cell(rr_, 2, "予定（全種別）"); a.font = f(9, True, YEL[1]); a.fill = fill(YEL[0]); a.border = BOX
for m in range(1, 13):
    hi = f"DATE($C${r + 1},{m + 1},1)" if m < 12 else f"DATE($C${r + 1}+1,1,1)"
    fm = "=" + "+".join(f'SUMIFS({UR("d")},{UR("st")},"{s}",{UR("s")},">="&DATE($C${r + 1},{m},1),{UR("s")},"<"&{hi})' for s in ACT)
    x = w.cell(rr_, 2 + m, fm); x.border = BOX; x.alignment = Alignment(horizontal="center"); x.number_format = '0.0#;-0.0#;"-"'
x = w.cell(rr_, 15, f"=SUM(C{rr_}:N{rr_})"); x.border = BOX; x.font = f(10, True); x.alignment = Alignment(horizontal="center"); x.number_format = '0.0#;-0.0#;"-"'

ch = BarChart(); ch.type = "col"; ch.grouping = "stacked"; ch.overlap = 100
ch.title = "月別取得日数"; ch.style = 10
data = Reference(w, min_col=2, max_col=14, min_row=hr + 1, max_row=hr + 3)
ch.add_data(data, from_rows=True, titles_from_data=True)
ch.set_categories(Reference(w, min_col=3, max_col=14, min_row=hr, max_row=hr))
for s_, col_ in zip(ch.series, (NAVY2, "70AD47", "FFC000")): s_.graphicalProperties.solidFill = col_
ch.height = 7; ch.width = 24
ch.roundedCorners = False; ch.legend.position = "b"; ch.legend.overlay = False; ch.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False; ch.y_axis.majorGridlines = None
ws_s.add_chart(ch, f"B{hr + 5}")
w.freeze_panes = "A4"
w.page_setup.orientation = "landscape"; w.page_setup.fitToWidth = 1; w.page_setup.fitToHeight = 0
w.sheet_properties.pageSetUpPr.fitToPage = True

# ================================================================ 使い方
w = wg
w.column_dimensions["A"].width = 2; w.column_dimensions["B"].width = 22; w.column_dimensions["C"].width = 96
w["B1"] = "有給休暇・リフレッシュ休暇 使用台帳　使い方"; w["B1"].font = f(17, True, NAVY)
r = 3
def sec(t):
    global r
    w.cell(r, 2, t).font = f(11, True, "FFFFFF")
    for k in (2, 3): w.cell(r, k).fill = fill(NAVY)
    r += 1
def row(a, b, link=None):
    global r
    x = w.cell(r, 2, a); x.font = f(10, True, "0563C1" if link else NAVY, u="single" if link else None); x.border = BOX; x.alignment = TOP
    if link: x.hyperlink = f"#{q(link)}!A1"
    y = w.cell(r, 3, b); y.font = f(10); y.alignment = TOP; y.border = BOX
    w.row_dimensions[r].height = max(18, 15 * (1 + len(b) // 60))
    r += 1
sec("最初に1回だけ")
row("① 設定", "所定労働時間（時間単位の換算用）を入力。リフレッシュ休暇の『有効期間（月）』を会社規程に合わせて入力（空欄なら期限なし）。会社休日（年末年始等）を休日リストに追加。", S_C)
row("② 付与管理", "現在有効な付与をすべて登録（例：前年度付与分と今年度付与分の有給、リフレッシュ休暇）。台帳開始前に使った日数は『台帳開始前の使用済日数』へ。", S_A)
sec("日々の運用")
row("③ 取得記録", "休暇を取る（または予定する）たびに1行追加：休暇種別・開始日・（連続なら終了日）・取得単位・ステータス。日数と充当先（どの付与から使うか）は自動。取得後はステータスを『取得済』に。", S_U)
row("④ サマリー", "残日数、予定込みの残日数、次の失効日と失効予定日数、年5日取得義務の達成状況、月別の取得日数を自動表示。", S_S)
sec("自動計算のルール")
row("日数計算", "全日：開始日〜終了日の平日（土日・設定シートの休日を除く）。半休：0.5日。時間単位：時間数÷所定労働時間。シフト勤務などで実日数が異なる場合は『日数（手動補正）』に入力。")
row("充当（どの付与から使うか）", "同じ種別で、取得日が有効期間内、かつ残日数が足りる付与のうち、有効期限が最も近いものから自動で充当（古い付与から使う）。会社の扱いが異なる場合は『充当先付与ID（手動）』で指定。")
row("ステータス", "予定・申請中・承認済＝予定分（残日数（予定込み）から差し引き）。取得済＝消化。取消＝集計から除外（行は残し、取消線で表示）。")
row("失効", "有給休暇は付与日から2年で失効（設定で変更可）。失効した付与の未使用日数は『失効日数』に表示。")
row("チェック", "入力漏れ、時間単位不可の休暇の時間単位取得、残日数不足、日付が過ぎたのに予定のまま、などを⚠で表示。")
sec("注意")
row("入力行", f"取得記録は{UN - U0 + 1}行、付与管理は{AN - A0 + 1}行まで設定済み。取得記録は日付の古い順に入力（後から過去分を挿入すると自動充当が変わる場合があります）。")
row("前提", "リフレッシュ休暇の日数・期限・取得単位は会社規程により異なるため、設定シートと付与管理で調整してください。マクロは使っていません。")
w.freeze_panes = "A3"

# ================================================================ test data
if TEST:
    D = dt.date
    g = [("有給-2025", "有給休暇", D(2025, 4, 1), 20, None, 12), ("有給-2026", "有給休暇", D(2026, 4, 1), 20, None, None),
         ("リフレ-2026", "リフレッシュ休暇", D(2026, 7, 1), 5, D(2027, 6, 30), None)]
    for i, (gid, t, gd, days, em, init) in enumerate(g):
        rr_ = A0 + i
        wa[f"A{rr_}"] = gid; wa[f"B{rr_}"] = t; wa[f"C{rr_}"] = gd; wa[f"D{rr_}"] = days
        if em: wa[f"E{rr_}"] = em
        if init is not None: wa[f"G{rr_}"] = init
    u = [("有給休暇", D(2026, 5, 7), D(2026, 5, 8), "全日", None, "取得済"),        # 2 days -> 有給-2025 (8 left)
         ("有給休暇", D(2026, 6, 15), None, "午前半休", None, "取得済"),
         ("有給休暇", D(2026, 7, 10), None, "時間単位", 2, "取得済"),
         ("リフレッシュ休暇", D(2026, 8, 3), D(2026, 8, 7), "全日", None, "取得済"),  # 5 days
         ("有給休暇", D(2026, 9, 18), D(2026, 9, 24), "全日", None, "取得済"),      # 9/18,24 + 21-23 holidays => 2
         ("有給休暇", D(2027, 3, 1), D(2027, 3, 5), "全日", None, "予定"),         # 5 days -> 有給-2025 has 8-2-0.5-0.25-2=3.25 left -> goes to 有給-2026
         ("有給休暇", D(2026, 12, 25), None, "全日", None, "取消")]
    for i, (t, s, e, un, h, st) in enumerate(u):
        rr_ = U0 + i
        wu[f"B{rr_}"] = t; wu[f"C{rr_}"] = s
        if e: wu[f"D{rr_}"] = e
        wu[f"E{rr_}"] = un
        if h: wu[f"F{rr_}"] = h
        wu[f"J{rr_}"] = st

for w_ in (wa, wu):
    w_.page_setup.orientation = "landscape"; w_.page_setup.fitToWidth = 1; w_.page_setup.fitToHeight = 0
    w_.sheet_properties.pageSetUpPr.fitToPage = True; w_.print_title_rows = "5:5"
wg.page_setup.fitToWidth = 1; wg.page_setup.fitToHeight = 0; wg.sheet_properties.pageSetUpPr.fitToPage = True
wb.active = 1
wb.save(OUT)
print("saved", OUT)
