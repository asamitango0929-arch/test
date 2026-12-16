import datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as CL
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, Reference

OUT = "/home/user/test/人員戦略・意思決定管理台帳.xlsx"
FONT = "Meiryo UI"
NAVY, NAVY2, GRAY_H, CALC_BG, LINE = "1F3864", "2F5496", "595959", "EDEDED", "BFBFBF"
RED_F, RED_T = "FFC7CE", "9C0006"
YEL_F, YEL_T = "FFEB9C", "7F6000"
GRN_F, GRN_T = "C6EFCE", "006100"
GRY_F, GRY_T = "D9D9D9", "404040"

def f(size=10, bold=False, color="000000", italic=False, u=None):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic, underline=u)
def fill(c): return PatternFill("solid", start_color=c, end_color=c)
thin = Side(style="thin", color=LINE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

S_GUIDE, S_DASH, S_LED, S_CARD = "使い方", "①ダッシュボード", "②意思決定台帳", "②-2案件カード"
S_HIST, S_MAIL, S_EV, S_MST = "③変更履歴", "④メール履歴", "⑤証跡保管", "⑥マスタ"
q = lambda s: f"'{s}'"

wb = Workbook()
ws_g = wb.active; ws_g.title = S_GUIDE
ws_d = wb.create_sheet(S_DASH); ws_l = wb.create_sheet(S_LED); ws_c = wb.create_sheet(S_CARD)
ws_h = wb.create_sheet(S_HIST); ws_m = wb.create_sheet(S_MAIL); ws_e = wb.create_sheet(S_EV)
ws_x = wb.create_sheet(S_MST)
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
tabc = {S_GUIDE: "808080", S_DASH: NAVY, S_LED: NAVY2, S_CARD: NAVY2, S_HIST: "8EA9DB",
        S_MAIL: "8EA9DB", S_EV: "8EA9DB", S_MST: "A6A6A6"}
for n, c in tabc.items(): wb[n].sheet_properties.tabColor = c

# ------------------------------------------------------------------ master
MASTER = [  # (name, header, values, definitions, editable)
    ("site", "拠点", ["NRT", "HND", "CTS", "KIX", "OKA", "NGO", "FUK", "全社"], None, True),
    ("airline", "航空会社", ["MM", "NH", "JL", "BC", "GK", "7C", "LJ", "TW", "KE", "OZ", "CX", "CI", "BR",
                          "複数社", "全社共通", "未定"], None, True),
    ("cat", "案件区分", ["新規受託", "増便", "減便", "契約終了", "採用", "支援", "配置転換", "その他"], None, True),
    ("conf", "情報確度", ["確定", "高", "中", "低", "未確認"],
     ["航空会社・契約上の正式決定を書面で確認済", "公式筋または複数の情報源で裏付けあり（正式決定前）",
      "単一の情報源のみ・裏付け未了", "噂・観測レベル", "出所・内容を確認できていない"], False),
    ("status", "承認状況", ["未承認", "経営判断待ち", "回答待ち（確認中）", "情報共有のみ（承認ではない）",
                         "口頭了承（書面未取得）", "条件付承認", "承認済", "差戻し・再検討", "再承認要（前提変更）", "否決・中止"],
     ["判断依頼前、または依頼したことを証跡で確認できない", "判断依頼先（承認者）へ書面で依頼済・回答待ち",
      "営業・現場等への事実確認の回答待ち", "報告・CC送付のみ。承認とはみなさない",
      "口頭で了承を得たが書面未取得。承認とはみなさない", "書面で条件付きの承認を取得（承認条件欄に記入）",
      "書面（メール・稟議・議事録）で承認を取得", "差戻し。前提・人数を見直して再依頼",
      "前提条件が変わり、過去の承認が無効になった", "否決または案件中止"], False),
    ("prog", "進捗状況", ["未着手", "情報収集中", "算出中", "判断依頼準備中", "判断依頼中", "実行中（採用・配置）",
                       "保留", "完了", "中止"], None, False),
    ("risk", "リスクレベル", ["高", "中", "低"],
     ["人件費・運航品質への影響が大きい／判断期限が迫っている", "影響は限定的だが管理が必要", "影響軽微"], False),
    ("dept", "担当部門", ["人材採用戦略部", "経営管理本部", "営業部", "現場（支店）", "経営陣", "人事部", "他拠点"], None, True),
    ("form", "承認形態", ["書面（メール回答）", "書面（稟議・決裁書）", "会議決定（議事録あり）", "口頭（書面未取得）",
                       "未回答", "該当なし（未依頼）"], None, False),
    ("mailst", "メール送信状況", ["送信済（原本確認済）", "送信済（原本未確認）", "下書き・案（未送信）", "要確認", "送信不要"], None, False),
    ("mailtype", "送受信区分", ["送信", "受信", "下書き・案（未送信）", "送信状況要確認"], None, False),
    ("evtype", "証跡種別", ["判断依頼", "承認・判断回答", "情報提供", "情報共有（CC・報告）", "確認依頼", "確認回答", "口頭指示の記録", "その他"], None, False),
    ("reply", "回答の有無", ["回答あり", "未回答", "回答不要（情報共有）"], None, False),
    ("orig", "原本確認状況", ["原本確認済", "未確認", "原本なし（スクショで保管）"], None, False),
    ("yn", "有無", ["有", "無", "未確認"], None, False),
    ("need", "要否", ["要", "不要", "済", "—"], None, False),
    ("align", "部門間の認識", ["一致", "相違あり", "未確認"], None, False),
    ("chg", "変更区分", ["新規登録", "情報更新", "前提条件変更", "必要人数変更", "判断依頼", "判断・承認", "差戻し", "再承認", "中止"], None, False),
]
MROW0, MROWN = 4, 53
ws_x["A1"] = "⑥ マスタ設定（プルダウンの選択肢）"; ws_x["A1"].font = f(14, True, NAVY)
ws_x["A2"] = ("緑見出し＝自由に追加・変更可（空欄行に追記すると自動でプルダウンに反映）。グレー見出し＝固定値：数式・条件付き書式が名称を参照しているため変更不可。")
ws_x["A2"].font = f(9, color=GRAY_H)
col = 1
LST = {}
for key, head, vals, defs, edit in MASTER:
    c = ws_x.cell(3, col, head + ("（追加可）" if edit else "（固定）"))
    c.font = f(10, True, "FFFFFF"); c.fill = fill("548235" if edit else GRAY_H); c.alignment = CENTER
    ws_x.column_dimensions[CL(col)].width = 20 if key != "status" else 26
    for i, v in enumerate(vals):
        cc = ws_x.cell(MROW0 + i, col, v); cc.font = f(); cc.border = BOX
    if edit:
        for r in range(MROW0 + len(vals), MROW0 + 20):
            ws_x.cell(r, col).border = BOX
    if defs:
        d = ws_x.cell(3, col + 1, "定義"); d.font = f(10, True, "FFFFFF"); d.fill = fill(GRAY_H); d.alignment = CENTER
        ws_x.column_dimensions[CL(col + 1)].width = 44
        for i, v in enumerate(defs):
            cc = ws_x.cell(MROW0 + i, col + 1, v); cc.font = f(9); cc.border = BOX; cc.alignment = WRAP
        step = 3
    else:
        step = 2
    ws_x.column_dimensions[CL(col + step - 1)].width = 2 if step == 2 else 2
    L = CL(col)
    nm = "lst_" + key
    wb.defined_names[nm] = DefinedName(
        nm, attr_text=f"OFFSET({q(S_MST)}!${L}${MROW0},0,0,MAX(1,COUNTA({q(S_MST)}!${L}${MROW0}:${L}${MROWN})),1)")
    LST[key] = (L, vals)
    col += step
ws_x.freeze_panes = "A4"
# airline names beside? keep note
ws_x["A60"] = "航空会社欄は2レターコードで管理（例：MM）。正式名称が必要な場合は備考に記載してください。"
ws_x["A60"].font = f(9, color=GRAY_H)

def dv(ws, key, rng, allow_blank=True):
    d = DataValidation(type="list", formula1=f"=lst_{key}", allow_blank=allow_blank, showDropDown=False)
    d.error = "マスタ（⑥マスタ）にある値を選択してください。"; d.errorTitle = "入力値エラー"; d.showErrorMessage = True
    ws.add_data_validation(d); d.add(rng)

def cf_text(ws, rng, first, mapping):
    """mapping: list of (list_of_values or callable_formula, fillcolor, textcolor)"""
    for cond, fc, tc in mapping:
        if isinstance(cond, str):
            formula = cond.replace("{c}", first)
        else:
            formula = "OR(" + ",".join(f'{first}="{v}"' for v in cond) + ")" if len(cond) > 1 else f'{first}="{cond[0]}"'
        ws.conditional_formatting.add(rng, FormulaRule(formula=[formula], fill=fill(fc), font=Font(name=FONT, color=tc, bold=True)))

RED = (RED_F, RED_T); YEL = (YEL_F, YEL_T); GRN = (GRN_F, GRN_T); GRY = (GRY_F, GRY_T)
ST_RED = ["未承認", "情報共有のみ（承認ではない）", "口頭了承（書面未取得）", "差戻し・再検討", "再承認要（前提変更）"]
ST_YEL = ["経営判断待ち", "回答待ち（確認中）"]
ST_GRN = ["承認済", "条件付承認"]

# ------------------------------------------------------------------ ledger
R0, RL = 5, 504
SPEC = [
 # key, header, width, kind(in/dv/calc/sys), section, dvkey, numfmt, note
 ("id", "案件ID", 14, "in", "基本情報", None, None, "例：HND-2026-001（拠点-年-連番）。一度採番したら変更しない。"),
 ("name", "案件名", 36, "in", "基本情報", None, None, None),
 ("site", "対象拠点", 8, "dv", "基本情報", "site", None, None),
 ("airline", "対象航空会社", 9, "dv", "基本情報", "airline", None, None),
 ("cat", "案件区分", 10, "dv", "基本情報", "cat", None, None),
 ("risk", "リスクレベル", 8, "dv", "状況", "risk", None, None),
 ("conf", "情報確度", 8, "dv", "状況", "conf", None, "増便等の『情報』の確からしさ。採用方針の承認状況とは別に管理する。"),
 ("status", "承認状況", 17, "dv", "状況", "status", None, "CC送付・未回答・口頭了承は承認とみなさない。定義は⑥マスタ参照。"),
 ("form", "承認形態", 16, "dv", "状況", "form", None, "書面（メール・稟議）／会議決定（議事録）以外は正式承認として扱わない。"),
 ("prog", "進捗状況", 13, "dv", "状況", "prog", None, None),
 ("check", "承認・運用チェック（自動）", 30, "calc", "状況", None, None, "ルール違反・記入漏れを自動表示。⚠が出たら内容を確認・是正する。"),
 ("before", "変更前の必要人数", 9, "in", "人員", None, "#,##0", "不明な場合は空欄のまま（推測で入力しない）。"),
 ("after", "変更後の必要人数", 9, "in", "人員", None, "#,##0", None),
 ("delta", "人員増減数（自動）", 9, "calc", "人員", None, '+#,##0;-#,##0;0', None),
 ("start", "採用・配置開始時期", 11, "in", "人員", None, "yyyy年m月", None),
 ("ask", "判断依頼事項", 40, "in", "判断依頼", None, None, "誰に何を判断してほしいかを1文で。"),
 ("askto", "判断依頼先（承認者）", 16, "in", "判断依頼", None, None, "承認権限を持つ人のみ。情報共有先（CC）はここに書かない。"),
 ("askdate", "判断依頼日", 11, "in", "判断依頼", None, "yyyy/mm/dd", None),
 ("due", "回答期限", 11, "in", "判断依頼", None, "yyyy/mm/dd", None),
 ("duest", "期限状況（自動）", 10, "calc", "判断依頼", None, None, None),
 ("judge", "最終判断者", 12, "in", "判断結果", None, None, None),
 ("judgedate", "判断・承認日", 11, "in", "判断結果", None, "yyyy/mm/dd", None),
 ("decision", "判断内容", 30, "in", "判断結果", None, None, "判断が変わったら上書きせず③変更履歴に追加し、ここは最新に更新。"),
 ("cond", "承認条件", 22, "in", "判断結果", None, None, None),
 ("next", "次のアクション", 36, "in", "アクション・証跡", None, None, None),
 ("owner", "アクション担当者", 14, "in", "アクション・証跡", None, None, None),
 ("ev", "主要証跡ID", 11, "in", "アクション・証跡", None, None, "判断・承認の根拠となるメールの証跡ID（④メール履歴のID）を1つ。"),
 ("evlink", "証跡リンク（自動）", 13, "calc", "アクション・証跡", None, None, None),
 ("created", "起案日", 11, "in", "アクション・証跡", None, "yyyy/mm/dd", None),
 ("updated", "最終更新日", 11, "in", "アクション・証跡", None, "yyyy/mm/dd", None),
 # detail
 ("provider", "情報提供者", 14, "in", "背景・根拠（詳細）", None, None, None),
 ("gotdate", "情報入手日", 11, "in", "背景・根拠（詳細）", None, "yyyy/mm/dd", None),
 ("source", "情報の出所", 24, "in", "背景・根拠（詳細）", None, None, "伝達手段（メール・会議・口頭等）も記載。"),
 ("premise", "現在の前提条件", 34, "in", "背景・根拠（詳細）", None, None, None),
 ("basis", "必要人数の算出根拠", 34, "in", "背景・根拠（詳細）", None, None, None),
 ("cost", "人件費・収支への影響", 28, "in", "背景・根拠（詳細）", None, None, None),
 ("risk_do", "実施した場合のリスク", 28, "in", "背景・根拠（詳細）", None, None, None),
 ("risk_not", "実施しなかった場合のリスク", 28, "in", "背景・根拠（詳細）", None, None, None),
 ("v_site", "現場の見解", 30, "in", "各部門の見解（詳細）", None, None, "見解は判断ではない。経営判断は『判断内容』欄に記録。"),
 ("v_sales", "営業の見解", 26, "in", "各部門の見解（詳細）", None, None, None),
 ("v_mgmt", "経営管理の見解", 26, "in", "各部門の見解（詳細）", None, None, None),
 ("v_hr", "人材採用戦略部の見解", 26, "in", "各部門の見解（詳細）", None, None, None),
 ("align", "部門間の認識", 10, "dv", "各部門の見解（詳細）", "align", None, "必要人数・前提について各部門の認識が一致しているか。"),
 ("share", "情報共有先（承認者ではない）", 18, "in", "各部門の見解（詳細）", None, None, None),
 ("premchg", "前提条件の変更", 9, "dv", "再算出・証跡管理（詳細）", "yn", None, "前回判断時から前提が変わったか。有の場合は人数再算出・再承認要否を判定。"),
 ("recalc", "必要人数の再算出", 9, "dv", "再算出・証跡管理（詳細）", "need", None, None),
 ("reapp", "再承認の要否", 9, "dv", "再算出・証跡管理（詳細）", "need", None, None),
 ("mail", "メール送信状況", 15, "dv", "再算出・証跡管理（詳細）", "mailst", None, "メール案（下書き）と実際に送信したメールを区別する。"),
 ("url", "証跡URL（原本・保存先）", 24, "in", "再算出・証跡管理（詳細）", None, None, None),
 ("note", "備考", 26, "in", "再算出・証跡管理（詳細）", None, None, None),
 ("hcnt", "履歴件数", 7, "calc", "自動集計（編集不要）", None, "0", None),
 ("mcnt", "関連メール件数", 7, "calc", "自動集計（編集不要）", None, "0", None),
 ("hlast", "最新履歴日", 11, "calc", "自動集計（編集不要）", None, "yyyy/mm/dd", None),
 ("flag", "要対応フラグ", 6, "sys", "自動集計（編集不要）", None, "0", None),
 ("flagno", "要対応No", 6, "sys", "自動集計（編集不要）", None, "0", None),
]
C = {s[0]: CL(i + 1) for i, s in enumerate(SPEC)}
NCOL = len(SPEC)
DETAIL_START = [s[0] for s in SPEC].index("provider") + 1
DETAIL_END = [s[0] for s in SPEC].index("note") + 1

def LR(key, ws=S_LED, r0=R0, r1=RL):
    return f"{q(ws)}!${C[key]}${r0}:${C[key]}${r1}"

ws = ws_l
ws["A1"] = "② 意思決定管理台帳（1案件＝1行）"; ws["A1"].font = f(15, True, NAVY)
ws["A2"] = "■ 凡例："; ws["A2"].font = f(9, True)
lg = [("B2", "白＝手入力", "FFFFFF"), ("C2", "水色見出し＝プルダウン", "DDEBF7"), ("D2", "灰色＝自動計算（入力不要）", CALC_BG)]
ws["B2"] = "白セル＝手入力"; ws["B2"].fill = fill("FFFFFF"); ws["B2"].border = BOX
ws["C2"] = "プルダウン"; ws["C2"].fill = fill("DDEBF7"); ws["C2"].border = BOX
ws["D2"] = "灰色＝自動計算"; ws["D2"].fill = fill(CALC_BG); ws["D2"].border = BOX
for a in ("B2", "C2", "D2"): ws[a].font = f(9); ws[a].alignment = CENTER
ws["E2"] = (f"詳細項目（{CL(DETAIL_START)}～{CL(DETAIL_END)}列）は上部の［－］で折りたためます。"
            f"判断・前提が変わったら③変更履歴に1行追加（上書き禁止）。{RL}行目まで数式・書式設定済み。")
ws["E2"].font = f(9, color=GRAY_H)

# section band row 3
sec_color = {"基本情報": NAVY, "状況": NAVY, "人員": NAVY, "判断依頼": NAVY, "判断結果": NAVY, "アクション・証跡": NAVY,
             "背景・根拠（詳細）": "44546A", "各部門の見解（詳細）": "44546A", "再算出・証跡管理（詳細）": "44546A",
             "自動集計（編集不要）": GRAY_H}
i = 0
while i < NCOL:
    sec = SPEC[i][4]; j = i
    while j + 1 < NCOL and SPEC[j + 1][4] == sec: j += 1
    ws.cell(3, i + 1, ("■ " if "詳細" not in sec else "▼ ") + sec)
    if j > i: ws.merge_cells(start_row=3, start_column=i + 1, end_row=3, end_column=j + 1)
    for k in range(i, j + 1):
        cc = ws.cell(3, k + 1); cc.fill = fill(sec_color[sec]); cc.font = f(9, True, "FFFFFF"); cc.alignment = CENTER
    i = j + 1

for i, (key, head, w, kind, sec, dvk, nf, note) in enumerate(SPEC, start=1):
    c = ws.cell(4, i, head)
    c.alignment = CENTER; c.border = BOX
    if kind in ("calc", "sys"):
        c.fill = fill(GRAY_H); c.font = f(9, True, "FFFFFF")
    elif kind == "dv":
        c.fill = fill("DDEBF7"); c.font = f(9, True, NAVY)
    else:
        c.fill = fill("D6DCE4" if "詳細" in sec else "B4C6E7"); c.font = f(9, True, NAVY)
    if note:
        c.comment = Comment(note, "台帳"); c.comment.width = 260; c.comment.height = 90
    ws.column_dimensions[CL(i)].width = w
ws.row_dimensions[4].height = 42
ws.row_dimensions[3].height = 18

APPROVED = lambda r: f'OR({C["status"]}{r}="承認済",{C["status"]}{r}="条件付承認")'
CLOSED = lambda r: f'OR({C["status"]}{r}="承認済",{C["status"]}{r}="条件付承認",{C["status"]}{r}="否決・中止")'

def ledger_formula(key, r):
    A = f"$A{r}"
    c = lambda k: f"{C[k]}{r}"
    if key == "delta":
        return f'=IF({A}="","",IF(OR({c("before")}="",{c("after")}=""),"要確認",{c("after")}-{c("before")}))'
    if key == "duest":
        return (f'=IF({A}="","",IF(OR({CLOSED(r)},{c("prog")}="完了",{c("prog")}="中止"),"完了",'
                f'IF({c("due")}="","期限未設定",IF({c("due")}<TODAY(),"期限超過",IF({c("due")}-TODAY()<=3,"期限間近","期限内")))))')
    if key == "check":
        parts = [
            (f'AND({APPROVED(r)},NOT(OR(LEFT({c("form")},2)="書面",LEFT({c("form")},4)="会議決定")))', "⚠書面承認なし"),
            (f'AND({APPROVED(r)},{c("ev")}="")', "⚠承認証跡ID未登録"),
            (f'AND({APPROVED(r)},{c("judge")}="")', "⚠最終判断者未記入"),
            (f'AND({c("status")}="条件付承認",{c("cond")}="")', "⚠承認条件未記入"),
            (f'AND({c("prog")}="実行中（採用・配置）",NOT({APPROVED(r)}))', "⚠未承認で実行中"),
            (f'AND({c("prog")}="実行中（採用・配置）",OR({c("conf")}="低",{c("conf")}="未確認"))', "⚠低確度で実行中"),
            (f'AND({c("premchg")}="有",{c("recalc")}<>"済")', "⚠人数再算出要"),
            (f'{c("reapp")}="要"', "⚠再承認要"),
            (f'OR({c("mail")}="要確認",{c("mail")}="下書き・案（未送信）")', "⚠メール送信未確認"),
            (f'AND(OR({c("status")}="経営判断待ち",{c("status")}="回答待ち（確認中）"),{c("due")}="")', "⚠回答期限未設定"),
            (f'OR({c("before")}="",{c("after")}="")', "⚠必要人数要確認"),
            (f'{c("askto")}=""', "⚠判断依頼先未設定"),
        ]
        body = "&".join(f'IF({cond},"{msg} ","")' for cond, msg in parts)
        return f'=IF({A}="","",IF(({body})="","OK",TRIM({body})))'
    if key == "evlink":
        m = f'MATCH({c("ev")},{q(S_EV)}!$A:$A,0)'
        return (f'=IF(OR({A}="",{c("ev")}=""),"",IF(ISNA({m}),"保管枠なし",'
                f'HYPERLINK("#{q(S_EV)}!A"&{m},"▶ 証跡を表示")))')
    if key == "hcnt":
        return f'=IF({A}="","",COUNTIF({q(S_HIST)}!$B$5:$B$1004,{A}))'
    if key == "mcnt":
        return f'=IF({A}="","",COUNTIF({q(S_MAIL)}!$B$5:$B$1004,{A}))'
    if key == "hlast":
        return (f'=IF({A}="","",IF(COUNTIF({q(S_HIST)}!$B$5:$B$1004,{A})=0,"",'
                f'_xlfn.MAXIFS({q(S_HIST)}!$D$5:$D$1004,{q(S_HIST)}!$B$5:$B$1004,{A})))')
    if key == "flag":
        return (f'=IF({A}="",0,IF(OR({c("duest")}="期限超過",AND({c("risk")}="高",NOT({CLOSED(r)})),'
                f'{c("status")}="未承認",{c("status")}="経営判断待ち",{c("status")}="口頭了承（書面未取得）",'
                f'{c("status")}="再承認要（前提変更）"),1,0))')
    if key == "flagno":
        return f'=IF({c("flag")}=1,SUM(${C["flag"]}${R0}:{C["flag"]}{r}),"")'

for r in range(R0, RL + 1):
    for i, (key, head, w, kind, sec, dvk, nf, note) in enumerate(SPEC, start=1):
        cell = ws.cell(r, i)
        cell.border = BOX
        cell.font = f(9)
        cell.alignment = Alignment(vertical="top", wrap_text=True,
                                   horizontal="center" if w <= 11 else None)
        if kind in ("calc", "sys"):
            cell.value = ledger_formula(key, r)
            cell.fill = fill(CALC_BG)
            if key == "evlink": cell.font = f(9, color="0563C1", u="single")
        if nf: cell.number_format = nf

for i, s in enumerate(SPEC, start=1):
    if s[3] == "dv":
        dv(ws, s[5], f"{CL(i)}{R0}:{CL(i)}{RL}")
num = DataValidation(type="whole", operator="between", formula1="0", formula2="9999", allow_blank=True)
num.error = "0以上の整数を入力してください（不明な場合は空欄）。"; num.showErrorMessage = True
ws.add_data_validation(num); num.add(f"{C['before']}{R0}:{C['after']}{RL}")

rng = lambda k: f"{C[k]}{R0}:{C[k]}{RL}"
cf_text(ws, rng("status"), f"${C['status']}{R0}", [(ST_RED, *RED), (ST_YEL, *YEL), (ST_GRN, *GRN), (["否決・中止"], *GRY)])
cf_text(ws, rng("duest"), f"{C['duest']}{R0}", [(["期限超過"], *RED), (["期限間近", "期限未設定"], *YEL), (["完了"], *GRN)])
cf_text(ws, rng("risk"), f"{C['risk']}{R0}", [(["高"], *RED), (["中"], *YEL), (["低"], *GRN)])
cf_text(ws, rng("conf"), f"{C['conf']}{R0}", [(["確定"], *GRN), (["低", "未確認"], *RED), (["中"], *YEL)])
cf_text(ws, rng("prog"), f"{C['prog']}{R0}", [(["完了"], *GRN), (["保留", "情報収集中", "算出中", "判断依頼準備中", "判断依頼中"], *YEL), (["中止"], *GRY)])
cf_text(ws, rng("form"), f"{C['form']}{R0}", [(["口頭（書面未取得）", "未回答"], *RED), (["書面（メール回答）", "書面（稟議・決裁書）", "会議決定（議事録あり）"], *GRN)])
cf_text(ws, rng("check"), f"{C['check']}{R0}", [('LEFT({c},1)="⚠"', *RED), ('{c}="OK"', *GRN)])
cf_text(ws, rng("delta"), f"{C['delta']}{R0}", [('{c}="要確認"', *YEL)])
cf_text(ws, rng("mail"), f"{C['mail']}{R0}", [(["要確認", "下書き・案（未送信）"], *YEL), (["送信済（原本確認済）"], *GRN)])
cf_text(ws, rng("align"), f"{C['align']}{R0}", [(["相違あり"], *RED), (["未確認"], *YEL), (["一致"], *GRN)])
cf_text(ws, rng("reapp"), f"{C['reapp']}{R0}", [(["要"], *RED), (["済"], *GRN)])
cf_text(ws, rng("recalc"), f"{C['recalc']}{R0}", [(["要"], *RED), (["済"], *GRN)])
# ID cell red if overdue or high risk & open
ws.conditional_formatting.add(f"A{R0}:B{RL}", FormulaRule(
    formula=[f'AND($A{R0}<>"",OR(${C["duest"]}{R0}="期限超過",AND(${C["risk"]}{R0}="高",NOT(OR(${C["status"]}{R0}="承認済",${C["status"]}{R0}="条件付承認",${C["status"]}{R0}="否決・中止")))))'],
    fill=fill("FCE4E4"), font=Font(name=FONT, bold=True, color=RED_T)))

ws.freeze_panes = "C5"
ws.auto_filter.ref = f"A4:{CL(NCOL)}{RL}"
ws.column_dimensions.group(CL(DETAIL_START), CL(DETAIL_END), outline_level=1, hidden=False)
ws.sheet_properties.outlinePr.summaryRight = False

# ------------------------------------------------------------------ history
H0, HL = 5, 1004
HSPEC = [
 ("hid", "履歴ID", 10, "in", None, None), ("cid", "案件ID", 14, "in", None, None),
 ("cname", "案件名（自動）", 28, "calc", None, None), ("dt", "更新日時", 15, "in", None, "yyyy/mm/dd hh:mm"),
 ("who", "更新者", 12, "in", None, None), ("kind", "変更区分", 12, "dv", "chg", None),
 ("bf", "変更前の情報", 30, "in", None, None), ("af", "変更後の情報", 30, "in", None, None),
 ("why", "変更理由", 26, "in", None, None), ("nb", "変更前の必要人数", 9, "in", None, "#,##0"),
 ("na", "変更後の必要人数", 9, "in", None, "#,##0"), ("nd", "人数差（自動）", 8, "calc", None, '+#,##0;-#,##0;0'),
 ("cost", "費用への影響", 24, "in", None, None), ("jdg", "判断者", 12, "in", None, None),
 ("dec", "判断内容", 28, "in", None, None), ("form", "承認形態", 15, "dv", "form", None),
 ("adate", "承認日", 11, "in", None, "yyyy/mm/dd"), ("reapp", "再承認の要否", 9, "dv", "need", None),
 ("ev", "関連証跡ID", 11, "in", None, None), ("evl", "証跡リンク（自動）", 12, "calc", None, None),
 ("back", "台帳へ（自動）", 10, "calc", None, None), ("key", "案件別連番キー", 12, "sys", None, None),
 ("seq", "記録No", 6, "sys", None, "0"),
]
HC = {s[0]: CL(i + 1) for i, s in enumerate(HSPEC)}

def table_sheet(ws, title, sub, spec, cols, r0, rl, formula_fn, freeze):
    ws["A1"] = title; ws["A1"].font = f(15, True, NAVY)
    ws["A2"] = sub; ws["A2"].font = f(9, color=GRAY_H)
    for i, (key, head, w, kind, dvk, nf) in enumerate(spec, start=1):
        c = ws.cell(4, i, head); c.alignment = CENTER; c.border = BOX
        if kind in ("calc", "sys"): c.fill = fill(GRAY_H); c.font = f(9, True, "FFFFFF")
        elif kind == "dv": c.fill = fill("DDEBF7"); c.font = f(9, True, NAVY)
        else: c.fill = fill("B4C6E7"); c.font = f(9, True, NAVY)
        ws.column_dimensions[CL(i)].width = w
    ws.row_dimensions[4].height = 36
    for r in range(r0, rl + 1):
        for i, (key, head, w, kind, dvk, nf) in enumerate(spec, start=1):
            cell = ws.cell(r, i); cell.border = BOX; cell.font = f(9)
            cell.alignment = Alignment(vertical="top", wrap_text=True, horizontal="center" if w <= 11 else None)
            if kind in ("calc", "sys"):
                cell.value = formula_fn(key, r); cell.fill = fill(CALC_BG)
                if key in ("evl", "back", "shot"): cell.font = f(9, color="0563C1", u="single")
            if nf: cell.number_format = nf
    for i, s in enumerate(spec, start=1):
        if s[3] == "dv": dv(ws, s[4], f"{CL(i)}{r0}:{CL(i)}{rl}")
    ws.freeze_panes = freeze
    ws.auto_filter.ref = f"A4:{CL(len(spec))}{rl}"

def back_link(idcell, label="◀ 台帳へ"):
    m = f'MATCH({idcell},{q(S_LED)}!$A:$A,0)'
    return f'=IF({idcell}="","",IF(ISNA({m}),"案件ID不一致",HYPERLINK("#{q(S_LED)}!A"&{m},"{label}")))'

def ev_link(idcell, label="▶ 証跡を表示"):
    m = f'MATCH({idcell},{q(S_EV)}!$A:$A,0)'
    return f'=IF({idcell}="","",IF(ISNA({m}),"保管枠なし",HYPERLINK("#{q(S_EV)}!A"&{m},"{label}")))'

def lookup_name(idcell):
    return f'=IF({idcell}="","",IFERROR(INDEX({q(S_LED)}!$B:$B,MATCH({idcell},{q(S_LED)}!$A:$A,0)),"⚠案件ID未登録"))'

def h_formula(key, r):
    c = lambda k: f"{HC[k]}{r}"
    if key == "cname": return lookup_name(c("cid"))
    if key == "nd": return f'=IF(OR({c("nb")}="",{c("na")}=""),"",{c("na")}-{c("nb")})'
    if key == "evl": return ev_link(c("ev"))
    if key == "back": return back_link(c("cid"))
    if key == "key": return f'=IF({c("cid")}="","",{c("cid")}&"#"&COUNTIF(${HC["cid"]}${H0}:{c("cid")},{c("cid")}))'
    if key == "seq": return f'=IF({c("cid")}="","",COUNTIF(${HC["cid"]}${H0}:{c("cid")},"?*"))'

table_sheet(ws_h, "③ 意思決定・変更履歴（追記専用：過去の行は修正・削除しない）",
            "前提条件・必要人数・判断内容が変わるたびに最下行へ1行追加します。誤記は訂正行を追加して記録（元の行は残す）。"
            "台帳②は常に最新状態、③は経緯の証拠として使い分けます。",
            HSPEC, HC, H0, HL, h_formula, "C5")
cf_text(ws_h, f"{HC['form']}{H0}:{HC['form']}{HL}", f"{HC['form']}{H0}",
        [(["口頭（書面未取得）", "未回答"], *RED), (["書面（メール回答）", "書面（稟議・決裁書）", "会議決定（議事録あり）"], *GRN)])
cf_text(ws_h, f"{HC['reapp']}{H0}:{HC['reapp']}{HL}", f"{HC['reapp']}{H0}", [(["要"], *RED), (["済"], *GRN)])

# ------------------------------------------------------------------ mail
M0, ML = 5, 1004
MSPEC = [
 ("eid", "メール証跡ID", 11, "in", None, None), ("cid", "関連案件ID", 14, "in", None, None),
 ("cname", "案件名（自動）", 26, "calc", None, None), ("dt", "送受信日時", 15, "in", None, "yyyy/mm/dd hh:mm"),
 ("dir", "送信・受信区分", 14, "dv", "mailtype", None), ("etype", "証跡種別", 14, "dv", "evtype", None),
 ("from", "発信者", 14, "in", None, None), ("to", "TO", 18, "in", None, None),
 ("cc", "CC（承認者ではない）", 18, "in", None, None), ("subj", "件名", 30, "in", None, None),
 ("sum", "メールの要旨", 34, "in", None, None), ("ask", "確認事項", 28, "in", None, None),
 ("ans", "回答内容", 28, "in", None, None), ("reply", "回答の有無", 12, "dv", "reply", None),
 ("orig", "原本確認状況", 13, "dv", "orig", None), ("url", "メール原本URL", 22, "in", None, None),
 ("att", "添付資料保存先", 20, "in", None, None), ("shot", "スクリーンショットへのリンク（自動）", 14, "calc", None, None),
 ("back", "台帳へ（自動）", 10, "calc", None, None), ("reg", "登録者", 11, "in", None, None),
 ("note", "備考", 24, "in", None, None), ("key", "案件別連番キー", 12, "sys", None, None),
]
MC = {s[0]: CL(i + 1) for i, s in enumerate(MSPEC)}
def m_formula(key, r):
    c = lambda k: f"{MC[k]}{r}"
    if key == "cname": return lookup_name(c("cid"))
    if key == "shot": return ev_link(c("eid"), "▶ スクショを表示")
    if key == "back": return back_link(c("cid"))
    if key == "key": return f'=IF({c("cid")}="","",{c("cid")}&"#"&COUNTIF(${MC["cid"]}${M0}:{c("cid")},{c("cid")}))'
table_sheet(ws_m, "④ メール送受信履歴（案件関連メールの一元管理）",
            "証跡IDは EV-0001 形式で採番し、⑤証跡保管の枠IDと一致させます。下書き・案は区分『下書き・案（未送信）』で登録し、送信済と区別。"
            "CCに入っていること・未回答は承認ではありません（承認は『証跡種別＝承認・判断回答』かつ回答ありのもの）。",
            MSPEC, MC, M0, ML, m_formula, "B5")
cf_text(ws_m, f"{MC['dir']}{M0}:{MC['dir']}{ML}", f"{MC['dir']}{M0}", [(["下書き・案（未送信）", "送信状況要確認"], *YEL), (["送信", "受信"], *GRN)])
cf_text(ws_m, f"{MC['reply']}{M0}:{MC['reply']}{ML}", f"{MC['reply']}{M0}", [(["未回答"], *RED), (["回答あり"], *GRN)])
cf_text(ws_m, f"{MC['orig']}{M0}:{MC['orig']}{ML}", f"{MC['orig']}{M0}", [(["未確認"], *YEL), (["原本確認済"], *GRN)])
cf_text(ws_m, f"{MC['etype']}{M0}:{MC['etype']}{ML}", f"{MC['etype']}{M0}", [(["承認・判断回答"], *GRN)])

# ------------------------------------------------------------------ evidence storage
ws = ws_e
ws["A1"] = "⑤ メール証跡・スクリーンショット保管"; ws["A1"].font = f(15, True, NAVY)
ws["A2"] = ("各枠のID（A列）は④メール履歴の証跡IDと一致させます。枠内にメールのスクリーンショットを貼り付けてください（Ctrl+V → 枠に合わせてサイズ調整）。"
            "メール原本URLが取得できない場合も、この枠が社内証跡になります。枠が足りない場合は最終枠（28行分）をコピーして下に貼り付け、A列のIDを変更してください。")
ws["A2"].font = f(9, color=GRAY_H); ws["A2"].alignment = WRAP
ws.merge_cells("A2:L2"); ws.row_dimensions[2].height = 40
ws.column_dimensions["A"].width = 13
for cc in "BCDEFGHIJKL": ws.column_dimensions[cc].width = 11
ws["A3"] = "▲ 台帳トップへ"; ws["A3"].hyperlink = f"#{q(S_LED)}!A1"; ws["A3"].font = f(9, color="0563C1", u="single")
ws["C3"] = "▲ メール履歴へ"; ws["C3"].hyperlink = f"#{q(S_MAIL)}!A1"; ws["C3"].font = f(9, color="0563C1", u="single")
NBLK, BH, B0 = 40, 28, 5
def mlook(idc, key):
    m = f'MATCH({idc},{q(S_MAIL)}!$A:$A,0)'
    col = MC[key]
    return f'=IF(ISNA({m}),"",IF(INDEX({q(S_MAIL)}!${col}:${col},{m})="","",INDEX({q(S_MAIL)}!${col}:${col},{m})))'
for b in range(NBLK):
    r = B0 + b * BH
    eid = f"EV-{b + 1:04d}"
    a = ws.cell(r, 1, eid); a.font = f(11, True, "FFFFFF"); a.fill = fill(NAVY); a.alignment = CENTER
    ws.cell(r, 2, f'=IF(ISNA(MATCH($A{r},{q(S_MAIL)}!$A:$A,0)),"件名：（未使用枠／④メール履歴に未登録）","件名："&{mlook(f"$A{r}", "subj")[1:]})').font = f(10, True, "FFFFFF")
    ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=12)
    for k in range(2, 13): ws.cell(r, k).fill = fill(NAVY2)
    ws.row_dimensions[r].height = 22
    rows = [
        [("関連案件ID", mlook(f"$A{r}", "cid")), ("送受信日時", mlook(f"$A{r}", "dt")), ("区分", mlook(f"$A{r}", "dir"))],
        [("発信者", mlook(f"$A{r}", "from")), ("TO", mlook(f"$A{r}", "to")), ("CC", mlook(f"$A{r}", "cc"))],
        [("証跡種別", mlook(f"$A{r}", "etype")), ("回答の有無", mlook(f"$A{r}", "reply")), ("原本確認", mlook(f"$A{r}", "orig"))],
    ]
    for k, row in enumerate(rows, start=1):
        rr = r + k
        for j, (lab, fm) in enumerate(row):
            lc = 2 + j * 4
            l = ws.cell(rr, lc, lab); l.font = f(9, True, NAVY); l.fill = fill("D9E1F2"); l.border = BOX
            v = ws.cell(rr, lc + 1, fm); v.font = f(9); v.border = BOX
            ws.merge_cells(start_row=rr, start_column=lc + 1, end_row=rr, end_column=lc + 3)
            if lab == "送受信日時": v.number_format = "yyyy/mm/dd hh:mm"
            v.alignment = Alignment(vertical="center", shrink_to_fit=True)
    rr = r + 4
    mm = f'MATCH($A{r},{q(S_MAIL)}!$A:$A,0)'
    ws.cell(rr, 2, f'=IF(ISNA({mm}),"",HYPERLINK("#{q(S_MAIL)}!A"&{mm},"◀ メール履歴へ戻る"))').font = f(9, True, "0563C1", u="single")
    cidref = f"$C${r + 1}"
    lm = f'MATCH({cidref},{q(S_LED)}!$A:$A,0)'
    ws.cell(rr, 5, f'=IF(ISNA({lm}),"",HYPERLINK("#{q(S_LED)}!A"&{lm},"◀ 意思決定台帳へ戻る"))').font = f(9, True, "0563C1", u="single")
    t = ws.cell(rr, 8, "▲ 先頭へ"); t.hyperlink = f"#{q(S_EV)}!A1"; t.font = f(9, color="0563C1", u="single")
    ws.cell(rr, 10, "貼付者・貼付日：").font = f(9, color=GRAY_H)
    p = ws.cell(rr, 12); p.border = Border(bottom=thin)
    fr0, fr1 = r + 5, r + BH - 2
    ws.merge_cells(start_row=fr0, start_column=2, end_row=fr1, end_column=12)
    fc = ws.cell(fr0, 2, "［スクリーンショット貼付枠］\nここにメール画面のスクリーンショットを貼り付けてください")
    fc.font = f(10, color="A6A6A6"); fc.alignment = CENTER; fc.fill = fill("F7F9FC")
    med = Side(style="medium", color="8EA9DB")
    for rr2 in range(fr0, fr1 + 1):
        for cc2 in range(2, 13):
            ws.cell(rr2, cc2).border = Border(left=med if cc2 == 2 else None, right=med if cc2 == 12 else None,
                                              top=med if rr2 == fr0 else None, bottom=med if rr2 == fr1 else None)
ws.freeze_panes = "A4"

# ------------------------------------------------------------------ sample data (HND case)
D = dt.date
L = ws_l
hnd = {
 "id": "HND-2026-001",
 "name": "MM ICN増便（2027年夏ダイヤ）に伴うHND人員確保（33名・1月から段階的確保）",
 "site": "HND", "airline": "MM", "cat": "増便", "risk": "高", "conf": "中",
 "status": "未承認", "form": "該当なし（未依頼）", "prog": "判断依頼準備中",
 "before": None, "after": 33, "start": D(2027, 1, 1),
 "ask": "ICN増便の正式決定前であっても、HNDの必要人員を33名と設定し、2027年1月から段階的に人員確保を進めてよいか。",
 "askto": "岩佐専務、山村部長",
 "next": "①判断依頼メールの送信有無を確認（未送信なら送信し④に登録）\n②営業（結城さん）へ増便確度・正式決定時期を確認\n③変更前（現行）必要人数の確認\n④人件費影響の試算\n⑤回答期限の設定",
 "owner": "人材採用戦略部", "ev": "EV-0001",
 "created": D(2026, 12, 16), "updated": D(2026, 12, 16),
 "provider": "吉元支店長", "source": "吉元支店長からの情報提供（伝達手段・情報入手日は要確認。記録日2026/12/16）",
 "premise": "2027年3月の夏季スケジュールからMMのICN便が増便となる見込み。ANAASも準備を進めている。正式決定時期は不明。",
 "basis": "増便後の必要人員（吉元支店長提示）：支店長1名／現場管理職2名／HA REP1名／現場ライン（資格者）29名＝合計33名。\n※算出前提（便数・人時）の確認要。",
 "cost": "未試算（要試算：増員分の人件費、及び増便取りやめ時の余剰人件費）",
 "risk_do": "増便が取りやめとなった場合の余剰人員及び人件費の発生。",
 "risk_not": "増便が決定した場合に、必要な資格者数を確保できない可能性（教育・資格取得期間を要するため）。",
 "v_site": "吉元支店長：ANAASも準備を進めており増便の確度は高い。教育・資格取得期間を考慮すると2027年1月から段階的に増員が必要。",
 "v_sales": "未確認（確認先：結城さん）", "v_mgmt": "未確認", "v_hr": "（要記入：部としての推奨案）",
 "align": "未確認", "share": "鳥越社長（経営情報共有。承認者ではない）",
 "premchg": "無", "recalc": "—", "reapp": "不要", "mail": "要確認",
 "note": "情報確度：現場見解は「高」だが、営業確認前・正式決定時期不明のため台帳上は「中」で登録。営業確認後に見直し、③に履歴を追加する。",
}
for key, v in hnd.items():
    if v is None: continue
    L[f"{C[key]}{R0}"] = v
L.row_dimensions[R0].height = 120

hrow = {"hid": "H-0001", "cid": "HND-2026-001", "dt": dt.datetime(2026, 12, 16, 0, 0), "who": "人材採用戦略部",
        "kind": "新規登録", "bf": "（新規）",
        "af": "MM ICN増便見込み（2027年夏ダイヤ）に伴い、HND必要人員を33名（支店長1／現場管理職2／HA REP1／現場ライン資格者29）として登録。正式決定時期は不明。",
        "why": "吉元支店長からの情報提供。教育・資格取得期間を考慮し1月から段階的確保が必要との現場見解。",
        "na": 33, "cost": "未試算", "dec": "（判断なし：経営判断依頼前）", "form": "該当なし（未依頼）", "reapp": "—", "ev": "EV-0001"}
for key, v in hrow.items(): ws_h[f"{HC[key]}{H0}"] = v
ws_h.row_dimensions[H0].height = 75

mrow = {"eid": "EV-0001", "cid": "HND-2026-001", "dir": "送信状況要確認", "etype": "判断依頼",
        "from": "人材採用戦略部", "to": "岩佐専務、山村部長", "cc": "鳥越社長（情報共有）",
        "subj": "（要確認）HND MM ICN増便に伴う人員確保（33名）先行着手のご判断依頼",
        "sum": "ICN増便の正式決定前であっても、HNDの必要人員を33名と設定し、2027年1月から段階的に人員確保を進めてよいかの判断依頼。",
        "ask": "正式決定前に33名を前提とした段階的確保（1月開始）を進めてよいか。", "reply": "未回答", "orig": "未確認",
        "reg": "人材採用戦略部",
        "note": "送信済か未確認（件名・日時は送信実績確認後に修正）。送信済なら区分を『送信』に変更し原本確認・スクショ保管。未送信なら『下書き・案（未送信）』とする。"}
for key, v in mrow.items(): ws_m[f"{MC[key]}{M0}"] = v
ws_m.row_dimensions[M0].height = 75

# ------------------------------------------------------------------ dashboard
ws = ws_d
ws.column_dimensions["A"].width = 2
for k in range(2, 16): ws.column_dimensions[CL(k)].width = 12.5
ws["B1"] = "人員戦略・意思決定ダッシュボード"; ws["B1"].font = f(18, True, NAVY)
ws["B2"] = "基準日："; ws["B2"].font = f(10, True, GRAY_H)
ws["C2"] = "=TODAY()"; ws["C2"].number_format = "yyyy/mm/dd"; ws["C2"].font = f(10, True, GRAY_H)
ws["E2"] = "※全数値は②意思決定台帳から自動集計（入力不要）。『未承認』には口頭了承・情報共有のみ・未回答も含みます。"
ws["E2"].font = f(9, color=GRAY_H)
for k in range(2, 15): ws.cell(3, k).border = Border(top=Side(style="medium", color=NAVY))

IDR = LR("id"); ST = LR("status")
def cnt_status(vals, extra=""):
    return "+".join(f'COUNTIFS({ST},"{v}"{extra})' for v in vals)
total = f'COUNTIF({IDR},"?*")'
unappr = f'{total}-({cnt_status(["承認済", "条件付承認", "否決・中止"])})'
TILES = [
    ("総案件数", f"={total}", NAVY, "登録済み案件", None),
    ("経営判断待ち", f'=COUNTIF({ST},"経営判断待ち")', "BF8F00", "書面依頼済・回答待ち", "Y"),
    ("未承認案件", f"={unappr}", "C00000", "承認済・条件付承認・中止以外", "R"),
    ("回答待ち（確認中）", f'=COUNTIF({ST},"回答待ち（確認中）")', "BF8F00", "部門への事実確認待ち", "Y"),
    ("期限超過", f'=COUNTIF({LR("duest")},"期限超過")', "C00000", "回答期限を過ぎた未完了案件", "R"),
    ("承認済み", f'={cnt_status(["承認済", "条件付承認"])}', "548235", "書面承認（条件付含む）", "G"),
    ("高リスク（未完了）", f'=COUNTIFS({LR("risk")},"高")-({cnt_status(["承認済", "条件付承認", "否決・中止"], "," + LR("risk") + ",\"高\"")})', "C00000", "リスク高かつ未完了", "R"),
    ("⚠ ルールチェック該当", f'=COUNTIF({LR("check")},"⚠*")', "C00000", "書面承認なし・再承認要 等", "R"),
]
for t, (lab, fm, colr, sub, cf) in enumerate(TILES):
    row0 = 5 if t < 4 else 10
    c0 = 2 + (t % 4) * 3
    ws.merge_cells(start_row=row0, start_column=c0, end_row=row0, end_column=c0 + 2)
    ws.merge_cells(start_row=row0 + 1, start_column=c0, end_row=row0 + 2, end_column=c0 + 2)
    ws.merge_cells(start_row=row0 + 3, start_column=c0, end_row=row0 + 3, end_column=c0 + 2)
    h = ws.cell(row0, c0, lab); h.font = f(10, True, "FFFFFF"); h.alignment = CENTER
    v = ws.cell(row0 + 1, c0, fm); v.font = f(26, True, colr); v.alignment = CENTER; v.number_format = '#,##0"件"'
    s = ws.cell(row0 + 3, c0, sub); s.font = f(8, color=GRAY_H); s.alignment = CENTER
    for rr in range(row0, row0 + 4):
        for cc in range(c0, c0 + 3):
            ws.cell(rr, cc).fill = fill(colr if rr == row0 else "FFFFFF")
            ws.cell(rr, cc).border = Border(left=Side(style="thin", color=colr) if cc == c0 else None,
                                            right=Side(style="thin", color=colr) if cc == c0 + 2 else None,
                                            bottom=Side(style="thin", color=colr) if rr == row0 + 3 else None)
    if cf:
        fc, tc = {"R": RED, "Y": YEL, "G": GRN}[cf]
        a = f"{CL(c0)}{row0 + 1}"
        ws.conditional_formatting.add(a, FormulaRule(formula=[f"{a}>0"], fill=fill(fc)))
    ws.row_dimensions[row0 + 1].height = 24; ws.row_dimensions[row0 + 2].height = 24

def sec_title(r, c, text, span):
    ws.cell(r, c, text).font = f(12, True, NAVY)
    for k in range(c, c + span): ws.cell(r, k).border = Border(bottom=Side(style="medium", color=NAVY))

def hdr(r, c, text):
    x = ws.cell(r, c, text); x.font = f(9, True, "FFFFFF"); x.fill = fill(NAVY); x.alignment = CENTER; x.border = BOX

# site table
r = 15
sec_title(r, 2, "■ 拠点別 案件状況", 10)
heads = ["拠点", "案件数", "未承認", "経営判断待ち", "回答待ち", "期限超過", "承認済み", "高リスク未完了", "人員増減計（算出済分）"]
for j, h in enumerate(heads): hdr(r + 1, 2 + j, h)
ws.row_dimensions[r + 1].height = 30
SITE = LR("site")
for i in range(8):
    rr = r + 2 + i
    s = ws.cell(rr, 2, f"={q(S_MST)}!$A${MROW0 + i}"); s.font = f(10, True, NAVY); s.alignment = CENTER
    x = f"$B{rr}"
    fs = [
        f'=COUNTIFS({SITE},{x},{IDR},"?*")',
        f'=COUNTIFS({SITE},{x},{IDR},"?*")-(' + "+".join(f'COUNTIFS({SITE},{x},{ST},"{v}")' for v in ["承認済", "条件付承認", "否決・中止"]) + ")",
        f'=COUNTIFS({SITE},{x},{ST},"経営判断待ち")',
        f'=COUNTIFS({SITE},{x},{ST},"回答待ち（確認中）")',
        f'=COUNTIFS({SITE},{x},{LR("duest")},"期限超過")',
        f'=' + "+".join(f'COUNTIFS({SITE},{x},{ST},"{v}")' for v in ["承認済", "条件付承認"]),
        f'=COUNTIFS({SITE},{x},{LR("risk")},"高")-(' + "+".join(f'COUNTIFS({SITE},{x},{LR("risk")},"高",{ST},"{v}")' for v in ["承認済", "条件付承認", "否決・中止"]) + ")",
        f'=SUMIFS({LR("delta")},{SITE},{x})',
    ]
    for j, fm in enumerate(fs):
        c = ws.cell(rr, 3 + j, fm); c.alignment = CENTER; c.font = f(10)
        c.number_format = '+#,##0;-#,##0;"-"' if j == 7 else '#,##0;-#,##0;"-"'
    for k in range(2, 11):
        ws.cell(rr, k).border = BOX
        if i % 2: ws.cell(rr, k).fill = fill("F2F2F2")
rt = r + 10
ws.cell(rt, 2, "合計").font = f(10, True, "FFFFFF")
for k in range(2, 11):
    c = ws.cell(rt, k); c.fill = fill(NAVY2); c.border = BOX; c.alignment = CENTER
    if k > 2:
        c.value = f"=SUM({CL(k)}{r + 2}:{CL(k)}{r + 9})"; c.font = f(10, True, "FFFFFF")
        c.number_format = '+#,##0;-#,##0;"-"' if k == 10 else '#,##0;-#,##0;"-"'
for col_i, colr in ((4, RED), (5, YEL), (6, YEL), (7, RED), (8, GRN), (9, RED)):
    a = f"{CL(col_i)}{r + 2}:{CL(col_i)}{r + 9}"
    ws.conditional_formatting.add(a, FormulaRule(formula=[f"{CL(col_i)}{r + 2}>0"], fill=fill(colr[0]), font=Font(name=FONT, bold=True, color=colr[1])))

# status table (right)
sec_title(r, 12, "■ 承認状況別", 3)
hdr(r + 1, 12, "承認状況"); hdr(r + 1, 14, "件数")
ws.merge_cells(start_row=r + 1, start_column=12, end_row=r + 1, end_column=13)
for i, v in enumerate(LST["status"][1]):
    rr = r + 2 + i
    ws.merge_cells(start_row=rr, start_column=12, end_row=rr, end_column=13)
    a = ws.cell(rr, 12, f"={q(S_MST)}!${LST['status'][0]}${MROW0 + i}"); a.font = f(9); a.border = BOX
    ws.cell(rr, 13).border = BOX
    b = ws.cell(rr, 14, f'=COUNTIF({ST},L{rr})'); b.alignment = CENTER; b.border = BOX; b.font = f(10, True)
    colr = RED if v in ST_RED else YEL if v in ST_YEL else GRN if v in ST_GRN else GRY
    a.fill = fill(colr[0]); a.font = f(9, True, colr[1])

# confidence x approval matrix
r2 = 28
sec_title(r2, 2, "■ 情報確度 × 承認状況（確度と承認は別管理）", 6)
for j, h in enumerate(["情報確度", "承認済(条件付含)", "判断・回答待ち", "未承認・その他", "中止", "計"]): hdr(r2 + 1, 2 + j, h)
ws.row_dimensions[r2 + 1].height = 30
CF_ = LR("conf")
for i in range(5):
    rr = r2 + 2 + i
    a = ws.cell(rr, 2, f"={q(S_MST)}!${LST['conf'][0]}${MROW0 + i}"); a.alignment = CENTER; a.font = f(10, True, NAVY)
    x = f"$B{rr}"
    ok = "+".join(f'COUNTIFS({CF_},{x},{ST},"{v}")' for v in ["承認済", "条件付承認"])
    wt = "+".join(f'COUNTIFS({CF_},{x},{ST},"{v}")' for v in ["経営判断待ち", "回答待ち（確認中）"])
    ng = f'COUNTIFS({CF_},{x},{ST},"否決・中止")'
    tot = f'COUNTIFS({CF_},{x},{IDR},"?*")'
    vals = [f"={ok}", f"={wt}", f"={tot}-({ok})-({wt})-{ng}", f"={ng}", f"={tot}"]
    for j, fm in enumerate(vals):
        c = ws.cell(rr, 3 + j, fm); c.alignment = CENTER; c.number_format = '#,##0;-#,##0;"-"'
    for k in range(2, 8): ws.cell(rr, k).border = BOX
ws.cell(r2 + 7, 2, "例：確度「高」でも承認がなければ採用着手不可。確度「中」でも書面承認があれば条件付きで着手可。").font = f(8, color=GRAY_H)

# chart
ch = BarChart(); ch.type = "col"; ch.grouping = "clustered"
ch.title = "拠点別 案件数・未承認数"; ch.style = 10
data = Reference(ws, min_col=3, max_col=4, min_row=r + 1, max_row=r + 9)
cats = Reference(ws, min_col=2, min_row=r + 2, max_row=r + 9)
ch.add_data(data, titles_from_data=True); ch.set_categories(cats)
ch.series[0].graphicalProperties.solidFill = NAVY2
ch.series[1].graphicalProperties.solidFill = "C00000"
ch.height = 6.5; ch.width = 15
ch.roundedCorners = False; ch.legend.overlay = False; ch.legend.position = "b"
ch.title.overlay = False
ch.x_axis.delete = False; ch.y_axis.delete = False
ch.y_axis.majorGridlines = None; ch.y_axis.numFmt = "0"
ws.add_chart(ch, f"I{r2}")

# attention list
r3 = 43
sec_title(r3, 2, "■ 要対応案件（期限超過／高リスク未完了／未承認／経営判断待ち／口頭了承／再承認要）", 13)
cols3 = [("案件ID", 2, 2), ("拠点", 3, 3), ("案件名", 4, 6), ("承認状況", 7, 8), ("リスク", 9, 9), ("回答期限", 10, 10),
         ("期限状況", 11, 11), ("次のアクション", 12, 14)]
for lab, c0, c1 in cols3:
    hdr(r3 + 1, c0, lab)
    if c1 > c0: ws.merge_cells(start_row=r3 + 1, start_column=c0, end_row=r3 + 1, end_column=c1)
NA = 15
for k in range(1, NA + 1):
    rr = r3 + 1 + k
    m = f'MATCH({k},{LR("flagno")},0)'
    def g(key, rr=rr, m=m):
        return f'IFERROR(IF(INDEX({LR(key)},{m})="","",INDEX({LR(key)},{m})),"")'
    vals = {2: f'=IFERROR(HYPERLINK("#{q(S_LED)}!A"&({m}+{R0 - 1}),INDEX({LR("id")},{m})),"")',
            3: "=" + g("site"), 4: "=" + g("name"), 7: "=" + g("status"), 9: "=" + g("risk"),
            10: "=" + g("due"), 11: "=" + g("duest"), 12: "=" + g("next")}
    for lab, c0, c1 in cols3:
        if c1 > c0: ws.merge_cells(start_row=rr, start_column=c0, end_row=rr, end_column=c1)
        for cc in range(c0, c1 + 1): ws.cell(rr, cc).border = BOX
        c = ws.cell(rr, c0, vals[c0]); c.font = f(9); c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.cell(rr, 2).font = f(9, True, "0563C1", u="single")
    ws.cell(rr, 10).number_format = "yyyy/mm/dd"
    ws.row_dimensions[rr].height = 30
cf_text(ws, f"G{r3 + 2}:G{r3 + 1 + NA}", f"$G{r3 + 2}", [(ST_RED, *RED), (ST_YEL, *YEL), (ST_GRN, *GRN)])
cf_text(ws, f"I{r3 + 2}:I{r3 + 1 + NA}", f"$I{r3 + 2}", [(["高"], *RED), (["中"], *YEL)])
cf_text(ws, f"K{r3 + 2}:K{r3 + 1 + NA}", f"$K{r3 + 2}", [(["期限超過"], *RED), (["期限間近", "期限未設定"], *YEL)])
ws.cell(r3 + 2 + NA, 2, f"※上位{NA}件を表示（台帳の行順）。案件IDをクリックすると台帳の該当行へ移動します。").font = f(8, color=GRAY_H)

# recent decisions / history
r4 = r3 + NA + 5
sec_title(r4, 2, "■ 直近の意思決定・変更履歴（③変更履歴の最新10件）", 13)
cols4 = [("更新日時", 2, 2), ("案件ID", 3, 3), ("案件名", 4, 5), ("変更区分", 6, 6), ("変更後の情報", 7, 9),
         ("判断者", 10, 10), ("判断内容", 11, 12), ("承認形態", 13, 13), ("証跡ID", 14, 14)]
for lab, c0, c1 in cols4:
    hdr(r4 + 1, c0, lab)
    if c1 > c0: ws.merge_cells(start_row=r4 + 1, start_column=c0, end_row=r4 + 1, end_column=c1)
HSEQ = f"{q(S_HIST)}!${HC['seq']}${H0}:${HC['seq']}${HL}"
HR_ = lambda k: f"{q(S_HIST)}!${HC[k]}${H0}:${HC[k]}${HL}"
for k in range(1, 11):
    rr = r4 + 1 + k
    n = f"(MAX({HSEQ})-{k - 1})"
    m = f"MATCH({n},{HSEQ},0)"
    def g(key, m=m):
        return f'=IFERROR(IF(INDEX({HR_(key)},{m})="","",INDEX({HR_(key)},{m})),"")'
    vals = {2: g("dt"), 3: g("cid"), 4: g("cname"), 6: g("kind"), 7: g("af"), 10: g("jdg"), 11: g("dec"), 13: g("form"), 14: g("ev")}
    for lab, c0, c1 in cols4:
        if c1 > c0: ws.merge_cells(start_row=rr, start_column=c0, end_row=rr, end_column=c1)
        for cc in range(c0, c1 + 1): ws.cell(rr, cc).border = BOX
        c = ws.cell(rr, c0, vals[c0]); c.font = f(9); c.alignment = Alignment(vertical="top", wrap_text=True)
    ws.cell(rr, 2).number_format = "yyyy/mm/dd"
    ws.row_dimensions[rr].height = 42
cf_text(ws, f"M{r4 + 2}:M{r4 + 11}", f"$M{r4 + 2}", [(["口頭（書面未取得）", "未回答"], *RED), (["書面（メール回答）", "書面（稟議・決裁書）", "会議決定（議事録あり）"], *GRN)])
ws.freeze_panes = "A4"
ws.page_setup.orientation = "landscape"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_area = f"A1:O{r4 + 12}"

# ------------------------------------------------------------------ case card
ws = ws_c
ws.column_dimensions["A"].width = 2; ws.column_dimensions["B"].width = 22
for k in "CDEFGHI": ws.column_dimensions[k].width = 16
ws["B1"] = "案件カード（経営会議・個別確認用）"; ws["B1"].font = f(16, True, NAVY)
ws["B3"] = "案件IDを選択 ▶"; ws["B3"].font = f(11, True, "FFFFFF"); ws["B3"].fill = fill(NAVY); ws["B3"].alignment = CENTER
ws["C3"] = "HND-2026-001"; ws["C3"].font = f(12, True, NAVY); ws["C3"].fill = fill("FFF2CC"); ws["C3"].border = BOX
ws.merge_cells("C3:D3")
d = DataValidation(type="list", formula1=f"={q(S_LED)}!$A${R0}:$A${RL}", allow_blank=True); ws.add_data_validation(d); d.add("C3")
ws["I3"] = f'=IFERROR(MATCH($C$3,{q(S_LED)}!$A:$A,0),"")'; ws["I3"].font = f(8, color="FFFFFF")
ws["E3"] = f'=IF($I$3="","",HYPERLINK("#{q(S_LED)}!A"&$I$3,"◀ 台帳の該当行へ"))'; ws["E3"].font = f(10, True, "0563C1", u="single")
ws["G3"] = "※全項目自動表示（編集は②台帳で）"; ws["G3"].font = f(8, color=GRAY_H)
CARD = [
 ("基本情報", ["name", "site", "airline", "cat", "created", "updated"]),
 ("状況（情報確度と承認状況は別管理）", ["conf", "status", "form", "prog", "risk", "check"]),
 ("情報・前提", ["provider", "gotdate", "source", "premise"]),
 ("必要人数", ["before", "after", "delta", "basis", "start", "cost"]),
 ("リスク", ["risk_do", "risk_not"]),
 ("各部門の見解（見解≠判断）", ["v_site", "v_sales", "v_mgmt", "v_hr", "align"]),
 ("判断依頼・判断結果", ["ask", "askto", "share", "askdate", "due", "duest", "judge", "judgedate", "decision", "cond"]),
 ("再算出・再承認", ["premchg", "recalc", "reapp"]),
 ("アクション・証跡", ["next", "owner", "ev", "evlink", "mail", "url", "note"]),
]
HEAD = {s[0]: s[1] for s in SPEC}; NF = {s[0]: s[6] for s in SPEC}
rr = 5
for sec, keys in CARD:
    ws.cell(rr, 2, "■ " + sec).font = f(11, True, NAVY)
    for k in range(2, 10): ws.cell(rr, k).border = Border(bottom=Side(style="medium", color=NAVY))
    rr += 1
    for key in keys:
        lab = ws.cell(rr, 2, HEAD[key]); lab.font = f(9, True, NAVY); lab.fill = fill("D9E1F2"); lab.border = BOX
        lab.alignment = Alignment(vertical="top", wrap_text=True)
        colL = C[key]
        if key == "evlink":
            fm = f'=IF($I$3="","",IF(INDEX({q(S_LED)}!${C["ev"]}:${C["ev"]},$I$3)="","",IFERROR(HYPERLINK("#{q(S_EV)}!A"&MATCH(INDEX({q(S_LED)}!${C["ev"]}:${C["ev"]},$I$3),{q(S_EV)}!$A:$A,0),"▶ 証跡を表示"),"保管枠なし")))'
        else:
            fm = f'=IF($I$3="","",IF(INDEX({q(S_LED)}!${colL}:${colL},$I$3)="","",INDEX({q(S_LED)}!${colL}:${colL},$I$3)))'
        v = ws.cell(rr, 3, fm); v.font = f(10, key in ("status", "check", "decision"), "0563C1" if key == "evlink" else "000000")
        v.alignment = Alignment(vertical="top", wrap_text=True, horizontal="left")
        if NF[key]: v.number_format = NF[key]
        ws.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=9)
        for k in range(3, 10): ws.cell(rr, k).border = BOX
        long = key in ("name", "premise", "basis", "risk_do", "risk_not", "v_site", "v_sales", "v_mgmt", "v_hr", "ask",
                       "decision", "cond", "next", "note", "source", "cost", "check")
        ws.row_dimensions[rr].height = 48 if key in ("next", "basis", "note") else 32 if long else 18
        if key == "status": cf_text(ws, f"C{rr}", f"$C{rr}", [(ST_RED, *RED), (ST_YEL, *YEL), (ST_GRN, *GRN)])
        if key == "check": cf_text(ws, f"C{rr}", f"$C{rr}", [('LEFT({c},1)="⚠"', *RED), ('{c}="OK"', *GRN)])
        if key == "risk": cf_text(ws, f"C{rr}", f"$C{rr}", [(["高"], *RED), (["中"], *YEL), (["低"], *GRN)])
        if key == "duest": cf_text(ws, f"C{rr}", f"$C{rr}", [(["期限超過"], *RED), (["期限間近", "期限未設定"], *YEL), (["完了"], *GRN)])
        rr += 1
    rr += 1

def card_list(rr, title, sheet, cmap, keycol, fields, n=10):
    ws.cell(rr, 2, "■ " + title).font = f(11, True, NAVY)
    for k in range(2, 10): ws.cell(rr, k).border = Border(bottom=Side(style="medium", color=NAVY))
    rr += 1
    for j, (lab, key, nf) in enumerate(fields): hdr(rr, 2 + j, lab)
    ws.row_dimensions[rr].height = 28
    KR = f"{q(sheet)}!${cmap[keycol]}:${cmap[keycol]}"
    for k in range(1, n + 1):
        rr += 1
        m = f'MATCH($C$3&"#{k}",{KR},0)'
        for j, (lab, key, nf) in enumerate(fields):
            colL = cmap[key]
            if key == "_link":
                fm = f'=IFERROR(HYPERLINK("#{q(S_EV)}!A"&MATCH(INDEX({q(sheet)}!${cmap["eid"]}:${cmap["eid"]},{m}),{q(S_EV)}!$A:$A,0),"▶ 表示"),"")'
            else:
                fm = f'=IFERROR(IF(INDEX({q(sheet)}!${colL}:${colL},{m})="","",INDEX({q(sheet)}!${colL}:${colL},{m})),"")'
            c = ws.cell(rr, 2 + j, fm); c.font = f(8, color="0563C1" if key == "_link" else "000000"); c.border = BOX
            c.alignment = Alignment(vertical="top", wrap_text=True)
            if nf: c.number_format = nf
        ws.row_dimensions[rr].height = 36
    return rr + 2

MC["_link"] = None
rr = card_list(rr, "この案件の変更履歴（古い順・最大10件）", S_HIST, HC, "key",
               [("更新日時", "dt", "yyyy/mm/dd hh:mm"), ("変更区分", "kind", None), ("変更後の情報", "af", None),
                ("変更理由", "why", None), ("判断者", "jdg", None), ("判断内容", "dec", None), ("承認形態", "form", None),
                ("証跡ID", "ev", None)])
rr = card_list(rr, "この案件の関連メール（古い順・最大10件）", S_MAIL, MC, "key",
               [("証跡ID", "eid", None), ("送受信日時", "dt", "yyyy/mm/dd hh:mm"), ("区分", "dir", None),
                ("種別", "etype", None), ("件名", "subj", None), ("発信者", "from", None), ("回答の有無", "reply", None),
                ("スクショ", "_link", None)])
ws.page_setup.orientation = "portrait"; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True

# ------------------------------------------------------------------ guide
ws = ws_g
ws.column_dimensions["A"].width = 2; ws.column_dimensions["B"].width = 24; ws.column_dimensions["C"].width = 100
ws["B1"] = "人員戦略・意思決定管理台帳　使い方"; ws["B1"].font = f(18, True, NAVY)
ws["B2"] = "目的：新規受託・増便・減便等に伴う人員判断について、『誰が・いつ・何を根拠に・どの形式で』判断したかを記録し、後から客観的に検証できるようにする。"
ws["B2"].font = f(10, color=GRAY_H)
r = 4
def gsec(t):
    global r
    ws.cell(r, 2, t).font = f(12, True, "FFFFFF")
    for k in (2, 3): ws.cell(r, k).fill = fill(NAVY)
    r += 1
def grow(a, b, link=None, fillc=None):
    global r
    x = ws.cell(r, 2, a); x.font = f(10, True, NAVY if not link else "0563C1", u="single" if link else None); x.border = BOX
    x.alignment = Alignment(vertical="top", wrap_text=True)
    if link: x.hyperlink = f"#{q(link)}!A1"
    if fillc: x.fill = fill(fillc)
    y = ws.cell(r, 3, b); y.font = f(10); y.alignment = WRAP; y.border = BOX
    ws.row_dimensions[r].height = max(18, 15 * (1 + len(b) // 62 + b.count("\n")))
    r += 1
gsec("1. シート構成（シート名をクリックで移動）")
grow(S_DASH, "全社・拠点別の案件状況、未承認・経営判断待ち・期限超過・高リスク、要対応案件、直近の意思決定を自動表示。入力不要。", S_DASH)
grow(S_LED, "メイン台帳（1案件＝1行）。左側＝日常的に使う主要項目、右側＝詳細項目（列グループで折りたたみ可）。常に『最新の状態』を表示。", S_LED)
grow(S_CARD, "案件IDを選ぶと1案件の全情報・変更履歴・関連メールを縦1枚で表示。経営会議や個別説明に使用。", S_CARD)
grow(S_HIST, "前提条件・必要人数・判断内容の変遷を時系列で追記（上書き・削除禁止）。経緯の証拠。", S_HIST)
grow(S_MAIL, "案件関連メールの一元管理。証跡ID（EV-0001形式）で⑤の保管枠と連動。", S_MAIL)
grow(S_EV, "重要メールのスクリーンショット保管枠（40枠）。台帳・メール履歴からリンクで移動、枠から戻るリンクあり。", S_EV)
grow(S_MST, "プルダウン選択肢。拠点・航空会社・案件区分・担当部門は追加可、承認状況等の固定値は変更不可。", S_MST)
r += 1
gsec("2. 運用手順（案件登録 → 判断依頼 → 承認 → 証跡保管）")
steps = [
    ("STEP1 案件登録", "②台帳の空き行に案件ID（例：HND-2026-002）、案件名、拠点、区分、情報提供者・入手日・出所、情報確度を入力。不明項目は空欄または『未確認』とし推測で埋めない。③変更履歴に『新規登録』を1行追加。"),
    ("STEP2 人数算出・見解収集", "変更前/変更後の必要人数、算出根拠、人件費影響、実施/未実施リスクを記入。現場・営業・経営管理・人材採用戦略部の見解を各欄に分けて記入し、『部門間の認識』を一致/相違あり/未確認で管理。"),
    ("STEP3 判断依頼", "判断依頼事項・判断依頼先（承認者）・回答期限を入力。承認状況を『経営判断待ち』に。依頼メールは④に登録（送信前の案は『下書き・案（未送信）』、送信後に『送信』へ変更）。CC先は『情報共有先』欄へ（承認者ではない）。"),
    ("STEP4 承認の記録", "書面（メール回答・稟議）または議事録のある会議決定を得たら、承認状況『承認済』（条件付は『条件付承認』＋承認条件）、承認形態、最終判断者、判断・承認日、判断内容、主要証跡IDを入力。③に『判断・承認』行を追加。口頭のみの場合は『口頭了承（書面未取得）』とし、書面化を次のアクションに設定。"),
    ("STEP5 証跡保管", "④の証跡IDと同じIDの⑤保管枠に、メールのスクリーンショットを貼り付け。④の原本確認状況・原本URL（取得できれば）を更新。台帳の『証跡リンク』から1クリックで確認できる。"),
    ("STEP6 前提変更時", "運航計画等が変わったら、台帳の『前提条件の変更』を『有』、必要人数の再算出『要』、再承認の要否を判定。旧判断は消さずに③へ『前提条件変更』行を追加し、承認状況を『再承認要（前提変更）』に。再算出後は『済』に更新。"),
    ("定例確認", "週次で①ダッシュボードの期限超過・要対応案件・⚠チェック該当件数を確認。経営会議では②-2案件カードを使用。"),
]
for a, b in steps: grow(a, b)
r += 1
gsec("3. 管理上の重要ルール（台帳の仕組みでの担保）")
rules = [
    ("情報共有≠正式承認", "承認状況に『情報共有のみ（承認ではない）』を設け、未承認として集計。"),
    ("現場見解≠経営判断", "各部門の見解欄と『判断内容／最終判断者』欄を分離。"),
    ("CC≠承認", "④のCC欄・台帳の情報共有先は承認者欄と分離。承認は判断依頼先（承認者）からの書面回答のみ。"),
    ("未回答≠承認", "回答の有無『未回答』は赤表示。承認状況が承認済でも証跡ID未登録なら⚠表示。"),
    ("口頭≠書面承認", "承認形態で区別。承認済なのに書面・議事録以外の場合『⚠書面承認なし』を自動表示。"),
    ("情報確度と承認を別管理", "『情報確度』と『承認状況』を別列で管理し、ダッシュボードでクロス集計。"),
    ("前提変更時の再算出・再承認", "前提条件の変更／必要人数の再算出／再承認の要否の3列で管理し、⚠で警告。"),
    ("過去の判断を上書きしない", "③変更履歴は追記専用。②台帳は最新状態のみ。誤記も訂正行を追加。"),
    ("推測で確定しない", "不明な人数は空欄（増減数は『要確認』表示）。確度『未確認』を使用。"),
    ("メール案と送受信済を区別", "④送受信区分に『下書き・案（未送信）』『送信状況要確認』を設け、台帳のメール送信状況でも管理。"),
]
for a, b in rules: grow(a, b)
r += 1
gsec("4. 色・入力ルール")
grow("白セル", "手入力項目。"); grow("水色見出し", "プルダウン選択（⑥マスタ）。", fillc="DDEBF7")
grow("灰色セル", "自動計算（入力・上書き不要）。", fillc=CALC_BG)
grow("赤", "未承認・期限超過・高リスク・ルール違反（⚠）。", fillc=RED_F)
grow("黄", "回答待ち・確認中・期限間近・要確認。", fillc=YEL_F)
grow("緑", "承認済・完了・書面承認。", fillc=GRN_F)
grow("行の追加", f"②台帳は{RL}行目、③④は1004行目まで数式・書式・プルダウン設定済み。上から順に空き行へ入力してください（行の途中挿入は不要）。不足時は最終行をコピーして下に貼り付け。")
grow("ID採番", "案件ID：拠点-年-連番（HND-2026-001）／履歴ID：H-0001／メール証跡ID：EV-0001。IDは変更・再利用しない。")
grow("マクロ", "マクロ不使用（.xlsx）。フィルター・ウィンドウ枠固定・ハイパーリンク・条件付き書式のみで運用。")
ws.freeze_panes = "A4"
ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr.fitToPage = True
for w_ in (ws_l, ws_h, ws_m):
    w_.page_setup.orientation = "landscape"; w_.print_title_rows = "4:4"
ws_e.page_setup.fitToWidth = 1; ws_e.page_setup.fitToHeight = 0; ws_e.sheet_properties.pageSetUpPr.fitToPage = True

wb.active = 1
wb.save(OUT)
print("saved", OUT)
