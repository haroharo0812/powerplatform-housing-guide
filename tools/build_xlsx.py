# -*- coding: utf-8 -*-
"""
Power Platform パラメータシート（Excel）生成
  usage: python tools/build_xlsx.py <出力パス>

調査報告書（PPHG-RPT-001 本編 / PPHG-RPT-002 別紙）に記載した
数値・上限値・ライセンス条件をシート別に一覧化する。
"""
import sys
import io
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

DOC_NO = "PPHG-PRM-001"
DOC_NAME = "Power Platform パラメータシート"
VER = "1.0"
MAKE_DATE = "2026年9月20日"
BASE_DATE = "2026年9月17日"

FONT = "Yu Gothic"
C_ACC = "12486B"
C_ACC2 = "1F6F9C"
C_HEADFILL = "12486B"
C_SUBFILL = "EAF2F7"
C_LINE = "BFC8D0"
C_INPUT = "FFF7CC"

F_TITLE = Font(name=FONT, size=14, bold=True, color=C_ACC)
F_H2 = Font(name=FONT, size=11, bold=True, color=C_ACC)
F_HEAD = Font(name=FONT, size=9, bold=True, color="FFFFFF")
F_BODY = Font(name=FONT, size=9)
F_BODY_B = Font(name=FONT, size=9, bold=True)
F_SMALL = Font(name=FONT, size=8, color="5A6470")
F_LINK = Font(name=FONT, size=8, color="1F6F9C", underline="single")
F_INPUT = Font(name=FONT, size=9, color="0000FF")

FILL_HEAD = PatternFill("solid", fgColor=C_HEADFILL)
FILL_SUB = PatternFill("solid", fgColor=C_SUBFILL)
FILL_INPUT = PatternFill("solid", fgColor=C_INPUT)
FILL_ALT = PatternFill("solid", fgColor="F7F9FA")

SIDE = Side(style="thin", color=C_LINE)
BORDER = Border(left=SIDE, right=SIDE, top=SIDE, bottom=SIDE)

AL_WRAP = Alignment(wrap_text=True, vertical="top")
AL_WRAP_C = Alignment(wrap_text=True, vertical="center", horizontal="center")
AL_TOP = Alignment(vertical="top")
AL_R = Alignment(horizontal="right", vertical="top")

CONF_COLOR = {"確定": "186A3B", "推測": "8A5A00", "未確認": "96271F"}


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.font = F_HEAD
        cell.fill = FILL_HEAD
        cell.border = BORDER
        cell.alignment = AL_WRAP_C
    ws.row_dimensions[row].height = 30


def write_table(ws, start_row, headers, widths, rows, conf_col=None, src_col=None,
                num_cols=(), title=None, note=None, filt=True):
    """見出し行＋データ行を書き出し、次の行番号を返す"""
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = F_H2
        r += 1
    if note:
        ws.cell(row=r, column=1, value=note).font = F_SMALL
        ws.cell(row=r, column=1).alignment = AL_WRAP
        r += 1
    head_row = r
    for i, h in enumerate(headers, start=1):
        ws.cell(row=head_row, column=i, value=h)
    style_header(ws, head_row, len(headers))
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    r = head_row + 1
    for n, row in enumerate(rows):
        for i, v in enumerate(row, start=1):
            cell = ws.cell(row=r, column=i, value=v)
            cell.font = F_BODY
            cell.border = BORDER
            cell.alignment = AL_R if i in num_cols else AL_WRAP
            if n % 2 == 1:
                cell.fill = FILL_ALT
            if conf_col and i == conf_col and v in CONF_COLOR:
                cell.font = Font(name=FONT, size=9, bold=True, color=CONF_COLOR[v])
                cell.alignment = AL_WRAP_C
            if src_col and i == src_col:
                cell.alignment = AL_WRAP_C
                cell.font = F_SMALL
        r += 1
    if filt:
        ws.freeze_panes = ws.cell(row=head_row + 1, column=1)
        ws.auto_filter.ref = "A%d:%s%d" % (
            head_row, get_column_letter(len(headers)), r - 1)
    return r


def setup_sheet(ws, landscape=True, fit_wide=1):
    ws.sheet_view.showGridLines = False
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = 9  # A4
    ws.page_setup.fitToWidth = fit_wide
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_options.horizontalCentered = False
    ws.oddHeader.left.text = DOC_NAME
    ws.oddHeader.right.text = "%s  Ver.%s" % (DOC_NO, VER)
    ws.oddHeader.left.size = 8
    ws.oddHeader.right.size = 8
    ws.oddFooter.center.text = "&P / &N"
    ws.oddFooter.center.size = 8
    ws.page_margins.left = 0.5
    ws.page_margins.right = 0.5
    ws.page_margins.top = 0.7
    ws.page_margins.bottom = 0.6


# =====================================================================
wb = Workbook()

# ------------------------------------------------------------ 00 表紙
ws = wb.active
ws.title = "00_表紙"
setup_sheet(ws, landscape=False)
ws.column_dimensions["A"].width = 3
ws.column_dimensions["B"].width = 26
ws.column_dimensions["C"].width = 78
ws["B2"] = "Microsoft Power Platform"
ws["B2"].font = Font(name=FONT, size=12, bold=True, color=C_ACC2)
ws["B3"] = "パラメータシート"
ws["B3"].font = Font(name=FONT, size=20, bold=True, color=C_ACC)
ws["B4"] = "― 住宅販売企業（大規模・全国展開を想定）を例とした調査報告書 付属資料 ―"
ws["B4"].font = Font(name=FONT, size=10, color="5A6470")
rows = [
    ("文書番号", DOC_NO),
    ("文書名", DOC_NAME),
    ("版数", VER),
    ("作成日", MAKE_DATE),
    ("調査基準日", BASE_DATE + "（価格・仕様はこの時点の公開情報）"),
    ("作成 / 確認 / 承認", "調査担当 / － / －（提出先に応じて記入すること）"),
    ("関連文書", "PPHG-RPT-001 Power Platform 開発事例・構築手順 調査報告書（本編）"),
    ("", "PPHG-RPT-002 Power Platform 他製品連携 調査報告書（別紙）"),
    ("収録範囲", "ライセンス価格・使用権・容量、Power Platform リクエスト上限、SharePoint 制限、"
                 "Power Apps 委任可否、Power Automate／RPA 制限、Power Pages 容量とセキュリティ設定、"
                 "kintone／Oracle Database／Copilot Studio の連携制限、概算費用モデル、未確認事項、出典"),
    ("金額の前提", "すべて税別・年間契約の月額換算。米ドル建て SKU の円換算は 1 USD = 150 円を仮置き"
                   "（Power Pages 階層1 の $200 に対する日本円 ¥29,985 から逆算した参考レート）。"),
    ("免責", "本シートは調査時点の公開情報に基づく整理であり、特定の構成・費用・可用性を保証するものではない。"
             "ライセンス体系は改定頻度が高いため、購入・契約時は Microsoft 社または販売パートナーへの確認を必須とする。"),
]
r = 6
for k, v in rows:
    ws.cell(row=r, column=2, value=k).font = F_BODY_B
    ws.cell(row=r, column=2).fill = FILL_SUB
    ws.cell(row=r, column=2).border = BORDER
    ws.cell(row=r, column=2).alignment = AL_TOP
    c = ws.cell(row=r, column=3, value=v)
    c.font = F_BODY
    c.border = BORDER
    c.alignment = AL_WRAP
    r += 1

# ------------------------------------------------------------ 01 改訂履歴
ws = wb.create_sheet("01_改訂履歴")
setup_sheet(ws, landscape=False)
write_table(
    ws, 1,
    ["版数", "改訂日", "改訂内容", "作成", "確認"],
    [8, 14, 86, 12, 12],
    [["1.0", "2026-09-20",
      "初版作成。調査報告書（本編・別紙）に記載した数値・上限値・ライセンス条件を"
      "パラメータシートとして抽出・一覧化。", "調査担当", "－"]],
    title="改訂履歴",
)

# ------------------------------------------------------------ 02 凡例
ws = wb.create_sheet("02_凡例")
setup_sheet(ws, landscape=False)
r = write_table(
    ws, 1,
    ["区分", "表記", "意味"],
    [16, 12, 96],
    [
        ["確度", "確定", "Microsoft 社等の公式ドキュメント／公式価格ページなど一次情報で確認済み。"],
        ["確度", "推測", "一次情報からの合理的な帰結。推測であることを明記している。"],
        ["確度", "未確認", "公開情報で裏取りできなかった事項。「分からない」が回答。08_未確認事項 を参照。"],
        ["金額", "¥", "日本円・税別・年間契約の月額換算。Microsoft 日本語版価格ページの表示値。"],
        ["金額", "US$", "米ドル・税別。日本円価格が公開されていない SKU。円換算は 1 USD = 150 円を仮置き。"],
        ["出典", "[n]", "09_出典一覧 の通し番号。"],
        ["セル", "青字・黄色塗り", "利用者が値を入力するセル（07_費用モデル のみ）。"],
        ["セル", "黒字", "固定値、または数式による計算結果。"],
    ],
    conf_col=2,
    title="凡例",
    note="本シートは参照用のパラメータ一覧であり、07_費用モデル を除き数式を持たない（入力による再計算を行わない）。",
)
r += 1
ws.cell(row=r, column=1, value="シート構成").font = F_H2
r += 1
sheets_desc = [
    ["00_表紙", "文書情報・収録範囲・金額の前提"],
    ["01_改訂履歴", "版数管理"],
    ["02_凡例", "本シート"],
    ["03_ライセンス価格", "Power Platform / Dynamics 365 / Copilot の価格と課金単位"],
    ["04_使用権・ライセンス条件", "何をするとどのライセンスが必要になるかの条件一覧"],
    ["05_上限値・制限値", "PPR 上限、SharePoint 制限、Power Automate／RPA 制限、Power Pages 容量"],
    ["06_委任可否_SharePoint", "Power Apps キャンバスアプリの委任可否マトリクス"],
    ["07_費用モデル", "段階導入時の概算費用（数式あり・数量を入力すると再計算）"],
    ["08_PowerPagesセキュリティ", "設定層ごとの設定項目・推奨値・誤設定時のリスク"],
    ["09_連携_kintone", "kintone コネクタ仕様・制限、kintone 側 API 制限"],
    ["10_連携_Oracle", "Oracle Database コネクタ仕様・制限"],
    ["11_連携_Copilot", "Copilot クレジット課金レートと無償範囲"],
    ["12_未確認事項", "本調査で裏取りできなかった事項（24 件）"],
    ["13_出典一覧", "参照した一次情報・二次情報の URL"],
]
write_table(ws, r, ["シート", "内容"], [30, 96], sheets_desc, filt=False)

# ------------------------------------------------------------ 03 ライセンス価格
ws = wb.create_sheet("03_ライセンス価格")
setup_sheet(ws)
HD = ["No", "製品", "プラン / SKU", "課金単位", "日本円(月額)", "米ドル(月額)",
      "主な内包権利・内容", "備考", "確度", "出典"]
WD = [5, 17, 26, 19, 13, 12, 60, 44, 7, 8]
rows = [
    [1, "Power Apps", "Power Apps Premium", "ユーザー/月", "¥2,998", "$20",
     "無制限のカスタムアプリ、プレミアム／カスタム／オンプレミスコネクタ、Dataverse DB 250MB・ファイル 2GB、無制限の Power Pages サイトへのアクセス権、マネージド環境",
     "", "確定", "[1]"],
    [2, "Power Apps", "Power Apps Premium（2,000席以上）", "ユーザー/月", "¥1,799", "$12",
     "Premium と同一", "要直販契約", "確定", "[1]"],
    [3, "Power Apps", "Power Apps per app", "ユーザー/アプリ/月", "－", "$5",
     "1アプリ＋1 Power Pages サイト",
     "2026-01-02 より新規顧客は購入不可。EA/CSP は継続可（CSP は 2026-04 上旬に提供再開）、MPSA は契約終了で 60 日猶予",
     "確定", "[2][5]"],
    [4, "Power Apps", "Power Apps 開発者プラン", "－", "¥0", "$0",
     "開発環境3、Dataverse 2GB、月 750 自動化フロー", "本番利用不可", "確定", "[1]"],
    [5, "Power Automate", "Power Automate Premium", "ユーザー/月", "¥2,248", "$15",
     "無制限クラウドフロー、プレミアムコネクタ、アテンド型ボット1体、プロセスマイニング、Dataverse DB 250MB・ファイル 2GB",
     "マシン登録・監視ページ閲覧に必須", "確定", "[1][3]"],
    [6, "Power Automate", "Power Automate Process", "ボット または 1クラウドフロー/月", "¥22,488", "$150",
     "無人型ボット1体、または1クラウドフローに 250,000 アクション/日",
     "1フローに最大10ライセンスまでスタック可（+250,000/日）。フローグループ割当時は最大25フローで共有（スタック不可）",
     "確定", "[1][3]"],
    [7, "Power Automate", "Power Automate Hosted Process", "ボット/月", "¥32,233", "$215",
     "Microsoft がホストする VM 上の無人ボット1体（Process のスーパーセット）",
     "前提: Power Automate Premium または Process。UAE を除く全リージョンで利用可",
     "確定", "[1][3][5]"],
    [8, "Power Automate", "プロセスマイニング アドオン", "テナント/月", "¥749,625", "$5,000",
     "データ保存 100GB、Dataverse DB 2GB・ファイル 1TB、250,000 PPR/24h",
     "前提: Power Automate Premium", "確定", "[1][5]"],
    [9, "Power Pages", "認証済みユーザー（階層1）", "Web サイト/月", "¥29,985", "$200",
     "100 ユーザー/サイト/月、Dataverse DB 2GB＋ファイル 16GB/パック",
     "テナント既定 5GB。1パック～", "確定", "[1][5]"],
    [10, "Power Pages", "認証済みユーザー（階層2）", "パック/月", "約 ¥11,250", "$75",
     "100 ユーザー/パック", "100パック（10,000ユーザー）以上", "確定", "[5]"],
    [11, "Power Pages", "認証済みユーザー（階層3）", "パック/月", "約 ¥7,500", "$50",
     "100 ユーザー/パック", "1,000パック（100,000ユーザー）以上", "確定", "[5]"],
    [12, "Power Pages", "匿名ユーザー（階層1）", "Web サイト/月", "¥11,244", "$75",
     "500 ユーザー/サイト/月、Dataverse DB 500MB＋ファイル 4GB/パック", "1パック～", "確定", "[1][5]"],
    [13, "Power Pages", "匿名ユーザー（階層2）", "パック/月", "約 ¥5,625", "$37.50",
     "500 ユーザー/パック", "20パック（10,000ユーザー）以上", "確定", "[5]"],
    [14, "Power Pages", "匿名ユーザー（階層3）", "パック/月", "約 ¥3,750", "$25",
     "500 ユーザー/パック", "200パック（100,000ユーザー）以上", "確定", "[5]"],
    [15, "Dataverse", "データベース容量アドオン", "1GB/月", "¥5,997", "$40", "－", "", "確定", "[1][5]"],
    [16, "Dataverse", "ファイル容量アドオン", "1GB/月", "約 ¥300", "$2", "－", "円価格は参考換算", "確定", "[5]"],
    [17, "Dataverse", "ログ容量アドオン", "1GB/月", "約 ¥1,500", "$10", "－", "円価格は参考換算", "確定", "[5]"],
    [18, "Power Platform", "Power Platform Requests アドオン", "月", "－", "$50",
     "1日あたりの要求上限を 50,000 増加",
     "公式 FAQ には「月額50ドルで10,000回」との記載もあり、公開情報内で数値が一致しない",
     "未確認", "[5][7]"],
    [19, "Dynamics 365", "Sales Professional", "ユーザー/月", "¥9,745", "－",
     "コア営業支援、Microsoft 365 連携、レポート・ダッシュボード", "", "確定", "[8]"],
    [20, "Dynamics 365", "Sales Enterprise", "ユーザー/月", "¥15,742", "－",
     "高度なカスタマイズ、Dynamics 365 の Copilot とエージェント機能", "", "確定", "[8]"],
    [21, "Dynamics 365", "Sales Premium", "ユーザー/月", "¥22,488", "－",
     "Sales Enterprise ＋ 1,000 Copilot クレジット/ユーザー/月、Sales Insights", "", "確定", "[8]"],
    [22, "Dynamics 365", "Microsoft Relationship Sales", "ユーザー/月", "要問合せ", "－",
     "Sales Enterprise ＋ LinkedIn Sales Navigator", "最低 10 シート。価格は公開されていない", "未確認", "[8]"],
    [23, "Dynamics 365", "Field Service", "ユーザー/月", "¥15,742", "－",
     "作業指示、スケジュール、保守契約、Guides / Remote Assist へのアクセス", "", "確定", "[9]"],
    [24, "Dynamics 365", "Field Service Contractor", "ユーザー/月", "¥7,496", "－",
     "外部の現場技術者向け（機能限定）", "", "確定", "[9]"],
    [25, "Dynamics 365", "Resource Scheduling Optimization", "リソース/月", "¥4,497", "－",
     "最適スケジュールの自動生成（アドオン）", "", "確定", "[9]"],
    [26, "Dynamics 365", "Customer Service Professional", "ユーザー/月", "¥7,496", "－",
     "基本的なケース管理・セルフサービス", "", "確定", "[10]"],
    [27, "Dynamics 365", "Customer Service Enterprise", "ユーザー/月", "¥15,742", "－",
     "複雑なシナリオ、AI 支援", "", "確定", "[10]"],
    [28, "Dynamics 365", "Customer Service Premium", "ユーザー/月", "¥29,235", "－",
     "コンタクトセンター＋CRM 統合、生成 AI、Copilot クレジット基本容量", "", "確定", "[10]"],
    [29, "Dynamics 365", "Dynamics 365 Contact Center", "ユーザー/月", "¥16,491", "－",
     "デジタル・音声のオムニチャネル", "Customer Service Enterprise 等と併購入で割引", "確定", "[10]"],
    [30, "Dynamics 365", "Dynamics 365 Team Members", "ユーザー/月", "未確認", "－",
     "参照・簡易入力・承認向けの低価格ライセンス", "日本円価格を公式価格ページで確認できず。PPR 上限は 6,000/日",
     "未確認", "[7]"],
    [31, "Dynamics 365", "アタッチライセンス（2つ目以降のアプリ）", "ユーザー/月", "未確認", "－",
     "ベース＋アタッチのライセンスモデル",
     "アタッチ側に Power Platform 要求上限は含まれない（上限はベースライセンスのみ）", "未確認", "[7]"],
    [32, "Microsoft 365", "Microsoft 365 Copilot", "ユーザー/月", "¥4,497", "－",
     "Copilot Chat、Microsoft 365 アプリ内 Copilot、SharePoint エージェント、Copilot Studio のエージェント機能、Copilot 分析、SharePoint アドバンストマネジメント",
     "日本円価格は複数の二次情報で一致するが、公式価格ページからの直接確認に至っていない", "未確認", "[22]"],
    [33, "Copilot Studio", "Copilot Studio ユーザーライセンス", "ユーザー/月", "¥0", "$0",
     "エージェント作成者向け", "取得にはテナントの Copilot クレジット前払いサブスクリプションが前提",
     "確定", "[11]"],
    [34, "Copilot Studio", "Copilot クレジット（前払いパック／従量課金／CCCU）", "クレジット", "未確認", "未確認",
     "エージェントの共通通貨", "2025-09-01 にメッセージから Copilot クレジットへ変更（パック数量・従量単価に変更なし）。日本円価格は未確認",
     "未確認", "[11][12]"],
]
write_table(ws, 1, HD, WD, rows, conf_col=9, src_col=10, num_cols=(1, 5, 6),
            title="ライセンス価格一覧",
            note="税別・年間契約の月額換算。日本円は Microsoft 日本語版価格ページの表示値、米ドルは Microsoft 公式ドキュメントの定価。"
                 "「約」を付した円価格は 1 USD = 150 円での参考換算。調査基準日: " + BASE_DATE)

# ------------------------------------------------------------ 04 使用権
ws = wb.create_sheet("04_使用権・ライセンス条件")
setup_sheet(ws)
HD = ["No", "実現したいこと", "必要ライセンス", "課金単位", "条件・注意事項", "確度", "出典"]
WD = [5, 42, 34, 19, 72, 7, 8]
rows = [
    [1, "SharePoint リスト＋標準コネクタだけのアプリを社内利用", "Microsoft 365 E3 等の付帯権利", "追加費用なし",
     "SharePoint / Outlook / Teams / OneDrive / Excel Online / Forms / Planner / Approvals は標準コネクタ。PPR 上限はユーザーあたり 6,000/日",
     "確定", "[5][7]"],
    [2, "標準コネクタだけのクラウドフローを社内利用", "Microsoft 365 E3 等の付帯権利", "追加費用なし",
     "自動・スケジュールフローは常にフロー所有者の上限を使用。インスタントフローは実行者の上限", "確定", "[5][7]"],
    [3, "SQL Server / Oracle / kintone / カスタムコネクタ / オンプレミスデータゲートウェイを使う",
     "Power Automate Premium または Power Apps Premium", "ユーザー/月",
     "プレミアムコネクタの強制適用は 2025-04-01 開始。Power Apps から使う場合はアプリ利用者全員に必要",
     "確定", "[5]"],
    [4, "Dataverse を使うアプリを社内利用", "Power Apps Premium（利用者全員）", "ユーザー/月",
     "Dataverse で実行されるアプリの利用者はスタンドアロンライセンスが必要", "確定", "[5]"],
    [5, "アテンド型 RPA（人の監督下で実行）", "Power Automate Premium", "ユーザー/月",
     "アテンド型ボット1体を内包。試用版ライセンスにも1体含まれる", "確定", "[3]"],
    [6, "無人 RPA（自社 VM）", "Power Automate Premium ＋ Power Automate Process", "ユーザー/月 ＋ ボット/月",
     "マシン登録は Power Automate Premium ユーザーが行う必要がある。無人ボット1体＝同時1本のデスクトップフロー",
     "確定", "[3]"],
    [7, "無人 RPA（Microsoft ホスト VM）", "Power Automate Premium ＋ Hosted Process", "ユーザー/月 ＋ ボット/月",
     "ボットは Azure Virtual Machine Scale Sets 上でホストされる", "確定", "[3][5]"],
    [8, "1クラウドフローの PPR 上限を 250,000/日へ引き上げる", "Power Automate Process（フローに割当）", "フロー/月",
     "フローがソリューション内に存在する必要がある。最大10ライセンスまでスタック可", "確定", "[3][7]"],
    [9, "社外の個人が使う Web サイト（ログインあり）", "Power Pages 認証済みユーザー", "Web サイト/月",
     "暦月中にログインしたユニークユーザー数で課金。一意性は Dataverse contact の ID で判定。繰越なし",
     "確定", "[5]"],
    [10, "社外向け Web サイト（ログインなしの公開ページ）", "Power Pages 匿名ユーザー", "Web サイト/月",
     "ブラウザー Cookie の匿名 ID で判定。ログイン関連ページ・システムページ・ボット・静的リソースはカウント対象外",
     "確定", "[5]"],
    [11, "社内ユーザーが Power Pages にアクセス（容量を消費させない）",
     "Power Apps Premium または Dynamics 365 エンタープライズ", "ユーザー/月",
     "条件: ① Entra ID を使い組み込みの Azure AD プロバイダー経由でアクセス ② Power Pages サイトと同じテナントでライセンスが割り当てられていること。別テナントのライセンスは認識されない",
     "確定", "[5]"],
    [12, "Power Apps per app 保有者が Power Pages を使う", "Power Apps per app", "ユーザー/アプリ/月",
     "当該ライセンスが割り当てられた環境内の 1 サイトのみ", "確定", "[5]"],
    [13, "マネージド環境を使う", "Premium 系ライセンス（追加購入不要）", "－",
     "対象: Power Apps Premium / per app / Power Automate Premium / Process / Hosted Process / Copilot Studio / Power Pages 認証済み・匿名 / Dynamics 365 Premium・Enterprise・Team Members。環境のユーザー全員が保有している必要がある",
     "確定", "[5]"],
    [14, "カスタマーマネージドキー（CMK）", "Microsoft 365 E5 相当 ＋ マネージド環境", "ユーザー/月",
     "M365/O365 A5・E5・G5、M365 A5/E5/F5/G5 コンプライアンス、M365 F5 セキュリティとコンプライアンス、M365 E5/F5/G5 情報保護とガバナンスのいずれか",
     "確定", "[5]"],
    [15, "カスタマーロックボックス", "Microsoft 365 E5 相当 ＋ マネージド環境", "ユーザー/月",
     "上記に加え M365 E5/F5/G5 Insider Risk Management", "確定", "[5]"],
    [16, "Azure Virtual Network（vNet）サポート（閉域接続）",
     "Microsoft 365 E5 相当 ＋ マネージド環境 ＋ Azure サブスクリプション", "ユーザー/月 ＋ Azure 従量",
     "E3 のみの環境ではオンプレミスデータゲートウェイ方式が現実的な唯一の選択肢になる", "確定", "[5]"],
    [17, "ゲストユーザー（社外）にキャンバスアプリを共有する", "ゲスト側にも Power Apps ライセンス", "ユーザー/月",
     "アプリをホストするテナント、またはゲストのホームテナントのいずれかで割当。Dataverse 利用時は Dataverse があるテナント側で必要",
     "確定", "[5]"],
    [18, "無人 RPA で Microsoft 365 / Office 365 を自動操作する", "別途「Microsoft 365 - 無人ライセンス」", "未確認",
     "製品使用条件により必要になる場合がある。具体的な SKU・価格は公開情報から確認できず", "未確認", "[5]"],
    [19, "エージェント（Copilot Studio）を社内ユーザーが使う", "Microsoft 365 Copilot ライセンス", "ユーザー/月",
     "従来型回答・生成回答・エージェントアクション・テナントグラフグラウンディング・AI ツールは追加課金なし（フェアユース内）。CUA は対象外",
     "確定", "[11][12]"],
    [20, "エージェントから Power Automate クラウドフローを呼ぶ", "Power Automate ライセンス", "ユーザー/月",
     "クラウドフローは Copilot クレジットを消費せず、Copilot Studio の容量強制の対象外", "確定", "[12]"],
    [21, "エージェントフロー（Copilot Studio）を使う", "Copilot クレジット", "クレジット",
     "「エージェントがフローを呼び出すとき」トリガーのみ M365 Copilot ライセンス保有者は無償。他トリガーは標準レートで消費",
     "確定", "[12]"],
    [22, "AI Builder（フォーム処理・OCR 等）を使う", "AI Builder クレジット または Copilot クレジット", "クレジット",
     "各ユーザーライセンスに付帯していた 5,000 AI Builder クレジットは 2026-11-01 に削除される", "確定", "[5]"],
    [23, "Power Apps 開発者プランで本番運用する", "不可", "－",
     "開発者プランは学習・テスト用。本番配置には有償ライセンスが必要", "確定", "[1][5]"],
    [24, "Dynamics 365 エンタープライズ利用者が Power Pages を使う", "Dynamics 365 エンタープライズライセンス", "ユーザー/月",
     "無制限の Power Pages サイト。ただしライセンスされた Dynamics 365 アプリと同じ環境・同じアプリケーションコンテキストにマップされるサイトに限る",
     "確定", "[5]"],
]
write_table(ws, 1, HD, WD, rows, conf_col=6, src_col=7, num_cols=(1,),
            title="使用権・ライセンス条件一覧",
            note="「何をするとどのライセンスが必要になるか」を条件付きで整理したもの。価格は 03_ライセンス価格 を参照。")

# ------------------------------------------------------------ 05 上限値・制限値
ws = wb.create_sheet("05_上限値・制限値")
setup_sheet(ws)
HD = ["No", "分類", "項目", "値", "単位", "備考・設計上の意味", "確度", "出典"]
WD = [5, 20, 46, 18, 12, 74, 7, 8]
rows = [
    # PPR
    [1, "PPR（要求上限）", "Power Apps Premium / Power Automate Premium / Dynamics 365 エンタープライズ・プロフェッショナル",
     "40,000", "件/24h/ユーザー", "24時間スライディングウィンドウ。複数の有料ライセンス保有時は合算", "確定", "[7]"],
    [2, "PPR（要求上限）", "Power Apps per app / Power Apps 従量課金 / Microsoft 365 シード / Dynamics 365 Team Members",
     "6,000", "件/24h/ユーザー", "Microsoft 365 付帯権利だけで作ったアプリ・フローはこの上限", "確定", "[7]"],
    [3, "PPR（要求上限）", "Power Automate Process / フローごとプラン（レガシ） / Copilot Studio 基本サービス",
     "250,000", "件/24h/ライセンス", "1フローに最大10スタックで +250,000/日ずつ加算", "確定", "[7]"],
    [4, "PPR（要求上限）", "Power Apps ポータル ログイン（有料）", "200", "件/24h", "－", "確定", "[7]"],
    [5, "PPR（要求上限）", "非ライセンスユーザー（Power Apps / Power Automate）", "25,000",
     "件/24h/テナント", "アプリケーションユーザー・非対話型ユーザー等のプール。ライセンスごとの加算なし", "確定", "[7]"],
    [6, "PPR（要求上限）", "非ライセンスユーザー（Dynamics 365 エンタープライズ・プロフェッショナル）",
     "500,000 ＋ USL ごと 5,000", "件/24h/テナント", "最大 10,000,000", "確定", "[7]"],
    [7, "PPR（要求上限）", "5分間の上限（ライセンス種別に依存しない）", "100,000", "件/5分", "－", "確定", "[7]"],
    [8, "PPR（要求上限）", "デスクトップフローの実行", "消費しない", "－",
     "RPA を大量に回しても PPR 上限には当たらない", "確定", "[7]"],
    [9, "PPR（要求上限）", "移行期間の暫定上限（Premium）", "200,000", "件/24h/クラウドフロー",
     "移行期間終了後は公式上限（ユーザーあたり 40,000/日）が適用される。設計は公式上限で行うこと", "確定", "[7]"],
    # SharePoint
    [10, "SharePoint", "1リストあたりのアイテム数", "30,000,000", "件", "理論上限。実際はリストビューのしきい値が先に効く", "確定", "[13]"],
    [11, "SharePoint", "リストビューのしきい値", "5,000", "件",
     "単一クエリで走査できるアイテム数の上限。インデックス列によるフィルターで 5,000 件未満に絞る必要がある", "確定", "[14]"],
    [12, "SharePoint", "リスト／ライブラリ数", "2,000", "個/サイトコレクション", "－", "確定", "[13]"],
    [13, "SharePoint", "サブサイト数", "2,000", "個/サイトコレクション", "ハブサイト構成を推奨", "確定", "[13]"],
    [14, "SharePoint", "一意のアクセス許可（アイテム単位権限）", "50,000（推奨 5,000）", "件/リスト",
     "アイテム単位の権限設定は性能劣化の主因。原則使わない設計にする", "確定", "[13]"],
    [15, "SharePoint", "10万件超のリストでの権限継承解除", "不可", "－",
     "リスト・ライブラリ・フォルダーが 100,000 件を超えると継承解除ができない", "確定", "[13]"],
    [16, "SharePoint", "リストアイテムの添付ファイル", "250", "MB/ファイル", "－", "確定", "[13]"],
    [17, "SharePoint", "ファイルアップロード上限", "250", "GB/ファイル", "ドキュメントライブラリ側", "確定", "[13]"],
    [18, "SharePoint", "バージョン", "メジャー 50,000 / マイナー 511", "個", "－", "確定", "[13]"],
    [19, "SharePoint", "テナント合計ストレージ", "1TB ＋ 10GB×ライセンス数", "－",
     "3,000 ライセンスなら 1TB＋30TB＝31TB。追加は 1GB 単位で購入可", "確定", "[13]"],
    [20, "SharePoint", "同期の推奨上限", "300,000", "ファイル", "OneDrive 同期クライアントの soft limit", "確定", "[13]"],
    [21, "SharePoint", "ファイルパス長", "400", "文字", "デコード後のフォルダーパス＋ファイル名", "確定", "[13]"],
    # Power Apps
    [22, "Power Apps", "非委任時に取得するレコード数（既定）", "500", "件",
     "アプリ設定 > 全般 > データ行の制限", "確定", "[15]"],
    [23, "Power Apps", "非委任時に取得するレコード数（最大）", "2,000", "件",
     "増やすとパフォーマンスが低下。開発時は 1 に設定して委任漏れを検出するのが公式推奨", "確定", "[15]"],
    [24, "Power Apps", "ルックアップの展開レベル", "2", "レベル",
     "オフラインシナリオでは 1 レベルのみ", "確定", "[15]"],
    [25, "Power Apps", "1クエリで展開・結合できるエンティティ数", "20", "個",
     "超える場合はデータソース側にビューを作る", "確定", "[15]"],
    # Power Automate
    [26, "Power Automate", "Power Automate Premium のアクション上限", "40,000", "件/24h/ユーザー", "－", "確定", "[3][7]"],
    [27, "Power Automate", "Process ライセンスのアクション上限", "250,000", "件/24h/ライセンス", "－", "確定", "[3]"],
    [28, "Power Automate", "フローグループで共有する場合", "250,000", "件/24h/最大25フロー",
     "子フローは明示的にグループへ追加する必要がある。スタックはフローグループでは不可", "確定", "[3]"],
    [29, "Power Automate", "SharePoint「複数の項目の取得」の既定件数", "100", "件",
     "ページ分割をオンにし上限を明示する。5,000 件超はフィルターとインデックスで絞る", "確定", "[13][15]"],
    [30, "Power Automate", "Apply to each の既定並列度", "20", "並列",
     "外部システムの同時接続上限に注意。kintone 向けは 1〜4 に制限すべき", "確定", "[16]"],
    [31, "Power Automate", "プロセスマイニング データストレージ（Premium 付帯）", "50", "MB/ライセンス",
     "テナントあたり最大 100GB", "確定", "[3]"],
    # RPA
    [32, "RPA（デスクトップ）", "コンピューターグループ内の最大マシン数", "50", "台", "－", "確定", "[17]"],
    [33, "RPA（デスクトップ）", "デスクトップフローをキュー登録できる最大時間", "12", "時間", "－", "確定", "[17]"],
    [34, "RPA（デスクトップ）", "デスクトップフローを実行できる最大時間", "無制限", "－", "－", "確定", "[17]"],
    [35, "RPA（デスクトップ）", "1マシンが同時に所属できる実行環境", "1", "環境",
     "環境を変更すると既存の接続はすべて削除される", "確定", "[17]"],
    [36, "RPA（デスクトップ）", "無人ボット1体が同時実行できるデスクトップフロー", "1", "本",
     "N 本の同時実行には N 体の無人ボットが必要", "確定", "[17]"],
    [37, "RPA（デスクトップ）", "直接接続の対応 OS", "Windows 10/11 Home は不可", "－",
     "Pro / Enterprise / Windows Server が必要", "確定", "[17]"],
    [38, "RPA（デスクトップ）", "直接接続の最低バージョン", "2.8.73.21119 以降", "－",
     "デスクトップフロー用ゲートウェイはサポート終了", "確定", "[17]"],
    [39, "RPA（デスクトップ）", "マシン登録に必要なロール", "環境作成者 または デスクトップ フロー コンピューター所有者",
     "－", "3つのセキュリティロールで登録可能者を限定できる", "確定", "[17]"],
    # Power Pages
    [40, "Power Pages", "認証済みユーザー容量パック", "100", "ユーザー/サイト/月", "階層により単価が変動", "確定", "[5]"],
    [41, "Power Pages", "匿名ユーザー容量パック", "500", "ユーザー/サイト/月", "－", "確定", "[5]"],
    [42, "Power Pages", "環境への割当最小単位（認証済み）", "25", "ユーザー/環境", "－", "確定", "[5]"],
    [43, "Power Pages", "環境への割当最小単位（匿名）", "200", "ユーザー/環境", "－", "確定", "[5]"],
    [44, "Power Pages", "未使用容量の翌月繰越", "不可", "－", "月額でライセンスされ、資産として蓄積されない", "確定", "[5]"],
    [45, "Power Pages", "Dataverse 付帯（認証済み）", "テナント 5GB ＋ DB 2GB・ファイル 16GB/パック", "－", "－", "確定", "[5]"],
    [46, "Power Pages", "Dataverse 付帯（匿名）", "テナント 5GB ＋ DB 500MB・ファイル 4GB/パック", "－", "－", "確定", "[5]"],
    [47, "Power Pages", "セキュリティスキャンの前提バージョン", "Power Pages Core 1.0.2403.84 以降", "－",
     "既定では匿名ページのみ対象。認証済みページを含めるにはチェックと認証情報の入力が必要", "確定", "[18]"],
    [48, "Power Pages", "カスタムドメインのドメイン所有権検証", "数分〜48時間", "－",
     "WAF / CDN の有効化時に TXT レコードで 1 回だけ必要", "確定", "[20]"],
    # Dataverse
    [49, "Dataverse", "Power Apps Premium の付帯容量", "DB 250MB ／ ファイル 2GB", "/ライセンス", "ログは加算なし", "確定", "[5]"],
    [50, "Dataverse", "Power Apps per app の付帯容量", "DB 50MB ／ ファイル 400MB", "/ライセンス", "－", "確定", "[5]"],
    [51, "Dataverse", "Power Automate Premium の付帯容量", "DB 250MB ／ ファイル 2GB", "/ライセンス", "－", "確定", "[5]"],
    [52, "Dataverse", "Power Automate Process の付帯容量", "DB 50MB ／ ファイル 200MB", "/ライセンス", "－", "確定", "[3][5]"],
    [53, "Dataverse for Teams", "1環境あたりの容量", "2GB（約100万行）", "/環境",
     "容量追加は不可。デスクトップフロー・カスタムコネクタ・AI Builder は非サポート", "確定", "[5]"],
]
write_table(ws, 1, HD, WD, rows, conf_col=7, src_col=8, num_cols=(1,),
            title="上限値・制限値一覧",
            note="設計時に制約となる数値。移行期間中の暫定上限ではなく、公式上限を基準に設計すること。")

# ------------------------------------------------------------ 06 委任可否
ws = wb.create_sheet("06_委任可否_SharePoint")
setup_sheet(ws)
HD = ["No", "操作 / 関数", "数値", "テキスト", "ブール値", "日時", "複合型（選択肢・参照・ユーザー）", "備考"]
WD = [5, 26, 10, 10, 10, 10, 26, 74]
rows = [
    [1, "< , <= , <> , > , >=", "はい", "いいえ", "いいえ", "はい", "はい",
     "SharePoint の ID 列は Power Apps 上では数値に見えるが実体はテキストで、委任されるのは = のみ。関係演算子は機能しない"],
    [2, "=", "はい", "はい", "はい", "はい", "はい", "－"],
    [3, "Filter", "はい", "はい", "はい", "はい", "はい", "And / Or で結合した式も委任可能"],
    [4, "LookUp", "はい", "はい", "はい", "はい", "はい", "－"],
    [5, "IsBlank", "－", "いいえ", "－", "－", "いいえ",
     "Filter(..., CustomerId = Blank()) は委任される（ただし空文字を空として扱わない点で非等価）。<> 演算子では使えない"],
    [6, "Sort / SortByColumns", "はい", "はい", "はい", "はい", "いいえ",
     "Sort の数式には1列の名前のみを指定でき、他の演算子・関数を含められない"],
    [7, "StartsWith", "－", "はい", "－", "－", "はい",
     "選択肢・参照の複合型のサブフィールドに対する StartsWith は委任されない"],
    [8, "UpdateIf / RemoveIf", "はい", "いいえ", "－", "－", "いいえ",
     "ローカルで動作し、500/2000 レコードの制限まで委任をシミュレートする"],
]
r = write_table(ws, 1, HD, WD, rows, num_cols=(1,),
                title="Power Apps キャンバスアプリ：SharePoint への委任可否",
                note="データソースに 500 件（既定）を超えるレコードがあり関数が委任されない場合、Power Fx は数式に青い下線で警告を表示する。"
                     "警告は出るがエラーにはならないため、件数増加後に誤った結果を返す壊れ方をする。")
r += 1
rows2 = [
    [1, "どのデータソースにも委任されない関数",
     "If ／ * ／ / ／ Mod ／ Text ／ Value ／ Concatenate（&）／ ExactIn ／ Lower ／ Upper ／ Left ／ Mid ／ Len ／ "
     "CountRows ／ Count ／ FirstN ／ Last ／ LastN ／ Choices ／ Concat ／ Collect ／ ClearCollect ／ GroupBy ／ Ungroup ／ "
     "Location・Acceleration・Compass 等のシグナル ／ Rand 等の揮発性関数 ／ コレクション"],
    [2, "委任されない SharePoint システム列",
     "識別子 ／ IsFolder ／ サムネイル ／ リンク ／ 名前 ／ FilenameWithExtension ／ 経路 ／ FullPath ／ "
     "ModerationStatus ／ ModerationComment ／ コンテンツタイプ ／ IsCheckedOut ／ VersionNumber ／ "
     "TriggerWindowStartToken ／ TriggerWindowEndToken"],
    [3, "ユーザー型列で委任可能なサブフィールド", "Email と DisplayName のみ"],
    [4, "集計関数", "Sum / Average / Min / Max はバックエンド次第で委任可。CountRows / Count は委任されない"],
    [5, "With / UpdateContext / Set", "内部的にコレクションを作るため委任に参加できない。委任の警告も表示されない"],
    [6, "数式評価の注意", "比較するエンティティのプロパティは等値演算子の左辺（LHS）に置く必要がある"],
]
write_table(ws, r, ["No", "分類", "内容"], [5, 34, 122], rows2, num_cols=(1,),
            title="委任に関する補足", filt=False)

# ------------------------------------------------------------ 08 Power Pages セキュリティ
ws = wb.create_sheet("08_PowerPagesセキュリティ")
setup_sheet(ws)
HD = ["No", "層", "設定項目", "設定場所", "推奨設定・確認事項", "誤設定時のリスク", "確度", "出典"]
WD = [5, 22, 28, 30, 62, 44, 7, 8]
rows = [
    [1, "① サイトの表示設定", "プライベート / パブリック", "サイトの詳細",
     "開発中はプライベート（既定）を維持し、権限設計とスキャン完了後にパブリックへ変更する",
     "開発中サイトがインターネットに露出", "確定", "[18]"],
    [2, "② 認証", "ID プロバイダー", "セキュリティ > ID プロバイダー",
     "施主向けは Microsoft Entra 外部 ID を推奨。ローカル認証は MFA・パスワードポリシーの統制が弱いため回避",
     "意図しない ID での登録、自己登録の開放", "確定", "[18]"],
    [3, "② 認証", "多要素認証", "ID プロバイダー側",
     "ID プロバイダー側で必須化できるか確認する", "認証情報の使い回しによる不正ログイン", "推測", "－"],
    [4, "③ Web ロール", "認証されたユーザー ロール", "セキュリティ > Web ロール",
     "全認証済みユーザーに自動付与されるため、顧客データのテーブル権限を紐づけない。専用ロール（例: 施主）を作る",
     "ログインできた全員が全レコードを閲覧できる状態になる（実際の漏えい事例の主因）", "確定", "[19][21]"],
    [5, "③ Web ロール", "匿名ユーザー ロール", "セキュリティ > Web ロール",
     "公開ページに必要な最小限の権限のみ", "未認証者への情報露出", "確定", "[19]"],
    [6, "④ テーブルのアクセス許可", "グローバル アクセス", "セキュリティ > テーブルのアクセス許可",
     "公開情報（お知らせ・FAQ・マスタ）のみ。顧客データには使用しない",
     "全レコードの閲覧・改ざん", "確定", "[19]"],
    [7, "④ テーブルのアクセス許可", "取引先担当者アクセス", "同上",
     "サインイン中の contact に関連付けられたレコードのみ。物件・点検予定・不具合連絡に使用",
     "リレーションシップ未設計だと本人限定の表示が構造的に不可能になる", "確定", "[19]"],
    [8, "④ テーブルのアクセス許可", "アカウント アクセス", "同上",
     "協力業者ポータルなど、同一法人の担当者間で共有する場合に使用", "他社データの露出", "確定", "[19]"],
    [9, "④ テーブルのアクセス許可", "自己アクセス", "同上", "プロフィール編集など自分の contact のみ", "－", "確定", "[19]"],
    [10, "④ テーブルのアクセス許可", "カスタム アクセス（プレビュー）", "同上",
     "FetchXML の filter 要素のみが評価される。拡張された承認が有効なサイトでのみ利用可",
     "フィルター条件の誤りによる越権表示", "確定", "[19]"],
    [11, "④ テーブルのアクセス許可", "特権（読取/書込/作成/削除/追加/追加先）", "同上",
     "必要最小限のみ付与。削除権限は業務要件がない限り付与しない", "顧客によるデータ削除・改ざん", "確定", "[19]"],
    [12, "④ テーブルのアクセス許可", "子のアクセス許可", "同上",
     "親（物件）→子（点検予定・不具合連絡・注釈）の関係のみを開く。親子でポリモーフィックルックアップは非サポート",
     "意図しない関連レコードの露出", "確定", "[19]"],
    [13, "④ テーブルのアクセス許可", "Web ロールとの紐づけ", "同上",
     "Web ロールに紐づいていないテーブル権限は無効。保存時の警告を見逃さない",
     "設定済みと誤認したまま権限が効いていない", "確定", "[19]"],
    [14, "⑤ ページのアクセス許可", "ページ単位の公開範囲", "ページ設定",
     "ホームページを含む全ページに設定する。JavaScript のリダイレクトに依存しない",
     "ページ自体は匿名で取得可能なままとなり保護にならない", "確定", "[18]"],
    [15, "⑥ 列レベル", "列セキュリティプロファイル", "Dataverse",
     "機微列（与信・年収等）に適用。そもそもポータル用環境に不要な列を持ち込まない",
     "フォーム非表示でも Web API やリストの列指定で取得され得る", "確定", "[19]"],
    [16, "⑦ ポータル Web API", "有効化の要否", "サイト設定",
     "必要がなければ有効化しない。有効化する場合は対象テーブル・列・操作を限定し、fields に * を指定しない",
     "Dataverse への広いアクセス経路が開く", "確定", "[19][21]"],
    [17, "⑧ HTTP ヘッダー", "CORS / セキュリティヘッダー", "ポータル管理アプリ > サイト設定",
     "サイトチェッカーの HTTP ヘッダー項目に従って設定", "XSS、クリックジャッキング", "確定", "[18]"],
    [18, "⑨ WAF", "Web Application Firewall", "サイトの詳細 > セキュリティ",
     "Azure Front Door ベース。防止（Prevention）モードで動作。追加ライセンス不要",
     "一般的な Web 攻撃（XSS・LFI・RFI・セッション固定・プロトコル攻撃）の素通し", "確定", "[20]"],
    [19, "⑨ WAF", "カスタムルール", "同上",
     "ジオロケーション・IP アドレス・リクエスト URI で許可/ブロック/レート制限",
     "WAF 有効時はプラットフォームの IP 制限機能が使えないため、IP 制限はカスタムルールで実装する", "確定", "[20]"],
    [20, "⑨ CDN", "コンテンツ配信ネットワーク", "同上",
     "WAF と同じ Front Door プロファイルを再利用。追加ライセンス不要", "－", "確定", "[20]"],
    [21, "⑩ セキュリティスキャン", "ディープスキャン", "セキュリティワークスペース",
     "「認証されたページをスキャンに含める」にチェックし、テスト用資格情報を入力して実行する。レポートは英語のみ",
     "XSS・安全でないライブラリの見逃し", "確定", "[18]"],
    [22, "公開前検証", "越境アクセステスト", "－",
     "別の施主アカウントでログインし、URL のレコード ID を書き換えて他人のレコードにアクセスできないことを確認する",
     "レコード単位の権限不備の見逃し", "推測", "－"],
    [23, "公開前検証", "未ログインアクセステスト", "－",
     "未ログイン状態で各ページの URL を直接叩いてアクセスできないことを確認する", "認証バイパス", "推測", "－"],
    [24, "公開前検証", "第三者診断の要否", "－",
     "ペネトレーションテストの可否・手続きは Microsoft のクラウドサービス侵入テスト規約に従う必要がある",
     "－", "未確認", "－"],
    [25, "環境分離", "ポータル用環境の分離", "Power Platform 管理センター",
     "社内業務用 Dataverse と同じ環境に外部公開サイトを置かない",
     "設定ミス1件の影響範囲が社内データ全体に及ぶ", "推測", "－"],
]
write_table(ws, 1, HD, WD, rows, conf_col=7, src_col=8, num_cols=(1,),
            title="Power Pages セキュリティ設定項目",
            note="Power Pages のレコード単位セキュリティは「既定では守られない」。作り手がテーブルのアクセス許可を"
                 "正しく設計しない限り露出する製品特性であり、公開判定を運用プロセスとして定めることが前提となる。")

# ------------------------------------------------------------ 07 費用モデル
ws = wb.create_sheet("07_費用モデル")
setup_sheet(ws)
ws["A1"] = "概算費用モデル（段階導入）"
ws["A1"].font = F_TITLE
ws["A2"] = ("想定企業（従業員約3,000名・全国60支店）を前提とした試算。数量・単価（青字・黄色塗りのセル）を"
            "書き換えると月額・年額・小計・合計が再計算される。税別・年間契約の月額換算。")
ws["A2"].font = F_SMALL
ws["A2"].alignment = AL_WRAP
ws["A3"] = ("【凡例】青字・黄色塗り＝入力セル（数量・単価）／黒字＝数式による計算結果。"
            "米ドル建て SKU は 1 USD = 150 円で換算した参考値を単価に入れている。")
ws["A3"].font = F_SMALL
ws["A3"].alignment = AL_WRAP

HD = ["No", "ステージ", "区分", "項目", "数量", "単位", "単価(月額)", "月額", "年額", "合計対象", "備考"]
WD = [5, 10, 16, 40, 9, 11, 13, 14, 15, 10, 52]
head_row = 5
for i, h in enumerate(HD, start=1):
    ws.cell(row=head_row, column=i, value=h)
style_header(ws, head_row, len(HD))
for i, w in enumerate(WD, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w

data = [
    # ステージ, 区分, 項目, 数量, 単位, 単価, 合計対象, 備考
    ("ステージ1", "ライセンス", "一般利用者の Power Apps / Power Automate 利用（Microsoft 365 付帯権利）",
     3000, "ユーザー", 0, "Y", "標準コネクタのみ。追加費用なし。PPR 上限は 6,000/日/ユーザー"),
    ("ステージ1", "ライセンス", "Power Apps Premium（情報システム部門の開発者）",
     5, "ユーザー", 2998, "Y", "ソリューション運用・環境変数・マネージド環境のため"),
    ("ステージ1", "ライセンス", "Power Automate Premium（基幹連携フローの所有者／運用者）",
     2, "ユーザー", 2248, "Y", "プレミアムコネクタ／ゲートウェイの使用権"),
    ("ステージ2", "ライセンス", "Power Automate Process（自社 VM で無人 RPA を3本並列）",
     3, "ボット", 22488, "Y", "同時実行したい本数だけ必要"),
    ("ステージ2", "代替案", "（代替）Power Automate Hosted Process にする場合",
     3, "ボット", 32233, "N", "自社 VM 不要。差額は1体あたり月 ¥9,745。合計には含めない"),
    ("ステージ3", "ライセンス", "Power Pages 認証済みユーザー（月間アクティブ1万人＝100パック・階層2）",
     100, "パック", 11250, "Y", "$75/パックの参考円換算。月間アクティブ数に直結し、繰越不可"),
    ("ステージ3", "ライセンス", "Power Pages 匿名ユーザー（月間3万ユニーク＝60パック・階層2）",
     60, "パック", 5625, "Y", "$37.50/パックの参考円換算"),
    ("ステージ3", "容量", "Dataverse データベース容量追加", 50, "GB", 5997, "Y", "想定 50GB"),
    ("ステージ4", "ライセンス", "Dynamics 365 Sales Professional（重点支店の営業に先行導入）",
     200, "ユーザー", 9745, "Y", "営業900名全員に Sales Enterprise を配ると年約17億円規模になる"),
    ("ステージ4", "ライセンス", "Dynamics 365 Field Service（アフター現場担当）",
     300, "ユーザー", 15742, "Y", ""),
    ("ステージ4", "ライセンス", "Dynamics 365 Field Service Contractor（協力業者の施工担当）",
     500, "ユーザー", 7496, "Y", ""),
    ("ステージ4", "ライセンス", "Resource Scheduling Optimization（訪問最適化）",
     300, "リソース", 4497, "Y", ""),
    ("ステージ4", "ライセンス", "Dynamics 365 Customer Service Enterprise（コールセンター）",
     40, "ユーザー", 15742, "Y", ""),
]
r = head_row + 1
first_data = r
for n, (stg, kbn, item, qty, unit, price, incl, note) in enumerate(data):
    ws.cell(row=r, column=1, value=n + 1)
    ws.cell(row=r, column=2, value=stg)
    ws.cell(row=r, column=3, value=kbn)
    ws.cell(row=r, column=4, value=item)
    ws.cell(row=r, column=5, value=qty)
    ws.cell(row=r, column=6, value=unit)
    ws.cell(row=r, column=7, value=price)
    ws.cell(row=r, column=8, value="=E%d*G%d" % (r, r))
    ws.cell(row=r, column=9, value="=H%d*12" % r)
    ws.cell(row=r, column=10, value=incl)
    ws.cell(row=r, column=11, value=note)
    for c in range(1, len(HD) + 1):
        cell = ws.cell(row=r, column=c)
        cell.border = BORDER
        cell.font = F_BODY
        cell.alignment = AL_WRAP
        if c in (5, 7):
            cell.font = F_INPUT
            cell.fill = FILL_INPUT
            cell.alignment = AL_R
            cell.number_format = "#,##0"
        elif c in (8, 9):
            cell.alignment = AL_R
            cell.number_format = '¥#,##0'
        elif c in (1, 10):
            cell.alignment = AL_WRAP_C
        elif n % 2 == 1:
            cell.fill = FILL_ALT
    r += 1
last_data = r - 1
ws.freeze_panes = ws.cell(row=head_row + 1, column=1)

# --- 集計ブロック
r += 1
ws.cell(row=r, column=1, value="集計").font = F_H2
r += 1
sum_head = ["区分", "月額", "年額", "備考"]
sum_w = [40, 16, 18, 70]
for i, h in enumerate(sum_head, start=1):
    ws.cell(row=r, column=i + 1, value=h)
style_header(ws, r, 5)
ws.cell(row=r, column=1, value="")
srow = r
r += 1
rng = "$B$%d:$B$%d" % (first_data, last_data)
inc = "$J$%d:$J$%d" % (first_data, last_data)
sums = [
    ("ステージ1 小計", 'SUMIFS($H$%d:$H$%d,%s,"ステージ1",%s,"Y")' % (first_data, last_data, rng, inc),
     "SharePoint リスト方式のみ（追加費用を最小化）"),
    ("ステージ2 小計（ステージ2分のみ）",
     'SUMIFS($H$%d:$H$%d,%s,"ステージ2",%s,"Y")' % (first_data, last_data, rng, inc),
     "無人 RPA。自社 VM の費用・運用工数は別途"),
    ("ステージ3 小計（ステージ3分のみ）",
     'SUMIFS($H$%d:$H$%d,%s,"ステージ3",%s,"Y")' % (first_data, last_data, rng, inc),
     "Power Pages。月間アクティブ数の変動で大きく増減する"),
    ("ステージ4 小計（ステージ4分のみ）",
     'SUMIFS($H$%d:$H$%d,%s,"ステージ4",%s,"Y")' % (first_data, last_data, rng, inc),
     "Dynamics 365。先行導入の一部範囲のみの試算"),
]
sum_rows = []
for label, formula, note in sums:
    ws.cell(row=r, column=2, value=label)
    ws.cell(row=r, column=3, value="=" + formula)
    ws.cell(row=r, column=4, value="=C%d*12" % r)
    ws.cell(row=r, column=5, value=note)
    sum_rows.append(r)
    for c in range(2, 6):
        cell = ws.cell(row=r, column=c)
        cell.border = BORDER
        cell.font = F_BODY
        cell.alignment = AL_R if c in (3, 4) else AL_WRAP
        if c in (3, 4):
            cell.number_format = '¥#,##0'
    r += 1
ws.cell(row=r, column=2, value="累計（ステージ1〜4・合計対象のみ）")
ws.cell(row=r, column=3, value="=SUM(C%d:C%d)" % (sum_rows[0], sum_rows[-1]))
ws.cell(row=r, column=4, value="=C%d*12" % r)
ws.cell(row=r, column=5, value="合計対象が「N」の代替案（Hosted Process）は含まない")
for c in range(2, 6):
    cell = ws.cell(row=r, column=c)
    cell.border = BORDER
    cell.font = F_BODY_B
    cell.fill = FILL_SUB
    cell.alignment = AL_R if c in (3, 4) else AL_WRAP
    if c in (3, 4):
        cell.number_format = '¥#,##0'
for i, w in enumerate([5] + sum_w, start=1):
    if i > 1:
        ws.column_dimensions[get_column_letter(i)].width = max(
            ws.column_dimensions[get_column_letter(i)].width or 0, w)
r += 2
ws.cell(row=r, column=1, value=(
    "※ 本試算は想定企業プロファイルに基づく推測値であり、実際の必要数は業務要件と利用実態で変動する。"
    "Power Pages は「登録者数」ではなく「その月に実際にアクセスしたユニークユーザー数」で課金されるため、"
    "点検案内の一斉発送などで月間アクティブが跳ねると、その月のピークに合わせた容量購入が必要になる。"))
ws.cell(row=r, column=1).font = F_SMALL
ws.cell(row=r, column=1).alignment = AL_WRAP

# ------------------------------------------------------------ 09 kintone
ws = wb.create_sheet("09_連携_kintone")
setup_sheet(ws)
HD = ["No", "分類", "項目", "値・仕様", "備考・設計上の意味", "確度", "出典"]
WD = [5, 20, 34, 40, 72, 7, 10]
rows = [
    [1, "コネクタ", "コネクタ名", "kintone（プレビュー）", "プレビュー表記のままの SLA・サポート範囲は未確認", "確定", "[24]"],
    [2, "コネクタ", "発行元", "Kintone（サイボウズ）", "Microsoft 製ではない", "確定", "[24]"],
    [3, "コネクタ", "ライセンス区分", "Premium", "Power Apps / Power Automate / Copilot Studio。Logic Apps では Standard", "確定", "[24]"],
    [4, "コネクタ", "利用不可リージョン", "米国政府(GCC/GCC High)、中国(21Vianet)、米国国防総省(DoD)", "－", "確定", "[24]"],
    [5, "コネクタ", "接続パラメーター", "kintone ドメインのみ", "－", "確定", "[24]"],
    [6, "コネクタ", "接続の共有", "共有不可", "Power Apps を共有しても相手は新しい接続を明示的に作成する必要がある", "確定", "[24]"],
    [7, "コネクタ", "スロットリング", "100 呼び出し / 60 秒 / 接続", "－", "確定", "[24]"],
    [8, "アクション", "提供されるアクション", "2種類のみ（AddRecord / UpdateRecord）",
     "レコード取得アクションが存在しないため、参照系は REST API 併用が事実上必須", "確定", "[24]"],
    [9, "トリガー", "提供されるトリガー", "5種類（レコード追加／更新／削除／コメント投稿／プロセス管理の状態更新）",
     "いずれも Webhook ベース。任意タイミングでの問い合わせはできない", "確定", "[24]"],
    [10, "前提条件", "cybozu.com 共通管理", "「外部サービス連携」の有効化が必要",
     "システム管理権限が必要", "確定", "[25]"],
    [11, "前提条件", "Webhook 送信", "有効化が必要", "－", "確定", "[25]"],
    [12, "制限", "ゲストスペース", "使用不可", "社外共有用のゲストスペースを連携対象にできない", "確定", "[25]"],
    [13, "制限", "サブテーブルフィールド", "取得・設定ともに不可", "明細行を持つアプリの連携は公式コネクタでは成立しない", "確定", "[25]"],
    [14, "制限", "設定できないフィールド",
     "チェックボックス、複数選択、ユーザー／組織／グループ選択、関連レコード",
     "取得はできるが設定できない。書き戻し要件があると詰まる", "確定", "[25]"],
    [15, "制限", "添付ファイル", "メタデータのみ（実体は返らない）",
     "図面・写真の受け渡しには REST API の別途実装が必要", "確定", "[25]"],
    [16, "制限", "kintone 側の IP アドレス制限", "アクションの実行がブロックされる",
     "トリガーのみの利用は可能。セキュリティ設定との両立を事前検討する", "確定", "[25]"],
    [17, "制限", "Webhook 通知", "60 通知 / 分 / ドメイン",
     "一括更新時に通知が欠落しうる。日次フル突合との二重構成を推奨", "確定", "[25]"],
    [18, "制限", "実行者", "Power Automate の設定者＝リクエストの実行者",
     "kintone 側の更新者がすべて設定者になり、監査証跡が実態と乖離する", "確定", "[25]"],
    [19, "制限", "エラー処理", "Webhook 側にリトライ・通知機能なし",
     "Power Automate の再試行ポリシーで補うが、標準の通知は設定者にしか届かない", "確定", "[25]"],
    [20, "kintone 側 API", "同時接続数（同時リクエスト数）", "100 / ドメイン",
     "101件目以降はエラー。原因アプリだけでなくドメイン全体の REST API がエラーになる。"
     "Apply to each の並列度は 1〜4 に制限すべき", "確定", "[26]"],
    [21, "kintone 側 API", "1日の API リクエスト数（スタンダードコース）", "10,000 / アプリ",
     "超過時は cybozu.com ストア管理者へ警告メール。リクエスト自体はエラーにならない", "確定", "[27]"],
    [22, "kintone 側 API", "1日の API リクエスト数（ワイドコース）", "100,000 / アプリ",
     "数万件規模のフル同期は上限に到達しやすいため差分同期を前提にする", "確定", "[27]"],
    [23, "kintone 側 API", "offset 上限 / カーソル API 仕様", "未確認",
     "大量データのページング実装時は cybozu developer network で確認が必要", "未確認", "[41]"],
    [24, "構築方式", "方式A：公式コネクタ", "書き込み・イベント検知のみ",
     "前提設定（外部サービス連携・Webhook）が必要", "確定", "[24][25]"],
    [25, "構築方式", "方式B：HTTP アクション＋REST API", "参照系を含む全操作",
     "API トークンはアプリ単位。Key Vault へ格納し平文で持たない。limit/offset でページング", "確定", "[41]"],
    [26, "構築方式", "方式C：カスタムコネクタ（推奨）", "認証とホスト URL を1か所に集約",
     "DLP の「ビジネス」グループへ分類し、ソリューションに含めて環境間搬送する", "推測", "－"],
    [27, "構築方式", "方式D：kintone Webhook →「HTTP 要求の受信時」", "細かい制御が必要な場合",
     "受信 URL が知られると誰でも起動できる。ペイロード検証または API Management での保護が必要", "推測", "－"],
    [28, "ライセンス", "Microsoft 側", "Power Automate Premium（¥2,248）または Power Apps Premium（¥2,998）",
     "Power Apps から直接 kintone を扱う場合はアプリ利用者全員に必要、かつ接続を共有できない", "確定", "[24][5]"],
    [29, "ライセンス", "kintone 側", "外部サービス連携の利用に追加費用は不要",
     "ただし1日の API リクエスト上限がコースで異なる。各コースの料金は未確認", "未確認", "[27]"],
]
write_table(ws, 1, HD, WD, rows, conf_col=6, src_col=7, num_cols=(1,),
            title="kintone 連携パラメータ",
            note="公式コネクタには「レコード取得」アクションが存在しない（追加・更新の2種のみ）。"
                 "この一点が方式選定を決めるため、参照要件の有無を最初に確認すること。")

# ------------------------------------------------------------ 10 Oracle
ws = wb.create_sheet("10_連携_Oracle")
setup_sheet(ws)
HD = ["No", "分類", "項目", "値・仕様", "備考・設計上の意味", "確度", "出典"]
WD = [5, 20, 34, 40, 72, 7, 10]
rows = [
    [1, "コネクタ", "コネクタ名 / 発行元", "Oracle Database / Microsoft", "－", "確定", "[28]"],
    [2, "コネクタ", "ライセンス区分", "Premium", "Power Apps / Power Automate / Copilot Studio。Logic Apps では Standard", "確定", "[28]"],
    [3, "コネクタ", "接続先", "オンプレミスの Oracle Database、または Oracle をインストールした Azure VM", "－", "確定", "[28]"],
    [4, "前提条件", "対応 Oracle バージョン", "Oracle 9 以降", "－", "確定", "[28]"],
    [5, "前提条件", "Oracle Data Access Client", "ODAC 11.2 以降", "－", "確定", "[28]"],
    [6, "前提条件", "オンプレミスデータゲートウェイ", "必須",
     "常時起動のサーバーへ導入。スリープ・電源断のある端末に入れない。可用性が要る場合はクラスター構成", "確定", "[28][39]"],
    [7, "前提条件", "Oracle クライアント", "64ビット Oracle Data Provider for .NET（Windows インストーラー版）",
     "xcopy 版はゲートウェイで動作しない。確認は PowerShell の DbProviderFactories::GetFactoryClasses()", "確定", "[28]"],
    [8, "前提条件", "環境変数", "ORA_NCHAR_LITERAL_REPLACE = TRUE",
     "NCHAR/NVARCHAR/NCLOB 列へのデータ損失防止。設定後にゲートウェイサービス(PBIEgwService)を再起動", "確定", "[28]"],
    [9, "接続", "サーバー指定形式", "ServerName:Port/SID", "共有可能な接続", "確定", "[28]"],
    [10, "上限", "スロットリング", "1,500 呼び出し / 60 秒 / 接続", "－", "確定", "[28]"],
    [11, "上限", "同時処理リクエスト数", "200 / 接続", "－", "確定", "[28]"],
    [12, "上限", "同時転送量", "30 MB / 接続", "－", "確定", "[28]"],
    [13, "上限", "応答サイズ", "8 MB", "数万件の一括取得は不可能。ページング前提の設計にする", "確定", "[28]"],
    [14, "上限", "要求サイズ", "2 MB", "－", "確定", "[28]"],
    [15, "上限", "実行時間", "110 秒でタイムアウト",
     "大量データの集計クエリは容易に超える。ビュー化またはファイル連携に切り替える", "確定", "[28]"],
    [16, "上限", "デザイン時のテーブル一覧表示", "2,048 件まで", "既定のページサイズ", "確定", "[28]"],
    [17, "制限", "複合キーを持つテーブル", "非サポート",
     "長年運用された基幹テーブルは複合主キーを持つことが多い。該当時は行操作アクションが使えずネイティブクエリに限定される",
     "確定", "[28]"],
    [18, "制限", "主キーのないテーブル", "非サポート", "「キー列が定義されていません」エラーになる", "確定", "[28]"],
    [19, "制限", "入れ子になったオブジェクト型", "非サポート", "－", "確定", "[28]"],
    [20, "制限", "非スカラー値を返すデータベース関数 / Oracle Functions", "非サポート（UI に表示されない）", "－", "確定", "[28]"],
    [21, "制限", "ストアドプロシージャの OUT パラメーター", "非サポート", "－", "確定", "[28]"],
    [22, "制限", "ストアドプロシージャの戻り値", "結果を返さないため使用できない",
     "シーケンス採番の結果を戻せない点に注意", "確定", "[28]"],
    [23, "制限", "ネイティブクエリ", "ゲートウェイ 3000.63.4 以降が必要", "－", "確定", "[28]"],
    [24, "制限", "ネイティブクエリ：RefCursor / OUT パラメーター", "非サポート", "－", "確定", "[28]"],
    [25, "制限", "ネイティブクエリ：結果セット", "1つのみ", "－", "確定", "[28]"],
    [26, "制限", "クエリ述語に使えない型", "DATE / TIMESTAMP / TIMESTAMP WITH (LOCAL) TIME ZONE", "－", "確定", "[28]"],
    [27, "制限", "挿入・更新の応答", "操作の入力プロパティのみを返す", "完全な項目は返らない", "確定", "[28]"],
    [28, "制限", "行の挿入時の主キー", "既定値・自動採番があっても明示的な値の指定が必要",
     "先に SELECT seq.NEXTVAL FROM DUAL で採番するか、ストアドプロシージャ内で完結させる", "確定", "[28]"],
    [29, "制限", "決定的なページング", "主キーが必要", "－", "確定", "[28]"],
    [30, "制限", "トリガー", "提供されない",
     "Oracle 側の変更を起点にした連携はできず、Power Automate 側のスケジュール実行（ポーリング）で実現する", "確定", "[28]"],
    [31, "アクション", "提供されるアクション",
     "Oracle クエリの実行 / ストアドプロシージャの実行 / テーブルの取得 / 行の取得(単一・複数) / 挿入 / 更新 / 削除",
     "行の取得は OData 形式の $filter / $orderby / $top / $skip / $select に対応", "確定", "[28]"],
    [32, "代替方式", "中間テーブル方式（第一候補）", "Oracle 側に連携専用のビュー／テーブルを用意",
     "複合キー・型の問題をここで吸収できる。基幹側の開発が必要", "推測", "－"],
    [33, "代替方式", "ファイル連携（CSV / SFTP）", "110秒・8MB 制限を超える抽出向け",
     "SFTP コネクタはプレミアム。SharePoint 経由なら標準コネクタで済む", "確定", "[5]"],
    [34, "代替方式", "Dataverse 仮想テーブル", "Oracle 対応状況は未確認",
     "仮想コネクタプロバイダーは SQL Server コネクタ対応から開始。未対応ならカスタムデータプロバイダーの開発が必要",
     "未確認", "[38]"],
    [35, "代替方式", "Azure Data Factory / Microsoft Fabric", "BI・分析用途、大量データ", "Azure / Fabric の費用が別途発生", "推測", "－"],
    [36, "代替方式", "Azure Functions ＋ カスタムコネクタ", "コネクタ制限の回避",
     "複合キー・OUT パラメーター・複数結果セットの制約を回避できる。開発・運用負担は増える", "推測", "－"],
    [37, "ライセンス", "Microsoft 側", "Power Automate Premium（¥2,248）または Power Apps Premium（¥2,998）",
     "オンプレミスデータゲートウェイの使用権は Premium / Process / Hosted Process に含まれる", "確定", "[3][5]"],
    [38, "ライセンス", "Power Apps から直接 Oracle を使う場合", "アプリ利用者全員に Power Apps Premium",
     "3,000名規模なら月900万円規模。Power Automate 経由に寄せる構成が妥当", "推測", "[5]"],
    [39, "ライセンス", "Oracle 側", "未確認",
     "Named User Plus / Processor 等のライセンス条件への影響は Oracle 社または代理店への確認が必要", "未確認", "－"],
    [40, "その他", "Power Apps での委任可能な関数一覧", "未確認",
     "SharePoint・SQL Server・Dataverse・Salesforce には公式一覧があるが、Oracle については確認できず", "未確認", "[15]"],
]
write_table(ws, 1, HD, WD, rows, conf_col=6, src_col=7, num_cols=(1,),
            title="Oracle Database 連携パラメータ",
            note="実務で効くのは「複合キー非対応」「110秒タイムアウト」「応答 8MB」の3点。"
                 "既存基幹テーブルを直接触らず、連携専用ビューを切って制約を吸収する構成を第一候補とする。")

# ------------------------------------------------------------ 11 Copilot
ws = wb.create_sheet("11_連携_Copilot")
setup_sheet(ws)
HD = ["No", "分類", "機能 / 項目", "標準の請求レート", "M365 Copilot ライセンス保有者", "備考", "確度", "出典"]
WD = [5, 22, 44, 22, 26, 62, 7, 9]
rows = [
    [1, "課金レート", "従来型（クラシック）の回答", "1 Copilot クレジット", "無料", "－", "確定", "[12]"],
    [2, "課金レート", "生成回答", "2 Copilot クレジット", "無料",
     "エージェントビルダーで作成され、テナントグラフの基礎を使わない場合を除き課金", "確定", "[12]"],
    [3, "課金レート", "エージェントアクション", "5 Copilot クレジット", "無料",
     "トリガー、詳細な推論、トピック遷移などの手順", "確定", "[12]"],
    [4, "課金レート", "テナントグラフのグラウンディング", "10 Copilot クレジット", "無料",
     "エージェントごとにオン／オフ可能", "確定", "[12]"],
    [5, "課金レート", "エージェントフローアクション（100 アクションあたり）", "13 Copilot クレジット",
     "無料（条件付き）", "「エージェントがフローを呼び出すとき」トリガーの実行に限る", "確定", "[12]"],
    [6, "課金レート", "テキストと生成 AI ツール（基本）／10 回答ごと", "1 Copilot クレジット", "無料",
     "1Kトークンあたり 0.1 クレジット", "確定", "[12]"],
    [7, "課金レート", "テキストと生成 AI ツール（標準）／10 回答ごと", "15 Copilot クレジット", "無料",
     "1Kトークンあたり 1.5 クレジット", "確定", "[12]"],
    [8, "課金レート", "テキストと生成 AI ツール（プレミアム）／10 回答ごと", "100 Copilot クレジット", "無料",
     "1Kトークンあたり 10 クレジット。推論モデル利用時にも適用される", "確定", "[12]"],
    [9, "課金レート", "コンテンツ処理ツール／ページごと", "8 Copilot クレジット", "無料", "－", "確定", "[12]"],
    [10, "課金レート", "コンピューター操作エージェント（CUA）", "エージェントアクションのレート",
     "無料に含まれない", "M365 Copilot USL の対象外", "確定", "[12]"],
    [11, "課金レート", "クラシック音声（1分あたり）", "10 Copilot クレジット", "－", "－", "確定", "[12]"],
    [12, "課金レート", "GenAI 音声（1分あたり）", "35 Copilot クレジット", "－", "－", "確定", "[12]"],
    [13, "課金レート", "プレミアム GenAI 音声（1分あたり）", "75 Copilot クレジット", "－", "－", "確定", "[12]"],
    [14, "課金方式", "Copilot クレジットの取得方法",
     "従量課金メーター / 事前購入プラン(CCCU) / 前払いパック サブスクリプション", "－",
     "2025-09-01 にメッセージから Copilot クレジットへ変更（数量・単価に変更なし）", "確定", "[11]"],
    [15, "課金方式", "未使用クレジットの繰越", "不可", "－", "月次で失効する", "確定", "[11]"],
    [16, "容量強制", "超過時の発動条件", "前払いキャパシティの 125%", "－",
     "カスタムエージェントが無効化される。進行中の会話は中断されない", "確定", "[12]"],
    [17, "容量強制", "エージェントフローの強制", "前払い容量を使い切った時点", "－",
     "新規のフロー実行のみブロック。エージェント自体は無効化されない", "確定", "[12]"],
    [18, "容量強制", "環境単位の割当", "割当済み環境は他環境の超過の影響を受けない", "－",
     "重要エージェントは専用環境に隔離し、実験用は別環境へ分ける", "確定", "[12]"],
    [19, "容量強制", "従量課金を設定した環境", "超過強制の対象外", "－", "超過分は Azure サブスクリプションに課金", "確定", "[12]"],
    [20, "統制", "エージェント単位の月間上限", "Power Platform 管理センターで設定可", "－",
     "ライセンス > Copilot Studio > 管理エージェント", "確定", "[12]"],
    [21, "区分", "Power Automate クラウドフロー", "Copilot クレジットを消費しない", "－",
     "Power Automate ライセンスを使用し、Copilot Studio の強制・請求の対象外", "確定", "[12]"],
    [22, "区分", "テスト実行", "容量を消費しない", "－", "フローデザイナー／エージェントのテストチャットからの実行", "確定", "[12]"],
    [23, "ライセンス", "M365 Copilot に含まれるもの",
     "Copilot Chat、M365 アプリ内 Copilot、SharePoint エージェント、Copilot Studio のエージェント機能、Copilot 分析、SharePoint アドバンストマネジメント",
     "－", "無償扱いはフェアユースの制限の対象。Microsoft は制限を更新する権利を留保", "確定", "[11]"],
    [24, "宣言型エージェント", "実行基盤", "M365 Copilot のオーケストレーター・基盤モデル", "－",
     "公開先は M365 Copilot と SharePoint。RAI 検証チェックに合格する必要がある", "確定", "[32]"],
    [25, "宣言型エージェント", "国内クラウド対応",
     "GCC は完全サポート／GCC High は Agents Toolkit 製＋Agent Builder／DoD は Agents Toolkit 製のみ", "－",
     "－", "確定", "[32]"],
    [26, "Agents SDK", "対応言語", "C#(.NET 8.0) / JavaScript(Node.js 18+) / Python(3.9〜3.11)", "－",
     "AI サービス非依存。SDK 自体は「何を答えるか」を決めない", "確定", "[31]"],
    [27, "Agents Toolkit", "提供形態", "VS Code 拡張 / Visual Studio ワークロード / CLI", "－",
     "Teams Toolkit の進化版。Agents Playground でローカルテスト可（開発者テナント・トンネリング不要）", "確定", "[30]"],
    [28, "Agents Toolkit", "ツール自体の費用", "なし", "－",
     "カスタムエンジンエージェントの運用には Azure ホスティング費用＋AI サービス従量課金が別途発生", "確定", "[30][31]"],
    [29, "未確認", "Copilot クレジット前払いパックの日本円価格・数量", "未確認", "－",
     "Microsoft Copilot Studio ライセンスガイドでの確認が必要", "未確認", "[34]"],
    [30, "未確認", "カスタムエンジンエージェントを M365 Copilot チャネルで使う際の課金", "未確認", "－",
     "公開情報から確定情報を確認できず", "未確認", "[34]"],
]
write_table(ws, 1, HD, WD, rows, conf_col=7, src_col=8, num_cols=(1,),
            title="Microsoft 365 Copilot / Copilot Studio 課金パラメータ",
            note="社内利用（従業員向け）で M365 Copilot ライセンス保有者が使う限り、主要機能はゼロレート。"
                 "ライセンス未保有者の利用と、CUA・他トリガーのエージェントフローがクレジット消費の主因になる。")

# ------------------------------------------------------------ 12 未確認事項
ws = wb.create_sheet("12_未確認事項")
setup_sheet(ws)
HD = ["No", "出典文書", "該当箇所", "未確認事項", "状況", "確認先の目安"]
WD = [5, 14, 14, 56, 74, 40]
rows = [
    [1, "本編", "2-3 / 9-1", "Power Platform Requests アドオンの単価と増加量",
     "公式ドキュメント内で「月額50ドルで10,000回」と「アドオン1つで50,000増加」という相互に矛盾する記述が存在する",
     "見積で確認（リセラー／Microsoft）"],
    [2, "本編", "8-4", "Dynamics 365 Team Members の日本円価格",
     "公式日本語価格ページに表示がなく取得できなかった", "Microsoft 公式価格ページ／リセラー見積"],
    [3, "本編", "8-4", "Dynamics 365「アタッチライセンス」の日本円価格",
     "ベース＋アタッチのモデル自体は公式に確認できるが、価格は未取得", "Microsoft 公式価格ページ／リセラー見積"],
    [4, "本編", "8-2", "Dynamics 365 Customer Insights の日本円価格",
     "公式ページから取得できなかった", "Microsoft 公式価格ページ／リセラー見積"],
    [5, "本編", "7-3", "Microsoft Entra 外部 ID の課金額（Power Pages の認証基盤として使う場合）",
     "Azure 側の MAU 課金であり、Power Pages ライセンスとは別枠。実額は未確認", "Azure 料金ページ"],
    [6, "本編", "7-6", "Power Pages に対する顧客主導のペネトレーションテストの可否・手続き",
     "Microsoft のクラウドサービス侵入テスト規約に従う必要があるが、現行規約の詳細を確認していない",
     "Microsoft クラウドサービス侵入テスト規約／自社契約条件"],
    [7, "本編", "6-2 / 9-3", "無人 RPA で Microsoft 365 を自動操作する際の「無人ライセンス」の SKU と価格",
     "公式 FAQ に「必要になる場合がある」と記載があるのみ", "Microsoft 製品使用条件（Product Terms）"],
    [8, "本編", "4-4", "住宅業界における施工写真・検査記録の法定保存年限",
     "住宅瑕疵担保履行法・品確法・各社の保証制度に依存し、一律に決められない", "法務・品質保証部門"],
    [9, "本編", "11-1", "住宅販売企業における Power Platform 導入の公開事例",
     "建設業・エンジニアリング業の Power Apps 活用事例は複数あるが、住宅販売を主業とする企業の事例を一次情報で確認できなかった。本書の事例はすべて想定モデル",
     "－"],
    [10, "本編", "9-1 / 別紙 3-9", "Microsoft 365 Copilot の日本円価格（¥4,497/ユーザー/月）",
     "複数の日本語二次情報で一致して記載されているが、Microsoft 公式価格ページからの直接確認に至っていない",
     "Microsoft 公式価格ページ／リセラー見積"],
    [11, "別紙", "0-2", "「Microsoft365 Agentkit」という名称の製品の実在",
     "該当する公式製品を確認できなかったため、Microsoft 365 Agents Toolkit / Agents SDK として扱った",
     "依頼元への意図確認"],
    [12, "別紙", "1-1", "「HTTP 要求の受信時」（Request）トリガーのライセンス区分",
     "公式リファレンスから直接確認できなかった", "Power Automate のコネクタ一覧（Premium 表示の有無）"],
    [13, "別紙", "2-5 / 2-8", "kintone REST API の offset 上限値、カーソル API の仕様",
     "公式の該当ページを取得できなかった", "cybozu developer network"],
    [14, "別紙", "2-5 / 2-8", "OAuth 2.0 を用いた kintone 向けカスタムコネクタの公式構成手順",
     "サイボウズ側・Microsoft 側いずれの公式手順も確認できず", "サイボウズ／Microsoft"],
    [15, "別紙", "2-7 / 2-8", "kintone の各契約コースの料金", "確認していない", "サイボウズ公式サイト"],
    [16, "別紙", "2-8", "kintone コネクタが「プレビュー」表記である状態での SLA・サポート範囲",
     "確認できず", "サイボウズ／Microsoft"],
    [17, "別紙", "3-9", "Copilot クレジット前払いパックの日本円価格とパック数量",
     "公式ページから確認できなかった", "Microsoft Copilot Studio ライセンスガイド"],
    [18, "別紙", "4-6 / 4-7", "カスタムエンジンエージェントを M365 Copilot チャネルで利用する際の課金の扱い",
     "確定情報を確認できなかった", "Microsoft Copilot Studio ライセンスガイド／M365 Copilot ライセンス条項"],
    [19, "別紙", "4-7", "Agents Toolkit で作成した宣言型エージェントの動作確認に必要な最小ライセンス構成",
     "開発者テナントで代替可能かを含め未確認", "Microsoft Learn／Microsoft 365 開発者プログラム"],
    [20, "別紙", "5-5 / 5-8", "Power Apps における Oracle Database コネクタの委任可能な関数一覧",
     "公式一覧が見つからなかった（SharePoint・SQL Server・Dataverse・Salesforce には存在する）", "Microsoft Learn"],
    [21, "別紙", "5-6 / 5-8", "Dataverse 仮想テーブルの仮想コネクタプロバイダーの Oracle 対応状況",
     "SQL Server コネクタ対応から開始された旨は確認できたが、Oracle 対応は確認できず", "Power Platform リリース計画／Microsoft Learn"],
    [22, "別紙", "5-7 / 5-8", "Power Platform からの接続が Oracle Database のライセンス条件に与える影響",
     "Oracle 社との契約事項であり、公開情報からは判断できない", "Oracle 社／販売代理店"],
    [23, "別紙", "5-8", "Oracle Autonomous Database / Oracle Database@Azure への接続要件の差異",
     "確認していない", "Microsoft Learn／Oracle"],
    [24, "共通", "－", "価格・仕様の改定",
     "per app の販売終了、AI Builder クレジットの削除予告、Copilot Studio の課金単位変更など、直近1年で複数の重要変更が発生している",
     "年度計画策定時に最新のライセンスガイドを再確認"],
]
write_table(ws, 1, HD, WD, rows, num_cols=(1,),
            title="未確認事項一覧（24件）",
            note="本調査で公開情報から確認できなかった事項。これらは「分からない」が回答であり、"
                 "導入判断に影響する項目はベンダーまたは販売代理店への確認を推奨する。")

# ------------------------------------------------------------ 13 出典一覧
ws = wb.create_sheet("13_出典一覧")
setup_sheet(ws)
HD = ["No", "分類", "資料名", "発行元", "URL", "主な参照箇所"]
WD = [6, 20, 62, 22, 76, 30]
SOURCES = [
    (1, "ライセンス・価格", "Power Apps: 料金プラン", "Microsoft（日本語）",
     "https://www.microsoft.com/ja-jp/power-platform/products/power-apps/pricing", "03, 04"),
    (2, "ライセンス・価格", "Important update to Power Apps per app license", "Microsoft Licensing",
     "https://www.microsoft.com/en-us/licensing/news/power-app-per-app-end-of-sale", "03"),
    (3, "ライセンス・価格", "Power Automate ライセンスの種類", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-platform/admin/power-automate-licensing/types", "03, 04, 05"),
    (4, "ライセンス・価格", "Power Automate: 料金プラン", "Microsoft（日本語）",
     "https://www.microsoft.com/ja-jp/power-platform/products/power-automate/pricing", "03"),
    (5, "ライセンス・価格", "Power Platform のライセンスに関する FAQ", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-platform/admin/powerapps-flow-licensing-faq", "03, 04, 05, 09, 10"),
    (6, "ライセンス・価格", "Power Pages: 料金プラン", "Microsoft（日本語）",
     "https://www.microsoft.com/ja-jp/power-platform/products/power-pages/pricing", "03"),
    (7, "上限・制限", "要求の制限と割り当て", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-platform/admin/api-request-limits-allocations", "03, 04, 05"),
    (8, "ライセンス・価格", "Dynamics 365 Sales の価格", "Microsoft（日本語）",
     "https://www.microsoft.com/ja-jp/dynamics-365/products/sales/pricing", "03"),
    (9, "ライセンス・価格", "Dynamics 365 Field Service の価格", "Microsoft（日本語）",
     "https://www.microsoft.com/ja-jp/dynamics-365/products/field-service/pricing", "03"),
    (10, "ライセンス・価格", "Dynamics 365 Customer Service の価格", "Microsoft（日本語）",
     "https://www.microsoft.com/ja-jp/dynamics-365/products/customer-service/pricing", "03"),
    (11, "Copilot", "Copilot Studio のライセンス", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/microsoft-copilot-studio/billing-licensing", "03, 04, 11"),
    (12, "Copilot", "請求レートと管理（Copilot Studio）", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/microsoft-copilot-studio/requirements-messages-management", "03, 04, 11"),
    (13, "上限・制限", "SharePoint の制限", "Microsoft Learn（Service Descriptions）",
     "https://learn.microsoft.com/ja-jp/office365/servicedescriptions/sharepoint-online-service-description/sharepoint-online-limits", "05"),
    (14, "上限・制限", "大規模なリストとライブラリのリスト ビューのしきい値", "Microsoft サポート",
     "https://support.microsoft.com/ja-jp/sharepoint/lists/data-and-lists/list-view-threshold-for-large-lists-and-libraries", "05"),
    (15, "Power Apps", "キャンバス アプリでの委任について", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-apps/maker/canvas-apps/delegation-overview", "05, 06, 10"),
    (16, "Power Apps", "キャンバス アプリから SharePoint に接続する", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-apps/maker/canvas-apps/connections/connection-sharepoint-online", "05, 06"),
    (17, "RPA", "コンピューターの管理（Power Automate for desktop）", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-automate/desktop-flows/manage-machines", "05"),
    (18, "Power Pages", "Power Pages のセキュリティ／セキュリティ スキャンを実行する", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-pages/security/power-pages-security", "05, 08"),
    (19, "Power Pages", "Power Pages でテーブルのアクセス許可を設定する", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-pages/security/table-permissions", "08"),
    (20, "Power Pages", "Web Application Firewall の概要（Power Pages）", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-pages/security/web-application-firewall", "05, 08"),
    (21, "Power Pages", "Microsoft Power Pages: Data Exposure Reviewed", "AppOmni Labs（二次情報）",
     "https://appomni.com/ao-labs/microsoft-power-pages-data-exposure-reviewed/", "08"),
    (22, "ライセンス・価格", "Microsoft 365 Copilot プランと価格", "Microsoft（日本語）",
     "https://www.microsoft.com/ja-jp/microsoft-365-copilot/pricing", "03"),
    (23, "RPA", "非アテンド型のデスクトップ フローを実行する", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-automate/desktop-flows/run-unattended-desktop-flows", "05"),
    (24, "連携: kintone", "kintone（プレビュー） - Connectors", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/connectors/kintone/", "09"),
    (25, "連携: kintone", "kintone コネクタ（Microsoft Power Automate）を使う前に知っておきたいこと",
     "cybozu developer network", "https://cybozu.dev/ja/kintone/tips/development/3rd-party-services/microsoft/essentials-for-kintone-connector/", "09"),
    (26, "連携: kintone", "kintone の性能 Vol.2 - 同時リクエスト数（kintone REST API の上限値）",
     "cybozu developer network", "https://cybozu.dev/ja/kintone/tips/best-practices/performance/performance-of-kintone-vol2/", "09"),
    (27, "連携: kintone", "kintone API リクエスト数の超過メールが届いたら？", "cybozu developer network",
     "https://cybozu.dev/ja/kintone/tips/best-practices/performance/kintone-api-request-limit-exceeded-guide/", "09"),
    (28, "連携: Oracle", "Oracle Database - Connectors", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/connectors/oracle/", "10"),
    (29, "連携: 共通", "HTTP with Microsoft Entra ID（事前認証済み） - Connectors", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/connectors/webcontents/", "別紙 1-1"),
    (30, "Copilot", "Microsoft 365 Agents Toolkit", "Microsoft Learn",
     "https://learn.microsoft.com/en-us/microsoftteams/platform/toolkit/overview-agents-toolkit", "11"),
    (31, "Copilot", "What is the Microsoft 365 Agents SDK", "Microsoft Learn",
     "https://learn.microsoft.com/en-us/microsoft-365/agents-sdk/agents-sdk-overview", "11"),
    (32, "Copilot", "Declarative Agents for Microsoft 365 Copilot", "Microsoft Learn",
     "https://learn.microsoft.com/en-us/microsoft-365-copilot/extensibility/overview-declarative-agent", "11"),
    (33, "ライセンス・価格", "Microsoft Power Platform ライセンス ガイド（PDF）", "Microsoft",
     "https://go.microsoft.com/fwlink/?linkid=2085130", "全般"),
    (34, "Copilot", "Microsoft Copilot Studio ライセンス ガイド（PDF）", "Microsoft",
     "https://go.microsoft.com/fwlink/?linkid=2320995", "11, 12"),
    (35, "Power Pages", "Power Pages ライセンス", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-pages/go-live/assign-licensing", "03"),
    (36, "Power Pages", "「Microsoft Power Pages」に脆弱性、悪用も（CVE-2025-24989）", "Security NEXT（二次情報）",
     "https://www.security-next.com/167553", "08"),
    (37, "連携: 共通", "オンプレミス データ ゲートウェイのインストール", "Microsoft Learn",
     "https://learn.microsoft.com/data-integration/gateway/service-gateway-install", "10"),
    (38, "連携: Oracle", "Microsoft Dataverse で仮想コネクタを使用して仮想テーブルを作成する", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-apps/maker/data-platform/create-virtual-tables-using-connectors", "10"),
    (39, "連携: 共通", "オンプレミス データ ゲートウェイ（Power Automate）", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-automate/gateway-reference", "10"),
    (40, "セキュリティ", "Power Platform の Virtual Network サポートのセットアップ", "Microsoft Learn",
     "https://learn.microsoft.com/ja-jp/power-platform/admin/vnet-support-setup-configure", "04"),
    (41, "連携: kintone", "kintone REST API の共通仕様", "cybozu developer network",
     "https://cybozu.dev/ja/kintone/docs/rest-api/overview/kintone-rest-api-overview/", "09"),
]
head_row = 3
ws.cell(row=1, column=1, value="出典一覧").font = F_H2
ws.cell(row=2, column=1, value="アクセス日: 2026年9月17日。各シートの「出典」列の [n] は本シートの No に対応する。").font = F_SMALL
for i, h in enumerate(HD, start=1):
    ws.cell(row=head_row, column=i, value=h)
style_header(ws, head_row, len(HD))
for i, w in enumerate(WD, start=1):
    ws.column_dimensions[get_column_letter(i)].width = w
r = head_row + 1
for n, (no, cat, name, pub, url, ref) in enumerate(SOURCES):
    ws.cell(row=r, column=1, value="[%d]" % no)
    ws.cell(row=r, column=2, value=cat)
    ws.cell(row=r, column=3, value=name)
    ws.cell(row=r, column=4, value=pub)
    c = ws.cell(row=r, column=5, value=url)
    c.hyperlink = url
    c.font = F_LINK
    ws.cell(row=r, column=6, value=ref)
    for cc in range(1, len(HD) + 1):
        cell = ws.cell(row=r, column=cc)
        cell.border = BORDER
        cell.alignment = AL_WRAP
        if cc != 5:
            cell.font = F_BODY
        if cc == 1:
            cell.alignment = AL_WRAP_C
        if n % 2 == 1 and cc != 5:
            cell.fill = FILL_ALT
    r += 1
ws.freeze_panes = ws.cell(row=head_row + 1, column=1)
ws.auto_filter.ref = "A%d:%s%d" % (head_row, get_column_letter(len(HD)), r - 1)

# ------------------------------------------------------------ 仕上げ
wb._sheets.sort(key=lambda s: s.title)
wb.active = 0
for sh in wb.worksheets:
    sh.sheet_properties.tabColor = C_ACC2 if sh.title[0].isdigit() and sh.title[:2] <= "02" else None

out = sys.argv[1] if len(sys.argv) > 1 else "PPHG-PRM-001_PowerPlatformパラメータシート_v1.0.xlsx"
wb.save(out)
print("written:", out)
print("sheets:", [s.title for s in wb.worksheets])
