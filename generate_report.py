#!/usr/bin/env python3
"""
月次労務レポート自動生成 - 顧問先向けレポートをAIが作成
"""

import os
import sys
import datetime
import anthropic
from docx import Document
from docx.shared import Pt, RGBColor, Cm, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ─────────────────────────────────────
# カラー
# ─────────────────────────────────────
class C:
    RED    = "\033[91m"
    GREEN  = "\033[92m"
    YELLOW = "\033[93m"
    BLUE   = "\033[94m"
    BOLD   = "\033[1m"
    RESET  = "\033[0m"

def title(text):   print(f"\n{C.BOLD}{C.RED}{text}{C.RESET}")
def section(text): print(f"\n{C.BOLD}{C.BLUE}{text}{C.RESET}")
def ok(text):      print(f"{C.GREEN}✓ {text}{C.RESET}")
def ask(text):     return input(f"{C.YELLOW}▶ {text}{C.RESET}").strip()

# ─────────────────────────────────────
# システムプロンプト
# ─────────────────────────────────────
SYSTEM_PROMPT = """
あなたは社労士事務所が顧問先に毎月届ける「月次労務レポート」の専門家です。
入力された勤怠・労務データをもとに、以下の構成で分析・提案文を作成してください。

【出力構成（必須）】
## ① 今月の勤怠サマリー
当月の状況を2〜3文で要約する。数字を引用し、前月比や法定基準との比較を入れる。

## ② 残業リスク診断
リスクレベル：【高/中/低】
診断コメント（100〜150文字）：具体的な数値根拠を示しながら、放置した場合のリスクを明記する。

## ③ 法改正・制度変更のポイント
当月または直近の関連法改正を1〜2項目ピックアップして解説する（各50〜80文字）。
御社への影響（企業名を使って個別感を出す）。

## ④ 来月へのアクション提案（3項目）
優先度：高/中/低を付けて、具体的なアクションと期限を提示する。
社労士としての専門的なアドバイスであることが伝わる表現にする。

## ⑤ 担当社労士より一言（コメント欄）
100文字程度の所長・担当者からの一言コメント。
「先月の〇〇の件では〜」「今月も〇〇が課題ですが〜」のような具体的な文脈を織り交ぜる。

【文体】
- ビジネス文書として適切な敬語
- 「御社では〜」「今月は〜」と個別感を出す
- 数字・具体例を必ず使う
- アクションは「〇〇してください」ではなく「〜することをご提案します」
"""

# ─────────────────────────────────────
# Claude API
# ─────────────────────────────────────
def generate_content(api_key: str, user_input: str) -> str:
    client = anthropic.Anthropic(api_key=api_key)
    msg = client.messages.create(
        model="claude-sonnet-4-6",
        max_tokens=2048,
        system=SYSTEM_PROMPT,
        messages=[{"role": "user", "content": user_input}]
    )
    return msg.content[0].text

# ─────────────────────────────────────
# Word ユーティリティ
# ─────────────────────────────────────
FONT = "メイリオ"
COLOR_DARK  = RGBColor(0x1A, 0x3A, 0x5C)  # 紺
COLOR_LIGHT = RGBColor(0xE8, 0xF0, 0xF8)  # 薄青
COLOR_RED   = RGBColor(0xC0, 0x39, 0x2B)  # 赤（リスク）
COLOR_TEXT  = RGBColor(0x33, 0x33, 0x33)

def set_font(run, size_pt, bold=False, color=None):
    run.font.name = FONT
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    if color:
        run.font.color.rgb = color
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT)

def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after  = Pt(4)
    run = p.add_run(text)
    size = {1: 14, 2: 12, 3: 11}.get(level, 11)
    set_font(run, size, bold=True, color=COLOR_DARK)
    return p

def add_body(doc, text, indent=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after  = Pt(4)
    if indent:
        p.paragraph_format.left_indent = Cm(0.5)
    run = p.add_run(text)
    set_font(run, 10.5, color=COLOR_TEXT)
    return p

def shade_cell(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)

def add_table(doc, headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # ヘッダー行
    hdr = table.rows[0]
    for i, h in enumerate(headers):
        cell = hdr.cells[i]
        shade_cell(cell, "1A3A5C")
        p = cell.paragraphs[0]
        run = p.add_run(h)
        set_font(run, 10, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # データ行
    for ri, row in enumerate(rows):
        tr = table.rows[ri + 1]
        bg = "E8F0F8" if ri % 2 == 0 else "FFFFFF"
        for ci, val in enumerate(row):
            cell = tr.cells[ci]
            shade_cell(cell, bg)
            p = cell.paragraphs[0]
            run = p.add_run(str(val))
            set_font(run, 10, color=COLOR_TEXT)
    return table

# ─────────────────────────────────────
# レポート本体を解析してWordに変換
# ─────────────────────────────────────
def parse_and_build(doc, ai_text, data):
    sections = {}
    current_key = None
    current_lines = []

    for line in ai_text.split("\n"):
        stripped = line.strip()
        if stripped.startswith("## ①"):
            if current_key:
                sections[current_key] = "\n".join(current_lines).strip()
            current_key = "summary"
            current_lines = []
        elif stripped.startswith("## ②"):
            if current_key:
                sections[current_key] = "\n".join(current_lines).strip()
            current_key = "risk"
            current_lines = []
        elif stripped.startswith("## ③"):
            if current_key:
                sections[current_key] = "\n".join(current_lines).strip()
            current_key = "law"
            current_lines = []
        elif stripped.startswith("## ④"):
            if current_key:
                sections[current_key] = "\n".join(current_lines).strip()
            current_key = "action"
            current_lines = []
        elif stripped.startswith("## ⑤"):
            if current_key:
                sections[current_key] = "\n".join(current_lines).strip()
            current_key = "comment"
            current_lines = []
        elif current_key:
            current_lines.append(line)

    if current_key:
        sections[current_key] = "\n".join(current_lines).strip()

    # ① サマリー
    add_heading(doc, "① 今月の勤怠サマリー")
    add_body(doc, sections.get("summary", "（生成エラー）"))

    # 勤怠データ表
    if data.get("table_rows"):
        doc.add_paragraph()
        add_table(doc,
            ["部署・区分", "平均残業時間", "有給取得率", "備考"],
            data["table_rows"]
        )
        doc.add_paragraph()

    # ② リスク診断
    add_heading(doc, "② 残業リスク診断")
    risk_text = sections.get("risk", "")
    # リスクレベルを強調
    for line in risk_text.split("\n"):
        line = line.strip()
        if not line:
            continue
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after  = Pt(4)
        if "リスクレベル" in line:
            run = p.add_run(line)
            level = "高" if "高" in line else "中" if "中" in line else "低"
            color = COLOR_RED if level == "高" else RGBColor(0xE6, 0x7E, 0x22) if level == "中" else RGBColor(0x27, 0xAE, 0x60)
            set_font(run, 11, bold=True, color=color)
        else:
            run = p.add_run(line)
            set_font(run, 10.5, color=COLOR_TEXT)

    # ③ 法改正
    add_heading(doc, "③ 法改正・制度変更のポイント")
    for line in sections.get("law", "").split("\n"):
        if line.strip():
            add_body(doc, line.strip(), indent=True)

    # ④ アクション提案
    add_heading(doc, "④ 来月へのアクション提案")
    for line in sections.get("action", "").split("\n"):
        if line.strip():
            add_body(doc, line.strip(), indent=True)

    # ⑤ 担当コメント（枠囲み風）
    add_heading(doc, "⑤ 担当社労士よりひとこと")
    comment_p = doc.add_paragraph()
    comment_p.paragraph_format.left_indent  = Cm(0.5)
    comment_p.paragraph_format.right_indent = Cm(0.5)
    comment_p.paragraph_format.space_before = Pt(4)
    comment_p.paragraph_format.space_after  = Pt(8)
    run = comment_p.add_run(sections.get("comment", ""))
    set_font(run, 10.5, color=COLOR_TEXT)

    # 担当者・押印欄
    doc.add_paragraph()
    sign_table = doc.add_table(rows=2, cols=3)
    sign_table.style = "Table Grid"
    labels = ["担当社労士", "事務所名", "連絡先"]
    values = [data.get("sr_name", "　　　　"), data.get("office_name", "　　　　"), data.get("contact", "　　　　")]
    for i, (lbl, val) in enumerate(zip(labels, values)):
        h_cell = sign_table.rows[0].cells[i]
        shade_cell(h_cell, "1A3A5C")
        hr = h_cell.paragraphs[0].add_run(lbl)
        set_font(hr, 9, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))

        v_cell = sign_table.rows[1].cells[i]
        vr = v_cell.paragraphs[0].add_run(val)
        set_font(vr, 10, color=COLOR_TEXT)

# ─────────────────────────────────────
# 表紙生成
# ─────────────────────────────────────
def build_cover(doc, data):
    # 余白
    for _ in range(6):
        doc.add_paragraph()

    # タイトル
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run("月次労務レポート")
    set_font(run, 28, bold=True, color=COLOR_DARK)

    doc.add_paragraph()

    # 期間
    p2 = doc.add_paragraph()
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run2 = p2.add_run(f"{data['year']}年{data['month']}月分")
    set_font(run2, 18, bold=True, color=COLOR_DARK)

    for _ in range(3):
        doc.add_paragraph()

    # 宛先・作成者
    info_table = doc.add_table(rows=3, cols=2)
    info_table.alignment = WD_TABLE_ALIGNMENT.CENTER
    info_data = [
        ("宛先", data["client_name"] + "　御中"),
        ("作成", data["office_name"]),
        ("担当", data["sr_name"]),
    ]
    for ri, (label, val) in enumerate(info_data):
        lc = info_table.rows[ri].cells[0]
        vc = info_table.rows[ri].cells[1]
        shade_cell(lc, "E8F0F8")
        lr = lc.paragraphs[0].add_run(label)
        set_font(lr, 12, bold=True, color=COLOR_DARK)
        vr = vc.paragraphs[0].add_run(val)
        set_font(vr, 12, color=COLOR_TEXT)

    doc.add_page_break()

# ─────────────────────────────────────
# 入力収集
# ─────────────────────────────────────
def collect_input():
    section("▼ 顧問先情報")
    client_name  = ask("顧問先企業名: ")
    industry     = ask("業種・従業員数（例：製造業 30名）: ")
    year         = ask(f"対象年（Enter＝{datetime.date.today().year}）: ") or str(datetime.date.today().year)
    month        = ask(f"対象月（Enter＝{datetime.date.today().month}）: ") or str(datetime.date.today().month)

    section("▼ 当月の勤怠データ（部署・区分ごとに入力）")
    print("  ※複数ある場合は順番に入力。入力完了は空Enterで次へ")
    table_rows = []
    while True:
        dept = ask("  部署・区分（空Enterで終了）: ")
        if not dept:
            break
        overtime = ask(f"  {dept} の平均残業時間（例：45h）: ")
        paid_leave = ask(f"  {dept} の有給取得率（例：40%）: ")
        note = ask(f"  {dept} の備考（任意）: ")
        table_rows.append([dept, overtime, paid_leave, note or "—"])

    section("▼ 追加情報")
    issues     = ask("今月の特記事項・気になる点（例：〇〇部で遅刻が増加）: ")
    law_topics = ask("法改正トピック（任意、空Enter＝Claude自動選択）: ")

    section("▼ 担当社労士情報")
    sr_name     = ask("担当社労士名（例：国守 博）: ")
    office_name = ask("事務所名（例：国守労務管理事務所）: ")
    contact     = ask("連絡先（電話番号など）: ")

    return {
        "client_name":  client_name,
        "industry":     industry,
        "year":         year,
        "month":        month,
        "table_rows":   table_rows,
        "issues":       issues,
        "law_topics":   law_topics,
        "sr_name":      sr_name,
        "office_name":  office_name,
        "contact":      contact,
    }

def build_user_prompt(data):
    table_str = ""
    for row in data["table_rows"]:
        table_str += f"  ・{row[0]}：残業{row[1]} / 有給{row[2]} / 備考：{row[3]}\n"

    return f"""
顧問先：{data['client_name']}（{data['industry']}）
対象月：{data['year']}年{data['month']}月

【当月の勤怠データ】
{table_str or "  （データなし）"}

【今月の特記事項】
{data['issues'] or 'なし'}

【法改正トピック（社労士指定）】
{data['law_topics'] or '直近の労働関係法改正から適切なものを選んでください'}
"""

# ─────────────────────────────────────
# メイン
# ─────────────────────────────────────
def main():
    title("📋 月次労務レポート自動生成")
    print("  社労士が顧問先に届ける月次レポートをAIが作成します。\n")

    api_key = os.environ.get("ANTHROPIC_API_KEY", "")
    if not api_key:
        api_key = ask("Claude APIキー（または ANTHROPIC_API_KEY を環境変数に設定）: ")
    if not api_key:
        print("APIキーが必要です。終了します。")
        sys.exit(1)
    ok("APIキー確認済み")

    data = collect_input()
    user_prompt = build_user_prompt(data)

    print(f"\n{C.BOLD}レポート生成中...{C.RESET}", end="", flush=True)
    try:
        ai_text = generate_content(api_key, user_prompt)
    except Exception as e:
        print(f"\n{C.RED}エラー：{e}{C.RESET}")
        sys.exit(1)

    print(f"\n{C.GREEN}生成完了！{C.RESET}")

    # Word出力
    doc = Document()

    # ページ設定（A4）
    section_obj = doc.sections[0]
    section_obj.page_height = Cm(29.7)
    section_obj.page_width  = Cm(21.0)
    section_obj.top_margin    = Cm(2.0)
    section_obj.bottom_margin = Cm(2.0)
    section_obj.left_margin   = Cm(2.5)
    section_obj.right_margin  = Cm(2.5)

    # 表紙
    build_cover(doc, data)

    # レポート本体
    parse_and_build(doc, ai_text, data)

    # 保存
    today = datetime.date.today().strftime("%Y%m%d")
    safe_name = data["client_name"].replace(" ", "").replace("　", "")
    save_dir = os.path.join(os.path.dirname(__file__), "output")
    os.makedirs(save_dir, exist_ok=True)
    filename = f"{today}_月次労務レポート_{safe_name}_{data['year']}{data['month'].zfill(2)}.docx"
    path = os.path.join(save_dir, filename)
    doc.save(path)
    ok(f"保存しました → {path}")

    print(f"\n{C.BOLD}▼ AI生成テキスト（確認用）{C.RESET}")
    print("=" * 60)
    print(ai_text)
    print("=" * 60)

if __name__ == "__main__":
    main()
