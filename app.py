import streamlit as st
import pandas as pd
import io
from pathlib import Path

st.set_page_config(page_title="月次労務レポート プロンプト生成", page_icon="📊", layout="wide")

st.title("📊 月次労務レポート プロンプト生成ツール")
st.caption("勤怠CSVをアップロードするだけで、ChatGPT/Claudeに貼るプロンプトを自動生成します")

# ──────────────────────────────
# サイドバー：設定
# ──────────────────────────────
with st.sidebar:
    st.header("⚙️ 基本設定")
    company_name = st.text_input("顧問先名", placeholder="例：株式会社山田製作所")
    target_month = st.text_input("対象年月", placeholder="例：2026年3月")
    sr_name = st.text_input("担当社労士名", placeholder="例：国守 博")
    sr_office = st.text_input("事務所名", placeholder="例：国守社労士事務所")

    st.divider()
    st.header("📋 36協定設定")
    limit_normal = st.number_input("通常上限（時間/月）", value=45, min_value=1)
    limit_special = st.number_input("特別条項上限（時間/月）", value=80, min_value=1)

    st.divider()
    st.header("🗂️ CSVフォーマット")
    csv_format = st.selectbox("勤怠システム", ["ジョブカン", "マネーフォワード クラウド勤怠", "その他（自動検出）"])

# ──────────────────────────────
# カラム名マッピング
# ──────────────────────────────
COLUMN_MAP = {
    "ジョブカン": {
        "name": ["スタッフ名"],
        "dept": ["部署", "グループ"],
        "work_days": ["出勤日数"],
        "prescribed_hours": ["所定労働時間"],
        "actual_hours": ["実労働時間"],
        "overtime": ["法定外残業時間", "時間外労働時間", "残業時間"],
        "night": ["深夜労働時間", "深夜時間"],
        "holiday": ["法定休日労働時間", "休日労働時間"],
        "late": ["遅刻回数"],
        "early_leave": ["早退回数"],
        "paid_used": ["有給使用日数", "有給取得日数"],
        "paid_remain": ["有給残日数", "有給残数"],
        "absence": ["欠勤日数", "欠勤"],
    },
    "マネーフォワード クラウド勤怠": {
        "name": ["従業員名", "スタッフ名"],
        "dept": ["部署", "グループ"],
        "work_days": ["出勤日数"],
        "prescribed_hours": ["所定労働時間"],
        "actual_hours": ["実質労働時間", "実労働時間"],
        "overtime": ["法定外残業", "時間外労働", "残業時間"],
        "night": ["深夜労働", "深夜時間"],
        "holiday": ["法定休日労働", "休日労働"],
        "late": ["遅刻回数", "遅刻"],
        "early_leave": ["早退回数", "早退"],
        "paid_used": ["有給取得日数", "有給使用日数"],
        "paid_remain": ["有給残日数", "有給残数"],
        "absence": ["欠勤", "欠勤日数"],
    },
}
COLUMN_MAP["その他（自動検出）"] = COLUMN_MAP["ジョブカン"]


def find_column(df, candidates):
    for c in candidates:
        if c in df.columns:
            return c
    return None


def parse_csv(df, fmt):
    mapping = COLUMN_MAP[fmt]
    result = {}
    for key, candidates in mapping.items():
        col = find_column(df, candidates)
        result[key] = col
    return result


def hours_to_str(val):
    try:
        return f"{float(val):.0f}時間"
    except Exception:
        return "不明"


def build_prompt(df, col_map, company_name, target_month, sr_name, sr_office, limit_normal, limit_special):
    """顧問先向け月次レポート生成プロンプト"""

    rows = []
    for _, row in df.iterrows():
        r = {}
        for key, col in col_map.items():
            r[key] = row[col] if col and col in row else None
        rows.append(r)

    def get_overtime(r):
        try:
            return float(r["overtime"]) if r["overtime"] is not None else 0
        except Exception:
            return 0

    rows_sorted = sorted(rows, key=get_overtime, reverse=True)

    total = len(rows)
    overtime_list = [get_overtime(r) for r in rows]
    avg_overtime = sum(overtime_list) / total if total > 0 else 0
    over_special = [r for r in rows if get_overtime(r) > limit_special]
    over_normal = [r for r in rows if limit_normal < get_overtime(r) <= limit_special]

    def get_paid_remain(r):
        try:
            return float(r["paid_remain"]) if r["paid_remain"] is not None else 99
        except Exception:
            return 99

    low_paid = [r for r in rows if get_paid_remain(r) <= 3]

    def get_late(r):
        try:
            return int(r["late"]) if r["late"] is not None else 0
        except Exception:
            return 0

    dept_data = {}
    if col_map["dept"]:
        for r in rows:
            dept = str(r["dept"]) if r["dept"] else "不明"
            if dept not in dept_data:
                dept_data[dept] = {"overtimes": [], "paid_remains": [], "count": 0}
            dept_data[dept]["overtimes"].append(get_overtime(r))
            dept_data[dept]["paid_remains"].append(get_paid_remain(r))
            dept_data[dept]["count"] += 1

    lines = []
    lines.append("# 指示")
    lines.append("あなたは社労士事務所のAIアシスタントです。")
    lines.append("以下の勤怠データをもとに、顧問先向けの「月次労務レポート」を作成してください。")
    lines.append("")
    lines.append("## 出力形式の指定")
    lines.append("- Markdown形式で出力する")
    lines.append("- 全体を読みやすく、社長が読んでも分かる言葉で書く")
    lines.append("- 数値の根拠を明示する（「〇時間のため36協定上限を超えています」など）")
    lines.append("- 各リスクに対して「なぜ問題か」と「具体的な対応策」を必ず書く")
    lines.append("- 信号機表示（🔴🟡🟢）を使ってリスクレベルを視覚化する")
    lines.append("- 最後に「担当者からのひとこと」を1〜2文で添える（温かみのあるトーンで）")
    lines.append("")
    lines.append("## レポートの構成（必須）")
    lines.append("1. 表紙情報（会社名・対象期間・担当）")
    lines.append("2. 今月のポイント サマリー表（残業・有給・法改正の3項目を信号機で）")
    lines.append("3. 部署別サマリー（各部署の平均残業・有給取得率・総合評価）")
    lines.append("4. 残業・勤怠レポート（個人別ランキング上位5名、36協定アラート）")
    lines.append("5. 有給取得状況（年5日義務の対象者、取得期限と残日数）")
    if any(get_late(r) > 0 for r in rows):
        lines.append("6. 遅刻・早退アラート（3回以上の対象者）")
    lines.append("7. 来月の対応事項（🔴必須・🟡推奨・🟢情報提供の3段階）")
    lines.append("8. 担当者からのひとこと")
    lines.append("")
    lines.append("## 基本情報")
    lines.append(f"- 顧問先：{company_name or '（未設定）'}")
    lines.append(f"- 対象期間：{target_month or '（未設定）'}度")
    lines.append(f"- 従業員数：{total}名")
    lines.append(f"- 担当社労士：{sr_name or '（未設定）'}（{sr_office or '（未設定）'}）")
    lines.append("")
    lines.append("## 36協定の設定値")
    lines.append(f"- 通常上限：月{limit_normal}時間")
    lines.append(f"- 特別条項上限：月{limit_special}時間")
    lines.append("")
    lines.append("## 勤怠データ（全員分）")
    lines.append("")

    header = "| 氏名 | 部署 | 残業時間 | 深夜 | 休日出勤 | 遅刻 | 早退 | 有給使用 | 有給残 | 欠勤 |"
    lines.append(header)
    lines.append("|------|------|---------|------|---------|------|------|---------|-------|------|")
    for r in rows_sorted:
        name = str(r["name"]) if r["name"] else "不明"
        dept = str(r["dept"]) if r["dept"] else "-"
        overtime = hours_to_str(r["overtime"])
        night = hours_to_str(r["night"]) if r["night"] is not None else "-"
        holiday = hours_to_str(r["holiday"]) if r["holiday"] is not None else "-"
        late = str(int(float(r["late"]))) + "回" if r["late"] is not None else "-"
        early = str(int(float(r["early_leave"]))) + "回" if r["early_leave"] is not None else "-"
        paid_used = str(int(float(r["paid_used"]))) + "日" if r["paid_used"] is not None else "-"
        paid_rem = str(int(float(r["paid_remain"]))) + "日" if r["paid_remain"] is not None else "-"
        absence = str(int(float(r["absence"]))) + "日" if r["absence"] is not None else "-"
        lines.append(f"| {name} | {dept} | {overtime} | {night} | {holiday} | {late} | {early} | {paid_used} | {paid_rem} | {absence} |")

    lines.append("")
    lines.append("## 集計サマリー（参考）")
    lines.append(f"- 全体平均残業：{avg_overtime:.1f}時間")
    lines.append(f"- 特別条項超過者（{limit_special}h超）：{len(over_special)}名")
    lines.append(f"- 通常上限超過者（{limit_normal}h超）：{len(over_normal) + len(over_special)}名")
    lines.append(f"- 有給残3日以下（要注意）：{len(low_paid)}名")

    if dept_data:
        lines.append("")
        lines.append("## 部署別集計（参考）")
        lines.append("| 部署 | 人数 | 平均残業 | 有給残平均 |")
        lines.append("|------|------|---------|-----------|")
        for dept, d in dept_data.items():
            avg_ot = sum(d["overtimes"]) / d["count"]
            avg_pr = sum(d["paid_remains"]) / d["count"]
            lines.append(f"| {dept} | {d['count']}名 | {avg_ot:.1f}時間 | {avg_pr:.1f}日 |")

    lines.append("")
    lines.append("---")
    lines.append("上記のデータをもとに、月次労務レポートをMarkdown形式で作成してください。")

    return "\n".join(lines)


def build_sr_prompt(df, col_map, company_name, target_month, limit_normal, limit_special):
    """社労士向け：提案ネタ生成プロンプト"""

    rows = []
    for _, row in df.iterrows():
        r = {}
        for key, col in col_map.items():
            r[key] = row[col] if col and col in row else None
        rows.append(r)

    def get_overtime(r):
        try:
            return float(r["overtime"]) if r["overtime"] is not None else 0
        except Exception:
            return 0

    def get_paid_remain(r):
        try:
            return float(r["paid_remain"]) if r["paid_remain"] is not None else 99
        except Exception:
            return 99

    def get_late(r):
        try:
            return int(r["late"]) if r["late"] is not None else 0
        except Exception:
            return 0

    total = len(rows)
    over_special = [r for r in rows if get_overtime(r) > limit_special]
    over_normal  = [r for r in rows if limit_normal < get_overtime(r) <= limit_special]
    low_paid     = [r for r in rows if get_paid_remain(r) <= 3]
    late_list    = [r for r in rows if get_late(r) >= 3]
    holiday_work = [r for r in rows if r.get("holiday") and float(r["holiday"] or 0) > 0]
    absent_list  = [r for r in rows if r.get("absence") and float(r["absence"] or 0) >= 2]

    lines = []
    lines.append("# 指示")
    lines.append("あなたは社会保険労務士の営業・提案支援の専門家です。")
    lines.append("以下の顧問先の勤怠データと課題を分析し、社労士がこの会社に提案できる")
    lines.append("**具体的なサービス・施策・改善提案**をまとめてください。")
    lines.append("")
    lines.append("## 出力の要件")
    lines.append("- 読み手は社労士（提案する側）です。顧問先に見せる文書ではありません")
    lines.append("- 各提案に「なぜ今提案すべきか（データの根拠）」を必ず書く")
    lines.append("- 提案はできるだけ具体的に（「残業削減の支援」ではなく「〇〇部の業務分担見直しのコンサル」）")
    lines.append("- 提案ごとに「受注可能性」と「社労士の追加収益イメージ」を書く")
    lines.append("- 助成金・就業規則・採用・教育・36協定など幅広い角度から検討する")
    lines.append("")
    lines.append("## 出力フォーマット（必須）")
    lines.append("### 🔴 緊急提案（今月中に話すべき）")
    lines.append("データの根拠が明確で、放置すると法的リスクになるもの")
    lines.append("")
    lines.append("### 🟡 短期提案（1〜3ヶ月以内）")
    lines.append("改善効果が高く、受注につながりやすいもの")
    lines.append("")
    lines.append("### 🟢 中長期提案（3ヶ月以降）")
    lines.append("顧問料値上げ・関係強化につながる付加価値提案")
    lines.append("")
    lines.append("### 💰 助成金チャンス")
    lines.append("このデータから申請できそうな助成金と概算金額")
    lines.append("")
    lines.append("### 📈 提案トークの一言（商談で使えるフレーズ）")
    lines.append("社長に刺さる切り出し方を1〜2文で")
    lines.append("")
    lines.append("---")
    lines.append("")
    lines.append("## 顧問先情報")
    lines.append(f"- 企業名：{company_name or '（未設定）'}")
    lines.append(f"- 対象月：{target_month or '（未設定）'}度")
    lines.append(f"- 従業員数：{total}名")
    lines.append("")
    lines.append("## 今月の課題データ")

    if over_special:
        names = "、".join([str(r["name"]) for r in over_special if r.get("name")])
        lines.append(f"- 🔴 36協定特別条項超過（{limit_special}h超）：{len(over_special)}名（{names}）")
    if over_normal:
        lines.append(f"- 🟡 通常上限超過（{limit_normal}h超）：{len(over_normal)}名")
    if low_paid:
        names = "、".join([str(r["name"]) for r in low_paid if r.get("name")])
        lines.append(f"- 🟡 有給残3日以下（年5日義務リスク）：{len(low_paid)}名（{names}）")
    if late_list:
        names = "、".join([str(r["name"]) for r in late_list if r.get("name")])
        lines.append(f"- 🟡 遅刻3回以上：{len(late_list)}名（{names}）")
    if holiday_work:
        lines.append(f"- 🟡 法定休日出勤あり：{len(holiday_work)}名")
    if absent_list:
        lines.append(f"- 🟡 欠勤2日以上：{len(absent_list)}名")
    if not any([over_special, over_normal, low_paid, late_list, holiday_work, absent_list]):
        lines.append("- 今月は大きな法的リスクは検出されていません")

    lines.append("")
    lines.append("## 全員の勤怠データ（参考）")
    lines.append("| 氏名 | 部署 | 残業 | 遅刻 | 有給残 | 欠勤 |")
    lines.append("|------|------|------|------|-------|------|")
    for r in sorted(rows, key=get_overtime, reverse=True):
        name = str(r["name"]) if r["name"] else "不明"
        dept = str(r["dept"]) if r["dept"] else "-"
        ot   = f"{get_overtime(r):.0f}h"
        late = f"{get_late(r)}回"
        pr   = f"{get_paid_remain(r):.0f}日"
        ab   = str(int(float(r["absence"]))) + "日" if r.get("absence") is not None else "-"
        lines.append(f"| {name} | {dept} | {ot} | {late} | {pr} | {ab} |")

    lines.append("")
    lines.append("---")
    lines.append("上記をもとに、社労士がこの顧問先に提案できる内容を指定フォーマットで出力してください。")

    return "\n".join(lines)


# ──────────────────────────────
# メイン画面
# ──────────────────────────────
st.subheader("① CSVファイルをアップロード")

col1, col2 = st.columns([2, 1])
with col1:
    uploaded = st.file_uploader("勤怠データCSV（ジョブカン・マネーフォワード等）", type=["csv"])
with col2:
    st.info("📎 サンプルCSVで試す場合は下のボタンを使ってください")
    with open(Path(__file__).parent / "sample_data.csv", "rb") as f:
        st.download_button("サンプルCSVをダウンロード", f, file_name="sample_data.csv", mime="text/csv")

if uploaded:
    try:
        df = pd.read_csv(uploaded, encoding="utf-8")
    except UnicodeDecodeError:
        try:
            uploaded.seek(0)
            df = pd.read_csv(uploaded, encoding="shift_jis")
        except Exception:
            uploaded.seek(0)
            df = pd.read_csv(uploaded, encoding="cp932")

    st.success(f"✅ {len(df)}名分のデータを読み込みました")

    with st.expander("読み込んだデータを確認する"):
        st.dataframe(df, use_container_width=True)

    col_map = parse_csv(df, csv_format)

    missing = [k for k, v in col_map.items() if v is None and k in ["name", "overtime"]]
    if missing:
        st.warning(f"⚠️ 以下の重要な列が見つかりませんでした：{missing}。列名を確認してください。")
    else:
        st.info(f"列の対応：氏名={col_map['name']} / 部署={col_map['dept']} / 残業={col_map['overtime']} / 有給残={col_map['paid_remain']}")

    st.divider()
    st.subheader("② プロンプトを生成")

    if st.button("🚀 プロンプトを生成する", type="primary", use_container_width=True):
        if not company_name:
            st.error("左のサイドバーで「顧問先名」を入力してください")
        else:
            prompt_client = build_prompt(
                df, col_map, company_name, target_month,
                sr_name, sr_office, limit_normal, limit_special
            )
            prompt_sr = build_sr_prompt(
                df, col_map, company_name, target_month,
                limit_normal, limit_special
            )

            st.divider()
            st.subheader("③ 生成されたプロンプト（コピーしてChatGPT/Claudeに貼り付け）")

            tab_client, tab_sr = st.tabs(["📄 顧問先向けレポート", "💼 社労士向け提案ネタ"])

            with tab_client:
                st.caption("このプロンプトをコピーして ChatGPT/Claude に貼り付けると、顧問先に渡す月次レポートが生成されます")
                st.text_area(
                    label="顧問先向けプロンプト",
                    value=prompt_client,
                    height=500,
                    label_visibility="collapsed"
                )
                st.download_button(
                    label="📋 テキストファイルでダウンロード",
                    data=prompt_client.encode("utf-8"),
                    file_name=f"prompt_顧問先_{company_name}_{target_month}.txt",
                    mime="text/plain",
                    use_container_width=True
                )

            with tab_sr:
                st.caption("このプロンプトをコピーして ChatGPT/Claude に貼り付けると、社労士が次の打ち合わせで使える提案ネタが生成されます")
                st.text_area(
                    label="社労士向けプロンプト",
                    value=prompt_sr,
                    height=500,
                    label_visibility="collapsed",
                    key="ta_sr"
                )
                st.download_button(
                    label="📋 テキストファイルでダウンロード",
                    data=prompt_sr.encode("utf-8"),
                    file_name=f"prompt_社労士向け提案_{company_name}_{target_month}.txt",
                    mime="text/plain",
                    use_container_width=True,
                    key="dl_sr"
                )

            st.success("✅ 2種類のプロンプトを生成しました！各タブからコピーして ChatGPT か Claude に貼り付けてください。")

            with st.expander("💡 使い方のヒント"):
                st.markdown("""
**2つのプロンプトの使い分け**
- 📄 **顧問先向けレポート**：顧問先の社長に毎月届ける月次レポートを生成します
- 💼 **社労士向け提案ネタ**：打ち合わせ前に確認する「今月この会社に提案できること」リストを生成します

**ChatGPT（無料版）での使い方**
1. [ChatGPT](https://chat.openai.com) を開く
2. 各タブのプロンプトをコピーして貼り付け、送信
3. 顧問先レポートはWordにコピーして送付。提案ネタは打ち合わせのメモとして活用

**36協定の上限時間は会社ごとに設定してください**（サイドバー：デフォルト 通常45h/特別条項80h）
                """)

else:
    st.info("👆 CSVファイルをアップロードするか、サンプルCSVをダウンロードして試してください")

    st.divider()
    st.subheader("📝 使い方")
    col1, col2, col3 = st.columns(3)
    with col1:
        st.markdown("### Step 1\n勤怠システム（ジョブカン等）から月次CSVをエクスポート")
    with col2:
        st.markdown("### Step 2\nこのツールにアップロード → プロンプトを生成")
    with col3:
        st.markdown("### Step 3\nプロンプトをChatGPT/Claudeに貼り付け → レポート完成")
