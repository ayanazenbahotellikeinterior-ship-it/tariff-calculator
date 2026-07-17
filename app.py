# -*- coding: utf-8 -*-
"""関税率算出 Web アプリ (Streamlit)

2方式に対応:
  ・新方式（推奨）: PO + HSコード計算書(PDF) + 関税率履歴(Excel) を入れると、
    計算書を正として確定HS(10桁)・税率を突合し、過去輸入実績と比較・差分警告。
  ・旧方式（フォールバック）: PO + PL(Excel) + 輸入許可証(PDF) で従来突合。

起動: streamlit run app.py
"""

from __future__ import annotations

import pandas as pd
import streamlit as st

import tariff_logic as T

st.set_page_config(page_title="関税率自動算出", page_icon="📦", layout="wide")

# ブラウザ(Chrome等)の自動翻訳によって日本語が珍妙な語へ再翻訳されるのを抑止する。
# （コード内に無い「推定率」等が表示される主因は自動翻訳のため）
st.markdown(
    '<meta name="google" content="notranslate">'
    '<style>body, .stApp, [data-testid="stDataFrame"] { -webkit-translate: no; }</style>',
    unsafe_allow_html=True,
)


# ---------------------------------------------------------------------------
# アップロードファイルの自動振り分け
# ---------------------------------------------------------------------------
def classify_files(uploaded):
    """PO(複数) / 計算書PDF / 履歴Excel / 許可証PDF / PL Excel に自動分類。"""
    pos: list[tuple[str, bytes]] = []
    calc = history = permit = pl_excel = None
    unknown = []
    for f in uploaded:
        name = f.name
        low = name.lower()
        data = f.getvalue()
        if low.endswith((".xls", ".xlsx")):
            if "履歴" in name or "history" in low:
                history = (name, data)
            else:
                pl_excel = (name, data)
            continue
        if low.endswith(".pdf"):
            try:
                head = T._pdf_text(data)[:1800]
            except Exception:  # noqa: BLE001
                head = ""
            permit_hit = sum(k in head for k in ["申告番号", "品目番号", "輸入許可", "税表番号"])
            is_calc = ("計算書" in name) or ("計算書" in head) or \
                      ("HS CODE" in head and "欄" in head and "税率" in head)
            is_po = ("purchase order" in head.lower()) or ("PO No" in head)
            if is_calc:
                calc = (name, data)
            elif is_po:
                pos.append((name, data))
            elif permit_hit >= 2:
                permit = (name, data)
            else:
                pos.append((name, data))  # 不明PDFはPO扱い
        else:
            unknown.append(name)
    return pos, calc, history, permit, pl_excel, unknown


# ---------------------------------------------------------------------------
# 列名の強制リネーム（表示直前に必ず適用：誤訳・旧表記を正しい日本語へ上書き）
# ※ここに無い列はそのまま。運用で気になる訳語が出たら下に "誤": "正" を追加。
# ---------------------------------------------------------------------------
FORCE_RENAME = {
    "推定率": "関税率",
    "問題率": "関税率",
    "競合履歴率": "過去のLOT履歴",
    "突合先编号": "突合先(HLI)",
    "编号": "番号",
}


def force_rename(df: pd.DataFrame) -> pd.DataFrame:
    """表示直前に列名を強制上書き（誤訳・中国語表記を排除）。"""
    return df.rename(columns=FORCE_RENAME)


# ---------------------------------------------------------------------------
# 表のスタイル
# ---------------------------------------------------------------------------
def style_calc(df: pd.DataFrame):
    """新方式の色分け: 変更あり=赤 / 要確認=オレンジ / OK=通常。"""
    def _row(row):
        comp = str(row.get("ロット比較", ""))
        if comp.startswith("変更"):                         # 過去ロットと税率/HS相違
            css = "background-color: #fde2e1; color: #b91c1c; font-weight: 700"
        elif str(row.get("状態", "")) == "要確認":
            css = "background-color: #fff4d6; color: #92600a; font-weight: 600"
        else:
            css = ""
        return [css] * len(row)
    return df.style.apply(_row, axis=1)


def style_legacy(df: pd.DataFrame):
    """旧方式の色分け（要確認=赤 / 自動暫定=黄 / RCEP=青）。"""
    def _row(row):
        s = str(row.get("状態", ""))
        applied = str(row.get("適用区分", ""))
        if s == "要確認":
            css = "background-color: #fde8e8; color: #b91c1c; font-weight: 600"
        elif s.startswith("OK（自動暫定"):
            css = "background-color: #fff4d6; color: #92600a; font-weight: 600"
        elif "RCEP" in applied:
            css = "background-color: #e3f0ff; color: #0b4a8f; font-weight: 600"
        else:
            css = ""
        return [css] * len(row)
    return df.style.apply(_row, axis=1)


# ===========================================================================
# 画面
# ===========================================================================
st.title("📦 関税率自動算出")
st.caption(
    "PO（PDF）、HSコード計算書（PDF）、関税率履歴一覧表（Excel）、輸入許可証（PDF）をまとめて"
    "アップロードすると、計算書のデータを「正（確定値）」としてHSコードや税率を自動で突合し、"
    "過去の入荷時期ロット（LOT）の実績と比較して差分を警告します。"
)

with st.expander("ℹ️ 使い方 / ロジック", expanded=False):
    st.markdown(
        """
**新方式（推奨）**: 次をまとめてドラッグ＆ドロップ（種類は自動判別）。
- **PO**(PDF, 複数可): 社内品番・商品名
- **HSコード計算書**(PDF): 商品ごとに確定の **HSコード(10桁)・税率** が記載
- **関税率履歴**(Excel): 過去輸入時の 品番→HS・税率（黄色セル＝実適用の正）

「🚀 算出」を押すと:
1. PO の品番/商品名 ↔ **計算書の DESCRIPTION/材質** を突合し、**確定HS(10桁)・税率を直接採用**。
   今回の **ロット(LOT)** は PO ファイル名末尾（例 `_6A`）から自動抽出します。
   税率の **種別（通常/RCEP）** は税関 実行関税率表と照合して自動判定します。
2. 同じ品番を **過去ロット履歴** と照合し、**今回 と 過去ロット の HS・税率・種別を併記**。
3. 今回が過去ロット時と **税率/HSが相違** する行は **「変更あり」＋赤背景** で警告。
   - HSコードの照合は国際共通の **上6桁** で行います（10桁の下桁差は同一品目扱い）。
   - 過去税率は履歴Excelで **黄色ハイライトされたセル（実際に適用された正）** を優先採用。

旧方式（計算書なしの場合）: PO + PL(Excel) + 輸入許可証(PDF) で従来どおり突合します。
"""
    )

uploaded = st.file_uploader(
    "ファイルをドラッグ＆ドロップ（または選択）",
    type=["pdf", "xls", "xlsx"],
    accept_multiple_files=True,
    help="PO(PDF複数) / HSコード計算書(PDF) / 関税率履歴(Excel) をまとめて選択",
)

pos: list = []
calc = history = permit = pl_excel = None
if uploaded:
    pos, calc, history, permit, pl_excel, unknown = classify_files(uploaded)
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("PO（発注書）", f"{len(pos)} 件" if pos else "—",
              " / ".join(p[0] for p in pos) if pos else "未検出")
    c2.metric("HSコード計算書", "✅" if calc else "—", calc[0] if calc else "未検出")
    c3.metric("関税率履歴", "✅" if history else "—", history[0] if history else "未検出(任意)")
    c4.metric("（旧）PL / 許可証",
              "✅" if (pl_excel or permit) else "—",
              " / ".join(x[0] for x in (pl_excel, permit) if x) or "未検出")
    if unknown:
        st.warning("判別できなかったファイル: " + ", ".join(unknown))

# 計算書があれば新方式、無ければ旧方式
calc_mode = calc is not None

# =================== 新方式: 計算書を正とする ===================
if calc_mode:
    ready = bool(pos and calc)
    if uploaded and not history:
        st.info("関税率履歴(Excel) が未検出です。過去ロット比較なしで算出します（任意）。")
    online_type = st.checkbox(
        "今回の税率種別（通常/RCEP）を税関サイトで自動判定する", value=True,
        help="今回の確定税率が一般税率かRCEP(中国)税率かを、税関 実行関税率表と照合して判定します（オンライン）。",
    )
    if pos:
        lots = sorted({T.lot_from_filename(p[0]) for p in pos if T.lot_from_filename(p[0])})
        if lots:
            st.caption("🏷️ 今回のロット（PO名から自動抽出）: **" + " / ".join(lots) + "**")
    run = st.button("🚀 関税率を算出（計算書ベース）", type="primary", disabled=not ready)
    if uploaded and not ready and not pos:
        st.info("PO(PDF) が必要です。")

    if run and ready:
        with st.spinner(f"{len(pos)} 件の PO を計算書に突合・履歴比較中..."):
            try:
                rows = T.run_pipeline_calc(pos, calc[1], history[1] if history else None,
                                           online_type=online_type)
            except Exception as e:  # noqa: BLE001
                st.error(f"処理中にエラー: {e}")
                st.stop()
        if not rows:
            st.warning("PO から商品行を抽出できませんでした。")
            st.stop()

        total = len(rows)
        ok = sum(1 for r in rows if r.status == "OK")
        warn = sum(1 for r in rows if r.status == "要確認")
        changed = sum(1 for r in rows if str(r.compare).startswith("変更"))
        s1, s2, s3, s4 = st.columns(4)
        s1.metric("対象品番", total)
        s2.metric("確定(計算書)", ok)
        s3.metric("要確認", warn)
        s4.metric("⚠ロット変更あり", changed)
        if changed:
            st.error(f"⚠️ {changed} 件で過去ロット時と税率/HSが相違（赤背景）。輸入ごとの解釈ブレの可能性、ご確認ください。")
        st.caption("🟥 赤=過去ロットと相違 / 🟧 黄=計算書に一致なし(要確認)。"
                   "「今回」=計算書の確定値、「過去」=履歴Excel（黄色セル＝実適用の正を優先）。")

        df = pd.DataFrame([{
            "PO": r.po_file,
            "社内品番": r.po_code,
            "今回LOT": r.cur_lot,
            "商品名": r.product_name,
            "今回HS(10桁)": r.hs10 or r.hs_code,
            "今回税率": r.rate_text,
            "今回種別(通常/RCEP)": r.cur_type,
            "ロット比較": r.compare,
            "過去HS": r.past_hs,
            "過去税率": r.past_rate,
            "過去ロット履歴": r.past_lots,
            "状態": r.status,
            "計算書No.": r.ran_no,
            "備考": r.notes,
        } for r in rows])

        st.subheader("突合結果（今回ロット × 過去ロット 比較）")
        df = force_rename(df)                       # 表示直前に列名を強制上書き
        st.dataframe(style_calc(df), use_container_width=True, hide_index=True)

        st.download_button(
            "⬇️ CSV をダウンロード",
            data=T.rows_to_csv(rows).encode("utf-8-sig"),
            file_name="tariff_result.csv", mime="text/csv",
        )

# =================== 旧方式: PL + 許可証（フォールバック） ===================
else:
    rcep_choice = st.radio(
        "RCEP（中国原産）協定税率の扱い",
        ["自動判定（許可証から）", "RCEPを適用する", "通常税率（RCEPなし）"],
        horizontal=True,
        help="許可証に『区分M』『原産地 RCT』『原産地証明[*]』があればRCEP貨物と自動判定します。",
    )
    rcep_mode = {"自動判定（許可証から）": None, "RCEPを適用する": True,
                 "通常税率（RCEPなし）": False}[rcep_choice]
    if permit and rcep_mode is None:
        try:
            _is = T.detect_rcep_mode(permit[1], T.parse_permit(permit[1]))
            st.caption(f"🔎 自動判定: この許可証は **{'RCEP適用貨物' if _is else '通常貨物'}** と判定。")
        except Exception:  # noqa: BLE001
            pass

    ready = bool(pos and pl_excel and permit)
    run = st.button("🚀 関税率を算出（旧方式）", type="primary", disabled=not ready)
    if uploaded and not ready:
        miss = [n for n, v in [("PO", pos), ("PL(Excel)", pl_excel), ("許可証", permit)] if not v]
        st.info("不足: " + ", ".join(miss) + "（または HSコード計算書 をアップロードすると新方式になります）")

    if run and ready:
        with st.spinner(f"{len(pos)} 件の PO を解析・突合中..."):
            try:
                rows = T.run_pipeline_multi(pos, pl_excel[1], permit[1], rcep_mode=rcep_mode)
            except Exception as e:  # noqa: BLE001
                st.error(f"処理中にエラー: {e}")
                st.stop()
        if not rows:
            st.warning("PO から商品行を抽出できませんでした。")
            st.stop()

        total = len(rows)
        ok = sum(1 for r in rows if r.status == "OK")
        auto = sum(1 for r in rows if str(r.status).startswith("OK（自動暫定"))
        warn = sum(1 for r in rows if r.status == "要確認")
        rcep_cnt = sum(1 for r in rows if "RCEP" in str(r.applied))
        s1, s2, s3, s4, s5 = st.columns(5)
        s1.metric("対象品番", total)
        s2.metric("確定(許可証/マスタ)", ok)
        s3.metric("うちRCEP適用", rcep_cnt)
        s4.metric("自動暫定", auto)
        s5.metric("要確認", warn)
        st.caption("🟦 青=RCEP協定 / 🟡 黄=自動暫定 / 🟥 赤=要確認")

        df = pd.DataFrame([{
            "PO": r.po_file, "社内品番": r.po_code, "商品名": r.product_name,
            "HSコード": r.hs_code, "関税率": r.rate_text, "適用区分": r.applied,
            "確信度": r.confidence, "状態": r.status, "突合先(HLI)": r.matched_hli,
            "根拠": r.evidence, "参照URL": r.source_url, "備考": r.notes,
        } for r in rows])
        st.subheader("突合結果（全 PO 合算）")
        df = force_rename(df)                       # 表示直前に列名を強制上書き
        st.dataframe(
            style_legacy(df), use_container_width=True, hide_index=True,
            column_config={"参照URL": st.column_config.LinkColumn(
                "参照URL（税関）", display_text="開く")},
        )
        st.download_button(
            "⬇️ CSV をダウンロード",
            data=T.rows_to_csv(rows).encode("utf-8-sig"),
            file_name="tariff_result.csv", mime="text/csv",
        )
