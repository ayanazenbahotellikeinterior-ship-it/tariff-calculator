# -*- coding: utf-8 -*-
"""関税率算出 — 解析・突合ロジック（Streamlit 非依存・単体テスト可能）

3資料（PO / PL Excel / 輸入許可証 PDF）を解析し、社内品番ごとに
  社内品番 → (PL/絵型カタログ) → HSコード → (許可証) → 関税率
の三ホップ突合を行う。

このモジュールは UI に依存しない純粋なロジック層。app.py から import して使う。
"""

from __future__ import annotations

import io
import re
import difflib
from dataclasses import dataclass, field, asdict
from typing import Optional

import pdfplumber
import xlrd

# 税率マスタ / 暫定税率データの既定パス、オンライン取得設定
import os as _os
_HERE = _os.path.dirname(_os.path.abspath(__file__))
MASTER_PATH = _os.path.join(_HERE, "tariff_master.csv")
PROVISIONAL_PATH = _os.path.join(_HERE, "tariff_provisional.csv")
# 税関 実行関税率表。最新版はインデックスから動的に判別する（URLは固定しない）。
TARIFF_INDEX_URL = "https://www.customs.go.jp/tariff/index.htm"
# インデックス取得に失敗した場合のみ使う保険のバージョン
TARIFF_FALLBACK_VERSION = "2026_04_01"
_TARIFF_TEMPLATE = None          # 解決済みの章ページURLテンプレート（{ch} を含む）
_TARIFF_VERSION = None           # 解決済みの版（YYYY_MM_DD）
_TARIFF_PAGE_CACHE: dict[str, str] = {}   # 章 -> HTML（実行中の再取得を防ぐ）


# ===========================================================================
# PDF文字化け 補正辞書（運用担当者が編集する場所）
# ---------------------------------------------------------------------------
# PDF（HSコード計算書など）のフォント埋め込みの都合で、抽出時に一部の漢字が
# 似た別字に化けることがあります。ここに「誤(キー): 正(値)」を追加すると、
# テキスト抽出直後に自動で置換されます。実務で誤変換を見つけたら追記してください。
#
# 注意: キーには「化けた珍しい字」だけを入れること。正しく出る常用字（綿/麻/箱/袋/製等）
#       をキーにすると正常な文字まで誤変換するため、必ず "誤→正" の方向で登録します。
# ---------------------------------------------------------------------------
PDF_CORRECTION_DICT: dict[str, str] = {
    # --- ご指摘の例 ---
    "剡": "製",   # 「紙剡」→「紙製」
    "壵": "装",   # 「包壵紙」→「包装紙」
    # --- 繊維・素材・包装まわりで化けやすい字の初期値（誤 → 正）---
    "緜": "綿",   # 「綿」の異体字/誤認識
    "蔴": "麻",   # 「麻」の誤認識
    "靑": "青",   # 旧字体→新字体
    "凉": "涼",
    "舘": "館",
    # 例: 実務で誤変換を見つけたら "誤": "正" を1行ずつ追加していく
    # （キーには必ず“化けた珍しい字”だけを入れる。常用字をキーにしない）
}


def apply_pdf_corrections(text: str) -> str:
    """抽出テキストに補正辞書を適用（誤認識字を正しい字へ一括置換）。"""
    if not text:
        return text
    for wrong, right in PDF_CORRECTION_DICT.items():
        if wrong and wrong != right and wrong in text:
            text = text.replace(wrong, right)
    return text


# ---------------------------------------------------------------------------
# データ構造
# ---------------------------------------------------------------------------
@dataclass
class CatalogItem:
    """PL / 絵型 / INV を编号(HLI-xxx)で統合した1商品の情報。"""
    hli: str
    english: str = ""
    chinese: str = ""
    japanese: str = ""
    material: str = ""
    usage: str = ""
    hs_code: str = ""          # 正規化済み "6207.29" 形式（上6桁）
    hs_raw: str = ""           # 元の表記
    hs10: str = ""             # 計算書由来の10桁HS "6207.29-0003"
    rate: str = ""             # 計算書由来の確定税率 "9.0%" / "FREE"
    ran: str = ""              # 計算書の欄No.


@dataclass
class PermitItem:
    """輸入許可証の1欄（HSコード + 関税率）。"""
    code6: str                 # "620729"
    hs: str                    # "6207.29"
    name: str = ""
    rate_text: str = ""        # "9%" / "FREE" / "4.5%"
    rate_pct: Optional[float] = None
    kbn: str = ""              # 関税率の適用区分記号 (G/S/M/P 等)
    origin: str = ""           # 原産地行 (例: "CN - CHINA - RCT4")


@dataclass
class POItem:
    code: str                  # 社内品番
    blob: str = ""             # マッチング用の説明テキスト
    name: str = ""             # PO 上の商品説明（突合できない時の表示用フォールバック）
    fallback_material: set = field(default_factory=set)  # PO 全体から推定した素材


@dataclass
class ResultRow:
    po_code: str
    po_file: str = ""          # 由来の PO ファイル名（複数 PO 一括処理用）
    product_name: str = ""
    hs_code: str = ""          # 上6桁 "6207.29"
    hs10: str = ""             # 計算書由来の10桁 "6207.29-0003"
    rate_text: str = ""
    confidence: str = ""       # 高 / 中 / 要確認
    status: str = "OK"         # OK / 要確認
    matched_hli: str = ""
    evidence: str = ""
    source_url: str = ""       # 暫定税率をオンライン参照した税関ページの実URL
    applied: str = ""          # 適用区分（通常 / RCEP協定 / 自動暫定 / 自動暫定(RCEP) 等）
    ran_no: str = ""           # 計算書の欄No.
    cur_lot: str = ""          # 今回の入荷ロット（POファイル名末尾より）
    cur_type: str = ""         # 今回の税率種別（通常 / RCEP）
    past_hs: str = ""          # 過去輸入時のHSコード（直近ロット）
    past_rate: str = ""        # 過去輸入時の税率（直近ロット・黄色セル優先）
    past_src: str = ""         # 過去税率の出所メモ（黄=正 / tax rate / RCEP）
    past_lots: str = ""        # 過去ロット別の税率履歴（テキスト）
    compare: str = ""          # ロット比較結果（同じ / 変更あり / 履歴なし）
    diff: bool = False         # 過去と今回で税率/HSに差異あり（アラート対象）
    score: float = 0.0
    notes: str = ""

    def as_dict(self) -> dict:
        return asdict(self)


# ---------------------------------------------------------------------------
# HSコード正規化
# ---------------------------------------------------------------------------
def normalize_hs(value) -> tuple[str, str]:
    """様々な表記の HS コードを ("6207.29", "620729") に正規化。

    【突合の統一ルール（貿易実務）】
    HS コードの **上6桁（類・項・号）は国際共通**で、7桁目以降は各国独自の統計細分。
    PO/PL（中国側コード or 上6桁のみ）と日本の許可書（10桁）は下桁が一致しないのが正常。
    そのため本システムの突合・比較は **常に上6桁(code6) で同一品目と判定** する。
    本関数が唯一の正規化窓口で、許可書・カタログ・税率マスタ・税率表・RCEP判定の
    全てがここで得た code6 をキーに比較する（10桁完全一致は行わない）。

    対応: 6207290000.0(float) / "6302.31-0000" / "9404.40-0202" / "620729"(6桁) 等。
    戻り値: ("6207.29"(表示用), "620729"(突合キー=上6桁))。判定不能なら ("", "")。
    注意: float 値では先頭ゼロが失われるため、第1〜9類など先頭0の HS は文字列で渡すこと。
    """
    if value is None:
        return "", ""
    if isinstance(value, (int, float)):
        if value == 0:
            return "", ""
        digits = str(int(round(value)))
    else:
        digits = re.sub(r"\D", "", str(value))
    if len(digits) < 6:
        return "", ""
    code6 = digits[:6]                       # ★上6桁のみを突合キーにする（下桁は無視）
    return f"{code6[:4]}.{code6[4:6]}", code6


# ---------------------------------------------------------------------------
# Excel (PL/INV/絵型) 解析
# ---------------------------------------------------------------------------
def _open_book(source) -> xlrd.book.Book:
    if isinstance(source, (bytes, bytearray)):
        return xlrd.open_workbook(file_contents=bytes(source))
    return xlrd.open_workbook(source)


def _find_header_row(sheet, must_contain: str = "DESCRIPTION", limit: int = 10) -> int:
    for r in range(min(sheet.nrows, limit)):
        row_text = " ".join(str(sheet.cell_value(r, c)) for c in range(sheet.ncols)).upper()
        if must_contain.upper() in row_text:
            return r
    return 0


def _col_map(sheet, header_row: int) -> dict[str, int]:
    """ヘッダ行のラベル→列番号。空白を除去して照合。"""
    cols = {}
    for c in range(sheet.ncols):
        label = str(sheet.cell_value(header_row, c)).strip()
        key = re.sub(r"\s+", "", label).upper()
        if key:
            cols[key] = c
    return cols


def parse_excel_catalog(source) -> dict[str, CatalogItem]:
    """PL Excel(INV/PL/絵型) を解析し HLI 番号で統合したカタログを返す。"""
    book = _open_book(source)
    all_sheets = list(book.sheets())

    def find_sheet(*keys, exact=False):
        """シート名にキーを含む(or 完全一致)シートを返す。例: 絵型（此份为准）も拾う。"""
        for s in all_sheets:
            name = s.name.strip().upper()
            for k in keys:
                k = k.upper()
                if (name == k) if exact else (k in name):
                    return s
        return None

    catalog: dict[str, CatalogItem] = {}

    def get_item(hli: str) -> CatalogItem:
        hli = hli.strip().upper()
        if hli not in catalog:
            catalog[hli] = CatalogItem(hli=hli)
        return catalog[hli]

    # --- PL シート: DESCRIPTION / H S CODE / 编号 ---
    pl = find_sheet("PL", exact=True) or find_sheet("PACKING", "装箱")
    if pl:
        hr = _find_header_row(pl)
        cm = _col_map(pl, hr)
        c_desc = cm.get("DESCRIPTION")
        c_hs = cm.get("HSCODE")
        c_no = cm.get("编号") or cm.get("編号") or cm.get("NO")
        c_cn = cm.get("中文")
        for r in range(hr + 1, pl.nrows):
            no = str(pl.cell_value(r, c_no)).strip() if c_no is not None else ""
            if not no or not no.upper().startswith("HLI"):
                continue
            it = get_item(no)
            if c_desc is not None:
                it.english = str(pl.cell_value(r, c_desc)).strip() or it.english
            if c_cn is not None:
                it.chinese = str(pl.cell_value(r, c_cn)).strip() or it.chinese
            if c_hs is not None:
                raw = pl.cell_value(r, c_hs)
                hs, _ = normalize_hs(raw)
                if hs:
                    it.hs_code = hs
                    it.hs_raw = str(raw)

    # --- 絵型 シート: DESCRIPTION / 日本語 / 材質 / 用途 / 编号 ---
    #     シート名は「絵型」「絵型（此份为准）」等の表記揺れに対応（部分一致）
    eg = find_sheet("絵型", "絵形", "ILLUST")
    if eg:
        hr = _find_header_row(eg)
        cm = _col_map(eg, hr)
        c_desc = cm.get("DESCRIPTION")
        c_jp = cm.get("日本語")
        c_mat = cm.get("材質")
        c_use = cm.get("用途")
        c_no = cm.get("编号") or cm.get("編号")
        c_cn = cm.get("中文")
        for r in range(hr + 1, eg.nrows):
            no = str(eg.cell_value(r, c_no)).strip() if c_no is not None else ""
            if not no or not no.upper().startswith("HLI"):
                continue
            it = get_item(no)
            if c_desc is not None and not it.english:
                it.english = str(eg.cell_value(r, c_desc)).strip()
            if c_cn is not None and not it.chinese:
                it.chinese = str(eg.cell_value(r, c_cn)).strip()
            if c_jp is not None:
                it.japanese = str(eg.cell_value(r, c_jp)).strip()
            if c_mat is not None:
                it.material = str(eg.cell_value(r, c_mat)).strip()
            if c_use is not None:
                it.usage = str(eg.cell_value(r, c_use)).strip()

    return catalog


# ---------------------------------------------------------------------------
# 許可証 PDF 解析
# ---------------------------------------------------------------------------
def parse_permit(source) -> dict[str, PermitItem]:
    """輸入許可証 PDF を解析し code6 → PermitItem の辞書を返す。"""
    text = _pdf_text(source)
    permits: dict[str, PermitItem] = {}

    # 「＜ 01 欄＞ ... ＜ 02 欄＞ ...」で欄ごとに分割
    blocks = re.split(r"＜\s*\d+\s*欄＞", text)
    for block in blocks:
        m_hs = re.search(r"品目番号\s+([0-9][0-9.\-]+)", block)
        if not m_hs:
            continue
        hs, code6 = normalize_hs(m_hs.group(1))
        if not code6:
            continue
        # 税表番号があればそちらを優先（より正規）
        m_tax = re.search(r"税表番号\s+([0-9][0-9.\-]+)", block)
        if m_tax:
            hs2, code6_2 = normalize_hs(m_tax.group(1))
            if code6_2:
                hs, code6 = hs2, code6_2

        m_name = re.search(r"品名\s+(.+?)\s+数量", block)
        name = m_name.group(1).strip() if m_name else ""

        # 関税率: 「関税率 S 4.5%」「関税率 G FREE」「関税率 M 2.8%」
        m_rate = re.search(r"関税率\s+([A-Z])?\s*(FREE|[0-9]+(?:\.[0-9]+)?\s*%)", block)
        rate_text, rate_pct, kbn = "", None, ""
        if m_rate:
            kbn = (m_rate.group(1) or "").strip()
            raw = m_rate.group(2).replace(" ", "")
            if raw.upper() == "FREE":
                rate_text, rate_pct = "FREE", 0.0
            else:
                rate_text = raw
                rate_pct = float(raw.replace("%", ""))

        # 原産地行（例: 「原産地 CN - CHINA - RCT4」）。RCEP判定の手掛かり。
        m_org = re.search(r"原産地\s+([A-Z].{0,40}?)(?:\s+減免税|\n|$)", block)
        origin = re.sub(r"\s+", " ", m_org.group(1)).strip() if m_org else ""

        # 同一 code6 が複数欄に出る場合は先勝ち（通常は一意）
        if code6 not in permits:
            permits[code6] = PermitItem(
                code6=code6, hs=hs, name=name,
                rate_text=rate_text, rate_pct=rate_pct, kbn=kbn, origin=origin,
            )
    return permits


# 関税率の適用区分記号 → 表示ラベル
_KBN_LABEL = {
    "M": "RCEP/EPA協定",
    "P": "特恵",
    "R": "特別特恵",
}


def kbn_label(kbn: str, origin: str = "") -> str:
    """区分記号を人間向けラベルへ。M かつ RCEP原産地なら「RCEP協定」と明示。"""
    if kbn == "M":
        return "RCEP協定" if ("RCT" in origin.upper() or "RCEP" in origin.upper()) else "EPA協定"
    return _KBN_LABEL.get(kbn, "通常")


def permit_is_rcep(permits: dict[str, PermitItem], permit_text: str = "") -> bool:
    """この許可証＝RCEP適用貨物か推定する。

    手掛かり: いずれかの欄が区分M / 原産地に RCT(=RCEP原産地基準) / 本文に原産地証明[*]。
    """
    if any(p.kbn == "M" for p in permits.values()):
        return True
    if any("RCT" in (p.origin or "").upper() for p in permits.values()):
        return True
    if re.search(r"原産地証明\s*\[\s*[*＊]\s*\]", permit_text):
        return True
    return False


# ---------------------------------------------------------------------------
# PO PDF 解析
# ---------------------------------------------------------------------------
# 金額（$1,625.00 / $35.00 / $0.00 等）
_PRICE_RE = re.compile(r"\$\s?[\d,]+(?:\.\d{2})?")
# 行頭の品番候補トークン（空白を含まない英数字のみ・6文字以上）
_CODE_TOK_RE = re.compile(r"^[0-9A-Za-z]{6,}$")
# 商品行ではない金額行（合計・前払い等）を除外するための先頭語
_PO_STOPWORDS = {
    "total", "subtotal", "deposit", "balance", "advance", "payment",
    "remark", "no", "item", "refer", "amount", "qty", "grand",
}
# 解析を打ち切る行（合計行＝テーブル末尾）。
# 注: ヘッダ部にある "Remark:" 行で誤って打ち切らないよう REMARK は含めない。
_PO_TERMINATORS = ("TOTAL", "GRAND TOTAL", "SUBTOTAL")


def _looks_like_code_row(line: str) -> bool:
    """行頭が品番トークンで、かつ金額を含む＝商品行、と判定。"""
    tokens = line.split()
    if not tokens:
        return False
    first = tokens[0]
    if not _CODE_TOK_RE.match(first):
        return False
    if first.lower() in _PO_STOPWORDS:
        return False
    if not _PRICE_RE.search(line):
        return False
    return True


def _clean_name(line: str) -> str:
    """商品行/説明行から表示用の商品名らしき部分を抽出（金額・サイズ等を除去）。"""
    s = _PRICE_RE.sub(" ", line)
    s = re.sub(r"[（(][^（）()]*[)）]", " ", s)          # （CM0244MBU）等の括弧書き
    s = re.sub(r"[WHwhDd]?\s?\d+(?:\.\d+)?\s?[×x*]\s?[WHwhDd]?\s?\d+(?:\.\d+)?\s?(?:cm|mm)?", " ", s)  # W28×H21cm
    s = re.sub(r"\b\d+(?:\.\d+)?\s?(?:gsm|cm|mm|pcs|g)?\b", " ", s, flags=re.IGNORECASE)  # 数量/単位
    s = re.sub(r"\b(free|top|grade|6a)\b", " ", s, flags=re.IGNORECASE)
    s = re.sub(r"\s+", " ", s).strip(" -:/")
    return s


def parse_po(source) -> list[POItem]:
    """PO PDF から社内品番リストを抽出（複数レイアウトに対応）。

    判定ルール:
      - 行頭が品番トークン（空白なし英数字6文字以上）＋ 同じ行に金額($) → 商品行
      - それ以外の非空行は直前の商品の説明(blob)として連結
    性別語の有無に依存しないため、cap/emask のように性別表記が無い PO にも対応。
    """
    text = _pdf_text(source)
    items: list[POItem] = []
    current: Optional[POItem] = None
    desc_lines: dict[int, list[str]] = {}   # item index -> 説明行リスト
    table_text_parts: list[str] = []

    for raw_line in text.splitlines():
        line = raw_line.strip()
        if not line:
            continue
        upper = line.upper()

        # テーブル後の注意書きに入ったら打ち切り
        if any(upper.startswith(t) for t in _PO_TERMINATORS):
            break
        # ページ番号など
        if re.search(r"\d\s*/\s*\d", line) and ("ページ" in line or "page" in line.lower()):
            continue

        if _looks_like_code_row(line):
            code = line.split()[0]
            current = POItem(code=code, blob=line)
            items.append(current)
            desc_lines[len(items) - 1] = []
            table_text_parts.append(line)
        elif current is not None:
            # 商品行に続く説明だけの行（"bottoms" / "WOMEN 100% cotton" 等）を連結
            current.blob += " " + line
            desc_lines[len(items) - 1].append(line)
            table_text_parts.append(line)

    # PO 全体から「主たる素材」を推定（各行に素材が無い品番のフォールバック用）。
    # 例: GW PO は polyester が多数・"10% Cotton" が少数 → 主たる素材は polyester。
    doc_material = _dominant_material(" ".join(table_text_parts))

    for idx, it in enumerate(items):
        it.fallback_material = set(doc_material)
        # 表示用商品名: 連結した説明行のうち最も「語」が多いものを採用
        candidates = [_clean_name(it.blob)] + [_clean_name(d) for d in desc_lines.get(idx, [])]
        candidates = [c for c in candidates if len(re.findall(r"[A-Za-z]{3,}", c)) >= 2]
        it.name = max(candidates, key=lambda c: len(re.findall(r"[A-Za-z]+", c)), default="")

    return items


# ---------------------------------------------------------------------------
# マッチング（社内品番 → カタログ）: カテゴリ/性別/素材 + 文字列類似度
# ---------------------------------------------------------------------------
# サブカテゴリ（具体的な品種）。これが一致すると最も強い手掛かり。
_CATEGORY_KEYWORDS = {
    # 注: 単独の " top" は "Top 6A Grade"(品質等級) を誤検出するため入れない。
    "TOPS":  ["pjsl", "sleeve", "tops", "トプス", "（上", "上着"],
    "PANTS": ["pjpt", "pant", "bottom", "trouser", "パンツ", "（下"],
    "DRESS": ["dress", "ドレス", "吊带", "ワンピ"],
    "ROBE":  ["robe", "gown", "ローブ", "浴袍", "浴衣"],
    "SET":   ["setup", "set up", "sets", " set ", "セット", "套装"],
    "CAP":   ["nightcap", "night cap", "cap", "帽", "ナイトキャップ", "ボンネット"],
    "EYEMASK": ["eye mask", "eyemask", "emask", "アイマスク", "眼罩", "眼マスク"],
    # 寝具・雑貨系
    "POUCH":   ["pouch", "ポーチ", "小袋", "袋包"],
    "CUSHION": ["cushion", "クッション", "靠垫"],
    "THROW":   ["throw", "スロー", "床旗", "ベッドスロー"],
    "SKIRT":   ["skirt", "スカート", "床裙"],
    "DUVET":   ["duvet", "comforter cover", "掛け布団", "被罩", "被套"],
    "SHEET":   ["box sheet", "flat sheet", "fitted sheet", "シーツ", "床罩", "床单"],
    "PILLOW":  ["pillow case", "pillowcase", "pillow", "ピロケース", "枕套", "枕袋"],
    "BLANKET": ["blanket", "ブランケット", "毯"],
    "BEDPAD":  ["bed pad", "bedpad", "woolpad", "wool pad", "mattress", "ベッドパッド",
                "敷きパッド", "敷パッド", "床垫", "床褥"],
    "TOWEL":   ["towel", "ectowel", "タオル", "毛巾"],
    "SLIPPER": ["slipper", "thslipper", "room shoes", "roomshoes", "スリッパ",
                "ルームシューズ", "拖鞋", "室内鞋"],
    # 女性インナー（HS 6208 系）。"slip" 単独は slipper と衝突するため使わない。
    "CAMISOLE":  ["camisole", "cami", "キャミ", "吊带背心", "背心"],
    "SLIPDRESS": ["slip dress", "slipdress", "silkslip", "スリップ", "吊带裙"],
    # 上位カテゴリ（パジャマ・ナイトウェア/女性インナー＝HS6208系をゆるく束ねる）
    "PAJAMA": ["pajama", "pyjama", "睡衣", "パジャマ", "pjpt", "pjsl", "ctstpj",
               "camisole", "cami", "silkslip", "slipdress", "キャミ", "スリップ"],
}
# 具体品種（PAJAMA は上位カテゴリなので除外）
_SUBCATS = {
    "TOPS", "PANTS", "DRESS", "ROBE", "SET", "CAP", "EYEMASK",
    "POUCH", "CUSHION", "THROW", "SKIRT", "DUVET", "SHEET", "PILLOW", "BLANKET", "BEDPAD",
    "TOWEL", "SLIPPER", "CAMISOLE", "SLIPDRESS",
}
def _detect_gender(text: str) -> set[str]:
    """性別を判定。'men' は 'women' の部分文字列なので、英単語は語境界で判定する。"""
    t = text.lower()
    g = set()
    # 女性: 単語/CJK/品番サフィックス(…l)
    if (re.search(r"\b(women|woman|womens|ladies|lady|female)\b", t)
            or any(k in t for k in ["女", "婦人"])
            or re.search(r"(pjptl|pjsll|pjssl|ctstpjl|dressl|robel)", t)):
        g.add("WOMEN")
    # 男性: 'men/man/male' は語境界で（women/female に内包されないように）
    if (re.search(r"\b(men|mens|mens'|man|male)\b", t)
            or any(k in t for k in ["男", "紳士"])
            or re.search(r"(pjptm|pjslm|pjssm|ctstpjm)", t)):
        g.add("MEN")
    return g
_MATERIAL_KEYWORDS = {
    "SILK":   ["silk", "シルク", "絹", "mulberry"],
    "COTTON": ["cotton", "棉", "コットン"],
    "LINEN":  ["linen", "亚麻", "リネン", "麻"],
    "WOOL":   ["wool", "羊毛", "ウール"],
    "POLY":   ["polyester", "ポリ"],
    "NYLON":  ["nylon", "ナイロン"],
    "PAPER":  ["paper", "紙", "纸"],
}


def _detect(text: str, mapping: dict[str, list[str]]) -> set[str]:
    t = text.lower()
    found = set()
    for key, kws in mapping.items():
        for kw in kws:
            if kw.lower() in t:
                found.add(key)
                break
    return found


def _dominant_material(text: str) -> set[str]:
    """テキスト中で最も多く出現する素材を返す（同数なら複数）。空なら空集合。"""
    t = text.lower()
    counts: dict[str, int] = {}
    for key, kws in _MATERIAL_KEYWORDS.items():
        c = sum(t.count(kw.lower()) for kw in kws)
        if c:
            counts[key] = c
    if not counts:
        return set()
    top = max(counts.values())
    return {k for k, v in counts.items() if v == top}


def _primary_material(text: str) -> set[str]:
    """「主たる素材」を返す（混紡は配合率の高い方を採用）。

    例:
      "棉55%、ポリエステル45%"  -> {COTTON}
      "80% polyester 10% Cotton" -> {POLY}
      "ポリエステル"(%表記なし)   -> {POLY}
    配合率が無ければ出現＝基礎点1。最大点の素材を返す（同点は複数）。
    """
    t = text.lower()
    weights: dict[str, int] = {}
    for key, kws in _MATERIAL_KEYWORDS.items():
        best = 0
        for kw in kws:
            kw = kw.lower()
            start = 0
            while True:
                i = t.find(kw, start)
                if i < 0:
                    break
                # キーワード前後の窓に配合率(%)があれば採用、無ければ基礎点1
                window = t[max(0, i - 8): i + len(kw) + 8]
                pcts = [int(x) for x in re.findall(r"(\d{1,3})\s*%", window)]
                best = max(best, max(pcts) if pcts else 1)
                start = i + len(kw)
        if best:
            weights[key] = best
    if not weights:
        return set()
    top = max(weights.values())
    return {k for k, v in weights.items() if v == top}


def _candidate_text(it: CatalogItem) -> str:
    return " ".join([it.english, it.japanese, it.material, it.usage, it.chinese])


def score_match(po: POItem, cand: CatalogItem) -> float:
    """PO 品番とカタログ1件の類似度を 0〜1 で返す。

    重み付け方針:
      - 素材・性別は「強い制約」（不一致は大きく減点）→ 綿↔シルクの誤マッチを防ぐ
      - カテゴリは段階評価（具体品種一致 > パジャマ系で同族 > 別物）
    """
    po_txt = po.code + " " + po.blob
    cand_txt = _candidate_text(cand)

    po_cat, cand_cat = _detect(po_txt, _CATEGORY_KEYWORDS), _detect(cand_txt, _CATEGORY_KEYWORDS)
    po_gen, cand_gen = _detect_gender(po_txt), _detect_gender(cand_txt)
    # 主たる素材（混紡は配合率の高い方）。PO 行に素材が無ければ PO 全体の主素材で補完。
    po_mat = _primary_material(po_txt) or set(po.fallback_material)
    # 素材は専用の「材質」列を優先（商品名に紛れ込んだ語のもらい事故を防ぐ）。
    # 材質列が空のときのみ名称等から推定する。
    cand_mat = (_primary_material(cand.material)
                if cand.material.strip() else _primary_material(cand_txt))

    s = 0.0
    # 素材（強い制約）
    if po_mat & cand_mat:
        s += 0.35
    elif po_mat and cand_mat:
        s -= 0.35
    # 性別（強い制約）
    if po_gen & cand_gen:
        s += 0.25
    elif po_gen and cand_gen:
        s -= 0.30
    # カテゴリ（段階評価）
    po_sub, cand_sub = po_cat & _SUBCATS, cand_cat & _SUBCATS
    if po_sub & cand_sub:
        s += 0.30                       # 具体品種が一致（tops=tops 等）
    elif po_cat & cand_cat:
        s += 0.18                       # 同族（PAJAMA を共有する等）
    elif po_cat and cand_cat:
        s += 0.08                       # どちらも品種ありだが別物
    # 英語名の文字列類似度（補助）
    sim = difflib.SequenceMatcher(None, po_txt.lower(), cand.english.lower()).ratio()
    s += 0.07 * sim
    return round(max(0.0, s), 4)


def match_po_to_catalog(po: POItem, catalog: dict[str, CatalogItem]) -> list[tuple[float, CatalogItem]]:
    """PO 1件を全カタログと突合し、(score, item) をスコア降順で返す。"""
    return sorted(
        ((score_match(po, c), c) for c in catalog.values()),
        key=lambda x: x[0], reverse=True,
    )


def _load_rate_csv(path: str) -> dict[str, str]:
    """HSコード,関税率[,備考] 形式の CSV を code6 -> 関税率 で読む。無ければ空。"""
    import csv
    rates: dict[str, str] = {}
    if not _os.path.exists(path):
        return rates
    with open(path, encoding="utf-8-sig", newline="") as fh:
        for raw in fh:
            line = raw.strip()
            if not line or line.startswith("#"):
                continue
            cells = next(csv.reader([line]))
            if len(cells) < 2:
                continue
            hs_cell, rate_cell = cells[0].strip(), cells[1].strip()
            if hs_cell in ("", "HSコード") or not rate_cell:
                continue
            _, code6 = normalize_hs(hs_cell)
            if code6:
                rates[code6] = rate_cell
    return rates


def load_tariff_master(path: Optional[str] = None) -> dict[str, str]:
    """ユーザー編集の税率マスタ（許可証に無い HS の補完用）。"""
    return _load_rate_csv(path or MASTER_PATH)


def load_provisional(path: Optional[str] = None) -> dict[str, str]:
    """暫定税率データ（自動暫定用）。オンライン取得分のキャッシュも兼ねる。"""
    return _load_rate_csv(path or PROVISIONAL_PATH)


def _http_get(url: str, timeout: int = 12) -> bytes:
    import urllib.request
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    return urllib.request.urlopen(req, timeout=timeout).read()


def resolve_latest_tariff(timeout: int = 12) -> tuple[str, str]:
    """税関インデックスから「実行関税率表」の最新版を動的に判別する。

    戻り値: (章ページURLテンプレート, 版YYYY_MM_DD)
    例: ("https://www.customs.go.jp/tariff/2026_04_01/data/j_{ch}.htm", "2026_04_01")
    取得に失敗したら保険バージョンを使う。1プロセス内で1回だけ解決してキャッシュ。
    """
    global _TARIFF_TEMPLATE, _TARIFF_VERSION
    if _TARIFF_TEMPLATE is not None:
        return _TARIFF_TEMPLATE, _TARIFF_VERSION
    version = TARIFF_FALLBACK_VERSION
    try:
        html = _http_get(TARIFF_INDEX_URL, timeout).decode("cp932", errors="replace")
        # /tariff/YYYY_MM_DD/ の全バージョンから最大（=最新）を採用
        versions = re.findall(r"/tariff/(\d{4}_\d{2}_\d{2})/", html)
        if versions:
            version = max(set(versions))   # YYYY_MM_DD は辞書順=日付順
    except Exception:  # noqa: BLE001  取得不可なら保険バージョン
        pass
    _TARIFF_VERSION = version
    _TARIFF_TEMPLATE = f"https://www.customs.go.jp/tariff/{version}/data/j_{{ch}}.htm"
    return _TARIFF_TEMPLATE, _TARIFF_VERSION


def _clean_cell(html: str) -> str:
    return re.sub(r"\s+", "", re.sub(r"<[^>]+>", "", html))


def _as_rate(cell: str) -> Optional[str]:
    """セル文字列が税率なら正規化して返す（"(4.5%)"→"4.5%" / "無税"→"FREE"）。違えば None。"""
    pm = re.search(r"\d+(?:\.\d+)?%", cell)
    if pm:
        return pm.group(0)
    if cell in ("無税", "Free", "free", "FREE"):
        return "FREE"
    return None


def _rcep_cn_column_index(txt: str) -> Optional[int]:
    """ヘッダから「RCEP(中国)」が税率列の何番目か(0=基本)を求める。失敗なら None。"""
    heads = [_clean_cell(h) for h in re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", txt, re.S)]
    i_base = i_rcep = None
    for i, h in enumerate(heads):
        if i_base is None and h.startswith("基本"):
            i_base = i
        if i_base is not None and "RCEP" in h and ("中国" in h):
            i_rcep = i
            break
    if i_base is None or i_rcep is None or i_rcep <= i_base:
        return None
    return i_rcep - i_base


def fetch_provisional_online(hs_code: str, timeout: int = 12
                             ) -> tuple[Optional[str], Optional[str], Optional[str]]:
    """税関 実行関税率表（最新版）から、その HS の (通常税率, RCEP中国税率, 参照URL) を取得。

    通常税率＝暫定（無ければ基本）。RCEP中国＝EPA欄の「RCEP(中国)」列。
    取得/解析できない値は None。最新版URLはインデックスから動的に判別する。
    """
    _, code6 = normalize_hs(hs_code)
    if not code6:
        return None, None, None
    template, _ = resolve_latest_tariff(timeout)
    ch = code6[:2]
    url = template.format(ch=ch)
    try:
        if ch in _TARIFF_PAGE_CACHE:
            txt = _TARIFF_PAGE_CACHE[ch]
        else:
            txt = _http_get(url, timeout).decode("cp932", errors="replace")
            _TARIFF_PAGE_CACHE[ch] = txt
    except Exception:  # noqa: BLE001  ネットワーク不通等は静かに失敗
        return None, None, url

    rcep_idx = _rcep_cn_column_index(txt)        # RCEP(中国)が税率列の何番目か(0=基本)

    hs = f"{code6[:4]}.{code6[4:6]}"
    # 見出し(HS)の出現位置ごとに、直後の <td> セルを「空セルも含めて位置どおり」に拾う。
    # 税率列は 基本(0)/暫定(1)/WTO(2)/特恵(3)/特別特恵(4)/各EPA.../RCEP(中国)(rcep_idx) の順。
    # ※空欄は「譲許除外」を意味するので、空セルを飛ばさず位置を保持することが重要。
    for m in re.finditer(re.escape(hs), txt):
        # 繊維章(50-63)等は見出しと税率セルが離れているため広めに窓を取る
        cells = [_clean_cell(c) for c in
                 re.findall(r"<t[dh][^>]*>(.*?)</t[dh]>", txt[m.start(): m.start() + 9000], re.S)]
        # 税率列の起点(=基本) を「最初の税率らしいセル」とする
        p0 = next((i for i, c in enumerate(cells) if _as_rate(c) is not None), None)
        if p0 is None:
            continue

        def col(j: int, _cells=cells, _p0=p0) -> Optional[str]:
            """税率列 j (0=基本) の値。空欄/範囲外は None。"""
            k = _p0 + j
            return _as_rate(_cells[k]) if k < len(_cells) else None

        # 通常税率: 暫定→WTO協定→基本 の順で「存在する値」を採用
        general = col(1) or col(2) or col(0)
        # RCEP(中国): 列が空欄(=譲許除外)なら None（後段で通常税率にフォールバック）
        rcep = col(rcep_idx) if rcep_idx is not None else None
        return general, rcep, url
    return None, None, url


def _lookup_rate(hs_code: str,
                 permits: dict[str, PermitItem],
                 master: dict[str, str],
                 provisional: Optional[dict[str, str]] = None
                 ) -> tuple[Optional[str], Optional[str]]:
    """HS から関税率を引く。優先順: 許可証 → ユーザー税率マスタ → 暫定税率データ。

    戻り値: (関税率, 出典)  出典は "permit"/"master"/"provisional"/None。
    """
    if not hs_code:
        return None, None
    _, code6 = normalize_hs(hs_code)
    if not code6:
        return None, None
    if code6 in permits:
        return permits[code6].rate_text, "permit"
    if code6 in master:
        return master[code6], "master"
    if provisional and code6 in provisional:
        return provisional[code6], "provisional"
    return None, None


def _rate_for(cand: CatalogItem,
              permits: dict[str, PermitItem],
              master: dict[str, str],
              provisional: Optional[dict[str, str]] = None) -> Optional[str]:
    """カタログ品の HS から関税率（許可証→マスタ→暫定の順）を引く（無ければ None）。"""
    return _lookup_rate(cand.hs_code, permits, master, provisional)[0]


# ---------------------------------------------------------------------------
# パイプライン
# ---------------------------------------------------------------------------
def build_rows(po_items: list[POItem],
               catalog: dict[str, CatalogItem],
               permits: dict[str, PermitItem],
               po_file: str = "",
               master: Optional[dict[str, str]] = None,
               provisional: Optional[dict[str, str]] = None,
               online_lookup: bool = True,
               rcep_mode: bool = False) -> list[ResultRow]:
    """解析済みの PO 品番リストを突合して結果行を作る（カタログ・許可証は解析済み）。

    master:      ユーザー税率マスタ（許可証に無い HS の補完用）
    provisional: 暫定税率データ（自動暫定）。オンライン取得分のキャッシュも兼ねる
    online_lookup: True なら未知HSを税関サイトから自動取得して暫定適用
    rcep_mode:   True なら未知HSの自動暫定で「RCEP(中国)税率」を優先適用
    """
    master = master or {}
    provisional = provisional if provisional is not None else {}
    LOW = 0.40        # これ未満は「確信できる一致なし」
    TIE = 0.08        # この差以内は同点候補とみなす

    rows: list[ResultRow] = []
    for po in po_items:
        scored = match_po_to_catalog(po, catalog)
        row = ResultRow(po_code=po.code, po_file=po_file)

        if not scored:
            row.confidence = row.status = "要確認"
            row.product_name = po.name
            row.notes = "カタログが空です"
            rows.append(row)
            continue

        best_s, best = scored[0]
        row.score = best_s

        # --- 確信できる一致が無い場合 ---
        if best_s < LOW:
            row.confidence = row.status = "要確認"
            row.product_name = po.name or best.english
            row.notes = "カタログ内に確信できる一致が見つかりませんでした（PL/許可証の組合せをご確認ください）"
            rows.append(row)
            continue

        # --- 突合できた ---
        # 同点候補（best と差 TIE 以内）の中から代表を選ぶ。
        # 優先: ①許可証/マスタ(確定)で税率が引ける ②暫定で引ける ③スコア最上位。
        near = [c for sc, c in scored if sc >= best_s - TIE]
        auth_near = [c for c in near if _rate_for(c, permits, master, None) is not None]
        if auth_near:
            best = auth_near[0]
            # 確定源どうしで税率が割れていたら競合（暫定推定は競合判定に含めない）
            rates_defined = {_rate_for(c, permits, master, None) for c in auth_near}
        else:
            prov_near = [c for c in near if _rate_for(c, permits, master, provisional) is not None]
            if prov_near:
                best = prov_near[0]
            rates_defined = set()   # 暫定は単一推定なので競合扱いしない

        row.product_name = best.english or po.name
        row.matched_hli = best.hli
        row.hs_code = best.hs_code
        ev = f"编号 {best.hli}"
        if best.material:
            ev += f" / 材質: {best.material}"

        # 税率の解決。RCEPモードでは RCEP税率を優先（許可証が区分Gで申告していても上書き）。
        _, code6 = normalize_hs(best.hs_code)
        permit_item = permits.get(code6) if code6 else None
        rate_text, rate_src, src_url = None, None, ""
        permit_declared = permit_item.rate_text if permit_item else ""   # 許可証の実申告（参考表示用）
        rcep_excluded = False                # RCEP(中国)が空欄＝譲許除外（減税対象外）

        if rcep_mode:
            general = None
            # ① 許可証が区分M（RCEP申告済み）なら、それが正規のRCEP税率（確定）
            if permit_item and permit_item.kbn == "M":
                rate_text, rate_src = permit_item.rate_text, "permit_rcep"
            # ② それ以外（許可証が区分G／許可証に無い）→ 税関RCEP(中国)列を参照
            if rate_text is None and best.hs_code and online_lookup:
                general, rcep, used_url = fetch_provisional_online(best.hs_code)
                src_url = used_url or ""
                if rcep:                       # RCEP(中国)に値あり → 減税適用
                    rate_text, rate_src = rcep, "auto_rcep"
                elif general is not None:      # RCEP(中国)が空欄 → 譲許除外（通常税率へ）
                    rcep_excluded = True
            # ③〜⑥ RCEP除外/取得不可: 通常税率にフォールバック（許可証→マスタ→オンライン通常→内蔵）
            if rate_text is None and permit_item:
                rate_text, rate_src = permit_item.rate_text, "permit"
            if rate_text is None and code6 in master:
                rate_text, rate_src = master[code6], "master"
            if rate_text is None and general:
                rate_text, rate_src = general, "auto"
            if rate_text is None and code6 in provisional:
                rate_text, rate_src = provisional[code6], "provisional"
        else:
            # 通常モード（従来）: 許可証→マスタ→オンライン通常→内蔵暫定
            rate_text, rate_src = _lookup_rate(best.hs_code, permits, master, None)
            if rate_text is None and best.hs_code and online_lookup:
                general, rcep, used_url = fetch_provisional_online(best.hs_code)
                src_url = used_url or ""
                if general:
                    rate_text, rate_src = general, "auto"
            if rate_text is None and code6 in provisional:
                rate_text, rate_src = provisional[code6], "provisional"

        if not best.hs_code:
            row.confidence = row.status = "要確認"
            row.notes = "PL に HS コードが見つかりませんでした"
        elif rate_text is None:
            row.confidence = row.status = "要確認"
            row.notes = f"HS {best.hs_code} の関税率を特定できませんでした（許可証・マスタ・税率表いずれも該当なし）"
        elif len(rates_defined) > 1:
            # 同点の候補同士で税率が割れている → 人手確認
            row.rate_text = rate_text
            row.confidence = row.status = "要確認"
            row.notes = "複数候補で関税率が一致しないため確認が必要です"
        else:
            row.rate_text = rate_text
            # 確信度は突合スコアで決定
            if best_s >= 0.55:
                row.confidence = "高"
            elif best_s >= 0.45:
                row.confidence = "中"
            else:
                row.confidence = "要確認"

            # 出典で状態・適用区分・注記を決定
            if rate_src == "permit_rcep":         # 許可証が区分M（RCEP）で申告済み（確定）
                if permit_item and permit_item.name:
                    ev += f" / 許可証品名: {permit_item.name}"
                row.applied = kbn_label(permit_item.kbn, permit_item.origin)  # RCEP協定
                ev += f" / 適用区分: {row.applied}(許可証 区分M)"
                row.status = "OK" if row.confidence != "要確認" else "要確認"
            elif rate_src == "permit":
                permit = permits.get(normalize_hs(best.hs_code)[1])
                if permit and permit.name:
                    ev += f" / 許可証品名: {permit.name}"
                if permit:
                    row.applied = kbn_label(permit.kbn, permit.origin)   # 通常/RCEP協定/特恵 等
                    if permit.kbn:
                        ev += f" / 適用区分: {row.applied}(区分{permit.kbn})"
                row.status = "OK" if row.confidence != "要確認" else "要確認"
            elif rate_src == "master":
                ev += " / 税率: 税率マスタ参照（許可証外）"
                row.applied = "マスタ"
                row.notes = "関税率は税率マスタから補完（許可証に該当HS無し）"
                row.status = "OK" if row.confidence != "要確認" else "要確認"
            elif rate_src == "auto_rcep":         # オンライン最新版・RCEP(中国)
                _, ver = resolve_latest_tariff()
                ev += f" / 税率: 税関サイト自動取得 RCEP(中国)（{ver}版）: {src_url}"
                row.source_url = src_url
                row.applied = "RCEP(自動暫定)"
                note = f"RCEP貨物のため税関サイト({ver}版)のRCEP(中国)税率を適用。"
                if permit_declared:               # 許可証は区分Gで別税率を申告していた場合は明示
                    note += f"（参考: 許可証の実申告は通常 {permit_declared}）"
                note += " 最終税率は要確認。"
                row.notes = note
                row.status = "OK（自動暫定）" if row.confidence != "要確認" else "要確認"
            else:  # auto（通常・オンライン） / provisional（内蔵・オフライン保険）
                if rate_src == "auto":
                    _, ver = resolve_latest_tariff()
                    ev += f" / 税率: 税関サイト自動取得（{ver}版・暫定）: {src_url}"
                    row.source_url = src_url
                    row.notes = f"許可証に無いHSのため税関サイト({ver}版)から暫定税率を自動適用。最終税率は要確認。"
                else:
                    ev += " / 税率: 内蔵暫定データ（オフライン・許可証外・暫定）"
                    row.notes = "オンライン参照不可のため内蔵の暫定税率を適用。最終税率は要確認。"
                row.applied = "自動暫定"
                row.status = "OK（自動暫定）" if row.confidence != "要確認" else "要確認"

            # RCEP(中国)が空欄＝譲許除外で通常税率にフォールバックした場合は明示
            if rcep_excluded and rate_src in ("permit", "master", "auto", "provisional"):
                ev += " / RCEP(中国)は譲許除外（空欄）のため通常税率を適用"
                row.applied = (row.applied or "通常") + "(RCEP除外)"
                row.notes = ((row.notes + " / ") if row.notes else "") + \
                    "RCEP(中国)欄が空欄＝譲許除外のため、RCEPでも減税されず通常税率を適用。"

            if row.confidence == "要確認":
                row.status = "要確認"
                row.notes = (row.notes + " / " if row.notes else "") + "突合の確信度が低いため確認推奨"

        row.evidence = ev
        rows.append(row)

    return rows


def detect_rcep_mode(permit_source, permits: dict[str, PermitItem]) -> bool:
    """許可証からRCEP適用貨物かを自動判定（区分M / 原産地RCT / 原産地証明[*]）。"""
    try:
        permit_text = _pdf_text(permit_source)
    except Exception:  # noqa: BLE001
        permit_text = ""
    return permit_is_rcep(permits, permit_text)


def run_pipeline(po_source, excel_source, permit_source,
                 online_lookup: bool = True, rcep_mode: Optional[bool] = None) -> list[ResultRow]:
    """単一 PO を突合（従来互換）。rcep_mode=None なら許可証から自動判定。"""
    catalog = parse_excel_catalog(excel_source)
    permits = parse_permit(permit_source)
    master = load_tariff_master()
    provisional = load_provisional()
    if rcep_mode is None:
        rcep_mode = detect_rcep_mode(permit_source, permits)
    return build_rows(parse_po(po_source), catalog, permits,
                      master=master, provisional=provisional,
                      online_lookup=online_lookup, rcep_mode=rcep_mode)


def run_pipeline_multi(po_sources, excel_source, permit_source,
                       online_lookup: bool = True,
                       rcep_mode: Optional[bool] = None) -> list[ResultRow]:
    """複数 PO を一括突合。カタログ・許可証・各税率データの読込は1回だけ使い回す。

    po_sources: [(ファイル名, bytes/パス), ...]
    online_lookup: True なら未知HSの暫定税率を税関サイトから自動取得（自動暫定）
    rcep_mode:   None=許可証から自動判定 / True/False=手動指定
    戻り値: 全 PO の結果行を連結したリスト（各行に po_file を付与）。
    """
    catalog = parse_excel_catalog(excel_source)
    permits = parse_permit(permit_source)
    master = load_tariff_master()
    provisional = load_provisional()       # 全PO横断で共有（取得分はメモリにキャッシュ）
    if rcep_mode is None:
        rcep_mode = detect_rcep_mode(permit_source, permits)

    all_rows: list[ResultRow] = []
    for label, src in po_sources:
        try:
            po_items = parse_po(src)
        except Exception as e:  # noqa: BLE001
            row = ResultRow(po_code="(解析失敗)", po_file=label,
                            confidence="要確認", status="要確認",
                            notes=f"PO の読み込みに失敗: {e}")
            all_rows.append(row)
            continue
        all_rows.extend(build_rows(po_items, catalog, permits, po_file=label,
                                   master=master, provisional=provisional,
                                   online_lookup=online_lookup, rcep_mode=rcep_mode))
    return all_rows


# ---------------------------------------------------------------------------
# 内部ユーティリティ
# ---------------------------------------------------------------------------
def _normalize_text(s: str) -> str:
    """抽出テキストの文字化けを安全に軽減して正規化する。

    重要: 全角→半角(NFKC)は行わない。許可証の『＜ 01 欄＞』等の全角記号や
    カタカナ長音符『ー』を保持する必要があるため（NFKCは ＜＞ を < > に変えて
    欄分割を壊す）。ここでは不可視文字の除去・ハイフン統一・空白圧縮のみ。
    """
    import unicodedata
    if not s:
        return ""
    # ダッシュ・ハイフン類（HSコードの "-" 等）を半角ハイフンに統一。
    # ※カタカナ長音符 'ー'(U+30FC) は日本語なので絶対に置換しない。
    s = re.sub(r"[‐‑‒–—―−－]", "-", s)
    # ゼロ幅・BOM・異体字セレクタ等の不可視文字を除去
    s = re.sub(r"[​-‏‪-‮﻿­]", "", s)
    s = "".join(ch for ch in s if ch == "\n" or ch == "\t" or unicodedata.category(ch)[0] != "C")
    # 行内の連続スペースを1つに（改行は保持）
    s = re.sub(r"[ \t　]+", " ", s)
    # 文字化け補正辞書（誤認識字 → 正字）を適用
    s = apply_pdf_corrections(s)
    return s


def _pdf_text(source) -> str:
    if isinstance(source, (bytes, bytearray)):
        fh = io.BytesIO(bytes(source))
    else:
        fh = source
    parts = []
    with pdfplumber.open(fh) as pdf:
        for page in pdf.pages:
            # x_tolerance を少し上げると列の文字結合精度が安定する
            txt = page.extract_text(x_tolerance=1.5, y_tolerance=3) or ""
            parts.append(txt)
    return _normalize_text("\n".join(parts))


# ===========================================================================
# 新方式: 「HSコード計算書(PDF)」を正とする突合 ＋ 過去輸入履歴(Excel)との比較
# ===========================================================================
_CALC_HS10 = re.compile(r"\d{4}\.\d{2}-\d{4}")
_CALC_RATE = re.compile(r"FREE|\d+(?:\.\d+)?\s*%")
# アンカー行: 先頭が No. で、HS(10桁) と 税率 と末尾の欄(数字) を含む
_CALC_ANCHOR = re.compile(
    r"^\s*(\d{1,3})\s+(.+?\d{4}\.\d{2}-\d{4}.+?(?:FREE|\d+(?:\.\d+)?\s*%)\s+\d{1,2})\s*$")


def _english_run(s: str) -> str:
    """文字列中で最も「商品名らしい」英語の連なり（英字数が最多）を返す。"""
    runs = re.findall(r"[A-Za-z][0-9A-Za-z%&/.'\- ]{3,}", s or "")
    cands = [r.strip(" -/.") for r in runs]
    cands = [r for r in cands if re.search(r"[A-Za-z]{2,}", r)]
    if not cands:
        return ""
    return max(cands, key=lambda r: len(re.findall(r"[A-Za-z]", r)))


def _norm_rate_text(rate: str) -> str:
    """税率テキストを正規化（"9.0%"→"9.0%" / "FREE"はそのまま）。空は空。"""
    r = (rate or "").strip().replace(" ", "")
    return r


def rate_to_pct(text) -> Optional[float]:
    """税率テキスト/数値を割合(0.09 等)に正規化。FREE→0.0。判定不能→None。"""
    if text is None:
        return None
    s = str(text).strip()
    if not s:
        return None
    if s.upper() in ("FREE", "無税"):
        return 0.0
    s = s.replace("%", "").replace("％", "").strip()
    try:
        v = float(s)
    except ValueError:
        return None
    return round(v / 100.0, 5) if v > 1.5 else round(v, 5)   # "9.0"→0.09 / 0.09→0.09


def parse_calc_sheet(source) -> dict[str, CatalogItem]:
    """HSコード計算書(②ページ以降)を解析し、商品ごとに確定HS(10桁)+税率を持つ
    カタログ（CatalogItem）を返す。①(サマリー)行は No.始まりでないため自然に除外される。"""
    text = _pdf_text(source)
    items: list[CatalogItem] = []
    buffer: list[str] = []                      # 直近アンカー以降の非アンカー行
    for raw in text.splitlines():
        s = raw.strip()
        if not s:
            continue
        m = _CALC_ANCHOR.match(s)
        if m and _CALC_HS10.search(s):
            hs10 = _CALC_HS10.search(s).group(0)
            after = s[s.index(hs10) + len(hs10):]
            rm = _CALC_RATE.search(after)
            rate = rm.group(0) if rm else ""
            ranm = re.search(r"(\d{1,2})\s*$", s)
            ran = ranm.group(1) if ranm else ""
            body = s[m.end(1):].strip()
            pre = " ".join(buffer)
            # 英語商品名: 行内(HSより前) → 直前バッファ の順で拾う（折返し対策）
            # 商品名: 行内(HSより前) と 直前バッファ を合わせ、最も商品名らしい英語を採用
            eng = _english_run(pre + " " + body.split(hs10)[0])
            it = CatalogItem(
                hli=f"CALC-{int(m.group(1)):03d}", english=eng,
                material=(pre + " " + body), hs10=hs10,
                rate=_norm_rate_text(rate), ran=ran, hs_code=normalize_hs(hs10)[0],
            )
            if items and pre:                   # 境界行は直前itemの材質にも付与（帰属両取り）
                items[-1].material += " " + pre
            items.append(it)
            buffer = []
        elif items or True:
            buffer.append(s)
    if items and buffer:
        items[-1].material += " " + " ".join(buffer)
    return {it.hli: it for it in items}


# --- 過去輸入履歴(Excel) -----------------------------------------------------
HISTORY_PATH = _os.path.join(_HERE, "関税率履歴一覧表.xlsx")


def _norm_sku(code: str) -> str:
    """品番を比較用に正規化（英数小文字のみ）。"""
    return re.sub(r"[^0-9a-z]", "", str(code).lower())


def _is_yellow_fill(cell) -> bool:
    """セルが黄色ハイライトか判定（rgb/indexed/theme(Accent4≒黄) に対応）。"""
    try:
        f = cell.fill
        if f is None or f.patternType is None:
            return False
        fg = f.fgColor
        if fg is None:
            return False
        if fg.type == "rgb":
            rgb = fg.rgb
            if isinstance(rgb, str) and len(rgb) >= 6:
                r, g, b = int(rgb[-6:-4], 16), int(rgb[-4:-2], 16), int(rgb[-2:], 16)
                return r > 180 and g > 160 and b < 140      # 黄〜金系
        elif fg.type == "indexed":
            return fg.indexed in (5, 13, 26, 34, 43, 44, 51)  # Excel標準の黄系
        elif fg.type == "theme":
            return fg.theme in (7,)                          # Accent4 ≒ 黄/金
    except Exception:  # noqa: BLE001
        return False
    return False


def _norm_lot(v) -> str:
    """LOT表記を正規化（全角→半角、空白除去）。例 '３C '→'3C'。"""
    import unicodedata
    if v is None:
        return ""
    s = unicodedata.normalize("NFKC", str(v)).strip()
    return re.sub(r"\s+", "", s).upper()


def lot_from_filename(name: str) -> str:
    """POファイル名から今回ロット（西暦下1桁＋四半期A〜D）を抽出。

    例: 'PO_HLI_19silk_6A.pdf'→'6A' / 'PO_5D_Towels .pdf'→'5D' / '..._5D(2)'→'5D'
    """
    base = str(name).rsplit(".", 1)[0]
    cands = re.findall(r"(?<![0-9A-Za-z])([0-9][A-Da-d])(?![0-9A-Za-z])", base)
    return cands[-1].upper() if cands else ""


def lot_sort_key(lot: str):
    """ロットの新旧比較キー（西暦下1桁＋四半期）。比較不能は最小。"""
    m = re.match(r"([0-9])\s*([A-D])", lot.upper())
    if not m:
        return (-1, "")
    return (int(m.group(1)), m.group(2))


def load_history(source=None) -> dict:
    """過去輸入履歴Excelを 正規化品番 -> [ロット別レコード...] に変換。

    各レコード: {lot, hs, rate, rate_pct, type(通常/RCEP), yellow}
    税率は「黄色ハイライトされたセル(=実適用の正)」を最優先、無ければ tax→RCEP。
    HS/税率/RCEP/LOT は前方補完（グループ先頭のみ値があるため）。
    source は bytes / パス / None(既定パス) のいずれも可（アップロードのbytesに対応）。
    """
    import openpyxl
    hist: dict[str, list] = {}
    try:
        if isinstance(source, (bytes, bytearray)):
            wb = openpyxl.load_workbook(io.BytesIO(bytes(source)), data_only=True)
        else:
            path = source or HISTORY_PATH
            if not _os.path.exists(path):
                return hist
            wb = openpyxl.load_workbook(path, data_only=True)
    except Exception:  # noqa: BLE001  ロック/破損時は履歴なしで継続
        return hist
    ws = wb["関税率履歴"] if "関税率履歴" in wb.sheetnames else wb[wb.sheetnames[0]]

    # ヘッダ行（'対象品番' を含む行）を探して列位置を特定
    col = {}
    hdr_row = None
    for r in range(1, min(8, ws.max_row) + 1):
        labels = {str(ws.cell(r, c).value).strip(): c
                  for c in range(1, ws.max_column + 1) if ws.cell(r, c).value}
        if any("対象品番" in k or k == "品番" for k in labels):
            hdr_row = r
            for k, c in labels.items():
                if "対象品番" in k or k == "品番":
                    col["sku"] = c
                elif "HSCODE" in k.upper() or k == "HSコード":
                    col["hs"] = c
                elif k == "tax rate":
                    col["tax"] = c
                elif k.upper() == "RCEP":
                    col["rcep"] = c
                elif k.upper() == "LOT":
                    col["lot"] = c
            break
    if hdr_row is None or "sku" not in col:
        return hist

    last_hs = last_tax = last_rcep = last_lot = None
    for r in range(hdr_row + 1, ws.max_row + 1):
        sku = ws.cell(r, col["sku"]).value
        hs = ws.cell(r, col["hs"]).value if "hs" in col else None
        tax = ws.cell(r, col["tax"]).value if "tax" in col else None
        rcep = ws.cell(r, col["rcep"]).value if "rcep" in col else None
        lot = ws.cell(r, col["lot"]).value if "lot" in col else None
        tax_yellow = _is_yellow_fill(ws.cell(r, col["tax"])) if "tax" in col else False
        rcep_yellow = _is_yellow_fill(ws.cell(r, col["rcep"])) if "rcep" in col else False
        # 前方補完
        if hs not in (None, ""):
            last_hs = re.sub(r"\s+", "", str(hs))
        if tax not in (None, ""):
            last_tax = tax
        if rcep not in (None, ""):
            last_rcep = rcep
        if _norm_lot(lot):
            last_lot = _norm_lot(lot)
        if sku in (None, ""):
            continue
        key = _norm_sku(sku)
        if len(key) < 4:
            continue
        eff_tax = tax if tax not in (None, "") else last_tax
        eff_rcep = rcep if rcep not in (None, "") else last_rcep
        # 適用税率と種別: 黄色セル優先 → tax(通常) → RCEP
        if rcep_yellow and eff_rcep not in (None, ""):
            rate, typ = eff_rcep, "RCEP"
        elif tax_yellow and eff_tax not in (None, ""):
            rate, typ = eff_tax, "通常"
        elif eff_tax not in (None, ""):
            rate, typ = eff_tax, "通常"
        elif eff_rcep not in (None, ""):
            rate, typ = eff_rcep, "RCEP"
        else:
            rate, typ = None, ""
        rec = {
            "lot": last_lot or "",
            "hs": re.sub(r"\s+", "", str(hs)) if hs not in (None, "") else (last_hs or ""),
            "rate": rate,
            "rate_pct": rate_to_pct(rate),
            "type": typ,
            "yellow": bool(rcep_yellow or tax_yellow),
        }
        hist.setdefault(key, []).append(rec)
    return hist


def history_lookup(po_code: str, hist: dict) -> list:
    """PO品番(色サフィックス付き)に対し、履歴の基底品番で最長前方一致のレコード群を返す。"""
    if not hist:
        return []
    pk = _norm_sku(po_code)
    if pk in hist:
        return hist[pk]
    best, best_len = [], 0
    for k, recs in hist.items():
        if (pk.startswith(k) or k.startswith(pk)) and len(k) > best_len:
            best, best_len = recs, len(k)
    return best


def _past_lots_text(recs: list) -> str:
    """ロット別の過去税率を新しい順で 'LOT 6A:3.8%(通常) / ...' のテキストに。"""
    by_lot = {}
    for rec in recs:
        lot = rec.get("lot") or "?"
        # 同一ロットは黄色(確定)を優先、無ければ最初を採用
        if lot not in by_lot or (rec.get("yellow") and not by_lot[lot].get("yellow")):
            by_lot[lot] = rec
    items = sorted(by_lot.items(), key=lambda kv: lot_sort_key(kv[0]), reverse=True)
    parts = []
    for lot, rec in items[:5]:
        rate = _fmt_rate(rec.get("rate")) or "-"
        typ = rec.get("type") or ""
        parts.append(f"LOT {lot}:{rate}" + (f"({typ})" if typ else ""))
    return " / ".join(parts)


def _latest_past(recs: list, exclude_lot: str = "") -> Optional[dict]:
    """比較用の代表（最新ロット）。exclude_lot は除外（今回ロットを除く）。"""
    cands = [r for r in recs if r.get("rate_pct") is not None]
    if exclude_lot:
        ex = [r for r in cands if _norm_lot(r.get("lot")) != exclude_lot.upper()]
        cands = ex or cands
    if not cands:
        return None
    return max(cands, key=lambda r: lot_sort_key(r.get("lot") or ""))


def classify_rate_type(hs_code: str, rate_text: str, online: bool = True) -> str:
    """今回の確定税率が 通常 か RCEP かを、税関の一般税率/RCEP(中国)と比較して判定。"""
    pct = rate_to_pct(rate_text)
    if pct is None or not hs_code or not online:
        return ""
    try:
        g, rcep, _ = fetch_provisional_online(hs_code)
    except Exception:  # noqa: BLE001
        return ""
    gp, rp = rate_to_pct(g), rate_to_pct(rcep)
    if rp is not None and abs(pct - rp) < 1e-6 and (gp is None or abs(rp - gp) > 1e-6):
        return "RCEP"
    if gp is not None and abs(pct - gp) < 1e-6:
        return "通常"
    if rp is not None and abs(pct - rp) < 1e-6:
        return "RCEP"
    return "通常"


# --- 計算書を正とするパイプライン -------------------------------------------
def build_rows_calc(po_items: list[POItem],
                    calc_catalog: dict[str, CatalogItem],
                    hist: dict,
                    po_file: str = "",
                    cur_lot: str = "",
                    online_type: bool = True) -> list[ResultRow]:
    """PO を「計算書カタログ」に突合し、確定HS(10桁)+税率を採用。
    今回ロット・税率種別(通常/RCEP)を付与し、過去ロット履歴と比較して同じ/変更ありを判定。"""
    LOW = 0.40
    rows: list[ResultRow] = []
    for po in po_items:
        scored = match_po_to_catalog(po, calc_catalog)
        row = ResultRow(po_code=po.code, po_file=po_file, cur_lot=cur_lot)
        best_s, best = (scored[0] if scored else (0.0, None))
        row.score = best_s

        if best is None or best_s < LOW:
            row.confidence = row.status = "要確認"
            row.product_name = po.name or (best.english if best else "")
            row.notes = "計算書に確信できる一致が見つかりませんでした"
        else:
            row.product_name = best.english or po.name
            row.matched_hli = best.hli
            row.hs_code = best.hs_code
            row.hs10 = best.hs10
            row.rate_text = best.rate
            row.ran_no = best.ran
            row.evidence = f"計算書No.{best.ran} / HS {best.hs10}"
            row.confidence = "高" if best_s >= 0.55 else ("中" if best_s >= 0.45 else "要確認")
            row.status = "OK" if row.confidence != "要確認" else "要確認"
            row.applied = "計算書(確定)"
            # 今回の税率種別（通常 / RCEP）
            row.cur_type = classify_rate_type(best.hs10 or best.hs_code, best.rate, online=online_type)

        # 過去ロット履歴との比較
        recs = history_lookup(po.code, hist)
        if recs:
            row.past_lots = _past_lots_text(recs)
            rep = _latest_past(recs, exclude_lot=cur_lot) or _latest_past(recs)
            if rep:
                row.past_hs = rep.get("hs", "")
                row.past_rate = _fmt_rate(rep.get("rate"))
                row.past_src = f"LOT {rep.get('lot','?')}/{rep.get('type','')}"
                now_pct = rate_to_pct(row.rate_text)
                past_pct = rep.get("rate_pct")
                if now_pct is None:
                    row.compare = "—"
                elif past_pct is not None and abs(now_pct - past_pct) > 1e-6:
                    row.compare = "変更あり"
                    row.diff = True
                    row.notes = ((row.notes + " / ") if row.notes else "") + \
                        f"⚠過去LOT{rep.get('lot','?')}({row.past_rate})→今回{row.rate_text} 税率変更"
                else:
                    row.compare = "同じ"
                    # HS(上6桁)相違も変更扱い
                    if row.hs_code and rep.get("hs") and \
                            normalize_hs(row.hs_code)[1] != normalize_hs(rep["hs"])[1]:
                        row.compare = "変更あり(HS)"
                        row.diff = True
        else:
            row.compare = "履歴なし"
        rows.append(row)
    return rows


def _fmt_rate(v) -> str:
    """履歴の税率(0.09 等)を表示用 '9.0%' に。FREE/文字はそのまま。"""
    if v is None:
        return ""
    if isinstance(v, str):
        s = v.strip()
        if s.upper() in ("FREE", "無税"):
            return "FREE"
        if "%" in s:
            return s
        try:
            v = float(s)
        except ValueError:
            return s
    pct = v * 100 if v <= 1.5 else v
    if abs(pct) < 1e-9:
        return "FREE"
    return f"{round(pct, 2):g}%"


def run_pipeline_calc(po_sources, calc_source, history_source=None,
                      online_type: bool = True) -> list[ResultRow]:
    """計算書(正)＋過去履歴 で複数POを一括試算。

    po_sources: [(ファイル名, bytes/パス), ...]
    calc_source: HSコード計算書PDF（bytes/パス）
    history_source: 関税率履歴Excel（bytes/パス）。None なら既定パスを試す。
    online_type: 今回の税率種別(通常/RCEP)を税関サイトと比較して判定するか。
    """
    calc_catalog = parse_calc_sheet(calc_source)
    try:
        hist = load_history(history_source) if history_source is not None else load_history()
    except Exception:  # noqa: BLE001
        hist = {}

    all_rows: list[ResultRow] = []
    for label, src in po_sources:
        cur_lot = lot_from_filename(label)
        try:
            po_items = parse_po(src)
        except Exception as e:  # noqa: BLE001
            all_rows.append(ResultRow(po_code="(解析失敗)", po_file=label, cur_lot=cur_lot,
                                      confidence="要確認", status="要確認",
                                      notes=f"PO の読み込みに失敗: {e}"))
            continue
        all_rows.extend(build_rows_calc(po_items, calc_catalog, hist, po_file=label,
                                        cur_lot=cur_lot, online_type=online_type))
    return all_rows


def rows_to_csv(rows: list[ResultRow]) -> str:
    import csv
    buf = io.StringIO()
    writer = csv.writer(buf)
    writer.writerow(["POファイル", "社内品番", "今回LOT", "商品名", "今回HSコード", "今回税率", "今回種別",
                     "過去HS", "過去税率", "ロット比較", "過去ロット履歴",
                     "確信度", "状態", "計算書No.", "根拠", "備考"])
    for r in rows:
        writer.writerow([
            r.po_file, r.po_code, r.cur_lot, r.product_name, (r.hs10 or r.hs_code),
            r.rate_text, r.cur_type, r.past_hs, r.past_rate, r.compare, r.past_lots,
            r.confidence, r.status, r.ran_no, r.evidence, r.notes,
        ])
    return buf.getvalue()
