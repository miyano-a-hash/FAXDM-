# -*- coding: utf-8 -*-
"""
FAXDM 校正ツール（やどかり） ― Streamlit アプリ

PDF原稿をアップロードすると、月別マスタ（YYMM_やどかり）と FaxDM訴求文 を参照して
次の項目をチェックし、結果を画面とExcelで返します。

  ① 日付と曜日が合っているか
  ② メニュー名がマスタと完全一致しているか（メイン/サブ/副菜2種/サラダ、贅沢あり版は贅沢弁当）
  ③ 日付の上のアイコン（プレミアム/スペシャル/フェア/贅沢プレミアム）と名前がマスタと合っているか
  ④ イチオシ欄の日付・曜日・メニュー・一言コメントが FaxDM訴求文 と合っているか
  ⑤ 贅沢あり版：「●上記メニューに加え、副菜2種とサラダ（もしくはデザート）がつきます。」があるか
  ⑥ 贅沢あり版：混ぜご飯・混ぜ麺・ふりかけの日にマークと注記があるか
  ⑦ 掲載期間（ファイル名）と掲載日の整合、掲載漏れ
  ⑧ 共通の定型文言（「お得情報も満載」など）

起動:  streamlit run app.py
"""
from __future__ import annotations

import datetime as dt
import difflib
import io
import re
import statistics
import unicodedata
from dataclasses import dataclass, field
from typing import Optional

import pandas as pd
import pymupdf  # PyMuPDF
import streamlit as st
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

# ============================================================================
# 設定（必要に応じてここを書き換えてください）
# ============================================================================
# Googleドライブ：月別マスタが入っているフォルダと FaxDM訴求文 のID
# （Streamlit の Secrets に drive_folder_id / faxdm_sheet_id があればそちらを優先）
DRIVE_FOLDER_ID = "1NVYeVYTyNCW6fLL76pum7MU9cxjvAs-b"
FAXDM_SHEET_ID = "1jqFSHwmtZRYmTlx76Bm2SlTPwAoI8MNctiFNXudW13o"

# 月別マスタのスプレッドシート（名前 → ID）。新しい月ができたら1行追加してください。
# ID は URL の https://docs.google.com/spreadsheets/d/【ここ】/edit の部分です。
# ※ どのシートも共有設定を「リンクを知っている全員」が「閲覧者」にしておく必要があります。
MASTER_SHEETS = {
    "2601_やどかり": "1f6YNPxMnES1N1xAjt5ZZR5JmpUSIcGkR5lT6MZcAjNc",
    "2602_やどかり": "1P_6EQ_sEUWBxt5T7uyXx_tIzqjSYLOoYoGtHfzadqIY",
    "2603_やどかり": "1Ek0E9p11eMmHxhq0s_VsrcW3MjLV3aWbWvglHj8_Elo",
    "2604_やどかり": "1eTdNQUTIM-mQOqAh5hjRdcLIorhPH8r5xGfxuOqbEqs",
    "2605_やどかり": "1FQjoeok9M7aR82ybyaCEZLO4x1x16H4pov7YP9e_NnY",
    "2606_やどかり": "1UvB4Ix7Ewj32RUo37nohhmozqPzzmXzAXoAO6bvQ1Bw",
    "2607_やどかり": "1ZPRkSi2wo0LSO7v7rmo32e2Yao4bEj9ofcHFeY4W8cE",
    "2608_やどかり": "1KSxFK-1PN_7JSD-FL8SKOpJiZ2d_UpnKB99MGArjWbo",
    "2609_やどかり": "1GQnzGk5H9mETyDJwrZoxs6sMPZa1F54UTdy5rJcK4lM",
    "2610_やどかり": "1aOGW5eG5N43JFl9xcvqRryrloPv_OnCn3vXn67Sx8BY",
    "2611_やどかり": "18eV1VJ6rQtB8UQ_oFzBNVCd2DUi6Pg5ajRvmC0aGpDw",
    "2612_やどかり": "14NRgWd1mQ8l_zKQ_XHTQyUvhNQf3h4v3CIRqLN9YWGI",
}

# 個別店舗の原稿用：店舗マスタ（「住所TELFAX・その他」シート）
STORE_SHEET_ID = "1hP_nKsdwXvu78tbprwwgwMejyk31vsZmtvZNHTOP_CQ"
STORE_TAB = "住所TELFAX・その他"
STORE_NAME = "店舗マスタ"
# 全店共通のQRコード（店舗ごとの照合から外す）。URLにこの文字が含まれていれば共通扱い
COMMON_QR = ["instagram.com/machino_obento"]
# 価格欄の弁当名 → 店舗マスタの見出し
PRICE_COLUMNS = {"デラックス": "DX価格", "ヘルシー": "HC価格", "贅沢": "贅沢価格", "唐揚げ": "唐揚げ価格", "南蛮": "南蛮価格"}

# 月別マスタのファイル名（{yy}=年下2桁, {mm}=月2桁）。例: 2610_やどかり
MONTHLY_NAME = "{yy}{mm}_やどかり"
FAXDM_NAME = "FaxDM訴求文"

# マスタのラベル列（日付の左隣の列）の塗り色 → アイコン種別（近い色＝色差24以内も同じ扱い）
ICON_COLORS = {
    "FFFF00": "プレミアム",      # 黄色
    "EAD1DC": "贅沢プレミアム",  # うすいピンク
    "B4C6E7": "スペシャル",      # 薄い青
    "FBBC04": "フェア",          # オレンジ
}
# ラベルにこの語が含まれる日を「ご飯変更不可の日」とする
RICE_WORDS = ["混ぜご飯", "混ぜ麺", "ふりかけ"]
# ラベルがこの語の日は、色が付いていても原稿にアイコンを付けない（アイコンの照合をしない）。大文字・小文字は区別しない
ICON_IGNORE_LABELS = ["week"]
# ラベルに「贅沢プレ」が含まれる日は、色に関係なく贅沢プレミアム。
# うすい赤（#F4CCCC）は、ラベルに「贅沢プレ」がなければアイコンなし（「week」など）
ZEITAKU_PRE_RED = "F4CCCC"
ZEITAKU_PRE_WORD = "贅沢プレ"
# 贅沢あり版に必要な文言
ZEITAKU_REQUIRED = ["●上記メニューに加え、副菜2種とサラダ（もしくはデザート）がつきます。"]
# 全版共通で必要な文言
COMMON_REQUIRED = ["お得情報も満載", "あなたの街のお弁当屋さん"]

WEEKDAY_CHARS = {"㊊": 0, "㊋": 1, "㊌": 2, "㊍": 3, "㊎": 4, "㊏": 5, "㊐": 6}
WEEKDAY_JA = "月火水木金土日"
TYPE_WORDS = ["贅沢プレミアム", "プレミアム", "スペシャル", "フェア"]
TYPE_ALIASES = {"SP": "スペシャル", "ＳＰ": "スペシャル", "贅沢プレ": "贅沢プレミアム",
                "スペシャル": "スペシャル", "プレミアム": "プレミアム", "フェア": "フェア",
                "贅沢プレミアム": "贅沢プレミアム"}
# アイコンの文字がアウトライン化されている場合の判定用（文字ごとのパス数の並び）
ICON_GLYPH_SIGNATURES = {
    (17, 7, 12, 12, 16): "プレミアム",
    (11, 19, 13, 14, 16): "スペシャル",
    (8, 12, 12): "フェア",
}
# 注文欄の見出し（左から）。図形になっている場合は文字ごとのパス数の並びで見分ける
ORDER_HEADERS = ["ヘルシー", "デラックス", "贅沢弁当"]
HEADER_GLYPH_SIGNATURES = {
    (11, 16, 13, 1): "ヘルシー",
    (19, 9, 13, 9, 11): "デラックス",
    (78, 24, 33, 24): "贅沢弁当",
}
MENU_FIELDS = ["main", "submain", "fukusai1", "fukusai2", "salad"]
# 副菜をまとめて書く原稿（新店舗用のサンプルDMなど）の表記。これらは副菜・サラダの照合をしない
SIDE_PLACEHOLDERS = {"その他副菜", "その他の副菜", "ほか副菜", "他副菜"}

# 新店舗用のDMの見分け方（ファイル名だけで判定する）
#   新店舗用_FAXDM① → サンプルメニューのDM（月別マスタではなくサンプルメニュー（マスタ）と照合）
#   新店舗用_FAXDM② → 通常のDM（月別マスタと照合）
# ※PDFの中の文書タイトル（Illustratorで付く「◯◯様用サンプル」など）は見ない
SAMPLE_DM_PATTERN = r"新店舗用[_＿\s　]*FAXDM[\s　]*[①1１]"


def is_sample_dm(pdf) -> bool:
    name = (pdf.path or "").replace("\\", "/").rsplit("/", 1)[-1]
    return bool(re.search(SAMPLE_DM_PATTERN, name, re.IGNORECASE))


def _sample_key(s: str) -> str:
    """サンプルメニューの照合用：空白と引用符の違いは無視する"""
    t = unicodedata.normalize("NFKC", s or "").lstrip("●・ ")
    t = re.sub(r"[“”\"″〝〟]", "\"", t)
    return no_ws(t)


def read_sample_menu(data: bytes, name: str = "", year_hint: Optional[int] = None) -> dict:
    """店舗ごとのサンプルメニューPDF（YDOPパンフなど）のカレンダーから、日付ごとのメイン・サブメインを読む。
    戻り値：{"menu": {date: (メイン, サブメイン)}, "dates": [date…], "page": ページ番号}
    カレンダーは「12.9〜12.25」のような見出しのあるページ。各日の欄は
    メイン／サブメイン／副菜／副菜／サラダ の順に並び、その下に「贅沢」欄と栄養成分表がある前提。"""
    doc = pymupdf.open(stream=data, filetype="pdf")
    best = {"menu": {}, "dates": [], "page": None}
    for pno in range(len(doc)):
        L = _page_lines(doc[pno])
        text = unicodedata.normalize("NFKC", " ".join(l["t"] for l in L))
        # カレンダーの見出し「12.9〜12.25」（「12.9」と「〜12.25」が別の文字列のこともある）の最初の月
        heads = sorted([l for l in L if l["size"] >= 18
                        and re.search(r"(?<![\d.])(\d{1,2})\.(\d{1,2})(?!\d)", unicodedata.normalize("NFKC", l["t"]))],
                       key=lambda l: (l["y0"], l["x0"]))
        if not heads:
            continue
        mh = re.search(r"(?<![\d.])(\d{1,2})\.(\d{1,2})(?!\d)", unicodedata.normalize("NFKC", heads[0]["t"]))
        start_m = int(mh.group(1))
        if not 1 <= start_m <= 12:
            continue
        my = re.search(r"(20\d{2})", text)
        year = int(my.group(1)) if my else (year_hint or dt.date.today().year)

        def clean(t):
            return re.sub(r"^\s*[左右]?#\s*", "", unicodedata.normalize("NFKC", t)).strip()

        menu_ls = [l for l in L if 7.3 <= l["size"] <= 9.6 and clean(l["t"]) and "#" not in clean(l["t"])]
        stops = [l for l in L if clean(l["t"]) == "贅沢" or (l["size"] <= 6.5 and "エネルギー" in l["t"])]
        nums = [l for l in L if 9.5 <= l["size"] <= 18 and re.fullmatch(r"\d{1,2}", l["t"].strip())]
        # 同じ日付が重ねて入っている場合は1つにまとめる
        cells = []
        for n in sorted(nums, key=lambda l: (l["y0"], l["x0"])):
            if any(c["t"].strip() == n["t"].strip() and abs(c["x0"] - n["x0"]) < 8 and abs(c["y0"] - n["y0"]) < 12
                   for c in cells):
                continue
            cells.append(n)
        found = []
        for c in cells:
            x_lo, x_hi = c["x0"] - 6, c["x0"] + 165
            below_stop = [st_["y0"] for st_ in stops if x_lo <= st_["x0"] <= x_hi and st_["y0"] > c["y1"]]
            stop_y = min(below_stop) if below_stop else c["y1"] + 150
            if stop_y - c["y1"] > 200:
                continue
            ls = sorted([l for l in menu_ls if x_lo <= l["x0"] <= x_hi and c["y1"] - 2 <= l["y0"] < stop_y],
                        key=lambda l: l["y0"])
            ls = ls[-5:]   # 「クリスマスメニュー」のような見出しを除くため、贅沢欄の直前の5行（メイン〜サラダ）を使う
            if len(ls) < 2:
                continue
            found.append((c, clean(ls[0]["t"]), clean(ls[1]["t"])))
        if not found:
            continue
        # 行（週）ごと、左から順に並べて月を決める（日が戻ったら翌月）
        found.sort(key=lambda f: (round(f[0]["y0"] / 25), f[0]["x0"]))
        menu, prev, m, y = {}, None, start_m, year
        for c, main_, sub_ in found:
            d = int(c["t"].strip())
            if prev is not None and d < prev:
                m += 1
                if m > 12:
                    m, y = 1, y + 1
            prev = d
            try:
                menu[dt.date(y, m, d)] = (main_, sub_)
            except ValueError:
                pass
        if len(menu) > len(best["menu"]):
            best = {"menu": menu, "dates": sorted(menu), "page": pno + 1}
    return best


def pick_sample_menu(pdf, menus: list):
    """サンプルメニューPDFが複数あるとき、DMのファイル名と店舗名が合うものを選ぶ。1つだけならそれを使う"""
    if not menus:
        return None
    if len(menus) == 1:
        return menus[0]
    key = unicodedata.normalize("NFKC", pdf.path or "")
    for mn in menus:
        toks = re.split(r"[_\s　\-（）()]+", unicodedata.normalize("NFKC", mn["name"].rsplit(".", 1)[0]))
        if any(len(t) >= 3 and not re.fullmatch(r"[\dA-Za-z]+(パンフ)?", t) and t in key for t in toks):
            return mn
    return None
ZEITAKU_FIELDS = ["zeitaku1", "zeitaku2"]
FIELD_JA = {"main": "メイン", "submain": "サブメイン", "fukusai1": "副菜1", "fukusai2": "副菜2",
            "salad": "サラダ(デザート)", "zeitaku1": "贅沢弁当1", "zeitaku2": "贅沢弁当2"}

SEV_ORDER = {"高": 0, "中": 1, "低": 2, "情報": 3}


# ----------------------------------------------------------------------------
# 文字列ユーティリティ
# ----------------------------------------------------------------------------
def fix_extract(s: str) -> str:
    """PDF抽出時に入る「数字の後ろの空白」（例: 1 品, 4 種）を取り除く。"""
    s = re.sub(r"(?<=[0-9]) (?=[^\x00-\x7f])", "", s)
    return s.strip()


def no_ws(s: str) -> str:
    return re.sub(r"[\s　]+", "", s or "")


def loose(s: str) -> str:
    """スペース・波ダッシュの字形差を無視した比較用文字列。"""
    s = no_ws(s)
    return s.replace("～", "〜")


def describe_ws(s: str) -> str:
    return s.replace("　", "［全角空白］").replace(" ", "［半角空白］") if s else s


def diff_note(pdf: str, master: str, max_parts: int = 3) -> str:
    """PDFとマスタの違いを「どこがどう違うか」の文章にする（空白は無視）"""
    import difflib
    a, b = no_ws(fix_extract(pdf or "")), no_ws(master or "")
    if not a:
        return "PDFに記載がありません"
    if not b:
        return "マスタが空欄です"
    parts = []
    for op, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if op == "equal":
            continue
        pa, mb = a[i1:i2], b[j1:j2]
        if op == "insert":
            parts.append(f"マスタにある「{mb}」がPDFにありません")
        elif op == "delete":
            parts.append(f"PDFに「{pa}」が余分に入っています")
        else:  # 前後1文字を足して、どこの話か分かるようにする
            lo, hi = a[max(i1 - 1, 0):i1], a[i2:i2 + 1]
            parts.append(f"PDFは「{lo}{pa}{hi}」、マスタは「{lo}{mb}{hi}」")
    if len(parts) > max_parts:
        return "表記が大きく違います（" + "／".join(parts[:max_parts]) + " ほか）"
    return "／".join(parts)


def compare_text(pdf: str, master: str, wrapped: bool = False):
    """戻り値: (判定, 説明)  判定は 'OK' / '低' / '高'"""
    p = fix_extract(pdf or "")
    m = (master or "").strip()
    if p == m:
        return "OK", ""
    if no_ws(p) == no_ws(m):
        if wrapped:
            return "OK", ""
        return "低", "文字はマスタと同じですが、スペースの種類（全角／半角）や有無が違います（原稿を目視確認）"
    if loose(p) == loose(m):
        return "低", "文字はマスタと同じですが、「～」と「〜」など記号の字形が違います（原稿を目視確認）"
    if unicodedata.normalize("NFKC", no_ws(p)) == unicodedata.normalize("NFKC", no_ws(m)):
        return "高", "全角・半角の違いがあります（" + diff_note(p, m) + "）"
    return "高", diff_note(p, m)



def split_sides(lines: list, master_vals: list):
    """副菜・サラダ行を「/」で3つに分ける。
    行末に「/」がなく改行で区切られている場合も試し、マスタに合う分け方を採用する。
    戻り値: (items[(text, wrapped)], 改行を区切りとして扱ったか)"""
    import itertools
    breaks = []  # 「/」に隣接しない改行の位置
    for i in range(len(lines) - 1):
        a, b = lines[i].rstrip(), lines[i + 1].lstrip()
        if not a.endswith("/") and not b.startswith("/"):
            breaks.append(i)

    def build(seps):
        buf = lines[0]
        for i in range(len(lines) - 1):
            buf += ("/" if i in seps else "\n") + lines[i + 1]
        parts = [p for p in buf.split("/")]
        return [(p.replace("\n", "").strip(), "\n" in p.strip()) for p in parts if p.strip()]

    base = build(set())
    if len(base) == len(master_vals) or not breaks:
        return base, False
    best = None
    for k in range(1, len(breaks) + 1):
        for comb in itertools.combinations(breaks, k):
            items = build(set(comb))
            if len(items) == len(master_vals):
                score = sum(no_ws(a[0]) == no_ws(b) for a, b in zip(items, master_vals))
                if best is None or score > best[0]:
                    best = (score, items)
    if best and best[0] > 0:
        return best[1], True
    return base, False

# ----------------------------------------------------------------------------
# 設定オブジェクト
# ----------------------------------------------------------------------------
@dataclass
class Config:
    icon_colors: dict = field(default_factory=lambda: dict(ICON_COLORS))
    rice_words: list = field(default_factory=lambda: list(RICE_WORDS))
    zeitaku_required: list = field(default_factory=lambda: list(ZEITAKU_REQUIRED))
    common_required: list = field(default_factory=lambda: list(COMMON_REQUIRED))
    monthly_name: str = MONTHLY_NAME
    faxdm_name: str = FAXDM_NAME


# ----------------------------------------------------------------------------
# マスタ
# ----------------------------------------------------------------------------
@dataclass
class MasterDay:
    date: dt.date
    fields: dict
    label: str
    label_color: Optional[str]
    icon_type: Optional[str]     # プレミアム/スペシャル/フェア/贅沢プレミアム/None
    event_name: str               # アイコンの名前（ハロウィン など）
    rice_word: Optional[str]      # 混ぜご飯/ふりかけ/混ぜ麺
    memo: str                     # ラベル列より左のメモ
    source: str

    @property
    def is_full(self) -> bool:
        return bool((self.fields.get("submain") or "").strip())


@dataclass
class FaxRow:
    month: int
    day: int
    type: str
    event: str
    menu: str
    fixed: str
    adopt: str


def _rgb_of(cell) -> Optional[str]:
    f = cell.fill
    if f is None or f.fill_type is None:
        return None
    c = f.fgColor
    if c is not None and c.type == "rgb" and isinstance(c.rgb, str):
        return c.rgb[-6:].upper()
    return None


def _color_to_type(rgb: Optional[str], table: dict) -> Optional[str]:
    if not rgb:
        return None
    if rgb in table:
        return table[rgb]
    r, g, b = int(rgb[0:2], 16), int(rgb[2:4], 16), int(rgb[4:6], 16)
    best, bd = None, 1e9
    for k, v in table.items():
        try:
            r2, g2, b2 = int(k[0:2], 16), int(k[2:4], 16), int(k[4:6], 16)
        except ValueError:
            continue
        d = ((r - r2) ** 2 + (g - g2) ** 2 + (b - b2) ** 2) ** 0.5
        if d < bd:
            best, bd = v, d
    return best if bd <= 24 else None


def parse_monthly_master(src, source_name: str, year: int, month: int, cfg: Config) -> dict:
    wb = load_workbook(src)
    ws = wb.worksheets[0]  # 一番左のシートだけを見る
    header_row, cols = None, {}
    for r in range(1, min(ws.max_row, 15) + 1):
        vals = {str(ws.cell(r, c).value).strip().lower(): c for c in range(1, min(ws.max_column, 40) + 1)
                if ws.cell(r, c).value is not None}
        if "day" in vals:
            header_row, cols = r, vals
            break
    if header_row is None:
        raise ValueError(f"{source_name}: 一番左のシートに 'day' 見出しが見つかりません")
    day_col = cols["day"]
    label_col = day_col - 1 if day_col > 1 else None
    out = {}
    for r in range(header_row + 1, ws.max_row + 1):
        v = ws.cell(r, day_col).value
        if v is None:
            continue
        if isinstance(v, (dt.datetime, dt.date)):
            d = v.date() if isinstance(v, dt.datetime) else v
            # 年をつけずに「1/4」と入力すると、入力した年（例：2026年）の日付になることがある。
            # マスタの月（例：2701_やどかり → 2027年1月）と前後の月なら、年をマスタに合わせる
            exp_y = {month: year,
                     (month - 2) % 12 + 1: year if month > 1 else year - 1,   # 前の月（1月号の12月の日付など）
                     month % 12 + 1: year if month < 12 else year + 1}.get(d.month)   # 次の月
            if exp_y is not None and d.year != exp_y and abs(d.year - exp_y) == 1:
                try:
                    d = d.replace(year=exp_y)
                except ValueError:
                    pass
        elif isinstance(v, (int, float)) and 1 <= int(v) <= 31:
            try:
                d = dt.date(year, month, int(v))
            except ValueError:
                continue
        else:
            continue
        flds = {}
        for f in MENU_FIELDS + ZEITAKU_FIELDS:
            c = cols.get(f)
            val = ws.cell(r, c).value if c else None
            flds[f] = "" if val is None else str(val)
        label, color, itype, event, rice = "", None, None, "", None
        if label_col:
            lc = ws.cell(r, label_col)
            label = "" if lc.value is None else str(lc.value).strip()
            color = _rgb_of(lc)
            near_red = bool(color) and all(abs(int(color[i:i + 2], 16) - int(ZEITAKU_PRE_RED[i:i + 2], 16)) <= 6
                                           for i in (0, 2, 4))   # #F4CCCC とほぼ同じ色
            if near_red:
                # うすい赤（#F4CCCC）：ラベルに「贅沢プレ」があれば贅沢プレミアム、なければアイコンなし
                itype = "贅沢プレミアム" if ZEITAKU_PRE_WORD in label else None
            else:
                itype = _color_to_type(color, cfg.icon_colors)
            for w in cfg.rice_words:
                if w in label:
                    rice = w
                    break
            if rice and itype:
                itype = None
            if label.strip().lower() in ICON_IGNORE_LABELS:   # 「week」の日は原稿にアイコンを付けない
                itype = None
            if ZEITAKU_PRE_WORD in label:
                # ラベルに「贅沢プレ」とあれば、色に関係なく贅沢プレミアム（色は手で塗るので少し違うことがある）
                itype = "贅沢プレミアム"
            if itype in ("プレミアム", "フェア"):
                event = label
            elif itype and label not in TYPE_ALIASES:
                event = label
        memo = " / ".join(str(ws.cell(r, c).value).strip() for c in range(1, (label_col or day_col))
                          if ws.cell(r, c).value is not None and not isinstance(ws.cell(r, c).value, (int, float)))
        out[d] = MasterDay(d, flds, label, color, itype, event, rice, memo, source_name)
    return out


def parse_faxdm(src) -> list:
    wb = load_workbook(src, data_only=True)
    rows = []
    for ws in wb.worksheets:
        hdr, cols = None, {}
        for r in range(1, min(ws.max_row, 10) + 1):
            vals = {str(ws.cell(r, c).value).strip(): c for c in range(1, min(ws.max_column, 30) + 1)
                    if ws.cell(r, c).value is not None}
            if "月" in vals and "日程" in vals:
                hdr, cols = r, vals
                break
        if hdr is None:
            continue

        def g(r, name):
            c = cols.get(name)
            v = ws.cell(r, c).value if c else None
            return "" if v is None else str(v).strip()

        for r in range(hdr + 1, ws.max_row + 1):
            mm = re.search(r"(\d+)", g(r, "月"))
            dd = re.search(r"(\d+)", g(r, "日程"))
            if not (mm and dd):
                continue
            t = g(r, "種別")
            rows.append(FaxRow(int(mm.group(1)), int(dd.group(1)), TYPE_ALIASES.get(t, t), g(r, "イベント名"),
                               g(r, "メニュー名"), g(r, "確定"), g(r, "選定可否")))
        break
    return rows


@dataclass
class StoreRow:
    row: int
    store_id: str
    name: str
    official: str
    tel: str
    fax: str
    address: str
    address_note: str
    prices: dict
    qr: str
    zeitaku: bool


def _cell_str(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def parse_store_master(src) -> list:
    wb = load_workbook(src, read_only=True, data_only=True)
    if STORE_TAB not in wb.sheetnames:
        raise ValueError(f"「{STORE_TAB}」シートが見つかりません")
    ws = wb[STORE_TAB]
    rows = list(ws.iter_rows(values_only=True))
    hdr_i = next((i for i, r in enumerate(rows[:10]) if any(_cell_str(v) == "正式店舗名" for v in r)), None)
    if hdr_i is None:
        raise ValueError(f"「{STORE_TAB}」に「正式店舗名」の見出しが見つかりません")
    hdr = {_cell_str(v): j for j, v in enumerate(rows[hdr_i]) if _cell_str(v)}
    zcol = next((j for r in rows[:hdr_i] for j, v in enumerate(r) if _cell_str(v) == "贅沢"), None)

    def g(r, key):
        j = hdr.get(key)
        return _cell_str(r[j]) if j is not None and j < len(r) else ""

    out = []
    for i, r in enumerate(rows[hdr_i + 1:], hdr_i + 2):
        official, name = g(r, "正式店舗名"), g(r, "店舗名")
        if not (official or name):
            continue
        addr = g(r, "記載住所")
        note = ""
        if "※" in addr:
            addr, note = addr.split("※", 1)
            note = "※" + note.strip()
        addr = (addr.strip() + " " + g(r, "住所２")).strip()
        prices = {}
        for lab, key in PRICE_COLUMNS.items():
            v = g(r, key)
            if re.fullmatch(r"\d+", v.replace(",", "")):
                prices[lab] = int(v.replace(",", ""))
        z = zcol is not None and zcol < len(r) and _cell_str(r[zcol]) == "贅沢"
        out.append(StoreRow(i, g(r, "店舗ID"), name, official, g(r, "記載用電話番号"), g(r, "記載用FAX番号"),
                            addr, note, prices, g(r, "QRコード用URL"), z))
    return out


class MasterSource:
    """マスタの取得元。provider は name -> (bytes, ファイル名) を返す関数。"""

    def __init__(self, provider, cfg: Config):
        self.provider = provider
        self.cfg = cfg
        self.notes = []

    def monthly(self, year: int, month: int) -> dict:
        name = self.cfg.monthly_name.format(yy=f"{year % 100:02d}", mm=f"{month:02d}")
        try:
            got = self.provider(name)
        except Exception as e:
            self.notes.append(f"月別マスタ「{name}」を読み込めませんでした：{e}")
            return {}
        if not got:
            self.notes.append(f"月別マスタ「{name}」が見つかりません。app.py の MASTER_SHEETS にも、マスタのフォルダの中にも"
                              f"この名前のシートがありませんでした。シート名が「{name}」になっているか、フォルダの共有設定が"
                              f"「リンクを知っている全員」になっているかを確認してください。急ぐときは、左の「未登録の月のURL」に"
                              f"シートのURLを貼ると使えます")
            return {}
        data, fname = got
        return parse_monthly_master(io.BytesIO(data), fname, year, month, self.cfg)

    def faxdm(self) -> list:
        try:
            got = self.provider(self.cfg.faxdm_name)
        except Exception as e:
            self.notes.append(f"「{self.cfg.faxdm_name}」を読み込めませんでした：{e}（イチオシの訴求文チェックは省略）")
            return []
        if not got:
            self.notes.append(f"「{self.cfg.faxdm_name}」が見つかりません（イチオシの訴求文チェックは省略）")
            return []
        return parse_faxdm(io.BytesIO(got[0]))

    def stores(self) -> list:
        try:
            got = self.provider(STORE_NAME)
        except Exception as e:
            self.notes.append(f"店舗マスタを読み込めませんでした：{e}（店舗情報のチェックは省略）")
            return []
        if not got:
            self.notes.append("店舗マスタ（「住所TELFAX・その他」シート）が見つかりません（店舗情報のチェックは省略）")
            return []
        return parse_store_master(io.BytesIO(got[0]))


def upload_provider(files: dict):
    """アップロードされた .xlsx（ファイル名 -> bytes）から探す"""
    norm = {unicodedata.normalize("NFC", k): v for k, v in files.items()}

    def get(name: str):
        if name == STORE_NAME:  # シート名で探す
            for fname in sorted(norm):
                if not fname.lower().endswith(".xlsx"):
                    continue
                try:
                    if STORE_TAB in load_workbook(io.BytesIO(norm[fname]), read_only=True).sheetnames:
                        return norm[fname], fname
                except Exception:
                    continue
            return None
        for fname in sorted(norm):
            if fname.startswith(name) and fname.lower().endswith(".xlsx"):
                return norm[fname], fname
        return None
    return get


XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def sheet_id_from(text: str) -> Optional[str]:
    """スプレッドシートのURL（またはID）からIDを取り出す"""
    text = (text or "").strip()
    m = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]{20,})", text)
    if m:
        return m.group(1)
    return text if re.fullmatch(r"[A-Za-z0-9_-]{20,}", text) else None


def _guess_sheet_name(data: bytes) -> str:
    """ファイル名が取れなかったときに、中身から「2610_やどかり」「FaxDM訴求文」を推定する"""
    wb = load_workbook(io.BytesIO(data), read_only=True)
    for ws in wb.worksheets[:3]:
        m = re.search(r"(\d{2})年\s*(\d{1,2})月号", ws.title)
        if m:
            return MONTHLY_NAME.format(yy=m.group(1), mm=f"{int(m.group(2)):02d}")
    for row in wb.worksheets[0].iter_rows(min_row=1, max_row=5, values_only=True):
        vals = {str(v).strip() for v in row if v is not None}
        if "月" in vals and "日程" in vals:
            return FAXDM_NAME
    return ""


@st.cache_data(ttl=300, show_spinner=False)
def fetch_sheet(sheet_id: str):
    """共有リンクが有効なスプレッドシートを .xlsx として取得する → (bytes, 名前)"""
    import urllib.parse
    import requests
    url = f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=xlsx"
    r = requests.get(url, timeout=60)
    if r.status_code != 200 or not r.content.startswith(b"PK"):
        raise RuntimeError("取得できませんでした。共有設定が「リンクを知っている全員（閲覧者）」になっているか確認してください")
    cd = r.headers.get("Content-Disposition", "")
    name = ""
    m = re.search(r"filename\*=UTF-8''([^;]+)", cd)
    if m:
        name = urllib.parse.unquote(m.group(1))
    else:
        m = re.search(r'filename="([^"]+)"', cd)
        if m:
            name = m.group(1)
    name = unicodedata.normalize("NFC", re.sub(r"\.xlsx$", "", name.strip()))
    if not re.match(r"^\d{4}_|^" + re.escape(FAXDM_NAME), name):
        name = _guess_sheet_name(r.content) or name
    return r.content, name


@st.cache_data(ttl=600, show_spinner=False)
def folder_sheet_ids(folder_id: str) -> dict:
    """共有リンクが有効なGoogleドライブのフォルダから、スプレッドシートの「名前 → ID」を読む。
    サービスアカウントなしで使える（フォルダの共有設定が「リンクを知っている全員」の場合）。読めなければ空"""
    import html as _html
    import json
    import requests
    out = {}
    if not folder_id:
        return out
    # ① 埋め込み用の一覧ページ（シンプルなHTML）
    try:
        r = requests.get(f"https://drive.google.com/embeddedfolderview?id={folder_id}", timeout=30)
        if r.status_code == 200:
            for m in re.finditer(r'id="entry-([A-Za-z0-9_-]{20,})".*?class="flip-entry-title">(.*?)</div>', r.text, re.S):
                name = unicodedata.normalize("NFC", _html.unescape(re.sub(r"<[^>]+>", "", m.group(2))).strip())
                if name:
                    out.setdefault(name, m.group(1))
    except Exception:
        pass
    # ② 読めなければ、通常のフォルダページに埋め込まれたデータから探す
    if not out:
        try:
            r = requests.get(f"https://drive.google.com/drive/folders/{folder_id}", timeout=30)
            t = r.text.replace("\\x22", '"').replace("\\/", "/")
            pat = r'"([A-Za-z0-9_-]{25,})",\["' + re.escape(folder_id) + r'"\],"((?:[^"\\]|\\.)+)","application/vnd\.google-apps\.spreadsheet"'
            for m in re.finditer(pat, t):
                try:
                    name = json.loads('"' + m.group(2) + '"')
                except Exception:
                    name = m.group(2)
                out.setdefault(unicodedata.normalize("NFC", name.strip()), m.group(1))
        except Exception:
            pass
    return out


def sheet_provider(master_sheets: dict, extra_urls: list, faxdm_id: str, faxdm_name: str, store_id: str = "",
                   folder_id: str = ""):
    """スプレッドシートのURLから読む。月別マスタは名前で探す。
    探す順番：追加URL → MASTER_SHEETS（app.pyの一覧）→ マスタのフォルダ（DRIVE_FOLDER_ID）の中"""
    extra_ids = [i for i in (sheet_id_from(u) for u in extra_urls) if i]

    def get(name: str):
        if name == STORE_NAME:
            sid = sheet_id_from(store_id)
            return (fetch_sheet(sid)[0], STORE_NAME) if sid else None
        if name == faxdm_name:
            fid = sheet_id_from(faxdm_id)
            if not fid:
                return None
            data, _ = fetch_sheet(fid)
            return data, faxdm_name
        for sid in extra_ids:  # 追加URLを優先（登録済みの月を差し替えたいとき用）
            data, n = fetch_sheet(sid)
            if n.startswith(name):
                return data, n
        sid = sheet_id_from(master_sheets.get(name, ""))
        if sid:
            data, _ = fetch_sheet(sid)
            return data, name
        # MASTER_SHEETS に登録がない月（例：2701_やどかり）は、マスタのフォルダの中から同じ名前のシートを探す
        hit = folder_sheet_ids(folder_id).get(unicodedata.normalize("NFC", name)) if folder_id else None
        if hit:
            data, _ = fetch_sheet(hit)
            return data, name
        return None
    return get


def _drive_service(sa_info: dict):
    from google.oauth2 import service_account
    from googleapiclient.discovery import build
    creds = service_account.Credentials.from_service_account_info(
        sa_info, scopes=["https://www.googleapis.com/auth/drive.readonly"])
    return build("drive", "v3", credentials=creds, cache_discovery=False)


@st.cache_data(ttl=600, show_spinner=False)
def _drive_list(sa_json: str, folder_id: str) -> dict:
    """フォルダ（と直下のサブフォルダ）にあるスプレッドシート: 名前 -> (id, 更新日時)"""
    import json
    svc = _drive_service(json.loads(sa_json))
    out, folders = {}, [folder_id]
    opts = dict(supportsAllDrives=True, includeItemsFromAllDrives=True, pageSize=1000)
    sub = svc.files().list(q=f"'{folder_id}' in parents and mimeType='application/vnd.google-apps.folder' "
                             "and trashed=false", fields="files(id,name)", **opts).execute().get("files", [])
    folders += [f["id"] for f in sub]
    for fid in folders:
        res = svc.files().list(q=f"'{fid}' in parents and mimeType='application/vnd.google-apps.spreadsheet' "
                                 "and trashed=false", fields="files(id,name,modifiedTime)", **opts).execute()
        for f in res.get("files", []):
            out.setdefault(unicodedata.normalize("NFC", f["name"]), (f["id"], f["modifiedTime"]))
    return out


@st.cache_data(ttl=3600, show_spinner=False)
def _drive_export(sa_json: str, file_id: str, modified: str) -> bytes:
    import json
    svc = _drive_service(json.loads(sa_json))
    return svc.files().export(fileId=file_id, mimeType=XLSX_MIME).execute()


def drive_provider(sa_info: dict, folder_id: str, faxdm_id: str, faxdm_name: str, store_id: str = ""):
    import json
    sa_json = json.dumps(dict(sa_info), sort_keys=True)

    def get(name: str):
        if name == STORE_NAME:
            sid = sheet_id_from(store_id)
            return (_drive_export(sa_json, sid, dt.datetime.now().strftime("%Y%m%d%H%M")[:11]), STORE_NAME) if sid else None
        if name == faxdm_name and faxdm_id:
            return _drive_export(sa_json, faxdm_id, dt.datetime.now().strftime("%Y%m%d%H%M")[:11]), name
        files = _drive_list(sa_json, folder_id)
        hit = files.get(name)
        if not hit:
            return None
        return _drive_export(sa_json, hit[0], hit[1]), name
    return get


# ----------------------------------------------------------------------------
# PDF 読み取り
# ----------------------------------------------------------------------------
@dataclass
class Span:
    text: str
    x0: float
    y0: float
    x1: float
    y1: float
    size: float
    font: str
    color: int

    @property
    def yc(self):
        return (self.y0 + self.y1) / 2

    @property
    def xc(self):
        return (self.x0 + self.x1) / 2

    @property
    def white(self):
        return self.color == 0xFFFFFF

    @property
    def regular(self):
        return "Regu" in self.font or "Light" in self.font or "-L" in self.font

    @property
    def din(self):
        return "DIN" in self.font


@dataclass
class PdfDay:
    day: int
    month: Optional[int] = None
    year: Optional[int] = None
    weekday_char: str = ""
    col: int = 0
    yc: float = 0.0
    top: float = 0.0
    items: list = field(default_factory=list)       # [(text, wrapped, rice_flag)]
    sides: list = field(default_factory=list)
    sides_raw: str = ""
    side_lines: list = field(default_factory=list)
    zeitaku: list = field(default_factory=list)     # [(text, wrapped)]
    zeitaku_has_slash: bool = False
    zeitaku_lines: list = field(default_factory=list)
    icon_type: Optional[str] = None
    icon_how: str = ""
    icon_name: str = ""
    rice_marks: list = field(default_factory=list)
    frame_icons: list = field(default_factory=list)

    @property
    def date(self) -> Optional[dt.date]:
        try:
            return dt.date(self.year, self.month, self.day)
        except (TypeError, ValueError):
            return None


@dataclass
class Ichioshi:
    day: int
    month: Optional[int]
    weekday_char: str
    type: str
    event: str
    menu: str
    menu_wrapped: bool
    comment: str
    year: Optional[int] = None

    @property
    def date(self):
        try:
            return dt.date(self.year, self.month, self.day)
        except (TypeError, ValueError):
            return None


@dataclass
class PdfDoc:
    path: str
    title: str
    zeitaku: bool
    period: Optional[tuple]
    days: list
    ichioshi: list
    fulltext: str
    footnote_text: str
    warnings: list
    grid_top: float = 0.0
    phrases: list = field(default_factory=list)     # [(text, y0)] 「〜メニューに加え」の文
    store: dict = field(default_factory=dict)       # 個別原稿の店舗欄 {name, address, tel, fax}
    prices: dict = field(default_factory=dict)      # {"ヘルシー": 500, ...}
    qr_urls: list = field(default_factory=list)
    qr_note: str = ""
    order_headers: list = field(default_factory=list)  # 注文欄ごとの見出し（左から）
    price_labels: list = field(default_factory=list)   # 価格欄の弁当名（上から・左から）
    menu_only: bool = False                         # メニュー名だけ照合するレイアウト（2週間分ヨコ・オリジナル など）
    header_note: tuple = ()                         # 注文欄の見出しの年月が掲載期間と合わないとき（PDFの表記, 正しい表記）
    page_png: bytes = b""                           # 電話・FAX番号が文字で読めないときの確認用（原稿を画像にしたもの）
    header_missing: list = field(default_factory=list)  # 見出しに書かれていない月 [(列, 見出しの文字, 正しい見出し, [日付])]
    period_extra: list = field(default_factory=list)    # ファイル名の追加の日（「261222-25.270104」の1/4など）
    period_main_end: Optional[dt.date] = None           # 追加の日を除いた掲載期間の終わり

    @property
    def individual(self) -> bool:
        return bool(self.store.get("name")) and bool(self.store.get("tel") or self.store.get("address"))


# ----------------------------------------------------------------------------
# 目に見えない文字を除く
#   ほかの図形の下に隠れている文字・透明の文字・白い背景の上の白い文字のうち、
#   すぐ近くに見えている同じ文字があるもの（例：フェアの日付の色付き枠の下にある黒い「2」）
# ----------------------------------------------------------------------------
def _hidden_boxes(page) -> list:
    """目に見えない文字の [(文字列, (x0, y0, x1, y1))]。PyMuPDF の描画順（seqno）を使う。
    使えない環境では空（従来どおり全部の文字を読む）"""
    hidden = []
    try:
        trace = page.get_texttrace()
        draws = page.get_drawings()
    except Exception:
        return hidden
    page_area = page.rect.width * page.rect.height
    fills, covers = [], []   # fills：塗りのある図形（背景の判定用）、covers：文字を隠しうる図形
    for d in draws:
        fill, r = d.get("fill"), d.get("rect")
        if fill is None or r is None or d.get("seqno") is None:
            continue
        if (d.get("fill_opacity") or 1) < 0.9 or r.width < 2 or r.height < 2:
            continue
        fills.append((d["seqno"], r, fill))
        if r.width * r.height <= page_area * 0.05:   # 大きい枠や背景（穴あきの図形もある）は「隠す」判定に使わない
            covers.append((d["seqno"], r, fill))
    try:
        images = [pymupdf.Rect(i["bbox"]) for i in page.get_image_info()]
    except Exception:
        images = []

    def inside(r, x, y):
        return r.x0 - 0.5 <= x <= r.x1 + 0.5 and r.y0 - 0.5 <= y <= r.y1 + 0.5

    for t in trace:
        seq = t.get("seqno")
        bbox = t.get("bbox")
        if seq is None or not bbox:
            continue
        text = "".join(chr(c[0]) for c in t.get("chars", []) if c and c[0] > 0)
        if not text.strip():
            continue
        cx, cy = (bbox[0] + bbox[2]) / 2, (bbox[1] + bbox[3]) / 2
        invisible = t.get("type") == 3 or (t.get("opacity") is not None and t.get("opacity") == 0)
        covered = any(fs > seq and inside(r, cx, cy) for fs, r, _ in covers)
        col = tuple(t.get("color") or (0, 0, 0))
        if len(col) == 4:    # CMYK（印刷用の原稿）：白は 0,0,0,0
            white = all(v < 0.03 for v in col)
        else:                # RGB・グレー：白は 1
            white = len(col) > 0 and all(v > 0.97 for v in col)
        on_color = any(fs < seq and inside(r, cx, cy) and min(f) < 0.9 for fs, r, f in fills) \
            or any(inside(im, cx, cy) for im in images)
        if invisible or covered or (white and not on_color):
            hidden.append((text, tuple(bbox), seq))
    # 「乗算」などの効果で、図形が上にあっても文字が透けて見えることがある（イチオシ欄の日付など）。
    # 確実に判断できる「すぐ近くに見えている同じ文字がある」重複だけを見えない文字として扱う
    hidden_seq = {h[2] for h in hidden}
    visible = []
    for t in trace:
        if t.get("seqno") in hidden_seq or not t.get("bbox"):
            continue
        vt = "".join(chr(c[0]) for c in t.get("chars", []) if c and c[0] > 0).strip()
        if vt:
            b_ = t["bbox"]
            visible.append((vt, (b_[0] + b_[2]) / 2, (b_[1] + b_[3]) / 2))
    out = []
    for text, bb, _ in hidden:
        cx, cy = (bb[0] + bb[2]) / 2, (bb[1] + bb[3]) / 2
        tol = max(4.0, (bb[3] - bb[1]) * 0.3)
        if any(vt == text.strip() and abs(vx - cx) < tol and abs(vy - cy) < tol for vt, vx, vy in visible):
            out.append((text, bb))
    return out


def _is_hidden(text: str, bbox, hidden: list) -> bool:
    t = text.strip()
    if not t or not hidden:
        return False
    # 見えている文字が、隠れた文字のすぐ横（1〜2ポイント）にあることがあるので、位置はほぼ一致するものだけ
    cx, cy = (bbox[0] + bbox[2]) / 2, (bbox[1] + bbox[3]) / 2
    for ht, hb in hidden:
        hcx, hcy = (hb[0] + hb[2]) / 2, (hb[1] + hb[3]) / 2
        same_place = abs(cx - hcx) < 0.8 and abs(cy - hcy) < 0.8
        within = hb[0] - 0.5 <= bbox[0] and bbox[2] <= hb[2] + 0.5 and hb[1] - 0.5 <= bbox[1] and bbox[3] <= hb[3] + 0.5
        if (same_place and t == ht.strip()) or (within and t in ht):
            return True
    return False


def _spans(page) -> list:
    out = []
    hidden = _hidden_boxes(page)
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            for s in l["spans"]:
                t = s["text"]
                if not t.strip() or _is_hidden(t, s["bbox"], hidden):   # 目に見えない文字は読まない
                    continue
                x0, y0, x1, y1 = s["bbox"]
                out.append(Span(t, x0, y0, x1, y1, s["size"], s["font"], s["color"]))
    return out


def _period_from(text: str):
    """'261023配信261027-1106' → (配信日, 開始日, 終了日)
    個別原稿の「261204配信（個別）261207-11」のように、配信の後ろに（ ）などが入っていても読む"""
    t = unicodedata.normalize("NFKC", re.sub(r"[\u2460-\u2473\u24EA\u2776-\u277F]", " ", text or ""))
    m = re.search(r"(\d{2})(\d{2})(\d{2})\s*配信\D{0,12}?(\d{2})(\d{2})(\d{2})\s*-\s*(\d{2})(\d{2})?(?!\d)", t)
    if not m:
        return None
    g = m.groups()
    y1, m1, d1, y2, m2, d2 = map(int, g[:6])
    if g[7] is None:  # 「261026-30」のように終わりが日だけ
        d3 = int(g[6])
        m3 = m2 if d3 >= d2 else m2 % 12 + 1
    else:
        m3, d3 = int(g[6]), int(g[7])
    try:
        start = dt.date(2000 + y2, m2, d2)
        end_y = start.year + (1 if m3 < m2 else 0)
        return dt.date(2000 + y1, m1, d1), start, dt.date(end_y, m3, d3)
    except ValueError:
        return None


def _group_lines(spans: list, tol: float = 3.0) -> list:
    lines = []
    for s in sorted(spans, key=lambda s: (s.yc, s.x0)):
        for ln in lines:
            if abs(ln["yc"] - s.yc) <= tol:
                ln["spans"].append(s)
                break
        else:
            lines.append({"yc": s.yc, "spans": [s]})
    for ln in lines:
        ln["spans"].sort(key=lambda s: s.x0)
    lines.sort(key=lambda l: l["yc"])
    return lines


def _join(spans: list) -> str:
    out = ""
    prev = None
    for s in spans:
        if prev is not None and s.x0 - prev.x1 > max(prev.size, s.size) * 0.6 and not out.endswith((" ", "　", "/")):
            out += " "
        out += s.text
        prev = s
    return out


def _icon_from_glyphs(glyphs: list) -> Optional[str]:
    sig = tuple(glyphs)
    if sig in ICON_GLYPH_SIGNATURES:
        return ICON_GLYPH_SIGNATURES[sig]
    if len(sig) == 7 and sig[2:] == (17, 7, 12, 12, 16):
        return "贅沢プレミアム"
    best, bd = None, 1e9
    for k, v in ICON_GLYPH_SIGNATURES.items():
        if len(k) == len(sig):
            d = sum(abs(a - b) for a, b in zip(k, sig))
            if d < bd:
                best, bd = v, d
    if best and bd <= 6:
        return best
    if len(sig) == 7:
        return "贅沢プレミアム"
    return None


def read_pdf(data: bytes, name: str, cfg: Config) -> PdfDoc:
    doc = pymupdf.open(stream=data, filetype="pdf")
    page = doc[0]
    title = (doc.metadata or {}).get("title") or ""
    spans = _spans(page)
    # 同じ文字が同じ位置に重ねてある場合（黒と白の重ね、同じ文字の二重描画など）は1つだけ使う（黒を優先）
    # 縁取り用の白い文字は1.5〜2ポイントほどずらして重ねてあることがある（例：日付「2」、曜日「㊌」）。
    # ずれの許容は文字の大きさに合わせる（20ptの日付なら3ポイントまで）
    keep = []
    for x in sorted(spans, key=lambda s: s.white):
        tol = max(2.0, x.size * 0.15)
        if not any(k.text == x.text and abs(k.x0 - x.x0) < tol and abs(k.y0 - x.y0) < tol for k in keep):
            keep.append(x)
    keep_ids = {id(x) for x in keep}
    spans = [x for x in spans if id(x) in keep_ids]
    warnings = []
    if len(doc) > 1:
        warnings.append(f"{len(doc)}ページありますが、1ページ目だけをチェックしました")
    if not any(re.search(r"[ぁ-んァ-ン一-龥]", s.text) for s in spans):
        raise ValueError("PDFから日本語の文字を読み取れませんでした（文字がアウトライン化されている可能性があります）")

    fulltext = "".join(fix_extract(s.text) for s in sorted(spans, key=lambda s: (round(s.y0), s.x0)))
    period = _period_from(name) or _period_from(title)

    # --- グリッド（注文欄）の位置 ---
    headers = []
    for h in sorted([s for s in spans if re.match(r"^\s*\d{4}\s*年", s.text)], key=lambda s: s.x0):
        # 同じ列の見出しが重ねて入っている場合は1つにまとめる（列の数がずれるとイチオシ欄を見失う）
        if headers and h.x0 - headers[-1].x0 < 40:
            continue
        headers.append(h)
    if not headers:
        simple = _read_pdf_simple(page, name, title, period, warnings, fulltext)
        if simple:
            return simple
        raise ValueError("注文欄の見出し（2026 年◯月）が見つかりません")
    grid_top = min(h.y0 for h in headers)
    col_lefts = [h.x0 for h in headers]
    foot = [s for s in spans if s.y0 > grid_top and ("※衛生面" in s.text or s.text.startswith("●上記メニュー"))]
    grid_bottom = min((s.y0 for s in foot), default=page.rect.height)
    page_w = page.rect.width

    def col_of(x: float) -> int:
        idx = 0
        for i, cl in enumerate(col_lefts):
            if x >= cl - 6:
                idx = i
        return idx

    def col_right(i: int) -> float:
        return col_lefts[i + 1] - 3 if i + 1 < len(col_lefts) else page_w

    zeitaku_edition = any(s.text.strip() == "贅沢弁当" and s.y0 > grid_top - 5 for s in spans) or \
        sum(1 for s in spans if s.text.strip() == "贅沢" and s.size <= 8 and grid_top < s.y0 < grid_bottom) >= 2
    weekday_spans = [s for s in spans if s.text.strip() in WEEKDAY_CHARS]
    din_digits = [s for s in spans if s.din and s.text.strip().isdigit()]

    # --- 注文欄の見出し（ヘルシー／デラックス／贅沢弁当）---
    order_headers = _read_order_headers(page, spans, headers, col_lefts, col_right)

    # --- グリッドの日付 ---
    days = []
    used = set()
    for s in din_digits:
        if not (grid_top < s.y0 < grid_bottom) or s.size < 15:
            continue
        wd = [w for w in weekday_spans if s.y0 + s.size * 0.6 <= w.y0 <= s.y1 + 10
              and w.x0 < s.x1 + 3 and w.x1 > s.x0 - 3]
        if not wd:
            continue
        w = min(wd, key=lambda w: w.y0)
        pd_ = PdfDay(day=int(s.text.strip()), weekday_char=w.text.strip(), col=col_of(s.x0), yc=s.yc, top=s.y0)
        pref = [p for p in din_digits if p is not s and p.size < s.size * 0.75 and s.x0 - 25 < p.x1 <= s.x0 + 1
                and abs(p.yc - s.yc) < s.size]
        if pref:
            pd_.month = int(pref[0].text.strip())
            used.add(id(pref[0]))
        used.update({id(s), id(w)})
        days.append(pd_)
    if not days:
        simple = _read_pdf_simple(page, name, title, period, warnings, fulltext)
        if simple:
            return simple
        raise ValueError("注文欄の日付を読み取れませんでした")

    # 年月の割り当て（見出しの月から順に、日が戻ったら翌月）
    hdr0 = unicodedata.normalize("NFKC", headers[0].text)
    year = int(re.search(r"(\d{4})", hdr0).group(1))
    months = [int(x) for x in re.findall(r"(\d{1,2})\s*月", hdr0)] or \
             [int(x) for x in re.findall(r"(?<=[年/・])\s*(\d{1,2})", hdr0)]
    m_nums = re.findall(r"年\s*([\d\s/・]+)月", hdr0)
    if m_nums:
        months = [int(x) for x in re.findall(r"\d+", m_nums[0])]
    # 見出しの年月がファイル名の掲載期間と合わない場合（例：12月分なのに「2026年11月」）
    # → 見出しの誤りとして指摘し、日付は掲載期間の年月で割り当てる（でないと全日がずれて大量に誤指摘になる）
    header_note = ()
    if period and months:
        ps_, pe_ = period[1], period[2]
        exp_months = [ps_.month] + ([pe_.month] if pe_.month != ps_.month else [])
        # 見出しの読み取りは「11 月/12 月」の後ろ側が取れないことがあるので、1つも重ならないときだけ誤りとする
        if not (set(months) & set(exp_months)) or year not in (ps_.year, pe_.year):
            exp_txt = f"{ps_.year}年" + "/".join(f"{x}月" for x in exp_months)
            header_note = (re.sub(r"\s+", "", hdr0), exp_txt)
            year, months = ps_.year, exp_months
            warnings.append(f"注文欄の見出し（{header_note[0]}）がファイル名の掲載期間と合わないため、"
                                f"日付は掲載期間（{exp_txt}）に合わせて照合しました")
    cur_m = months[0] if months else (period[1].month if period else 1)
    cur_y = year
    prev_day = None
    days.sort(key=lambda d: (d.col, d.yc))
    for d in days:
        if d.month:
            if d.month < cur_m:
                cur_y += 1
            cur_m = d.month
        elif prev_day is not None and d.day < prev_day:
            cur_m += 1
            if cur_m > 12:
                cur_m, cur_y = 1, cur_y + 1
        d.month, d.year = cur_m, cur_y
        prev_day = d.day

    # --- 見出しの年月：その注文欄にある日付の年月がすべて書かれているか ---
    # （月をまたぐ場合は「2026 年 12 月／ 2027 年 1 月」のように対象の月を書く決まり）
    header_missing = []
    for c, h in enumerate(headers):
        stop_x = min([s.x0 for s in spans if s.text.strip() in ORDER_HEADERS and abs(s.yc - h.yc) < h.size and s.x0 > h.x0]
                     + [col_right(c)])
        htxt = "".join(s.text for s in sorted(spans, key=lambda s: s.x0)
                       if abs(s.yc - h.yc) < h.size * 0.6 and h.x0 - 2 <= s.x0 < stop_x)
        covered = set(_header_months(htxt))
        col_days = [d for d in days if d.col == c and d.year and d.month]
        miss = sorted({d.date for d in col_days if (d.year, d.month) not in covered and d.date})
        if covered and miss:
            need = sorted({(d.year, d.month) for d in col_days} | covered)
            header_missing.append((c, re.sub(r"\s+", "", htxt), _header_text_for(need), miss))

    # --- セル範囲 ---
    tabs = []
    for dr in page.get_drawings():
        r = dr["rect"]
        fill = dr.get("fill")
        if fill and sum(fill) < 0.6 and 24 <= r.width <= 70 and 12 <= r.height <= 20 and grid_top < r.y0 < grid_bottom:
            tabs.append({"rect": r, "glyphs": []})
    for dr in page.get_drawings():
        r = dr["rect"]
        fill = dr.get("fill")
        if fill and min(fill) > 0.95 and r.width < 12 and r.height < 12:
            for t in tabs:
                if t["rect"].contains(r):
                    t["glyphs"].append((r.x0, len(dr["items"])))
    for t in tabs:
        t["glyphs"] = [n for _, n in sorted(t["glyphs"])]

    # 注文欄の横罫線（セルの上端）を集める
    hlines = []
    for dr in page.get_drawings():
        for it in dr["items"]:
            if it[0] == "l":
                a, b = it[1], it[2]
                if abs(a.y - b.y) < 0.8 and abs(a.x - b.x) > 60:
                    hlines.append((a.y, min(a.x, b.x), max(a.x, b.x)))
            elif it[0] == "re":
                r = it[1]
                fill = dr.get("fill")
                if r.width > 60 and (fill is None or r.height < 1.5 or min(fill) > 0.9):
                    hlines.append((r.y0, r.x0, r.x1))
                    hlines.append((r.y1, r.x0, r.x1))

    cell_bounds = {}
    for c in range(len(col_lefts)):
        cd = sorted([d for d in days if d.col == c], key=lambda d: d.yc)
        if not cd:
            continue
        cl = col_lefts[c]
        cw = col_right(c) - cl
        # 区切り線は「この列の左端から始まり、列の幅の半分以上ある横線」。
        # 注文欄が1列だけの原稿（見出し「2026年11月/12月」）は、列の右端がページの端になって幅が実際より広く出るので、
        # 列の左端から始まる一番長い横線を注文欄の幅とみなす
        starts = [x1 for y, x0, x1 in hlines if grid_top - 2 < y < grid_bottom + 2 and x0 <= cl + 12 and x1 <= cl + cw + 3]
        if starts and c == len(col_lefts) - 1:   # 一番右の列だけ（右端がページの端になるため）
            cw = min(cw, max(starts) - cl)
        ys = sorted(y for y, x0, x1 in hlines
                    if grid_top - 2 < y < grid_bottom + 2 and x0 <= cl + 12 and x1 >= cl + cw * 0.5)
        uniq = []
        for y in ys:
            if not uniq or y - uniq[-1] > 1.5:
                uniq.append(y)
        gaps = [b.yc - a.yc for a, b in zip(cd, cd[1:])]
        gap = statistics.median(gaps) if gaps else 70
        prev_bot = None
        for i, d in enumerate(cd):
            above = [y for y in uniq if y <= d.top + 2 and d.top - y < gap]
            below = [y for y in uniq if y > d.top + 2 and y - d.top < gap * 1.2]
            lead = gap * 0.28
            # 区切り線のすぐ上の行は、文字の下の部分が線にかかることがある（例：12/3の最後の行）。
            # 文字の中心が線より少し下（2ポイントまで）でも上の日に入れる
            if above:
                top = above[-1] + 2
            else:  # 罫線が取れない場合の目安
                top = max(d.top - lead, prev_bot) if prev_bot else d.top - lead
            if below:
                bot = below[0] + 2
            else:
                bot = cd[i + 1].top - lead if i + 1 < len(cd) else min(d.top + gap, grid_bottom)
            cell_bounds[id(d)] = (max(top, grid_top), bot)
            prev_bot = bot

    order_x = {}
    for c in range(len(col_lefts)):
        ko = [s.x0 for s in spans if s.text.strip() == "個" and col_of(s.x0) == c and grid_top < s.y0 < grid_bottom]
        if ko:
            order_x[c] = min(ko) - 12
        else:  # 「個」が図形化されている場合：注文欄の罫線の右端から目安をとる
            rights = [x1 for y, x0, x1 in hlines if grid_top - 2 < y < grid_bottom + 2 and x0 <= col_lefts[c] + 12]
            right = min(max(rights), col_right(c)) if rights else col_right(c)
            order_x[c] = col_lefts[c] + (right - col_lefts[c]) * 0.66

    # 枠のアイコン用：白か塗りなしで線のある小さい四角
    frames = []
    for dr in page.get_drawings():
        r = dr["rect"]
        fill = dr.get("fill")
        if dr.get("color") and (fill is None or min(fill) > 0.9) and 14 <= r.width <= 80 and 6 <= r.height <= 16 \
                and grid_top < r.y0 < grid_bottom:
            frames.append(r)
    skip_words = {"個", "備考", "ヘルシー", "デラックス", "贅沢弁当"}
    for d in days:
        top, bot = cell_bounds[id(d)]
        cl, cr = col_lefts[d.col], order_x[d.col]
        cell = [s for s in spans if id(s) not in used and top <= s.yc < bot and cl - 6 <= s.x0 < cr
                and s.text.strip() not in skip_words and not (s.din and s.text.strip().isdigit() and s.size >= 15)]
        # アイコン（タブ）
        tab = next((t for t in tabs if col_of((t["rect"].x0 + t["rect"].x1) / 2) == d.col and top <= (t["rect"].y0 + t["rect"].y1) / 2 < bot), None)
        whites = [s for s in cell if s.white]
        type_txt = [s for s in whites if s.text.strip() in TYPE_WORDS
                    or (tab and tab["rect"].contains(pymupdf.Rect(s.x0, s.y0, s.x1, s.y1)))]
        if type_txt:
            d.icon_type = TYPE_ALIASES.get(type_txt[0].text.strip(), type_txt[0].text.strip())
            d.icon_how = "文字"
        elif tab:
            d.icon_type = _icon_from_glyphs(tab["glyphs"]) or "（判定不可）"
            d.icon_how = "図形"
        elif whites:
            d.icon_type = "（判定不可）"
        d.icon_name = "".join(s.text.strip() for s in sorted(whites, key=lambda s: (s.yc, s.x0)) if s not in type_txt)
        if d.icon_name and not d.icon_type:
            d.icon_type = "（判定不可）"
        cell = [s for s in cell if not s.white]
        # 枠（小さい四角）の中の文字はアイコン（例：「贅沢プレミアム」）。ご飯マークは別扱い
        framed = [s for s in cell if s.text.strip() not in cfg.rice_words
                  and any(f.x0 - 1 <= s.xc <= f.x1 + 1 and f.y0 - 1 <= s.yc <= f.y1 + 1 for f in frames)]
        for s in framed:
            t = s.text.strip()
            d.frame_icons.append(t)
            if not d.icon_type:
                d.icon_type = TYPE_ALIASES.get(t, "（判定不可）")
                d.icon_how = "枠"
                if t not in TYPE_ALIASES:
                    d.icon_name = d.icon_name or t
        cell = [s for s in cell if s not in framed]
        # ご飯マーク
        marks = [s for s in cell if s.text.strip() in cfg.rice_words and s.size < 8.5]
        d.rice_marks = [m.text.strip() for m in marks]
        cell = [s for s in cell if s not in marks]
        # 贅沢弁当ラベル
        zlabel = [s for s in cell if s.text.strip() in ("贅沢", "弁当") and s.size <= 8]
        zx = max((s.x1 for s in zlabel), default=None)
        cell = [s for s in cell if s not in zlabel]
        lines = _group_lines(cell)
        has_bullet = any(s.text.strip().startswith("●") for s in cell)
        side_lines, z_lines = [], []
        cur_item = None
        item_left = None   # 「●」なしのレイアウトで、メニュー行の左端（1行目の書き出し位置）
        for ln in lines:
            sp = ln["spans"]
            bullet = next((s for s in sp if s.text.strip().startswith("●")), None)
            rice_here = any(abs(m.yc - ln["yc"]) <= 3 for m in marks)
            if bullet:
                txt = _join([s for s in sp if s.x0 >= bullet.x0]).replace("●", "", 1)
                cur_item = [fix_extract(txt), False, rice_here]
                d.items.append(cur_item)
            elif all(s.regular for s in sp):
                side_lines.append(fix_extract(_join(sp)))
                cur_item = None
            elif zx is not None and sp[0].x0 > zx:
                z_lines.append((_join(sp), rice_here))
            elif cur_item is not None and has_bullet:
                cur_item[0] = fix_extract(cur_item[0] + _join(sp))
                cur_item[1] = True
            elif cur_item is not None and item_left is not None and sp[0].x0 - item_left > max(sp[0].size, 6) * 0.8:
                # 「●」なしのレイアウトで、字下げした行は前のメニューの2行目
                # （例：12/23「肉比率80%超！」の下の「ごろっと肉団子のトマト煮込み」）
                cur_item[0] = fix_extract(cur_item[0] + " " + _join(sp))
                cur_item[1] = True
            else:  # 「●」が付いていないレイアウト：1行＝1品
                cur_item = [fix_extract(_join(sp)), False, rice_here]
                d.items.append(cur_item)
                if item_left is None:
                    item_left = sp[0].x0
        d.side_lines = side_lines
        raw = "".join(side_lines)
        d.sides_raw = raw
        d.sides = [x.strip() for x in raw.split("/")] if raw else []
        if z_lines:
            joined = "\n".join(fix_extract(t) for t, _ in z_lines)
            d.zeitaku_has_slash = "/" in joined
            parts = joined.split("/") if d.zeitaku_has_slash else [joined]
            d.zeitaku_lines = [fix_extract(t) for t, _ in z_lines]
            d.zeitaku = [(p.replace("\n", "").strip(), "\n" in p.strip()) for p in parts if p.strip()]
    days.sort(key=lambda d: (d.year, d.month, d.day))

    # --- イチオシ ---
    ichioshi = []
    entries = []
    for s in din_digits:
        if s.y0 >= grid_top or id(s) in used:
            continue
        wd = [w for w in weekday_spans if w.y0 < grid_top and s.x1 - 4 <= w.x0 <= s.x1 + 12
              and w.y0 < s.y1 and w.y1 > s.y0]
        if wd:
            entries.append((s, wd[0]))
    # 縦並び・横並びのどちらにも対応：同じ高さの日付を1行にまとめ、行の中は左右で区切る
    entries.sort(key=lambda e: (e[0].yc, e[0].x0))
    rows_ = []
    for e in entries:
        for r in rows_:
            if abs(r[0][0].yc - e[0].yc) < e[0].size * 0.8:
                r.append(e)
                break
        else:
            rows_.append([e])
    for r in rows_:
        r.sort(key=lambda e: e[0].x0)
    rows_.sort(key=lambda r: r[0][0].yc)
    split_x = col_lefts[1] if len(col_lefts) > 1 else page_w * 0.5
    type_all = [x for x in spans if x.text.strip() in TYPE_WORDS and x.y0 < grid_top]

    def _type_top(s):
        tl = [x for x in type_all if s.y0 - 35 <= x.y0 <= s.y0 + 5 and x.x0 < s.x1 + 10 and x.x1 > s.x0 - 40]
        return min(x.y0 for x in tl) - 8 if tl else None

    row_tops = []
    for r in rows_:
        tt = [t for t in (_type_top(e[0]) for e in r) if t is not None]
        row_tops.append(min(tt) if tt else None)
    plan = []
    for ri, r in enumerate(rows_):
        s0 = r[0][0]
        if row_tops[ri] is not None:
            top = row_tops[ri]
        elif ri == 0:
            top = s0.y0 - 45
        else:
            top = (rows_[ri - 1][0][0].y0 + s0.y0) / 2 - 5
        if ri + 1 < len(rows_):
            nx = rows_[ri + 1][0][0]
            bot = row_tops[ri + 1] if row_tops[ri + 1] is not None else (s0.y0 + nx.y0) / 2 - 5
        else:
            bot = min(max(e[0].y1 for e in r) + 45, grid_top)
        for ci, (s, w) in enumerate(r):
            x_lo = s.x0 - 15 if ci > 0 else 0
            x_hi = r[ci + 1][0].x0 - 15 if ci + 1 < len(r) else split_x
            plan.append((s, w, top, bot, x_lo, x_hi))
    for (s, w, top, bot, x_lo, x_hi) in plan:
        reg = [x for x in spans if top <= x.yc < bot and x_lo <= x.x0 < x_hi and x is not s and x is not w and x.y0 < grid_top]
        pref = [p for p in reg if p.din and p.text.strip().isdigit() and p.x1 <= s.x0 + 1 and s.x0 - p.x1 < 25
                and abs(p.yc - s.yc) < s.size]
        month = int(pref[0].text.strip()) if pref else None
        reg = [x for x in reg if not (x.din and x.text.strip().isdigit())]
        # 種別ラベル（日付の上の小さい「フェア」など）は曜日より左にあるものだけ。
        # 右側の「スタミナ／フェア」の2行目のように、イベント名の一部が種別と同じ文字のことがある
        type_sp = [x for x in reg if x.text.strip() in TYPE_WORDS and x.x0 < w.x1 - 2]
        if not type_sp:
            type_sp = [x for x in reg if x.text.strip() in TYPE_WORDS and x.y1 <= s.y0 + 2]
        itype = TYPE_ALIASES.get(type_sp[0].text.strip(), "") if type_sp else ""
        reg = [x for x in reg if x not in type_sp and not x.white and x.size < 20
               and not any(h in x.text for h in ("おすすめメニュー", "イチオシ", "今月の"))]
        comments = [x for x in reg if x.regular and x.x0 > w.x1 and x.text.strip() != "●"]
        menu_x = min((x.x0 for x in comments), default=None)
        bullets = [x for x in reg if x.text.strip() == "●" and x.x0 > w.x1
                   and (menu_x is None or abs(x.x0 - menu_x) < 15)]
        if bullets:
            menu_x = min(menu_x or 1e9, min(b.x0 for b in bullets))
        if menu_x is None:
            continue
        body = [x for x in reg if x.x0 >= menu_x - 8 and x.text.strip() != "●"]
        x_limit = menu_x + max(40, (x_hi - menu_x) * 0.6)  # 右寄せの2行目（「おろし煮」など）も拾う
        blines = [l for l in _group_lines(body) if l["spans"][0].x0 <= x_limit]
        # 日付に一番近い行から、行間が詰まっている範囲だけを採用（欄外の文字を除く）
        if blines:
            k = min(range(len(blines)), key=lambda i: abs(blines[i]["yc"] - s.yc))
            lo = hi = k

            def _h(l):
                return max(x.y1 for x in l["spans"]) - min(x.y0 for x in l["spans"])

            while lo > 0 and min(x.y0 for x in blines[lo]["spans"]) - max(x.y1 for x in blines[lo - 1]["spans"]) < max(_h(blines[lo]), 8) * 0.9:
                lo -= 1
            while hi + 1 < len(blines) and min(x.y0 for x in blines[hi + 1]["spans"]) - max(x.y1 for x in blines[hi]["spans"]) < max(_h(blines[hi]), 8) * 0.9:
                hi += 1
            blines = blines[lo:hi + 1]
        mlines = [l for l in blines if not all(x.regular for x in l["spans"])]
        clines = [l for l in blines if all(x.regular for x in l["spans"])]
        event_sp = [x for x in reg if not x.regular and w.x1 - 2 <= x.x0 < menu_x - 8
                    and s.y0 - 15 <= x.y0 <= s.y1 + 5]
        menu = fix_extract("".join(_join(l["spans"]).strip() for l in mlines))
        comment = fix_extract("".join(_join(l["spans"]) for l in clines))
        event = fix_extract("".join(_join(l["spans"]) for l in _group_lines(event_sp)))
        mb = re.match(r"^【(.+?)】\s*(.*)$", menu)
        if mb:  # 「【ごちそう洋食メニュー】海老フライ…」のようにイベント名が先頭にある
            event = event or mb.group(1)
            menu = mb.group(2)
        ichioshi.append(Ichioshi(int(s.text.strip()), month, w.text.strip(), itype, event, menu,
                                 len(mlines) > 1, comment))
    for it in ichioshi:
        cands = [d for d in days if d.day == it.day and (it.month is None or d.month == it.month)]
        if cands:
            it.month, it.year = cands[0].month, cands[0].year
        elif it.month:
            it.year = days[0].year if it.month >= days[0].month else days[0].year + 1

    footnote_text = "".join(fix_extract(s.text) for s in spans if s.y0 >= grid_bottom - 2)
    phrases = [(fix_extract(s.text), s.y0) for s in spans if "メニューに加え" in s.text]
    store = _read_store_block(spans, grid_bottom)
    prices = _read_prices(spans, grid_top)
    price_labels = _read_price_labels(spans, grid_top)
    qr_urls, qr_note = _read_qr(page)
    return PdfDoc(name, title, zeitaku_edition, period, days, ichioshi, fulltext, footnote_text, warnings,
                  grid_top, phrases, store, prices, qr_urls, qr_note, order_headers, price_labels,
                  header_note=header_note, header_missing=header_missing)


# ----------------------------------------------------------------------------
# その他のレイアウト（2週間分ヨコ・オリジナル縦型・カレー入り など）：メニュー欄だけ読む
# ----------------------------------------------------------------------------
MENU_ONLY_NOTE = "このレイアウトは、①曜日・②メニュー名（贅沢ありは「こだわりの逸品」）・⑦掲載日・期間・⑨店舗情報（住所・TEL・FAX・価格・QR）を照合しました。アイコン・イチオシ・定型文言・見出しの並びは照合していません"
ZEITAKU_PREFIX = "こだわりの逸品"


def _page_lines(page) -> list:
    out = []
    hidden = _hidden_boxes(page)
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            sp = [x for x in l["spans"] if x["text"].strip() and not _is_hidden(x["text"], x["bbox"], hidden)]
            if not sp:
                continue
            out.append(dict(t="".join(x["text"] for x in sp),
                            x0=min(x["bbox"][0] for x in sp), y0=min(x["bbox"][1] for x in sp),
                            x1=max(x["bbox"][2] for x in sp), y1=max(x["bbox"][3] for x in sp),
                            size=max(x["size"] for x in sp)))
    return out


def _read_pdf_simple(page, name: str, title: str, period, warnings: list, fulltext: str) -> Optional[PdfDoc]:
    """日付が「26㊊」「11/2」のように1つの文字列で入っているレイアウト。
    日付の右にあるメニュー欄の行を、日付ごとに集めて PdfDay にする。"""
    L = _page_lines(page)
    wd_re = "[" + "".join(WEEKDAY_CHARS) + "]"
    anchors = [l for l in L if l["size"] >= 14 and re.match(r"^(\d{1,2}/)?\d{1,2}" + wd_re + "?$", l["t"].replace(" ", ""))]
    # 「00」など、日付としてありえない数字は除く（原稿に隠れて残ったひな形の文字など）
    bad = [l for l in anchors if not 1 <= int(re.findall(r"\d+", l["t"])[-1]) <= 31]
    if bad:
        anchors = [l for l in anchors if l not in bad]
        warnings.append("日付として読めない数字（" + "、".join(l["t"].strip() for l in bad)
                        + "）があったため除外しました。原稿に見えない文字（ひな形の残りなど）がないか確認してください")
    if len(anchors) < 2:
        return None
    anchors.sort(key=lambda a: a["y0"])
    # 年と最初の月：注文欄の見出し（2026年10月/11月）→ ファイル名の期間
    year, cur_m = None, None
    for l in L:
        t = unicodedata.normalize("NFKC", l["t"]).replace(" ", "")
        mm = re.match(r"^(\d{4})年(\d{1,2})月", t)
        if mm:
            year, cur_m = int(mm.group(1)), int(mm.group(2))
            break
    if period is None:  # 「261209-15」「261027-1109」のように配信日がないファイル名
        period = _period_no_send(name) or _period_no_send(title)
    if year is None and period:
        year, cur_m = period[1].year, period[1].month
    if year is None:
        # ファイル名からも分からないときは、原稿の「12月 9日」のような表記から月を取る
        today = dt.date.today()
        mm = re.search(r"(\d{1,2})月\s*(\d{1,2})日", unicodedata.normalize("NFKC", " ".join(l["t"] for l in L)))
        if mm and 1 <= int(mm.group(1)) <= 12:
            cur_m = int(mm.group(1))
            year = today.year + (1 if cur_m < today.month - 6 else 0) - (1 if cur_m > today.month + 6 else 0)
            warnings.append(f"ファイル名と注文欄の見出しから年月が分からないため、原稿の「{mm.group(0)}」から"
                            f"{year}年{cur_m}月として照合しました")
        else:
            year, cur_m = today.year, today.month
            warnings.append(f"年月が分からないため、今日の年月（{year}年{cur_m}月）として照合しました。"
                            "ファイル名に掲載期間（例：261209-15）を入れてください")

    page_w = page.rect.width
    kos = [l["x0"] for l in L if l["t"].strip() == "個"]
    cs = [(a["y0"] + a["y1"]) / 2 for a in anchors]
    h = min(b - a for a, b in zip(cs, cs[1:]))
    # メニュー欄の左端（日付の右にある行の左端で一番多いもの）
    lefts = []
    for i, a in enumerate(anchors):
        near = [l for l in L if abs((l["y0"] + l["y1"]) / 2 - cs[i]) < h / 2 and l["x0"] > a["x1"] - 2 and l["size"] < 12]
        if near:
            lefts.append(round(min(x["x0"] for x in near)))
    menu_x = max(set(lefts), key=lefts.count) if lefts else 0
    xmax = menu_x + page_w * 0.35
    if kos:
        xmax = min(xmax, min(kos) - 3)

    # メニュー欄の行を「1日分のまとまり」に分けて、まとまりごとに日付へ割り当てる。
    # 日付の数字が段の中で少し上下にずれていると、1行目のメインが隣の日の範囲にはみ出すことがある
    # （例：21日の「●チーズハンバーグ」が18日に入る）。そこで「●」で始まる行から新しい日が始まるとみなし、
    # まとまりの大部分が入っている日付に、まとまりごと入れる。
    def _band_of(l):
        yc_ = (l["y0"] + l["y1"]) / 2
        for k_ in range(len(anchors)):
            if cs[k_] - h / 2 <= yc_ < cs[k_] + h / 2:
                return k_
        return None

    ax1 = min(a["x1"] for a in anchors)
    col = sorted([l for l in L if l not in anchors and l["size"] < 12 and l["x0"] >= ax1 - 2 and l["x0"] < xmax
                  and cs[0] - h <= (l["y0"] + l["y1"]) / 2 < cs[-1] + h], key=lambda l: (round(l["y0"]), l["x0"]))
    blocks = []
    for l in col:
        is_main = l["t"].strip().startswith("●")
        if not blocks:
            blocks.append([l])
            continue
        last = blocks[-1][-1]
        gap = l["y0"] - last["y1"]
        lh = max(l["y1"] - l["y0"], 4)
        if is_main and (not last["t"].strip().startswith("●") or gap > lh * 0.45):
            blocks.append([l])
        else:
            blocks[-1].append(l)
    assign = {}   # id(行) → 日付の番号
    for blk in blocks:
        cnt = {}
        for l in blk:
            k_ = _band_of(l)
            if k_ is not None:
                cnt[k_] = cnt.get(k_, 0) + 1
        # 隣り合う2つの日付にまたがっているときだけ、多い方にまとめる（それ以外は従来どおり行ごとに判定）
        if len(cnt) == 2 and abs(max(cnt) - min(cnt)) == 1:
            ks = sorted(cnt, key=lambda k_: -cnt[k_])
            if cnt[ks[0]] > cnt[ks[1]]:
                for l in blk:
                    assign[id(l)] = ks[0]
        elif len(cnt) == 1:
            # 一番上・一番下の日付で、範囲から少しはみ出した行（例：8日の1行目のメイン）
            for l in blk:
                if _band_of(l) is None:
                    assign[id(l)] = next(iter(cnt))
        # どの日付の範囲にも入らない行は、メニュー欄の左端から書き始めていて、範囲からのはみ出しが
        # わずかな行だけ入れる（欄外の縦書き「ご注文はこちらから」や「※…」の注意書きは入れない）
        for j_, l in enumerate(blk):
            if id(l) not in assign or _band_of(l) is not None:
                continue
            yc_ = (l["y0"] + l["y1"]) / 2
            out_by = min(min(abs(yc_ - (c_ - h / 2)), abs(yc_ - (c_ + h / 2))) for c_ in cs)
            # 字下げした2行目（例：「こだわりの逸品：」の下にそろえた「ゆで豚ともやしの塩だれ冷菜」）は、
            # 前の行のすぐ下に続いていれば、左端がずれていてもその日の分とみなす
            prev_l = blk[j_ - 1] if j_ > 0 else None
            follows = (prev_l is not None and l["x0"] >= menu_x - 3
                       and l["y0"] - prev_l["y1"] < max(prev_l["y1"] - prev_l["y0"], 4) * 0.8)
            if (abs(l["x0"] - menu_x) > 3 and not follows) or l["t"].strip().startswith(("※", "*", "＊")) or out_by > h * 0.25:
                del assign[id(l)]

    days = []
    prev = None
    zeitaku_any = False
    for i, a in enumerate(anchors):
        t = a["t"].replace(" ", "")
        mm = re.match(r"^(?:(\d{1,2})/)?(\d{1,2})(" + wd_re + ")?", t)
        day = int(mm.group(2))
        if mm.group(1):
            cur_m = int(mm.group(1))
        elif prev is not None and day < prev:
            cur_m += 1
        if cur_m > 12:
            cur_m, year = 1, year + 1
        prev = day
        top, bot = cs[i] - h / 2, cs[i] + h / 2
        band = [l for l in L if l is not a and top <= (l["y0"] + l["y1"]) / 2 < bot]
        wd = mm.group(3) or next((l["t"].strip() for l in band if l["t"].strip() in WEEKDAY_CHARS
                                  and l["x0"] < menu_x and l["x0"] > a["x0"] - 5), "")
        ls = [l for l in band if l["size"] < 12 and l["x0"] >= a["x1"] - 2 and l["x0"] < xmax
              and assign.get(id(l), i) == i]
        # 隣の日付の範囲にはみ出していたが、まとまりとしてはこの日付のもの
        ls += [l for l in col if assign.get(id(l)) == i and l not in ls]
        ls = sorted(ls, key=lambda l: (round(l["y0"]), l["x0"]))
        pd_ = PdfDay(day=day, month=cur_m, year=year, weekday_char=wd, yc=cs[i], top=top)
        mains, sides, zei = [], [], []
        mode = "side"
        for l in ls:
            tx = l["t"].strip()
            if tx in RICE_WORDS:
                pd_.rice_marks.append(tx)
                continue
            if "●" in tx:
                mains += [x.strip() for x in tx.split("●") if x.strip()]
            elif tx.startswith(ZEITAKU_PREFIX):
                mode = "zei"
                rest = re.sub("^" + ZEITAKU_PREFIX + "[：:]?", "", tx).strip()
                if rest:
                    zei.append(rest)
            elif mode == "zei":
                zei.append(tx)
            elif "／" in tx and not mains and not sides:
                mains += [x.strip() for x in tx.split("／") if x.strip()]
            else:
                sides.append(tx.replace("／", "/"))
        pd_.items = [(m_, False, False) for m_ in mains]
        pd_.side_lines = sides
        pd_.sides_raw = " ".join(sides)
        pd_.sides = [x.strip() for x in "".join(sides).split("/") if x.strip()]
        if zei:
            zeitaku_any = True
            pd_.zeitaku_lines = zei
            buf = ""
            for z in zei:
                if buf and not buf.rstrip().endswith("/") and not z.startswith("/"):
                    buf += "\n"
                buf += z
            pd_.zeitaku_has_slash = "/" in buf
            pd_.zeitaku = [(x.replace("\n", "").strip(), "\n" in x.strip()) for x in buf.split("/") if x.strip()]
        days.append(pd_)
    if not any(d.items for d in days):
        return None
    days.sort(key=lambda d: d.date or dt.date.min)
    if period is None:  # 「261027-1109_個別カレー入り_弁慶」のように配信日がないファイル名
        period = _period_no_send(name) or _period_no_send(title)
    # 注文欄（日付・メニュー）の範囲。価格・店舗欄を探すときはここを除く
    grid = (min(a["x0"] for a in anchors) - 5, anchors[0]["y0"] - h * 0.6, page_w, anchors[-1]["y1"] + h * 0.6)
    # 注文欄の外の文字。大きな文字（例：FAX番号）は枠が上下に大きく取られて注文欄にかかることがあるので、
    # 文字の中心が注文欄の中にあるかで判定する
    outside = [l for l in L if not (l["x1"] > grid[0] and grid[1] < (l["y0"] + l["y1"]) / 2 < grid[3])]
    store = _simple_store(L, outside)
    prices = _simple_prices(outside)
    qr_urls, qr_note = _read_qr(page)
    warnings = list(warnings) + [MENU_ONLY_NOTE]
    return PdfDoc(name, title, zeitaku_any, period, days, [], fulltext, "", warnings,
                  store=store, prices=prices, qr_urls=qr_urls, qr_note=qr_note, menu_only=True)


def _header_months(text: str) -> list:
    """注文欄の見出し「2026 年 12 月／ 2027 年 1 月」「2026年11月/12月」→ [(2026, 12), (2027, 1)]"""
    t = unicodedata.normalize("NFKC", text or "")
    out, year, prev_m = [], None, None
    for m in re.finditer(r"(\d{4})\s*年|(\d{1,2})\s*月", t):
        if m.group(1):
            year = int(m.group(1))
            prev_m = None
        elif year is not None:
            mo = int(m.group(2))
            if prev_m is not None and mo < prev_m:   # 「2026年12月/1月」の1月は翌年
                year += 1
            out.append((year, mo))
            prev_m = mo
    return out


def _header_text_for(ym: list) -> str:
    """[(2026, 12), (2027, 1)] → 「2026年12月／2027年1月」"""
    parts, prev_y = [], None
    for y, mo in ym:
        parts.append(f"{mo}月" if y == prev_y else f"{y}年{mo}月")
        prev_y = y
    return "／".join(parts)


def _period_extras(text: str, period) -> list:
    """ファイル名の掲載期間の後ろにある追加の日。
    「261222-25.270104」→ [2027/1/4]、「261208-21.25」→ [12/25]、「261222-25.0104」→ [1/4]"""
    if not period:
        return []
    t = unicodedata.normalize("NFKC", re.sub(r"[\u2460-\u2473\u24EA\u2776-\u277F]", " ", text or ""))
    m = re.search(r"\d{6}\s*-\s*\d{2,4}((?:[.・,、]\d{1,6})+)", t)
    if not m:
        return []
    end, out = period[2], []
    for tok in re.findall(r"\d+", m.group(1)):
        try:
            if len(tok) == 6:      # 270104（年月日）
                d = dt.date(2000 + int(tok[:2]), int(tok[2:4]), int(tok[4:]))
            elif len(tok) == 4:    # 0104（月日）
                d = dt.date(end.year, int(tok[:2]), int(tok[2:]))
                if d < end:
                    d = d.replace(year=end.year + 1)
            elif len(tok) <= 2:    # 25（日）
                mo, y = end.month, end.year
                if int(tok) < end.day:
                    mo, y = (1, y + 1) if mo == 12 else (mo + 1, y)
                d = dt.date(y, mo, int(tok))
            else:
                continue
        except ValueError:
            continue
        if d > end:
            out.append(d)
    return sorted(set(out))


def _period_no_send(text: str):
    # 「FAXDM①261209-15」の「①」は正規化で「1」になり期間とくっつくので、先に外す
    t = unicodedata.normalize("NFKC", re.sub(r"[\u2460-\u2473\u24EA\u2776-\u277F]", " ", text or ""))
    m = re.search(r"(?<!\d)(\d{2})(\d{2})(\d{2})\s*-\s*(\d{2})(\d{2})(?!\d)", t)
    if m:
        y, m1, d1, m2, d2 = map(int, m.groups())
        try:
            start = dt.date(2000 + y, m1, d1)
            return None, start, dt.date(start.year + (1 if m2 < m1 else 0), m2, d2)
        except ValueError:
            return None
    # 「261209-15」のように、終わりが日だけの書き方（同じ月。日が戻っていれば翌月）
    # 「261208-21.25」のように後ろに追加の日（.25）があれば、最後の日を終わりとする
    m = re.search(r"(?<!\d)(\d{2})(\d{2})(\d{2})\s*-\s*(\d{1,2})((?:[.・,、]\d{1,2})*)(?!\d)", t)
    if not m:
        return None
    y, m1, d1, d2 = map(int, m.groups()[:4])   # 「.25」などの追加の日は _period_extras で扱う
    try:
        start = dt.date(2000 + y, m1, d1)
        if d2 >= d1:
            end = dt.date(start.year, m1, d2)
        else:
            end = dt.date(start.year + (1 if m1 == 12 else 0), 1 if m1 == 12 else m1 + 1, d2)
        return None, start, end
    except ValueError:
        return None


PREF_RE = re.compile(r"(北海道|東京都|大阪府|京都府|\S{2,3}県)\S*?[市区町村郡]")


def _simple_store(L: list, outside: list) -> dict:
    """店舗欄（店舗名・住所・TEL・FAX）を読む：住所の行を起点に、その上（または左）を店舗名とみる"""
    out = {}
    addr = None
    for l in outside:
        t = unicodedata.normalize("NFKC", l["t"])
        m = PREF_RE.search(t)
        if m and not re.match(r"^\s*(ご)?住所", t):
            addr, pre = l, t[:m.start()].strip()
            out["address"] = fix_extract(t[m.start():])
            if len(pre) >= 2:
                out["name"] = fix_extract(pre)
            break
    if addr is not None and "name" not in out:
        bad = ("TEL", "FAX", "WEB", "注文", "QR", "LINE", "お問")
        cands = [l for l in outside if l is not addr and addr["y0"] - 45 <= l["y0"] and (l["y0"] + l["y1"]) / 2 < addr["y0"]
                 and abs(l["x0"] - addr["x0"]) < 40 and l["size"] >= 11
                 and not PHONE_RE.search(unicodedata.normalize("NFKC", l["t"])) and not any(k in l["t"] for k in bad)]
        if cands:
            out["name"] = fix_extract(" ".join(l["t"].strip() for l in sorted(cands, key=lambda l: l["y0"])))
    # 電話：TELの文字と同じ行（または同じ高さの右側）の番号
    phones = []
    for l in outside:
        mm = PHONE_RE.search(unicodedata.normalize("NFKC", l["t"]))
        if mm and mm.group(1) not in COMMON_PHONES:
            phones.append((l, mm.group(1)))
    for l in outside:
        t = unicodedata.normalize("NFKC", l["t"]).upper()
        if "TEL" not in t:
            continue
        mm = PHONE_RE.search(t)
        if mm and mm.group(1) not in COMMON_PHONES:
            out["tel"] = mm.group(1)
            break
        yc = (l["y0"] + l["y1"]) / 2
        near = [(pl, ph) for pl, ph in phones if pl["x0"] > l["x0"] and pl["x0"] - l["x1"] < 150
                and abs((pl["y0"] + pl["y1"]) / 2 - yc) < 15]
        if near:
            out["tel"] = min(near, key=lambda x: x[0]["x0"])[1]
            break
    rest = [(pl, ph) for pl, ph in phones if ph != out.get("tel")]
    if rest:
        out["fax"] = max(rest, key=lambda x: x[0]["size"])[1]
    # 「※ご注文は上記QRコードを読み取りWEBから」のようにWEB注文だけの原稿（肉まる など）はFAX番号を載せない
    for l in outside:
        t = unicodedata.normalize("NFKC", l["t"]).replace(" ", "").upper()
        if "ご注文は" in t and ("QR" in t or "WEB" in t) and "FAX" not in t:
            out["web_only"] = True
    return out


def _simple_prices(outside: list) -> dict:
    """価格欄（「ヘルシー弁当 450円」など）を読む。数字は同じ行・右側・すぐ下のどれかにある"""
    out = {}

    def _nt(l):
        return unicodedata.normalize("NFKC", l["t"]).lower()

    def _yc(l):
        return (l["y0"] + l["y1"]) / 2

    def _is_kcal(nl):
        """カロリー表記（「約 550 kcal」など）の数字か。kcal が数字の右か、すぐ下にある"""
        if "kcal" in _nt(nl) or "カロリー" in _nt(nl):
            return True
        if "円" in _nt(nl):   # 「500円」は価格
            return False
        for o in outside:
            if o is nl or not ("kcal" in _nt(o) or "カロリー" in _nt(o)):
                continue
            h = max(nl["y1"] - nl["y0"], 4)
            if abs(_yc(o) - _yc(nl)) < h * 0.5 and -2 <= o["x0"] - nl["x1"] < h * 1.0:   # 右隣
                return True
            if -2 <= o["y0"] - nl["y1"] < h * 1.2 and o["x0"] < nl["x1"] + 5 and o["x1"] > nl["x0"] - 5:  # すぐ下
                return True
        return False

    def _has_yen(nl):
        """数字に「円」が付いているか（同じ文字列か、すぐ右の文字列）"""
        if "円" in _nt(nl):
            return True
        h = max(nl["y1"] - nl["y0"], 4)
        return any(o is not nl and _nt(o).strip().startswith("円") and abs(_yc(o) - _yc(nl)) < h * 0.8
                   and -2 <= o["x0"] - nl["x1"] < h * 1.5 for o in outside)

    nums = []
    for l in outside:
        mm = re.match(r"^\s*([\d,]{3,5})\s*(円.*)?$", unicodedata.normalize("NFKC", l["t"]))
        if mm and not _is_kcal(l):   # カロリーの数字を価格と取り違えない
            nums.append((l, int(mm.group(1).replace(",", ""))))
    for l in sorted(outside, key=lambda l: (l["y0"], l["x0"])):
        t = unicodedata.normalize("NFKC", l["t"]).replace(" ", "").replace("\u3000", "").lstrip("●・")
        if "弁当" not in t or "弁当に" in t:
            continue
        lab = "南蛮" if "南蛮" in t else next((k for k in PRICE_COLUMNS if t.startswith(k)), None)
        if lab is None and t.startswith("から揚げ"):
            lab = "唐揚げ"
        if not lab or lab in out or not (lab == "南蛮" or t.startswith(lab) or (lab == "唐揚げ" and t.startswith("から揚げ"))):
            continue
        # 同じ文字列の中に価格がある場合（「ヘルシー弁当500円」）。カロリー（550kcal）は除く
        mm = (re.search(r"弁当.*?(?<![\d,])([\d,]{3,5})円", t)
              or re.search(r"弁当[^\d]{0,3}([\d,]{3,5})(?![\d,]|kcal|Kcal|KCAL|キロ|カロリー)円?", t))
        if mm:
            out[lab] = int(mm.group(1).replace(",", ""))
            continue
        yc = (l["y0"] + l["y1"]) / 2
        right = [(nl, v) for nl, v in nums if nl["x0"] > l["x0"] and nl["x0"] - l["x1"] < 200
                 and abs((nl["y0"] + nl["y1"]) / 2 - yc) < 12]
        below = [(nl, v) for nl, v in nums if (nl["y0"] + nl["y1"]) / 2 > yc + 4 and nl["y0"] - l["y1"] < 30
                 and nl["x0"] < l["x1"] + 80 and nl["x1"] > l["x0"] - 10]
        # 「円」が付いている数字を優先（隣の弁当の数字などを拾わないため）。なければ従来どおり右 → 下
        yen = [c for c in right + below if _has_yen(c[0])]
        if yen:
            hit = min(yen, key=lambda c: abs(_yc(c[0]) - yc) + abs(c[0]["x0"] - l["x0"]) * 0.3)
        else:
            hit = min(right, key=lambda x: x[0]["x0"]) if right else (min(below, key=lambda x: x[0]["y0"]) if below else None)
        if hit:
            out[lab] = hit[1]
    return out


def _read_order_headers(page, spans, headers, col_lefts, col_right) -> list:
    """注文欄ごとに、見出しの並び（左から）を読む。文字でも図形でも対応"""
    drawings = page.get_drawings()
    out = []
    for c, h in enumerate(headers):
        y_lo, y_hi = h.y0 - 4, h.y1 + 4
        x_lo, x_hi = h.x1 + 4, col_right(c)
        found = []  # (x, label)
        for sp in spans:
            t = sp.text.strip()
            if t in ORDER_HEADERS and y_lo <= sp.yc <= y_hi and x_lo <= sp.x0 < x_hi:
                found.append((sp.x0, t))
        if not found:  # 図形の場合：縦線で区切って、文字の形から判定
            glyphs = []
            for dr in drawings:
                r, fill = dr["rect"], dr.get("fill")
                if fill and sum(fill) < 0.8 and 0.5 < r.width < 14 and r.height < 14 \
                        and y_lo <= r.y0 and r.y1 <= y_hi and x_lo <= r.x0 < x_hi:
                    glyphs.append((r.x0, len(dr["items"])))
            vlines = sorted({round(it[1].x, 1) for dr in drawings for it in dr["items"]
                             if it[0] == "l" and abs(it[1].x - it[2].x) < 0.5 and x_lo - 4 <= it[1].x <= x_hi
                             and min(it[1].y, it[2].y) <= y_lo + 8 and max(it[1].y, it[2].y) >= y_hi - 8})
            if vlines:  # 一番右の縦線＝注文欄の右端（その外の絵などは見ない）
                glyphs = [g for g in glyphs if g[0] < vlines[-1]]
            if glyphs:
                bounds = [x_lo - 4] + vlines + ([] if vlines else [x_hi + 1])
                for a, b in zip(bounds, bounds[1:]):
                    g = sorted(x for x in glyphs if a <= x[0] < b)
                    if g:
                        sig = tuple(n for _, n in g)
                        found.append((g[0][0], HEADER_GLYPH_SIGNATURES.get(sig, "（判定不可）")))
        out.append([t for _, t in sorted(found)])
    return out


PHONE_RE = re.compile(r"(\d{2,5}-\d{1,4}-\d{3,4})")
COMMON_PHONES = {"0120-790-531"}  # 配信停止のFAX番号など全店共通


def _read_store_block(spans: list, grid_bottom: float) -> dict:
    """原稿下部の店舗欄（店舗名・住所・TEL・FAX）を読む。全店共通の原稿では空になる"""
    notes = [s for s in spans if s.y0 >= grid_bottom - 2 and ("※衛生面" in s.text or "売切れの場合" in s.text)]
    y_from = (max(s.y1 for s in notes) if notes else grid_bottom) + 12
    stop = [s.y0 for s in spans if ("FAX不要" in s.text or "不要連絡" in s.text) and s.y0 > y_from]
    y_to = min(stop) - 2 if stop else 1e9
    skip = ("法人名", "ご住所", "ご担当者", "部署名", "ビル名", "配信停止", "不要連絡", "お問い合わせ", "ご注文", "前日")
    # 大きな文字（FAX番号など）は枠が上に大きく取られることがあるので、文字の中心で範囲を判定する
    foot = [s for s in spans if y_from <= s.yc < y_to and not s.white and not any(k in s.text for k in skip)]
    text_all = unicodedata.normalize("NFKC", "".join(s.text for s in sorted(foot, key=lambda s: (round(s.y0), s.x0))))
    out = {}
    m = re.search(r"TEL[:：]?\s*(\d{2,5}-\d{1,4}-\d{3,4})", text_all)
    if m and m.group(1) not in COMMON_PHONES:
        out["tel"] = m.group(1)
    phones = [(s, PHONE_RE.search(unicodedata.normalize("NFKC", s.text))) for s in foot]
    faxes = [(s, mm.group(1)) for s, mm in phones if mm and mm.group(1) not in COMMON_PHONES
             and mm.group(1) != out.get("tel")    # TELの番号の方が大きな文字のこともある
             and "TEL" not in unicodedata.normalize("NFKC", s.text).upper()]
    if faxes:
        out["fax"] = max(faxes, key=lambda x: x[0].size)[1]
    words = [s for s in foot if len(s.text.strip()) >= 2 and re.search(r"[ぁ-んァ-ン一-龥A-Za-z]", s.text)
             and not PHONE_RE.search(unicodedata.normalize("NFKC", s.text))
             and not any(k in s.text for k in ("TEL", "FAX"))]
    addr = [s for s in words if re.match(r"^\s*(北海道|東京都|大阪府|京都府|\S{2,3}県)", s.text)]
    if addr:
        out["address"] = fix_extract(addr[0].text)
    names = [s for s in words if s not in addr and s.size >= 12]
    if names:
        out["name"] = fix_extract(max(names, key=lambda s: s.size).text)
    return out


def _span_is_kcal(x, spans) -> bool:
    """数字の右隣かすぐ下に「kcal」「カロリー」があれば、カロリー表記の数字とみなす"""
    h = max(x.y1 - x.y0, 4)
    for o in spans:
        t = unicodedata.normalize("NFKC", o.text).lower()
        if o is x or not ("kcal" in t or "カロリー" in t):
            continue
        if abs(o.yc - x.yc) < h * 0.5 and -2 <= o.x0 - x.x1 < h * 1.0:
            return True
        if -2 <= o.y0 - x.y1 < h * 1.2 and o.x0 < x.x1 + 5 and o.x1 > x.x0 - 5:
            return True
    return False


def _read_prices(spans: list, grid_top: float) -> dict:
    """右上の価格欄（「ヘルシー弁当 500円」など）を読む"""
    out = {}
    for s in spans:
        if s.y0 >= grid_top or "弁当" not in s.text:
            continue
        lab = next((k for k in PRICE_COLUMNS if k in s.text or (k == "唐揚げ" and "から揚げ" in s.text)), None)
        if not lab:
            continue
        # 数字は「◯◯弁当」の右側にある。「●ヘルシー弁当　　　円（税込）」のように
        # 空白と「円」まで1つの文字列で、数字だけが空白の上に重ねてある原稿もあるので、
        # 文字列の右端ではなく「弁当」の終わりの位置から右を探す
        txt = s.text
        end = txt.find("弁当") + 2
        left_edge = s.x0 + (s.x1 - s.x0) * end / max(len(txt), 1) - 2
        nums = [x for x in spans if x.x0 > left_edge and abs(x.yc - s.yc) < max(s.size, x.size) * 0.6
                and re.fullmatch(r"[\d,]+", unicodedata.normalize("NFKC", x.text.strip()))
                and not _span_is_kcal(x, spans)]   # カロリー（約550kcal）の数字は価格ではない
        if nums:
            v = min(nums, key=lambda x: x.x0)
            out[lab] = int(unicodedata.normalize("NFKC", v.text.strip()).replace(",", ""))
    return out


def _read_price_labels(spans: list, grid_top: float) -> list:
    """価格欄に並んでいる弁当名を、上から（同じ高さなら左から）順に返す"""
    found = []
    for s in spans:
        if s.y1 >= grid_top or "弁当" not in s.text:  # 注文欄の見出し行（「贅沢弁当」）は含めない
            continue
        lab = next((k for k in PRICE_COLUMNS if k in s.text or (k == "唐揚げ" and "から揚げ" in s.text)), None)
        if lab:
            found.append((round(s.yc / 6), s.x0, lab))
    return [lab for _, _, lab in sorted(found)]


def _read_qr(page):
    """ページ上のQRコードをすべて読む → (URLのリスト, お知らせ)"""
    try:
        import numpy as np
        import zxingcpp
    except Exception:
        return [], "QRコードを読むライブラリ（zxing-cpp）がないため、QRコードのチェックは省略しました"
    urls = []
    for dpi in (200, 300):
        pix = page.get_pixmap(dpi=dpi)
        arr = np.frombuffer(pix.samples, np.uint8).reshape(pix.h, pix.w, pix.n)
        for r in zxingcpp.read_barcodes(arr):
            if r.text and r.text not in urls:
                urls.append(r.text)
        if urls:
            break
    return urls, ""


# ----------------------------------------------------------------------------
# チェック
# ----------------------------------------------------------------------------
@dataclass
class Finding:
    severity: str
    category: str
    date: str
    weekday: str
    item: str
    pdf: str
    master: str
    note: str


def fmt_date(d: Optional[dt.date]) -> str:
    return f"{d.month}/{d.day}" if d else "-"


def _norm_key(s: str) -> str:
    s = unicodedata.normalize("NFKC", s or "").replace("★", "").replace("☆", "")
    s = re.sub(r"[‐‑‒–—―−]", "-", s)
    return re.sub(r"\s+", "", s)


def _digits(s: str) -> str:
    return re.sub(r"\D", "", unicodedata.normalize("NFKC", s or ""))


def _norm_url(u: str) -> str:
    u = (u or "").strip()
    u = re.sub(r"^https?://", "", u)
    return u.rstrip("/").lower()


def find_store(pdf_store: dict, stores: list):
    """店舗欄の店舗名でマスタを探す → (行, 見つけ方)"""
    name = _norm_key(pdf_store.get("name", ""))
    for key in ("official", "name"):
        hit = [r for r in stores if name and _norm_key(getattr(r, key)) == name]
        if hit:
            return hit[0], ("正式店舗名" if key == "official" else "店舗名")
    hit = [r for r in stores if name and r.official and (name in _norm_key(r.official) or _norm_key(r.official) in name)]
    if len(hit) == 1:
        return hit[0], "正式店舗名（部分一致）"
    tel, fax = _digits(pdf_store.get("tel")), _digits(pdf_store.get("fax"))
    hit = [r for r in stores if (tel and _digits(r.tel) == tel) or (fax and _digits(r.fax) == fax)]
    if len(hit) == 1:
        return hit[0], "電話・FAX番号"
    return None, ""


def store_name_from_filename(name: str) -> str:
    """ファイル名から店舗名を取り出す（「様」の前）。
    例：「261221配信　261222-25（個別）管理栄養士のLUNCH BOX様」→「管理栄養士のLUNCH BOX」
        「新店舗用_FAXDM①261209-15　インパムキッチン様　261209OP」→「インパムキッチン」
        「261127配信　261130-1204_新店260624OP_きずな弁当様」→「きずな弁当」"""
    # 「FAXDM①」の「①」は正規化で「1」になり日付とくっつくので、先に外す
    t = unicodedata.normalize("NFKC", re.sub(r"[\u2460-\u2473\u24EA\u2776-\u277F]", " ", (name or "").rsplit("/", 1)[-1]))
    t = re.sub(r"\.pdf$", "", t, flags=re.IGNORECASE)
    if "様" not in t:
        return ""
    t = t[:t.rindex("様")]
    # 区切り（_ や「（個別）」の閉じかっこ）より後ろだけ。
    # ただし店舗名の最後にあるかっこ（例：「NANAIRODELI本宮店（ナナイロデリ本宮店）」「GOZEN（岡山市エリア）」）は店舗名の一部
    t = t.strip()
    if "_" in t:
        t = t[t.rindex("_") + 1:].strip()
    closes = [i for i, ch in enumerate(t) if ch in ")]】」』" and i < len(t) - 1]
    if closes:
        t = t[closes[-1] + 1:]
    # 前に付いている日付・期間・「FAXDM①」などの言葉を外す（店舗名の中の空白は残す）
    # 先頭にある日付・期間・「新店舗用」「FAXDM①」などの決まった部分だけを、1つずつ外す
    # （「3丁目弁当」のように数字で始まる店舗名は残す）
    head = re.compile(r"(?i)^(新店舗用|新店\d*(?:OP|オープン)?|個別|配信|faxdm[①-⑳]?|[①-⑳]"
                      r"|\d{6}\s*-\s*\d{1,4}(?:[.・,、]\d{1,2})*"          # 261207-11・261208-21.25
                      r"|\d{4,6}(?:配信|OP|オープン)?(?!\d)"                 # 261204配信・261125OP
                      r"|\d{1,2}[/月]\d{1,2}日?(?:\s*[-〜~]\s*\d{1,2}(?:[/月]\d{1,2})?日?)?"   # 12/7-11
                      r")[\s_・]*")
    t = t.strip()
    while True:
        m_ = head.match(t)
        if not m_ or not m_.group(0):
            break
        rest = t[m_.end():].strip()
        if not rest:
            break
        t = rest
    toks = t.split()
    out = " ".join(toks).strip()
    if "（" in (name or ""):   # 表示はファイル名どおり全角のかっこにする
        out = out.replace("(", "（").replace(")", "）")
    return out


def _check_filename_store(pdf: PdfDoc, stores, add, mark, cat: str) -> str:
    """ファイル名の店舗名・原稿下部の店舗名・店舗マスタの店舗名の3つがそろっているか。
    原稿下部と店舗マスタの照合は _check_store で行うので、ここではファイル名との食い違いを見る。
    戻り値：3つを並べた説明（⑨の詳細欄に表示）"""
    fn = store_name_from_filename(pdf.path or "")
    pn = pdf.store.get("name", "")
    row = find_store(pdf.store, stores)[0] if stores else None
    if row is None and stores and fn:   # 原稿から特定できないときは、ファイル名の店舗名でマスタを探す
        row = find_store({"name": fn}, stores)[0]
    mn = (row.official or row.name) if row else ""
    summary = (f"ファイル名「{fn or '（店舗名なし）'}」／原稿「{pn or '（読めず）'}」"
               + (f"／マスタ「{mn}」（{row.row}行目）" if row else ("／マスタ「（該当なし）」" if stores else "")))
    if not fn or not pn:
        return summary

    def key(x):
        return _norm_key(x).lower()

    def same(a, b):
        a, b = key(a), key(b)
        return bool(a and b) and (a in b or b in a)

    def fn_in(x):
        """ファイル名の店舗名が x の一部か（「GOZEN」→「GOZEN（岡山市エリア）」はOK、「インパム本店」→「インパム」はNG）"""
        return bool(key(fn) and key(x)) and key(fn) in key(x)

    fn_pdf = fn_in(pn)
    fn_master = row is not None and any(fn_in(x) for x in (row.name, row.official))
    if fn_pdf and (row is None or fn_master):
        return summary
    if row is not None and fn_master and not fn_pdf and any(same(pn, x) for x in (row.name, row.official)):
        # 3つとも同じ店舗だが、C列（店舗名）とD列（正式店舗名）で呼び名が違う
        add("中", cat, None, "", "ファイル名の店舗名", fn, pn,
            f"ファイル名「{fn}」と原稿下部「{pn}」の店舗名の表記が違います。店舗マスタでは同じ店舗です"
            f"（C列「{row.name}」／D列「{row.official}」）。どちらの表記にそろえるか確認してください［店舗マスタ {row.row}行目］")
        mark(cat, False)
        return summary
    if row is not None and fn_master and not fn_pdf:
        # ファイル名はマスタどおり。原稿下部の店舗名がマスタと違う（_check_store でも指摘される）
        add("中", cat, None, "", "ファイル名の店舗名", fn, pn,
            f"ファイル名の店舗名「{fn}」はマスタ（C列「{row.name}」／D列「{row.official}」）と合っていますが、"
            f"原稿下部の店舗名「{pn}」と表記が違います［店舗マスタ {row.row}行目］")
        mark(cat, False)
        return summary
    if row is not None and fn_pdf and not fn_master:
        add("中", cat, None, "", "ファイル名の店舗名", fn, mn,
            f"ファイル名の店舗名「{fn}」は原稿下部と合っていますが、店舗マスタのC列「{row.name}」／D列「{row.official}」と"
            f"表記が違います［店舗マスタ {row.row}行目］")
        mark(cat, False)
        return summary
    # ファイル名が原稿ともマスタとも合わない
    ratio = difflib.SequenceMatcher(None, key(fn), key(pn)).ratio()
    add("高" if ratio < 0.5 else "中", cat, None, "", "ファイル名の店舗名", fn, pn + (f"（マスタ：{mn}）" if mn else ""),
        f"ファイル名の店舗名「{fn}」が、原稿下部の店舗名「{pn}」"
        + (f"とも店舗マスタの「{mn}」とも" if mn else "と") + "一致しません"
        + ("。別の店舗の原稿・店舗情報になっていないか確認してください" if ratio < 0.5 else "（表記の違いか確認してください）"))
    mark(cat, False)
    return summary


def ocr_available() -> bool:
    """画像から文字を読み取る仕組み（Tesseract）が使えるか"""
    try:
        import pytesseract
        pytesseract.get_tesseract_version()
        return True
    except Exception:
        return False


def render_page_png(data: bytes) -> bytes:
    """原稿の1ページ目を画像（300dpi・グレー）にする"""
    try:
        doc = pymupdf.open(stream=data, filetype="pdf")
        pix = doc[0].get_pixmap(matrix=pymupdf.Matrix(300 / 72, 300 / 72), colorspace=pymupdf.csGRAY)
        return pix.tobytes("png")
    except Exception:
        return b""


def find_number_in_image(png: bytes, number: str) -> Optional[bool]:
    """原稿の画像の中に、その電話・FAX番号（数字だけで比べる）があるか。
    図形化された番号を読むための最後の手段。読み取りは「7」と「1」などを間違えることがあるので、
    番号を読むのではなく「マスタの番号が見つかるか」を確かめる。見つかれば True、見つからなければ False、
    読み取りの仕組みが使えなければ None"""
    target = re.sub(r"\D", "", number or "")
    if not png or len(target) < 9:
        return None
    try:
        import pytesseract
        from PIL import Image
        img = Image.open(io.BytesIO(png)).convert("L")
    except Exception:
        return None
    bw = img.point(lambda v: 255 if v > 160 else 0)
    # 効果のあった読み取り方を順に試し、見つかった時点で終わる
    for im, cfg in ((img, "--psm 11"), (bw, "--psm 6"), (img, "--psm 6"), (bw, "--psm 11")):
        try:
            txt = pytesseract.image_to_string(im, lang="eng", config=cfg)
        except Exception:
            return None
        if target in re.sub(r"\D", "", txt):
            return True
    return False


def _check_store(pdf: PdfDoc, stores: list, add, mark, cat: str):
    ps = pdf.store
    row, how = find_store(ps, stores)
    if row is None:
        add("高", cat, None, "", "店舗名", ps.get("name", ""), "（マスタに該当なし）",
            "PDF下部の店舗名が、店舗マスタのD列（正式店舗名）・C列（店舗名）のどちらにも見つからず、電話・FAX番号でも特定できません")
        mark(cat, False)
        return
    ref = f"店舗マスタ {row.row}行目（{row.official}）"
    if how != "正式店舗名":
        add("中", cat, None, "", "店舗名", ps.get("name", ""), row.official,
            f"PDF下部の店舗名がマスタのD列（正式店舗名）と完全には一致しません。{how}で店舗を特定しました［{ref}］")
        mark(cat, False)
    # 住所
    if row.address or ps.get("address"):
        if _norm_key(ps.get("address", "")) != _norm_key(row.address):
            why = ("PDFの住所が見当たりません" if not ps.get("address") else
                   "マスタのG列（記載住所）が空欄です" if not row.address else
                   "PDFの住所がマスタのG列（記載住所）と違います（番地・建物名・部屋番号などを確認）")
            add("高", cat, None, "", "住所", ps.get("address", "（なし）"), row.address or "（マスタは空欄）",
                why + f"［{ref}］" + (f"　マスタ備考：{row.address_note}" if row.address_note else ""))
            mark(cat, False)
        elif row.address_note:
            add("情報", cat, None, "", "住所", ps.get("address", ""), row.address,
                f"住所は一致していますが、マスタのG列にメモがあります：{row.address_note}［{ref}］")
    # 電話・FAX
    for lab, col, pv, mv in (("電話番号", "E列（記載用電話番号）", ps.get("tel", ""), row.tel),
                             ("FAX番号", "F列（記載用FAX番号）", ps.get("fax", ""), row.fax)):
        if not (pv or mv):
            continue
        if _digits(pv) != _digits(mv):
            if pdf.menu_only and not pv and lab == "FAX番号" and ps.get("web_only"):
                continue  # WEB注文だけの原稿はFAX番号を載せない（問題なし）
            if not pv and mv and pdf.page_png:
                # 番号が文字として読めない（図形化されているなど）：原稿を画像にして、マスタの番号があるか探す
                found = find_number_in_image(pdf.page_png, mv)
                if found:
                    add("情報", cat, None, "", lab, f"（画像で確認）{mv}", mv,
                        f"{lab}が文字として読めないため、原稿を画像にして探したところ、マスタの{col}と同じ番号が見つかりました［{ref}］")
                    continue
                if found is False:
                    add("中", cat, None, "", lab, "（画像でも見つからず）", mv,
                        f"{lab}が文字として読めないため、原稿を画像にして探しましたが、マスタの{col}「{mv}」が見つかりません。"
                        f"番号の誤り、または画像からうまく読み取れなかった可能性があります（原稿を目視確認）［{ref}］")
                    mark(cat, False)
                    continue
            if pdf.menu_only and not pv and lab == "FAX番号":
                # 指摘にはせず、照合できなかったことをメッセージで知らせる（間違っていても気付けるように）
                pdf.warnings.append(f"原稿からFAX番号を読み取れなかったため（図形化されているなど）、照合していません。"
                                    f"原稿のFAX番号を目視で確認してください（マスタのF列：{mv}）［{ref}］")
                continue
            if pdf.menu_only and not pv:  # このレイアウトは番号が図形（アウトライン）のことがある
                add("中", cat, None, "", lab, "（読み取れず）", mv,
                    f"PDFの店舗欄に{lab}が文字として見つかりません。載っていないか、文字が図形化されていて読めない可能性があります（原稿を目視確認）［{ref}］")
                mark(cat, False)
                continue
            why = (f"PDFの店舗欄に{lab}が見当たりません" if not pv else
                   f"マスタの{col}が空欄です" if not mv else
                   f"PDFの{lab}がマスタの{col}と違います")
            add("高", cat, None, "", lab, pv or "（なし）", mv or "（マスタは空欄）", f"{why}［{ref}］")
            mark(cat, False)
    # 価格
    for lab, col in PRICE_COLUMNS.items():
        pv, mv = pdf.prices.get(lab), row.prices.get(lab)
        name = f"{lab}弁当の価格"
        colname = {"DX価格": "K列（DX価格）", "HC価格": "L列（HC価格）", "贅沢価格": "M列（贅沢価格）",
                   "唐揚げ価格": "N列（唐揚げ価格）", "南蛮価格": "O列（南蛮価格）"}.get(col, col)
        if pv is not None and mv is None:
            add("中", cat, None, "", name, f"{pv}円", "（マスタは空欄）",
                f"PDFの価格欄に{lab}弁当の価格がありますが、マスタの{colname}が空欄で照合できません［{ref}］")
            mark(cat, False)
        elif pv is not None and pv != mv:
            add("高", cat, None, "", name, f"{pv}円", f"{mv}円",
                f"PDFの価格欄の{lab}弁当の価格が、マスタの{colname}と違います［{ref}］")
            mark(cat, False)
        elif pv is None and mv is not None and (lab in ("ヘルシー", "デラックス") or (lab == "贅沢" and pdf.zeitaku)):
            add("高", cat, None, "", name, "（記載なし）", f"{mv}円",
                f"マスタの{colname}に価格がありますが、PDFの価格欄に{lab}弁当が見当たりません［{ref}］")
            mark(cat, False)
    # 贅沢の契約と版
    if row.zeitaku and not pdf.zeitaku:
        add("中", cat, None, "", "版", "贅沢なし", "贅沢あり",
            f"マスタのJ列が「贅沢」（贅沢ありの店舗）ですが、PDFは贅沢なし版です［{ref}］")
        mark(cat, False)
    elif pdf.zeitaku and not row.zeitaku and "贅沢" in pdf.prices:
        add("中", cat, None, "", "版", "贅沢あり", "贅沢なし",
            f"PDFは贅沢あり版ですが、マスタのJ列に「贅沢」の印がありません［{ref}］")
        mark(cat, False)
    # QRコード
    if pdf.qr_note:
        add("情報", cat, None, "", "QRコード", "（未チェック）", row.qr, pdf.qr_note)
        return
    own = [u for u in pdf.qr_urls if not any(c in u for c in COMMON_QR)]
    if row.qr and not own:
        add("高", cat, None, "", "QRコードのリンク", "（店舗のQRコードなし）", row.qr,
            f"マスタのW列（QRコード用URL）にリンクがありますが、PDFに店舗のQRコードが見つからないか読み取れませんでした［{ref}］")
        mark(cat, False)
    elif own and not row.qr:
        add("中", cat, None, "", "QRコードのリンク", " / ".join(own), "（マスタは空欄）",
            f"PDFに店舗のQRコードがありますが、マスタのW列（QRコード用URL）が空欄で照合できません［{ref}］")
        mark(cat, False)
    elif own and _norm_url(row.qr) not in {_norm_url(u) for u in own}:
        add("高", cat, None, "", "QRコードのリンク", " / ".join(own), row.qr,
            f"PDFのQRコードを読み取ったリンク先が、マスタのW列（QRコード用URL）と違います［{ref}］")
        mark(cat, False)


def run_checks(pdf: PdfDoc, masters: dict, fax: list, cfg: Config, stores: Optional[list] = None,
               sample_menu: Optional[dict] = None):
    F = []
    status = {}

    def add(sev, cat, d, wd, item, p, m, note=""):
        if not note:  # 念のため：理由が空のまま出さない
            note = f"PDFの{item}がマスタと一致しません" if m else f"PDFの{item}を確認してください"
        F.append(Finding(sev, cat, fmt_date(d), wd, item, p, m, note))

    def mark(cat, ok, detail=""):
        prev = status.get(cat)
        if prev is None or (prev[0] == "OK" and not ok):
            status[cat] = ("OK" if ok else "要確認", detail)

    CAT1, CAT2, CAT3, CAT4 = "①曜日", "②メニュー名", "③アイコン", "④イチオシ"
    CAT5, CAT6, CAT7, CAT8 = "⑤贅沢あり：定型文", "⑥贅沢あり：混ぜご飯・混ぜ麺・ふりかけ", "⑦掲載日・期間", "⑧共通の定型文言"
    for c in [CAT1, CAT2, CAT3, CAT4, CAT7, CAT8]:
        status[c] = ("OK", "")
    if pdf.zeitaku:
        status[CAT5] = ("OK", "")
        status[CAT6] = ("OK", "")

    # ① 曜日
    for d in pdf.days:
        if d.date is None:
            add("高", CAT1, None, d.weekday_char, "日付", f"{d.month}/{d.day}", "", "カレンダーに存在しない日付です（月の読み取り結果も確認してください）")
            mark(CAT1, False)
            continue
        exp = d.date.weekday()
        got = WEEKDAY_CHARS.get(d.weekday_char)
        if got != exp:
            add("高", CAT1, d.date, d.weekday_char, "曜日", d.weekday_char, WEEKDAY_JA[exp],
                f"{fmt_date(d.date)}は{WEEKDAY_JA[exp]}曜日ですが、注文欄の曜日が「{d.weekday_char}」になっています")
            mark(CAT1, False)

    # ② メニュー名 ③ アイコン ⑥ ご飯
    sample = is_sample_dm(pdf)
    if sample:
        status[CAT3] = ("OK", "サンプルDMのため対象外")
        if not sample_menu:
            status[CAT2] = ("要確認", "サンプルDMです。左の「サンプルメニュー（マスタ）」にPDFが入っていないため、メニューは照合していません")
        else:
            status[CAT2] = ("OK", f"サンプルメニュー（マスタ）：{sample_menu['name']} と照合")
    used_rice_words = set()
    for d in pdf.days:
        md: Optional[MasterDay] = masters.get(d.date)
        wd = d.weekday_char
        if sample:
            # 新店舗用のサンプルDM：メニューは月別マスタではなく、店舗ごとのサンプルメニューPDFと照合する
            if d.date is None or not sample_menu:
                continue
            exp_menu = sample_menu["menu"].get(d.date)
            items = [it[0] for it in d.items]
            if exp_menu is None:
                add("高", CAT2, d.date, wd, "メニュー", " / ".join(items), "（サンプルメニュー（マスタ）にこの日なし）",
                    f"サンプルメニュー（マスタ）「{sample_menu['name']}」に{fmt_date(d.date)}の献立がありません")
                mark(CAT2, False)
                continue
            # メニューが別の日のものと入れ替わっていないか（見つかれば備考に書く）
            swapped = {_sample_key(v[0]) + "|" + _sample_key(v[1]): k for k, v in sample_menu["menu"].items()}
            for k, (f_ja, ev) in enumerate(zip(["メイン", "サブメイン"], exp_menu)):
                pv = items[k] if k < len(items) else ""
                if not pv:
                    add("高", CAT2, d.date, wd, f_ja, "（記載なし）", ev,
                        f"サンプルメニュー（マスタ）の{fmt_date(d.date)}の{f_ja}「{ev}」が、DMのこの日の欄に見当たりません")
                    mark(CAT2, False)
                elif _sample_key(pv) != _sample_key(ev):
                    other = swapped.get(_sample_key(items[0]) + "|" + _sample_key(items[1])) if len(items) >= 2 else None
                    hint = (f"（DMのこの日のメニューは、サンプルメニュー（マスタ）では{fmt_date(other)}の献立です）"
                            if other and other != d.date else "")
                    add("高", CAT2, d.date, wd, f_ja, fix_extract(pv), ev,
                        f"サンプルメニュー（マスタ）の{fmt_date(d.date)}の{f_ja}と一致しません{hint}")
                    mark(CAT2, False)
            for extra_item in items[2:]:
                add("中", CAT2, d.date, wd, "メニュー行", extra_item, "",
                    "この日の欄に「●」の行が3つ以上あり、メイン・サブメインのどちらにも当てはまらない行があります")
                mark(CAT2, False)
            continue
        if md is None:
            add("高", CAT7, d.date, wd, "日付", f"{fmt_date(d.date)}", "",
                f"PDFに{fmt_date(d.date)}がありますが、月別マスタ（day列）にこの日付がありません")
            mark(CAT7, False)
            continue
        # メニュー
        items = list(d.items)
        extra = [it for it in items if it[2]]  # ご飯マーク付きの行（7/7 鮭ちらし寿司 など）
        items = [it for it in items if not it[2]]
        pdf_vals = {}
        if len(items) >= 1:
            pdf_vals["main"] = (items[0][0], items[0][1])
        if len(items) >= 2:
            pdf_vals["submain"] = (items[1][0], items[1][1])
        side_word = re.sub(r"[\s・●/／]", "", unicodedata.normalize("NFKC", "".join(d.side_lines)))
        # ── 照合のやり方 ──
        # その日の欄の文字（改行・空白なし）の中に、マスタのメニュー名がそのまま含まれていれば一致とする。
        # 行の分け方（「●」の有無・2行への折り返し・字下げ）に左右されないため。
        # 含まれていないものだけ、行ごとに比べて「どこがどう違うか」を指摘する。
        side_ph = (not pdf.zeitaku) and side_word in SIDE_PLACEHOLDERS
        chk_fields = (["main", "submain"] + ZEITAKU_FIELDS) if pdf.zeitaku else \
            (["main", "submain"] if side_ph else MENU_FIELDS)
        cell_parts = [it[0] for it in items] + ([] if (pdf.zeitaku or side_ph) else list(d.side_lines)) \
            + list(d.zeitaku_lines)
        rest = no_ws("".join(fix_extract(x) for x in cell_parts))
        contained = {}
        for f in sorted(chk_fields, key=lambda f: -len(no_ws(md.fields.get(f, "")))):   # 長い名前から
            mvk = no_ws(md.fields.get(f, ""))
            if mvk and mvk in rest:
                contained[f] = True
                rest = rest.replace(mvk, "\x00", 1)
        all_found = all(contained.get(f) or not no_ws(md.fields.get(f, "")) for f in chk_fields)
        leftover = re.sub(r"[\x00/／・●:：、,\s]", "", rest)
        if not all_found:   # マスタのメニュー名がすべて載っていれば、行の数は問わない（余分な文字は別に指摘）
            for it in items[2:]:
                add("中", CAT2, d.date, wd, "メニュー行", it[0], "",
                    "この日の欄に「●」の行が3つ以上あり、メイン・サブメインのどちらにも当てはまらない行があります")
                mark(CAT2, False)
        if not pdf.zeitaku and side_word in SIDE_PLACEHOLDERS:
            # 新店舗用のサンプルDMなど、副菜を「・その他副菜」とまとめて書く原稿：副菜・サラダは照合しない
            fields = ["main", "submain"]
        elif not pdf.zeitaku:
            mvals = [md.fields.get(f, "") for f in ["fukusai1", "fukusai2", "salad"]]
            sides, by_break = split_sides(d.side_lines, mvals) if d.side_lines else ([], False)
            for f, v in zip(["fukusai1", "fukusai2", "salad"], sides):
                pdf_vals[f] = v
            if by_break:
                d.sides = [x[0] for x in sides]
            if by_break:
                add("低", CAT2, d.date, wd, "副菜・サラダ", " / ".join(d.side_lines), " / ".join(mvals),
                    "副菜・サラダは「/」で区切る決まりですが、「/」がなく改行だけで区切られている箇所があります（内容はマスタと一致）")
                mark(CAT2, False)
            elif sides and len(sides) != 3:
                add("中", CAT2, d.date, wd, "副菜・サラダ", d.sides_raw, " / ".join(mvals),
                    f"副菜2種とサラダの3つを「/」で区切る決まりですが、{len(sides)}つに分かれています（区切りの抜けや余分な「/」がないか確認）")
                mark(CAT2, False)
            fields = MENU_FIELDS
        else:
            for f, (v, wr) in zip(ZEITAKU_FIELDS, d.zeitaku):
                pdf_vals[f] = (v, wr)
            # 「/」がなく、2行がそれぞれ贅沢1・2に当たる場合
            if not d.zeitaku_has_slash and len(d.zeitaku) == 1 and md.fields.get("zeitaku2", "").strip() \
                    and any(x.zeitaku_has_slash for x in pdf.days):
                joined = d.zeitaku[0][0]
                z1, z2 = md.fields["zeitaku1"], md.fields["zeitaku2"]
                if no_ws(joined) == no_ws(z1 + z2):
                    pdf_vals["zeitaku1"] = (z1, True)
                    pdf_vals["zeitaku2"] = (z2, True)
                    add("低", CAT2, d.date, wd, "贅沢弁当", joined, f"{z1} / {z2}",
                        "この原稿の他の日は贅沢弁当1と2を「/」で区切っていますが、この日だけ「/」がありません（内容はマスタと一致）")
                    mark(CAT2, False)
            if not any(x.zeitaku_has_slash for x in pdf.days) and len(d.zeitaku_lines) >= 2 \
                    and md.fields.get("zeitaku2", "").strip():
                # 「/」を使わず、贅沢弁当1・2を行で分けるレイアウト：マスタに合う区切り位置を探す
                z1, z2 = md.fields["zeitaku1"], md.fields["zeitaku2"]
                ls = d.zeitaku_lines
                cut = next((k for k in range(1, len(ls)) if no_ws("".join(ls[:k])) == no_ws(z1)), None)
                if cut is None and no_ws("".join(ls)) == no_ws(z1):
                    # 全部の行で贅沢弁当1（例：12/22「有頭大海老フライ／トマトクリーミーソース」）→ 贅沢弁当2は記載なし
                    pdf_vals["zeitaku1"] = (" ".join(ls), True)
                    pdf_vals.pop("zeitaku2", None)
                    d.zeitaku = [pdf_vals["zeitaku1"]]
                else:
                    if cut is None:
                        cut = next((k for k in range(1, len(ls)) if no_ws("".join(ls[k:])) == no_ws(z2)), len(ls) - 1)
                    pdf_vals["zeitaku1"] = ("".join(ls[:cut]), cut > 1)
                    pdf_vals["zeitaku2"] = ("".join(ls[cut:]), len(ls) - cut > 1)
                    d.zeitaku = [pdf_vals["zeitaku1"], pdf_vals["zeitaku2"]]
            fields = ["main", "submain"] + ZEITAKU_FIELDS
        for f in fields:
            mv = md.fields.get(f, "")
            pv = pdf_vals.get(f)
            if contained.get(f):
                # 欄の中にマスタのメニュー名がそのまま含まれている → 一致。
                # 行の分け方が合っていて、スペースの種類（全角／半角）だけが違うときは「低」で知らせる
                if pv is not None:
                    res, note = compare_text(pv[0], mv, pv[1])
                    if res == "低":
                        add(res, CAT2, d.date, wd, FIELD_JA[f], describe_ws(fix_extract(pv[0])), describe_ws(mv.strip()), note)
                        mark(CAT2, False)
                continue
            if pv is not None and any(contained.get(g) and no_ws(pv[0]) == no_ws(md.fields.get(g, "")) for g in chk_fields if g != f):
                pv = None   # 行の分け方がずれて、別の列で一致済みのメニューが入っている → この列は記載なし
            if pv is None:
                if mv.strip():
                    add("高", CAT2, d.date, wd, FIELD_JA[f], "（記載なし）", mv,
                        f"月別マスタの{f}列にある「{mv.strip()}」が、PDFのこの日の欄に見当たりません")
                    mark(CAT2, False)
                continue
            if not mv.strip():
                add("高", CAT2, d.date, wd, FIELD_JA[f], pv[0], "（マスタは空欄）",
                    f"PDFに記載がありますが、月別マスタの{f}列が空欄です")
                mark(CAT2, False)
                continue
            res, note = compare_text(pv[0], mv, pv[1])
            if res != "OK":
                add(res, CAT2, d.date, wd, FIELD_JA[f], describe_ws(fix_extract(pv[0])) if res == "低" else fix_extract(pv[0]),
                    describe_ws(mv.strip()) if res == "低" else mv.strip(),
                    f"月別マスタの{f}列と一致しません：{note}" if res == "高" else note)
                mark(CAT2, False)
        if all_found and len(leftover) >= 2:
            add("中", CAT2, d.date, wd, "メニュー欄", leftover, "",
                f"マスタのメニュー名はすべて載っていますが、この日の欄にマスタのどの列にもない文字「{leftover}」があります（余分な文字や入力ミスがないか確認）")
            mark(CAT2, False)
        for it in extra:
            row_texts = [md.memo] + list(md.fields.values())
            hit = any(it[0] and no_ws(it[0]) in no_ws(t) for t in row_texts if t)
            add("情報", CAT2, d.date, wd, "ご飯マーク付きの行", it[0],
                md.memo or "", ("ご飯マーク付きの行はメニュー列の対象外のため参考表示です（マスタの同じ行のメモ等に記載あり）" if hit
                                else "ご飯マーク付きの行がありますが、月別マスタの同じ行のどこにも見当たりません"))
            if not hit:
                mark(CAT2, False)

        # アイコン
        exp_type = md.icon_type
        exp_note = ""
        if exp_type == "贅沢プレミアム" and not pdf.zeitaku:
            exp_type, exp_note = None, "（贅沢プレミアムは贅沢なし版では表示しない扱い）"
        got_type = d.icon_type
        if (exp_type or None) != (got_type or None):
            add("高", CAT3, d.date, wd, "アイコン種別", got_type or "（なし）",
                f"{exp_type or '（なし）'}" + (f"　※A列:{md.label}" if md.label else ""),
                ((f"マスタのラベル列の色（#{md.label_color}）" + (f"では「{exp_type}」" if exp_type else "はアイコンの色ではないため「アイコンなし」"))
                 if md.label_color else "マスタのラベル列に色がないため「アイコンなし」")
                + f"のはずですが、PDFは「{got_type or 'アイコンなし'}」です" + exp_note)
            mark(CAT3, False)
        elif exp_type and exp_type in ("プレミアム", "フェア") and md.event_name:
            res, note = compare_text(d.icon_name, md.event_name)
            if res != "OK":
                fx = next((r for r in fax if r.month == d.month and r.day == d.day), None)
                extra_note = ""
                if fx and fx.event and no_ws(fx.event) == no_ws(d.icon_name):
                    extra_note = "（FaxDM訴求文のイベント名とは一致）"
                add("中" if res == "高" else res, CAT3, d.date, wd, "アイコン名", d.icon_name or "（なし）",
                    md.event_name, "アイコン横の名前がマスタのラベル列と違います：" + (note or diff_note(d.icon_name, md.event_name)) + extra_note)
                mark(CAT3, False)

        # ご飯
        if pdf.zeitaku:
            if md.rice_word:
                used_rice_words.add(md.rice_word)
                if md.rice_word not in d.rice_marks:
                    add("高", CAT6, d.date, wd, "ご飯マーク", ", ".join(d.rice_marks) or "（なし）", md.rice_word,
                        f"マスタのラベル列が「{md.label}」なので「{md.rice_word}」マークが必要ですが、PDFのこの日の欄にありません")
                    mark(CAT6, False)
            for mk in d.rice_marks:
                if md.icon_type == "贅沢プレミアム" and not md.rice_word:
                    used_rice_words.add(mk)  # 贅沢プレの日はご飯マークがあってもOK（注記のチェックは行う）
                    continue
                if mk != md.rice_word and not (md.rice_word and md.rice_word not in d.rice_marks):
                    add("中", CAT6, d.date, wd, "ご飯マーク", mk, md.rice_word or "（なし）",
                        f"PDFに「{mk}」マークがありますが、マスタのラベル列は「{md.label or '空欄'}」です")
                    mark(CAT6, False)
                used_rice_words.add(mk)
        elif d.rice_marks:
            add("情報", CAT6 if pdf.zeitaku else CAT2, d.date, wd, "ご飯マーク", ", ".join(d.rice_marks),
                md.rice_word or md.memo or "", "ご飯マークのチェックは贅沢あり版だけが対象ですが、贅沢なし版にマークがあるので参考表示しています")

    # ⑥ 注記
    if pdf.zeitaku:
        for w in sorted(used_rice_words):
            phrase = f"{w}の日は、ご飯の変更はできません。"
            if no_ws(phrase) not in no_ws(pdf.fulltext):
                add("高", CAT6, None, "", "注記", "（なし）", phrase,
                    f"「{w}」の日があるので欄外に注記が必要ですが、PDFに見当たりません")
                mark(CAT6, False)
        if not used_rice_words:
            status[CAT6] = ("OK", "掲載期間に該当日なし")

    # ⑤ 贅沢あり定型文
    if pdf.zeitaku:
        for ph in cfg.zeitaku_required:
            exp = ph
            if "上記" in ph and pdf.phrases:
                # 注文欄より上に置いた文なら「下記」、下に置いた文なら「上記」が正しい
                exp = ph.replace("上記", "下記") if pdf.phrases[0][1] < pdf.grid_top else ph
            if no_ws(exp) in no_ws(pdf.fulltext):
                continue
            found = next((t for t, _ in pdf.phrases), "")
            if found:
                where = "注文欄の上" if pdf.phrases[0][1] < pdf.grid_top else "注文欄の下"
                add("高", CAT5, None, "", "定型文", found.split("\u3000")[0], exp, f"文言が違います：{where}にあるので「{'下記' if '下記' in exp else '上記'}メニューに加え」が正しい表記です（{diff_note(found.split(chr(0x3000))[0], exp)}）")
            else:
                add("高", CAT5, None, "", "定型文", "（なし）", exp, "贅沢あり版に必ず入れる文言ですが、PDFに見当たりません")
            mark(CAT5, False)
    # ⑧ 共通文言
    for ph in cfg.common_required:
        target = no_ws(ph)
        text = no_ws(pdf.fulltext)
        if target in text:
            continue
        head = target[:3]
        m = re.search(re.escape(head) + ".{0," + str(len(target)) + "}", text)
        if m:
            add("高", CAT8, None, "", "定型文言", m.group(0)[:len(target)], ph,
                f"全店共通の定型文言「{ph}」と一致しません。誤字の可能性があります（{diff_note(m.group(0)[:len(target)], target)}）")
            mark(CAT8, False)
        # 文字として読み取れない（画像・アウトライン化）場合は何も出さない

    # ⑦ 期間・掲載漏れ
    if pdf.header_note:
        got_h, exp_h = pdf.header_note
        add("高", CAT7, None, "", "注文欄の見出し（年月）", got_h, exp_h,
            f"ファイル名の掲載期間からすると「{exp_h}」のはずですが、注文欄の見出しが「{got_h}」になっています")
        mark(CAT7, False)
    for c, htxt, need, miss in pdf.header_missing:
        where = (f"{'左' if c == 0 else '右'}の注文欄" if len(pdf.order_headers) > 1 else "注文欄")
        add("高", CAT7, miss[0], "", "注文欄の見出し（対象月）", htxt, need,
            f"{where}に{'、'.join(fmt_date(x) for x in miss)}がありますが、見出しにその月が書かれていません。"
            f"月をまたぐ場合は、見出しに対象の月を書く決まりです（「{need}」）")
        mark(CAT7, False)
    if pdf.days and pdf.days[0].date and pdf.days[-1].date:  # 読めない日付があっても止まらないように
        first, last = pdf.days[0].date, pdf.days[-1].date
        if pdf.period:
            _, ps, pe = pdf.period
            if first != ps:
                add("中", CAT7, first, "", "掲載開始日", fmt_date(first), fmt_date(ps),
                    f"ファイル名の掲載期間は{fmt_date(ps)}〜{fmt_date(pe)}ですが、PDFの最初の日付は{fmt_date(first)}です")
                mark(CAT7, False)
            if last != pe:
                add("中", CAT7, last, "", "掲載終了日", fmt_date(last), fmt_date(pe),
                    f"ファイル名の掲載期間は{fmt_date(ps)}〜{fmt_date(pe)}ですが、PDFの最後の日付は{fmt_date(last)}です")
                mark(CAT7, False)
        pdf_dates = {d.date for d in pdf.days}
        if sample and sample_menu and sample_menu["dates"]:
            # サンプルDMは、サンプルメニューPDFの最初の週（例：水曜〜翌週火曜）の5日分。開始の曜日は店舗で変わる
            exp_dates = set(sample_menu["dates"][:5])
            if pdf_dates != exp_dates:
                add("高", CAT7, first, "", "掲載期間",
                    "、".join(fmt_date(x) for x in sorted(pdf_dates)), "、".join(fmt_date(x) for x in sorted(exp_dates)),
                    "サンプルDMの日付は、サンプルメニュー（マスタ）の最初の5日分になるはずですが、日付が合いません")
                mark(CAT7, False)
        for dd, md in sorted(masters.items()):
            if sample:   # サンプルDMは月別マスタと照合しない
                break
            if pdf.period_extra and pdf.period_main_end and dd > pdf.period_main_end and dd not in pdf.period_extra:
                continue   # 「261222-25.270104」の12/26〜1/3のように、ファイル名で載せない日（お休みなど）
            if first <= dd <= last and md.is_full and dd not in pdf_dates:
                add("高", CAT7, dd, WEEKDAY_JA[dd.weekday()], "掲載漏れ", "（なし）", md.fields.get("main", ""),
                    f"月別マスタでは{fmt_date(dd)}に献立がありますが、PDFの掲載期間内にこの日がありません")
                mark(CAT7, False)
        seq = [(d.col, d.yc, d.date) for d in sorted(pdf.days, key=lambda d: (d.col, d.yc))]
        for a, b in zip(seq, seq[1:]):
            if a[2] and b[2] and b[2] <= a[2]:
                add("中", CAT7, b[2], "", "並び順", fmt_date(b[2]), "", f"日付は上から順に並ぶはずですが、{fmt_date(b[2])}が{fmt_date(a[2])}の次に並んでいます")
                mark(CAT7, False)

    # ④ イチオシ
    if not pdf.ichioshi:
        status[CAT4] = ("OK", "イチオシ欄なし")
    for it in pdf.ichioshi:
        d = it.date
        wd = it.weekday_char
        if d is None:
            add("高", CAT4, None, wd, "日付", f"{it.month}/{it.day}", "",
                "イチオシ欄の日付と同じ日が注文欄になく、月を特定できません（日付の誤りの可能性）")
            mark(CAT4, False)
            continue
        if WEEKDAY_CHARS.get(wd) != d.weekday():
            add("高", CAT4, d, wd, "曜日", wd, WEEKDAY_JA[d.weekday()],
                f"{fmt_date(d)}は{WEEKDAY_JA[d.weekday()]}曜日ですが、イチオシ欄の曜日が「{wd}」になっています")
            mark(CAT4, False)
        gd = next((x for x in pdf.days if x.date == d), None)
        md = masters.get(d)
        # イチオシのメニューはメインのこともサブメインのこともある（どちらかに一致すればOK）
        if gd and gd.items:
            gitems = [x[0] for x in gd.items if not x[2]][:2]
            if gitems and all(compare_text(it.menu, g, True)[0] == "高" for g in gitems):
                add("高", CAT4, d, wd, "メニュー（注文欄と比較）", it.menu, " / ".join(gitems),
                    "イチオシ欄のメニューが、注文欄の同じ日のメイン・サブメインのどちらとも一致しません：" + diff_note(it.menu, gitems[0]))
                mark(CAT4, False)
        if md:
            cands = [(f, md.fields.get(f, "")) for f in ("main", "submain") if md.fields.get(f, "").strip()]
            results = [(f, v, compare_text(it.menu, v, True)) for f, v in cands]
            if results and not any(r[0] == "OK" for _, _, r in results):
                f, v, (res, _) = min(results, key=lambda x: SEV_ORDER.get(x[2][0], 9))
                add(res, CAT4, d, wd, "メニュー（マスタと比較）", it.menu, v,
                    f"イチオシ欄のメニューが、月別マスタのmain列・submain列のどちらとも一致しません（近いのは{f}列）：" + diff_note(it.menu, v))
                mark(CAT4, False)
            exp_t = md.icon_type
            if it.type and exp_t and it.type != exp_t:
                add("高", CAT4, d, wd, "種別", it.type, exp_t,
                    f"イチオシ欄の種別は「{it.type}」ですが、マスタのラベル列の色では「{exp_t}」です")
                mark(CAT4, False)
            if gd and it.type and gd.icon_type and it.type != gd.icon_type:
                add("中", CAT4, d, wd, "種別（注文欄と比較）", it.type, gd.icon_type,
                    f"イチオシ欄の種別は「{it.type}」ですが、注文欄の同じ日のアイコンは「{gd.icon_type}」です")
                mark(CAT4, False)
        fx = [r for r in fax if r.month == d.month and r.day == d.day]
        if not fax:
            continue
        if not fx:
            add("高", CAT4, d, wd, "訴求文", it.comment, "（FaxDM訴求文に行なし）",
                f"FaxDM訴求文に{fmt_date(d)}の行がないため、一言コメントを照合できません")
            mark(CAT4, False)
            continue
        r = next((r for r in fx if r.fixed), fx[0])
        if not r.fixed:
            add("高", CAT4, d, wd, "一言コメント", it.comment, "（確定が空欄）",
                f"FaxDM訴求文の{fmt_date(d)}の行の「確定」列が空欄のため、一言コメントを照合できません")
            mark(CAT4, False)
        else:
            res, note = compare_text(it.comment, r.fixed, True)
            if res != "OK":
                add(res, CAT4, d, wd, "一言コメント", it.comment, r.fixed,
                    f"イチオシ欄の一言コメントが、FaxDM訴求文の「確定」列と違います：{note}" if res == "高" else note)
                mark(CAT4, False)
        res, _ = compare_text(it.menu, r.menu, True)
        if res != "OK":
            add("中" if res == "高" else res, CAT4, d, wd, "メニュー（FaxDM訴求文と比較）", it.menu, r.menu,
                "イチオシ欄のメニューが、FaxDM訴求文の「メニュー名」列と違います：" + diff_note(it.menu, r.menu))
            mark(CAT4, False)
        if it.type and r.type and it.type != r.type:
            add("中", CAT4, d, wd, "種別（FaxDM訴求文と比較）", it.type, r.type,
                f"イチオシ欄の種別は「{it.type}」ですが、FaxDM訴求文の「種別」列は「{r.type}」です")
            mark(CAT4, False)
        if it.event and r.event and compare_text(it.event, r.event, True)[0] != "OK":
            add("中", CAT4, d, wd, "イベント名（FaxDM訴求文と比較）", it.event, r.event,
                "イチオシ欄のイベント名が、FaxDM訴求文の「イベント名」列と違います：" + diff_note(it.event, r.event))
            mark(CAT4, False)
        if r.adopt == "否":
            add("中", CAT4, d, wd, "選定可否", "イチオシに掲載", "否",
                f"イチオシ欄に載っていますが、FaxDM訴求文の{fmt_date(d)}の行は「選定可否」が「否」です")
            mark(CAT4, False)
    # ⑩ 注文欄の見出しの並び
    CAT10 = "⑩見出しの並び（注文欄・価格欄）"
    exp_h = ORDER_HEADERS[:2] + (["贅沢弁当"] if pdf.zeitaku else [])
    readable = [h for h in pdf.order_headers if h]
    if readable:
        status[CAT10] = ("OK", "")
        for ci, got_h in enumerate(pdf.order_headers):
            if not got_h or got_h == exp_h:
                continue
            where = f"{'左' if ci == 0 else '右'}の注文欄" if len(pdf.order_headers) > 1 else "注文欄"
            if sorted(got_h) == sorted(exp_h):
                why = f"{where}の見出しは左から「{' → '.join(exp_h)}」の順のはずですが、順番が違います"
            elif "（判定不可）" in got_h:
                why = f"{where}の見出しに読み取れないものがあります（目視で確認）"
            else:
                miss = [x for x in exp_h if x not in got_h]
                extra = [x for x in got_h if x not in exp_h]
                why = f"{where}の見出しは左から「{' → '.join(exp_h)}」のはずです" + \
                      (f"（「{'」「'.join(miss)}」がありません）" if miss else "") + \
                      (f"（「{'」「'.join(extra)}」は{'贅沢なし版には不要' if '贅沢弁当' in extra and not pdf.zeitaku else '余分'}です）" if extra else "")
            add("高", CAT10, None, "", "注文欄の見出し", " → ".join(got_h), " → ".join(exp_h), why)
            mark(CAT10, False)
    # 価格欄の並び（ヘルシー → デラックス → 贅沢。唐揚げ・南蛮があればその後）
    if pdf.price_labels:
        status.setdefault(CAT10, ("OK", ""))
        exp_p = ["ヘルシー", "デラックス"] + (["贅沢"] if pdf.zeitaku else [])
        got_p = [x for x in pdf.price_labels if x in ("ヘルシー", "デラックス", "贅沢")]
        if got_p != exp_p:
            fmt = lambda xs: " → ".join(f"{x}弁当" for x in xs)
            if sorted(got_p) == sorted(exp_p):
                why = f"価格欄は上から「{fmt(exp_p)}」の順のはずですが、順番が違います"
            else:
                miss = [x for x in exp_p if x not in got_p]
                extra = [x for x in got_p if x not in exp_p]
                why = f"価格欄は上から「{fmt(exp_p)}」のはずです" + \
                      (f"（「{'」「'.join(x + '弁当' for x in miss)}」がありません）" if miss else "") + \
                      (f"（「{'」「'.join(x + '弁当' for x in extra)}」は{'贅沢なし版には不要' if '贅沢' in extra and not pdf.zeitaku else '余分'}です）" if extra else "")
            add("高", CAT10, None, "", "価格欄の並び", fmt(got_p) or "（なし）", fmt(exp_p), why)
            mark(CAT10, False)

    # ⑨ 個別原稿：店舗情報
    if pdf.individual:
        CAT9 = "⑨店舗情報（個別原稿）"
        status[CAT9] = ("OK", "")
        if not stores:
            status[CAT9] = ("要確認", "店舗マスタが読み込めないためチェックできません")
        else:
            _check_store(pdf, stores, add, mark, CAT9)
        names = _check_filename_store(pdf, stores, add, mark, CAT9)   # ファイル名・原稿・マスタの店舗名
        res, det = status[CAT9]
        # どの項目で指摘が出たかを詳細欄の先頭に書く（店舗名が合っていても、住所やQRで「要確認」になることがある）
        flagged = list(dict.fromkeys(f.item for f in F if f.category == CAT9 and f.severity in ("高", "中", "低")))
        parts = []
        if flagged:
            parts.append("要確認：" + "・".join(flagged) + "（指摘一覧を見てください）")
        if det:
            parts.append(det)
        if names:
            parts.append("店舗名　" + names)
        status[CAT9] = (res, "　".join(parts))

    if pdf.menu_only:  # メニュー欄だけ照合するレイアウト
        keep = [CAT1, CAT2, CAT7] + [k for k in status if k.startswith("⑨")]
        F = [f for f in F if f.category in keep]
        status = {k: v for k, v in status.items() if k in keep}
    F.sort(key=lambda f: (SEV_ORDER.get(f.severity, 9), f.category, f.date))
    return F, status


# ----------------------------------------------------------------------------
# Excel 出力
# ----------------------------------------------------------------------------
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SEV_FILL = {"高": "F8CBAD", "中": "FFE699", "低": "E2EFDA", "情報": "DDEBF7"}
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FONT = "Arial"


def _table(ws, headers, rows, widths, start_row=1):
    for j, h in enumerate(headers, 1):
        c = ws.cell(start_row, j, h)
        c.font = Font(name=FONT, bold=True, color="FFFFFF")
        c.fill = HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BORDER
    for i, r in enumerate(rows, start_row + 1):
        for j, v in enumerate(r, 1):
            c = ws.cell(i, j, v)
            c.font = Font(name=FONT)
            c.border = BORDER
            c.alignment = Alignment(vertical="center", wrap_text=True)
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(1, j).column_letter].width = w
    ws.freeze_panes = ws.cell(start_row + 1, 1)
    if rows:
        ws.auto_filter.ref = f"A{start_row}:{ws.cell(start_row + len(rows), len(headers)).coordinate}"


def write_report(pdf: PdfDoc, findings: list, status: dict, masters: dict, notes: list) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "サマリー"
    ws["A1"] = "FAXDM 校正結果"
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    info = [
        ("ファイル", pdf.path),
        ("版", "贅沢あり" if pdf.zeitaku else "贅沢なし"),
        ("掲載日", f"{fmt_date(pdf.days[0].date)}〜{fmt_date(pdf.days[-1].date)}（{len(pdf.days)}日）" if pdf.days else "-"),
        ("ファイル名の掲載期間", f"{fmt_date(pdf.period[1])}〜{fmt_date(pdf.period[2])}" if pdf.period else "読み取れず"),
        ("参照マスタ", ", ".join(sorted({m.source for m in masters.values()})) or "なし"),
        ("店舗（個別原稿）", (f"{pdf.store.get('name', '')} ／ {pdf.store.get('address', '')} ／ TEL {pdf.store.get('tel', '-')}"
                         f" ／ FAX {pdf.store.get('fax', '-')} ／ " + "・".join(f"{k}{v}円" for k, v in pdf.prices.items())
                         + (" ／ QR " + " / ".join(pdf.qr_urls) if pdf.qr_urls else "")) if pdf.individual else "－（全店共通の原稿）"),
        ("実行日時", dt.datetime.now().strftime("%Y-%m-%d %H:%M")),
    ]
    for i, (k, v) in enumerate(info, 3):
        ws.cell(i, 1, k).font = Font(name=FONT, bold=True)
        ws.cell(i, 2, v).font = Font(name=FONT)
    r0 = len(info) + 4
    counts = {s: sum(1 for f in findings if f.severity == s) for s in SEV_ORDER}
    ws.cell(r0, 1, "指摘件数").font = Font(name=FONT, bold=True)
    ws.cell(r0, 2, "　".join(f"{k}:{v}" for k, v in counts.items())).font = Font(name=FONT)
    rows = []
    for cat, (st, det) in sorted(status.items()):
        n = sum(1 for f in findings if f.category == cat and f.severity != "情報")
        rows.append([cat, st, det or (f"{n}件" if n else "")])
    _table(ws, ["チェック項目", "結果", "詳細"], rows, [34, 12, 60], start_row=r0 + 2)
    for i in range(r0 + 3, r0 + 3 + len(rows)):
        c = ws.cell(i, 2)
        c.fill = PatternFill("solid", fgColor="E2EFDA" if c.value == "OK" else "F8CBAD")
        c.alignment = Alignment(horizontal="center", vertical="center")
    rr = r0 + 4 + len(rows)
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 50
    for msg in notes + pdf.warnings:
        ws.cell(rr, 1, "※ " + msg).font = Font(name=FONT, color="C00000")
        rr += 1
    ws.cell(rr + 1, 1, "重要度　高＝誤りの可能性大／中＝要確認（運用どおりなら問題なし）／低＝スペースや記号の細部／情報＝参考").font = \
        Font(name=FONT, italic=True, color="595959")
    ws.cell(rr + 2, 1, "「1 品」「4 種」のような数字の後ろの空白は、PDF抽出時に入るものとして無視しています。").font = \
        Font(name=FONT, italic=True, color="595959")

    # 指摘一覧
    ws2 = wb.create_sheet("指摘一覧")
    rows = [[i, f.severity, f.category, f.date, f.weekday, f.item, f.pdf, f.master, f.note, "未対応"]
            for i, f in enumerate(findings, 1)]
    _table(ws2, ["No", "重要度", "チェック項目", "日付", "曜日", "欄", "PDFの表記", "マスタの表記", "備考", "対応状況"],
           rows, [5, 8, 22, 8, 6, 18, 36, 36, 40, 12])
    for i, f in enumerate(findings, 2):
        ws2.cell(i, 2).fill = PatternFill("solid", fgColor=SEV_FILL.get(f.severity, "FFFFFF"))
        for c in (1, 2, 4, 5, 10):
            ws2.cell(i, c).alignment = Alignment(horizontal="center", vertical="center")
        ws2.cell(i, 10).fill = PatternFill("solid", fgColor="FFFF00")
    if findings:
        dv = DataValidation(type="list", formula1='"未対応,修正済,問題なし（運用どおり）"', allow_blank=True)
        ws2.add_data_validation(dv)
        dv.add(f"J2:J{len(findings) + 1}")
    else:
        ws2.cell(2, 1, "指摘はありません").font = Font(name=FONT)

    # 読み取り結果
    ws3 = wb.create_sheet("PDF読み取り結果")
    rows = []
    for d in pdf.days:
        items = [it for it in d.items if not it[2]]
        extra = " / ".join(it[0] for it in d.items if it[2])
        row = [fmt_date(d.date), d.weekday_char, d.icon_type or "", d.icon_name,
               items[0][0] if items else "", items[1][0] if len(items) > 1 else ""]
        if pdf.zeitaku:
            row += [d.zeitaku[0][0] if d.zeitaku else "", d.zeitaku[1][0] if len(d.zeitaku) > 1 else ""]
        else:
            row += [(d.sides + ["", "", ""])[k] for k in range(3)]
        row += [", ".join(d.rice_marks), extra]
        rows.append(row)
    hdr = ["日付", "曜日", "アイコン", "アイコン名", "メイン", "サブメイン"] + \
          (["贅沢弁当1", "贅沢弁当2"] if pdf.zeitaku else ["副菜1", "副菜2", "サラダ(デザート)"]) + ["ご飯マーク", "マーク付きの行"]
    _table(ws3, hdr, rows, [8, 6, 12, 18, 30, 30] + ([34, 34] if pdf.zeitaku else [26, 26, 28]) + [12, 20])

    ws4 = wb.create_sheet("イチオシ")
    rows = [[fmt_date(it.date), it.weekday_char, it.type, it.event, it.menu, it.comment] for it in pdf.ichioshi]
    _table(ws4, ["日付", "曜日", "種別", "イベント名", "メニュー", "一言コメント"], rows, [8, 6, 12, 22, 36, 60])

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ----------------------------------------------------------------------------
# 校正の実行
# ----------------------------------------------------------------------------
def run_one(name: str, data: bytes, src: MasterSource, cfg: Config, sample_files: Optional[list] = None) -> dict:
    src.notes = []
    pdf = read_pdf(data, name, cfg)
    extras = _period_extras(name, pdf.period)
    if extras:   # 「261222-25.270104」のように追加の日があれば、掲載期間の終わりをその日にする
        pdf.period_main_end = pdf.period[2]
        pdf.period_extra = extras
        pdf.period = (pdf.period[0], pdf.period[1], max(extras))
    if pdf.individual and not (pdf.store.get("tel") and pdf.store.get("fax")) and ocr_available():
        pdf.page_png = render_page_png(data)   # 文字で読めない電話・FAX番号を画像で確かめるため
    sample_menu = None
    if is_sample_dm(pdf):
        menus = []
        for sf_name, sf_data in sample_files or []:
            try:
                sm = read_sample_menu(sf_data, sf_name, pdf.days[0].year if pdf.days else None)
            except Exception as e:  # 読めないPDFは飛ばす
                src.notes.append(f"サンプルメニューPDF「{sf_name}」を読めませんでした：{e}")
                continue
            if sm["menu"]:
                sm["name"] = sf_name
                menus.append(sm)
            else:
                src.notes.append(f"サンプルメニューPDF「{sf_name}」からカレンダー（日付ごとのメニュー）を読み取れませんでした")
        sample_menu = pick_sample_menu(pdf, menus)
        if not sample_files:
            src.notes.append("サンプルDMです。左の「サンプルメニュー（マスタ）」に店舗のサンプルメニュー（YDOPパンフ）を入れると、メニューも照合します")
        elif menus and not sample_menu:
            src.notes.append("サンプルメニュー（マスタ）が複数あり、この原稿の店舗に合うものを選べませんでした（ファイル名に店舗名を入れてください）")
    masters = {}
    for y, m in sorted({(d.year, d.month) for d in pdf.days if d.year}):
        masters.update(src.monthly(y, m))
    fax = src.faxdm()
    stores = src.stores() if pdf.individual else None
    findings, status = run_checks(pdf, masters, fax, cfg, stores, sample_menu)
    if sample_menu:
        src.notes.append(f"サンプルDMのため、メニューは月別マスタではなくサンプルメニュー（マスタ）「{sample_menu['name']}」"
                         f"（{sample_menu['page']}ページ目）と照合しました")
    notes = list(dict.fromkeys(src.notes))
    excel = write_report(pdf, findings, status, masters, notes)
    used = sorted({m.source for m in masters.values()}) + ([STORE_TAB] if stores else [])
    return {"name": name, "pdf": pdf, "findings": findings, "status": status, "notes": notes,
            "masters": used, "excel": excel, "error": None}


# ----------------------------------------------------------------------------
# 画面
# ----------------------------------------------------------------------------
SEV_ICON = {"高": "🔴 高", "中": "🟠 中", "低": "🟢 低", "情報": "🔵 情報"}


def _secrets() -> dict:
    try:
        return dict(st.secrets)
    except Exception:  # secrets.toml がない
        return {}


def show_result(r: dict):
    if r["error"]:
        st.error(f"読み取れませんでした：{r['error']}")
        return
    pdf, findings = r["pdf"], r["findings"]
    days = pdf.days
    st.caption(
        f"{'贅沢あり' if pdf.zeitaku else '贅沢なし'}版　｜　掲載日 {fmt_date(days[0].date)}〜{fmt_date(days[-1].date)}（{len(days)}日）"
        + (f"　｜　ファイル名の期間 {fmt_date(pdf.period[1])}〜{fmt_date(pdf.period[2])}" if pdf.period else "")
        + f"　｜　参照マスタ：{', '.join(r['masters']) or 'なし'}")
    if pdf.individual:
        stx = pdf.store
        st.info(f"個別原稿：{stx.get('name', '')}　｜　{stx.get('address', '')}　｜　TEL {stx.get('tel', '-')}　｜　FAX {stx.get('fax', '-')}"
                + "　｜　価格 " + "・".join(f"{k}{v}円" for k, v in pdf.prices.items())
                + ("　｜　QR " + " / ".join(u for u in pdf.qr_urls if not any(c in u for c in COMMON_QR)) if pdf.qr_urls else ""))
    for n in r["notes"] + pdf.warnings:
        st.warning(n)

    cols = st.columns(4)
    for c, sev in zip(cols, ["高", "中", "低", "情報"]):
        c.metric(SEV_ICON[sev], sum(1 for f in findings if f.severity == sev))

    st.markdown("**指摘一覧**")
    sel = st.multiselect("表示する重要度", ["高", "中", "低", "情報"], default=["高", "中", "低"],
                         key=f"sev_{r['name']}")
    rows = [{"重要度": SEV_ICON[f.severity], "項目": f.category, "日付": f.date, "曜日": f.weekday,
             "欄": f.item, "PDFの表記": f.pdf, "マスタの表記": f.master, "備考": f.note}
            for f in findings if f.severity in sel]
    if rows:
        st.dataframe(pd.DataFrame(rows), hide_index=True, use_container_width=True)
    else:
        st.success("指摘はありません")

    with st.expander("チェック項目ごとの結果", expanded=True):
        st.dataframe(pd.DataFrame([{"項目": k, "結果": ("✅ OK" if v[0] == "OK" else "⚠️ 要確認"),
                                    "詳細": v[1]} for k, v in sorted(r["status"].items())]),
                     hide_index=True, use_container_width=True)

    with st.expander("PDFから読み取った内容（読み取りが正しいかの確認用）"):
        rows = []
        for d in days:
            items = [it for it in d.items if not it[2]]
            row = {"日付": fmt_date(d.date), "曜日": d.weekday_char, "アイコン": d.icon_type or "",
                   "アイコン名": d.icon_name, "メイン": items[0][0] if items else "",
                   "サブメイン": items[1][0] if len(items) > 1 else ""}
            if pdf.zeitaku:
                row["贅沢弁当1"] = d.zeitaku[0][0] if d.zeitaku else ""
                row["贅沢弁当2"] = d.zeitaku[1][0] if len(d.zeitaku) > 1 else ""
            else:
                for k, lab in enumerate(["副菜1", "副菜2", "サラダ(デザート)"]):
                    row[lab] = d.sides[k] if k < len(d.sides) else ""
            row["ご飯マーク"] = ", ".join(d.rice_marks)
            rows.append(row)
        st.dataframe(pd.DataFrame(rows), hide_index=True, use_container_width=True)
        if pdf.ichioshi:
            st.markdown("**イチオシ**")
            st.dataframe(pd.DataFrame([{"日付": fmt_date(i.date), "曜日": i.weekday_char, "種別": i.type,
                                        "イベント名": i.event, "メニュー": i.menu, "一言コメント": i.comment}
                                       for i in pdf.ichioshi]), hide_index=True, use_container_width=True)

    base = r["name"].rsplit(".", 1)[0]
    st.download_button("📥 結果をExcelでダウンロード", r["excel"], file_name=f"校正結果_{base}.xlsx",
                       mime=XLSX_MIME, key=f"dl_{r['name']}")


def main():
    st.set_page_config(page_title="FAXDM 校正ツール", page_icon="🍱", layout="wide")
    st.title("🍱 FAXDM 校正ツール")
    st.caption("PDF原稿をマスタ（YYMM_やどかり／FaxDM訴求文）と照合します。マスタは各ファイルの一番左のシートを参照します。")

    sec = _secrets()
    has_sa = "gcp_service_account" in sec
    cfg = Config()

    with st.sidebar:
        st.header("マスタ")
        modes = ["スプレッドシートから読み込む", "ファイルをアップロード"]
        if has_sa:
            modes.insert(0, "Googleドライブから自動取得")
        mode = st.radio("取得方法", modes)
        if mode == "スプレッドシートから読み込む":
            months = sorted(MASTER_SHEETS)
            st.caption("PDFの掲載期間に合わせて、必要な月のマスタと FaxDM訴求文 を自動で読み込みます"
                       "（月をまたぐ場合は両方の月）。")
            st.caption("登録済み：" + (f"{months[0][:4]}〜{months[-1][:4]}" if months else "なし")
                       + "　／　FaxDM訴求文　／　店舗マスタ（個別原稿のとき）")
            st.caption("登録のない月（例：2701_やどかり）は、マスタのフォルダの中から同じ名前のシートを自動で探します。")
            extra = st.text_area("未登録の月のURL（1行に1つ）", height=90,
                                 placeholder="https://docs.google.com/spreadsheets/d/.../edit",
                                 help="MASTER_SHEETS に登録していない月だけ貼ってください。"
                                      "毎月使うなら app.py の MASTER_SHEETS に1行追加すると、貼らなくて済みます。")
            faxdm_url = sec.get("faxdm_sheet_id", FAXDM_SHEET_ID)
            provider = sheet_provider(MASTER_SHEETS, extra.splitlines(), faxdm_url, cfg.faxdm_name,
                                      sec.get("store_sheet_id", STORE_SHEET_ID),
                                      sec.get("drive_folder_id", DRIVE_FOLDER_ID))
            st.caption("※ シートの共有設定は「リンクを知っている全員」が「閲覧者」にしてください。")
            if st.button("🔄 マスタを今すぐ取り直す"):
                st.cache_data.clear()
                st.toast("次の校正で最新のマスタを取得します")
        elif mode == "ファイルをアップロード":
            files = st.file_uploader(
                "マスタ（.xlsx）", type=["xlsx"], accept_multiple_files=True,
                help="Googleスプレッドシートを「ファイル → ダウンロード → Microsoft Excel」で保存したもの。"
                     "例：2610_やどかり.xlsx、2611_やどかり.xlsx、FaxDM訴求文.xlsx。"
                     "個別原稿のときは「住所TELFAX・その他」シートのあるファイルも入れてください")
            provider = upload_provider({f.name: f.getvalue() for f in files or []})
        else:
            folder = sec.get("drive_folder_id", DRIVE_FOLDER_ID)
            faxdm_id = sec.get("faxdm_sheet_id", FAXDM_SHEET_ID)
            provider = drive_provider(sec["gcp_service_account"], folder, faxdm_id, cfg.faxdm_name,
                                      sec.get("store_sheet_id", STORE_SHEET_ID))
            st.caption("最新のマスタを取得します（10分間は同じ内容を使い回します）。")
            if st.button("🔄 マスタを今すぐ取り直す"):
                st.cache_data.clear()
                st.toast("次の校正で最新のマスタを取得します")
        st.divider()
        st.subheader("サンプルメニュー（マスタ）")
        st.caption("新店舗用のサンプルDMを校正するときだけ使います。サンプルDMのメニューは月別マスタではなく、"
                   "ここに入れた店舗のサンプルメニュー（YDOPパンフ）を**正**として照合します。")
        sample_pdfs = st.file_uploader(
            "サンプルメニューのPDF", type=["pdf"], accept_multiple_files=True,
            help="例：YDOPパンフ_インパムキッチン_1209.pdf。ファイル名が「新店舗用_FAXDM①」のDMが対象です（②は通常どおり月別マスタと照合）。"
                 "複数の店舗をまとめて校正するときは、ファイル名に店舗名を入れてください（DMと自動で組み合わせます）")
        with st.expander("判定ルール"):
            st.markdown("**アイコンの色（ラベル列）**")
            for k, v in ICON_COLORS.items():
                st.markdown(f"<span style='background:#{k};padding:0 10px;border:1px solid #ccc'>&nbsp;</span> "
                            f"#{k} → {v}", unsafe_allow_html=True)
            st.markdown("**ご飯変更不可の日**：ラベルに " + "・".join(RICE_WORDS) + " を含む日")
            st.markdown("**重要度**：高＝誤りの可能性大／中＝要確認／低＝スペースや記号の細部／情報＝参考")

    pdfs = st.file_uploader("PDF原稿（複数可）", type=["pdf"], accept_multiple_files=True)
    if st.button("校正する", type="primary", disabled=not pdfs):
        src = MasterSource(provider, cfg)
        results = []
        with st.spinner("校正中…"):
            for f in pdfs:
                try:
                    results.append(run_one(f.name, f.getvalue(), src, cfg,
                                           [(sf.name, sf.getvalue()) for sf in sample_pdfs or []]))
                except Exception as e:
                    results.append({"name": f.name, "error": str(e)})
        st.session_state["results"] = results

    results = st.session_state.get("results")
    if results:
        tabs = st.tabs([r["name"] for r in results]) if len(results) > 1 else [st.container()]
        for t, r in zip(tabs, results):
            with t:
                if len(results) == 1:
                    st.subheader(r["name"])
                show_result(r)


main()