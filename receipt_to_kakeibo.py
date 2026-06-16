#!/usr/bin/env python
"""OCR receipt image and append one entry to kakeibo workbook."""

from __future__ import annotations

import argparse
import datetime as dt
import tempfile
import re
import shutil
import zipfile
import unicodedata
from pathlib import Path
from typing import Optional
from copy import copy

from openpyxl import load_workbook
from openpyxl.styles import Font
from openpyxl.styles.colors import Color
from PIL import Image, ImageOps
import pytesseract

CATEGORY_MAP = {
    "fixed": 3,
    "hobby": 4,
    "food": 5,
    "supplies": 6,
    "gas": 7,
    "other": 8,
    "income": 9,
}

CATEGORY_FOLDER_JA = {
    "fixed": "固定",
    "hobby": "趣味",
    "food": "食費",
    "supplies": "備品",
    "gas": "ガソリン",
    "other": "その他",
    "income": "収入",
}

APOLLO_ITEM_NAME = "出光アポロ"
TAKEDA_ITEM_NAME = "武田歯科"
AMAZON_ITEM_NAME = "Amazon"
IHERB_ITEM_NAME = "iHerb"
TAKEDA_GREEN_FONT = Font(color=Color(type="theme", theme=6))
MEDICAL_ITEM_KEYWORDS = ("医院", "病院", "内科", "外科", "整形外科", "歯科", "薬局", "クリニック")
AMAZON_HIGHLIGHT_COLOR = Color(type="theme", theme=9, tint=-0.249977111117893)
AMAZON_HIGHLIGHT_PRODUCTS = (
    "ビオレUVアクアリッチ",
    "VELUSひまし油300ml",
    "菊正宗日本酒の化粧水高保湿500ml",
    "青森ひば50ml国産ヒバひば油",
)
IHERB_HIGHLIGHT_PRODUCTS = (
    "ﾍﾞﾋﾞｰ＆ｷｯｽﾞ用ｼｬﾝﾌﾟｰ＆ﾎﾞﾃﾞｨｳｫｯｼｭ ｺｺﾅｯﾂｶﾓﾐｰﾙ 473ml",
    "ﾍﾞﾋﾞｰ＆ｷｯｽﾞ用ｺﾝﾃﾞｨｼｮﾅｰ＆ﾃﾞﾀﾝｸﾞﾗｰ ﾚﾓﾝﾗﾍﾞﾝﾀﾞｰ 473ml",
    "ﾘｷｯﾄﾞｺｺﾅｯﾂｵｲﾙ 473 ml",
    "ベビー＆キッズ用シャンプー＆ボディウォッシュ ココナッツカモミール 473ml",
    "ベビー＆キッズ用コンディショナー＆デタングラー レモンラベンダー 473ml",
    "リキッドココナッツオイル 473 ml",
)

PIZZA_MENU_PATTERNS = [
    ("2種類のチーズイタリアンソーセージ", ["2種チーズイタリアンソーセージ", "種チーズイタリアンソーセージ", "イタリアンソーセージ"]),
    ("イタリアンミックス", ["イタリアンミックス", "イタリアン", "タリアンミックス"]),
    ("ミックスマヨナーラ", ["ミックスマヨナーラ", "ミックスマヨナーラ", "ミックスマヨ", "マヨナーラ", "マヨナーラ"]),
    ("トマトマルゲリータ", ["トマトマルゲリータ", "トマトマルゲ", "トマトマル", "トマト"]),
    ("SPマルゲリータ", ["SPマルゲリータ", "SPマルゲ", "SPマルゲリー", "SPマルゲリ", "spマルゲリータ", "spマルゲ", "spマルゲリー", "spマルゲリ"]),
    ("マルゲリータ", ["マルゲリータ", "マルゲリータ", "マルゲ"]),
    ("テリヤキチキン", ["テリヤキチキン", "テリヤキ", "照リヤキ", "照焼"]),
    ("シーフード", ["シーフード", "シーフー", "シーフト"]),
    ("クワトロチーズ", ["クワトロ", "フォーチーズ", "ヨンシュチーズ"]),
    ("明太マヨ", ["明太マヨ", "メンタイマヨ", "明太"]),
    ("明太クリーム", ["明太クリーム", "明太クリー", "メンタイクリーム"]),
    ("アボカドトマト", ["アボカドトマト", "アボカド", "トマトクリーム", "アボカドトマトクリーム"]),
    ("チーズ&チーズ", ["チーズチーズ", "チーズ&チーズ", "チーズアンドチーズ"]),
    ("エビコーンマヨ", ["エビコーンマヨ", "海老コーンマヨ", "エビコーン", "コーンマヨ"]),
    ("ジェノベーゼ", ["ジェノベーゼ", "バジル"]),
    ("SPベーコンピザ", ["spベーコンピザ", "spベーコンビピザ", "spベーコン", "ベーコンピザ"]),
    ("ペパロニピザ", ["ペパロニピザ", "ペパローニピザ", "ペパロニビピザ", "ペパローニビピザ", "ペパロニ"]),
    ("ソーセージクリーム", ["ソーセージクリーム", "ソーゼージクリーム", "ソーセージ", "ソーゼージ"]),
]

AMAZON_PRODUCT_RULES = [
    ("足袋", "supplies", ["福山ゴム", "親方寅", "軽作業用布靴", "布靴"]),
    ("デーツ500g", "food", ["サイヤーデーツ", "デーツ", "500g", "種抜き"]),
    ("クラプロックス CS12460", "supplies", ["クラプロックス", "cs12460", "歯ブラシ", "cs124"]),
    ("アパガードプレミオエクストラミント105g", "supplies", ["アパガード", "プレミオ", "エクストラミント", "105g"]),
    ("ビオレUVアクアリッチ", "supplies", ["ビオレ", "uv", "アクアリッチ"]),
    ("ノーズミント", "supplies", ["nosemint", "ノーズミント"]),
    ("VELUSひまし油300ml", "supplies", ["velus", "ひまし油", "300ml", "キャスターオイル"]),
    ("天然水500ml×24本", "food", ["天然水", "ラベルレス", "500ml", "24"]),
    ("菊正宗日本酒の化粧水高保湿500ml", "supplies", ["菊正宗", "化粧水", "高保湿", "500ml"]),
]

AMAZON_MIN_HITS_BY_NAME = {
    "足袋": 2,
    "デーツ500g": 2,
    "クラプロックス CS12460": 2,
    "アパガードプレミオエクストラミント105g": 2,
    "ビオレUVアクアリッチ": 2,
    "ノーズミント": 1,
    "VELUSひまし油300ml": 2,
    "天然水500ml×24本": 3,
    "菊正宗日本酒の化粧水高保湿500ml": 2,
}

IHERB_PRODUCT_RULES = [
    ("オーガニックヘリテージフレーク", "food", ["nature'spath", "ヘリテー", "フレーク"]),
    ("オーガニック果汁コーンフレーク", "food", ["nature'spath", "果汁", "コーンフ"]),
    ("オプティマムパワー", "food", ["nature'spath", "optimum", "パワー"]),
    ("オーガニックハニーコーンフレーク", "food", ["nature'spath", "ハニー", "コーンフ"]),
    ("ﾘｷｯﾄﾞｺｺﾅｯﾂｵｲﾙ 473 ml", "food", ["nowfoods", "liquidcoconutoil", "ココナッツオイル", "473ml"]),
    (
        "Lucini ﾌﾟﾚﾐｱﾑｾﾚｸﾄ ｵｰｶﾞﾆｯｸｴｷｽﾄﾗﾊﾞｰｼﾞﾝ ｵﾘｰﾌﾞｵｲﾙ 500ml",
        "food",
        ["lucini", "オリーブオ", "500ml", "16.9", "液量オンス"],
    ),
    ("バジャー日焼け止めスティック", "supplies", ["badger", "日焼け", "スティッ"]),
    ("亜鉛ロゼンジ", "supplies", ["nature'sway", "亜鉛", "ロゼンジ"]),
    ("ベビー＆キッズ用コンディショナー＆デタングラー レモンラベンダー 473ml", "supplies", ["alaffia", "コンディショ", "デタング", "レモン", "ラベンダー"]),
    ("シエラビーズリップバーム", "supplies", ["sierrabees", "リップ", "バーム"]),
    ("ﾍﾞﾋﾞｰ＆ｷｯｽﾞ用ｼｬﾝﾌﾟｰ＆ﾎﾞﾃﾞｨｳｫｯｼｭ ｺｺﾅｯﾂｶﾓﾐｰﾙ 473ml", "supplies", ["alaffia", "子ども", "ボディ", "ウォッシュ", "ココナッツ", "カモミール"]),
]

IHERB_HALF_WIDTH_NOTE_REWRITE = {
    "ベビー＆キッズ用シャンプー＆ボディウォッシュ ココナッツカモミール 473ml": "ﾍﾞﾋﾞｰ＆ｷｯｽﾞ用ｼｬﾝﾌﾟｰ＆ﾎﾞﾃﾞｨｳｫｯｼｭ ｺｺﾅｯﾂｶﾓﾐｰﾙ 473ml",
    "ベビー＆キッズ用コンディショナー＆デタングラー レモンラベンダー 473ml": "ﾍﾞﾋﾞｰ＆ｷｯｽﾞ用ｺﾝﾃﾞｨｼｮﾅｰ＆ﾃﾞﾀﾝｸﾞﾗｰ ﾚﾓﾝﾗﾍﾞﾝﾀﾞｰ 473ml",
    "リキッドココナッツオイル 473 ml": "ﾘｷｯﾄﾞｺｺﾅｯﾂｵｲﾙ 473 ml",
    "バジャー日焼け止めスティック": "ﾊﾞｼﾞｬｰ日焼け止めｽﾃｨｯｸ",
    "亜鉛ロゼンジ": "亜鉛ﾛｾﾞﾝｼﾞ",
    "シエラビーズリップバーム": "ｼｴﾗﾋﾞｰｽﾞﾘｯﾌﾟﾊﾞｰﾑ",
}

IHERB_MIN_HITS_BY_NAME = {
    "ﾘｷｯﾄﾞｺｺﾅｯﾂｵｲﾙ 473 ml": 2,
    "Lucini ﾌﾟﾚﾐｱﾑｾﾚｸﾄ ｵｰｶﾞﾆｯｸｴｷｽﾄﾗﾊﾞｰｼﾞﾝ ｵﾘｰﾌﾞｵｲﾙ 500ml": 2,
    "ベビー＆キッズ用コンディショナー＆デタングラー レモンラベンダー 473ml": 2,
    "ﾍﾞﾋﾞｰ＆ｷｯｽﾞ用ｼｬﾝﾌﾟｰ＆ﾎﾞﾃﾞｨｳｫｯｼｭ ｺｺﾅｯﾂｶﾓﾐｰﾙ 473ml": 3,
}

DEFAULT_TESSERACT = Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe")
LOCAL_TESSDATA = Path(__file__).resolve().parent / "tessdata"


def normalize_text(text: str) -> str:
    return re.sub(r"\s+", "", text).lower()


def normalize_match_text(text: str) -> str:
    s = unicodedata.normalize("NFKC", str(text or ""))
    s = s.replace("＆", "&").replace("・", "").replace(" ", "")
    return s.lower()


def normalize_digit_text(text: str) -> str:
    trans = str.maketrans("①②③④⑤⑥⑦⑧⑨⓪０１２３４５６７８９", "12345678900123456789")
    out = text.translate(trans)
    circled = {
        "⑩": "10",
        "⑪": "11",
        "⑫": "12",
        "⑬": "13",
        "⑭": "14",
        "⑮": "15",
        "⑯": "16",
        "⑰": "17",
        "⑱": "18",
        "⑲": "19",
        "⑳": "20",
    }
    for k, v in circled.items():
        out = out.replace(k, v)
    return out


def detect_store(text: str) -> Optional[str]:
    n = normalize_text(normalize_digit_text(text))
    digits = re.sub(r"\D", "", normalize_digit_text(text))

    score = 0
    if (
        "ピザカルボ" in text
        or "ピザカルがボ" in text
        or "ビザカルボ" in text
        or "ピザカルボ" in n
        or "ピザカルがボ" in n
        or "ビザカルボ" in n
        or ("pizza" in n and "calvo" in n)
        or "カルボ" in n
    ):
        score += 3
    if "539000101" in digits:
        score += 2
    if "0235351335" in digits:
        score += 2
    if "鶴岡" in text or "鶴岡" in n:
        score += 1
    if "美咲町" in text or "美咲町" in n:
        score += 1
    if "マイセルフ" in text or "マイセルフ" in n:
        score += 1

    if score >= 3:
        return "pizza_calvo"

    # OCR崩れ対策: 店名が欠けても、ピザカルボ特有のレシート語を複合判定する
    pizza_weak = 0
    if "軽減税率" in text or "軽減税率" in n:
        pizza_weak += 1
    if "お預り" in text or "お預り" in n:
        pizza_weak += 1
    if "おつり" in text or "おつり" in n:
        pizza_weak += 1
    if "受付番号" in text or "受付番号" in n:
        pizza_weak += 1
    if "点数" in text or "点数" in n:
        pizza_weak += 1
    if "pos:001" in n or "pos001" in n:
        pizza_weak += 1
    if "023535" in digits or "53900010" in digits:
        pizza_weak += 1
    if (
        "wチーズ" in n
        or "チーズ" in text
        or "ピザ" in text
        or "マヨ" in text
    ):
        pizza_weak += 1
    if pizza_weak >= 4:
        return "pizza_calvo"

    apollo_score = 0
    if "apollo" in n or "apollostation" in n:
        apollo_score += 2
    if "東日本エネルギー" in text or "東日本エネルギー" in n:
        apollo_score += 2
    if "出光" in text or "出光" in n:
        apollo_score += 1
    if "0235641926" in digits:
        apollo_score += 1
    if "鶴岡" in text or "鶴岡" in n:
        apollo_score += 1
    if "ss" in n:
        apollo_score += 1

    if apollo_score >= 3:
        return "apollo_station"

    amazon_score = 0
    if "注文番号" in text or "注文番号" in n:
        amazon_score += 2
    if "注文内容の表示と変更" in text or "注文内容の表示と変更" in n:
        amazon_score += 2
    if "配送状況を確認" in text or "配送状況を確認" in n:
        amazon_score += 2
    if "明日到着予定" in text or "明日到着予定" in n or "お届け予定" in text or "お届け予定" in n:
        amazon_score += 1
    if ("お届け" in text and "合計" in text) or ("お届け" in n and "合計" in n):
        amazon_score += 2
    if "数量" in text or "数量" in n:
        amazon_score += 1
    if "アカウントサービス" in text or "amazon" in n:
        amazon_score += 1
    if amazon_score >= 3:
        return "amazon_order"

    iherb_score = 0
    if "ご注文" in text or "ご注文" in n:
        iherb_score += 2
    if "注文合計" in text or "注文合計" in n:
        iherb_score += 2
    if "値引き" in text or "値引き" in n:
        iherb_score += 1
    if "関税" in text or "関税" in n:
        iherb_score += 1
    if "配送料" in text or "配送料" in n:
        iherb_score += 1
    if "注文の詳細" in text or "注文の詳細" in n:
        iherb_score += 1
    if iherb_score >= 4:
        return "iherb_order"

    takeda_score = 0
    if "歯科" in text or "歯科" in n:
        takeda_score += 2
    if "領収証" in text or "領収証" in n:
        takeda_score += 1
    if "0235250780" in digits:
        takeda_score += 2
    if "患者番号" in text or "患者番号" in n:
        takeda_score += 1
    if "茅原町" in text or "茅原町" in n:
        takeda_score += 1
    if takeda_score >= 3:
        return "takeda_dental"
    return None


def store_label(store: Optional[str]) -> str:
    if store == "pizza_calvo":
        return "ピザカルボ"
    if store == "apollo_station":
        return "apollostation"
    if store == "takeda_dental":
        return "武田歯科"
    if store == "amazon_order":
        return "Amazon"
    if store == "iherb_order":
        return "iHerb"
    return "不明店舗"


def guess_amount_for_iherb(text: str) -> Optional[int]:
    cleaned = normalize_digit_text(text)
    lines = [re.sub(r"\s+", "", line) for line in cleaned.splitlines() if line.strip()]

    def nums(line: str) -> list[int]:
        vals: list[int] = []
        for a, b in re.findall(r"(?<!\d)(\d{1,2})[.,](\d{3})(?!\d)", line):
            vals.append(int(a + b))
        for n in re.findall(r"(?<!\d)(\d{3,6})(?!\d)", line):
            vals.append(int(n))
        return [v for v in vals if 100 <= v <= 50000]

    def num_last(line: str) -> Optional[int]:
        c = nums(line)
        return c[-1] if c else None

    def maybe_fix_missing_thousands(v: int, all_set: set[int], has_shipping: bool) -> int:
        """OCRで先頭の1が欠ける(1772 -> 772)ケースの補正。"""
        if v >= 1000:
            return v
        candidate = v + 1000
        # 送料あり注文は 1000円未満になりにくいので補正を許可
        if candidate in all_set:
            return candidate
        if has_shipping and 1000 <= candidate <= 50000:
            return candidate
        return v

    all_vals: list[int] = []
    for line in lines:
        all_vals.extend(nums(line))
    all_vals = [v for v in all_vals if 100 <= v <= 50000]
    all_set = set(all_vals)
    has_shipping = any("配送料" in line for line in lines)

    # 最優先: 注文合計。改行で金額が次行に落ちるケースも拾う。
    for i, line in enumerate(lines):
        if "注文合計" in line or ("注文" in line and "合計" in line):
            v = num_last(line)
            if v is not None:
                fixed = maybe_fix_missing_thousands(v, all_set, has_shipping)
                if fixed >= 1000:
                    return fixed
            for j in (i + 1, i + 2):
                if j < len(lines):
                    v2 = num_last(lines[j])
                    if v2 is not None:
                        fixed2 = maybe_fix_missing_thousands(v2, all_set, has_shipping)
                        if fixed2 >= 1000:
                            return fixed2

    # 次点: 「合計」系ラベル（小計/税系は除外）
    for i, line in enumerate(lines):
        if "合計" in line and "小計" not in line and "税" not in line:
            v = num_last(line)
            if v is not None:
                fixed = maybe_fix_missing_thousands(v, all_set, has_shipping)
                if fixed >= 1000:
                    return fixed
            for j in (i + 1, i + 2):
                if j < len(lines):
                    v2 = num_last(lines[j])
                    if v2 is not None:
                        fixed2 = maybe_fix_missing_thousands(v2, all_set, has_shipping)
                        if fixed2 >= 1000:
                            return fixed2

    subtotal = None
    discount = 0
    shipping = 0
    tax = 0
    for line in lines:
        if "小計" in line:
            v = num_last(line)
            if v is not None:
                subtotal = v
        elif "値引き" in line:
            v = num_last(line)
            if v is not None:
                discount = v
        elif "配送料" in line:
            v = num_last(line)
            if v is not None:
                shipping = v
        elif "関税" in line or "税金" in line:
            v = num_last(line)
            if v is not None:
                tax = v

    if subtotal is not None:
        # 画面によって小計の意味が2種類あるため両方を候補にする:
        # - 値引き適用後小計 + 配送料 + 税
        # - 値引き適用前小計 - 値引き + 配送料 + 税
        calc_after_discount = subtotal + shipping + tax
        calc_before_discount = subtotal - discount + shipping + tax
        candidates = [calc_after_discount, calc_before_discount]
        for c in candidates:
            if 100 <= c <= 50000 and c in all_set:
                return c
        for c in candidates:
            c_fixed = maybe_fix_missing_thousands(c, all_set, has_shipping)
            if 1000 <= c_fixed <= 50000:
                return c_fixed

    # fallback: ご注文系画像は価格と合計が並ぶので後半の値を採る
    if all_vals:
        # 桁落ち誤読(790等)より4桁以上を優先。なければ最大値。
        hi = sorted({v for v in all_vals if 1000 <= v <= 50000})
        if hi:
            return hi[-1]
        lo = sorted(set(all_vals))[-1]
        return maybe_fix_missing_thousands(lo, all_set, has_shipping)
    return None


def guess_iherb_note(text: str) -> str:
    cleaned = normalize_digit_text(text)
    lines = [re.sub(r"\s+", "", line) for line in cleaned.splitlines() if line.strip()]
    joined = "".join(lines).lower()

    category_rank = {"food": 0, "supplies": 1, "hobby": 2, "other": 9}
    hits: list[tuple[int, int, str]] = []
    for canonical, cat, keywords in IHERB_PRODUCT_RULES:
        matched_count = 0
        pos = 10**9
        for k in keywords:
            idx = joined.find(k.lower())
            if idx >= 0:
                matched_count += 1
                if idx < pos:
                    pos = idx
        needed = IHERB_MIN_HITS_BY_NAME.get(canonical, 2)
        if matched_count >= needed:
            hits.append((category_rank.get(cat, 9), pos, canonical))

    if hits:
        hits.sort(key=lambda x: (x[0], x[1]))
        ordered = [name for _, __, name in hits]
        unique_ordered = list(dict.fromkeys(ordered))
        # 指定商品の表記ゆれを防ぐため、該当品は常に半角固定で出力する。
        unique_ordered = [IHERB_HALF_WIDTH_NOTE_REWRITE.get(name, name) for name in unique_ordered]
        return "、".join(unique_ordered)
    return ""


def guess_amount_for_amazon(text: str) -> Optional[int]:
    cleaned = normalize_digit_text(text)
    lines = [line.strip() for line in cleaned.splitlines() if line.strip()]

    def nums(line: str) -> list[int]:
        out: list[int] = []
        grouped = [int(a + b) for a, b in re.findall(r"(?<!\d)(\d{1,2})[.,](\d{3})(?!\d)", line)]
        grouped = [v for v in grouped if 100 <= v <= 200000]
        if grouped:
            return grouped
        for n in re.findall(r"(?<!\d)(\d{3,6})(?!\d)", line):
            out.append(int(n))
        return [v for v in out if 100 <= v <= 200000]

    # 合計行最優先
    for line in lines:
        compact = re.sub(r"\s+", "", line)
        if "合計" in compact or "ご請求額" in compact or "注文合計" in compact:
            c = nums(compact)
            if c:
                return c[-1]

    # fallback: 単一商品の配送状況スクショで合計ラベルが崩れた場合。
    # 価格候補が2個以上あるときは、割引後を想定して最小値を採用。
    values: list[int] = []
    for line in lines:
        values.extend(nums(re.sub(r"\s+", "", line)))
    values = [v for v in values if 100 <= v <= 30000]
    if values:
        uniq = sorted(set(values))
        if len(uniq) >= 2:
            return min(uniq)
        return uniq[0]
    # 安全側: 合計行が取れない場合は未検出扱い（注文番号などの誤読防止）
    return None


def guess_amazon_note(text: str) -> str:
    cleaned = normalize_digit_text(text)
    lines = [re.sub(r"\s+", "", line) for line in cleaned.splitlines() if line.strip()]
    joined = "".join(lines).lower()

    # 辞書ベースで複数商品を抽出し、
    # 家計簿優先順（趣味→食費→備品）で連結する。
    category_rank = {"food": 0, "supplies": 1, "hobby": 2, "other": 9}
    hits: list[tuple[int, int, str]] = []
    for canonical, cat, keywords in AMAZON_PRODUCT_RULES:
        matched_count = 0
        pos = 10**9
        for k in keywords:
            idx = joined.find(k.lower())
            if idx >= 0:
                matched_count += 1
                if idx < pos:
                    pos = idx
        needed = AMAZON_MIN_HITS_BY_NAME.get(canonical, 2)
        if matched_count >= needed:
            hits.append((category_rank.get(cat, 9), pos, canonical))

    if hits:
        hits.sort(key=lambda x: (x[0], x[1]))
        ordered = [name for _, __, name in hits]
        unique_ordered = list(dict.fromkeys(ordered))
        return "、".join(unique_ordered)

    skip_words = [
        "注文番号", "注文内容", "表示", "変更", "数量", "合計", "ご請求額", "注文合計",
        "お届け", "アカウントサービス", "注文履歴", "注文の詳細", "配送", "支払い", "領収書",
    ]
    best = ""
    for line in lines:
        if any(w in line for w in skip_words):
            continue
        if re.search(r"\d{3}-\d{7}-\d{7}", line):
            continue
        if re.search(r"^[¥￥\\?\d,\.]+$", line):
            continue
        if len(line) < 5:
            continue
        if ("アパガード" in line or "ミント" in line or "g" in line.lower() or "歯" in line):
            if len(line) > len(best):
                best = line
    if best:
        noisy_markers = ["謀", "談", "罹", "閻", "鬱", "圃", "訣"]
        if any(m in best for m in noisy_markers):
            return ""
        return best
    return ""


def guess_payment_method(text: str) -> str:
    n = normalize_text(text)
    if "クレジット" in text or "credit" in n:
        return "クレジット"
    if "現金" in text or "cash" in n:
        return "現金"
    if "paypay" in n:
        return "PayPay"
    return "不明"


def guess_note(text: str, store: Optional[str]) -> str:
    return f"{store_label(store)}/{guess_payment_method(text)}"


def resolve_lang_and_tessdata_args(tesseract_path: Path) -> tuple[str, str]:
    tessdata_default = tesseract_path.parent / "tessdata"
    jpn_in_default = (tessdata_default / "jpn.traineddata").exists()
    jpn_in_local = (LOCAL_TESSDATA / "jpn.traineddata").exists()

    if jpn_in_default:
        return "jpn+eng", ""
    if jpn_in_local:
        tess_dir = str(LOCAL_TESSDATA).replace("\\", "/")
        return "jpn+eng", f"--tessdata-dir {tess_dir}"
    return "eng", ""


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Read receipt image by OCR and append one row to kakeibo workbook."
    )
    parser.add_argument("--image", help="Receipt image path")
    parser.add_argument("--image-dir", help="Input folder path containing receipt images")
    parser.add_argument("--done-dir", help="Move successful images to this folder (default: <image-dir>/done)")
    parser.add_argument("--ext", default="jpg,jpeg,png", help="Target extensions for --image-dir mode")
    parser.add_argument(
        "--batch-size",
        type=int,
        default=0,
        help="Maximum number of images to process in --image-dir mode (0: all)",
    )
    parser.add_argument(
        "--skip-archive",
        action="store_true",
        help="Skip rebuilding yearly zip archives after batch processing",
    )
    parser.add_argument("--auto-crop", action="store_true", help="Auto-trim receipt margins before OCR")
    parser.add_argument("--crop-margin", type=int, default=8, help="Margin for auto-crop (default: 8)")
    parser.add_argument("--file", required=True, help="Target .xlsx path")
    parser.add_argument("--sheet", help="Sheet name like R8.4")
    parser.add_argument("--category", choices=list(CATEGORY_MAP.keys()))
    parser.add_argument("--tesseract", help="Path to tesseract.exe")
    parser.add_argument("--backup", action="store_true", help="Create backup before save")
    parser.add_argument(
        "--auto-store",
        action="store_true",
        help="For known store receipts, auto-fill and save without manual typing",
    )
    parser.add_argument(
        "--non-interactive",
        action="store_true",
        help="Do not prompt; exit when auto-fill conditions are not met",
    )
    return parser.parse_args()


def prepare_image_for_ocr(image_path: Path, args: argparse.Namespace) -> tuple[Path, Optional[Path]]:
    """
    必要ならレシート余白を自動トリミングした一時画像を返す。
    戻り値: (OCRに使う画像パス, 後で削除する一時パス)
    """
    if not getattr(args, "auto_crop", False):
        return image_path, None
    try:
        import receipt_auto_crop as rac  # local script
        image = rac.imread_unicode(image_path)
        if image is None:
            return image_path, None
        cropped = rac.process_image(image=image, use_deskew=True, margin=max(0, int(args.crop_margin)))
        tmp = Path(tempfile.gettempdir()) / f"ocr_crop_{dt.datetime.now().strftime('%Y%m%d_%H%M%S_%f')}.jpg"
        if rac.imwrite_unicode(tmp, cropped):
            return tmp, tmp
        return image_path, None
    except Exception:
        return image_path, None


def ask(prompt: str, default: Optional[str] = None) -> str:
    suffix = f" [{default}]" if default else ""
    value = input(f"{prompt}{suffix}: ").strip()
    if value:
        return value
    return default or ""


def ask_int(prompt: str, default: Optional[int] = None) -> int:
    d = str(default) if default is not None else None
    while True:
        raw = ask(prompt, d)
        try:
            return int(raw)
        except ValueError:
            print("数字で入力してください。")


def ask_date(prompt: str, default: Optional[str] = None) -> str:
    while True:
        raw = ask(prompt, default)
        normalized = normalize_date_text(raw)
        if normalized is not None:
            return normalized
        print("日付は 6.1 のように 月.日 で入力してください。")


def ask_yes_no(prompt: str, default_yes: bool = False) -> bool:
    d = "y" if default_yes else "n"
    while True:
        raw = ask(prompt, d).lower()
        if raw in ("y", "yes"):
            return True
        if raw in ("n", "no"):
            return False
        print("y か n を入力してください。")


def preprocess_image(path: Path) -> Image.Image:
    img = Image.open(path)
    gray = ImageOps.grayscale(img)
    gray = ImageOps.autocontrast(gray)
    # Simple binarization to improve OCR
    bw = gray.point(lambda p: 255 if p > 150 else 0)
    return bw


def ocr_text(image_path: Path, tesseract_path: Path) -> str:
    pytesseract.pytesseract.tesseract_cmd = str(tesseract_path)
    image = preprocess_image(image_path)
    lang, tessdata_args = resolve_lang_and_tessdata_args(tesseract_path)
    config = f"{tessdata_args} --psm 6".strip()
    return pytesseract.image_to_string(image, lang=lang, config=config)


def ocr_text_for_menu_lines(image_path: Path, tesseract_path: Path) -> str:
    """Run a second OCR pass focused on the item area to improve pizza-name extraction."""
    pytesseract.pytesseract.tesseract_cmd = str(tesseract_path)
    img = Image.open(image_path)
    w, h = img.size
    # Empirical crop area where item names appear on this receipt layout.
    crop = img.crop((int(w * 0.06), int(h * 0.30), int(w * 0.90), int(h * 0.58)))
    gray = ImageOps.autocontrast(ImageOps.grayscale(crop))
    upscaled = gray.resize((gray.width * 2, gray.height * 2))
    lang, tessdata_args = resolve_lang_and_tessdata_args(tesseract_path)
    config = f"{tessdata_args} --psm 6".strip()
    return pytesseract.image_to_string(upscaled, lang=lang, config=config)


def ocr_text_raw_full(image_path: Path, tesseract_path: Path) -> str:
    """OCR on original image without binarization for better Japanese menu text."""
    pytesseract.pytesseract.tesseract_cmd = str(tesseract_path)
    lang, tessdata_args = resolve_lang_and_tessdata_args(tesseract_path)
    config = f"{tessdata_args} --psm 6".strip()
    return pytesseract.image_to_string(Image.open(image_path), lang=lang, config=config)


def ocr_text_for_apollo_date(image_path: Path, tesseract_path: Path) -> str:
    """
    apolloレシートの日付欄だけを狙ってOCRする。
    中央〜右上あたりの領域を切り出して複数前処理で読む。
    """
    pytesseract.pytesseract.tesseract_cmd = str(tesseract_path)
    img = Image.open(image_path)
    w, h = img.size
    # 日付(YYYY年M月D日)が出やすいエリア（登録番号〜売上付近）
    crop = img.crop((int(w * 0.34), int(h * 0.34), int(w * 0.95), int(h * 0.62)))

    lang, tessdata_args = resolve_lang_and_tessdata_args(tesseract_path)
    base = f"{tessdata_args} --psm 6".strip()
    variants = [
        crop,
        ImageOps.grayscale(crop),
        ImageOps.autocontrast(ImageOps.grayscale(crop)),
    ]

    parts: list[str] = []
    for v in variants:
        try:
            txt = pytesseract.image_to_string(v, lang=lang, config=base)
            if txt:
                parts.append(txt)
        except Exception:
            continue
    return "\n".join(parts)


def guess_date(text: str) -> str:
    # support 2026/04/09, 4/9, 4.9
    patterns = [
        r"(20\d{2})[\./-](\d{1,2})[\./-](\d{1,2})",
        r"\b(\d{1,2})[\./-](\d{1,2})\b",
    ]
    for pat in patterns:
        m = re.search(pat, text)
        if not m:
            continue
        if len(m.groups()) == 3:
            month = int(m.group(2))
            day = int(m.group(3))
        else:
            month = int(m.group(1))
            day = int(m.group(2))
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{month}.{day}"
    today = dt.date.today()
    return f"{today.month}.{today.day}"


def guess_date_for_apollo(text: str) -> str:
    """
    出光アポロ向け日付抽出。
    「2026年 4月11日」など和文日付を最優先し、
    読み取りノイズを吸収して月日を返す。
    """
    cleaned = normalize_digit_text(text)
    compact = re.sub(r"\s+", "", cleaned)

    # 例: 2026年4月11日 / 2026年4月11B / 2026年4月11臼
    m = re.search(r"(20\d{2})年(\d{1,2})月(\d{1,2})[日B臼]?", compact)
    if m:
        month = int(m.group(2))
        day = int(m.group(3))
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{month}.{day}"

    # 年なし fallback: 4月11日
    m2 = re.search(r"(\d{1,2})月(\d{1,2})[日B臼]?", compact)
    if m2:
        month = int(m2.group(1))
        day = int(m2.group(2))
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{month}.{day}"

    return guess_date(text)


def guess_date_for_takeda(text: str) -> str:
    """
    武田歯科向け日付抽出。
    例: 令和8年5月7日 / 2026年5月7日 / 5月7日
    """
    cleaned = normalize_digit_text(text)
    compact = re.sub(r"\s+", "", cleaned)

    m = re.search(r"令和\d{1,2}年(\d{1,2})月(\d{1,2})[日B臼]?", compact)
    if m:
        month = int(m.group(1))
        day = int(m.group(2))
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{month}.{day}"

    m = re.search(r"(20\d{2})年(\d{1,2})月(\d{1,2})[日B臼]?", compact)
    if m:
        month = int(m.group(2))
        day = int(m.group(3))
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{month}.{day}"

    m = re.search(r"(\d{1,2})月(\d{1,2})[日B臼]?", compact)
    if m:
        month = int(m.group(1))
        day = int(m.group(2))
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{month}.{day}"

    return guess_date(text)


def guess_date_for_pizza_calvo(text: str) -> str:
    """
    ピザカルボ向け日付抽出。
    住所の「3-12」を誤って日付と判定しないよう、
    年月日表記を最優先で取得する。
    """
    cleaned = normalize_digit_text(text)
    compact = re.sub(r"\s+", "", cleaned)

    # 例: 2026年4月2日
    m = re.search(r"(20\d{2})年(\d{1,2})月(\d{1,2})[日B臼]?", compact)
    if m:
        month = int(m.group(2))
        day = int(m.group(3))
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{month}.{day}"

    # 例: 2026/04/02
    m = re.search(r"(20\d{2})[./-](\d{1,2})[./-](\d{1,2})", compact)
    if m:
        month = int(m.group(2))
        day = int(m.group(3))
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{month}.{day}"

    # 年なし表記 fallback: 4月2日
    m = re.search(r"(\d{1,2})月(\d{1,2})[日B臼]?", compact)
    if m:
        month = int(m.group(1))
        day = int(m.group(2))
        if 1 <= month <= 12 and 1 <= day <= 31:
            return f"{month}.{day}"

    return guess_date(text)


def guess_amount(text: str) -> Optional[int]:
    cleaned = text.replace(",", "")
    candidates: list[int] = []

    # prioritize lines containing total-like words
    key_lines = []
    for line in cleaned.splitlines():
        s = line.strip().lower()
        if any(k in s for k in ["合計", "税込", "計", "total", "現計", "お買上"]):
            key_lines.append(line)

    for line in key_lines + cleaned.splitlines():
        for m in re.finditer(r"(?<!\d)(\d{2,7})(?!\d)", line):
            v = int(m.group(1))
            if 50 <= v <= 500000:
                candidates.append(v)

    if not candidates:
        return None

    # choose last significant value from total-like lines if possible
    for line in reversed(key_lines):
        nums = [int(x) for x in re.findall(r"(?<!\d)(\d{2,7})(?!\d)", line)]
        nums = [n for n in nums if 50 <= n <= 500000]
        if nums:
            return nums[-1]

    return max(candidates)


def guess_amount_for_pizza_calvo(text: str) -> Optional[int]:
    cleaned = normalize_digit_text(text).replace(",", "")
    lines = [line.strip() for line in cleaned.splitlines() if line.strip()]

    def extract_numbers(s: str) -> list[int]:
        vals: list[int] = []
        # 1,051 / 1.051 style
        for a, b in re.findall(r"(?<!\d)(\d{1,2})[.,](\d{3})(?!\d)", s):
            vals.append(int(a + b))
        # plain integers
        for x in re.findall(r"(?<!\d)(\d{2,6})(?!\d)", s):
            vals.append(int(x))
        return vals

    # 小計と値引が読める場合は、合計行の桁落ちOCRより安全に値引後金額を出せる。
    subtotal: Optional[int] = None
    discount: Optional[int] = None
    for line in lines:
        if ("小" in line and "計" in line) and subtotal is None:
            nums = [n for n in extract_numbers(line) if 100 <= n <= 5000]
            if nums:
                subtotal = nums[-1]
        if ("値" in line and "引" in line):
            nums = [n for n in extract_numbers(line) if 1 <= n <= 500]
            if nums:
                d = nums[-1]
                discount = d if (discount is None or d > discount) else discount
    if subtotal is not None and discount is not None and 1 <= discount <= 300:
        adjusted = subtotal - discount
        if 100 <= adjusted <= 5000:
            return adjusted

    # まず合計/お預り/クレジット行を最優先で採用（値引後の最終金額を狙う）
    priority_words = ["合計", "お預り", "クレジット", "現計"]
    for line in lines:
        if any(word in line for word in priority_words):
            nums = [n for n in extract_numbers(line) if 50 <= n <= 5000]
            if nums:
                return nums[-1]

    # 小計と値引が読める場合は、値引後金額も候補にする（例: 1,879 - 50 = 1,829）。
    subtotal = None
    discount = None
    for line in lines:
        if ("小" in line and "計" in line) and subtotal is None:
            nums = [n for n in extract_numbers(line) if 100 <= n <= 5000]
            if nums:
                subtotal = nums[-1]
        if ("値" in line and "引" in line):
            nums = [n for n in extract_numbers(line) if 1 <= n <= 500]
            if nums:
                d = nums[-1]
                discount = d if (discount is None or d > discount) else discount
    if subtotal is not None and discount is not None and 1 <= discount <= 300:
        adjusted = subtotal - discount
        if 100 <= adjusted <= 5000:
            return adjusted

    # 暗い写真などで「合計 1,008」が消え、subtotal(1,058)と50円値引きだけ残ることがある。
    # 50が複数回見えて、4桁候補が1個だけなら最終金額として -50 を試す。
    flat_values = [n for line in lines for n in extract_numbers(line) if 1 <= n <= 5000]
    grouped_core = sorted({v for v in flat_values if 900 <= v <= 3000 and v != 50})
    count_50 = sum(1 for v in flat_values if v == 50)
    if len(grouped_core) == 1 and count_50 >= 2:
        adjusted = grouped_core[0] - 50
        if 100 <= adjusted <= 5000:
            return adjusted
    if len(grouped_core) == 2 and count_50 >= 2:
        low, high = grouped_core[0], grouped_core[-1]
        # 例: 980(商品) と 1058(小計) が見えて、合計1008だけ消えているケース
        if 0 <= (high - low) <= 120:
            adjusted = high - 50
            if 100 <= adjusted <= 5000:
                return adjusted

    # 連結/崩れOCR対策: 1,829 のような3桁区切り数値は最終金額が複数回出ることが多い。
    grouped_values: list[int] = []
    for line in lines:
        for a, b in re.findall(r"(?<!\d)(\d{1,2})[.,](\d{3})(?!\d)", line):
            v = int(a + b)
            if 300 <= v <= 5000:
                grouped_values.append(v)
    if grouped_values:
        freq: dict[int, int] = {}
        for v in grouped_values:
            freq[v] = freq.get(v, 0) + 1
        best_count = max(freq.values())
        best_values = [v for v, c in freq.items() if c == best_count]
        # 同頻度なら小さい方（値引後）を優先
        return min(best_values)

    # Context-aware pick for 1,051 / 1.051 style totals in noisy OCR.
    menu_words = ["ミックス", "マルゲ", "テリヤキ", "シーフ", "チーズ", "ピザ", "イタリアン"]
    sep_candidates: list[tuple[int, int, str]] = []
    for i, line in enumerate(lines):
        for a, b in re.findall(r"(?<!\d)(\d{1,2})[.,](\d{3})(?!\d)", line):
            val = int(a + b)
            if 50 <= val <= 5000:
                sep_candidates.append((i, val, line))

    if sep_candidates:
        def is_excluded_context(line_text: str) -> bool:
            return (
                ("小" in line_text and "計" in line_text)
                or ("値" in line_text and "引" in line_text)
                or any(w in line_text for w in menu_words)
            )

        refined = [(i, v, l) for i, v, l in sep_candidates if not is_excluded_context(l)]
        if refined:
            return refined[-1][1]

        coarse = [(i, v, l) for i, v, l in sep_candidates if not (("小" in l and "計" in l) or ("値" in l and "引" in l))]
        if coarse:
            return coarse[-1][1]

    # First choice: amounts directly attached to yen symbols.
    yen_raw = re.findall(r"[¥￥\\]\s*(\d{1,2}[.,]\d{3}|\d{2,6})", cleaned)
    yen_values: list[int] = []
    for x in yen_raw:
        if "." in x or "," in x:
            a, b = re.split(r"[.,]", x)
            yen_values.append(int(a + b))
        else:
            yen_values.append(int(x))

    # pizza receipts are typically around 500-5000 JPY; cut obvious OCR outliers.
    yen_values = [v for v in yen_values if 50 <= v <= 5000]
    if yen_values:
        core = [v for v in yen_values if 300 <= v <= 5000]
        if not core:
            core = yen_values

        counts: dict[int, int] = {}
        for v in core:
            counts[v] = counts.get(v, 0) + 1
        best_freq = max(counts.values())
        best_values = [v for v, c in counts.items() if c == best_freq]
        # Prefer totals around 900-2000 when tied.
        preferred = [v for v in best_values if 900 <= v <= 2000]
        if preferred:
            best_values = preferred
        for v in reversed(core):
            if v in best_values:
                return v

    # Fallback to generic logic when target lines are unreadable.
    generic = guess_amount(cleaned)
    if generic is not None and 50 <= generic <= 5000:
        return generic
    return None


def guess_amount_for_takeda(text: str) -> Optional[int]:
    """
    武田歯科向け金額抽出。
    「領収金額」「請求金額」の近傍を優先して拾う。
    """
    cleaned = normalize_digit_text(text)
    compact = re.sub(r"\s+", "", cleaned)

    key_patterns = [
        r"(?:領収金額|領収金|請求金額).{0,20}?(\d{1,2})[,.](\d{3})(?!\d)",
        r"(?:領収金額|領収金|請求金額).{0,20}?(\d{3,5})(?!\d)",
    ]
    for pat in key_patterns:
        m = re.search(pat, compact)
        if not m:
            continue
        if len(m.groups()) == 2:
            value = int(m.group(1) + m.group(2))
        else:
            value = int(m.group(1))
        if 100 <= value <= 50000:
            return value

    lines = [line.strip() for line in cleaned.splitlines() if line.strip()]
    for line in lines:
        s = re.sub(r"\s+", "", line)
        if "患者番号" in s:
            continue
        if any(k in s for k in ["領収金額", "領収金", "請求金額"]):
            m = re.search(r"(\d{1,2})[,.](\d{3})(?!\d)", s)
            if m:
                value = int(m.group(1) + m.group(2))
                if 100 <= value <= 50000:
                    return value
            nums = [int(x) for x in re.findall(r"(?<!\d)(\d{3,5})(?!\d)", s)]
            nums = [n for n in nums if 100 <= n <= 50000]
            if nums:
                return min(nums)

    # 武田歯科は患者番号などの誤認が起きやすいため、
    # キー文言近傍で取れない場合は未検出扱いにして安全側に倒す。
    return None


def guess_amount_for_apollo(text: str) -> Optional[int]:
    cleaned = normalize_digit_text(text)
    lines = [line.strip() for line in cleaned.splitlines() if line.strip()]
    liters, unit_price, line_amount = parse_apollo_metrics(cleaned)
    expected_total = int(round(liters * unit_price)) if (liters is not None and unit_price is not None) else None

    # Prefer comma/period grouped numbers such as 9,593 or 9.593
    grouped: list[tuple[int, int, str]] = []
    for i, line in enumerate(lines):
        for a, b in re.findall(r"(?<!\d)(\d{1,2})[.,](\d{3})(?!\d)", line):
            val = int(a + b)
            if 3000 <= val <= 30000:
                grouped.append((i, val, line))

    if grouped:
        def is_tax_line(line: str) -> bool:
            return ("税" in line) or ("率" in line) or ("%" in line) or ("値引" in line)

        clean_grouped = [(i, v, l) for i, v, l in grouped if not is_tax_line(l)]
        if clean_grouped:
            grouped = clean_grouped

        preferred = [
            (i, v, l) for i, v, l in grouped
            if ("合計" in l or ("口" in l and "計" in l) or "支払可能金額" in l or "お預り" in l)
        ]
        if preferred:
            return preferred[-1][1]

        if line_amount is not None:
            # line_amount from liters line is often very reliable
            return line_amount

        if expected_total is not None:
            near = [v for _, v, _ in grouped if abs(v - expected_total) <= 500]
            if near:
                return min(near, key=lambda v: abs(v - expected_total))

        # Fallback: most frequent grouped value (totals often appear multiple times).
        freq: dict[int, int] = {}
        for _, v, _ in grouped:
            freq[v] = freq.get(v, 0) + 1
        best_count = max(freq.values())
        best_values = {v for v, c in freq.items() if c == best_count}
        for _, v, _ in reversed(grouped):
            if v in best_values:
                return v

        return max(v for _, v, _ in grouped)

    # Fallback: plain integers in realistic gas amount range.
    candidates: list[int] = []
    for line in lines:
        for n in re.findall(r"(?<!\d)(\d{3,5})(?!\d)", line):
            v = int(n)
            if 3000 <= v <= 30000:
                candidates.append(v)
    if candidates:
        return max(candidates)
    return None


def _format_liters(value: float) -> str:
    s = f"{value:.2f}".rstrip("0").rstrip(".")
    if "." not in s:
        s = f"{s}.0"
    return s


def _format_unit_price(value: float) -> str:
    s = f"{value:.1f}".rstrip("0").rstrip(".")
    if "." not in s:
        s = f"{s}.0"
    return s


def _normalize_unit_price(raw: float) -> Optional[float]:
    if 80.0 <= raw <= 220.0:
        return raw
    # OCR often prepends a digit: 8141.0 -> 141.0, 6162.0 -> 162.0, 0144.0 -> 144.0
    s = f"{raw:.1f}"
    whole = s.split(".")[0]
    if len(whole) >= 3:
        trimmed = float(f"{whole[-3:]}.0")
        if 80.0 <= trimmed <= 220.0:
            return trimmed
    if raw > 1000:
        div10 = raw / 10.0
        if 80.0 <= div10 <= 220.0:
            return div10
    return None


def parse_apollo_metrics(text: str) -> tuple[Optional[float], Optional[float], Optional[int]]:
    cleaned = normalize_digit_text(text).replace(",", "")
    lines = [line.strip().replace(" ", "") for line in cleaned.splitlines() if line.strip()]

    best_liters: Optional[float] = None
    best_unit: Optional[float] = None
    best_amount: Optional[int] = None
    best_score = -1

    for line in lines:
        if not any(c in line for c in ("L", "し", "ｌ", "ℓ")):
            continue
        m_l = re.search(r"(\d{1,3}\.\d{1,2})\s*[Lしｌℓ]", line)
        if not m_l:
            continue
        liters = float(m_l.group(1))
        if not (5.0 <= liters <= 100.0):
            continue

        # unit price candidates near liters token
        tail = line[m_l.end(): m_l.end() + 25]
        unit_candidates = re.findall(r"[@＠]?(\d{2,5}\.\d)", tail)
        unit: Optional[float] = None
        for uc in unit_candidates:
            cand = _normalize_unit_price(float(uc))
            if cand is not None:
                unit = cand
                break

        # amount candidates on same line
        amount_candidates: list[int] = []
        for a, b in re.findall(r"(?<!\d)(\d{1,2})[.,](\d{3})(?!\d)", line):
            amount_candidates.append(int(a + b))
        for n in re.findall(r"(?<!\d)(\d{4,5})(?!\d)", line):
            amount_candidates.append(int(n))
        amount_candidates = [v for v in amount_candidates if 3000 <= v <= 30000]
        amount = amount_candidates[-1] if amount_candidates else None

        score = 0
        if liters >= 20.0:
            score += 2
        if unit is not None:
            score += 2
        if amount is not None:
            score += 1
        if score > best_score:
            best_liters, best_unit, best_amount = liters, unit, amount
            best_score = score

    # Fallback: OCRで "L" が消えるケース向け（例: "57.24 160.0 9158円"）。
    if best_liters is None or best_score < 3:
        for line in lines:
            decimals = [float(x) for x in re.findall(r"(\d{1,3}\.\d{1,2})", line)]
            if not decimals:
                continue

            liters_candidate: Optional[float] = None
            unit_candidate: Optional[float] = None

            liters_idx: Optional[int] = None
            liters_values = [(i, d) for i, d in enumerate(decimals) if 5.0 <= d <= 100.0]
            if liters_values:
                # 給油量は 20L以上で小数2桁のことが多いので優先
                preferred = [(i, d) for i, d in liters_values if d >= 20.0 and not float(d).is_integer()]
                if preferred:
                    liters_idx, liters_candidate = max(preferred, key=lambda x: x[1])
                else:
                    liters_idx, liters_candidate = max(liters_values, key=lambda x: x[1])

            if liters_idx is not None:
                for d in decimals[liters_idx + 1:]:
                    cand = _normalize_unit_price(d)
                    if cand is not None:
                        unit_candidate = cand
                        break

            amount_candidates: list[int] = []
            # まずは「円」近傍の金額を優先
            for m in re.findall(r"(?<!\d)(\d{1,2}[.,]\d{3}|\d{4,5})\s*円", line):
                if "." in m or "," in m:
                    a, b = re.split(r"[.,]", m)
                    amount_candidates.append(int(a + b))
                else:
                    amount_candidates.append(int(m))

            # 小数値(57.24, 160.0)を除去したうえで4-5桁を補助抽出
            if not amount_candidates:
                line_wo_decimal = re.sub(r"\d{1,3}\.\d{1,2}", " ", line)
                for n in re.findall(r"(?<!\d)(\d{4,5})(?!\d)", line_wo_decimal):
                    amount_candidates.append(int(n))

            amount_candidates = [v for v in amount_candidates if 3000 <= v <= 30000]
            amount_candidate = amount_candidates[-1] if amount_candidates else None

            if liters_candidate is not None:
                score = 0
                if liters_candidate >= 20.0:
                    score += 2
                if unit_candidate is not None:
                    score += 2
                if amount_candidate is not None:
                    score += 1
                if score > best_score:
                    best_liters, best_unit, best_amount = liters_candidate, unit_candidate, amount_candidate
                    best_score = score

    return best_liters, best_unit, best_amount


def stabilize_apollo_amount(text: str, amount: Optional[int]) -> Optional[int]:
    """
    ガソリン向けの金額を安定化する。
    - OCR合計(amount)
    - L数×単価の計算値
    - 同一行で検出できた金額
    を突き合わせて、明らかな誤読を減らす。
    """
    liters, unit_price, line_amount = parse_apollo_metrics(text)
    expected = int(round(liters * unit_price)) if (liters is not None and unit_price is not None) else None

    candidates: list[int] = []
    for v in (amount, line_amount, expected):
        if v is not None and 3000 <= v <= 30000:
            candidates.append(v)
    if not candidates:
        return amount

    if expected is not None:
        close = [v for v in candidates if abs(v - expected) <= 600]
        if close:
            # expected に最も近い候補を採用
            return min(close, key=lambda v: abs(v - expected))

    # 期待値がない場合は中央値で極端値を避ける
    c = sorted(candidates)
    return c[len(c) // 2]


def guess_gas_note(text: str) -> str:
    liters, unit_price, amount = parse_apollo_metrics(text)

    if liters is not None and unit_price is None and amount is not None and liters > 0:
        inferred = amount / liters
        if 80.0 <= inferred <= 220.0:
            unit_price = round(inferred, 1)

    if liters is not None and unit_price is not None:
        return f"{_format_liters(liters)}L @{_format_unit_price(unit_price)}"
    if liters is not None:
        return f"{_format_liters(liters)}L"
    return "給油"


def _normalize_pizza_text(s: str) -> str:
    trans = str.maketrans("①②③④⑤⑥⑦⑧⑨⓪０１２３４５６７８９", "12345678900123456789")
    t = s.translate(trans)
    t = t.replace("　", "").replace(" ", "")
    t = t.replace("¥", "").replace("￥", "").replace("\\", "")
    t = t.replace("(", "").replace(")", "")
    t = t.replace("（", "").replace("）", "")
    t = t.replace("Wz", "W").replace("W2", "W").replace("Ｗ", "W")
    t = t.replace("マョ", "マヨ").replace("ミツクス", "ミックス").replace("ナ一", "ナー")
    t = t.replace("チ一ズ", "チーズ").replace("チース", "チーズ").replace("チス", "チーズ")
    t = t.replace("ﾁｰｽﾞ", "チーズ")
    t = t.replace("リーセージ", "ソーセージ").replace("ルーセージ", "ソーセージ")
    t = t.replace("リーセ", "ソーセ").replace("ルーセ", "ソーセ").replace("セーヅ", "セージ")
    t = t.replace("イタリアル", "イタリアン").replace("イタリアリー", "イタリアン")
    t = t.replace("ピザー", "ピザ")
    t = t.replace("ビピザ", "ピザ").replace("ベピザ", "ピザ")
    t = t.replace("ペペパロ", "ペパロ").replace("ペパロー", "ペパロー")
    t = t.replace("コーンド", "コーン")
    t = re.sub(r"ー{2,}", "ー", t)
    t = re.sub(r"^ー+", "", t)
    t = re.sub(r"ー+$", "", t)
    t = re.sub(r"\d+$", "", t)
    t = re.sub(r"[^ァ-ヶーA-Za-z一-龯&]", "", t)
    return t


def _detect_pizza_menu_name(normalized_lines: list[str]) -> Optional[str]:
    # Dedicated fallback for "2種チーズイタリアンソーセージ" style OCR drift.
    for s in normalized_lines:
        if not s:
            continue
        if "種" in s and "イタリア" in s and any(k in s for k in ["ソーセ", "セージ"]):
            return "2種類のチーズイタリアンソーセージ"

    for s in normalized_lines:
        if not s:
            continue
        if "店" in s or "ピザカルボ" in s:
            continue
        s2 = s.replace("W", "").replace("チーズ", "")
        for canonical, variants in PIZZA_MENU_PATTERNS:
            if any(v in s2 for v in variants):
                return canonical

    joined = "".join(normalized_lines)
    for canonical, variants in PIZZA_MENU_PATTERNS:
        if any(v in joined for v in variants):
            return canonical

    # Heuristic fallback for unknown menu names.
    menu_clues = ["ピザ", "マルゲ", "テリヤキ", "シーフ", "アボカド", "トマト", "明太", "クリーム", "ジェノベ", "クワトロ", "チーズ"]
    anchors = ["SP", "sp", "ペパロ", "ソーセージ", "ソーゼージ", "イタリアン", "ミックス", "マルゲ", "テリヤキ", "シーフ", "アボカド", "トマト", "明太", "クワトロ", "チーズ", "ピザ"]
    best: Optional[str] = None
    for s in normalized_lines:
        if not s:
            continue
        if "店" in s or "ピザカルボ" in s:
            continue
        if not any(k in s for k in menu_clues):
            continue
        s2 = s.replace("W", "").replace("チーズ", "")
        for a in anchors:
            idx = s2.find(a)
            if idx > 0:
                s2 = s2[idx:]
                break
        s2 = re.sub(r"(外|内|税込|税抜)$", "", s2)
        s2 = re.sub(r"^[ァィゥェォャュョッー]+", "", s2)
        s2 = re.sub(r"ー{2,}", "ー", s2).strip("ー")
        if len(s2) < 3 or len(s2) > 20:
            continue
        if best is None or len(s2) > len(best):
            best = s2
    if best:
        return best
    return None


def guess_pizza_note(text: str, image_path: Path, tesseract_path: Path) -> str:
    lines = [line for line in text.splitlines() if line.strip()]
    lines.extend(line for line in ocr_text_raw_full(image_path, tesseract_path).splitlines() if line.strip())
    lines.extend(line for line in ocr_text_for_menu_lines(image_path, tesseract_path).splitlines() if line.strip())

    normalized_lines = [_normalize_pizza_text(raw) for raw in lines]
    has_w_cheese = any(
        ("Wチーズ" in s or ("W" in s and "チーズ" in s) or "ダブルチーズ" in s)
        for s in normalized_lines
    )

    # 複数メニュー（例: ソーセージクリーム + ペパロニ）を優先結合
    menu_hits: list[str] = []
    joined = "".join(normalized_lines)
    for canonical, variants in PIZZA_MENU_PATTERNS:
        if any(v in joined for v in variants):
            menu_hits.append(canonical)
    # 重複除去（順序維持）
    uniq_hits = list(dict.fromkeys(menu_hits))
    # 長い正式名が取れている時は、その部分一致の短い名前を落とす。
    uniq_hits = [
        name for name in uniq_hits
        if not any(name != other and name in other for other in uniq_hits)
    ]
    if len(uniq_hits) >= 2:
        combo = "・".join(uniq_hits[:2])
        if has_w_cheese:
            return f"{combo}Wチーズ"
        return combo

    base_name = _detect_pizza_menu_name(normalized_lines)

    if base_name:
        if has_w_cheese:
            return f"{base_name}Wチーズ"
        return base_name
    if has_w_cheese:
        return "ピザWチーズ"
    return "ピザ"


def guess_item(text: str, store: Optional[str] = None) -> str:
    if store == "pizza_calvo":
        for line in text.splitlines():
            s = line.strip()
            if not s:
                continue
            if "店" in s:
                continue
            if any(k in s for k in ["ミックス", "チーズ", "マルゲリータ", "テリヤキ", "ピザ"]):
                return s[:40]

        for line in text.splitlines():
            s = line.strip()
            if not s:
                continue
            if s.startswith("※"):
                s = s.lstrip("※").strip()
                if s:
                    return s[:40]
        return "ピザカルボ"

    for line in text.splitlines():
        s = line.strip()
        if not s:
            continue
        if re.search(r"\d", s):
            continue
        if len(s) <= 1:
            continue
        return s[:40]
    return "レシート入力"


def find_insert_row(ws) -> int:
    for r in range(6, ws.max_row + 1):
        is_date_empty = ws.cell(r, 1).value in (None, "")
        is_item_empty = ws.cell(r, 2).value in (None, "")
        has_amount = any(ws.cell(r, c).value not in (None, "") for c in range(3, 10))
        if is_date_empty and is_item_empty and not has_amount:
            return r
    return ws.max_row + 1


def maybe_copy_formula(ws, row: int, col: int) -> None:
    if row <= 6:
        return
    if ws.cell(row, col).value not in (None, ""):
        return
    prev = ws.cell(row - 1, col).value
    if isinstance(prev, str) and prev.startswith("="):
        from openpyxl.formula.translate import Translator

        origin = ws.cell(row - 1, col).coordinate
        target = ws.cell(row, col).coordinate
        ws.cell(row, col).value = Translator(prev, origin=origin).translate_formula(target)


def ensure_formulas(ws, row: int) -> None:
    for col in (10, 12, 14):
        maybe_copy_formula(ws, row, col)


def is_medical_item(item: str) -> bool:
    return any(keyword in str(item or "") for keyword in MEDICAL_ITEM_KEYWORDS)


def normalize_item_for_excel(item: str) -> str:
    item = str(item or "").strip()
    normalized = item.lower()
    if "aeon" in normalized or "イオン" in item:
        return "三川イオン"
    return item


def apply_takeda_green_font(ws, row: int, category: str, is_card: bool, has_note: bool) -> None:
    """医者・薬局系の入力行だけ、指定セルを緑文字にする。"""
    # 日付(col=1)は黒のままにする
    target_cols = [2, CATEGORY_MAP[category]]
    if is_card and category != "income":
        target_cols.append(12)
    if has_note:
        target_cols.append(11)
    for col in set(target_cols):
        ws.cell(row, col).font = TAKEDA_GREEN_FONT


def apply_standard_black_font(ws, row: int, category: str, is_card: bool, has_note: bool) -> None:
    """通常店舗の入力が、直前行などの色を引き継がないよう黒文字に戻す。"""
    target_cols = [2, CATEGORY_MAP[category]]
    if is_card and category != "income":
        target_cols.append(12)
    if has_note:
        target_cols.append(11)

    for col in set(target_cols):
        cell = ws.cell(row, col)
        font = copy(cell.font)
        font.color = Color(rgb="000000")
        cell.font = font


def should_highlight_amazon_note(note: str) -> bool:
    normalized = normalize_match_text(note)
    for product in AMAZON_HIGHLIGHT_PRODUCTS:
        if normalize_match_text(product) in normalized:
            return True
    return False


def should_highlight_iherb_note(note: str) -> bool:
    normalized = normalize_match_text(note)
    for product in IHERB_HIGHLIGHT_PRODUCTS:
        if normalize_match_text(product) in normalized:
            return True
    # OCRゆらぎ対策: 主要語の組み合わせで判定
    if ("シャンプ" in normalized and "ボディウォッシュ" in normalized and "ココナッツ" in normalized):
        return True
    if ("コンディショナー" in normalized and "デタングラー" in normalized and "レモンラベンダー" in normalized):
        return True
    if ("リキッド" in normalized and "ココナッツオイル" in normalized and "473" in normalized):
        return True
    return False


def apply_amazon_orange_font(ws, row: int, category: str, is_card: bool, has_note: bool) -> None:
    # 日付は変更せず、項目・金額・備考・クレカ列のみ色を付ける
    target_cols = [2, CATEGORY_MAP[category]]
    if is_card and category != "income":
        target_cols.append(12)
    if has_note:
        target_cols.append(11)

    for col in set(target_cols):
        cell = ws.cell(row, col)
        f = copy(cell.font)
        f.color = AMAZON_HIGHLIGHT_COLOR
        cell.font = f


def last_entered_date(ws, row: int) -> str:
    for r in range(row - 1, 5, -1):
        value = ws.cell(r, 1).value
        if value not in (None, ""):
            return str(value).strip()
    return ""


def date_value_for_row(ws, row: int, date_text: str) -> Optional[str]:
    date_text = str(date_text or "").strip()
    normalized = normalize_date_text(date_text)
    if date_text and normalized is None:
        raise ValueError(f"日付形式が不正です: {date_text}")
    date_text = normalized or ""
    if date_text and last_entered_date(ws, row) == date_text:
        return None
    return date_text


def format_note_for_excel(note: str) -> str:
    note = str(note or "").strip()
    if "/" not in note or "://" in note or "不明" in note:
        return note
    parts = [part.strip() for part in note.split("/") if part.strip()]
    if len(parts) >= 2:
        return "、".join(parts)
    return note


def validate_date_column(ws) -> None:
    invalid: list[str] = []
    for row in range(6, ws.max_row + 1):
        value = ws.cell(row, 1).value
        if value in (None, ""):
            continue
        if normalize_date_text(str(value)) is None:
            invalid.append(f"A{row}={value}")
    if invalid:
        joined = ", ".join(invalid[:5])
        raise ValueError(f"日付セルが不正です: {joined}")


def choose_sheet(wb, default_sheet: Optional[str]) -> str:
    month_sheets = [ws.title for ws in wb.worksheets if ws.title.startswith("R")]
    if default_sheet:
        return default_sheet
    print("入力先シート候補:")
    for name in month_sheets:
        print(f"- {name}")
    if month_sheets:
        return ask("シート名", month_sheets[-1])
    return ask("シート名", wb.worksheets[0].title)


def guess_sheet_from_date(wb, date_text: str) -> Optional[str]:
    period = accounting_period_from_date_text(date_text)
    if period is None:
        return None
    _, month = period
    for ws in wb.worksheets:
        if ws.title.endswith(f".{month}"):
            return ws.title
    return None


def choose_category(default: Optional[str], store: Optional[str] = None) -> str:
    if default:
        return default
    if store == "pizza_calvo":
        suggested = "food"
    elif store == "apollo_station":
        suggested = "gas"
    else:
        suggested = "other"
    print("カテゴリ一覧: fixed / hobby / food / supplies / gas / other / income")
    while True:
        value = ask("カテゴリ", suggested).lower()
        if value in CATEGORY_MAP:
            return value
        print("上の一覧から選んでください。")


def create_backup(path: Path) -> Path:
    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = path.with_name(f"{path.stem}.backup_{stamp}{path.suffix}")
    shutil.copy2(path, backup_path)
    return backup_path


def normalize_date_text(date_text: str) -> Optional[str]:
    m = re.match(r"^\s*(\d{1,2})[\./-](\d{1,2})\s*$", str(date_text or "").strip())
    if not m:
        return None
    month = int(m.group(1))
    day = int(m.group(2))
    if not (1 <= month <= 12 and 1 <= day <= 31):
        return None
    return f"{month}.{day}"


def parse_month_day(date_text: str) -> Optional[tuple[int, int]]:
    normalized = normalize_date_text(date_text)
    if normalized is None:
        return None
    month_s, day_s = normalized.split(".")
    month = int(month_s)
    day = int(day_s)
    return month, day


def infer_year_for_month_day(month: int, day: int, now: dt.datetime) -> int:
    """
    年情報がない m.d から、現在日に最も近い西暦年を推定する。
    年跨ぎ(12月/1月)の誤判定を減らすため。
    """
    candidates: list[tuple[float, int]] = []
    for y in (now.year - 1, now.year, now.year + 1):
        try:
            d = dt.datetime(y, month, day)
        except ValueError:
            continue
        diff = abs((d - now).days)
        candidates.append((diff, y))
    if not candidates:
        return now.year
    candidates.sort(key=lambda x: x[0])
    return candidates[0][1]


def accounting_period_from_date_text(date_text: str) -> Optional[tuple[int, int]]:
    """
    20日締め(20日〜翌19日)の期間ラベル(yy, mm)を返す。
    例:
    - 2026/05/16 -> (26, 4)
    - 2026/05/20 -> (26, 5)
    - 2026/01/10 -> (25, 12)
    """
    md = parse_month_day(date_text)
    if md is None:
        return None
    month, day = md
    now = dt.datetime.now()
    year = infer_year_for_month_day(month, day, now)

    if day >= 20:
        period_year = year
        period_month = month
    else:
        if month == 1:
            period_year = year - 1
            period_month = 12
        else:
            period_year = year
            period_month = month - 1
    return period_year % 100, period_month


def month_folder_label_from_date(date_text: str) -> str:
    """
    家計簿の日付(例: 4.11)から、20日締め基準のフォルダ名(例: 26.03)を作る。
    """
    period = accounting_period_from_date_text(date_text)
    if period is not None:
        yy, mm = period
        return f"{yy:02d}.{mm:02d}"
    now = dt.datetime.now()
    return f"{now.year % 100:02d}.{now.month:02d}"


def rebuild_year_zip(done_dir: Path, yy: str) -> Path:
    """
    done配下のカテゴリフォルダから、対象年(yy)の月フォルダ(yy.mm)を
    1つのzipへ再作成する。
    """
    archive_dir = done_dir / "_年次アーカイブ"
    archive_dir.mkdir(parents=True, exist_ok=True)
    zip_path = archive_dir / f"{yy}.zip"

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for category_dir in done_dir.iterdir():
            if not category_dir.is_dir():
                continue
            if category_dir.name.startswith("_"):
                continue
            for month_dir in category_dir.iterdir():
                if not month_dir.is_dir():
                    continue
                if not month_dir.name.startswith(f"{yy}."):
                    continue
                for f in month_dir.iterdir():
                    if not f.is_file():
                        continue
                    rel = f.relative_to(done_dir)
                    zf.write(f, arcname=str(rel))
    return zip_path


def process_single_image(
    image_path: Path,
    book_path: Path,
    tesseract_path: Path,
    args: argparse.Namespace,
) -> tuple[bool, str, Optional[str], Optional[str]]:
    print("OCR実行中...")
    ocr_image_path, temp_path = prepare_image_for_ocr(image_path, args)
    try:
        text = ocr_text(ocr_image_path, tesseract_path)
        raw_text = ocr_text_raw_full(ocr_image_path, tesseract_path)
    except Exception as exc:
        if temp_path and temp_path.exists():
            try:
                temp_path.unlink()
            except Exception:
                pass
        return False, f"OCR失敗: {exc}", None, None
    combined_text = text + "\n" + raw_text
    store = detect_store(combined_text)

    # 店舗判定が崩れた時の救済: ピザカルボだけ追加判定する
    if store is None:
        pizza_note_probe = guess_pizza_note(combined_text, ocr_image_path, tesseract_path)
        pizza_amt_probe = guess_amount_for_pizza_calvo(combined_text)
        pizza_date_probe = guess_date_for_pizza_calvo(combined_text)
        pizza_hint_score = 0
        if "軽減税率" in combined_text:
            pizza_hint_score += 1
        if "お預り" in combined_text or "おつり" in combined_text:
            pizza_hint_score += 1
        if "受付番号" in combined_text or "pos:001" in normalize_text(combined_text):
            pizza_hint_score += 1
        if pizza_note_probe and "不明" not in pizza_note_probe:
            pizza_hint_score += 1
        if pizza_amt_probe is not None and 700 <= int(pizza_amt_probe) <= 4000:
            pizza_hint_score += 1
        # OCR崩れで店名だけ消えるケース向け: 日付+金額+メニューが揃えば確定
        pizza_triplet_ready = (
            bool(re.match(r"^\d{1,2}\.\d{1,2}$", str(pizza_date_probe or "").strip()))
            and pizza_amt_probe is not None
            and 700 <= int(pizza_amt_probe) <= 4000
            and bool(pizza_note_probe)
            and "不明" not in pizza_note_probe
        )
        if pizza_hint_score >= 3 or pizza_triplet_ready:
            store = "pizza_calvo"

    if store == "amazon_order":
        today = dt.date.today()
        guessed_date = f"{today.month}.{today.day}"
    elif store == "iherb_order":
        today = dt.date.today()
        guessed_date = f"{today.month}.{today.day}"
    elif store == "pizza_calvo":
        guessed_date = guess_date_for_pizza_calvo(combined_text)
    elif store == "apollo_station":
        date_hint = ocr_text_for_apollo_date(ocr_image_path, tesseract_path)
        guessed_date = guess_date_for_apollo(combined_text + "\n" + date_hint)
    elif store == "takeda_dental":
        guessed_date = guess_date_for_takeda(combined_text)
    else:
        guessed_date = guess_date(combined_text)
    if store == "amazon_order":
        guessed_amount = guess_amount_for_amazon(combined_text)
    elif store == "iherb_order":
        guessed_amount = guess_amount_for_iherb(combined_text)
    elif store == "pizza_calvo":
        guessed_amount = guess_amount_for_pizza_calvo(combined_text)
    elif store == "apollo_station":
        guessed_amount = guess_amount_for_apollo(combined_text)
        guessed_amount = stabilize_apollo_amount(combined_text, guessed_amount)
    elif store == "takeda_dental":
        guessed_amount = guess_amount_for_takeda(combined_text)
    else:
        guessed_amount = guess_amount(combined_text)
    guessed_item = guess_item(combined_text, store)
    guessed_note = guess_note(combined_text, store)
    if store == "amazon_order":
        guessed_note = guess_amazon_note(combined_text)
    elif store == "iherb_order":
        guessed_note = guess_iherb_note(combined_text)
    elif store == "pizza_calvo":
        guessed_note = guess_pizza_note(combined_text, ocr_image_path, tesseract_path)
    elif store == "apollo_station":
        guessed_note = guess_gas_note(combined_text)
    elif store == "takeda_dental":
        guessed_note = "定期検診"

    print("OCR候補:")
    if store:
        print(f"- 店舗判定: {store}")
    print(f"- 日付: {guessed_date}")
    print(f"- 項目: {guessed_item}")
    print(f"- 金額: {guessed_amount if guessed_amount is not None else '未検出'}")
    print(f"- 備考: {guessed_note}")

    try:
        wb = load_workbook(book_path)
    except Exception as exc:
        if temp_path and temp_path.exists():
            try:
                temp_path.unlink()
            except Exception:
                pass
        return False, f"Excel読込失敗: {exc}", None, None
    auto_ready = args.auto_store and store is not None and guessed_amount is not None
    guessed_sheet = args.sheet or guess_sheet_from_date(wb, guessed_date)

    if args.non_interactive and not auto_ready:
        if temp_path and temp_path.exists():
            try:
                temp_path.unlink()
            except Exception:
                pass
        return False, "自動入力条件不足（店判定または金額判定）", None, None

    if args.non_interactive:
        if guessed_sheet is None:
            if temp_path and temp_path.exists():
                try:
                    temp_path.unlink()
                except Exception:
                    pass
            return False, "自動入力条件不足（シート特定不可）", None, None
        sheet_name = guessed_sheet
    elif args.auto_store and store:
        sheet_name = guessed_sheet or choose_sheet(wb, None)
    else:
        sheet_name = choose_sheet(wb, args.sheet)
    if sheet_name not in wb.sheetnames:
        if temp_path and temp_path.exists():
            try:
                temp_path.unlink()
            except Exception:
                pass
        return False, f"シートが見つかりません: {sheet_name}", None, None
    ws = wb[sheet_name]

    if auto_ready:
        date_text = guessed_date
        if store == "pizza_calvo":
            item = "ピザカルボ"
            category = args.category or "food"
        elif store == "apollo_station":
            item = APOLLO_ITEM_NAME
            category = args.category or "gas"
        elif store == "amazon_order":
            item = AMAZON_ITEM_NAME
            category = args.category or "supplies"
        elif store == "iherb_order":
            item = IHERB_ITEM_NAME
            category = args.category or "supplies"
        elif store == "takeda_dental":
            item = TAKEDA_ITEM_NAME
            category = args.category or "other"
        else:
            item = guessed_item
            category = args.category or "other"
        amount = guessed_amount
        if store in ("pizza_calvo", "apollo_station", "amazon_order", "iherb_order"):
            is_card = True
        elif store == "takeda_dental":
            is_card = False
        else:
            is_card = (guess_payment_method(combined_text) == "クレジット")
        note = format_note_for_excel(guessed_note)
        print("自動入力モードで確定します。")
        print(
            f"シート: {sheet_name} / 日付: {date_text} / 項目: {item} / "
            f"カテゴリ: {category} / 金額: {amount} / 備考: {note}"
        )
    else:
        if args.auto_store and store and guessed_amount is None:
            print("金額を自動判定できなかったため、手動入力に切り替えます。")
        date_text = ask_date("日付", guessed_date)
        if store == "pizza_calvo":
            default_item = "ピザカルボ"
        elif store == "apollo_station":
            default_item = APOLLO_ITEM_NAME
        elif store == "amazon_order":
            default_item = AMAZON_ITEM_NAME
        elif store == "iherb_order":
            default_item = IHERB_ITEM_NAME
        elif store == "takeda_dental":
            default_item = TAKEDA_ITEM_NAME
        else:
            default_item = guessed_item
        item = ask("項目", default_item)
        category = choose_category(args.category, store)
        amount = ask_int("金額", guessed_amount if guessed_amount is not None else None)
        if store in ("pizza_calvo", "apollo_station", "amazon_order", "iherb_order"):
            default_card = True
        elif store == "takeda_dental":
            default_card = False
        else:
            default_card = True
        is_card = ask_yes_no("クレカ購入なら y", default_card)
        note = format_note_for_excel(ask("備考 (空でもOK)", guessed_note))

    normalized_date_text = normalize_date_text(date_text)
    if normalized_date_text is None:
        if temp_path and temp_path.exists():
            try:
                temp_path.unlink()
            except Exception:
                pass
        return False, f"日付形式が不正です: {date_text}", None, None
    date_text = normalized_date_text

    row = find_insert_row(ws)
    ensure_formulas(ws, row)

    item = normalize_item_for_excel(item)
    ws.cell(row, 1).value = date_value_for_row(ws, row, date_text)
    ws.cell(row, 2).value = item

    for col in range(3, 10):
        if col != 9:
            ws.cell(row, col).value = None

    ws.cell(row, CATEGORY_MAP[category]).value = amount
    if is_card and category != "income":
        ws.cell(row, 12).value = amount
    if note:
        ws.cell(row, 11).value = note
    apply_standard_black_font(ws, row, category, is_card, bool(note))
    if store == "takeda_dental" or is_medical_item(item):
        apply_takeda_green_font(ws, row, category, is_card, bool(note))
    if store == "amazon_order" and should_highlight_amazon_note(note):
        apply_amazon_orange_font(ws, row, category, is_card, bool(note))
    if store == "iherb_order" and should_highlight_iherb_note(note):
        apply_amazon_orange_font(ws, row, category, is_card, bool(note))

    try:
        validate_date_column(ws)
        print("入力プレビュー:")
        print(f"- ファイル: {book_path}")
        print(f"- シート: {sheet_name} / 行: {row}")
        print(f"- 日付: {date_text} / 項目: {item}")
        print(f"- カテゴリ: {category} / 金額: {amount} / クレカ: {'yes' if is_card else 'no'}")
        print(f"- 備考: {note if note else '(なし)'}")
        if store == "takeda_dental" or is_medical_item(item):
            print("- 文字色: 医療機関のため緑")
        elif store == "amazon_order" and should_highlight_amazon_note(note):
            print("- 文字色: Amazon強調対象のためオレンジ")
        elif store == "iherb_order" and should_highlight_iherb_note(note):
            print("- 文字色: iHerb強調対象のためオレンジ")
        else:
            print("- 文字色: 通常の黒")
        wb.save(book_path)
    except Exception as exc:
        if temp_path and temp_path.exists():
            try:
                temp_path.unlink()
            except Exception:
                pass
        return False, f"Excel保存失敗: {exc}", None, None

    print(f"追記完了: {book_path}")
    print(
        f"シート: {sheet_name} / 行: {row} / 金額: {amount} / カテゴリ: {category} / クレカ: {'yes' if is_card else 'no'}"
    )
    if temp_path and temp_path.exists():
        try:
            temp_path.unlink()
        except Exception:
            pass
    month_label = month_folder_label_from_date(date_text)
    return True, "OK", category, month_label


def list_target_images(image_dir: Path, ext_raw: str) -> list[Path]:
    exts = {("." + e.strip().lower().lstrip(".")) for e in ext_raw.split(",") if e.strip()}
    if not exts:
        exts = {".jpg", ".jpeg", ".png"}
    return sorted(
        p for p in image_dir.iterdir()
        if p.is_file() and p.suffix.lower() in exts
    )


def process_batch(args: argparse.Namespace, book_path: Path, tesseract_path: Path) -> int:
    image_dir = Path(args.image_dir).expanduser()
    if not image_dir.exists() or not image_dir.is_dir():
        print(f"入力フォルダが見つかりません: {image_dir}")
        return 1

    done_dir = Path(args.done_dir).expanduser() if args.done_dir else (image_dir / "done")
    done_dir.mkdir(parents=True, exist_ok=True)

    targets = list_target_images(image_dir, args.ext)
    if not targets:
        print(f"対象画像がありません: {image_dir}")
        return 0
    total_targets = len(targets)
    if args.batch_size is not None and args.batch_size < 0:
        print("--batch-size は 0 以上を指定してください。")
        return 1
    if args.batch_size:
        targets = targets[:args.batch_size]

    print(f"一括処理開始: {len(targets)}件")
    if len(targets) < total_targets:
        print(f"小分け処理: 全{total_targets}件中、先頭{len(targets)}件だけ処理します。")
        print("残りは次回実行で処理されます。")
    print(f"入力フォルダ: {image_dir}")
    print(f"完了移動先: {done_dir}")

    if args.backup:
        try:
            backup_path = create_backup(book_path)
            print(f"バックアップ作成: {backup_path}")
        except Exception as exc:
            print(f"バックアップ作成をスキップしました: {exc}")

    success = 0
    failures: list[tuple[str, str]] = []
    updated_years: set[str] = set()

    for image_path in targets:
        print("")
        print(f"--- 処理中: {image_path.name} ---")
        ok, msg, category, month_label = process_single_image(image_path, book_path, tesseract_path, args)
        if ok:
            category_key = category or "other"
            category_dir = done_dir / CATEGORY_FOLDER_JA.get(category_key, "その他")
            month_dir = category_dir / (month_label or month_folder_label_from_date(""))
            month_dir.mkdir(parents=True, exist_ok=True)
            dest = month_dir / image_path.name
            if dest.exists():
                stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
                dest = month_dir / f"{image_path.stem}_{stamp}{image_path.suffix}"
            try:
                shutil.move(str(image_path), str(dest))
                success += 1
                print(f"完了画像を移動: {dest}")
                updated_years.add((month_label or month_folder_label_from_date(""))[:2])
            except Exception as exc:
                failures.append((image_path.name, f"done移動失敗: {exc}"))
                print(f"done移動に失敗: {exc}")
        else:
            failures.append((image_path.name, msg))
            print(f"失敗: {msg}")

    print("")
    print("===== 一括処理サマリ =====")
    print(f"成功件数: {success}")
    print(f"失敗件数: {len(failures)}")
    print(f"完了移動先: {done_dir}")
    if updated_years and args.skip_archive:
        print("年次アーカイブ更新: スキップ (--skip-archive)")
    elif updated_years:
        print("年次アーカイブ更新:")
        for yy in sorted(updated_years):
            try:
                zip_path = rebuild_year_zip(done_dir, yy)
                print(f"- {yy}: {zip_path}")
            except Exception as exc:
                print(f"- {yy}: 更新失敗 ({exc})")
    if failures:
        print("失敗一覧:")
        for name, reason in failures:
            print(f"- {name}: {reason}")

    return 0 if not failures else 1


def main() -> int:
    args = parse_args()
    if bool(args.image) == bool(args.image_dir):
        print("--image または --image-dir のどちらか一方を指定してください。")
        return 1

    book_path = Path(args.file).expanduser()
    if not book_path.exists():
        print(f"Excelが見つかりません: {book_path}")
        return 1

    tesseract_path = Path(args.tesseract) if args.tesseract else DEFAULT_TESSERACT
    if not tesseract_path.exists():
        print(f"tesseract.exe が見つかりません: {tesseract_path}")
        return 1

    if args.image_dir:
        return process_batch(args, book_path, tesseract_path)

    image_path = Path(args.image).expanduser()
    if not image_path.exists():
        print(f"画像が見つかりません: {image_path}")
        return 1

    if args.backup:
        try:
            backup_path = create_backup(book_path)
            print(f"バックアップ作成: {backup_path}")
        except Exception as exc:
            print(f"バックアップ作成をスキップしました: {exc}")

    ok, msg, _category, _month_label = process_single_image(image_path, book_path, tesseract_path, args)
    if not ok:
        print(msg)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
