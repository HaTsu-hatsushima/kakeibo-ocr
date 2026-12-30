#!/usr/bin/env python
"""OCR receipt image and append one entry to kakeibo workbook."""

from __future__ import annotations

import argparse
import datetime as dt
import tempfile
import re
import os
import json
import zipfile
import unicodedata
from pathlib import Path
from typing import Optional

from PIL import Image, ImageOps
import pytesseract

from kakeibo_entries import apply_receipt_plan
from kakeibo_workbook import FOLDERS, digest, period, sheet_for

APOLLO_ITEM_NAME = "出光アポロ"
TAKEDA_ITEM_NAME = "武田歯科"
AMAZON_ITEM_NAME = "Amazon"
IHERB_ITEM_NAME = "iHerb"
MEDICAL_ITEM_KEYWORDS = ("医院", "病院", "内科", "外科", "整形外科", "歯科", "薬局", "クリニック")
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



def normalize_item_for_excel(item: str) -> str:
    item = str(item or "").strip()
    normalized = item.lower()
    if "aeon" in normalized or "イオン" in item:
        return "三川イオン"
    return item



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



def format_note_for_excel(note: str) -> str:
    note = str(note or "").strip()
    if "/" not in note or "://" in note or "不明" in note:
        return note
    parts = [part.strip() for part in note.split("/") if part.strip()]
    if len(parts) >= 2:
        return "、".join(parts)
    return note


def parse_args():
    parser = argparse.ArgumentParser(description="レシートOCR候補を作成し、原本照合済みの承認票だけを記帳します。")
    images = parser.add_mutually_exclusive_group(required=True)
    images.add_argument("--image", type=Path)
    images.add_argument("--image-dir", type=Path)
    parser.add_argument("--file", type=Path, required=True)
    parser.add_argument("--plan-out", type=Path, help="新規の候補JSON。各 approved は false")
    parser.add_argument("--approved-plan", type=Path, help="依頼者が原本と照合したJSON")
    parser.add_argument("--move", action="store_true", help="承認票に従い、記帳検証後に画像を移動する")
    parser.add_argument("--skip-archive", action="store_true")
    parser.add_argument("--ext", default="jpg,jpeg,png")
    parser.add_argument("--batch-size", type=int, default=0)
    parser.add_argument("--auto-crop", action="store_true")
    parser.add_argument("--crop-margin", type=int, default=8)
    parser.add_argument("--tesseract", type=Path, default=DEFAULT_TESSERACT)
    parser.add_argument("--category", choices=FOLDERS)
    # Old scheduled invocations can still preview. These flags never authorize saving.
    parser.add_argument("--backup", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--auto-store", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--non-interactive", action="store_true", help=argparse.SUPPRESS)
    parser.add_argument("--done-dir", type=Path, help=argparse.SUPPRESS)
    return parser.parse_args()


def guess_iso(month_day):
    if not month_day:
        return None
    try:
        month, day = map(int, month_day.split("."))
    except ValueError:
        return None
    today = dt.date.today()
    possibilities = []
    for year in (today.year - 1, today.year, today.year + 1):
        try:
            possibilities.append(dt.date(year, month, day))
        except ValueError:
            continue
    return min(possibilities, key=lambda day: abs((day - today).days)).isoformat() if possibilities else None


def preview_receipt(image, args):
    identity = digest(image)
    with tempfile.TemporaryDirectory(prefix="kakeibo-ocr-") as temp:
        ocr_image = image
        if args.auto_crop:
            try:
                import receipt_auto_crop as crop
                original = crop.imread_unicode(image)
                if original is not None:
                    output = Path(temp) / "cropped.jpg"
                    cropped = crop.process_image(original, use_deskew=True, margin=max(0, args.crop_margin))
                    if crop.imwrite_unicode(output, cropped):
                        ocr_image = output
            except (ImportError, OSError, ValueError):
                pass
        record = {"source": str(image), "sha256": identity, "approved": False, "entry": {}}
        try:
            candidate = extract_candidate(ocr_image, args.tesseract, args.category)
        except (RuntimeError, OSError, ValueError):
            record["status"] = "OCR失敗。原本照合が必要"
            return record
    if digest(image) != identity:
        raise ValueError("OCR中に画像が変わりました。再プレビューしてください。")
    record["entry"] = candidate
    record["sheet_candidate"] = sheet_for(dt.date.fromisoformat(candidate["date"])) if candidate["date"] else None
    return record


def extract_candidate(ocr_image_path, tesseract_path, category_override):
    text = ocr_text(ocr_image_path, tesseract_path)
    raw_text = ocr_text_raw_full(ocr_image_path, tesseract_path)
    combined_text = text + "\n" + raw_text
    store = detect_store(combined_text)
    if store is None:
        pizza_note = guess_pizza_note(combined_text, ocr_image_path, tesseract_path)
        pizza_amount = guess_amount_for_pizza_calvo(combined_text)
        pizza_date = guess_date_for_pizza_calvo(combined_text)
        clues = sum(("軽減税率" in combined_text, "お預り" in combined_text or "おつり" in combined_text,
                     "受付番号" in combined_text or "pos:001" in normalize_text(combined_text),
                     bool(pizza_note and "不明" not in pizza_note),
                     pizza_amount is not None and 700 <= pizza_amount <= 4000))
        if clues >= 3 or (pizza_date and pizza_amount is not None and 700 <= pizza_amount <= 4000
                         and pizza_note and "不明" not in pizza_note):
            store = "pizza_calvo"
    date_string = guess_date(combined_text)
    if store == "amazon_order":
        amount = guess_amount_for_amazon(combined_text)
        note = guess_amazon_note(combined_text)
        category, card = "supplies", True
    elif store == "iherb_order":
        amount = guess_amount_for_iherb(combined_text)
        note = guess_iherb_note(combined_text)
        category, card = "supplies", True
    elif store == "pizza_calvo":
        date_string = guess_date_for_pizza_calvo(combined_text)
        amount = guess_amount_for_pizza_calvo(combined_text)
        note = guess_pizza_note(combined_text, ocr_image_path, tesseract_path)
        category, card = "food", True
    elif store == "apollo_station":
        date_string = guess_date_for_apollo(combined_text + "\n" + ocr_text_for_apollo_date(ocr_image_path, tesseract_path))
        amount = stabilize_apollo_amount(combined_text, guess_amount_for_apollo(combined_text))
        note = guess_gas_note(combined_text)
        category, card = "gas", True
    elif store == "takeda_dental":
        date_string = guess_date_for_takeda(combined_text)
        amount = guess_amount_for_takeda(combined_text)
        note = "定期検診"
        category, card = "other", False
    else:
        amount = guess_amount(combined_text)
        note = guess_note(combined_text, store)
        category, card = "other", (guess_payment_method(combined_text) == "クレジット")
    note = format_note_for_excel(note)
    candidate = {
        "kind": "review_amazon" if store == "amazon_order" else "regular",
        "date": guess_iso(date_string),
        "item": normalize_item_for_excel(guess_item(combined_text, store)),
        "category": category_override or category, "amount": amount, "card": card, "note": note,
    }
    if store == "iherb_order" and should_highlight_iherb_note(note):
        candidate["color"] = "orange"
    return candidate


def rebuild_year_zip(done_dir, year):
    archive_dir = done_dir / "_年次アーカイブ"
    archive_dir.mkdir(exist_ok=True)
    fd, name = tempfile.mkstemp(dir=archive_dir, suffix=".zip", prefix=".kakeibo-")
    os.close(fd)
    stage = Path(name)
    try:
        with zipfile.ZipFile(stage, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for category in FOLDERS.values():
                for period_dir in (done_dir / category).glob(f"{year:02d}.*"):
                    if period_dir.is_dir():
                        for image in sorted(period_dir.iterdir()):
                            if image.is_file() and image.suffix.lower() in {".jpg", ".jpeg", ".png"}:
                                archive.write(image, image.relative_to(done_dir))
        with zipfile.ZipFile(stage) as archive:
            if archive.testzip() is not None:
                raise ValueError("年次ZIPの読戻しに失敗しました。")
        os.replace(stage, archive_dir / f"{year:02d}.zip")
    finally:
        stage.unlink(missing_ok=True)


def main():
    args = parse_args()
    try:
        book = args.file.resolve(strict=True)
        root = (args.image_dir or args.image.parent).resolve(strict=True)
        if args.done_dir and args.done_dir.resolve() != root / "done":
            raise ValueError("画像保管先は未入力フォルダー直下の done に限定します。")
        if args.approved_plan:
            if args.image or args.plan_out:
                raise ValueError("承認票の適用には --image-dir を指定してください。")
            plan = json.loads(args.approved_plan.read_text(encoding="utf-8-sig"))
            result = apply_receipt_plan(book, root, plan, move=args.move)
            archive_failed = 0
            if args.move and result["moved"] and not args.skip_archive:
                years = {period(dt.date.fromisoformat(row["entry"]["date"])).year % 100
                         for row in plan["receipts"] if row.get("approved") is True}
                for year in sorted(years):
                    try:
                        rebuild_year_zip(root / "done", year)
                    except (OSError, ValueError):
                        archive_failed += 1
            result["archive_errors"] = archive_failed
            print(json.dumps(result, ensure_ascii=True, indent=2))
            return int(bool(result["move_errors"] or archive_failed))
        if args.move:
            raise ValueError("画像移動には --approved-plan が必要です。")
        if args.batch_size < 0:
            raise ValueError("--batch-size は0以上にしてください。")
        valid_extensions = {".jpg", ".jpeg", ".png"}
        extensions = {"." + ext.strip().lower().lstrip(".") for ext in args.ext.split(",")} & valid_extensions
        if args.image:
            images = [args.image.resolve(strict=True)]
        else:
            images = sorted(image for image in root.iterdir() if image.is_file() and image.suffix.lower() in extensions)
            if args.batch_size:
                images = images[:args.batch_size]
        if images and not args.tesseract.is_file():
            raise ValueError("Tesseract実行ファイルを確認できません。")
        if any(image.resolve().parent != root or image.suffix.lower() not in valid_extensions for image in images):
            raise ValueError("画像は指定フォルダー直下の JPG/JPEG/PNG に限定します。")
        plan = {"version": 1, "workbook": str(book), "receipt_root": str(root),
                "receipts": [preview_receipt(image.resolve(), args) for image in images]}
        output = json.dumps(plan, ensure_ascii=True, indent=2)
        if args.plan_out:
            with args.plan_out.open("x", encoding="utf-8") as stream:
                stream.write(output + "\n")
        else:
            print(output)
        return 0
    except (OSError, ValueError, TypeError, AttributeError, KeyError, RuntimeError) as exc:
        raise SystemExit(f"停止: {exc}") from exc


if __name__ == "__main__":
    raise SystemExit(main())
