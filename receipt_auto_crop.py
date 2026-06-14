#!/usr/bin/env python
"""
レシート画像の余白を自動で削除するシンプル版スクリプト

目的:
- 机や背景をできるだけ除去
- レシート本体だけを切り出し
- 必要なら傾き補正（四角形の透視変換）
- input フォルダ内をまとめて処理して output に保存

使い方(例):
  python receipt_auto_crop.py --input ./input --output ./output

依存ライブラリ:
  pip install opencv-python numpy
"""

from __future__ import annotations

import argparse
from pathlib import Path
from typing import Iterable, Optional, Tuple

import cv2
import numpy as np


# このスクリプトで対象にする画像拡張子
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"}


def parse_args() -> argparse.Namespace:
    """コマンドライン引数を定義する。"""
    parser = argparse.ArgumentParser(
        description="レシート画像を自動トリミングして output に保存します。"
    )
    parser.add_argument(
        "--input",
        default="input",
        help="入力フォルダのパス (デフォルト: input)",
    )
    parser.add_argument(
        "--output",
        default="output",
        help="出力フォルダのパス (デフォルト: output)",
    )
    parser.add_argument(
        "--no-deskew",
        action="store_true",
        help="傾き補正(透視変換)を無効化する",
    )
    parser.add_argument(
        "--margin",
        type=int,
        default=8,
        help="切り出し後に残す余白ピクセル (デフォルト: 8)",
    )
    return parser.parse_args()


def iter_images(input_dir: Path) -> Iterable[Path]:
    """入力フォルダ直下から画像ファイルを列挙する。"""
    for p in sorted(input_dir.iterdir()):
        if p.is_file() and p.suffix.lower() in IMAGE_EXTENSIONS:
            yield p


def order_points(pts: np.ndarray) -> np.ndarray:
    """
    4点座標を [左上, 右上, 右下, 左下] の順に並べ替える。
    透視変換を安定させるための定番処理。
    """
    rect = np.zeros((4, 2), dtype="float32")

    s = pts.sum(axis=1)
    rect[0] = pts[np.argmin(s)]  # 左上
    rect[2] = pts[np.argmax(s)]  # 右下

    diff = np.diff(pts, axis=1)
    rect[1] = pts[np.argmin(diff)]  # 右上
    rect[3] = pts[np.argmax(diff)]  # 左下

    return rect


def four_point_transform(image: np.ndarray, pts: np.ndarray) -> np.ndarray:
    """
    4点から透視変換して、傾いたレシートを正面っぽく補正する。
    """
    rect = order_points(pts)
    (tl, tr, br, bl) = rect

    width_a = np.linalg.norm(br - bl)
    width_b = np.linalg.norm(tr - tl)
    max_width = int(max(width_a, width_b))

    height_a = np.linalg.norm(tr - br)
    height_b = np.linalg.norm(tl - bl)
    max_height = int(max(height_a, height_b))

    max_width = max(1, max_width)
    max_height = max(1, max_height)

    dst = np.array(
        [
            [0, 0],
            [max_width - 1, 0],
            [max_width - 1, max_height - 1],
            [0, max_height - 1],
        ],
        dtype="float32",
    )

    matrix = cv2.getPerspectiveTransform(rect, dst)
    warped = cv2.warpPerspective(image, matrix, (max_width, max_height))
    return warped


def detect_receipt_contour(image: np.ndarray) -> Optional[np.ndarray]:
    """
    レシートらしい輪郭(四角形)を探す。

    手順:
    1) グレースケール化
    2) ノイズ軽減
    3) Cannyでエッジ抽出
    4) 輪郭抽出
    5) 面積の大きい順に四角形候補を探す
    """
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)

    edges = cv2.Canny(blur, 60, 180)

    # エッジの切れ目を少し埋める
    kernel = np.ones((3, 3), np.uint8)
    edges = cv2.dilate(edges, kernel, iterations=1)
    edges = cv2.erode(edges, kernel, iterations=1)

    contours, _ = cv2.findContours(edges, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    if not contours:
        return None

    h, w = image.shape[:2]
    image_area = float(h * w)

    # 面積の大きい輪郭から順に検査
    for c in sorted(contours, key=cv2.contourArea, reverse=True):
        area = cv2.contourArea(c)
        if area < image_area * 0.08:
            # 小さすぎる輪郭は除外
            continue

        peri = cv2.arcLength(c, True)
        approx = cv2.approxPolyDP(c, 0.02 * peri, True)

        if len(approx) == 4:
            return approx.reshape(4, 2).astype("float32")

    return None


def fallback_bounding_crop(image: np.ndarray) -> np.ndarray:
    """
    四角形が取れなかった場合のフォールバック。
    
    背景との明るさ差でざっくり前景領域を拾って外接矩形で切る。
    """
    gray = cv2.cvtColor(image, cv2.COLOR_BGR2GRAY)
    blur = cv2.GaussianBlur(gray, (5, 5), 0)

    # 自動二値化(大津)
    _, thresh = cv2.threshold(blur, 0, 255, cv2.THRESH_BINARY + cv2.THRESH_OTSU)

    # レシートが白く、背景が暗い想定。
    # 背景が白いケースもあるので両方試して大きい方を採用。
    contours_w, _ = cv2.findContours(thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    contours_b, _ = cv2.findContours(255 - thresh, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)

    candidates = []
    if contours_w:
        candidates.append(max(contours_w, key=cv2.contourArea))
    if contours_b:
        candidates.append(max(contours_b, key=cv2.contourArea))

    if not candidates:
        return image

    best = max(candidates, key=cv2.contourArea)
    x, y, w, h = cv2.boundingRect(best)

    # 異常値ガード
    if w < 20 or h < 20:
        return image

    return image[y : y + h, x : x + w]


def add_margin_and_clip(
    crop: np.ndarray,
    original_shape: Tuple[int, int],
    margin: int,
) -> np.ndarray:
    """
    切り出し結果に少し余白を追加する。
    
    ここでは単純に画像枠を足すのではなく、周囲に白い余白を追加する。
    """
    if margin <= 0:
        return crop

    # 白背景を足す
    return cv2.copyMakeBorder(
        crop,
        top=margin,
        bottom=margin,
        left=margin,
        right=margin,
        borderType=cv2.BORDER_CONSTANT,
        value=(255, 255, 255),
    )


def process_image(image: np.ndarray, use_deskew: bool, margin: int) -> np.ndarray:
    """
    1枚分のメイン処理。
    - 輪郭が取れれば透視補正付きで切り出し
    - 取れなければフォールバック切り出し
    """
    pts = detect_receipt_contour(image)

    if pts is not None and use_deskew:
        cropped = four_point_transform(image, pts)
    elif pts is not None:
        # 傾き補正なしの場合は外接矩形で切る
        x, y, w, h = cv2.boundingRect(pts.astype(np.int32))
        cropped = image[y : y + h, x : x + w]
    else:
        cropped = fallback_bounding_crop(image)

    cropped = add_margin_and_clip(cropped, image.shape[:2], margin)
    return cropped


def imread_unicode(path: Path) -> Optional[np.ndarray]:
    """
    日本語パスでも安定して画像を読むためのラッパー。
    cv2.imread は環境によって文字化けするので、fromfile + imdecode を使う。
    """
    try:
        data = np.fromfile(str(path), dtype=np.uint8)
        if data.size == 0:
            return None
        return cv2.imdecode(data, cv2.IMREAD_COLOR)
    except Exception:
        return None


def imwrite_unicode(path: Path, image: np.ndarray) -> bool:
    """
    日本語パスでも安定して保存するためのラッパー。
    """
    suffix = path.suffix.lower() if path.suffix else ".jpg"
    ext = suffix if suffix in IMAGE_EXTENSIONS else ".jpg"
    if ext == ".jpg":
        ext = ".jpeg"
    if ext == ".tif":
        ext = ".tiff"
    try:
        ok, encoded = cv2.imencode(ext, image)
        if not ok:
            return False
        encoded.tofile(str(path))
        return True
    except Exception:
        return False


def main() -> int:
    args = parse_args()

    input_dir = Path(args.input)
    output_dir = Path(args.output)

    if not input_dir.exists() or not input_dir.is_dir():
        print(f"入力フォルダが見つかりません: {input_dir}")
        return 1

    output_dir.mkdir(parents=True, exist_ok=True)

    files = list(iter_images(input_dir))
    if not files:
        print(f"画像が見つかりませんでした: {input_dir}")
        return 1

    ok = 0
    ng = 0

    for src in files:
        image = imread_unicode(src)
        if image is None:
            print(f"[NG] 読み込み失敗: {src.name}")
            ng += 1
            continue

        try:
            result = process_image(
                image=image,
                use_deskew=(not args.no_deskew),
                margin=args.margin,
            )

            dst = output_dir / src.name
            success = imwrite_unicode(dst, result)
            if success:
                print(f"[OK] {src.name} -> {dst.name}")
                ok += 1
            else:
                print(f"[NG] 保存失敗: {src.name}")
                ng += 1
        except Exception as exc:
            print(f"[NG] 処理失敗: {src.name} ({exc})")
            ng += 1

    print("---")
    print(f"完了: OK={ok}, NG={ng}, TOTAL={len(files)}")
    print(f"出力先: {output_dir.resolve()}")
    return 0 if ok > 0 else 1


if __name__ == "__main__":
    raise SystemExit(main())
