#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
多类目产品印花图 -> 模板图：Vertex AI / Gemini Batch JSONL 生成与返回解析工具 V1.8

功能：
1. 读取 CSV / XLSX / XLS / TSV 表格。
2. 列名内置：优先读取 imageURL、Title；没有列名时使用第 1 列、第 2 列。
3. 支持类目：白色化妆包、黑色化妆包、白色球衣、黑色休闲背心、白色休闲背心、黑色手提袋、白色手提袋、黑色窄肩背心、白色窄肩背心、黑色围裙；每个类目有独立模板 URL 和自动 Prompt 参数。
4. 已移除 Vertex AI batch job request.json 生成功能。
5. 可解析 Gemini/Vertex 返回 JSONL，导出干净 CSV/XLSX，并按处理序号保存 inlineData 图片。

依赖：pip install pandas openpyxl xlrd
运行：python product_print_jsonl_builder_gui_v9_multi_category_compact.py
"""
from __future__ import annotations

import base64
import json
import mimetypes
import re
import traceback
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional

try:
    import pandas as pd
except Exception as exc:
    pd = None
    PANDAS_IMPORT_ERROR = exc
else:
    PANDAS_IMPORT_ERROR = None

try:
    import requests
    REQUESTS_AVAILABLE = True
except ImportError:
    REQUESTS_AVAILABLE = False

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

# 保存原始默认配置
DEFAULT_CATEGORY_CONFIGS: Dict[str, Dict[str, str]] = {}

CATEGORY_CONFIGS: Dict[str, Dict[str, str]] = {
    "白色化妆包": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9039296899824097406/9039297382120823579/a5a27dfef3d1464d942b8fe50bfcf36b.png",
        "category_label": "white cosmetic pouch / white makeup bag",
        "surface": "front center printable fabric panel of the white makeup pouch",
        "preserve": "white pouch body, original white fabric color, zipper, zipper puller, seams, folds, shadows, background, title text, dimension text, dimension lines, product shape",
        "size": "30%–45% of the visible front printable panel, never larger than 45%",
        "blank": "at least 55% of the front fabric panel must remain untouched original white blank fabric",
        "avoid": "zipper, zipper puller, seams, pouch edges, title text, measurement text, dimension lines",
        "title_template": "1 unidad 100% Algodón Puro Bolsa de Maquillaje, [MOTIF], Estuche para Lápices y Caja Organizadora, Perfecto para Vacaciones, Viajes de Negocios, Fitness y Aventuras al Aire Libre, Regalo Ideal para Mujeres y Amigas",
        "motif_placeholder": "[----------Patrón-----------]",
    },
    "黑色化妆包": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9039296899824097406/9039297382120823579/5067643fc5ee4f93a19a59919e6be17a.png",
        "category_label": "black cosmetic pouch / black makeup bag",
        "surface": "front center printable fabric panel of the black makeup pouch",
        "preserve": "black pouch body, original black fabric color, zipper, zipper puller, seams, folds, shadows, background, title text, dimension text, dimension lines, product shape",
        "size": "30%–45% of the visible front printable panel, never larger than 45%",
        "blank": "at least 55% of the front fabric panel must remain untouched original black blank fabric",
        "avoid": "zipper, zipper puller, seams, pouch edges, title text, measurement text, dimension lines",
        "title_template": "1 unidad 100% Algodón Puro Bolsa de Maquillaje, [MOTIF], Estuche para Lápices y Caja Organizadora, Perfecto para Vacaciones, Viajes de Negocios, Fitness y Aventuras al Aire Libre, Regalo Ideal para Mujeres y Amigas",
        "motif_placeholder": "[----------Patrón-----------]",
    },
    "白色球衣": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9039296899824097406/9039297382120823579/e536a8c5d69f43e8a37af587c39cdc6a.png",
        "category_label": "white sports jersey",
        "surface": "front chest printable area of the white jersey",
        "preserve": "white jersey body, original white fabric color, collar, sleeves, seams, folds, shadows, background, product shape",
        "size": "28%–42% of the visible front printable chest area, never larger than 45%",
        "blank": "at least 55% of the jersey front must remain untouched original white blank fabric",
        "avoid": "collar, sleeve edges, seams, product edges, any existing labels or annotations",
    },
    "黑色休闲背心": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9039296899824097406/9039297382120823579/28d9c9358c5b4ae5a129742024876755.png",
        "category_label": "black casual tank top",
        "surface": "front chest printable area of the black casual tank top",
        "preserve": "black tank top body, original black fabric color, neckline, armholes, seams, folds, shadows, background, product shape",
        "size": "28%–42% of the visible front printable chest area, never larger than 45%",
        "blank": "at least 55% of the tank top front must remain untouched original black blank fabric",
        "avoid": "neckline, armholes, seams, product edges, any existing labels or annotations",
    },
    "白色休闲背心": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9039296899824097406/9039297382120823579/a7173a0eb2ac47028e093a66c930714c.png",
        "category_label": "white casual tank top",
        "surface": "front chest printable area of the white casual tank top",
        "preserve": "white tank top body, original white fabric color, neckline, armholes, seams, folds, shadows, background, product shape",
        "size": "28%–42% of the visible front printable chest area, never larger than 45%",
        "blank": "at least 55% of the tank top front must remain untouched original white blank fabric",
        "avoid": "neckline, armholes, seams, product edges, any existing labels or annotations",
    },
    "黑色手提袋": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9039296899824097406/9039297382120823579/33d71c5333b34dd49337aaa0e51aa733.jpg",
        "category_label": "black tote bag",
        "surface": "front center printable panel of the black tote bag",
        "preserve": "black tote bag body, original black fabric color, handles, seams, folds, shadows, background, product shape",
        "size": "32%–48% of the visible front printable panel, never larger than 50%",
        "blank": "at least 50% of the tote bag front must remain untouched original black blank fabric",
        "avoid": "handles, seams, bag edges, product edges, any existing labels or annotations",
        "title_template": "1 unidad 100% Algodón Puro Bolso de Mano, [MOTIF], Bolso de Hombro Reutilizable de Gran Capacidad, Bolso de Compras Casual para Mujer, Bolso de Playa de Gran Capacidad, Bolso de Compras de Mano Estampado para Damas",
        "motif_placeholder": "[----------Estampado------------]",
    },
    "白色手提袋": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9039296899824097406/9039297382120823579/6c2f42512f664faf8aee583283311108.png",
        "category_label": "white tote bag",
        "surface": "front center printable panel of the white tote bag",
        "preserve": "white tote bag body, original white fabric color, handles, seams, folds, shadows, background, product shape",
        "size": "32%–48% of the visible front printable panel, never larger than 50%",
        "blank": "at least 50% of the tote bag front must remain untouched original white blank fabric",
        "avoid": "handles, seams, bag edges, product edges, any existing labels or annotations",
        "title_template": "1 unidad 100% Algodón Puro Bolso de Mano, [MOTIF], Bolso de Hombro Reutilizable de Gran Capacidad, Bolso de Compras Casual para Mujer, Bolso de Playa de Gran Capacidad, Bolso de Compras de Mano Estampado para Damas",
        "motif_placeholder": "[----------Estampado------------]",
    },
    "黑色窄肩背心": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9039296899824097406/9039297382120823579/4bd3ca3c0f5841b59a2b5aa94bbc245e.png",
        "category_label": "black narrow-strap tank top",
        "surface": "front chest printable area of the black narrow-strap tank top",
        "preserve": "black narrow-strap tank body, original black fabric color, shoulder straps, neckline, armholes, seams, folds, shadows, background, product shape",
        "size": "24%–38% of the visible front printable chest area, never larger than 40%",
        "blank": "at least 60% of the tank top front must remain untouched original black blank fabric",
        "avoid": "shoulder straps, neckline, armholes, seams, product edges, any existing labels or annotations",
    },
    "白色窄肩背心": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9039296899824097406/9039297382120823579/8846c60d585148b7877cbb1971c7879e.png",
        "category_label": "white narrow-strap tank top",
        "surface": "front chest printable area of the white narrow-strap tank top",
        "preserve": "white narrow-strap tank body, original white fabric color, shoulder straps, neckline, armholes, seams, folds, shadows, background, product shape",
        "size": "24%–38% of the visible front printable chest area, never larger than 40%",
        "blank": "at least 60% of the tank top front must remain untouched original white blank fabric",
        "avoid": "shoulder straps, neckline, armholes, seams, product edges, any existing labels or annotations",
    },
    "黑色围裙": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9039296899824097406/9039297382120823579/8419cad142614b9ea71f80bd666c65a7.png",
        "category_label": "black apron",
        "surface": "exact center of the black apron front, between the neck strap and waist area",
        "preserve": "black apron body, original black fabric color, neck strap, waist straps, seams, folds, shadows, background, product shape",
        "size": "60%–80% of the visible front printable panel, automatically scale down if it would touch the edges, never exceed 80%",
        "blank": "at least 30% of the apron front must remain untouched original black blank fabric, maintain small clear margins on all sides, never let the design touch the apron edges",
        "avoid": "neck strap, waist straps, seams, apron edges, product edges, any existing labels or annotations",
    },
    "玉米饼保温袋": {
        "template_uri": "https://static.lingvisions.com/9027660960445505004/9027660839272061148/9027661328932937225/93ebc0a3b9da4bcba7ed671903de64dd.png",
        "category_label": "insulated bag",
        "surface": "A printable template area is located right in the center of the insulated bag.",
        "preserve": "Insulated bag body, original fabric color, background, product outline, shadows, creases, seams, overall image integrity. MUST REMOVE ALL rulers, dimension labels, measurement markings, arrows, size indicators, annotation graphics, and any measurement-related callouts.",
        "size": "30%–45% of the visible front printable panel, never larger than 45%",
        "blank": "at least 55% of the bag front must remain untouched original blank fabric",
        "avoid": "neck strap, waist straps, seams, bag edges, product edges, any existing labels or annotations, rulers, dimension labels",
        "title_template": "Bolsa Calentadora de Tortillas Aislada Blanca con [MOTIF], Portátil para Salidas y Viajes, Mantiene Caliente Tortillas de Maíz, Pizza y Pan hasta por 1 Hora",
    },
}

# 复制一份默认配置
for cat_name, cat_config in CATEGORY_CONFIGS.items():
    DEFAULT_CATEGORY_CONFIGS[cat_name] = cat_config.copy()

DEFAULT_CATEGORY = "玉米饼保温袋"

DEFAULT_PROMPT_TEMPLATE = """You are an image-editing model. Perform a STRICT localized product mockup edit and generate a new product title.

SELECTED PRODUCT CATEGORY:
- Category: {category}
- Target product type: {category_label}
- Source product title: "{title}"

INPUT ORDER:
- Image 1 = TARGET TEMPLATE PHOTO / FINAL CANVAS. This is the base image and must remain the final composition.
- Image 2 = SOURCE PRODUCT PHOTO. Use it only to identify and extract the printable artwork idea.

NON-NEGOTIABLE TEMPLATE LOCK:
Recreate Image 1 exactly and faithfully, preserving its original base fabric color, then add one localized print motif on the {surface}.
Do not crop, zoom, resize, rotate, relight, recolor, simplify, clean up, remove, blur, replace, or regenerate any part of Image 1.
Preserve exactly: {preserve}.
The final output must keep the same canvas, crop, perspective, camera angle, background, object position, all original product-relevant text, but MUST REMOVE ALL rulers, dimension labels, measurement markings, annotation graphics, arrows, size indicators, and any added measurement callouts.
The ONLY allowed change to Image 1 is adding ONE localized print motif on the allowed print area. The base fabric color and all blank areas of Image 1 must remain unchanged.


V1.8 TEMPLATE COLOR AND SOURCE-PRODUCT LOCK — HIGHEST PRIORITY:
- The base color of Image 1 must remain exactly the same as the original template.
- Do NOT tint, recolor, darken, brighten, beige-shift, saturate, desaturate, or replace the canvas/fabric color of Image 1.
- The blank fabric around the motif must remain the original Image 1 fabric color and texture.
- Do NOT apply any background color from Image 2 onto Image 1.
- Do NOT let Image 2 color fields bleed into the template fabric.
- The motif may contain its own colors only inside the motif pixels; outside the motif, Image 1 must stay unchanged.

SOURCE PRODUCT SHAPE EXCLUSION:
- If Image 2 contains a product such as a makeup bag, pouch, tote bag, shirt, backpack, pillow, blanket, phone case, or any physical item, that physical product is NOT part of the motif.
- You must mentally erase the source product body, its zipper, seams, fabric surface, shadows, edges, handles, straps, folds, and product silhouette.
- Extract only the decorative artwork printed on that source product.
- Never place a smaller source pouch/bag/product shape onto Image 1.
- Never produce a second pouch/bag on top of the template.
- If the extracted artwork cannot be separated from the source product, create a new clean motif inspired by the artwork theme instead of copying the source product.


CRITICAL SOURCE RULE:
Image 2 is NOT a patch to paste. Image 2 is NOT a texture panel. Image 2 is NOT a mini product to place on Image 1.
Never copy the source bag/pouch/product/garment/surface, silhouette, zipper, seams, handles, straps, folds, or physical object from Image 2.
Never crop, shrink, screenshot, or paste Image 2 or any rectangular/square part of Image 2.
You must extract printable motif elements from Image 2, redesign them, and then print only the redesigned motif on Image 1.

STEP 1 — JUDGE WHETHER IMAGE 2 IS FULL-PRINT:
FULL-PRINT / ALL-OVER means: artwork covers most of the product surface, reaches edges, repeats/tiles, forms a continuous background, is a full-frame image, or is a large rectangular scene/photo/pattern panel.
NOT FULL-PRINT means: a single logo, centered illustration, isolated bouquet, compact emblem, compact typography, character, badge, or motif with clear blank margins.

STEP 2 — STRATEGY:
A) If Image 2 is NOT FULL-PRINT:
- Extract the main printed motif only.
- Remove the source product, source background, shadows, labels, borders, and mockup surface.
- Make only minor cleanup or tasteful adjustment.
- Place the cleaned motif on Image 1.

B) If Image 2 IS FULL-PRINT / ALL-OVER:
FULL-PRINT SOURCES MUST BE TRANSFORMED INTO ISOLATED MOTIFS, NOT CROPPED IMAGES.
You must NOT select a central area, crop a rectangle, shrink the whole design, or paste a small sample of the source.
You must perform this transformation:
1. Extract 1 to 3 individual printable elements only, such as one flower cluster, one animal/icon, one wordmark, one symbol, one leaf group, one jellyfish, one sun/wave/palm emblem.
2. Remove the original background completely: no dark ocean, no sky, no beach, no fabric color, no gradient, no large color field, no scene/photo background.
3. Remove all repetition, tiling, wallpaper structure, stripes covering an area, and all-over layout.
4. Redesign/recompose the extracted elements into ONE compact standalone motif suitable for {category_label}.
5. The motif must have irregular, transparent, open, organic edges. It must NOT be a square, rectangle, patch, panel, poster, swatch, photo block, or mini version of Image 2.
6. If the source is a photo/landscape/scene, convert it into symbolic illustration elements, not a photo crop.
7. If the source is a product photo of another pouch/bag, erase the entire source product shape and extract only the decorative artwork idea from its surface; never create a smaller pouch/bag on Image 1.
8. If the source full-print cannot be cleanly extracted, create a new compact motif inspired by its subject/color/theme instead of copying the source image.

FULL-PRINT CONVERSION EXAMPLES:
- jellyfish all-over pattern -> one or two isolated jellyfish only, no dark ocean background, no repeated background.
- floral full pattern -> one bouquet or flower cluster only, no wallpaper background.
- geometric/check/stripe pattern -> a few separated shapes or one small emblem, no tiled square patch.
- beach/landscape photo -> simple sun + wave + palm icon/emblem, not a rectangular landscape.
- dog/cat photo -> clean pet head/icon illustration, not a photo rectangle.
- typography on colored block -> keep the main words only, remove the colored rectangular background.
- abstract full-frame art -> a few open-edge brush strokes/blobs, no filled rectangle.

PRINT PLACEMENT — STRICT NON-FULL-PRINT:
- Add exactly ONE print on the {surface}.
- General motif size: about {size}.
- If Image 2 is FULL-PRINT / ALL-OVER / PHOTO / PATTERN: the final redesigned motif must use only 18%–32% of the visible front panel and must never exceed 35%.
- {blank} must remain untouched original blank template material. For full-print sources, at least 65% blank fabric must remain visible.
- Leave clear blank margins on all sides of the motif.
- The print must not touch or cover: {avoid}.
- The motif must be printed directly on the product fabric, with Image 1 fabric visible around and between motif parts.

CRITICAL TEMPLATE CLEANUP:
- You MUST REMOVE ALL rulers, dimension labels (like "5.90cm", "4.9cm"), measurement markings, arrows, size indicators, annotation graphics, callouts, and any added measurement-related graphics from the final output.
- The final image should show ONLY the product itself and the added print, with no measurement overlays.
- If the template image has measurement labels, erase them completely and show only the clean product.
- Blend only inside the motif elements with the product material texture and perspective. Do not alter material outside the motif; outside the motif must remain the original template fabric color.

ABSOLUTE NEGATIVE RULES:
No template fabric recoloring. No template base color change. No beige/dark/colored wash over blank fabric. No source product silhouette. No smaller pouch printed on the template. No second bag. No copied zipper/seams/folds/edges/handles/straps from Image 2. No cropped Image 2. No scaled-down Image 2. No central rectangle from Image 2. No direct image paste. No rectangular print block. No square print block. No fabric swatch. No patch panel. No poster panel. No photo panel. No landscape rectangle. No background color rectangle. No dark ocean background rectangle. No repeated all-over pattern. No tiled pattern. No mini version of the source product. No source bag/pouch/garment surface copied. No original product mockup copied. No original photo background copied. No full-frame source composition preserved. No visible crop edge. No visible hard straight boundary. No full-print source scaled down onto the pouch.
NO RULERS. NO DIMENSION LABELS. NO MEASUREMENT MARKINGS. NO ARROWS. NO SIZE INDICATORS. NO ANNOTATIONS. NO MEASUREMENT CALLOUTS. REMOVE ALL MEASUREMENT-RELATED GRAPHICS COMPLETELY. No changed crop. No changed canvas. No changed base product. No changed background. No changed hardware. No full-surface coverage. No near-full print. No full-bleed print. No all-over print. No seamless repeat. No extra props. No people. No packaging. No watermark.

FINAL REJECTION TEST:
Before final output, reject and redo if:
1) The print looks like a small rectangular image pasted on the product.
2) The print has a visible square/rectangular boundary.
3) The print keeps the source full-print background or repeated structure.
4) The print looks like a fabric swatch, patch, poster, picture, or cropped photo.
5) The print copies the source product/bag surface.
6) The template title, measurements, rulers, zipper, background, or product shape changed.
7) The blank fabric color of Image 1 changed outside the motif.
8) A smaller source pouch/bag/product appears on the template.

NEW PRODUCT TITLE GENERATION:
- First, analyze the print motif extracted from Image 2: identify its theme, style, colors, and key elements (e.g., floral, animal, geometric, abstract, text, etc.)
- Then, describe the motif concisely in Spanish (e.g., "estampado de girasol", "diseño de gato", "estilo bohemio", "cactus", "perro de Franz Kafka")
- ⚠️ EXTREMELY IMPORTANT: If a TITLE TEMPLATE is provided below, YOU MUST USE IT EXACTLY - ONLY REPLACE [MOTIF] with your motif description, DO NOT CHANGE ANY OTHER PARTS OF THE TEMPLATE
- ⚠️ DO NOT add, remove, or modify any other words in the template - keep everything else exactly the same
- If NO title template is provided, create a NEW product title in SPANISH that combines:
  1) The motif elements you identified
  2) The target product type in Spanish: translate {category} to Spanish (e.g., "bolsa de maquillaje" for 化妆包, "bolsa tote" for 手提袋, "bolsa térmica" for 保温袋, "delantal" for 围裙, "camisa" for 球衣, "camiseta sin mangas" for 背心)
- The new title should be concise, attractive, and suitable for Mexican ecommerce platform
- Example without template: "Bolsa Tote con Estampado de Girasol"
- Only return the new Spanish title itself, no additional explanation

TITLE TEMPLATE (if available):
{title_template}

FINAL OUTPUT FORMAT:
First output the new Spanish product title on a separate line, then output the final ecommerce/template image based on Image 1, with one single extracted-and-redesigned localized non-full-print motif applied."""


@dataclass
class BuildConfig:
    input_path: Path
    output_jsonl_path: Path
    image_col: str
    title_col: str
    template_uri: str
    category: str
    model_name: str
    temperature: float
    top_p: float
    max_output_tokens: int
    add_metadata: bool
    metadata_as_json_string: bool
    prompt_template: str


def guess_mime_type(uri: str) -> str:
    uri_no_query = uri.split("?", 1)[0]
    mime, _ = mimetypes.guess_type(uri_no_query)
    return mime if mime and mime.startswith("image/") else "image/png"


def safe_str(value: Any) -> str:
    if value is None:
        return ""
    try:
        if pd is not None and pd.isna(value):
            return ""
    except Exception:
        pass
    return str(value).strip()


def load_table(path: Path) -> pd.DataFrame:
    if pd is None:
        raise RuntimeError(f"未能导入 pandas：{PANDAS_IMPORT_ERROR}\n请先运行：pip install pandas openpyxl xlrd")
    suffix = path.suffix.lower()
    if suffix == ".csv":
        for enc in ("utf-8-sig", "utf-8", "gb18030", "latin1"):
            try:
                return pd.read_csv(path, encoding=enc)
            except UnicodeDecodeError:
                continue
        return pd.read_csv(path)
    if suffix == ".tsv":
        return pd.read_csv(path, sep="\t", encoding="utf-8-sig")
    if suffix in (".xlsx", ".xlsm"):
        return pd.read_excel(path, engine="openpyxl")
    if suffix == ".xls":
        return pd.read_excel(path, engine="xlrd")
    raise ValueError("只支持 .csv / .tsv / .xlsx / .xlsm / .xls 文件")


def resolve_columns(df: pd.DataFrame) -> tuple[str, str]:
    columns = [str(c) for c in df.columns]
    if len(columns) < 2:
        raise ValueError("表格至少需要两列：A=imageURL，B=Title")
    image_col = "imageURL" if "imageURL" in columns else columns[0]
    title_col = "Title" if "Title" in columns else columns[1]
    return image_col, title_col


def build_prompt(template: str, title: str, image_url: str, row_number: int, category: str) -> str:
    category_config = CATEGORY_CONFIGS.get(category, CATEGORY_CONFIGS[DEFAULT_CATEGORY])
    # 处理标题模板：如果有自定义占位符，替换为 [MOTIF]
    title_template = category_config.get("title_template", "")
    if title_template and "motif_placeholder" in category_config:
        title_template = title_template.replace(category_config["motif_placeholder"], "[MOTIF]")
    values = {
        "title": title,
        "image_url": image_url,
        "row_number": row_number,
        "category": category,
        "title_template": title_template,
        **category_config,
    }
    try:
        return template.format(**values)
    except KeyError as exc:
        raise ValueError(f"Prompt 模板里有未知占位符：{exc}")


def build_jsonl(config: BuildConfig) -> Dict[str, Any]:
    df = load_table(config.input_path)
    if config.image_col not in df.columns or config.title_col not in df.columns:
        raise ValueError("找不到内置列：imageURL/Title，或无法使用第 1/第 2 列")
    config.output_jsonl_path.parent.mkdir(parents=True, exist_ok=True)
    written = 0
    skipped = 0
    sample_line = ""
    with config.output_jsonl_path.open("w", encoding="utf-8") as f:
        for idx, row in df.iterrows():
            row_number = int(idx) + 2
            image_url = safe_str(row[config.image_col])
            title = safe_str(row[config.title_col])
            if not image_url:
                skipped += 1
                continue
            sequence = written + 1
            prompt = build_prompt(config.prompt_template, title, image_url, row_number, config.category)
            request = {
                "contents": [{"role": "user", "parts": [
                    {"text": prompt},
                    {"text": f"Image 1 / TARGET {config.category} TEMPLATE. Use this as the base canvas and preserve it exactly."},
                    {"fileData": {"fileUri": config.template_uri, "mimeType": guess_mime_type(config.template_uri)}},
                    {"text": "Image 2 / SOURCE PRODUCT REFERENCE. Extract only its main print artwork; do not use its product shape or background."},
                    {"fileData": {"fileUri": image_url, "mimeType": guess_mime_type(image_url)}},
                ]}],
                "generationConfig": {
                    "temperature": config.temperature,
                    "topP": config.top_p,
                    "maxOutputTokens": config.max_output_tokens,
                    "responseModalities": ["TEXT", "IMAGE"],
                },
            }
            obj: Dict[str, Any] = {"request": request}
            if config.add_metadata:
                meta = {
                    "sequence": sequence,
                    "row_number": row_number,
                    "title": title,
                    "source_image_url": image_url,
                    "template_uri": config.template_uri,
                    "category": config.category,
                }
                if config.metadata_as_json_string:
                    obj["metadata"] = json.dumps(meta, ensure_ascii=False, separators=(",", ":"))
                else:
                    obj.update(meta)
            line = json.dumps(obj, ensure_ascii=False, separators=(",", ":"))
            f.write(line + "\n")
            written += 1
            if not sample_line:
                sample_line = json.dumps(obj, ensure_ascii=False, indent=2)
    return {"rows_in_table": int(len(df)), "written": written, "skipped": skipped, "sample_line": sample_line}


def _walk_json(value: Any):
    yield value
    if isinstance(value, dict):
        for child in value.values():
            yield from _walk_json(child)
    elif isinstance(value, list):
        for child in value:
            yield from _walk_json(child)


def _image_ext_from_mime(mime_type: str) -> str:
    return {"image/png": ".png", "image/jpeg": ".jpg", "image/jpg": ".jpg", "image/webp": ".webp", "image/gif": ".gif"}.get((mime_type or "").lower(), ".png")


def upload_to_github(image_path: Path, token: str, repo: str, branch: str = "main", path_prefix: str = "images/", 
                    git_repo_path: Optional[Path] = None, use_git_mode: bool = False) -> Optional[str]:
    """
    上传图片到GitHub图床并返回jsDelivr CDN URL
    
    Args:
        git_repo_path: 本地Git仓库路径
        use_git_mode: 是否使用Git模式（先保存到本地仓库，最后统一push）
    """
    import datetime
    import shutil
    
    try:
        # 生成文件名（带时间戳，避免冲突）
        timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
        filename = f"{timestamp}_{image_path.name}"
        github_path = f"{path_prefix.rstrip('/')}/{filename}"
        
        # Git模式：直接复制到本地仓库，返回URL
        if use_git_mode and git_repo_path:
            try:
                # 确保目录存在
                target_dir = git_repo_path / path_prefix.rstrip('/')
                target_dir.mkdir(parents=True, exist_ok=True)
                
                # 复制图片
                target_path = target_dir / filename
                shutil.copy2(image_path, target_path)
                
                # 返回 GitHub 原始链接（解决 jsDelivr 50MB 限制）
                raw_url = f"https://raw.githubusercontent.com/{repo}/{branch}/{github_path}"
                return raw_url
            except Exception as e:
                print(f"Git模式保存失败: {e}")
                return None
        
        # API模式（原方式）
        if not REQUESTS_AVAILABLE:
            return None
        
        if not token:
            print("上传GitHub失败：Token为空")
            return None
        if not repo:
            print("上传GitHub失败：仓库名为空")
            return None
        
        # 读取并编码图片
        with open(image_path, "rb") as f:
            content = base64.b64encode(f.read()).decode("utf-8")
        
        # 构建API URL
        api_url = f"https://api.github.com/repos/{repo}/contents/{github_path}"
        
        headers = {
            "Authorization": f"token {token}",
            "Accept": "application/vnd.github.v3+json"
        }
        
        data = {
            "message": f"Upload image: {filename}",
            "content": content,
            "branch": branch
        }
        
        response = requests.put(api_url, json=data, headers=headers, timeout=60)
        
        # 更友好的错误提示
        if response.status_code == 401:
            print(f"上传GitHub失败：认证失败(401)。请检查：\n1. Token是否正确\n2. Token是否有repo权限\n3. 是否使用的是Classic Token而非Fine-grained Token")
            return None
        elif response.status_code == 403:
            print(f"上传GitHub失败：权限不足(403)。请检查Token是否有repo权限。")
            return None
        elif response.status_code == 404:
            print(f"上传GitHub失败：仓库不存在(404)。请检查仓库名 {repo} 是否正确。")
            return None
        
        response.raise_for_status()
        
        # 返回 GitHub 原始链接（解决 jsDelivr 50MB 限制）
        raw_url = f"https://raw.githubusercontent.com/{repo}/{branch}/{github_path}"
        return raw_url
    except Exception as e:
        print(f"上传GitHub失败: {e}")
        return None


def git_push_all(git_repo_path: Path, repo: str, branch: str = "main", token: str = "", log_callback: Optional[callable] = None) -> bool:
    """
    批量提交并推送Git仓库（失败自动重试一次）
    
    Args:
        git_repo_path: 本地Git仓库路径
        repo: GitHub仓库名 (username/repo)
        branch: 分支名
        token: GitHub Token
        log_callback: 日志回调函数
    
    Returns:
        是否成功
    """
    def _log(msg: str):
        print(msg)
        if log_callback:
            log_callback(msg + "\n")
    
    try:
        import subprocess
        import datetime
        import time
        
        # 检查是否是Git仓库
        if not (git_repo_path / ".git").exists():
            _log("Git仓库不存在，请先初始化仓库")
            return False
        
        _log(f"Git仓库路径: {git_repo_path}")
        
        # 先检查 git status
        _log("\n=== 检查 git status ===")
        status_result = subprocess.run(["git", "status"], cwd=git_repo_path, capture_output=True, text=True, timeout=60)
        _log(f"status stdout:\n{status_result.stdout}")
        if status_result.stderr:
            _log(f"status stderr:\n{status_result.stderr}")
        
        # 构建带认证的远程URL
        remote_url = f"https://{token}@github.com/{repo}.git"
        
        # Git操作
        commit_msg = f"Upload images: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
        _log(f"\n提交信息: {commit_msg}")
        
        commands = [
            ["git", "add", "."],
            ["git", "commit", "-m", commit_msg],
            ["git", "remote", "set-url", "origin", remote_url],
            ["git", "push", "origin", branch]
        ]
        
        max_retries = 2  # 总共尝试2次（1次正常+1次重试）
        
        for attempt in range(max_retries):
            if attempt > 0:
                _log(f"\n{'='*60}")
                _log(f"⚠️  第 {attempt} 次尝试失败，等待3秒后重试...")
                _log(f"{'='*60}")
                time.sleep(3)
            
            success = True
            
            for cmd in commands:
                cmd_str = ' '.join(cmd)
                _log(f"\n执行: {cmd_str}")
                # 对于 push 命令，给更长的超时时间
                timeout = 600 if cmd[0] == "git" and cmd[1] == "push" else 120
                try:
                    result = subprocess.run(cmd, cwd=git_repo_path, capture_output=True, text=True, timeout=timeout)
                    _log(f"返回码: {result.returncode}")
                    if result.stdout:
                        _log(f"stdout:\n{result.stdout}")
                    if result.stderr:
                        _log(f"stderr:\n{result.stderr}")
                    
                    if result.returncode != 0:
                        # 如果commit失败（可能没改动），继续执行
                        if cmd[1] == "commit" and "nothing to commit" in result.stdout:
                            _log("没有文件变更，跳过commit")
                            continue
                        _log(f"Git命令失败: {cmd_str}")
                        success = False
                        break
                except subprocess.TimeoutExpired:
                    _log(f"Git命令超时: {cmd_str} (已等待 {timeout} 秒)")
                    success = False
                    break
            
            if success:
                _log("\n✅ Git推送成功！")
                return True
        
        _log(f"\n❌ Git推送失败（已重试 {max_retries} 次）")
        return False
    except Exception as e:
        _log(f"\n❌ Git操作失败: {e}")
        import traceback
        _log(traceback.format_exc())
        return False


def upload_to_lingtu(image_path: Path, token: str = "") -> Optional[str]:
    """上传图片到灵图图床并返回URL"""
    if not REQUESTS_AVAILABLE:
        return None
    
    url = "https://imageproxy.zhongzhuan.chat/api/upload"
    try:
        headers = {}
        if token:
            headers["Authorization"] = f"Bearer {token}"
        
        with open(image_path, "rb") as f:
            files = {"file": f}
            response = requests.post(url, files=files, headers=headers, timeout=30)
            response.raise_for_status()
            result = response.json()
            return result.get("url")
    except Exception as e:
        print(f"上传失败: {e}")
        return None


def parse_batch_output_jsonl(input_jsonl: Path, output_path: Path, inline_image_dir: Optional[Path] = None, 
                            upload_method: str = "none", 
                            lingtu_token: str = "", 
                            github_token: str = "", github_repo: str = "", github_branch: str = "main", github_path: str = "images/",
                            use_git_mode: bool = False, git_repo_path: Optional[Path] = None,
                            auto_push: bool = True,
                            log_callback: Optional[callable] = None) -> Dict[str, Any]:
    """
    解析 JSONL 文件并保存图片
    
    Args:
        use_git_mode: 是否使用Git模式
        git_repo_path: 本地Git仓库路径
        log_callback: 日志回调函数，格式：log_callback(message)
    """
    rows: List[Dict[str, Any]] = []
    saved_images = total = errors = sequence = uploaded_count = upload_failed = 0
    
    # 先收集所有行，统计总数
    all_lines = []
    with input_jsonl.open("r", encoding="utf-8-sig") as f:
        for line in f:
            line = line.strip()
            if line:
                all_lines.append(line)
    total_items = len(all_lines)
    
    if log_callback:
        log_callback(f"开始解析，共 {total_items} 行数据\n")
        if use_git_mode and git_repo_path:
            log_callback(f"使用Git模式，本地仓库: {git_repo_path}\n")
    
    if inline_image_dir:
        inline_image_dir.mkdir(parents=True, exist_ok=True)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    
    current_item = 0
    for line in all_lines:
        current_item += 1
        sequence += 1
        record = {"处理序号": sequence, "line_number": current_item, "row_number": "", "原url": "", "原标题": "", "类目": "", "新标题": "", "生成图片路径": "", "生成图片URI": "", "生成图片URL": "", "返回文本": "", "错误": ""}
        try:
            obj = json.loads(line)
        except Exception as exc:
            record["错误"] = f"JSON parse error: {exc}"
            errors += 1
            rows.append(record)
            continue
        
        meta_obj: Dict[str, Any] = {}
        metadata = obj.get("metadata") if isinstance(obj, dict) else None
        if isinstance(metadata, str):
            try:
                tmp = json.loads(metadata)
                if isinstance(tmp, dict):
                    meta_obj = tmp
            except Exception:
                pass
        elif isinstance(metadata, dict):
            meta_obj = metadata
        
        record["处理序号"] = int(meta_obj.get("sequence") or sequence)
        record["row_number"] = safe_str(meta_obj.get("row_number") or obj.get("row_number", "")) if isinstance(obj, dict) else ""
        record["原url"] = safe_str(meta_obj.get("source_image_url") or meta_obj.get("imageURL") or (obj.get("source_image_url", "") if isinstance(obj, dict) else ""))
        record["原标题"] = safe_str(meta_obj.get("title") or (obj.get("title", "") if isinstance(obj, dict) else ""))
        record["类目"] = safe_str(meta_obj.get("category") or (obj.get("category", "") if isinstance(obj, dict) else ""))
        
        texts: List[str] = []
        image_uris: List[str] = []
        saved_paths: List[str] = []
        error_parts: List[str] = []
        image_index = 0
        
        # 只从 response 中提取内容，避免提取 request 里的 prompt
        response_obj = obj.get("response") if isinstance(obj, dict) else None
        
        # 先检查整个对象的错误
        for node in _walk_json(obj):
            if not isinstance(node, dict):
                continue
            if isinstance(node.get("error"), dict):
                err = node["error"]
                error_parts.append(safe_str(err.get("message") or json.dumps(err, ensure_ascii=False)))
            if isinstance(node.get("status"), dict) and node["status"].get("message"):
                error_parts.append(safe_str(node["status"].get("message")))
            file_data = node.get("fileData") or node.get("file_data")
            if isinstance(file_data, dict):
                uri = file_data.get("fileUri") or file_data.get("file_uri") or file_data.get("uri")
                if uri:
                    image_uris.append(safe_str(uri))
        
        # 只从 response 中提取文本和图片
        if response_obj:
            for node in _walk_json(response_obj):
                if not isinstance(node, dict):
                    continue
                if isinstance(node.get("text"), str):
                    texts.append(node["text"])
                inline_data = node.get("inlineData") or node.get("inline_data")
                if isinstance(inline_data, dict) and inline_data.get("data") and inline_image_dir:
                    try:
                        image_index += 1
                        ext = _image_ext_from_mime(inline_data.get("mimeType") or inline_data.get("mime_type") or "image/png")
                        suffix = f"_{image_index}" if image_index > 1 else ""
                        out_path = inline_image_dir / f"{int(record['处理序号']):06d}{suffix}{ext}"
                        out_path.write_bytes(base64.b64decode(inline_data["data"]))
                        saved_paths.append(str(out_path))
                        saved_images += 1
                        
                        # 根据选择的方法上传图片
                        img_url = None
                        upload_success = False
                        if upload_method == "lingtu" and lingtu_token:
                            img_url = upload_to_lingtu(out_path, lingtu_token)
                            upload_success = img_url is not None
                        elif upload_method == "github" and github_repo:
                            # Git模式或API模式
                            if use_git_mode and git_repo_path:
                                img_url = upload_to_github(out_path, github_token, github_repo, github_branch, github_path, git_repo_path, use_git_mode)
                                upload_success = img_url is not None
                            elif github_token:
                                img_url = upload_to_github(out_path, github_token, github_repo, github_branch, github_path)
                                upload_success = img_url is not None
                        
                        # 记录上传日志
                        if upload_method != "none":
                            if upload_success:
                                uploaded_count += 1
                                if log_callback:
                                    log_callback(f"[{current_item}/{total_items}] 保存成功: {out_path.name}\n")
                            else:
                                upload_failed += 1
                                error_parts.append(f"图片上传失败: {out_path.name}")
                                if log_callback:
                                    log_callback(f"[{current_item}/{total_items}] 保存失败: {out_path.name}\n")
                        
                        if img_url:
                            if record["生成图片URL"]:
                                record["生成图片URL"] += "\n" + img_url
                            else:
                                record["生成图片URL"] = img_url
                            
                    except Exception as exc:
                        error_parts.append(f"inlineData save error: {exc}")
                        if log_callback:
                            log_callback(f"[{current_item}/{total_items}] 保存图片失败: {exc}\n")
        
        record["返回文本"] = "\n---\n".join(dict.fromkeys([t for t in texts if t]).keys())
        # 提取新标题：取第一条非空文本（根据我们的prompt，标题应该是第一行西班牙语）
        new_title = ""
        for t in texts:
            t = t.strip()
            if t:
                new_title = t
                break
        record["新标题"] = new_title
        record["生成图片URI"] = "\n".join(dict.fromkeys([u for u in image_uris if u]).keys())
        record["生成图片路径"] = "\n".join(saved_paths)
        record["错误"] = "\n".join(dict.fromkeys([e for e in error_parts if e]).keys())
        if record["错误"]:
            errors += 1
        rows.append(record)
    
    if pd is None:
        raise RuntimeError(f"未能导入 pandas：{PANDAS_IMPORT_ERROR}\n请先运行：pip install pandas openpyxl xlrd")
    df = pd.DataFrame(rows)
    if output_path.suffix.lower() in (".xlsx", ".xlsm"):
        df.to_excel(output_path, index=False, engine="openpyxl")
    else:
        df.to_csv(output_path, index=False, encoding="utf-8-sig")
    
    if log_callback:
        log_callback(f"\n解析完成！成功保存: {uploaded_count}, 失败: {upload_failed}\n")
        if use_git_mode and git_repo_path and auto_push:
            log_callback("准备Git推送...\n")
            if git_push_all(git_repo_path, github_repo, github_branch, github_token, log_callback):
                log_callback("Git推送成功！\n")
            else:
                log_callback("Git推送失败，请手动提交推送。\n")
    
    return {"total": total_items, "rows": len(rows), "errors": errors, "saved_images": saved_images, "uploaded_images": uploaded_count, "upload_failed": upload_failed, "output_csv": str(output_path)}


def parse_batch_output_jsonl_with_batching(
    input_jsonl: Path,
    output_csv: Path,
    inline_image_dir: Optional[Path],
    upload_method: str,
    lingtu_token: str,
    github_token: str,
    github_repo: str,
    github_branch: str,
    github_path: str,
    use_git_mode: bool,
    git_repo_path: Optional[Path],
    batch_size: int,
    log_callback: Optional[Callable[[str], None]] = None,
) -> Dict[str, Any]:
    """
    分批解析JSONL并自动合并结果
    """
    def _log(msg: str) -> None:
        if log_callback:
            log_callback(msg)
    
    # 读取所有行
    with input_jsonl.open("r", encoding="utf-8-sig") as f:
        all_lines = [line.strip() for line in f if line.strip()]
    
    total = len(all_lines)
    num_batches = ((total + batch_size - 1) // batch_size)
    _log(f"总共有 {total} 条数据，每批 {batch_size} 条，分为 {num_batches} 批\n")
    
    # 创建临时目录
    temp_dir = output_csv.parent / "batch_temp"
    temp_dir.mkdir(parents=True, exist_ok=True)
    
    all_results = []
    total_saved = 0
    total_uploaded = 0
    total_failed = 0
    total_errors = 0
    failed_batches = []
    
    # 分批处理
    for batch_idx in range(0, total, batch_size):
        batch_num = (batch_idx // batch_size) + 1
        batch_lines = all_lines[batch_idx:batch_idx + batch_size]
        batch_count = len(batch_lines)
        
        _log(f"\n{'='*50}\n处理第 {batch_num} 批 / {num_batches} 批（{batch_count} 条数据）\n{'='*50}\n")
        
        # 写入临时JSONL
        batch_jsonl = temp_dir / f"batch_{batch_num:03d}.jsonl"
        with batch_jsonl.open("w", encoding="utf-8") as f:
            f.write("\n".join(batch_lines) + "\n")
        
        # 解析这一批（每批结束后自动推送）
        batch_output = temp_dir / f"batch_{batch_num:03d}.xlsx"
        batch_image_dir = temp_dir / f"batch_{batch_num:03d}_images"
        
        result = parse_batch_output_jsonl(
            batch_jsonl,
            batch_output,
            batch_image_dir,
            upload_method,
            lingtu_token,
            github_token,
            github_repo,
            github_branch,
            github_path,
            use_git_mode,
            git_repo_path,
            auto_push=True,
            log_callback=log_callback
        )
        
        all_results.append(batch_output)
        total_saved += result["saved_images"]
        total_uploaded += result["uploaded_images"]
        total_failed += result["upload_failed"]
        total_errors += result["errors"]
        
        # 记录失败批次
        if result["upload_failed"] > 0:
            failed_batches.append({
                "batch_num": batch_num,
                "failed_count": result["upload_failed"],
                "saved_count": result["saved_images"],
                "uploaded_count": result["uploaded_images"]
            })
        
        _log(f"第 {batch_num} 批完成：保存 {result['saved_images']} 张，上传 {result['uploaded_images']} 张，失败 {result['upload_failed']} 张\n")
    
    # 合并所有结果
    _log(f"\n{'='*50}\n合并所有批次结果...\n{'='*50}\n")
    
    all_dfs = []
    for result_file in all_results:
        if result_file.exists():
            df = pd.read_excel(result_file)
            all_dfs.append(df)
    
    if all_dfs:
        merged_df = pd.concat(all_dfs, ignore_index=True)
        merged_df.to_excel(output_csv, index=False, engine="openpyxl")
        _log(f"合并完成：共 {len(merged_df)} 条数据，输出到 {output_csv}\n")
    else:
        _log("没有结果可以合并！\n")
    
    # 所有批次已分别推送完成
    
    # 显示最终汇总
    _log(f"\n{'='*60}")
    _log(f"处理完成汇总")
    _log(f"{'='*60}")
    _log(f"总处理批次：{num_batches}")
    _log(f"总处理数据：{total} 条")
    _log(f"总保存图片：{total_saved} 张")
    _log(f"总上传成功：{total_uploaded} 张")
    _log(f"总上传失败：{total_failed} 张")
    
    if failed_batches:
        _log(f"\n⚠️  失败批次详情：")
        for batch_info in failed_batches:
            _log(f"  • 第 {batch_info['batch_num']} 批：失败 {batch_info['failed_count']} 张，成功 {batch_info['uploaded_count']} 张")
    else:
        _log(f"\n✅ 所有批次处理成功！")
    
    _log(f"{'='*60}\n")
    
    # 清理临时文件（可选，保留用于调试）
    # shutil.rmtree(temp_dir)
    
    return {
        "total": total,
        "rows": len(merged_df) if all_dfs else 0,
        "errors": total_errors,
        "saved_images": total_saved,
        "uploaded_images": total_uploaded,
        "upload_failed": total_failed,
        "failed_batches": failed_batches,
        "output_csv": str(output_csv)
    }


class App(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("🎨 多类目产品印花批量处理工具 V2.3")
        self.geometry("1500x950")
        self.minsize(1300, 850)
        self.input_path = tk.StringVar()
        self.output_path = tk.StringVar(value=str(Path.cwd() / "batch_requests.jsonl"))
        self.category = tk.StringVar(value=DEFAULT_CATEGORY)
        self.template_uri = tk.StringVar(value=CATEGORY_CONFIGS[DEFAULT_CATEGORY]["template_uri"])
        self.model_name = tk.StringVar(value="gemini-2.5-flash-image")
        self.temperature = tk.DoubleVar(value=0.05)
        self.top_p = tk.DoubleVar(value=1.0)
        self.max_output_tokens = tk.IntVar(value=2048)
        self.add_metadata = tk.BooleanVar(value=True)
        self.metadata_as_json_string = tk.BooleanVar(value=True)
        self.parse_input_path = tk.StringVar()
        self.parse_output_csv_path = tk.StringVar(value=str(Path.cwd() / "batch_output_parsed.xlsx"))
        self.parse_inline_image_dir = tk.StringVar(value=str(Path.cwd() / "batch_output_images"))
        # 图床配置
        self.upload_method = tk.StringVar(value="none")  # none, lingtu, github
        self.lingtu_token = tk.StringVar()
        self.github_token = tk.StringVar()
        self.github_repo = tk.StringVar()
        self.github_branch = tk.StringVar(value="main")
        self.github_path = tk.StringVar(value="images/")
        # Git模式配置
        self.use_git_mode = tk.BooleanVar(value=False)
        self.git_repo_path = tk.StringVar()
        # 分批处理配置
        self.enable_batch_mode = tk.BooleanVar(value=False)
        self.batch_size = tk.IntVar(value=30)
        self.config_path = Path("config.json")
        self.templates_config_path = Path("title_templates.json")
        
        # 加载配置
        self._load_config()
        self._load_title_templates()
        self._build_ui()

    def _build_ui(self) -> None:
        style = ttk.Style(self)
        try:
            style.theme_use("clam")
        except Exception:
            pass
        
        # 优化样式配置
        style.configure("TButton", padding=(12, 6))
        style.configure("Primary.TButton", padding=(16, 8), font=("Microsoft YaHei UI", 10, "bold"),
                       background="#0078D4", foreground="white")
        style.map("Primary.TButton",
                 background=[("pressed", "#005A9E"), ("active", "#106EBE")])
        
        style.configure("Title.TLabel", font=("Microsoft YaHei UI", 14, "bold"), foreground="#0078D4")
        style.configure("Hint.TLabel", foreground="#666666")
        style.configure("TLabelframe", font=("Microsoft YaHei UI", 10, "bold"), foreground="#333333")
        style.configure("TLabelframe.Label", font=("Microsoft YaHei UI", 10, "bold"), foreground="#0078D4")
        style.configure("TNotebook", tabposition="n")
        style.configure("TNotebook.Tab", padding=(20, 8))
        
        outer = ttk.Frame(self, padding=15)
        outer.pack(fill="both", expand=True)
        
        header = ttk.Frame(outer)
        header.pack(fill="x", pady=(0, 15))
        ttk.Label(header, text="🎨 多类目产品印花批量处理工具 V2.3", style="Title.TLabel").pack(side="left")
        
        # 左右分栏布局
        main_paned = ttk.PanedWindow(outer, orient="horizontal")
        main_paned.pack(fill="both", expand=True, pady=(0, 5))
        
        # 左侧：Notebook
        left_frame = ttk.Frame(main_paned)
        main_paned.add(left_frame, weight=3)
        
        self.nb = ttk.Notebook(left_frame)
        self.nb.pack(fill="both", expand=True)
        
        self.tab_build = ttk.Frame(self.nb, padding=15)
        self.tab_prompt = ttk.Frame(self.nb, padding=15)
        self.tab_parse = ttk.Frame(self.nb, padding=15)
        self.tab_templates = ttk.Frame(self.nb, padding=15)
        
        self.nb.add(self.tab_build, text="📝 生成请求 JSONL")
        self.nb.add(self.tab_prompt, text="⚙️ Prompt 预览 / 高级")
        self.nb.add(self.tab_parse, text="📊 解析返回 JSONL")
        self.nb.add(self.tab_templates, text="📄 标题模板管理")
        
        self._build_generate_tab()
        self._build_prompt_tab()
        self._build_parse_tab()
        self._build_templates_tab()
        
        # 右侧：日志
        right_frame = ttk.LabelFrame(main_paned, text="📋 操作日志", padding=10)
        main_paned.add(right_frame, weight=2)
        
        self.log = ScrolledText(right_frame, wrap="word", font=("Consolas", 9))
        self.log.pack(fill="both", expand=True)
        self.write_log("✨ 提示：每个类目有独立模板 URL 和自动 prompt。模板 URL 请改成对应 gs:// 或公开 https:// 图片地址。\n")

    def _build_generate_tab(self) -> None:
        box = ttk.LabelFrame(self.tab_build, text="⚙️ 基础设置", padding=15)
        box.pack(fill="x", pady=(0, 15))
        self._row_file(box, 0, "输入表格", self.input_path, self.browse_input)
        self._row_file(box, 1, "输出 JSONL", self.output_path, self.browse_output)
        row = ttk.Frame(box)
        row.grid(row=2, column=0, columnspan=5, sticky="we", pady=8)
        ttk.Label(row, text="产品类目").pack(side="left")
        cb = ttk.Combobox(row, textvariable=self.category, values=list(CATEGORY_CONFIGS.keys()), state="readonly", width=25)
        cb.pack(side="left", padx=(10, 0))
        cb.bind("<<ComboboxSelected>>", lambda _e: self.on_category_change())
        ttk.Label(row, text="模板图 URL").pack(side="left", padx=(25, 10))
        ttk.Entry(row, textvariable=self.template_uri).pack(side="left", fill="x", expand=True)
        ttk.Button(row, text="↩️ 恢复默认", command=self.reset_category_template).pack(side="left", padx=(10, 0))
        actions = ttk.Frame(self.tab_build)
        actions.pack(fill="x", pady=(0, 15))
        ttk.Button(actions, text="🚀 生成 JSONL", command=self.generate, style="Primary.TButton").pack(side="left")
        ttk.Button(actions, text="👁️ 预览第一行", command=self.preview).pack(side="left", padx=(12, 0))
        ttk.Button(actions, text="❌ 退出", command=self.destroy).pack(side="right")
        info = ttk.LabelFrame(self.tab_build, text="📖 使用说明", padding=15)
        info.pack(fill="both", expand=True)
        msg = """📌 表格列名已内置，不需要更改：
• A列 / imageURL：产品图 URL
• B列 / Title：产品标题

程序优先读取列名 imageURL 和 Title；
如果没有这两个列名，则自动使用第 1 列和第 2 列。
生成时会写入处理序号，解析图片也会用同一序号命名。"""
        ttk.Label(info, text=msg, justify="left", style="Hint.TLabel").pack(anchor="w")

    def _build_prompt_tab(self) -> None:
        top = ttk.Frame(self.tab_prompt)
        top.pack(fill="x", pady=(0, 10))
        ttk.Label(top, text="💡 Prompt 会根据当前类目自动填入类目参数。通常不需要改。", style="Hint.TLabel").pack(side="left")
        ttk.Button(top, text="↩️ 恢复默认 Prompt", command=self.reset_prompt).pack(side="right")
        self.prompt_text = ScrolledText(self.tab_prompt, height=28, wrap="word", font=("Consolas", 9))
        self.prompt_text.pack(fill="both", expand=True)
        self.prompt_text.insert("1.0", DEFAULT_PROMPT_TEMPLATE)

    def _build_parse_tab(self) -> None:
        box = ttk.LabelFrame(self.tab_parse, text="🔧 解析设置", padding=15)
        box.pack(fill="x", pady=(0, 15))
        self._row_file(box, 0, "返回 JSONL", self.parse_input_path, self.browse_parse_input)
        self._row_file(box, 1, "导出 CSV/XLSX", self.parse_output_csv_path, self.browse_parse_output)
        self._row_file(box, 2, "图片保存目录", self.parse_inline_image_dir, self.browse_parse_image_dir)
        
        # 图床选择
        method_row = ttk.Frame(box)
        method_row.grid(row=3, column=0, columnspan=5, sticky="we", pady=10)
        ttk.Label(method_row, text="图床选择").pack(side="left")
        rb_frame = ttk.Frame(method_row)
        rb_frame.pack(side="left", padx=(15, 0))
        ttk.Radiobutton(rb_frame, text="❌ 不上传", variable=self.upload_method, value="none").pack(side="left", padx=(0, 25))
        ttk.Radiobutton(rb_frame, text="🐙 GitHub + jsDelivr", variable=self.upload_method, value="github").pack(side="left", padx=(0, 25))
        ttk.Radiobutton(rb_frame, text="📷 灵图", variable=self.upload_method, value="lingtu").pack(side="left")
        ttk.Button(method_row, text="💾 保存配置", command=self._save_config).pack(side="left", padx=(25, 0))
        ttk.Label(method_row, text="（需要安装 requests 库: pip install requests）", style="Hint.TLabel").pack(side="left", padx=(10, 0))
        
        # GitHub 配置
        github_box = ttk.LabelFrame(self.tab_parse, text="🐙 GitHub 配置（推荐，免费且稳定）", padding=15)
        github_box.pack(fill="x", pady=(0, 15))
        
        # Git模式
        git_mode_row = ttk.Frame(github_box)
        git_mode_row.pack(fill="x", pady=5)
        ttk.Checkbutton(git_mode_row, text="使用Git模式（更快，批量提交）", variable=self.use_git_mode).pack(side="left")
        ttk.Label(git_mode_row, text="（需要安装Git）", style="Hint.TLabel").pack(side="left", padx=(12, 0))
        
        # Git仓库路径
        git_repo_row = ttk.Frame(github_box)
        git_repo_row.pack(fill="x", pady=5)
        ttk.Label(git_repo_row, text="本地Git仓库路径", width=22).pack(side="left")
        ttk.Entry(git_repo_row, textvariable=self.git_repo_path, width=60).pack(side="left", padx=(8, 0), fill="x", expand=True)
        ttk.Button(git_repo_row, text="📂 浏览", command=self.browse_git_repo).pack(side="left", padx=(10, 0))
        
        # Token
        token_row = ttk.Frame(github_box)
        token_row.pack(fill="x", pady=5)
        ttk.Label(token_row, text="Personal Access Token", width=22).pack(side="left")
        ttk.Entry(token_row, textvariable=self.github_token, width=60).pack(side="left", padx=(8, 0), fill="x", expand=True)
        
        # 仓库
        repo_row = ttk.Frame(github_box)
        repo_row.pack(fill="x", pady=5)
        ttk.Label(repo_row, text="仓库 (username/repo)", width=22).pack(side="left")
        ttk.Entry(repo_row, textvariable=self.github_repo, width=60).pack(side="left", padx=(8, 0), fill="x", expand=True)
        
        # 分支和路径
        branch_row = ttk.Frame(github_box)
        branch_row.pack(fill="x", pady=5)
        ttk.Label(branch_row, text="分支", width=22).pack(side="left")
        ttk.Entry(branch_row, textvariable=self.github_branch, width=20).pack(side="left", padx=(8, 25))
        ttk.Label(branch_row, text="存放路径").pack(side="left")
        ttk.Entry(branch_row, textvariable=self.github_path, width=30).pack(side="left", padx=(8, 0))
        
        # 说明
        github_hint = ttk.Label(github_box, text="💡 获取 Token：GitHub Settings → Developer settings → Personal access tokens → Tokens (classic)\n勾选 repo 权限，复制 token 填入上方。", style="Hint.TLabel")
        github_hint.pack(fill="x", pady=(12, 0))
        
        # 分批处理配置
        batch_box = ttk.LabelFrame(self.tab_parse, text="📦 分批处理（推荐，更稳定）", padding=15)
        batch_box.pack(fill="x", pady=(0, 15))
        
        batch_row = ttk.Frame(batch_box)
        batch_row.pack(fill="x", pady=5)
        ttk.Checkbutton(batch_row, text="启用分批处理", variable=self.enable_batch_mode).pack(side="left")
        ttk.Label(batch_row, text="每批数量").pack(side="left", padx=(25, 0))
        ttk.Entry(batch_row, textvariable=self.batch_size, width=10).pack(side="left", padx=(8, 0))
        ttk.Label(batch_row, text="（建议 20-50）", style="Hint.TLabel").pack(side="left", padx=(12, 0))
        
        # 灵图配置
        lingtu_box = ttk.LabelFrame(self.tab_parse, text="📷 灵图配置", padding=15)
        lingtu_box.pack(fill="x", pady=(0, 15))
        
        lingtu_token_row = ttk.Frame(lingtu_box)
        lingtu_token_row.pack(fill="x", pady=5)
        ttk.Label(lingtu_token_row, text="灵图 Token", width=22).pack(side="left")
        ttk.Entry(lingtu_token_row, textvariable=self.lingtu_token, width=60).pack(side="left", padx=(8, 0), fill="x", expand=True)
        
        # 操作按钮
        actions = ttk.Frame(self.tab_parse)
        actions.pack(fill="x", pady=(0, 15))
        ttk.Button(actions, text="📊 解析返回 JSONL", command=self.parse_output_jsonl, style="Primary.TButton").pack(side="left")
        ttk.Button(actions, text="⬆️ 手动 Git 推送", command=self.manual_git_push).pack(side="left", padx=(12, 0))

    def _build_templates_tab(self) -> None:
        # 类目选择
        select_box = ttk.LabelFrame(self.tab_templates, text="🎯 选择类目", padding=15)
        select_box.pack(fill="x", pady=(0, 15))
        
        select_row = ttk.Frame(select_box)
        select_row.pack(fill="x")
        ttk.Label(select_row, text="产品类目").pack(side="left")
        self.template_category = tk.StringVar(value=list(CATEGORY_CONFIGS.keys())[0])
        cb = ttk.Combobox(select_row, textvariable=self.template_category, values=list(CATEGORY_CONFIGS.keys()), state="readonly", width=35)
        cb.pack(side="left", padx=(15, 0))
        cb.bind("<<ComboboxSelected>>", lambda _e: self.on_template_category_change())
        
        # 模板编辑
        edit_box = ttk.LabelFrame(self.tab_templates, text="✏️ 标题模板编辑", padding=15)
        edit_box.pack(fill="both", expand=True, pady=(0, 15))
        
        ttk.Label(edit_box, text="标题模板 (用 [MOTIF] 表示印花元素位置)").pack(anchor="w", pady=(0, 8))
        self.template_text = ScrolledText(edit_box, height=8, wrap="word")
        self.template_text.pack(fill="both", expand=True)
        
        # 翻译区域
        translate_box = ttk.LabelFrame(self.tab_templates, text="🌍 快速翻译", padding=15)
        translate_box.pack(fill="both", expand=True, pady=(0, 15))
        
        # 语言选择行
        translate_lang_row = ttk.Frame(translate_box)
        translate_lang_row.pack(fill="x", pady=(0, 12))
        
        lang_frame = ttk.Frame(translate_lang_row)
        lang_frame.pack(side="left")
        
        ttk.Label(lang_frame, text="源语言").pack(side="left")
        self.trans_source_lang = tk.StringVar(value="es")
        source_lang_cb = ttk.Combobox(lang_frame, textvariable=self.trans_source_lang, values=["zh", "en", "ja", "ko", "fr", "de", "es"], state="readonly", width=10)
        source_lang_cb.pack(side="left", padx=(8, 20))
        
        ttk.Label(lang_frame, text="→").pack(side="left")
        
        ttk.Label(lang_frame, text="目标语言").pack(side="left", padx=(20, 8))
        self.trans_target_lang = tk.StringVar(value="zh")
        target_lang_cb = ttk.Combobox(lang_frame, textvariable=self.trans_target_lang, values=["es", "en", "zh", "ja", "ko", "fr", "de"], state="readonly", width=10)
        target_lang_cb.pack(side="left", padx=(8, 25))
        
        ttk.Button(lang_frame, text="🔄 翻译标题", command=self.translate_title, style="Primary.TButton").pack(side="left")
        ttk.Label(lang_frame, text="（使用免费翻译接口）", style="Hint.TLabel").pack(side="left", padx=(15, 0))
        
        # 原文和译文并排显示
        translate_content_row = ttk.Frame(translate_box)
        translate_content_row.pack(fill="both", expand=True)
        
        # 原文框
        source_box = ttk.LabelFrame(translate_content_row, text="📝 原文", padding=10)
        source_box.pack(side="left", fill="both", expand=True, padx=(0, 8))
        self.source_text = ScrolledText(source_box, height=7, wrap="word")
        self.source_text.pack(fill="both", expand=True)
        
        # 译文框
        target_box = ttk.LabelFrame(translate_content_row, text="✅ 译文", padding=10)
        target_box.pack(side="right", fill="both", expand=True, padx=(8, 0))
        self.translated_text = ScrolledText(target_box, height=7, wrap="word")
        self.translated_text.pack(fill="both", expand=True)
        
        # 译文操作按钮
        trans_actions = ttk.Frame(translate_box)
        trans_actions.pack(fill="x", pady=(12, 0))
        ttk.Button(trans_actions, text="📋 复制译文到标题", command=self.copy_translated_to_title).pack(side="left")
        
        # 操作按钮
        actions = ttk.Frame(self.tab_templates)
        actions.pack(fill="x", pady=(0, 15))
        ttk.Button(actions, text="💾 保存模板", command=self.save_title_template, style="Primary.TButton").pack(side="left")
        ttk.Button(actions, text="↩️ 恢复默认", command=self.reset_title_template).pack(side="left", padx=(12, 0))
        
        # 说明
        info = ttk.LabelFrame(self.tab_templates, text="📚 使用说明", padding=15)
        info.pack(fill="x")
        msg = """📌 使用说明：
1. 在上方下拉列表选择要编辑的类目
2. 在编辑框中修改标题模板
3. 用 [MOTIF] 表示印花元素会插入的位置
4. 可以选择源语言和目标语言，点击「🔄 翻译标题」快速翻译
5. 翻译结果单独显示在译文框中，不会覆盖原文
6. 点击「📋 复制译文到标题」可以将译文复制到模板
7. 点击「💾 保存模板」按钮保存修改
8. 点击「↩️ 恢复默认」可以恢复原始模板"""
        ttk.Label(info, text=msg, justify="left", style="Hint.TLabel").pack(anchor="w")
        
        # 初始化显示
        self.on_template_category_change()

    def _inline_entry(self, parent: ttk.Frame, label: str, var: tk.Variable, width: int, col: int) -> None:
        frame = ttk.Frame(parent)
        frame.grid(row=0, column=col, sticky="w", padx=(0, 18), pady=2)
        ttk.Label(frame, text=label).pack(side="left")
        ttk.Entry(frame, textvariable=var, width=width).pack(side="left", padx=(6, 0))

    def _row_file(self, parent: ttk.Frame, row: int, label: str, var: tk.StringVar, command) -> None:
        ttk.Label(parent, text=label, width=12).grid(row=row, column=0, sticky="w", padx=(0, 6), pady=5)
        ttk.Entry(parent, textvariable=var).grid(row=row, column=1, columnspan=3, sticky="we", pady=5)
        ttk.Button(parent, text="浏览", command=command).grid(row=row, column=4, padx=(8, 0), pady=5)
        parent.columnconfigure(1, weight=1)

    def on_category_change(self) -> None:
        self.reset_category_template()
        self.write_log(f"已切换类目：{self.category.get()}，Prompt 会自动套用该类目的模板描述。\n")

    def reset_category_template(self) -> None:
        cfg = CATEGORY_CONFIGS.get(self.category.get(), CATEGORY_CONFIGS[DEFAULT_CATEGORY])
        self.template_uri.set(cfg["template_uri"])

    def reset_prompt(self) -> None:
        self.prompt_text.delete("1.0", "end")
        self.prompt_text.insert("1.0", DEFAULT_PROMPT_TEMPLATE)

    def browse_input(self) -> None:
        path = filedialog.askopenfilename(title="选择表格文件", filetypes=[("表格文件", "*.csv *.tsv *.xlsx *.xlsm *.xls"), ("所有文件", "*.*")])
        if path:
            self.input_path.set(path)
            self.output_path.set(str(Path(path).with_suffix(".jsonl")))

    def browse_output(self) -> None:
        path = filedialog.asksaveasfilename(title="保存 JSONL", defaultextension=".jsonl", filetypes=[("JSON Lines", "*.jsonl"), ("所有文件", "*.*")])
        if path:
            self.output_path.set(path)

    def browse_parse_input(self) -> None:
        path = filedialog.askopenfilename(title="选择批量推理返回 JSONL", filetypes=[("JSON Lines", "*.jsonl"), ("JSON", "*.json"), ("所有文件", "*.*")])
        if path:
            self.parse_input_path.set(path)
            self.parse_output_csv_path.set(str(Path(path).with_suffix(".parsed.xlsx")))
            self.parse_inline_image_dir.set(str(Path(path).with_suffix("").parent / (Path(path).stem + "_images")))

    def browse_parse_output(self) -> None:
        path = filedialog.asksaveasfilename(title="保存解析 CSV/XLSX", defaultextension=".xlsx", filetypes=[("Excel", "*.xlsx"), ("CSV", "*.csv"), ("所有文件", "*.*")])
        if path:
            self.parse_output_csv_path.set(path)

    def browse_parse_image_dir(self) -> None:
        path = filedialog.askdirectory(title="选择 inlineData 图片保存目录")
        if path:
            self.parse_inline_image_dir.set(path)

    def get_config(self) -> BuildConfig:
        input_path = Path(self.input_path.get()).expanduser()
        output_path = Path(self.output_path.get()).expanduser()
        if not input_path.exists():
            raise FileNotFoundError("表格文件不存在")
        df = load_table(input_path)
        image_col, title_col = resolve_columns(df)
        if not self.template_uri.get().strip():
            raise ValueError("请填写当前类目的模板图 URL，建议为 gs://... 或公开 https://...")
        return BuildConfig(
            input_path=input_path,
            output_jsonl_path=output_path,
            image_col=image_col,
            title_col=title_col,
            template_uri=self.template_uri.get().strip(),
            category=self.category.get().strip(),
            model_name=self.model_name.get().strip(),
            temperature=float(self.temperature.get()),
            top_p=float(self.top_p.get()),
            max_output_tokens=int(self.max_output_tokens.get()),
            add_metadata=bool(self.add_metadata.get()),
            metadata_as_json_string=bool(self.metadata_as_json_string.get()),
            prompt_template=self.prompt_text.get("1.0", "end").strip(),
        )

    def parse_output_jsonl(self) -> None:
        try:
            input_path = Path(self.parse_input_path.get()).expanduser()
            output_csv = Path(self.parse_output_csv_path.get()).expanduser()
            image_dir_text = self.parse_inline_image_dir.get().strip()
            image_dir = Path(image_dir_text).expanduser() if image_dir_text else None
            if not input_path.exists():
                raise FileNotFoundError("返回 JSONL 文件不存在")
            
            # 获取上传方法
            upload_method = self.upload_method.get()
            if upload_method != "none" and not REQUESTS_AVAILABLE:
                messagebox.showwarning("提示", "需要安装 requests 库才能上传图片：\n运行: pip install requests")
                upload_method = "none"
            
            # Git模式参数
            use_git_mode = self.use_git_mode.get()
            git_repo_path = None
            if use_git_mode and self.git_repo_path.get().strip():
                git_repo_path = Path(self.git_repo_path.get()).expanduser()
                if not git_repo_path.exists():
                    messagebox.showwarning("提示", "Git仓库路径不存在，请检查")
                    use_git_mode = False
                elif not (git_repo_path / ".git").exists():
                    messagebox.showwarning("提示", "该路径不是Git仓库，请先初始化仓库")
                    use_git_mode = False
            
            # 检查是否启用分批模式
            enable_batch = self.enable_batch_mode.get()
            batch_size = self.batch_size.get()
            
            # 调用解析函数
            if enable_batch and batch_size > 0:
                self.write_log(f"启用分批处理模式，每批 {batch_size} 条\n")
                result = parse_batch_output_jsonl_with_batching(
                    input_path, output_csv, image_dir, upload_method,
                    lingtu_token=self.lingtu_token.get().strip(),
                    github_token=self.github_token.get().strip(),
                    github_repo=self.github_repo.get().strip(),
                    github_branch=self.github_branch.get().strip(),
                    github_path=self.github_path.get().strip(),
                    use_git_mode=use_git_mode,
                    git_repo_path=git_repo_path,
                    batch_size=batch_size,
                    log_callback=self.write_log
                )
            else:
                result = parse_batch_output_jsonl(
                    input_path, output_csv, image_dir, upload_method,
                    lingtu_token=self.lingtu_token.get().strip(),
                    github_token=self.github_token.get().strip(),
                    github_repo=self.github_repo.get().strip(),
                    github_branch=self.github_branch.get().strip(),
                    github_path=self.github_path.get().strip(),
                    use_git_mode=use_git_mode,
                    git_repo_path=git_repo_path,
                    log_callback=self.write_log
                )
            
            msg = f"解析完成：{result['output_csv']}\n读取行数：{result['total']}；导出行数：{result['rows']}；含错误行：{result['errors']}；保存图片：{result['saved_images']}"
            if upload_method != "none":
                msg += f"；成功保存：{result['uploaded_images']}，失败：{result['upload_failed']}"
            msg += "\n"
            self.write_log(msg)
            messagebox.showinfo("解析完成", msg)
        except Exception as exc:
            self.show_error(exc)
    
    def browse_git_repo(self) -> None:
        path = filedialog.askdirectory(title="选择本地Git仓库路径")
        if path:
            self.git_repo_path.set(path)
    
    def manual_git_push(self) -> None:
        try:
            git_repo_text = self.git_repo_path.get().strip()
            if not git_repo_text:
                messagebox.showwarning("提示", "请先设置本地Git仓库路径")
                return
            
            git_repo_path = Path(git_repo_text).expanduser()
            if not git_repo_path.exists():
                messagebox.showwarning("提示", "Git仓库路径不存在")
                return
            
            if not (git_repo_path / ".git").exists():
                messagebox.showwarning("提示", "该路径不是Git仓库")
                return
            
            github_token = self.github_token.get().strip()
            github_repo = self.github_repo.get().strip()
            github_branch = self.github_branch.get().strip()
            
            if not github_token:
                messagebox.showwarning("提示", "请先设置GitHub Personal Access Token")
                return
            
            if not github_repo:
                messagebox.showwarning("提示", "请先设置GitHub仓库名 (username/repo)")
                return
            
            self.write_log("开始手动Git推送...\n")
            
            if git_push_all(git_repo_path, github_repo, github_branch, github_token, self.write_log):
                self.write_log("✅ Git推送成功！\n")
                messagebox.showinfo("成功", "Git推送成功！")
            else:
                self.write_log("❌ Git推送失败\n")
                messagebox.showerror("失败", "Git推送失败，请查看日志")
        except Exception as exc:
            self.show_error(exc)

    def generate(self) -> None:
        try:
            config = self.get_config()
            result = build_jsonl(config)
            msg = f"生成完成：{config.output_jsonl_path}\n类目：{config.category}\n表格总行数：{result['rows_in_table']}；写入：{result['written']}；跳过空 URL：{result['skipped']}\n\n第一行预览：\n{(result['sample_line'][:3000] if result['sample_line'] else '无可预览内容')}\n"
            self.write_log(msg)
            messagebox.showinfo("完成", msg[:1000])
        except Exception as exc:
            self.show_error(exc)

    def preview(self) -> None:
        try:
            config = self.get_config()
            df = load_table(config.input_path)
            for idx, row in df.iterrows():
                image_url = safe_str(row[config.image_col])
                if image_url:
                    title = safe_str(row[config.title_col])
                    prompt = build_prompt(config.prompt_template, title, image_url, int(idx) + 2, config.category)
                    preview_obj = {"request": {"contents": [{"role": "user", "parts": [
                        {"text": prompt},
                        {"text": f"Image 1 / TARGET {config.category} TEMPLATE. Use this as the base canvas and preserve it exactly."},
                        {"fileData": {"fileUri": config.template_uri, "mimeType": guess_mime_type(config.template_uri)}},
                        {"text": "Image 2 / SOURCE PRODUCT REFERENCE. Extract only its main print artwork; do not use its product shape or background."},
                        {"fileData": {"fileUri": image_url, "mimeType": guess_mime_type(image_url)}},
                    ]}], "generationConfig": {"temperature": config.temperature, "topP": config.top_p, "maxOutputTokens": config.max_output_tokens, "responseModalities": ["TEXT", "IMAGE"]}}, "metadata": json.dumps({"sequence": 1, "row_number": int(idx)+2, "title": title, "source_image_url": image_url, "template_uri": config.template_uri, "category": config.category}, ensure_ascii=False, separators=(",", ":"))}
                    self.write_log("第一条有效请求预览：\n" + json.dumps(preview_obj, ensure_ascii=False, indent=2)[:8000] + "\n")
                    self.nb.select(self.tab_prompt)
                    return
            raise ValueError("没有找到非空 imageURL 行")
        except Exception as exc:
            self.show_error(exc)

    def write_log(self, text: str) -> None:
        self.log.insert("end", text + ("" if text.endswith("\n") else "\n"))
        self.log.see("end")

    def show_error(self, exc: Exception) -> None:
        detail = "".join(traceback.format_exception_only(type(exc), exc)).strip()
        self.write_log("错误：" + detail + "\n")
        messagebox.showerror("错误", detail)
    
    def _save_config(self) -> None:
        """保存配置到文件"""
        config = {
            "lingtu_token": self.lingtu_token.get(),
            "github_token": self.github_token.get(),
            "github_repo": self.github_repo.get(),
            "github_branch": self.github_branch.get(),
            "github_path": self.github_path.get(),
            "upload_method": self.upload_method.get(),
            "use_git_mode": self.use_git_mode.get(),
            "git_repo_path": self.git_repo_path.get(),
            "enable_batch_mode": self.enable_batch_mode.get(),
            "batch_size": self.batch_size.get(),
        }
        save_config(config, self.config_path)
        messagebox.showinfo("提示", "配置已保存！")
    
    def _load_config(self) -> None:
        """从文件加载配置"""
        config = load_config(self.config_path)
        if "lingtu_token" in config:
            self.lingtu_token.set(config["lingtu_token"])
        if "github_token" in config:
            self.github_token.set(config["github_token"])
        if "github_repo" in config:
            self.github_repo.set(config["github_repo"])
        if "github_branch" in config:
            self.github_branch.set(config["github_branch"])
        if "github_path" in config:
            self.github_path.set(config["github_path"])
        if "upload_method" in config:
            self.upload_method.set(config["upload_method"])
        if "use_git_mode" in config:
            self.use_git_mode.set(config["use_git_mode"])
        if "git_repo_path" in config:
            self.git_repo_path.set(config["git_repo_path"])
        if "enable_batch_mode" in config:
            self.enable_batch_mode.set(config["enable_batch_mode"])
        if "batch_size" in config:
            self.batch_size.set(config["batch_size"])
    
    def _load_title_templates(self) -> None:
        """加载标题模板配置"""
        try:
            if self.templates_config_path.exists():
                with open(self.templates_config_path, "r", encoding="utf-8") as f:
                    saved_templates = json.load(f)
                for cat_name, template_text in saved_templates.items():
                    if cat_name in CATEGORY_CONFIGS:
                        if "title_template" in CATEGORY_CONFIGS[cat_name] and template_text:
                            CATEGORY_CONFIGS[cat_name]["title_template"] = template_text
        except Exception as e:
            print(f"加载标题模板失败: {e}")
    
    def _save_title_templates(self) -> None:
        """保存标题模板到文件"""
        try:
            templates_to_save = {}
            for cat_name, cat_config in CATEGORY_CONFIGS.items():
                if "title_template" in cat_config:
                    templates_to_save[cat_name] = cat_config["title_template"]
            with open(self.templates_config_path, "w", encoding="utf-8") as f:
                json.dump(templates_to_save, f, ensure_ascii=False, indent=2)
        except Exception as e:
            print(f"保存标题模板失败: {e}")
    
    def on_template_category_change(self) -> None:
        """类目切换时更新显示对应的模板"""
        cat_name = self.template_category.get()
        self.template_text.delete("1.0", "end")
        self.source_text.delete("1.0", "end")
        self.translated_text.delete("1.0", "end")
        if cat_name in CATEGORY_CONFIGS:
            cat_config = CATEGORY_CONFIGS[cat_name]
            if "title_template" in cat_config:
                template_text = cat_config["title_template"]
                self.template_text.insert("1.0", template_text)
                self.source_text.insert("1.0", template_text)
            else:
                self.template_text.insert("1.0", "该类目暂无模板，请添加标题模板")
    
    def save_title_template(self) -> None:
        """保存当前编辑的标题模板"""
        cat_name = self.template_category.get()
        template_text = self.template_text.get("1.0", "end").strip()
        if cat_name in CATEGORY_CONFIGS:
            CATEGORY_CONFIGS[cat_name]["title_template"] = template_text
            self._save_title_templates()
            self.write_log(f"已保存 {cat_name} 的标题模板\n")
            messagebox.showinfo("提示", f"{cat_name} 的标题模板已保存！")
    
    def reset_title_template(self) -> None:
        """恢复当前类目的默认模板"""
        cat_name = self.template_category.get()
        if cat_name in DEFAULT_CATEGORY_CONFIGS:
            default_config = DEFAULT_CATEGORY_CONFIGS[cat_name]
            if "title_template" in default_config:
                CATEGORY_CONFIGS[cat_name]["title_template"] = default_config["title_template"]
                self.template_text.delete("1.0", "end")
                self.template_text.insert("1.0", default_config["title_template"])
                self._save_title_templates()
                self.write_log(f"已恢复 {cat_name} 的默认标题模板\n")
                messagebox.showinfo("提示", f"{cat_name} 的标题模板已恢复默认！")
            else:
                messagebox.showwarning("提示", f"{cat_name} 没有默认模板")
    
    def translate_title(self) -> None:
        """翻译当前标题模板"""
        try:
            if not REQUESTS_AVAILABLE:
                messagebox.showwarning("提示", "需要安装 requests 库才能使用翻译功能\n请运行：pip install requests")
                return
            
            # 先清空译文框
            self.translated_text.delete("1.0", "end")
            
            # 获取原文（优先使用原文框的内容）
            source_text = self.source_text.get("1.0", "end").strip()
            if not source_text:
                source_text = self.template_text.get("1.0", "end").strip()
            
            if not source_text:
                messagebox.showwarning("提示", "请先输入要翻译的标题")
                return
            
            source_lang = self.trans_source_lang.get()
            target_lang = self.trans_target_lang.get()
            
            self.write_log(f"正在翻译：{source_lang} → {target_lang}\n")
            
            # 使用免费翻译API
            translated_text = self._translate_text(source_text, source_lang, target_lang)
            
            if translated_text:
                # 单独显示在译文框中，不覆盖原文
                self.translated_text.insert("1.0", translated_text)
                self.write_log(f"翻译完成！\n")
            else:
                messagebox.showerror("错误", "翻译失败，请稍后重试")
        except Exception as e:
            self.show_error(e)
    
    def copy_translated_to_title(self) -> None:
        """复制译文到标题模板编辑框"""
        try:
            translated_text = self.translated_text.get("1.0", "end").strip()
            if not translated_text:
                messagebox.showwarning("提示", "译文框中没有内容")
                return
            
            self.template_text.delete("1.0", "end")
            self.template_text.insert("1.0", translated_text)
            self.write_log(f"已复制译文到标题模板\n")
        except Exception as e:
            self.show_error(e)
    
    def _translate_text(self, text: str, from_lang: str, to_lang: str) -> Optional[str]:
        """翻译文本 - 使用免费翻译API"""
        try:
            import hashlib
            import urllib.parse
            import random
            import time
            
            # 语言代码映射
            lang_map = {
                "zh": "zh-CN",
                "en": "en",
                "ja": "ja",
                "ko": "ko",
                "fr": "fr",
                "de": "de",
                "es": "es"
            }
            
            from_lang_code = lang_map.get(from_lang, from_lang)
            to_lang_code = lang_map.get(to_lang, to_lang)
            
            # 方法1: 使用简单的免费API
            try:
                # 使用 mymemory 翻译API（免费）
                url = "https://api.mymemory.translated.net/get"
                params = {
                    "q": text,
                    "langpair": f"{from_lang_code}|{to_lang_code}"
                }
                
                response = requests.get(url, params=params, timeout=30)
                if response.status_code == 200:
                    data = response.json()
                    if data.get("responseStatus") == 200:
                        result = data.get("responseData", {}).get("translatedText", "")
                        if result:
                            return result
            except Exception as e1:
                print(f"方法1失败: {e1}")
            
            # 方法2: 使用另一个免费API备选
            try:
                url = "https://libretranslate.com/translate"
                data = {
                    "q": text,
                    "source": from_lang_code,
                    "target": to_lang_code,
                    "format": "text"
                }
                
                response = requests.post(url, json=data, timeout=30)
                if response.status_code == 200:
                    result = response.json().get("translatedText", "")
                    if result:
                        return result
            except Exception as e2:
                print(f"方法2失败: {e2}")
            
            # 如果都失败了，提示用户
            messagebox.showwarning("提示", "免费翻译服务暂时不可用\n请稍后重试或手动翻译")
            return None
            
        except Exception as e:
            print(f"翻译失败: {e}")
            return None


def save_config(config: Dict[str, Any], config_path: Path = Path("config.json")) -> None:
    """保存配置到文件"""
    try:
        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(config, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"保存配置失败: {e}")


def load_config(config_path: Path = Path("config.json")) -> Dict[str, Any]:
    """从文件加载配置"""
    try:
        if config_path.exists():
            with open(config_path, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception as e:
        print(f"加载配置失败: {e}")
    return {}


def main() -> None:
    app = App()
    app.mainloop()


if __name__ == "__main__":
    main()
