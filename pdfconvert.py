#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
PDF 转换工具 — 全功能版

支持功能:
  【PDF 输出】
    1.  PDF → DOCX    自动检测扫描版，支持 OCR 管线
    2.  PDF → XLSX    表格提取
    3.  PDF → PPTX    每页一张幻灯片
    4.  PDF → HTML    网页
    5.  PDF → 图片    PNG/JPEG/BMP，每页一张
  【转为 PDF】
    6.  DOCX → PDF   Word 文档转 PDF
    7.  XLSX → PDF   Excel 表格转 PDF
    8.  PPTX → PDF   PPT 演示文稿转 PDF
    9.  图片 → PDF   JPG/PNG/BMP 图片转 PDF
    10. CAD  → PDF   DWG/DXF/IGES 等 CAD 文件转 PDF
    11. CAD  → 图片  CAD 文件转 PNG/JPEG
  【PDF 处理】
    12. 合并          将目录下所有 PDF 合并为一个
    13. 拆分          提取指定页范围为新 PDF（或每页一个文件）
    14. 加密          设置打开密码 / 权限密码
    15. 修改密码      修改已加密 PDF 的密码
    16. 删除水印      移除 PDF 中的水印 Artifact
    17. 插入页面      将另一个 PDF 的页面插入到指定位置
    18. 旋转页面      旋转指定页面（90°/180°/270°）
  【OCR 识别】
    19. 图片 → TXT   提取图片中文字保存为 TXT
    20. 图片 → DOCX  提取图片中文字保存为 Word 文档

用法:
  python pdfconvert.py input.pdf -f docx
  python pdfconvert.py input.pdf -f docx --ocr
  python pdfconvert.py input.pdf -f image --img-format png
  python pdfconvert.py input.docx -f pdf
  python pdfconvert.py input.xlsx -f pdf
  python pdfconvert.py input.pptx -f pdf
  python pdfconvert.py image.jpg -f pdf
  python pdfconvert.py drawing.dwg -f cad2pdf
  python pdfconvert.py drawing.dwg -f cad2img --img-format png
  python pdfconvert.py pdf_dir -f merge -o merged.pdf
  python pdfconvert.py input.pdf -f split --split-range 1-5
  python pdfconvert.py input.pdf -f split --split-each
  python pdfconvert.py input.pdf -f encrypt --pwd-open 123456
  python pdfconvert.py input.pdf -f passwd --pwd-old 123 --pwd-new 456
  python pdfconvert.py input.pdf -f rmwatermark
  python pdfconvert.py input.pdf -f insert --insert-src other.pdf --insert-pos 3
  python pdfconvert.py input.pdf -f rotate --rotate-pages 1,3 --rotate-deg 90
  python pdfconvert.py photo.jpg -f img2txt
  python pdfconvert.py photo.jpg -f img2docx
"""

import argparse
import copy
import math
import os
import re
import shutil
import sys
from pathlib import Path
from concurrent.futures import ProcessPoolExecutor, as_completed

import jpype

# ========== 常量 ==========

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
LIBS_DIR = os.path.join(BASE_DIR, "libs")

JAR_PATHS = [
    os.path.join(LIBS_DIR, "aspose-ocr-25.12.0-cracked.jar"),
    os.path.join(LIBS_DIR, "onnxruntime.jar"),
    os.path.join(LIBS_DIR, "aspose-pdf-25.12.cracked.jar"),
    os.path.join(LIBS_DIR, "aspose-words-25.12-jdk17-cracked.jar"),
    os.path.join(LIBS_DIR, "aspose-cells-25.12-cracked.jar"),
    os.path.join(LIBS_DIR, "aspose-slides-25.12-jdk16-cracked.jar"),
    os.path.join(LIBS_DIR, "aspose-cad-25.10-cracked.jar"),
]

FONT_NAME = "SimSun"
DEFAULT_CHUNK_PAGES = 20
DEFAULT_WORKERS = 4

# PDF 输出格式（PDF → 其他）
PDF_OUTPUT_FORMATS = ["docx", "xlsx", "pptx", "html", "image"]
# 其他 → PDF
TO_PDF_FORMATS = ["pdf", "cad2pdf", "cad2img"]
# PDF 处理
PDF_PROCESS_FORMATS = ["merge", "split", "encrypt", "passwd", "rmwatermark", "insert", "rotate"]
# OCR 识别
OCR_FORMATS = ["img2txt", "img2docx"]

SUPPORTED_FORMATS = PDF_OUTPUT_FORMATS + TO_PDF_FORMATS + PDF_PROCESS_FORMATS + OCR_FORMATS

# Aspose.PDF SaveFormat 映射
PDF_SAVEFORMAT_MAP = {
    "docx": "DocX",
    "xlsx": "Excel",
    "pptx": "Pptx",
    "html": "Html",
}

# ========== JVM 管理 ==========

def ensure_jvm():
    """确保 JVM 已启动"""
    if not jpype.isJVMStarted():
        jpype.startJVM(jpype.getDefaultJVMPath(), classpath=JAR_PATHS)

# ========== Aspose 类缓存 ==========

_jclass_cache = {}

def J(name):
    """获取或缓存 Java 类"""
    if name not in _jclass_cache:
        _jclass_cache[name] = jpype.JClass(name)
    return _jclass_cache[name]

# ========== PDF 工具函数 ==========

def get_page_count(pdf_path):
    """获取 PDF 总页数"""
    doc = J("com.aspose.pdf.Document")(pdf_path)
    count = doc.getPages().size()
    doc.freeMemory()
    return count

def is_scanned_pdf(pdf_path, sample_pages=3):
    """检测是否为扫描版 PDF（图片型）
    通过提取文字判断，平均每页文字 < 50 字符则认为是扫描版
    """
    doc = J("com.aspose.pdf.Document")(pdf_path)
    total_pages = doc.getPages().size()
    check_pages = min(sample_pages, total_pages)
    total_text = 0

    for i in range(1, check_pages + 1):
        try:
            absorber = J("com.aspose.pdf.TextAbsorber")()
            absorber.visit(doc.getPages().get_Item(i))
            total_text += len(str(absorber.getText()).strip())
        except Exception:
            total_text += 0

    doc.freeMemory()
    avg = total_text / check_pages if check_pages > 0 else 0
    return avg < 50

def split_pdf(pdf_path, output_dir, pages_per_chunk):
    """将 PDF 按页数拆分为多个分片，返回分片路径列表"""
    doc = J("com.aspose.pdf.Document")(pdf_path)
    total_pages = doc.getPages().size()
    chunks = []

    for i in range(0, total_pages, pages_per_chunk):
        start = i + 1
        end = min(i + pages_per_chunk, total_pages)
        chunk_doc = J("com.aspose.pdf.Document")()
        for page_num in range(start, end + 1):
            chunk_doc.getPages().add(doc.getPages().get_Item(page_num))
        chunk_path = os.path.join(output_dir, f"chunk_{i // pages_per_chunk:04d}.pdf")
        chunk_doc.save(chunk_path)
        chunk_doc.freeMemory()
        chunks.append(chunk_path)

    doc.freeMemory()
    return chunks

# ========== 直接转换（Aspose.PDF → 其他格式）==========

def convert_direct(pdf_path, output_path, fmt):
    """使用 Aspose.PDF 直接转换"""
    SaveFormat = J("com.aspose.pdf.SaveFormat")
    sf = getattr(SaveFormat, PDF_SAVEFORMAT_MAP[fmt])

    doc = J("com.aspose.pdf.Document")(pdf_path)
    doc.save(output_path, sf)
    doc.freeMemory()

def convert_to_images(pdf_path, output_dir, img_format="png"):
    """将 PDF 每页转换为图片"""
    Resolution = J("com.aspose.pdf.devices.Resolution")
    ByteArrayOutputStream = J("java.io.ByteArrayOutputStream")

    device_map = {
        "png": "com.aspose.pdf.devices.PngDevice",
        "jpeg": "com.aspose.pdf.devices.JpegDevice",
        "jpg": "com.aspose.pdf.devices.JpegDevice",
        "bmp": "com.aspose.pdf.devices.BmpDevice",
    }
    DeviceCls = J(device_map.get(img_format.lower(), "com.aspose.pdf.devices.PngDevice"))

    doc = J("com.aspose.pdf.Document")(pdf_path)
    total_pages = doc.getPages().size()
    resolution = Resolution(150)
    device = DeviceCls(resolution)

    ext = "jpg" if img_format.lower() in ("jpeg", "jpg") else img_format.lower()
    output_files = []

    for i in range(1, total_pages + 1):
        page = doc.getPages().get_Item(i)
        img_path = os.path.join(output_dir, f"page_{i:04d}.{ext}")

        baos = ByteArrayOutputStream()
        device.process(page, baos)
        img_bytes = bytes(baos.toByteArray())
        baos.close()

        with open(img_path, 'wb') as f:
            f.write(img_bytes)
        output_files.append(img_path)

    doc.freeMemory()
    return output_files

# ========== OCR 转换（Aspose.OCR → Aspose.Words）==========

def convert_ocr(pdf_path, output_path, fmt):
    """扫描版 PDF → OCR 识别 → Aspose.Words 创建文档 → 保存

    fmt 仅支持 docx 和 html
    """
    AsposeOCR = J("com.aspose.ocr.AsposeOCR")
    OcrInput = J("com.aspose.ocr.OcrInput")
    InputType = J("com.aspose.ocr.InputType")
    RecognitionSettings = J("com.aspose.ocr.RecognitionSettings")
    Language = J("com.aspose.ocr.models.Language")
    DetectAreasMode = J("com.aspose.ocr.models.DetectAreasMode")

    WordsDocument = J("com.aspose.words.Document")
    DocumentBuilder = J("com.aspose.words.DocumentBuilder")
    WordsSaveFormat = J("com.aspose.words.SaveFormat")
    BreakType = J("com.aspose.words.BreakType")

    ocr = AsposeOCR()

    # OCR 识别
    ocr_input = OcrInput(InputType.PDF)
    ocr_input.add(pdf_path)

    settings = RecognitionSettings()
    settings.setLanguage(Language.Chinese)
    settings.setDetectAreasMode(DetectAreasMode.UNIVERSAL)

    result = ocr.Recognize(ocr_input, settings)
    page_count = result.size()

    if page_count == 0:
        ocr.close()
        raise RuntimeError("OCR 识别结果为空")

    # Aspose.Words 创建文档
    doc = WordsDocument()
    builder = DocumentBuilder(doc)

    font = builder.getFont()
    font.setName(FONT_NAME)
    font.setNameFarEast(FONT_NAME)
    font.setSize(12)

    # 逐页写入 OCR 文本
    for page_idx in range(page_count):
        page = result.get(page_idx)
        page_text = str(page.recognitionText)

        lines = page_text.split('\n')
        for line_idx, line in enumerate(lines):
            if line_idx > 0:
                builder.writeln()
            if line.strip():
                builder.write(line)

        if page_idx < page_count - 1:
            builder.insertBreak(BreakType.PAGE_BREAK)

    # 保存
    sf_name = "DOCX" if fmt == "docx" else "HTML"
    sf = getattr(WordsSaveFormat, sf_name)
    doc.save(output_path, sf)
    ocr.close()

# ========== 转为 PDF ==========

def convert_word_to_pdf(input_path, output_path):
    """Word (DOCX/DOC) → PDF"""
    WordsDocument = J("com.aspose.words.Document")
    WordsSaveFormat = J("com.aspose.words.SaveFormat")

    doc = WordsDocument(input_path)
    doc.save(output_path, WordsSaveFormat.PDF)
    print(f"  ✓ Word → PDF: {os.path.basename(output_path)}")

def convert_excel_to_pdf(input_path, output_path):
    """Excel (XLSX/XLS) → PDF"""
    Workbook = J("com.aspose.cells.Workbook")
    SaveFormat = J("com.aspose.cells.SaveFormat")

    wb = Workbook(input_path)
    wb.save(output_path, SaveFormat.PDF)
    print(f"  ✓ Excel → PDF: {os.path.basename(output_path)}")

def convert_ppt_to_pdf(input_path, output_path):
    """PPT (PPTX/PPT) → PDF"""
    Presentation = J("com.aspose.slides.Presentation")
    SaveFormat = J("com.aspose.slides.SaveFormat")

    pres = Presentation(input_path)
    pres.save(output_path, SaveFormat.Pdf)
    pres.dispose()
    print(f"  ✓ PPT → PDF: {os.path.basename(output_path)}")

def convert_image_to_pdf(input_path, output_path):
    """图片 (JPG/PNG/BMP/GIF) → PDF"""
    PdfDocument = J("com.aspose.pdf.Document")
    Page = J("com.aspose.pdf.Page")
    Image = J("com.aspose.pdf.Image")
    FileInputStream = J("java.io.FileInputStream")

    doc = PdfDocument()
    page = doc.getPages().add()
    img = Image()
    img.setFile(input_path)
    page.getParagraphs().add(img)
    doc.save(output_path)
    doc.freeMemory()
    print(f"  ✓ 图片 → PDF: {os.path.basename(output_path)}")

def auto_to_pdf(input_path, output_path):
    """根据输入文件扩展名自动选择 → PDF 转换器"""
    ext = os.path.splitext(input_path)[1].lower()
    if ext in (".docx", ".doc", ".rtf", ".odt"):
        convert_word_to_pdf(input_path, output_path)
    elif ext in (".xlsx", ".xls", ".csv", ".ods"):
        convert_excel_to_pdf(input_path, output_path)
    elif ext in (".pptx", ".ppt", ".odp"):
        convert_ppt_to_pdf(input_path, output_path)
    elif ext in (".jpg", ".jpeg", ".png", ".bmp", ".gif", ".tiff", ".tif"):
        convert_image_to_pdf(input_path, output_path)
    else:
        raise ValueError(f"不支持的输入格式: {ext}，支持 docx/xlsx/pptx/jpg/png/bmp/gif")

# ========== CAD 转换 ==========

def convert_cad_to_pdf(input_path, output_path):
    """CAD (DWG/DXF/IGES/PLT 等) → PDF"""
    Image = J("com.aspose.cad.Image")
    CadRasterizationOptions = J("com.aspose.cad.imageoptions.CadRasterizationOptions")
    PdfOptions = J("com.aspose.cad.imageoptions.PdfOptions")

    image = Image.load(input_path)
    rasterOptions = CadRasterizationOptions()
    rasterOptions.setPageWidth(1600)
    rasterOptions.setPageHeight(1600)

    pdfOptions = PdfOptions()
    pdfOptions.setVectorRasterizationOptions(rasterOptions)
    image.save(output_path, pdfOptions)
    print(f"  ✓ CAD → PDF: {os.path.basename(output_path)}")

def convert_cad_to_image(input_path, output_path, img_format="png"):
    """CAD (DWG/DXF 等) → 图片 (PNG/JPEG)"""
    Image = J("com.aspose.cad.Image")
    CadRasterizationOptions = J("com.aspose.cad.imageoptions.CadRasterizationOptions")

    img_format_lower = img_format.lower()
    if img_format_lower in ("jpg", "jpeg"):
        ImgOptions = J("com.aspose.cad.imageoptions.JpegOptions")
    else:
        ImgOptions = J("com.aspose.cad.imageoptions.PngOptions")

    image = Image.load(input_path)
    rasterOptions = CadRasterizationOptions()
    rasterOptions.setPageWidth(1600)
    rasterOptions.setPageHeight(1600)

    imgOptions = ImgOptions()
    imgOptions.setVectorRasterizationOptions(rasterOptions)
    image.save(output_path, imgOptions)
    print(f"  ✓ CAD → 图片: {os.path.basename(output_path)}")

# ========== PDF 处理操作 ==========

def pdf_split_range(pdf_path, output_dir, page_range):
    """PDF 按页范围拆分，page_range 格式: '1-5' 或 '2,4,6'"""
    doc = J("com.aspose.pdf.Document")(pdf_path)
    total_pages = doc.getPages().size()

    # 解析页码
    pages = []
    for part in page_range.split(','):
        part = part.strip()
        if '-' in part:
            s, e = part.split('-', 1)
            pages.extend(range(int(s), int(e) + 1))
        else:
            pages.append(int(part))

    pages = [p for p in pages if 1 <= p <= total_pages]
    if not pages:
        print(f"  ✗ 没有有效页码（共 {total_pages} 页）")
        return

    new_doc = J("com.aspose.pdf.Document")()
    for p in sorted(set(pages)):
        new_doc.getPages().add(doc.getPages().get_Item(p))

    base = os.path.splitext(os.path.basename(pdf_path))[0]
    output_path = os.path.join(output_dir, f"{base}_pages{'_'.join(page_range.split(','))}.pdf")
    new_doc.save(output_path)
    new_doc.freeMemory()
    doc.freeMemory()
    print(f"  ✓ 提取 {len(pages)} 页 → {output_path}")

def pdf_split_each(pdf_path, output_dir):
    """PDF 每页拆分为单独文件"""
    doc = J("com.aspose.pdf.Document")(pdf_path)
    total_pages = doc.getPages().size()
    base = os.path.splitext(os.path.basename(pdf_path))[0]

    for i in range(1, total_pages + 1):
        page_doc = J("com.aspose.pdf.Document")()
        page_doc.getPages().add(doc.getPages().get_Item(i))
        out = os.path.join(output_dir, f"{base}_page{i:04d}.pdf")
        page_doc.save(out)
        page_doc.freeMemory()

    doc.freeMemory()
    print(f"  ✓ 拆分为 {total_pages} 个文件 → {output_dir}")

def pdf_encrypt(pdf_path, output_path, pwd_user="", pwd_owner="", permissions=None):
    """PDF 加密（设置密码）

    pwd_user:  打开密码（用户密码）
    pwd_owner: 权限密码（所有者密码）
    permissions: 权限枚举列表，默认允许打印
    """
    DocumentPrivilege = J("com.aspose.pdf.facades.DocumentPrivilege")
    PdfFileSecurity = J("com.aspose.pdf.facades.PdfFileSecurity")
    KeySize = J("com.aspose.pdf.facades.KeySize")

    priv = DocumentPrivilege.getPrint()
    if permissions:
        priv = permissions

    security = PdfFileSecurity()
    security.bindPdf(pdf_path)
    security.encryptFile(pwd_user, pwd_owner, priv, KeySize.x256)
    security.save(output_path)
    print(f"  ✓ PDF 加密完成: {os.path.basename(output_path)}")

def pdf_change_password(pdf_path, output_path, pwd_old, pwd_new_user="", pwd_new_owner=""):
    """PDF 修改密码"""
    PdfFileSecurity = J("com.aspose.pdf.facades.PdfFileSecurity")
    KeySize = J("com.aspose.pdf.facades.KeySize")
    DocumentPrivilege = J("com.aspose.pdf.facades.DocumentPrivilege")

    security = PdfFileSecurity()
    security.bindPdf(pdf_path)
    # changePassword(oldOwnerPwd, newUserPwd, newOwnerPwd, privileges, keySize)
    ok = security.changePassword(
        pwd_old,
        pwd_new_user if pwd_new_user else pwd_old,
        pwd_new_owner if pwd_new_owner else pwd_old,
        DocumentPrivilege.getAllowAll(),
        KeySize.x256,
    )
    if ok:
        security.save(output_path)
        print(f"  ✓ 密码修改成功: {os.path.basename(output_path)}")
    else:
        print("  ✗ 密码修改失败（请确认旧密码是否正确）")

def pdf_remove_watermark(pdf_path, output_path):
    """删除 PDF 中所有水印（Artifact 类型为 Watermark）"""
    doc = J("com.aspose.pdf.Document")(pdf_path)
    total_pages = doc.getPages().size()
    removed = 0

    for i in range(1, total_pages + 1):
        page = doc.getPages().get_Item(i)
        artifacts = page.getArtifacts()
        to_remove = []
        for j in range(artifacts.size()):
            art = artifacts.get_Item(j + 1)
            try:
                art_type = str(art.getArtifactType())
                if "Watermark" in art_type or "watermark" in art_type.lower():
                    to_remove.append(art)
            except Exception:
                pass
        for art in to_remove:
            page.getArtifacts().delete(art)
            removed += 1

    doc.save(output_path)
    doc.freeMemory()
    print(f"  ✓ 已删除 {removed} 个水印 → {os.path.basename(output_path)}")

def pdf_insert_pages(pdf_path, output_path, src_pdf, insert_pos):
    """在 pdf_path 的 insert_pos 页之后插入 src_pdf 的所有页面

    insert_pos: 0 = 在开头插入，n = 在第n页之后插入
    """
    doc = J("com.aspose.pdf.Document")(pdf_path)
    src = J("com.aspose.pdf.Document")(src_pdf)
    src_pages = src.getPages()
    src_count = src_pages.size()

    for i in range(1, src_count + 1):
        doc.getPages().insert(insert_pos + i, src_pages.get_Item(i))

    doc.save(output_path)
    doc.freeMemory()
    src.freeMemory()
    print(f"  ✓ 插入 {src_count} 页（位置 {insert_pos} 之后）→ {os.path.basename(output_path)}")

def pdf_rotate_pages(pdf_path, output_path, page_list, degrees):
    """旋转指定页面

    page_list: [1, 2, 3] 或 None（表示所有页）
    degrees: 90 / 180 / 270
    """
    Rotation = J("com.aspose.pdf.Rotation")
    rotation_map = {
        90:  Rotation.on90,
        180: Rotation.on180,
        270: Rotation.on270,
    }
    if degrees not in rotation_map:
        raise ValueError(f"旋转角度必须为 90/180/270，收到: {degrees}")

    rot = rotation_map[degrees]
    doc = J("com.aspose.pdf.Document")(pdf_path)
    total_pages = doc.getPages().size()
    targets = page_list if page_list else list(range(1, total_pages + 1))

    for p in targets:
        if 1 <= p <= total_pages:
            doc.getPages().get_Item(p).setRotate(rot)

    doc.save(output_path)
    doc.freeMemory()
    print(f"  ✓ 旋转 {len(targets)} 页 {degrees}° → {os.path.basename(output_path)}")

# ========== 图片 OCR 识别 ==========

def ocr_image_to_text(image_path, output_path):
    """图片 → TXT（OCR 提取文字）"""
    AsposeOCR = J("com.aspose.ocr.AsposeOCR")
    OcrInput = J("com.aspose.ocr.OcrInput")
    InputType = J("com.aspose.ocr.InputType")
    RecognitionSettings = J("com.aspose.ocr.RecognitionSettings")
    Language = J("com.aspose.ocr.models.Language")
    DetectAreasMode = J("com.aspose.ocr.models.DetectAreasMode")

    ocr = AsposeOCR()
    ocr_input = OcrInput(InputType.SingleImage)
    ocr_input.add(image_path)

    settings = RecognitionSettings()
    settings.setLanguage(Language.Chinese)
    settings.setDetectAreasMode(DetectAreasMode.UNIVERSAL)

    result = ocr.Recognize(ocr_input, settings)
    text_parts = []
    for i in range(result.size()):
        text_parts.append(str(result.get(i).recognitionText))

    full_text = "\n".join(text_parts)
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(full_text)

    ocr.close()
    print(f"  ✓ OCR → TXT: {os.path.basename(output_path)} ({len(full_text)} 字符)")

def ocr_image_to_docx(image_path, output_path):
    """图片 → DOCX（OCR 提取文字保存为 Word）"""
    AsposeOCR = J("com.aspose.ocr.AsposeOCR")
    OcrInput = J("com.aspose.ocr.OcrInput")
    InputType = J("com.aspose.ocr.InputType")
    RecognitionSettings = J("com.aspose.ocr.RecognitionSettings")
    Language = J("com.aspose.ocr.models.Language")
    DetectAreasMode = J("com.aspose.ocr.models.DetectAreasMode")
    WordsDocument = J("com.aspose.words.Document")
    DocumentBuilder = J("com.aspose.words.DocumentBuilder")
    WordsSaveFormat = J("com.aspose.words.SaveFormat")

    ocr = AsposeOCR()
    ocr_input = OcrInput(InputType.SingleImage)
    ocr_input.add(image_path)

    settings = RecognitionSettings()
    settings.setLanguage(Language.Chinese)
    settings.setDetectAreasMode(DetectAreasMode.UNIVERSAL)

    result = ocr.Recognize(ocr_input, settings)

    doc = WordsDocument()
    builder = DocumentBuilder(doc)
    font = builder.getFont()
    font.setName(FONT_NAME)
    font.setNameFarEast(FONT_NAME)
    font.setSize(12)

    for i in range(result.size()):
        page_text = str(result.get(i).recognitionText)
        if i > 0:
            builder.insertBreak(J("com.aspose.words.BreakType").PAGE_BREAK)
        lines = page_text.split('\n')
        for li, line in enumerate(lines):
            if li > 0:
                builder.writeln()
            if line.strip():
                builder.write(line)

    doc.save(output_path, WordsSaveFormat.DOCX)
    ocr.close()
    print(f"  ✓ OCR → DOCX: {os.path.basename(output_path)}")

# ========== 合并函数 ==========

def merge_docx(docx_paths, output_path):
    """XML 级别合并多个 DOCX 文件"""
    from docx import Document as DocxDocument
    from lxml import etree

    if len(docx_paths) == 1:
        shutil.copy(docx_paths[0], output_path)
        return

    merged = DocxDocument(docx_paths[0])
    merged_body = merged.element.body

    for i in range(1, len(docx_paths)):
        sub_doc = DocxDocument(docx_paths[i])

        page_break_xml = (
            '<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:r><w:br w:type="page"/></w:r></w:p>'
        )
        merged_body.append(etree.fromstring(page_break_xml))

        for rel in sub_doc.part.rels.values():
            if "image" in rel.reltype or "oleObject" in rel.reltype:
                merged.part.rels.get_or_add(rel.reltype, rel.target_part)

        for element in sub_doc.element.body:
            merged_body.append(copy.deepcopy(element))

    merged.save(output_path)

def merge_html(html_paths, output_path):
    """合并多个 HTML 文件"""
    parts = []
    for html_path in html_paths:
        with open(html_path, 'r', encoding='utf-8') as f:
            content = f.read()
        body_match = re.search(r'<body[^>]*>(.*?)</body>', content, re.DOTALL | re.IGNORECASE)
        parts.append(body_match.group(1) if body_match else content)

    html = (
        "<!DOCTYPE html>\n<html>\n<head><meta charset=\"UTF-8\">"
        "<title>Merged</title></head>\n<body>\n"
        + "\n<hr>\n".join(parts)
        + "\n</body>\n</html>\n"
    )
    with open(output_path, 'w', encoding='utf-8') as f:
        f.write(html)

# ========== 子进程工作函数 ==========

def _worker(args):
    """子进程工作函数：转换单个 PDF 分片"""
    chunk_path, output_path, fmt, use_ocr = args

    if not jpype.isJVMStarted():
        jpype.startJVM(jpype.getDefaultJVMPath(), classpath=JAR_PATHS)

    if use_ocr and fmt in ("docx", "html"):
        convert_ocr(chunk_path, output_path, fmt)
    elif fmt == "image":
        img_dir = os.path.dirname(output_path) or "."
        convert_to_images(chunk_path, img_dir)
    else:
        convert_direct(chunk_path, output_path, fmt)

    return output_path

# ========== 单文件 PDF → 其他格式 ==========

def convert_file(pdf_path, output_path, fmt, force_ocr=False,
                 chunk_pages=DEFAULT_CHUNK_PAGES, workers=DEFAULT_WORKERS,
                 img_format="png"):
    """转换单个 PDF 文件（自动检测扫描版，大文件拆分并行）"""
    pdf_path = os.path.abspath(pdf_path)
    output_path = os.path.abspath(output_path)

    if not os.path.exists(pdf_path):
        print(f"  ✗ 文件不存在: {pdf_path}")
        return False

    os.makedirs(os.path.dirname(output_path) or ".", exist_ok=True)
    ensure_jvm()

    total_pages = get_page_count(pdf_path)
    print(f"  总页数: {total_pages}")

    use_ocr = force_ocr
    if not force_ocr:
        use_ocr = is_scanned_pdf(pdf_path)
    if use_ocr:
        print(f"  [扫描版PDF] 使用 OCR → Aspose.Words 管线")
    else:
        print(f"  [文本型PDF] 使用 Aspose.PDF 直接转换")

    if fmt == "image":
        img_dir = os.path.splitext(output_path)[0] + "_images"
        os.makedirs(img_dir, exist_ok=True)
        files = convert_to_images(pdf_path, img_dir, img_format)
        print(f"  ✓ 生成 {len(files)} 张图片: {img_dir}")
        return True

    if use_ocr and fmt not in ("docx", "html"):
        print(f"  [警告] OCR 管线仅支持 docx/html，回退到 Aspose.PDF 直接转换")
        use_ocr = False

    if total_pages <= chunk_pages:
        if use_ocr:
            convert_ocr(pdf_path, output_path, fmt)
        else:
            convert_direct(pdf_path, output_path, fmt)
        print(f"  ✓ 转换完成: {os.path.basename(output_path)}")
        return True

    # 大文件：拆分 → 并行 → 合并
    num_chunks = math.ceil(total_pages / chunk_pages)
    print(f"  大文件，拆分为 {num_chunks} 个分片（每片 {chunk_pages} 页），{workers} 进程并行")

    tmp_dir = os.path.join(os.path.dirname(output_path), ".pdfconvert_tmp")
    os.makedirs(tmp_dir, exist_ok=True)

    print(f"  [1/3] 拆分 PDF...")
    chunk_paths = split_pdf(pdf_path, tmp_dir, chunk_pages)

    print(f"  [2/3] 并行转换...")
    chunk_outputs = []
    tasks = []
    for idx, cp in enumerate(chunk_paths):
        out = os.path.join(tmp_dir, f"part_{idx:04d}.{fmt}")
        tasks.append((cp, out, fmt, use_ocr))

    with ProcessPoolExecutor(max_workers=workers) as executor:
        futures = {executor.submit(_worker, t): t for t in tasks}
        for future in as_completed(futures):
            try:
                result = future.result()
                chunk_outputs.append(result)
            except Exception as e:
                print(f"    ✗ 分片转换失败: {e}")

    chunk_outputs.sort()
    print(f"  成功转换 {len(chunk_outputs)}/{len(chunk_paths)} 个分片")

    if not chunk_outputs:
        print(f"  ✗ 所有分片转换失败")
        return False

    print(f"  [3/3] 合并...")
    if fmt == "docx":
        merge_docx(chunk_outputs, output_path)
    elif fmt == "html":
        merge_html(chunk_outputs, output_path)
    else:
        base = os.path.splitext(os.path.basename(output_path))[0]
        out_dir = os.path.dirname(output_path) or "."
        for idx, co in enumerate(chunk_outputs):
            final = os.path.join(out_dir, f"{base}_part{idx+1:03d}.{fmt}")
            shutil.copy(co, final)
        print(f"  ✓ 输出 {len(chunk_outputs)} 个分片文件")

    shutil.rmtree(tmp_dir, ignore_errors=True)
    print(f"  ✓ 转换完成: {os.path.basename(output_path)}")
    return True

# ========== 批量目录转换 ==========

def convert_directory(input_dir, output_dir, fmt, **kwargs):
    """批量转换目录下所有 PDF 文件"""
    input_dir = os.path.abspath(input_dir)
    output_dir = os.path.abspath(output_dir)
    os.makedirs(output_dir, exist_ok=True)

    pdf_files = sorted(glob_pyfiles(input_dir))
    if not pdf_files:
        print(f"错误: {input_dir} 下没有找到 PDF 文件")
        return

    print(f"找到 {len(pdf_files)} 个 PDF 文件\n")

    success = 0
    for i, pdf_path in enumerate(pdf_files):
        rel = os.path.relpath(pdf_path, input_dir)
        base = os.path.splitext(rel)[0]
        if fmt == "image":
            out = os.path.join(output_dir, base)
        else:
            out = os.path.join(output_dir, base + "." + fmt)
        os.makedirs(os.path.dirname(out), exist_ok=True)

        print(f"[{i+1}/{len(pdf_files)}] {rel}")
        ok = convert_file(pdf_path, out, fmt, **kwargs)
        if ok:
            success += 1
        print()

    print(f"=== 完成: {success}/{len(pdf_files)} 个文件转换成功 ===")
    print(f"输出目录: {output_dir}")

def glob_pyfiles(directory):
    """递归查找目录下所有 PDF 文件"""
    results = []
    for root, dirs, files in os.walk(directory):
        for f in files:
            if f.lower().endswith(".pdf"):
                results.append(os.path.join(root, f))
    return results

# ========== PDF 合并（多文件 → 一个）==========

def merge_pdfs(pdf_paths, output_path):
    """合并多个 PDF 文件为一个"""
    PdfDocument = J("com.aspose.pdf.Document")

    merged = PdfDocument()
    total_pages = 0

    for i, pdf_path in enumerate(sorted(pdf_paths)):
        print(f"  [{i+1}/{len(pdf_paths)}] {os.path.basename(pdf_path)}")
        doc = PdfDocument(pdf_path)
        pages = doc.getPages()
        page_count = pages.size()
        for j in range(1, page_count + 1):
            merged.getPages().add(pages.get_Item(j))
        total_pages += page_count
        doc.freeMemory()

    merged.save(output_path)
    merged.freeMemory()
    print(f"  ✓ 合并完成: {len(pdf_paths)} 个文件, {total_pages} 页")
    print(f"  ✓ 输出: {output_path}")

# ========== CLI 入口 ==========

def main():
    parser = argparse.ArgumentParser(
        description="PDF 全功能转换工具",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
格式说明:
  【PDF → 其他】  docx / xlsx / pptx / html / image
  【其他 → PDF】  pdf（自动识别 docx/xlsx/pptx/jpg/png 等输入）
  【CAD 转换】    cad2pdf / cad2img
  【PDF 处理】    merge / split / encrypt / passwd / rmwatermark / insert / rotate
  【OCR 识别】    img2txt / img2docx

示例:
  %(prog)s input.pdf -f docx                     # PDF→Word
  %(prog)s input.pdf -f docx --ocr               # 强制 OCR
  %(prog)s input.pdf -f xlsx                     # PDF→Excel
  %(prog)s input.pdf -f pptx                     # PDF→PPT
  %(prog)s input.pdf -f html                     # PDF→HTML
  %(prog)s input.pdf -f image --img-format png   # PDF→图片
  %(prog)s input.docx -f pdf                     # Word→PDF
  %(prog)s input.xlsx -f pdf                     # Excel→PDF
  %(prog)s input.pptx -f pdf                     # PPT→PDF
  %(prog)s photo.jpg -f pdf                      # 图片→PDF
  %(prog)s drawing.dwg -f cad2pdf                # CAD→PDF
  %(prog)s drawing.dwg -f cad2img --img-format png  # CAD→图片
  %(prog)s pdf_dir -f merge -o merged.pdf        # 合并所有PDF
  %(prog)s input.pdf -f split --split-range 1-5  # 提取第1-5页
  %(prog)s input.pdf -f split --split-each       # 每页一个文件
  %(prog)s input.pdf -f encrypt --pwd-open 123456
  %(prog)s input.pdf -f passwd --pwd-old 123 --pwd-new 456
  %(prog)s input.pdf -f rmwatermark              # 删除水印
  %(prog)s input.pdf -f insert --insert-src b.pdf --insert-pos 3
  %(prog)s input.pdf -f rotate --rotate-pages 1,3 --rotate-deg 90
  %(prog)s photo.jpg -f img2txt                  # 图片OCR→TXT
  %(prog)s photo.jpg -f img2docx                 # 图片OCR→Word
        """,
    )
    parser.add_argument("input", help="输入文件或目录路径")
    parser.add_argument("-f", "--format", required=True, choices=SUPPORTED_FORMATS,
                        help="操作类型/输出格式")
    parser.add_argument("-o", "--output", help="输出文件或目录路径")

    # PDF → 其他 选项
    parser.add_argument("--ocr", action="store_true", default=False,
                        help="强制使用 OCR 管线（仅 docx/html 有效）")
    parser.add_argument("-w", "--workers", type=int, default=DEFAULT_WORKERS,
                        help=f"并行进程数（默认 {DEFAULT_WORKERS}）")
    parser.add_argument("-p", "--pages", type=int, default=DEFAULT_CHUNK_PAGES,
                        help=f"每个分片最大页数（默认 {DEFAULT_CHUNK_PAGES}）")
    parser.add_argument("--img-format", default="png", choices=["png", "jpeg", "jpg", "bmp"],
                        help="图片格式（默认 png）")

    # PDF 拆分选项
    parser.add_argument("--split-range", default="",
                        help="拆分页范围，如 '1-5' 或 '1,3,5'")
    parser.add_argument("--split-each", action="store_true", default=False,
                        help="每页拆分为一个文件")

    # PDF 加密选项
    parser.add_argument("--pwd-open", default="",
                        help="打开密码（用户密码）")
    parser.add_argument("--pwd-owner", default="",
                        help="权限密码（所有者密码）")

    # PDF 修改密码
    parser.add_argument("--pwd-old", default="",
                        help="旧密码")
    parser.add_argument("--pwd-new", default="",
                        help="新密码")

    # PDF 插入页面
    parser.add_argument("--insert-src", default="",
                        help="要插入的源 PDF 路径")
    parser.add_argument("--insert-pos", type=int, default=0,
                        help="插入位置（在第N页之后，0=开头）")

    # PDF 旋转页面
    parser.add_argument("--rotate-pages", default="",
                        help="要旋转的页码，逗号分隔，如 '1,3,5'，不填=全部")
    parser.add_argument("--rotate-deg", type=int, default=90, choices=[90, 180, 270],
                        help="旋转角度（90/180/270，默认 90）")

    args = parser.parse_args()

    ensure_jvm()

    inp = args.input
    fmt = args.format

    # ===== PDF 合并 =====
    if fmt == "merge":
        if not os.path.isdir(inp):
            print("错误: 合并模式需要指定目录路径")
            sys.exit(1)
        pdf_files = sorted(glob_pyfiles(inp))
        if not pdf_files:
            print(f"错误: {inp} 下没有找到 PDF 文件")
            sys.exit(1)
        print(f"找到 {len(pdf_files)} 个 PDF 文件:")
        for f in pdf_files:
            print(f"  - {os.path.basename(f)}")
        print()
        out = args.output or os.path.join(inp, "merged.pdf")
        os.makedirs(os.path.dirname(os.path.abspath(out)) or ".", exist_ok=True)
        merge_pdfs(pdf_files, out)

    # ===== PDF 拆分 =====
    elif fmt == "split":
        if not os.path.isfile(inp):
            print("错误: 拆分模式需要指定 PDF 文件路径")
            sys.exit(1)
        out_dir = args.output or os.path.splitext(inp)[0] + "_split"
        os.makedirs(out_dir, exist_ok=True)
        if args.split_each:
            pdf_split_each(inp, out_dir)
        elif args.split_range:
            pdf_split_range(inp, out_dir, args.split_range)
        else:
            print("错误: 请指定 --split-range 或 --split-each")
            sys.exit(1)

    # ===== PDF 加密 =====
    elif fmt == "encrypt":
        if not os.path.isfile(inp):
            print("错误: 需要指定 PDF 文件路径")
            sys.exit(1)
        out = args.output or os.path.splitext(inp)[0] + "_encrypted.pdf"
        pdf_encrypt(inp, out, args.pwd_open, args.pwd_owner)

    # ===== PDF 修改密码 =====
    elif fmt == "passwd":
        if not os.path.isfile(inp):
            print("错误: 需要指定 PDF 文件路径")
            sys.exit(1)
        if not args.pwd_old:
            print("错误: 请指定 --pwd-old 旧密码")
            sys.exit(1)
        out = args.output or os.path.splitext(inp)[0] + "_newpwd.pdf"
        pdf_change_password(inp, out, args.pwd_old, args.pwd_new, args.pwd_owner)

    # ===== PDF 删除水印 =====
    elif fmt == "rmwatermark":
        if not os.path.isfile(inp):
            print("错误: 需要指定 PDF 文件路径")
            sys.exit(1)
        out = args.output or os.path.splitext(inp)[0] + "_nowatermark.pdf"
        pdf_remove_watermark(inp, out)

    # ===== PDF 插入页面 =====
    elif fmt == "insert":
        if not os.path.isfile(inp):
            print("错误: 需要指定 PDF 文件路径")
            sys.exit(1)
        if not args.insert_src:
            print("错误: 请指定 --insert-src 要插入的 PDF 路径")
            sys.exit(1)
        out = args.output or os.path.splitext(inp)[0] + "_inserted.pdf"
        pdf_insert_pages(inp, out, args.insert_src, args.insert_pos)

    # ===== PDF 旋转页面 =====
    elif fmt == "rotate":
        if not os.path.isfile(inp):
            print("错误: 需要指定 PDF 文件路径")
            sys.exit(1)
        page_list = None
        if args.rotate_pages:
            page_list = [int(x.strip()) for x in args.rotate_pages.split(',')]
        out = args.output or os.path.splitext(inp)[0] + "_rotated.pdf"
        pdf_rotate_pages(inp, out, page_list, args.rotate_deg)

    # ===== 其他 → PDF =====
    elif fmt == "pdf":
        if not os.path.isfile(inp):
            print("错误: 需要指定输入文件路径")
            sys.exit(1)
        out = args.output or os.path.splitext(inp)[0] + ".pdf"
        auto_to_pdf(inp, out)

    # ===== CAD → PDF =====
    elif fmt == "cad2pdf":
        if not os.path.isfile(inp):
            print("错误: 需要指定 CAD 文件路径")
            sys.exit(1)
        out = args.output or os.path.splitext(inp)[0] + ".pdf"
        convert_cad_to_pdf(inp, out)

    # ===== CAD → 图片 =====
    elif fmt == "cad2img":
        if not os.path.isfile(inp):
            print("错误: 需要指定 CAD 文件路径")
            sys.exit(1)
        ext = args.img_format
        out = args.output or os.path.splitext(inp)[0] + "." + ext
        convert_cad_to_image(inp, out, ext)

    # ===== 图片 OCR → TXT =====
    elif fmt == "img2txt":
        if not os.path.isfile(inp):
            print("错误: 需要指定图片文件路径")
            sys.exit(1)
        out = args.output or os.path.splitext(inp)[0] + ".txt"
        ocr_image_to_text(inp, out)

    # ===== 图片 OCR → DOCX =====
    elif fmt == "img2docx":
        if not os.path.isfile(inp):
            print("错误: 需要指定图片文件路径")
            sys.exit(1)
        out = args.output or os.path.splitext(inp)[0] + ".docx"
        ocr_image_to_docx(inp, out)

    # ===== PDF → 其他格式（docx/xlsx/pptx/html/image）=====
    else:
        if os.path.isdir(inp):
            out = args.output or inp + "_converted"
            convert_directory(
                inp, out, fmt,
                force_ocr=args.ocr,
                chunk_pages=args.pages,
                workers=args.workers,
                img_format=args.img_format,
            )
        elif os.path.isfile(inp):
            if fmt == "image":
                out = args.output or os.path.splitext(inp)[0] + "_images"
            else:
                out = args.output or os.path.splitext(inp)[0] + "." + fmt
            convert_file(
                inp, out, fmt,
                force_ocr=args.ocr,
                chunk_pages=args.pages,
                workers=args.workers,
                img_format=args.img_format,
            )
        else:
            print(f"错误: {inp} 不存在")
            sys.exit(1)

    if jpype.isJVMStarted():
        jpype.shutdownJVM()


if __name__ == "__main__":
    main()
