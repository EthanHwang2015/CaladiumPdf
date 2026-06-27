# PDF 全功能转换工具使用说明

## 概述

`pdfconvert.py` 是一个基于 Aspose 库的 PDF 全功能命令行工具，覆盖 [pdf.wps.cn](https://pdf.wps.cn/) 所有已上线功能。

### 功能总览

| 类别 | 功能 | 格式参数 |
|------|------|----------|
| **PDF → 其他** | PDF 转 Word | `-f docx` |
| | PDF 转 Excel | `-f xlsx` |
| | PDF 转 PPT | `-f pptx` |
| | PDF 转 HTML | `-f html` |
| | PDF 转图片 | `-f image` |
| **其他 → PDF** | Word/Excel/PPT/图片 → PDF | `-f pdf` |
| | CAD → PDF | `-f cad2pdf` |
| | CAD → 图片 | `-f cad2img` |
| **PDF 处理** | 合并多个 PDF | `-f merge` |
| | 拆分 PDF（按范围/每页） | `-f split` |
| | 加密 PDF（设置密码） | `-f encrypt` |
| | 修改 PDF 密码 | `-f passwd` |
| | 删除 PDF 水印 | `-f rmwatermark` |
| | 插入页面 | `-f insert` |
| | 旋转页面 | `-f rotate` |
| **OCR 识别** | 图片提取文字 → TXT | `-f img2txt` |
| | 图片提取文字 → Word | `-f img2docx` |

---

## 环境要求

- Python 3.8+
- JDK 17+
- JPype（Python-Java 桥接库）
- python-docx + lxml（DOCX 合并功能）

## 安装依赖

```bash
pip install jpype1 python-docx lxml
```

## 目录结构

```
CaladiumPdf/
├── pdfconvert.py              # 主程序
├── libs/                      # Aspose JAR 包目录
│   ├── aspose-ocr-25.12.0-cracked.jar
│   ├── aspose-pdf-25.12.cracked.jar
│   ├── aspose-words-25.12-jdk17-cracked.jar
│   ├── aspose-cells-25.12-cracked.jar
│   ├── aspose-slides-25.12-jdk16-cracked.jar
│   ├── aspose-cad-25.10-cracked.jar
│   └── onnxruntime.jar
├── aspose_data/               # OCR 模型数据
├── fonts/
│   └── SongtiSC-Regular.ttf
└── input.pdf
```

---

## 命令格式

```bash
python pdfconvert.py <输入路径> -f <格式> [选项]
```

### 通用参数

| 参数 | 必填 | 说明 |
|------|------|------|
| `input` | 是 | 输入文件或目录路径 |
| `-f, --format` | 是 | 操作类型（见功能总览） |
| `-o, --output` | 否 | 输出文件或目录路径（不指定则自动生成） |

### PDF → 其他格式专用参数

| 参数 | 说明 |
|------|------|
| `--ocr` | 强制使用 OCR 管线（仅 `docx`/`html` 有效） |
| `-w, --workers N` | 并行进程数（默认 4） |
| `-p, --pages N` | 大文件每分片最大页数（默认 20） |
| `--img-format` | 图片格式：`png`/`jpeg`/`bmp`（默认 `png`） |

### PDF 拆分专用参数

| 参数 | 说明 |
|------|------|
| `--split-range 1-5` | 提取指定页范围（支持 `1-5` 或 `1,3,5`） |
| `--split-each` | 每页独立拆分为一个文件 |

### 加密/密码专用参数

| 参数 | 说明 |
|------|------|
| `--pwd-open 密码` | 打开密码（用户密码） |
| `--pwd-owner 密码` | 权限密码（所有者密码） |
| `--pwd-old 旧密码` | 修改密码时填写的旧密码 |
| `--pwd-new 新密码` | 修改密码时的新密码 |

### 插入页面专用参数

| 参数 | 说明 |
|------|------|
| `--insert-src 路径` | 要插入的源 PDF 文件路径 |
| `--insert-pos N` | 插入位置（在第 N 页之后，0 = 开头） |

### 旋转页面专用参数

| 参数 | 说明 |
|------|------|
| `--rotate-pages 1,3` | 要旋转的页码列表（不填 = 全部页） |
| `--rotate-deg 90` | 旋转角度：`90` / `180` / `270`（默认 90） |

---

## 功能详解

### 1. PDF → DOCX（Word 文档）

自动检测 PDF 类型：
- **文本型**：Aspose.PDF 直接转换，保留原始排版
- **扫描版**：OCR 识别文字 → Aspose.Words 生成 DOCX

```bash
python pdfconvert.py input.pdf -f docx                # 自动检测
python pdfconvert.py input.pdf -f docx -o output.docx
python pdfconvert.py input.pdf -f docx --ocr          # 强制 OCR
python pdfconvert.py pdf_dir -f docx -o output_dir    # 批量转换
python pdfconvert.py big.pdf -f docx -w 4 -p 20       # 大文件并行
```

---

### 2. PDF → XLSX（Excel）

```bash
python pdfconvert.py input.pdf -f xlsx
python pdfconvert.py input.pdf -f xlsx -o output.xlsx
```

---

### 3. PDF → PPTX（PowerPoint）

```bash
python pdfconvert.py input.pdf -f pptx
python pdfconvert.py input.pdf -f pptx -o output.pptx
```

---

### 4. PDF → HTML

```bash
python pdfconvert.py input.pdf -f html
python pdfconvert.py input.pdf -f html --ocr           # 扫描版 OCR
```

---

### 5. PDF → 图片

```bash
python pdfconvert.py input.pdf -f image                # 默认 PNG
python pdfconvert.py input.pdf -f image --img-format jpeg
python pdfconvert.py input.pdf -f image -o my_images/
```

每页导出为 `page_0001.png`、`page_0002.png`……，分辨率 150 DPI。

---

### 6. Word / Excel / PPT / 图片 → PDF

工具根据输入文件扩展名自动选择转换引擎：

```bash
python pdfconvert.py input.docx -f pdf            # Word → PDF
python pdfconvert.py input.xlsx -f pdf            # Excel → PDF
python pdfconvert.py input.pptx -f pdf            # PPT → PDF
python pdfconvert.py photo.jpg -f pdf             # 图片 → PDF
python pdfconvert.py photo.png -f pdf -o out.pdf
```

支持输入格式：`.docx .doc .rtf .odt` / `.xlsx .xls .csv .ods` / `.pptx .ppt .odp` / `.jpg .png .bmp .gif .tiff`

---

### 7. CAD → PDF

```bash
python pdfconvert.py drawing.dwg -f cad2pdf
python pdfconvert.py drawing.dxf -f cad2pdf -o output.pdf
```

支持 DWG、DXF、IGES、PLT 等 CAD 格式。

---

### 8. CAD → 图片

```bash
python pdfconvert.py drawing.dwg -f cad2img                    # 默认 PNG
python pdfconvert.py drawing.dwg -f cad2img --img-format jpeg
python pdfconvert.py drawing.dxf -f cad2img -o drawing.png
```

---

### 9. PDF 合并

```bash
python pdfconvert.py pdf_dir -f merge                  # 输出到 pdf_dir/merged.pdf
python pdfconvert.py pdf_dir -f merge -o combined.pdf
```

---

### 10. PDF 拆分

```bash
# 提取第 1-5 页
python pdfconvert.py input.pdf -f split --split-range 1-5

# 提取第 1、3、5 页
python pdfconvert.py input.pdf -f split --split-range 1,3,5

# 每页独立拆分
python pdfconvert.py input.pdf -f split --split-each

# 指定输出目录
python pdfconvert.py input.pdf -f split --split-range 1-10 -o out_dir/
```

---

### 11. PDF 加密

```bash
# 设置打开密码
python pdfconvert.py input.pdf -f encrypt --pwd-open 123456

# 同时设置打开密码和权限密码
python pdfconvert.py input.pdf -f encrypt --pwd-open 123456 --pwd-owner owner789

# 指定输出路径
python pdfconvert.py input.pdf -f encrypt --pwd-open 123456 -o secure.pdf
```

---

### 12. PDF 修改密码

```bash
# 修改密码（--pwd-new 为新密码，留空则移除密码）
python pdfconvert.py input.pdf -f passwd --pwd-old 123456 --pwd-new newpass

# 移除密码
python pdfconvert.py input.pdf -f passwd --pwd-old 123456 --pwd-new ""
```

---

### 13. PDF 删除水印

```bash
python pdfconvert.py input.pdf -f rmwatermark
python pdfconvert.py input.pdf -f rmwatermark -o clean.pdf
```

---

### 14. PDF 插入页面

将另一个 PDF 的全部页面插入到指定位置：

```bash
# 在第 3 页之后插入 insert.pdf
python pdfconvert.py input.pdf -f insert --insert-src insert.pdf --insert-pos 3

# 在开头插入（insert-pos 0）
python pdfconvert.py input.pdf -f insert --insert-src cover.pdf --insert-pos 0 -o result.pdf
```

---

### 15. PDF 旋转页面

```bash
# 旋转所有页面 90°
python pdfconvert.py input.pdf -f rotate --rotate-deg 90

# 旋转第 1、3 页 180°
python pdfconvert.py input.pdf -f rotate --rotate-pages 1,3 --rotate-deg 180

# 旋转第 2 页 270° 并指定输出
python pdfconvert.py input.pdf -f rotate --rotate-pages 2 --rotate-deg 270 -o rotated.pdf
```

---

### 16. 图片 OCR → TXT

```bash
python pdfconvert.py photo.jpg -f img2txt
python pdfconvert.py screenshot.png -f img2txt -o result.txt
```

---

### 17. 图片 OCR → DOCX

```bash
python pdfconvert.py photo.jpg -f img2docx
python pdfconvert.py screenshot.png -f img2docx -o result.docx
```

---

## 技术架构

### 依赖库说明

| JAR 包 | 用途 |
|--------|------|
| `aspose-pdf-25.12.cracked.jar` | PDF 读取、拆分、直接转换、图片导出、合并、加密、水印、插入、旋转 |
| `aspose-words-25.12-jdk17-cracked.jar` | Word→PDF、OCR后生成DOCX/HTML、图片OCR→DOCX |
| `aspose-cells-25.12-cracked.jar` | Excel→PDF |
| `aspose-slides-25.12-jdk16-cracked.jar` | PPT→PDF |
| `aspose-cad-25.10-cracked.jar` | CAD→PDF、CAD→图片 |
| `aspose-ocr-25.12.0-cracked.jar` | 扫描PDF/图片 OCR 文字识别（支持中文） |
| `onnxruntime.jar` | OCR 推理引擎 |

### 关键函数

| 函数 | 功能 |
|------|------|
| `is_scanned_pdf()` | 检测 PDF 是否为扫描版 |
| `split_pdf()` | 按页数拆分 PDF（用于大文件并行） |
| `convert_direct()` | Aspose.PDF 直接转换 |
| `convert_ocr()` | OCR → Aspose.Words 转换 |
| `convert_to_images()` | PDF → 图片 |
| `convert_word_to_pdf()` | Word → PDF |
| `convert_excel_to_pdf()` | Excel → PDF |
| `convert_ppt_to_pdf()` | PPT → PDF |
| `convert_image_to_pdf()` | 图片 → PDF |
| `convert_cad_to_pdf()` | CAD → PDF |
| `convert_cad_to_image()` | CAD → 图片 |
| `pdf_split_range()` | 按页范围提取 PDF |
| `pdf_split_each()` | 每页拆分为文件 |
| `pdf_encrypt()` | PDF 加密 |
| `pdf_change_password()` | 修改 PDF 密码 |
| `pdf_remove_watermark()` | 删除 PDF 水印 |
| `pdf_insert_pages()` | 插入页面 |
| `pdf_rotate_pages()` | 旋转页面 |
| `ocr_image_to_text()` | 图片 OCR → TXT |
| `ocr_image_to_docx()` | 图片 OCR → DOCX |
| `merge_docx()` | XML 级合并 DOCX |
| `merge_html()` | 合并 HTML |
| `merge_pdfs()` | 合并多个 PDF |
| `convert_file()` | 单文件 PDF 转换（自动检测、拆分、并行） |
| `convert_directory()` | 目录批量转换 |

---

## 常见问题

### Q1: 扫描版 PDF 转 XLSX/PPTX 效果不好？

OCR 管线仅输出纯文字，对 `xlsx`/`pptx` 会自动回退到 Aspose.PDF 直接转换（可能只包含图片）。建议先转 `docx` 再手动整理。

### Q2: 大文件转换太慢？

- 增加并行进程：`-w 8`
- 减少每片页数：`-p 10`
- 每个进程会启动独立 JVM，注意内存占用

### Q3: OCR 识别结果为空？

- 确认 `aspose_data/` 目录存在且含 OCR 模型文件
- 确认 `onnxruntime.jar` 在 `libs/` 目录
- 确认图片/PDF 含可识别的图像内容

### Q4: Word/Excel/PPT → PDF 报错？

- 确认 `aspose-words/cells/slides-xxx-cracked.jar` 存在于 `libs/`
- 确认 JDK 版本：Words 需要 JDK 17，Slides 需要 JDK 16+

### Q5: CAD 文件转换失败？

- 确认 `aspose-cad-25.10-cracked.jar` 存在
- 支持格式：DWG、DXF、DWF、DWFX、IGES、PLT、CF2 等
- 不支持 PDF→CAD（反向转换）

### Q6: 默认输出路径规则

| 输入类型 | 格式 | 默认输出 |
|----------|------|---------|
| 单文件 | docx/xlsx/pptx/html/pdf | `输入文件名.格式` |
| 单文件 | image | `输入文件名_images/` 目录 |
| 单文件 | split | `输入文件名_split/` 目录 |
| 单文件 | encrypt | `输入文件名_encrypted.pdf` |
| 单文件 | rmwatermark | `输入文件名_nowatermark.pdf` |
| 单文件 | insert | `输入文件名_inserted.pdf` |
| 单文件 | rotate | `输入文件名_rotated.pdf` |
| 目录 | merge | `输入目录/merged.pdf` |
| 目录 | 其他 | `输入目录名_converted/` 目录 |
