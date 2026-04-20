# SKILL.md — PPT Notes to Word

> 将 PPT（PPTX 或内嵌 PPT 的 Word 文档）导出为 Word 讲义，每页 = 幻灯片图片 + 备注文字（仿宋 16pt、首行缩进两字符、1.5 倍行距）。

## 触发词

- 「导出讲义」
- 「PPT 转 Word 讲义」
- 「PPT notes」
- 「幻灯片导出 Word」

---

## 输入

- 一个 PPTX 文件（原始文件）
- 或一个内嵌 PPT 的 DOCX 文件（Word 中内嵌了 PowerPoint 对象）

---

## 前置条件

### 字体要求（必须）

```bash
# 微软雅黑（LibreOffice 渲染用）
# 从 GitHub 镜像下载并安装：
curl -L "https://raw.githubusercontent.com/fernvenue/microsoft-yahei/master/msyh.ttc" -o ~/Library/Fonts/msyh.ttc
fc-cache -f

# 仿宋（Word 备注用，macOS 通常自带）
# 验证：fc-list | grep FangSong
```

### 依赖

```bash
pip3 install python-docx pymupdf
# python-docx ≥ 1.0（Word 生成）
# pymupdf ≥ 1.27（PDF 渲染）
```

---

## 执行流程

### 第一步：确认文件格式

```bash
file yourfile.pptx   # 确认真实格式
file yourfile.docx   # Word 可能内嵌 PPT
```

两种格式处理路径不同：
- **PPTX**：直接解压 → LibreOffice 导出 PDF → PyMuPDF 渲染 PNG
- **内嵌 PPT 的 DOCX**：解压 → 提取 `word/embeddings/*.sldx` → 解压 sldx → 取 `ppt/media/image1.jpeg`

### 第二步：渲染幻灯片为高清图片

**针对 PPTX：**
```bash
# 1. LibreOffice 导出 PDF（确保系统有微软雅黑字体）
soffice --headless --convert-to pdf --outdir /tmp /tmp/input.pptx

# 2. PyMuPDF 渲染为 PNG（3x = ~300dpi，2880×1620）
python3 scripts/render_slides.py /tmp/input.pdf /tmp/slides_out/
# 输出：slide_01.png, slide_02.png ...
```

**针对内嵌 PPT 的 DOCX：**
```bash
python3 scripts/extract_embedded_slides.py /tmp/input.docx /tmp/slides_out/
# 输出：slide_1.jpg, slide_2.jpg ...（从 sldx 提取）
```

### 第三步：提取备注（按段落，保留结构）

```bash
python3 scripts/extract_notes.py /tmp/input.pptx /tmp/notes_full.json
# 输出格式：{"1": "第一段文字\n第二段文字", "2": "...", ...}
```

**关键**：必须先按 `<a:p>` 拆段落，再按 `<a:t>` 拼文字。禁止直接把所有 `<a:t>` 扁平化拼接。

### 第四步：生成 Word

```bash
python3 scripts/build_doc.py \
    --slides /tmp/slides_out/ \
    --notes /tmp/notes_full.json \
    --output /tmp/output.docx
```

Word 格式规范：
- 每张幻灯片一个分页
- 结构：`【投影片 N】` 标题 → 幻灯片图片（居中） → 备注段落
- 备注：仿宋 16pt、`w:line="360" w:lineRule="auto"`（1.5 倍行距）、`w:ind w:firstLineChars="200"`（首行缩进两字符）
- 中文字体必须同时设 `w:eastAsia` 和 `w:ascii`

---

## 输出

- Word 讲义文件（`.docx`）
- 每页结构：幻灯片截图 + 备注（多段落保留）

---

## 已知限制

| 限制 | 说明 |
|------|------|
| LibreOffice DPI 不可控 | 只能靠 PyMuPDF 渲染倍数补偿（3x = 300dpi）|
| 系统必须有微软雅黑 | 否则 LibreOffice fallback 导致字体失真 |
| macOS 字体路径 | `~/Library/Fonts/`（用户级），`/Library/Fonts/`（系统级）|

---

## 踩坑记录

- ❌ 直接拼接所有 `<a:t>` 会丢失段落结构 → 必须先拆 `<a:p>`
- ❌ `python-docx` 中文字体只设 `font.name` 不足 → 必须同时设 `w:eastAsia`
- ❌ `soffice --convert-to png` 只能输出一张图 → 必须走 PDF 中转
- ❌ GitHub raw 链接直接下载返回 HTML → 用 `api.github.com` 获取真实 `download_url`
- ⚠️ PyMuPDF 渲染 PDF 时报 `MuPDF error: format error: No common ancestor` 不影响渲染结果，可忽略
