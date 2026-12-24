# PDF律卷王 · 文书减容

轻量 PDF 工具：压缩、合并拆分、去空白页、旋转、页码、图片/Word/Excel/PPT 转 PDF，以及密码移除/保留/设置。支持图形界面和命令行。

## 打包成品下载（推荐）

前往 GitHub Releases 页面下载对应系统成品：

**主程序（律师使用）**

- **Windows (64位)**：`PDFLvJuanWang-Windows-x64.exe`（下载直接双击运行）
- **macOS Apple 芯片（M1/M2/M3/M4）**：`PDFLvJuanWang-macOS-AppleSilicon-arm64.dmg`（安装后为 `PDF律卷王.app`）
- **macOS Intel 芯片**：`PDFLvJuanWang-macOS-Intel-x86_64.dmg`（安装后为 `PDF律卷王.app`）

**发码工具（仅管理员）**

- **Windows**：`PDFLvJuanWang-LicenseTool-Windows-x64.exe`
- **macOS Apple 芯片**：`PDFLvJuanWang-LicenseTool-macOS-AppleSilicon-arm64.dmg`（`PDF律卷王发码.app`）
- **macOS Intel**：`PDFLvJuanWang-LicenseTool-macOS-Intel-x86_64.dmg`（`PDF律卷王发码.app`）

### macOS 安装与首次打开说明

1. 双击 `.dmg` 镜像，将 `PDF律卷王.app` 拖入旁边的 `Applications`（应用程序）文件夹即可。
2. **如需存入百度网盘同步空间或通过微信转发给同事**：请直接保存/分享 `.dmg` 单文件，**切勿把解压/安装出来的 `.app` 文件夹直接放进网盘同步或经过 Windows 传输**，否则会丢失 macOS 应用内部的符号链接和可执行权限导致应用损坏无法打开。
3. **正式版已通过 Apple Developer ID 签名与公证**，下载后可直接打开。如自行编译未公证版本并在 macOS 15 / 26 遇到安全提示，可在「系统设置 → 隐私与安全性」底部点击「仍要打开」，或在终端执行：`xattr -dr com.apple.quarantine "/Applications/PDF律卷王.app"`。

### 右键「打开方式」

- **macOS**：安装正式版后，可在 Finder 中对 PDF / 图片 / Word 右键 →「打开方式」→ 选择 `PDF律卷王`；也可把文件拖到程序坞图标上。
- **Windows**：对 PDF 右键 →「打开方式」→「选择其他应用」→ 浏览选中 `PDFLvJuanWang-Windows-x64.exe`，勾选「始终使用此应用打开」。也可把文件拖到 exe 图标上。

## 源码运行（开发调试）

```bash
cd pdf_shrink
pip install -r requirements.txt
```

依赖：`pymupdf`、`Pillow`、`python-docx`（本机已装可直接用）。办公文档转 PDF 另需本机安装 **LibreOffice**（推荐，可转 Word / Excel / PPT）；若只转 Word，也可使用 **Microsoft Word**。AI 助手另需本机安装 **Claude Code**，并自备 DeepSeek API Key。

## 使用

### 图形界面（推荐）

```bash
python3 pdf_shrink.py
# 或
python3 pdf_shrink.py --gui
```

也可双击 `启动.command`（macOS）。

### 授权（律所内部试用）

本软件采用**一人一码 + 本机绑定 + 到期日**离线授权：

- 律师首次启动填写「使用人 + 注册码」完成激活，之后自动绑定本机
- 默认试用截止 **2027-03-01**；到期后仍可打开浏览列表/预览，但不可压缩或处理
- 授权信息保存在用户目录：`~/.pdf_shrink_license.json`

管理员发码（**勿把发码工具发给律师**）：

```bash
# 图形发码工具（推荐）
python3 license_tool.py

# 或命令行
python3 scripts/gen_license.py --id ZS001 --name 张三
python3 scripts/gen_license.py --batch lawyers.csv --out codes.csv --expiry 2027-03-01
```

界面分六个页签；**底部主按钮会跟随当前页签**，方便只用其中一项：

| 页签 | 主按钮 | 功能 |
|------|--------|------|
| 压缩与安全 | 开始压缩 / 开始处理 | 预设、模式、目标体积、密码策略；默认不带页眉页码 |
| 合并 / 拆分 | 合并 PDF | 按列表顺序合并；拆分请用本页按钮 |
| 整理与页码 | 开始整理 | 去空白页、旋转、页眉页脚/页码（不压画质） |
| 图片 / 办公文档 | 开始转换 | 转换上方同一列表中的图片或 Word / Excel / PPT |
| 办案 | 办案处理 | 水印、脱敏、OCR、送达导出等 |
| AI 助手 | 询问助手 | 填写 DeepSeek API Key 后，用本机 Claude Code 与内置律师助手起草文书；可配置北大法宝、聚法 MCP |

上方为**统一待处理列表**（PDF / 图片 / 办公文档带类型标记）。拖入后在下方页签选择要做的事。  
压缩时若也要加页码等，需在压缩页勾选「同时应用整理与页码」。底部左侧为「将执行：…」，右侧仅主按钮与「打开结果位置」。「预览对比」在压缩页；关闭窗口即可退出。

## 更新说明

### v2.4.0（2026-12-24）

- **AI 助手页**：首次使用提示填写 DeepSeek API Key，Key 保存在本机 `~/.pdf_shrink_ai.json`。
- **内置律师助手 skill**：随程序携带 `skills/legal-assistant`，运行时写入独立目录 `~/.pdf_lvjuanwang_ai/claude`，不改动用户自己的 `~/.claude`。
- **调用本机 Claude Code**：通过 DeepSeek 的 Anthropic 兼容接口工作；可把当前列表文件交给助手，生成的 Word 放到输出目录。
- **法律检索 MCP**：可在 AI 助手页填写北大法宝 Token、聚法 API Key，也可粘贴其他 MCP 的 JSON。凭证保存在本机 `~/.pdf_shrink_ai.json`。
- **材料与权限**：列表文件会复制进本次会话目录；助手只能读写该会话目录和输出目录。加密 PDF 会尝试已记住的打开密码。程序只抽取 PDF 文本，扫描件由助手直接阅读并自行判断，不调用本机 OCR。
- 本机需已安装 Claude Code。检查环境：`python3 pdf_shrink.py --ai-self-check`

### v2.3.1（2026-12-05）

- **翻拍整理可先看再出片**：点「一键整理翻拍件」后出现预览。可拖四角贴边、左右旋转，并调节去格线、纸面变白、去折痕、锐化。效果可选智能增强、增亮、黑白、省墨、只校正；斜拍会按四角拉正，红章颜色尽量保留。确认后点「按此整理」。
- **iPhone 照片更好认**：扩展名写成 `.jpeg`、内容仍是 HEIC 的照片也能打开（macOS 用系统 `sips`，装了 pillow-heif 时直接读）。
- **触控板拖入更稳**：macOS 上触控板拖文件时，松手之前系统往往只给类型、不给路径；现在会先接受这类拖放，避免窗口里拖不进去。
- **去掉「接下来想做什么」**：文件拖入后不再多一排意图按钮。要做的事在下方页签里选，底部主按钮执行。

### v2.2.1（2026-12-04）

- **修复 Windows 无法启动**：CI 打包去掉 `--strip`（会损坏 `python312.dll`，报错 Failed to load Python DLL / 内存位置访问无效），改为 `--noupx`
- **修复 macOS 窗口内拖入文件失效**：拖放回调改为 `add`+`replace` 可靠覆盖；授权弹窗关闭后重新注册拖放类型

### v2.2.0（2026-12-04）

- **产品更名**：应用显示名改为 **PDF律卷王**（安装包 ASCII 文件名 `PDFLvJuanWang-*`）
- **一人一码授权**：本地激活、绑定本机；默认试用至 **2027-03-01**；到期后可浏览不可处理
- **发码工具三端安装包**：管理员专用 `PDFLvJuanWang-LicenseTool-*`（图形界面单人/批量 CSV 发码）
- 底部「激活授权」、关于页可查看授权状态与本机编号

### v2.1.2（2026-12-03）

- 安装包瘦身：排除无关依赖、strip；下载文件名改为 ASCII（当时为 `PDFShrink-*`），避免 GitHub 中文名乱码
- 功能同 2.1.1（翻拍整理 / OCR 向导 / 跨平台手机传入）

### v2.1.1（2026-12-03）

进料能力增强 + 跨平台收件夹；在 v1.9 精准脱敏基础上发布。

- **一键整理翻拍件**：裁纸边 → 纠偏 → 增强对比度，带整理前后预览；输出 `*_整理.pdf` 再进 OCR/脱敏
- **安装 OCR…**：检测 Tesseract / chi_sim；macOS 支持一键 `brew install`；Windows/Linux 给命令与说明页
- **手机传入**：默认在各系统「文档」下建 `PDF律卷王-手机传入`（Windows 用系统「文档」已知文件夹；macOS 为 `~/Documents/…`；说明文案随系统切换）；「打开收件夹」「从收件夹导入」，可紧接整理翻拍件
- 继承 v1.9：精准脱敏、翻拍件烧黑、骑缝/旋转页修复、脱敏预览对齐正式处理

### v1.9.0（2026-12-03）

本版重点打磨**办案脱敏 / OCR / 骑缝**在手机翻拍件与裁定书上的稳定性，并完善习惯记忆与界面自适应。

**脱敏涂黑（重点）**

- 扫描件 / 带 `/Rotate` 的翻拍 PDF：按可见坐标把黑块烧进像素，避免「已涂黑但画面上还在」
- 额外词改为**整词精准命中**：不再用单字「法」「唐」「桂」去误伤全文；长句里只涂关键词本身，不整段盖黑
- 涂黑框贴合 OCR/文字层框，去掉按姓名字数乱外扩
- 「预览脱敏命中」与正式处理同一套规则；扫描件预览会临时 OCR（不写回原文件）
- OCR 多轮识别页眉/左上角姓名区；脱敏前自动识别扫描页；有 OCR/脱敏时先识别再压缩，保证清晰度

**骑缝条 / 水印**

- 修复旋转页骑缝条「逻辑已写入、右侧看不见」；旋转页坐标统一换算后再落笔

**稳定与体验**

- 修复 CropBox 越界导致 OCR/脱敏中断；统一修正页面框
- 习惯记忆：办案敏感项默认关、会话安全默认；配方可记可套
- 界面自适应多分辨率，办案页分组折叠更清晰
- 覆盖备份、仅处理选中、Word.Quit、加密校验、临时文件清理等运行时加固

律师向增强（v1.8.1）：

- 转换页明确提示 Word / Excel / PPT 支持范围，并检测 LibreOffice / Word 可用性
- 无 LibreOffice 时提前阻止 Excel / PPT 转换，避免点了才报错

律师向增强（v1.8）：

- 办案页分组折叠：常用 / 敏感 / 页面微调
- OCR 勾选时检测 Tesseract 与 chi_sim；脱敏支持涂前预览，扫描件可提示先 OCR
- 纠偏 / 裁边 / OCR 只处理扫描页，加快大卷宗
- 可管理法院体积档（添加/删除/清空自定义）；「输出到本案文件夹」「仅处理选中项」
- 电子送达导出固定律所默认配方（10MB + 去密 + 水印 + 编号 + 报告）
- 处理报告默认仅 PDF

律师向增强（v1.7）：

- 上传体积一键档：微信 20MB、网上立案 10MB、邮件 8MB、仲裁/检察 20MB
- 合并可生成文首目录和按文件名的书签，并核对总页数
- 批量编号另存（`{seq}` `{name}` `{case}` `{party}`），也可直接改原文件名
- 案卷顺序模板可保存，并按文件名关键词重排
- 扫描件 OCR 文字层（需本机 Tesseract 与 chi_sim）、身份证/手机/银行卡/自定义词脱敏涂黑
- 斜向水印、右侧骑缝条、分册起始页码、奇偶页脚、装订边距、单页旋转、纠偏、裁边
- 合并前可看选中 PDF 的首页缩略图
- 「电子送达导出」：压到目标体积、去掉打开密码、加水印、编号并写报告
- 记住配方，可再套用；完成后可生成处理报告（默认仅 PDF）
- 覆盖原文件、去掉密码、脱敏涂黑前会再次确认
- Excel / PPT 可转 PDF；图片支持 A4 四宫格，长截图自动分页

律师向增强（v1.5）：

- 加密/受限 PDF 默认倾向「保留密码」；点「去掉密码」才会改为移除
- 拖入后粗判扫描件，可一键改「整页重绘」
- 列表支持上移/下移与拖拽排序（合并顺序）
- 手动拆分提供「诉讼卷宗 / 证据分册 / 申请执行」命名模板
- 「最近案件目录」记住常用输出文件夹；添加/拖入文件夹后可选择立即按当前设置处理
- 完成后可「打开结果位置」（访达/资源管理器定位文件）
- 单一待处理列表容纳 PDF / 图片 / 办公文档（带类型标记），转换页不再另建列表

### 命令行

```bash
# 单文件（默认「平衡」预设）
python3 pdf_shrink.py 报告.pdf

# 压到 ≤ 10MB（自动降档尝试）
python3 pdf_shrink.py 大卷宗.pdf --target-mb 10

# 覆盖原文件并备份 .bak
python3 pdf_shrink.py a.pdf --overwrite

# 只处理第 2–5 页
python3 pdf_shrink.py a.pdf --from-page 2 --to-page 5

# 去空白页 + 旋转 90° + 加页码
python3 pdf_shrink.py 扫描.pdf --remove-blank --rotate 90 --page-numbers

# 合并 / 拆分
python3 pdf_shrink.py a.pdf b.pdf --merge 合并.pdf
python3 pdf_shrink.py 卷宗.pdf --split-every 10 -o ./parts
python3 pdf_shrink.py 卷宗.pdf --split-ranges "1-8 封面;9-20 证据;21-"
python3 pdf_shrink.py 卷宗.pdf --split-after 8,15
python3 pdf_shrink.py 卷宗.pdf --split-extract "1-3,7,10-12"

# 图片 / Word 转 PDF
python3 pdf_shrink.py *.jpg --images-to-pdf 相册.pdf
python3 pdf_shrink.py 合同.docx --office-to-pdf
```

## 功能一览

| 功能 | 说明 |
|------|------|
| 拖放添加 | PDF / 图片 / Word·Excel·PPT / 文件夹 |
| 目标体积 | 指定 ≤ N MB，自动尝试更强压缩 |
| 合并 / 拆分 | 多文件合并；按每 N 页拆分；按页码范围 / 切开位置 / 抽页手动拆分 |
| 页码范围 | 界面与 `--from-page` / `--to-page` |
| 覆盖原文件 | 可选 `.bak` 备份 |
| 预览对比 | 原图 vs 试压第 1 页 |
| 图片转 PDF | 多图按序合成 |
| 办公文档转 PDF | Word / Excel / PPT；推荐 LibreOffice，仅 Word 时可用 Microsoft Word |
| 旋转 | 0 / 90 / 180 / 270 |
| 页眉页脚 | 支持 `{page}` `{total}` `{name}` |
| 去空白页 | 粗略识别无文字近白页 |
| 六档预设 | 不压缩 / 极致 / 高压缩 / 平衡 / 高质量 / 印刷级 |
| 智能压缩 | 压缩内嵌图片，尽量保留文字与书签 |
| 整页重绘 | 适合扫描件 |
| 仅处理密码 | 不压缩画质，只改安全属性/页面工具 |
| 密码策略 | 打开密码 ≠ 输出密码；remove / keep / set |
| 记住选项 | 下次启动恢复（密码不落盘） |
| 办案增强 | 体积档、目录书签、编号、OCR、脱敏、水印骑缝、送达导出、配方与处理报告 |

## 密码与安全

「打开密码」和「输出密码」是两件独立的事：

| 需求 | 做法 |
|------|------|
| 原 PDF 打开时要密码 | 填写「打开密码」，或 `--password` |
| 压缩后去掉密码 / 解除限制 | 输出安全选「移除…」（默认）或 `--security remove` |
| 压缩后仍保持加密 | 「保留原文件密码」或 `--security keep` |
| 给输出设新打开密码 | 「设置新密码」或 `--security set --set-password '…'` |
| 只改密码、不压画质 | 模式选「仅处理密码」或 `-m security` |

## 预设说明

| 预设 | 质量 | DPI | 适用场景 |
|------|------|-----|----------|
| none | — | — | 不压缩画质（只改密码 / 加页码 / 整理页面） |
| extreme | 35 | 96 | 仅需可读的存档 |
| high | 55 | 120 | 日常微信/邮件分享 |
| balanced | 72 | 150 | 推荐，清晰度与体积兼顾 |
| quality | 85 | 200 | 打印预览 |
| print | 92 | 300 | 尽量保留细节 |

## 模式怎么选？

- **文字版 / 办公文档** → `smart`（智能压缩）
- **扫描件 / 拍照 PDF** → `rebuild`（整页重绘）
- **只处理密码 / 页面工具** → `security`（不压缩画质）

## 版权声明

Copyright © 2026 唐学智 版权所有（广西瀛桂律师事务所专用版，保留所有权利）。
