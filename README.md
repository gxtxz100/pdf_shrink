# PDF Shrink

轻量 PDF 工具：压缩、合并拆分、去空白页、旋转、页码、图片/Word 转 PDF，以及密码移除/保留/设置。支持图形界面和命令行。

## 打包成品下载（推荐）

前往 GitHub Releases 页面下载对应系统成品：

- **Windows (64位)**：`PDF-Shrink-Windows-x64.exe`（下载直接双击运行）
- **macOS Apple 芯片（M1/M2/M3/M4）**：`PDF-Shrink-macOS-AppleSilicon-arm64.dmg`
- **macOS Intel 芯片**：`PDF-Shrink-macOS-Intel-x86_64.dmg`

### macOS 安装与首次打开说明

1. 双击 `.dmg` 镜像，将 `PDF Shrink.app` 拖入旁边的 `Applications`（应用程序）文件夹即可。
2. **如需存入百度网盘同步空间或通过微信转发给同事**：请直接保存/分享 `.dmg` 单文件，**切勿把解压/安装出来的 `.app` 文件夹直接放进网盘同步或经过 Windows 传输**，否则会丢失 macOS 应用内部的符号链接和可执行权限导致应用损坏无法打开。
3. **正式版已通过 Apple Developer ID 签名与公证**，下载后可直接打开。如自行编译未公证版本并在 macOS 15 / 26 遇到安全提示，可在「系统设置 → 隐私与安全性」底部点击「仍要打开」，或在终端执行：`xattr -dr com.apple.quarantine "/Applications/PDF Shrink.app"`。

### 右键「打开方式」

- **macOS**：安装正式版后，可在 Finder 中对 PDF / 图片 / Word 右键 →「打开方式」→ 选择 `PDF Shrink`；也可把文件拖到程序坞图标上。
- **Windows**：对 PDF 右键 →「打开方式」→「选择其他应用」→ 浏览选中 `PDF-Shrink-Windows-x64.exe`，勾选「始终使用此应用打开」。也可把文件拖到 exe 图标上。

## 源码运行（开发调试）

```bash
cd pdf_shrink
pip install -r requirements.txt
```

依赖很少：仅 `pymupdf` 与 `Pillow`（本机已装可直接用）。Word 转 PDF 另需本机安装 **LibreOffice**（推荐）或 **Microsoft Word**。

## 使用

### 图形界面（推荐）

```bash
python3 pdf_shrink.py
# 或
python3 pdf_shrink.py --gui
```

也可双击 `启动.command`（macOS）。

界面分四个页签；**底部主按钮会跟随当前页签**，方便只用其中一项：

| 页签 | 主按钮 | 功能 |
|------|--------|------|
| 压缩与安全 | 开始压缩 / 开始处理 | 预设、模式、目标体积、密码策略；默认不带页眉页码 |
| 合并 / 拆分 | 合并 PDF | 按列表顺序合并；拆分请用本页按钮 |
| 整理与页码 | 开始整理 | 去空白页、旋转、页眉页脚/页码（不压画质） |
| 图片 / Word 转 PDF | 开始转换 | 转换上方同一列表中的图片/Word |

上方为**统一待处理列表**（PDF / 图片 / Word 带类型标记）。拖入后可选「接下来想做什么」。  
压缩时若也要加页码等，需在压缩页勾选「同时应用整理与页码」。底部左侧为「将执行：…」，右侧仅主按钮与「打开结果位置」。「预览对比」在压缩页；关闭窗口即可退出。

律师向增强（v1.5）：

- 加密/受限 PDF 默认倾向「保留密码」；点「去掉密码」才会改为移除
- 拖入后粗判扫描件，可一键改「整页重绘」
- 列表支持上移/下移与拖拽排序（合并顺序）
- 手动拆分提供「诉讼卷宗 / 证据分册 / 申请执行」命名模板
- 「最近案件目录」记住常用输出文件夹；添加/拖入文件夹后可选择立即按当前设置处理
- 完成后可「打开结果位置」（访达/资源管理器定位文件）
- 单一待处理列表容纳 PDF / 图片 / Word（带类型标记），转换页不再另建列表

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
| 拖放添加 | PDF / 图片 / Word / 文件夹 |
| 目标体积 | 指定 ≤ N MB，自动尝试更强压缩 |
| 合并 / 拆分 | 多文件合并；按每 N 页拆分；按页码范围 / 切开位置 / 抽页手动拆分 |
| 页码范围 | 界面与 `--from-page` / `--to-page` |
| 覆盖原文件 | 可选 `.bak` 备份 |
| 预览对比 | 原图 vs 试压第 1 页 |
| 图片转 PDF | 多图按序合成 |
| Word 转 PDF | 需 LibreOffice 或 Microsoft Word |
| 旋转 | 0 / 90 / 180 / 270 |
| 页眉页脚 | 支持 `{page}` `{total}` `{name}` |
| 去空白页 | 粗略识别无文字近白页 |
| 六档预设 | 不压缩 / 极致 / 高压缩 / 平衡 / 高质量 / 印刷级 |
| 智能压缩 | 压缩内嵌图片，尽量保留文字与书签 |
| 整页重绘 | 适合扫描件 |
| 仅处理密码 | 不压缩画质，只改安全属性/页面工具 |
| 密码策略 | 打开密码 ≠ 输出密码；remove / keep / set |
| 记住选项 | 下次启动恢复（密码不落盘） |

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
