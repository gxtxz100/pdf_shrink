# PDF Shrink

轻量 PDF 压缩工具：兼顾文件体积与清晰度，支持图形界面和命令行。

## 打包成品下载（推荐）

前往 GitHub Releases 页面下载对应系统成品：

- **Windows (64位)**：`PDF-Shrink-Windows-x64.exe`（下载直接双击运行）
- **macOS Apple 芯片（M1/M2/M3/M4）**：`PDF-Shrink-macOS-AppleSilicon-arm64.dmg`
- **macOS Intel 芯片**：`PDF-Shrink-macOS-Intel-x86_64.dmg`

### macOS 安装与首次打开说明

1. 双击 `.dmg` 镜像，将 `PDF Shrink.app` 拖入旁边的 `Applications`（应用程序）文件夹即可。
2. **如需存入百度网盘同步空间或通过微信转发给同事**：请直接保存/分享 `.dmg` 单文件，**切勿把解压/安装出来的 `.app` 文件夹直接放进网盘同步或经过 Windows 传输**，否则会丢失 macOS 应用内部的符号链接和可执行权限导致应用损坏无法打开。
3. **正式版已通过 Apple Developer ID 签名与公证**，下载后可直接打开。如自行编译未公证版本并在 macOS 15 / 26 遇到安全提示，可在「系统设置 → 隐私与安全性」底部点击「仍要打开」，或在终端执行：`xattr -dr com.apple.quarantine "/Applications/PDF Shrink.app"`。

## 源码运行（开发调试）

```bash
cd pdf_shrink
pip install -r requirements.txt
```

依赖很少：仅 `pymupdf` 与 `Pillow`（本机已装可直接用）。

## 使用

### 图形界面（推荐）

```bash
python3 pdf_shrink.py
# 或
python3 pdf_shrink.py --gui
```

也可双击 `启动.command`（macOS）。

### 命令行

```bash
# 单文件（默认「平衡」预设）
python3 pdf_shrink.py 报告.pdf

# 指定输出
python3 pdf_shrink.py 报告.pdf -o 报告_小.pdf

# 选择预设
python3 pdf_shrink.py 扫描件.pdf -p high -m rebuild

# 批量压缩目录
python3 pdf_shrink.py ./pdfs -o ./out -r

# 自定义质量与 DPI
python3 pdf_shrink.py a.pdf -q 65 --dpi 140

# 灰度进一步缩小
python3 pdf_shrink.py a.pdf -g
```

## 功能一览

| 功能 | 说明 |
|------|------|
| 拖放添加 | 图形界面直接拖入单个/多个 PDF 文件或文件夹（自动递归扫描） |
| 默认源目录输出 | 未指定输出目录时，默认保存到各源文件所在目录 |
| 五档预设 | 极致 / 高压缩 / 平衡 / 高质量 / 印刷级 |
| 智能压缩 | 压缩内嵌图片，尽量保留可选中文字与书签 |
| 整页重绘 | 适合扫描件、图片型 PDF |
| 仅处理密码 | 不压缩画质，只去密 / 保留 / 设置密码 |
| 批量处理 | 多文件 / 文件夹（可递归） |
| 灰度模式 | 进一步减小体积 |
| 清除元数据 | 去掉标题、作者等信息 |
| 页码范围 | `--from-page` / `--to-page` |
| 打开加密 PDF | `--password`（解锁原文件，不是给输出设密） |
| 输出安全策略 | `--security remove\|keep\|set`；设密用 `--set-password` |
| 体积对比 | 显示压缩前后大小与节省比例 |
| 安全回退 | 智能模式下若压缩后更大且无需改密码，保留原内容 |

## 密码与安全

「打开密码」和「输出密码」是两件独立的事：

| 需求 | 做法 |
|------|------|
| 原 PDF 打开时要密码 | 在界面填写「打开密码」，或命令行 `--password`；批量时密码不对会弹窗询问 |
| 压缩后去掉密码 / 解除打印复制限制 | 输出安全选「移除密码与权限限制」（默认），或 `--security remove` |
| 压缩后仍保持加密（涉密文件） | 输出安全选「保留原文件密码」，或 `--security keep` |
| 给输出重新设一个打开密码 | 输出安全选「设置新密码」，或 `--security set --set-password '新密码'` |
| 只想去密/加密，不想压画质 | 模式选「仅处理密码」，或 `-m security` |

```bash
# 去掉打开密码（不压缩画质）
python3 pdf_shrink.py 加密件.pdf -m security --password '原密码' --security remove

# 压缩并保留原密码
python3 pdf_shrink.py 加密件.pdf --password '原密码' --security keep

# 压缩后改设新密码，并禁止复制
python3 pdf_shrink.py 报告.pdf --security set --set-password '新密码' --deny-copy
```

## 预设说明

| 预设 | 质量 | DPI | 适用场景 |
|------|------|-----|----------|
| extreme | 35 | 96 | 仅需可读的存档 |
| high | 55 | 120 | 日常微信/邮件分享 |
| balanced | 72 | 150 | 推荐，清晰度与体积兼顾 |
| quality | 85 | 200 | 打印预览 |
| print | 92 | 300 | 尽量保留细节 |

## 模式怎么选？

- **文字版 / 办公文档** → `smart`（智能压缩）
- **扫描件 / 拍照 PDF** → `rebuild`（整页重绘）
- **只处理密码 / 权限** → `security`（不压缩画质）

## 版权声明

Copyright © 2026 唐学智 版权所有（广西瀛桂律师事务所专用版，保留所有权利）。
