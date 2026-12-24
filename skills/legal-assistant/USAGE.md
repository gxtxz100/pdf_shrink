# 律师助手 Skill 使用指南

## 在 Cursor CLI 中使用

### 方法1：将技能移到正确的目录

将 legal-assistant/ 文件夹移到 openskills 搜索的目录：

*# 移到全局 Claude 技能目录*

Cp  /Users/apple/Desktop/myskills/legal-assistant   ~/.claude/skills/

*# 然后使用 openskills 读取*

npx openskills read legal-assistant

### 方法2：在当前目录创建 .claude/skills/

### *# 在当前工作区创建技能目录*

### mkdir -p /Users/apple/Desktop/myskills/.claude/skills/

### *# 移动技能文件夹*

### mv /Users/apple/Desktop/myskills/legal-assistant /Users/apple/Desktop/myskills/.claude/skills/

### *# 然后使用 openskills 读取*

### npx openskills read legal-assistant



### 方法一：加载 Skill（推荐）

在 Cursor 的对话中，使用以下命令加载 skill：

```bash
npx openskills read legal-assistant
```

或者如果 skill 文件在本地：

```bash
npx openskills read /Users/apple/Desktop/test3/legal-assistant.skill
```

加载后，Claude 将自动了解如何使用这个 skill 来协助你完成法律文书工作。

### 方法二：直接使用脚本

#### 1. 格式化已有文档

如果你已经有一个 Word 文档需要格式化为公文格式：

```bash
cd /Users/apple/Desktop/test3/legal-assistant
python3 scripts/format_document.py input.docx output.docx
```

**选项**：
- `--no-page-number`：不添加页码
- `--no-detect-headings`：不自动检测标题

**示例**：
```bash
python3 scripts/format_document.py my_document.docx formatted.docx
python3 scripts/format_document.py my_document.docx formatted.docx --no-page-number
```

#### 2. 生成新的法律文书

**步骤 1：查看支持的文书类型**
```bash
python3 scripts/create_legal_document.py --list
```

**步骤 2：查看 JSON 模板**
```bash
python3 scripts/create_legal_document.py --template 起诉状
python3 scripts/create_legal_document.py --template 辩护词
python3 scripts/create_legal_document.py --template 取保候审申请书
```

**步骤 3：准备 JSON 内容文件**

创建一个 JSON 文件（例如 `complaint.json`），参考模板填写内容：

```json
{
  "title": "民事起诉状",
  "plaintiff": "张三，男，1980年1月1日出生，汉族，住址：XX市XX区XX路XX号",
  "defendant": "李四，男，1985年5月5日出生，汉族，住址：XX市XX区XX路XX号",
  "requests": [
    "判令被告向原告支付借款本金人民币100,000元",
    "判令被告向原告支付逾期利息"
  ],
  "facts_and_reasons": "原告与被告系朋友关系...",
  "evidence": [
    "借条一份，证明借贷关系",
    "银行转账凭证一份"
  ],
  "court": "XX市XX区人民法院",
  "signer": "张三",
  "date": "二〇二四年一月二十日",
  "footnotes": [
    "最高人民法院微信公众号：《民间借贷司法解释理解与适用》，2023年1月1日。"
  ]
}
```

**步骤 4：生成 Word 文档**
```bash
python3 scripts/create_legal_document.py 起诉状 complaint.json output.docx
```

## 在 Cursor 对话中使用

### 示例对话 1：生成起诉状

```
用户：帮我生成一份民事起诉状

Claude：[加载 skill 后]
请提供以下信息：
1. 原告信息（姓名、性别、出生日期、住址等）
2. 被告信息
3. 诉讼请求
4. 事实与理由
5. 证据清单
6. 受诉法院

[用户提供信息后，Claude 会生成 JSON 并调用脚本生成 Word 文档]
```

### 示例对话 2：格式化文档

```
用户：帮我格式化这个文档为公文格式

Claude：[加载 skill 后]
请提供文档路径，我会帮你格式化为符合公文格式要求的文档。

[Claude 会调用 format_document.py 脚本]
```

### 示例对话 3：法律检索

```
用户：帮我检索关于民间借贷纠纷的相关法条和案例

Claude：[加载 skill 后]
根据官方来源优先原则，我会为你检索：
1. 《中华人民共和国民法典》相关法条
2. 最高人民法院相关司法解释
3. 指导性案例和参考案例
4. 法院公众号相关文章

[Claude 会提供检索结果，并可在文书中使用脚注引用]
```

## 安装依赖

如果脚本无法运行，请先安装依赖：

```bash
pip3 install python-docx
```

或者：

```bash
pip install python-docx
```

## 支持的文书类型

### 民事诉讼类
- 起诉状
- 答辩状
- 上诉状
- 代理词

### 刑事诉讼类
- 辩护词
- 辩护意见
- 取保候审申请书
- 羁押必要性审查申请书
- 不予逮捕申请书

### 其他文书
- 律师函
- 法律意见书
- 合同审查意见
- 证据目录
- 阅卷笔录

## 脚注功能

在 JSON 内容中添加 `footnotes` 字段，可以自动生成脚注：

```json
{
  "footnotes": [
    "最高人民法院微信公众号：《XXX》，2023年1月1日。",
    "参见北京市第一中级人民法院（2022）京01民终1234号。",
    "《民法典合同编理解与适用》，人民法院出版社，2021年版，第123页。"
  ]
}
```

脚注会在文档末尾自动生成，格式符合公文要求。

## 常见问题

### Q: 如何知道 skill 是否已加载？
A: 加载后，Claude 会显示 skill 的内容摘要，你可以直接说"帮我生成起诉状"来测试。

### Q: 脚本报错 "command not found: python"？
A: 使用 `python3` 代替 `python`。

### Q: 如何查看所有可用的命令选项？
A: 运行脚本时加上 `--help` 参数：
```bash
python3 scripts/create_legal_document.py --help
python3 scripts/format_document.py --help
```

### Q: 生成的文档格式不对？
A: 确保你的系统已安装以下字体：
- 仿宋_GB2312
- 黑体
- 楷体_GB2312
- 方正小标宋简体

如果没有这些字体，文档可能显示为默认字体，但格式结构仍然正确。

## 快速开始

1. **加载 skill**：
   ```bash
   npx openskills read legal-assistant
   ```

2. **在对话中直接使用**：
   - "帮我生成一份起诉状"
   - "格式化这个文档"
   - "检索相关法条和案例"

3. **或直接使用脚本**：
   ```bash
   python3 scripts/create_legal_document.py --list
   python3 scripts/create_legal_document.py --template 起诉状
   ```
