#!/usr/bin/env python3
"""
法律文书生成脚本
直接生成符合公文格式要求的Word法律文书

功能：
1. 支持多种法律文书类型
2. 自动设置公文格式（字体、字号、行距、页边距）
3. 支持脚注功能
4. 支持证据目录表格

支持的文书类型：
- 民事诉讼类：起诉状、答辩状、上诉状、代理词
- 刑事诉讼类：辩护词、辩护意见、取保候审申请书、羁押必要性审查申请书、不予逮捕申请书
- 其他文书：律师函、法律意见书、合同审查意见、证据目录、阅卷笔录

用法：
    python create_legal_document.py <文书类型> <内容JSON文件> <输出文件>
    python create_legal_document.py --list  # 列出所有支持的文书类型
    python create_legal_document.py --template <文书类型>  # 显示JSON模板
"""

import sys
import json
import argparse
from pathlib import Path
from datetime import datetime

try:
    from docx import Document
    from docx.shared import Pt, Cm, Inches
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement
except ImportError:
    print("错误: 请先安装python-docx库")
    print("安装命令: pip install python-docx")
    sys.exit(1)


# 支持的文书类型
DOCUMENT_TYPES = {
    '起诉状': '民事起诉状',
    '答辩状': '民事答辩状', 
    '上诉状': '民事上诉状',
    '代理词': '代理词',
    '辩护词': '辩护词',
    '辩护意见': '辩护意见',
    '取保候审申请书': '取保候审申请书',
    '羁押必要性审查申请书': '羁押必要性审查申请书',
    '不予逮捕申请书': '不予逮捕申请书',
    '律师函': '律师函',
    '法律意见书': '法律意见书',
    '合同审查意见': '合同审查意见',
    '证据目录': '证据目录',
    '阅卷笔录': '阅卷笔录',
}

# 脚注编号字符
FOOTNOTE_MARKS = ['①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧', '⑨', '⑩',
                  '⑪', '⑫', '⑬', '⑭', '⑮', '⑯', '⑰', '⑱', '⑲', '⑳']

# JSON模板
TEMPLATES = {
    '起诉状': {
        "title": "民事起诉状",
        "plaintiff": "张三，男，1980年1月1日出生，汉族，住址：XX市XX区XX路XX号，身份证号：XXXXXXXXXXXXXXXXXX，联系电话：138XXXXXXXX",
        "defendant": "李四，男，1985年5月5日出生，汉族，住址：XX市XX区XX路XX号，身份证号：XXXXXXXXXXXXXXXXXX，联系电话：139XXXXXXXX",
        "requests": [
            "判令被告向原告支付借款本金人民币100,000元",
            "判令被告向原告支付逾期利息人民币X元（按年利率X%计算，自X年X月X日起至实际清偿之日止）",
            "本案诉讼费用由被告承担"
        ],
        "facts_and_reasons": "原告与被告系朋友关系。X年X月X日，被告因资金周转需要向原告借款人民币100,000元，双方约定借款期限为X个月，年利率为X%。原告于当日通过银行转账方式将上述款项支付给被告。借款到期后，原告多次向被告催要，被告至今未予偿还。\n\n原告认为，原、被告之间的借贷关系合法有效，被告应当按照约定履行还款义务。根据《中华人民共和国民法典》第六百七十五条、第六百七十六条的规定，被告应当返还借款并支付利息。",
        "evidence": [
            "借条一份，证明原、被告之间存在借贷关系及借款金额",
            "银行转账凭证一份，证明原告已实际支付借款",
            "催款短信记录，证明原告曾向被告催要借款"
        ],
        "court": "XX市XX区人民法院",
        "signer": "张三",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '答辩状': {
        "title": "民事答辩状",
        "respondent": "李四，男，1985年5月5日出生，住址：XX市XX区XX路XX号",
        "appellant": "张三，男，住址：XX市XX区XX路XX号",
        "defense_opinion": "答辩人认为，原告的诉讼请求缺乏事实和法律依据，应当依法予以驳回。",
        "facts_and_reasons": "一、关于借款金额的问题\n答辩人确认曾向原告借款，但借款金额并非原告所称的100,000元，实际借款金额为80,000元。\n\n二、关于还款情况\n答辩人已于X年X月X日通过银行转账方式向原告偿还借款50,000元，原告对此未予确认。\n\n三、关于利息的问题\n双方并未约定利息，原告主张的利息缺乏依据。",
        "evidence": [
            "银行转账凭证，证明答辩人已偿还部分借款",
            "微信聊天记录，证明双方未约定利息"
        ],
        "court": "XX市XX区人民法院",
        "signer": "李四",
        "date": "二〇二四年一月二十五日",
        "footnotes": []
    },
    '上诉状': {
        "title": "民事上诉状",
        "appellant": "李四，男，1985年5月5日出生，住址：XX市XX区XX路XX号",
        "appellee": "张三，男，住址：XX市XX区XX路XX号",
        "case_info": "上诉人因与被上诉人民间借贷纠纷一案，不服XX市XX区人民法院X年X月X日作出的（20XX）X民初XXXX号民事判决，现提起上诉。",
        "requests": [
            "撤销XX市XX区人民法院（20XX）X民初XXXX号民事判决",
            "改判驳回被上诉人的全部诉讼请求，或发回重审",
            "一、二审诉讼费用由被上诉人承担"
        ],
        "reasons": "一、原审判决认定事实错误\n原审判决认定上诉人借款金额为100,000元，与事实不符。实际借款金额仅为80,000元，且上诉人已偿还50,000元。\n\n二、原审判决适用法律错误\n原审判决支持被上诉人的利息请求，但双方并未约定利息，原审判决适用法律错误。",
        "court": "XX市中级人民法院",
        "signer": "李四",
        "date": "二〇二四年二月一日",
        "footnotes": []
    },
    '代理词': {
        "title": "代理词",
        "introduction": "XX律师事务所接受原告张三的委托，指派本律师担任其与被告李四民间借贷纠纷一案的诉讼代理人。经过查阅案卷材料、参与庭审，现发表如下代理意见：",
        "facts": "本案的基本事实是：X年X月X日，被告因资金周转需要向原告借款人民币100,000元，并出具借条一份。原告于当日通过银行转账方式将款项支付给被告。借款到期后，被告未能按约还款。",
        "legal_analysis": "根据《中华人民共和国民法典》第六百七十五条规定，借款人应当按照约定的期限返还借款。第六百七十六条规定，借款人未按照约定的期限返还借款的，应当按照约定或者国家有关规定支付逾期利息。本案中，被告未按约还款，应当承担相应的法律责任。",
        "conclusion": "综上所述，原告的诉讼请求事实清楚、证据充分、于法有据，恳请法庭依法支持原告的全部诉讼请求。",
        "court": "XX市XX区人民法院",
        "law_firm": "XX律师事务所",
        "lawyer": "王律师",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '辩护词': {
        "title": "辩护词",
        "introduction": "XX律师事务所接受被告人王某的委托，指派本律师担任其涉嫌盗窃罪一案的辩护人。辩护人经过会见被告人、查阅案卷材料、参与庭审，现发表如下辩护意见：",
        "facts_analysis": "一、关于案件事实\n公诉机关指控被告人盗窃财物价值人民币5,000元，但辩护人认为，根据现有证据，被告人实际盗窃的财物价值仅为3,000元。\n\n二、关于证据分析\n1. 被害人陈述的被盗物品价值存在夸大；\n2. 价格鉴定意见书的鉴定程序存在瑕疵。",
        "legal_analysis": "根据《中华人民共和国刑法》第二百六十四条及相关司法解释的规定，盗窃公私财物数额较大的，处三年以下有期徒刑、拘役或者管制，并处或者单处罚金。本案中，即使认定被告人构成盗窃罪，其涉案金额也应认定为3,000元，属于数额较大的情形。",
        "defense_opinion": "1. 被告人系初犯、偶犯，到案后如实供述犯罪事实，依法可以从轻处罚；\n2. 被告人已赔偿被害人损失并取得谅解，依法可以从轻处罚；\n3. 被告人认罪认罚，依法可以从宽处理。",
        "conclusion": "综上所述，辩护人恳请法庭综合考虑本案的事实、证据及被告人的悔罪表现，依法对被告人从轻处罚。",
        "court": "XX市XX区人民法院",
        "law_firm": "XX律师事务所",
        "lawyer": "王律师",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '辩护意见': {
        "title": "辩护意见",
        "authority": "XX市XX区人民检察院",
        "introduction": "XX律师事务所接受犯罪嫌疑人王某家属的委托，指派本律师担任王某涉嫌盗窃罪一案审查起诉阶段的辩护人。现就本案提出如下辩护意见：",
        "case_info": "犯罪嫌疑人：王某，男，XX岁，XX市人\n涉嫌罪名：盗窃罪\n案件来源：XX市XX区公安分局移送",
        "defense_points": "一、关于案件定性\n辩护人认为，本案应当认定为盗窃罪，公安机关的定性正确。\n\n二、关于从轻、减轻情节\n1. 犯罪嫌疑人系初犯、偶犯；\n2. 犯罪嫌疑人到案后如实供述犯罪事实，具有坦白情节；\n3. 犯罪嫌疑人已退赔被害人损失并取得谅解；\n4. 犯罪嫌疑人自愿认罪认罚。",
        "requests": "综上，辩护人恳请贵院综合考虑本案的事实、证据及犯罪嫌疑人的认罪悔罪表现，依法对犯罪嫌疑人作出从宽处理决定。",
        "law_firm": "XX律师事务所",
        "lawyer": "王律师",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '取保候审申请书': {
        "title": "取保候审申请书",
        "applicant": "XX律师事务所王律师，系犯罪嫌疑人王某的辩护人",
        "suspect": "王某，男，XX岁，身份证号XXXXXXXXXXXXXXXXXX",
        "request": "申请对犯罪嫌疑人王某取保候审",
        "facts_and_reasons": "一、犯罪嫌疑人符合取保候审的条件\n根据《中华人民共和国刑事诉讼法》第六十七条的规定，犯罪嫌疑人王某符合取保候审的条件：\n1. 犯罪嫌疑人涉嫌的盗窃罪，可能判处有期徒刑以上刑罚，但采取取保候审不致发生社会危险性；\n2. 犯罪嫌疑人有固定住所和稳定收入，不会逃避侦查、起诉和审判；\n3. 犯罪嫌疑人不会妨碍证人作证或串供。\n\n二、犯罪嫌疑人的具体情况\n1. 犯罪嫌疑人系初犯、偶犯，此前无违法犯罪记录；\n2. 犯罪嫌疑人有稳定的工作和家庭；\n3. 犯罪嫌疑人已如实供述犯罪事实，认罪态度良好。",
        "guarantee_method": "申请人愿意提供保证金人民币XX元作为担保，或者由符合条件的保证人提供担保。",
        "authority": "XX市XX区公安分局",
        "signer": "王律师",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '羁押必要性审查申请书': {
        "title": "羁押必要性审查申请书",
        "applicant": "XX律师事务所王律师，系犯罪嫌疑人王某的辩护人",
        "suspect": "王某，男，XX岁，身份证号XXXXXXXXXXXXXXXXXX",
        "request": "申请对犯罪嫌疑人王某进行羁押必要性审查",
        "facts_and_reasons": "一、申请羁押必要性审查的事实和理由\n犯罪嫌疑人王某因涉嫌盗窃罪于X年X月X日被XX市XX区公安分局刑事拘留，后经贵院批准逮捕。现羁押于XX市看守所。\n\n二、不需要继续羁押的理由\n1. 案件证据已经收集固定，继续羁押已无必要；\n2. 犯罪嫌疑人涉案金额较小，可能判处较轻刑罚；\n3. 犯罪嫌疑人已如实供述犯罪事实，认罪悔罪态度良好；\n4. 犯罪嫌疑人家属已赔偿被害人损失并取得谅解；\n5. 犯罪嫌疑人有固定住所和家庭，不会逃跑或妨碍诉讼。\n\n三、法律依据\n根据《中华人民共和国刑事诉讼法》第九十五条的规定，犯罪嫌疑人、被告人被逮捕后，人民检察院仍应当对羁押的必要性进行审查。",
        "authority": "XX市XX区人民检察院",
        "signer": "王律师",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '不予逮捕申请书': {
        "title": "不予逮捕申请书",
        "applicant": "XX律师事务所王律师，系犯罪嫌疑人王某的辩护人",
        "suspect": "王某，男，XX岁，身份证号XXXXXXXXXXXXXXXXXX",
        "request": "申请对犯罪嫌疑人王某不予批准逮捕",
        "facts_and_reasons": "一、犯罪嫌疑人不符合逮捕条件\n根据《中华人民共和国刑事诉讼法》第八十一条的规定，逮捕应当具备以下条件：有证据证明有犯罪事实，可能判处徒刑以上刑罚，采取取保候审尚不足以防止社会危险性。辩护人认为，犯罪嫌疑人王某不符合上述逮捕条件：\n\n1. 犯罪嫌疑人涉案金额较小，社会危害性较轻；\n2. 犯罪嫌疑人系初犯、偶犯，此前无违法犯罪记录；\n3. 犯罪嫌疑人有固定住所和稳定工作，不存在社会危险性；\n4. 犯罪嫌疑人已如实供述犯罪事实，不存在毁灭证据、干扰证人作证或串供的可能。\n\n二、建议变更强制措施\n综上，辩护人认为对犯罪嫌疑人采取取保候审措施足以保障诉讼的顺利进行，恳请贵院依法不予批准逮捕，并建议变更为取保候审。",
        "authority": "XX市XX区人民检察院",
        "signer": "王律师",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '律师函': {
        "title": "律师函",
        "recipient": "XX公司",
        "introduction": "XX律师事务所依法接受张三先生的委托，指派本律师就贵公司拖欠张三先生工资一事发出本律师函。",
        "facts": "据张三先生反映：张三先生于X年X月X日入职贵公司，担任XX职务，双方签订了书面劳动合同，约定月工资为人民币XX元。张三先生在职期间，贵公司未按时足额支付其X年X月至X月的工资共计人民币XX元。张三先生多次向贵公司催要，贵公司至今未予支付。",
        "legal_analysis": "根据《中华人民共和国劳动法》第五十条的规定，工资应当以货币形式按月支付给劳动者本人，不得克扣或者无故拖欠劳动者的工资。贵公司未按时足额支付张三先生工资的行为，已违反上述法律规定，侵害了张三先生的合法权益。",
        "requests": [
            "自收到本函之日起7日内，向张三先生支付拖欠的工资人民币XX元",
            "向张三先生支付延迟支付工资的赔偿金"
        ],
        "consequences": "如贵公司在上述期限内仍不履行支付义务，张三先生将依法向劳动争议仲裁委员会申请仲裁，届时贵公司将承担更大的法律责任和经济损失。",
        "law_firm": "XX律师事务所",
        "lawyer": "王律师",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '法律意见书': {
        "title": "法律意见书",
        "client": "XX公司",
        "introduction": "XX律师事务所接受贵公司的委托，就贵公司拟进行的股权收购事项出具法律意见书。本律师事务所指派王律师负责本项目的法律尽职调查和法律意见书的出具工作。",
        "facts": "一、项目概况\n贵公司拟收购目标公司XX%的股权，交易对价为人民币XX万元。\n\n二、尽职调查情况\n本律师事务所对目标公司进行了法律尽职调查，调查范围包括：公司设立及存续、股权结构、重大合同、知识产权、诉讼及仲裁、劳动用工等方面。",
        "legal_analysis": "一、目标公司的设立及存续\n目标公司依法设立，合法存续，不存在需要终止的法定情形。\n\n二、股权结构\n目标公司的股权结构清晰，拟转让的股权不存在质押、查封等权利限制情形。\n\n三、风险提示\n1. 目标公司存在一起未决诉讼，涉案金额为人民币XX万元；\n2. 目标公司部分劳动合同不规范，存在劳动用工风险。",
        "conclusion": "综合上述法律分析，本律师事务所认为：\n1. 本次股权收购交易在法律上是可行的；\n2. 建议贵公司在交易对价中预留一定比例的款项作为风险准备金；\n3. 建议在股权转让协议中约定卖方的陈述与保证条款及违约责任。",
        "law_firm": "XX律师事务所",
        "lawyer": "王律师",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '合同审查意见': {
        "title": "合同审查意见",
        "client": "XX公司",
        "contract_info": {
            "name": "《货物买卖合同》",
            "parties": "甲方：XX公司；乙方：YY公司",
            "date": "2024年1月15日",
            "subject": "设备采购"
        },
        "review_points": [
            {
                "clause": "第三条 价款及支付方式",
                "issue": "合同约定采用银行承兑汇票支付，但未约定汇票的期限",
                "risk": "中",
                "suggestion": "建议明确约定银行承兑汇票的期限不超过6个月"
            },
            {
                "clause": "第五条 验收标准",
                "issue": "验收标准约定不明确，仅约定'符合国家标准'",
                "risk": "高",
                "suggestion": "建议明确具体的验收标准和验收程序"
            },
            {
                "clause": "第八条 违约责任",
                "issue": "违约金比例过低（仅为合同金额的5%）",
                "risk": "中",
                "suggestion": "建议将违约金比例调整为合同金额的10%-20%"
            }
        ],
        "conclusion": "综上，本合同存在上述法律风险，建议贵公司与对方协商修改相关条款后再行签署。",
        "lawyer": "王律师",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '证据目录': {
        "title": "证据目录",
        "case_name": "张三诉李四民间借贷纠纷案",
        "case_number": "（2024）X民初XXXX号",
        "submitter": "原告张三",
        "evidence": [
            {"number": "1", "name": "借条", "source": "被告出具", "purpose": "证明借贷关系成立及借款金额", "page": "1"},
            {"number": "2", "name": "银行转账凭证", "source": "XX银行", "purpose": "证明原告已实际支付借款", "page": "2-3"},
            {"number": "3", "name": "催款短信记录", "source": "原告手机截图", "purpose": "证明原告曾向被告催款", "page": "4-5"},
            {"number": "4", "name": "微信聊天记录", "source": "原告微信截图", "purpose": "证明被告承诺还款", "page": "6-8"}
        ],
        "date": "二〇二四年一月二十日",
        "footnotes": []
    },
    '阅卷笔录': {
        "title": "阅卷笔录",
        "case_info": {
            "case_name": "王某涉嫌盗窃罪案",
            "case_number": "X公（刑）字〔2024〕XXX号",
            "suspect": "王某",
            "crime": "盗窃罪"
        },
        "materials": [
            {"volume": "卷一", "content": "立案决定书、拘留证、逮捕证等程序性文书", "pages": "1-20"},
            {"volume": "卷一", "content": "犯罪嫌疑人王某的讯问笔录（3次）", "pages": "21-45"},
            {"volume": "卷一", "content": "被害人陈述", "pages": "46-52"},
            {"volume": "卷二", "content": "证人证言", "pages": "1-30"},
            {"volume": "卷二", "content": "现场勘验笔录及照片", "pages": "31-50"},
            {"volume": "卷二", "content": "价格鉴定意见书", "pages": "51-55"}
        ],
        "key_points": [
            {
                "item": "犯罪嫌疑人供述",
                "content": "王某在三次讯问中均承认实施了盗窃行为，但对被盗物品价值的陈述有所出入：第一次供述约3,000元，第二次供述约4,000元，第三次供述约3,500元。"
            },
            {
                "item": "被害人陈述",
                "content": "被害人称被盗物品价值约5,000元，但未能提供购买凭证。"
            },
            {
                "item": "价格鉴定",
                "content": "价格鉴定意见书认定被盗物品价值为4,500元，但鉴定时未通知犯罪嫌疑人到场。"
            }
        ],
        "analysis": "一、关于盗窃数额\n犯罪嫌疑人供述与被害人陈述对盗窃数额存在较大差异，价格鉴定程序存在瑕疵，建议就盗窃数额问题进行重点辩护。\n\n二、关于量刑情节\n犯罪嫌疑人系初犯、偶犯，到案后如实供述，具有坦白情节，建议争取从轻处罚。",
        "lawyer": "王律师",
        "date": "二〇二四年一月二十日",
        "footnotes": []
    }
}


def set_chinese_font(run, font_name, font_size, bold=False):
    """
    设置中文字体
    
    参数:
        run: 文本运行对象
        font_name: 字体名称
        font_size: 字号（磅）
        bold: 是否加粗
    """
    run.font.name = font_name
    run.font.size = Pt(font_size)
    run.font.bold = bold
    # 设置中文字体
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font_name)
    # 设置西文字体
    run._element.rPr.rFonts.set(qn('w:ascii'), font_name)
    run._element.rPr.rFonts.set(qn('w:hAnsi'), font_name)


def set_paragraph_format(paragraph, first_indent_chars=0, font_size=16):
    """
    设置段落格式（符合公文标准）
    
    参数:
        paragraph: 段落对象
        first_indent_chars: 首行缩进字符数（0表示不缩进）
        font_size: 字体大小（磅），用于计算缩进
    """
    # 首行缩进（2字符 = 2 × 字号）
    if first_indent_chars > 0:
        paragraph.paragraph_format.first_line_indent = Pt(first_indent_chars * font_size)
    else:
        paragraph.paragraph_format.first_line_indent = Pt(0)
    
    # 段前段后间距
    paragraph.paragraph_format.space_before = Pt(0)
    paragraph.paragraph_format.space_after = Pt(0)
    
    # 固定行距28磅
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    paragraph.paragraph_format.line_spacing = Pt(28)
    
    # 两端对齐
    paragraph.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def add_page_number(doc):
    """
    添加页码（格式：- X -，四号仿宋）
    根据公文标准：页码位于页面底端居中，格式为"- 1 -"，四号仿宋（14磅）
    """
    for section in doc.sections:
        footer = section.footer
        footer.is_linked_to_previous = False
        paragraph = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
        paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
        # 清除已有内容
        paragraph.clear()
        
        # 添加 "- "
        run1 = paragraph.add_run("- ")
        set_chinese_font(run1, '仿宋_GB2312', 14)
        
        # 添加页码字段
        run_page = paragraph.add_run()
        fldChar1 = OxmlElement('w:fldChar')
        fldChar1.set(qn('w:fldCharType'), 'begin')
        run_page._r.append(fldChar1)
        
        run_instr = paragraph.add_run()
        instrText = OxmlElement('w:instrText')
        instrText.text = "PAGE"
        run_instr._r.append(instrText)
        # 为页码字段设置字体
        set_chinese_font(run_instr, '仿宋_GB2312', 14)
        
        run_end = paragraph.add_run()
        fldChar2 = OxmlElement('w:fldChar')
        fldChar2.set(qn('w:fldCharType'), 'end')
        run_end._r.append(fldChar2)
        
        # 添加 " -"
        run4 = paragraph.add_run(" -")
        set_chinese_font(run4, '仿宋_GB2312', 14)


def add_footnotes_section(doc, footnotes):
    """
    在文档末尾添加脚注部分
    格式：小五号仿宋（9磅），行距18磅
    """
    if not footnotes:
        return
    
    # 添加分隔线
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_before = Pt(28)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(18)
    run = p.add_run('─' * 40)
    set_chinese_font(run, '仿宋_GB2312', 9)
    
    # 添加脚注内容
    for i, footnote in enumerate(footnotes):
        if i < len(FOOTNOTE_MARKS):
            mark = FOOTNOTE_MARKS[i]
        else:
            mark = f'[{i + 1}]'
        
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p.paragraph_format.line_spacing = Pt(18)
        
        run = p.add_run(f'{mark} {footnote}')
        set_chinese_font(run, '仿宋_GB2312', 9)


def add_title(doc, title):
    """
    添加文书标题
    格式：二号方正小标宋简体（或黑体），居中，段后一行
    """
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(28)  # 段后一行（28磅）
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(28)
    run = p.add_run(title)
    # 使用方正小标宋简体，如果系统没有则使用黑体作为备选
    try:
        set_chinese_font(run, '方正小标宋简体', 22, bold=False)
    except:
        set_chinese_font(run, '黑体', 22, bold=True)


def add_heading1(doc, text):
    """
    添加一级标题（如"一、"）
    格式：黑体，三号（16磅），首行缩进2字符
    """
    p = doc.add_paragraph()
    # 首行缩进2字符
    set_paragraph_format(p, first_indent_chars=2, font_size=16)
    run = p.add_run(text)
    set_chinese_font(run, '黑体', 16)


def add_heading2(doc, text):
    """
    添加二级标题（如"（一）"）
    格式：楷体_GB2312，三号（16磅），首行缩进2字符
    """
    p = doc.add_paragraph()
    # 首行缩进2字符
    set_paragraph_format(p, first_indent_chars=2, font_size=16)
    run = p.add_run(text)
    set_chinese_font(run, '楷体_GB2312', 16)


def add_heading3(doc, text):
    """
    添加三级标题（如"1."）
    格式：仿宋_GB2312加粗，三号（16磅），首行缩进2字符
    """
    p = doc.add_paragraph()
    # 首行缩进2字符
    set_paragraph_format(p, first_indent_chars=2, font_size=16)
    run = p.add_run(text)
    set_chinese_font(run, '仿宋_GB2312', 16, bold=True)


def add_body_text(doc, text, first_indent=True):
    """
    添加正文
    格式：仿宋_GB2312，三号（16磅），首行缩进2字符，固定行距28磅
    """
    # 处理多段落文本
    paragraphs = text.split('\n')
    for para_text in paragraphs:
        if para_text.strip():
            p = doc.add_paragraph()
            if first_indent:
                # 首行缩进2字符
                set_paragraph_format(p, first_indent_chars=2, font_size=16)
            else:
                set_paragraph_format(p, first_indent_chars=0, font_size=16)
            run = p.add_run(para_text)
            set_chinese_font(run, '仿宋_GB2312', 16)


def add_signature(doc, signer, date):
    """
    添加落款（签名和日期）
    格式：仿宋_GB2312，三号（16磅），右对齐，右缩进约4字符
    """
    if signer:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_before = Pt(28)  # 落款前空一行
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.right_indent = Cm(2)  # 右缩进约4字符
        p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p.paragraph_format.line_spacing = Pt(28)
        run = p.add_run(signer)
        set_chinese_font(run, '仿宋_GB2312', 16)
    
    if date:
        p2 = doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p2.paragraph_format.first_line_indent = Pt(0)
        p2.paragraph_format.space_before = Pt(0)
        p2.paragraph_format.space_after = Pt(0)
        p2.paragraph_format.right_indent = Cm(2)
        p2.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        p2.paragraph_format.line_spacing = Pt(28)
        run2 = p2.add_run(date)
        set_chinese_font(run2, '仿宋_GB2312', 16)


def add_zhici(doc, recipient):
    """
    添加"此致"敬语
    格式：首行顶格写"此致"，下一行空两格写收文单位
    """
    # "此致"顶格
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_before = Pt(28)  # 此致前空一行
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    p.paragraph_format.line_spacing = Pt(28)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = p.add_run("此致")
    set_chinese_font(run, '仿宋_GB2312', 16)
    
    # 收文单位（顶格或空两格）
    if recipient:
        p2 = doc.add_paragraph()
        set_paragraph_format(p2, first_indent_chars=0, font_size=16)
        p2.alignment = WD_ALIGN_PARAGRAPH.LEFT
        run2 = p2.add_run(recipient)
        set_chinese_font(run2, '仿宋_GB2312', 16)


def init_document():
    """
    初始化文档并设置格式
    
    根据《党政机关公文格式》（GB/T 9704—2012）设置：
    - 纸张：A4（210mm × 297mm）
    - 页边距：上3.7cm，下3.5cm，左2.8cm，右2.6cm
    - 正文：仿宋_GB2312，三号（16磅），固定行距28磅
    - 首行缩进：2字符
    """
    doc = Document()
    
    # 设置页面格式（A4纸张）
    section = doc.sections[0]
    section.top_margin = Cm(3.7)
    section.bottom_margin = Cm(3.5)
    section.left_margin = Cm(2.8)
    section.right_margin = Cm(2.6)
    section.page_width = Cm(21)
    section.page_height = Cm(29.7)
    
    # 设置默认样式（正文样式）
    style = doc.styles['Normal']
    style.font.name = '仿宋_GB2312'
    style.font.size = Pt(16)  # 三号字
    # 设置行距为固定值28磅
    style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    style.paragraph_format.line_spacing = Pt(28)
    # 首行缩进2字符（2 × 16磅 = 32磅）
    style.paragraph_format.first_line_indent = Pt(32)
    # 两端对齐
    style.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    # 段前段后间距为0
    style.paragraph_format.space_before = Pt(0)
    style.paragraph_format.space_after = Pt(0)
    # 设置中文字体
    style.element.rPr.rFonts.set(qn('w:eastAsia'), '仿宋_GB2312')
    # 设置西文字体
    style.element.rPr.rFonts.set(qn('w:ascii'), '仿宋_GB2312')
    style.element.rPr.rFonts.set(qn('w:hAnsi'), '仿宋_GB2312')
    
    return doc


# ==================== 各类文书生成函数 ====================

def create_complaint(doc, content):
    """创建起诉状"""
    add_title(doc, content.get('title', '民事起诉状'))
    add_body_text(doc, f"原告：{content.get('plaintiff', '')}", first_indent=False)
    add_body_text(doc, f"被告：{content.get('defendant', '')}", first_indent=False)
    
    add_heading1(doc, "诉讼请求：")
    for i, request in enumerate(content.get('requests', []), 1):
        add_body_text(doc, f"{i}. {request}")
    
    add_heading1(doc, "事实与理由：")
    add_body_text(doc, content.get('facts_and_reasons', ''))
    
    add_heading1(doc, "证据和证据来源：")
    for i, evidence in enumerate(content.get('evidence', []), 1):
        add_body_text(doc, f"{i}. {evidence}")
    
    add_zhici(doc, content.get('court', '人民法院'))
    add_signature(doc, f"具状人：{content.get('signer', '')}", content.get('date', ''))


def create_defense(doc, content):
    """创建答辩状"""
    add_title(doc, content.get('title', '民事答辩状'))
    add_body_text(doc, f"答辩人：{content.get('respondent', '')}", first_indent=False)
    add_body_text(doc, f"被答辩人：{content.get('appellant', '')}", first_indent=False)
    
    add_heading1(doc, "一、答辩意见")
    add_body_text(doc, content.get('defense_opinion', ''))
    
    add_heading1(doc, "二、事实与理由")
    add_body_text(doc, content.get('facts_and_reasons', ''))
    
    if content.get('evidence'):
        add_heading1(doc, "三、证据")
        for i, evidence in enumerate(content.get('evidence', []), 1):
            add_body_text(doc, f"{i}. {evidence}")
    
    add_zhici(doc, content.get('court', '人民法院'))
    add_signature(doc, f"答辩人：{content.get('signer', '')}", content.get('date', ''))


def create_appeal(doc, content):
    """创建上诉状"""
    add_title(doc, content.get('title', '民事上诉状'))
    add_body_text(doc, f"上诉人：{content.get('appellant', '')}", first_indent=False)
    add_body_text(doc, f"被上诉人：{content.get('appellee', '')}", first_indent=False)
    add_body_text(doc, content.get('case_info', ''))
    
    add_heading1(doc, "上诉请求：")
    for i, request in enumerate(content.get('requests', []), 1):
        add_body_text(doc, f"{i}. {request}")
    
    add_heading1(doc, "上诉理由：")
    add_body_text(doc, content.get('reasons', ''))
    
    add_zhici(doc, content.get('court', '人民法院'))
    add_signature(doc, f"上诉人：{content.get('signer', '')}", content.get('date', ''))


def create_agency_statement(doc, content):
    """创建代理词"""
    add_title(doc, content.get('title', '代理词'))
    add_body_text(doc, "尊敬的审判长、审判员：", first_indent=False)
    add_body_text(doc, content.get('introduction', ''))
    
    add_heading1(doc, "一、案件事实")
    add_body_text(doc, content.get('facts', ''))
    
    add_heading1(doc, "二、法律分析")
    add_body_text(doc, content.get('legal_analysis', ''))
    
    add_heading1(doc, "三、代理意见")
    add_body_text(doc, content.get('conclusion', ''))
    
    add_zhici(doc, content.get('court', '人民法院'))
    add_signature(doc, content.get('law_firm', ''), '')
    add_signature(doc, f"代理人：{content.get('lawyer', '')}", content.get('date', ''))


def create_defense_statement(doc, content):
    """创建辩护词"""
    add_title(doc, "辩护词")
    add_body_text(doc, "尊敬的审判长、审判员：", first_indent=False)
    add_body_text(doc, content.get('introduction', ''))
    
    add_heading1(doc, "一、案件事实与证据分析")
    add_body_text(doc, content.get('facts_analysis', ''))
    
    add_heading1(doc, "二、法律适用分析")
    add_body_text(doc, content.get('legal_analysis', ''))
    
    add_heading1(doc, "三、辩护意见")
    add_body_text(doc, content.get('defense_opinion', ''))
    
    add_heading1(doc, "四、结论")
    add_body_text(doc, content.get('conclusion', ''))
    
    add_zhici(doc, content.get('court', '人民法院'))
    add_signature(doc, f"辩护人：{content.get('law_firm', '')}", '')
    add_signature(doc, content.get('lawyer', ''), content.get('date', ''))


def create_defense_opinion(doc, content):
    """创建辩护意见"""
    add_title(doc, content.get('title', '辩护意见'))
    add_body_text(doc, f"{content.get('authority', '')}：", first_indent=False)
    add_body_text(doc, content.get('introduction', ''))
    
    add_heading1(doc, "一、案件基本情况")
    add_body_text(doc, content.get('case_info', ''))
    
    add_heading1(doc, "二、辩护意见")
    add_body_text(doc, content.get('defense_points', ''))
    
    add_heading1(doc, "三、请求事项")
    add_body_text(doc, content.get('requests', ''))
    
    add_signature(doc, content.get('law_firm', ''), '')
    add_signature(doc, f"辩护人：{content.get('lawyer', '')}", content.get('date', ''))


def create_bail_application(doc, content):
    """创建取保候审申请书"""
    add_title(doc, "取保候审申请书")
    add_body_text(doc, f"申请人：{content.get('applicant', '')}", first_indent=False)
    add_body_text(doc, f"被申请人：{content.get('suspect', '')}", first_indent=False)
    
    add_heading1(doc, "申请事项：")
    add_body_text(doc, content.get('request', '申请对被申请人取保候审'))
    
    add_heading1(doc, "事实与理由：")
    add_body_text(doc, content.get('facts_and_reasons', ''))
    
    add_heading1(doc, "保证方式：")
    add_body_text(doc, content.get('guarantee_method', ''))
    
    add_zhici(doc, content.get('authority', ''))
    add_signature(doc, f"申请人：{content.get('signer', '')}", content.get('date', ''))


def create_custody_review_application(doc, content):
    """创建羁押必要性审查申请书"""
    add_title(doc, "羁押必要性审查申请书")
    add_body_text(doc, f"申请人：{content.get('applicant', '')}", first_indent=False)
    add_body_text(doc, f"被申请人：{content.get('suspect', '')}", first_indent=False)
    
    add_heading1(doc, "申请事项：")
    add_body_text(doc, content.get('request', '申请对被申请人进行羁押必要性审查'))
    
    add_heading1(doc, "事实与理由：")
    add_body_text(doc, content.get('facts_and_reasons', ''))
    
    add_zhici(doc, content.get('authority', ''))
    add_signature(doc, f"申请人：{content.get('signer', '')}", content.get('date', ''))


def create_no_arrest_application(doc, content):
    """创建不予逮捕申请书"""
    add_title(doc, "不予逮捕申请书")
    add_body_text(doc, f"申请人：{content.get('applicant', '')}", first_indent=False)
    add_body_text(doc, f"被申请人：{content.get('suspect', '')}", first_indent=False)
    
    add_heading1(doc, "申请事项：")
    add_body_text(doc, content.get('request', '申请对被申请人不予批准逮捕'))
    
    add_heading1(doc, "事实与理由：")
    add_body_text(doc, content.get('facts_and_reasons', ''))
    
    add_zhici(doc, content.get('authority', ''))
    add_signature(doc, f"申请人：{content.get('signer', '')}", content.get('date', ''))


def create_lawyer_letter(doc, content):
    """创建律师函"""
    add_title(doc, "律师函")
    add_body_text(doc, f"{content.get('recipient', '')}：", first_indent=False)
    add_body_text(doc, content.get('introduction', ''))
    
    add_heading1(doc, "一、事实陈述")
    add_body_text(doc, content.get('facts', ''))
    
    add_heading1(doc, "二、法律分析")
    add_body_text(doc, content.get('legal_analysis', ''))
    
    add_heading1(doc, "三、要求事项")
    for i, request in enumerate(content.get('requests', []), 1):
        add_body_text(doc, f"{i}. {request}")
    
    add_heading1(doc, "四、法律后果")
    add_body_text(doc, content.get('consequences', ''))
    add_body_text(doc, "特此函告。")
    
    add_signature(doc, content.get('law_firm', ''), '')
    add_signature(doc, f"律师：{content.get('lawyer', '')}", content.get('date', ''))


def create_legal_opinion(doc, content):
    """创建法律意见书"""
    add_title(doc, content.get('title', '法律意见书'))
    add_body_text(doc, f"{content.get('client', '')}：", first_indent=False)
    add_body_text(doc, content.get('introduction', ''))
    
    add_heading1(doc, "一、事实概述")
    add_body_text(doc, content.get('facts', ''))
    
    add_heading1(doc, "二、法律分析")
    add_body_text(doc, content.get('legal_analysis', ''))
    
    add_heading1(doc, "三、结论与建议")
    add_body_text(doc, content.get('conclusion', ''))
    add_body_text(doc, "本法律意见书仅供参考。")
    
    add_signature(doc, content.get('law_firm', ''), '')
    add_signature(doc, f"律师：{content.get('lawyer', '')}", content.get('date', ''))


def create_contract_review(doc, content):
    """创建合同审查意见"""
    add_title(doc, content.get('title', '合同审查意见'))
    add_body_text(doc, f"{content.get('client', '')}：", first_indent=False)
    
    # 合同基本信息
    add_heading1(doc, "一、合同基本信息")
    contract_info = content.get('contract_info', {})
    add_body_text(doc, f"合同名称：{contract_info.get('name', '')}")
    add_body_text(doc, f"合同当事人：{contract_info.get('parties', '')}")
    add_body_text(doc, f"签订日期：{contract_info.get('date', '')}")
    add_body_text(doc, f"合同标的：{contract_info.get('subject', '')}")
    
    # 审查要点
    add_heading1(doc, "二、审查要点及风险提示")
    review_points = content.get('review_points', [])
    for i, point in enumerate(review_points, 1):
        add_heading2(doc, f"（{['一','二','三','四','五','六','七','八','九','十'][i-1]}）{point.get('clause', '')}")
        add_body_text(doc, f"问题：{point.get('issue', '')}")
        add_body_text(doc, f"风险等级：{point.get('risk', '')}")
        add_body_text(doc, f"修改建议：{point.get('suggestion', '')}")
    
    # 结论
    add_heading1(doc, "三、结论")
    add_body_text(doc, content.get('conclusion', ''))
    
    add_signature(doc, f"审查人：{content.get('lawyer', '')}", content.get('date', ''))


def create_evidence_list(doc, content):
    """创建证据目录"""
    add_title(doc, "证据目录")
    add_body_text(doc, f"案件名称：{content.get('case_name', '')}", first_indent=False)
    add_body_text(doc, f"案号：{content.get('case_number', '')}", first_indent=False)
    add_body_text(doc, f"提交人：{content.get('submitter', '')}", first_indent=False)
    
    # 添加空行
    doc.add_paragraph()
    
    # 创建表格
    evidence_list = content.get('evidence', [])
    if evidence_list:
        table = doc.add_table(rows=len(evidence_list) + 1, cols=5)
        table.style = 'Table Grid'
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        
        # 设置表格宽度
        for row in table.rows:
            for cell in row.cells:
                cell.width = Cm(3)
        
        # 表头（黑体，三号，居中）
        headers = ['编号', '证据名称', '证据来源', '证明对象', '页码']
        for i, header in enumerate(headers):
            cell = table.rows[0].cells[i]
            cell.text = header
            for paragraph in cell.paragraphs:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                paragraph.paragraph_format.first_line_indent = Pt(0)
                paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                paragraph.paragraph_format.line_spacing = Pt(28)
                for run in paragraph.runs:
                    set_chinese_font(run, '黑体', 16)
        
        # 数据行（仿宋_GB2312，三号，居中）
        for row_idx, evidence in enumerate(evidence_list, 1):
            for col_idx, key in enumerate(['number', 'name', 'source', 'purpose', 'page']):
                cell = table.rows[row_idx].cells[col_idx]
                cell.text = str(evidence.get(key, ''))
                for paragraph in cell.paragraphs:
                    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    paragraph.paragraph_format.first_line_indent = Pt(0)
                    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
                    paragraph.paragraph_format.line_spacing = Pt(28)
                    for run in paragraph.runs:
                        set_chinese_font(run, '仿宋_GB2312', 16)
    
    # 添加空行
    doc.add_paragraph()
    add_signature(doc, f"提交人：{content.get('submitter', '')}", content.get('date', ''))


def create_case_review_notes(doc, content):
    """创建阅卷笔录"""
    add_title(doc, "阅卷笔录")
    
    # 案件基本信息
    add_heading1(doc, "一、案件基本信息")
    case_info = content.get('case_info', {})
    add_body_text(doc, f"案件名称：{case_info.get('case_name', '')}")
    add_body_text(doc, f"案号：{case_info.get('case_number', '')}")
    add_body_text(doc, f"犯罪嫌疑人/被告人：{case_info.get('suspect', '')}")
    add_body_text(doc, f"涉嫌罪名：{case_info.get('crime', '')}")
    
    # 卷宗目录
    add_heading1(doc, "二、卷宗目录")
    materials = content.get('materials', [])
    for material in materials:
        add_body_text(doc, f"【{material.get('volume', '')}】{material.get('content', '')}（第{material.get('pages', '')}页）")
    
    # 重点内容摘录
    add_heading1(doc, "三、重点内容摘录")
    key_points = content.get('key_points', [])
    for i, point in enumerate(key_points, 1):
        add_heading2(doc, f"（{['一','二','三','四','五','六','七','八','九','十'][i-1]}）{point.get('item', '')}")
        add_body_text(doc, point.get('content', ''))
    
    # 分析意见
    add_heading1(doc, "四、分析意见")
    add_body_text(doc, content.get('analysis', ''))
    
    add_signature(doc, f"阅卷人：{content.get('lawyer', '')}", content.get('date', ''))


def create_generic_document(doc, content):
    """创建通用文书"""
    if 'title' in content:
        add_title(doc, content['title'])
    
    for section in content.get('sections', []):
        section_type = section.get('type', 'body')
        if section_type == 'heading1':
            add_heading1(doc, section['text'])
        elif section_type == 'heading2':
            add_heading2(doc, section['text'])
        else:
            add_body_text(doc, section['text'])
    
    if 'signer' in content:
        add_signature(doc, content['signer'], content.get('date', ''))


def create_legal_document(doc_type, content, output_file):
    """
    创建法律文书
    
    参数:
        doc_type: 文书类型
        content: 文书内容（字典格式）
        output_file: 输出文件路径
    """
    doc = init_document()
    
    # 根据文书类型生成内容
    type_handlers = {
        "起诉状": create_complaint,
        "答辩状": create_defense,
        "上诉状": create_appeal,
        "代理词": create_agency_statement,
        "辩护词": create_defense_statement,
        "辩护意见": create_defense_opinion,
        "取保候审申请书": create_bail_application,
        "羁押必要性审查申请书": create_custody_review_application,
        "不予逮捕申请书": create_no_arrest_application,
        "律师函": create_lawyer_letter,
        "法律意见书": create_legal_opinion,
        "合同审查意见": create_contract_review,
        "证据目录": create_evidence_list,
        "阅卷笔录": create_case_review_notes,
    }
    
    handler = type_handlers.get(doc_type, create_generic_document)
    handler(doc, content)
    
    # 添加脚注（如果有）
    if content.get('footnotes'):
        add_footnotes_section(doc, content['footnotes'])
    
    # 添加页码
    try:
        add_page_number(doc)
    except:
        pass
    
    # 保存文档
    doc.save(output_file)
    print(f"文书已生成: {output_file}")


def show_template(doc_type):
    """显示指定文书类型的JSON模板"""
    if doc_type not in TEMPLATES:
        print(f"错误: 不支持的文书类型 '{doc_type}'")
        print(f"支持的文书类型: {', '.join(TEMPLATES.keys())}")
        return
    
    template = TEMPLATES[doc_type]
    print(f"\n{doc_type} JSON模板：")
    print("-" * 50)
    print(json.dumps(template, ensure_ascii=False, indent=2))
    print("-" * 50)


def list_document_types():
    """列出所有支持的文书类型"""
    print("\n支持的法律文书类型：")
    print("-" * 50)
    
    print("\n【民事诉讼类】")
    for t in ['起诉状', '答辩状', '上诉状', '代理词']:
        print(f"  - {t}")
    
    print("\n【刑事诉讼类】")
    for t in ['辩护词', '辩护意见', '取保候审申请书', '羁押必要性审查申请书', '不予逮捕申请书']:
        print(f"  - {t}")
    
    print("\n【其他文书】")
    for t in ['律师函', '法律意见书', '合同审查意见', '证据目录', '阅卷笔录']:
        print(f"  - {t}")
    
    print("\n" + "-" * 50)
    print("使用 --template <文书类型> 查看JSON模板")


def main():
    parser = argparse.ArgumentParser(
        description='生成符合公文格式的法律文书',
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog='''
示例:
    python create_legal_document.py 起诉状 complaint.json output.docx
    python create_legal_document.py --list
    python create_legal_document.py --template 起诉状
        '''
    )
    parser.add_argument('doc_type', nargs='?', help='文书类型')
    parser.add_argument('content_file', nargs='?', help='内容JSON文件路径')
    parser.add_argument('output_file', nargs='?', help='输出Word文件路径')
    parser.add_argument('--list', action='store_true', help='列出所有支持的文书类型')
    parser.add_argument('--template', metavar='TYPE', help='显示指定文书类型的JSON模板')
    
    args = parser.parse_args()
    
    if args.list:
        list_document_types()
        return
    
    if args.template:
        show_template(args.template)
        return
    
    if not all([args.doc_type, args.content_file, args.output_file]):
        parser.print_help()
        print("\n错误: 需要提供文书类型、内容JSON文件和输出文件路径")
        sys.exit(1)
    
    # 检查文书类型
    if args.doc_type not in DOCUMENT_TYPES:
        print(f"错误: 不支持的文书类型 '{args.doc_type}'")
        print(f"使用 --list 查看支持的文书类型")
        sys.exit(1)
    
    # 检查内容文件
    if not Path(args.content_file).exists():
        print(f"错误: 内容文件不存在 - {args.content_file}")
        sys.exit(1)
    
    try:
        with open(args.content_file, 'r', encoding='utf-8') as f:
            content = json.load(f)
        create_legal_document(args.doc_type, content, args.output_file)
    except json.JSONDecodeError as e:
        print(f"错误: JSON文件格式错误 - {e}")
        sys.exit(1)
    except Exception as e:
        print(f"错误: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
