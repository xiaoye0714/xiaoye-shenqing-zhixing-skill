# 小野的申请执行skill

**当前版本：v2026.12.24.4**

给 **Codex / ChatGPT Work** 用的 Agent Skill：读一份民事判决书，一次生成整套**申请强制执行材料**（Word）。

> GitHub 仓库名不支持中文，仓库地址用拼音 `xiaoye-shenqing-zhixing-skill`；技能中文名即「小野的申请执行skill」。

[模板索引](references/模板索引.md) · 公开版使用脱敏模板，生成后请逐项核对空白栏和占位符。

## 能做什么

- 从判决书提取法院、案号、案由、当事人、判项、诉讼费/保全费、生效日
- 计算一般债务利息与迟延履行加倍利息，并直接写入执行申请书请求项
- 广州市、深圳市法院案件默认同时生成普通执行申请书和要素式《强制执行申请书》
- 要素式申请书按用户手填样张使用“选中项☑、未选项□”的勾选方式
- 按地区生成账户材料（普通 / 广州越秀 / 广州海珠）
- 深圳中院案件自动改用该院专版账户书、第三人送达地址线索书、诉讼文书（电子）送达地址确认书和诚信诉讼承诺书
- 支持公司、个体工商户与自然人的差异化主体材料
- 撤销暨变更授权委托书默认随所有执行案件输出，未确认的受托人资料留空
- 自动核验电子送达号码、身份号码／统一社会信用代码及下划线
- 自动排版：01 正文页铺满、落款独立成页、字体字号、黑色无高亮
- 交付前一键复核：页数、落款分页、裁行、串案、字体、颜色、编号

## 默认产出

01 执行申请书、02 执行授权委托书、03 撤销暨变更授权委托书、04 法定代表人／负责人身份证明书、05 账户书、07 法院提交材料清单、08 立案审批表、09 律师事务所所函、10 被告（第三人）信息表、11 诉讼文书送达地址确认书、12 执行风险提示（仅南海法院）。

广州市、深圳市法院案件另出要素式《强制执行申请书》；其他地区需要时把脚本里的 `WITH_ELEMENT` 设为 `True`。申请执行材料不另附利息计算表。

## 依赖

1. **Codex**（或支持 Agent Skills 的客户端）
2. **Python 3.10+**：`python-docx`、`pdfplumber`、`pywin32`（Windows，调 WPS 导 PDF 复核）、`Pillow`
3. **WPS Office**（Windows）：编辑 Word、导出 PDF；接入 **wps-office MCP** 可让 AI 直接读写导出（不接也能用脚本生成）
4. **一套 .docx 模板**（已随技能提供）
5. 可选配套 skills：`case-filing-documents`（立案材料）、`resumption-of-execution`（恢复执行材料）

## 安装

```bash
git clone https://github.com/xiaoye0714/xiaoye-shenqing-zhixing-skill.git
```

把内容复制到 skills 目录：

- Windows：`%USERPROFILE%\.codex\skills\execution-application-documents\`
- macOS / Linux：`~/.codex/skills/execution-application-documents/`

重启 Codex 即可。

## 内置模板

默认从 `assets/templates/执行申请` 读取，主要文件如下。

```
01执行申请书 .docx
02执行授权委托书.docx
04法定代表人身份证明书(公司用这个).docx
05负责人身份证明书(个体户用这个）.docx
06收款帐户确认书（最好加上银行卡复印件）.docx
07法院提交材料清单.docx
08立案审批表.docx
09律师事务所所函.docx
10被告（第三人）信息表.docx
11诉讼文书送达地址确认书.docx
12执行风险提示（南海才需要）.docx
强制执行申请书（要素式）.docx
广州法院材料材料/越秀区退费表.docx
```

海珠区专用承诺书已随 `assets/海珠区/` 附带空白官式文件；撤销暨变更授权委托书已随 `assets/templates/` 附带空白模板。
深圳中院专版空白表已随 `assets/templates/执行申请/深圳中院/` 附带：05《收取执行案款账户确认书》、10《原告（申请人）提供第三人送达地址线索书》、11 法人及其他组织版／自然人版《诉讼文书（电子）送达地址确认书》、12《诚信诉讼承诺书（诉讼代理人版）》。

## 用法

把判决书 PDF 交给 Codex，并告诉它生效日期，说“按申请执行 skill 写一套执行材料”。

```bash
python scripts/build_exec_scaffold.py
python scripts/fit_application_layout.py "<01执行申请书.docx>"
python scripts/review_case.py "<案件文件夹>" 旧案关键词...
```

## 地区规则

- **南海法院**：额外输出 12 执行风险提示
- **广州法院**：账户书用越秀格式《诉讼费退费账户确认书》
- **海珠法院**：专用《退费申请及收款账户承诺书》；企业信用报告须在申请日前 7 个自然日内；全部文件日期统一为实际网上申请日
- **深圳中院**：05、10、11、12 使用深圳中院专版；10 不再使用通用《被告（第三人）信息表》，11 不再使用南海版
- **其他法院**：默认收取执行款银行账户确认书

## 自定义

- 律所/律师信息：`scripts/build_exec_scaffold.py` 顶部 `FIRM`、`LAWYER`、`ASSIST`、`FIRM_ADDR`、`FIRM_TEL`、`MOBILE`、`LAWYER_ID`
- 主体类型：公司填写 `APPLICANT_CODE`；个体工商户启用 `APPLICANT_IS_INDIVIDUAL_BUSINESS = True`；自然人填写 `APPLICANT_ID` 与 `APPLICANT_MOBILE`
- 每案只改顶部「案件数据」块：申请人/被执行人整段、`REASON1`、`FINDINGS`、`ITEMS`、`TOTAL`、地区开关

## 版本与历史

- v2026.12.24.4：新增深圳中院专版 05／10／11／12 模板，生成器自动识别深圳市中级人民法院，自检脚本同步校验专版字段
- [v2026.11.11.2](https://github.com/xiaoye0714/xiaoye-shenqing-zhixing-skill/releases/tag/v2026.11.11.2)：佛山市禅城区人民法院纳入要素式强制执行申请书默认输出地区；完善保全项☑和保全案号填写；合法“民初＋执保”双案号不再误报串案
- [v2026.11.11.1](https://github.com/xiaoye0714/xiaoye-shenqing-zhixing-skill/releases/tag/v2026.11.11.1)：修复执行请求项多于模板行数时覆盖暂合计的问题；支持沿用非标准 `03` 文件名并通过自检；清理授权委托书第二位受托人的残留电话
- [v2026.11.09.3](https://github.com/xiaoye0714/xiaoye-shenqing-zhixing-skill/releases/tag/v2026.11.09.3)：深圳案件默认输出要素式强制执行申请书；要素式勾选统一为“选中项☑、未选项□”；申请执行材料取消利息计算表；纠正 GitHub 同步仓库
- [v1.0.3](https://github.com/xiaoye0714/xiaoye-shenqing-zhixing-skill/releases/tag/v1.0.3)：03 改为所有法院固定输出，新增 01 正文铺满与独立落款页自动排版，补充 10／11 表专项校验
- [v1.0.1](https://github.com/xiaoye0714/xiaoye-shenqing-zhixing-skill/releases/tag/v1.0.1)：新增撤销暨变更授权委托书、个体工商户材料、送达确认书专项校验与单位被执行人地址修正
- [v1.0.0](https://github.com/xiaoye0714/xiaoye-shenqing-zhixing-skill/releases/tag/v1.0.0)：首个公开版

## 隐私与免责

本仓库为**脱敏公开版**，不含客户信息、真实案号或律所个人资料；使用前请核对模板及占位符。生成的文书仅供办案参考，格式以受案法院最新规定为准，不构成法律意见。
