"""执行材料交付前自检。

用法：python check_outputs.py <案件文件夹> [要排查的旧案关键词 ...]

逐份检查：
1. 字体字号：每个非空 run 是否都有显式的 rFonts 与 sz（并与模板对照，区分“我改坏的”和“模板本来如此”）；
2. 编号重复：段落带自动编号（numId≠0）时，文字里又手写序号；
3. 颜色/高亮：非黑色字体、文字高亮；
4. 串案：出现多个案号，或命中了传入的旧案关键词；
5. 落款：“暂合计”与“此致”之间有多余空段落；
6. 专项版式：02 委托事项下划线、05 户名横线边界、11 电子送达号码及下划线。
"""

import re
import sys
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn

try:  # 避免 PowerShell 控制台按 GBK 输出导致中文乱码
    sys.stdout.reconfigure(encoding="utf-8")
except Exception:
    pass

TEMPLATES = Path(__file__).resolve().parents[1] / "assets" / "templates" / "执行申请"
ELEMENT_TPL = TEMPLATES / "强制执行申请书（要素式）.docx"
# 法院制式表格自带的中性色（231F20，肉眼等同黑字）不算“非黑字”
OK_COLORS = (None, "000000", "auto", "231F20", "231f20")
# 半角括号也要认：模板样本里常见 "(2025) 粤 0605 民初 45647 号" 这种写法
CASE_NO = re.compile(r"[（(]20\d\d[)）][^号]{0,24}号")


def is_szzy_clue(path):
    return path.name.startswith("10_") and "原告（申请人）提供第三人送达地址线索书" in path.name


def is_szzy_service(path):
    return (
        path.name.startswith("11_")
        and "诉讼文书（电子）送达地址确认书" in path.name
        and any(x in path.name for x in ("法人版", "法人、其他组织版", "自然人版"))
    )


def runs_of(doc):
    for p in doc.paragraphs:
        for r in p.runs:
            yield p, r
    for t in doc.tables:
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    for r in p.runs:
                        yield p, r


def row_cells(row):
    seen, out = [], []
    for c in row.cells:
        if id(c._tc) in [id(x._tc) for x in seen]:
            continue
        seen.append(c)
        out.append(c)
    return out


def underlined_groups(cell):
    groups = []
    for p in cell.paragraphs:
        current = []
        for r in p.runs:
            if r.underline:
                current.append(r.text)
            elif current:
                groups.append("".join(current))
                current = []
        if current:
            groups.append("".join(current))
    return groups


def font_ok(run):
    rPr = run._element.rPr
    if rPr is None:
        return False
    sz = rPr.find(qn("w:sz"))
    if rPr.find(qn("w:rFonts")) is None or sz is None:
        return False
    try:
        return int(sz.get(qn("w:val"), "0")) > 0
    except ValueError:
        return False


def count_missing_fonts(path):
    d = Document(path)
    n = 0
    for _, r in runs_of(d):
        if r.text.strip() and not font_ok(r):
            n += 1
    return n


def missing_font_texts(path):
    """返回缺字体字号的 run 文本集合（按文本比对，避免合并单元格重复计数造成的误报）。"""
    d = Document(path)
    out = set()
    for _, r in runs_of(d):
        if r.text.strip() and not font_ok(r):
            out.add(r.text.strip())
    return out


def unique_row_cells(row):
    seen, out = [], []
    for c in row.cells:
        if any(c._tc is x._tc for x in seen):
            continue
        seen.append(c)
        out.append(c)
    return out


def check_szzy_clue(d, msgs):
    if not d.tables:
        msgs.append("深圳中院10表缺少表格")
        return
    rc = [unique_row_cells(row) for row in d.tables[0].rows]
    if len(rc) < 12:
        msgs.append("深圳中院10表结构不完整")
        return
    if "原告（申请人）提供第三人送达地址线索书" not in "\n".join(p.text for p in d.paragraphs):
        msgs.append("深圳中院10表标题不正确")
    if not rc[0][1].text.strip():
        msgs.append("深圳中院10表案号为空")
    if not rc[0][3].text.strip():
        msgs.append("深圳中院10表案由为空")
    if not rc[1][1].text.strip():
        msgs.append("深圳中院10表申请人为空")
    company_fields = (
        ("名称", rc[6][3]),
        ("统一社会信用代码", rc[6][5]),
        ("法定代表人", rc[7][3]),
        ("住所地", rc[8][3]),
    )
    natural_fields = (
        ("姓名", rc[2][3]),
        ("身份证号码", rc[2][5]),
        ("户籍所在地", rc[3][3]),
    )
    natural_filled = all(cell.text.strip() for _, cell in natural_fields)
    company_filled = all(cell.text.strip() for _, cell in company_fields)
    if not natural_filled and not company_filled:
        natural_any = any(cell.text.strip() for _, cell in natural_fields)
        company_any = any(cell.text.strip() for _, cell in company_fields)
        if natural_any and not natural_filled:
            msgs.append("深圳中院10表自然人第三人字段不完整")
        elif company_any and not company_filled:
            msgs.append("深圳中院10表法人或其他组织第三人字段不完整")
        else:
            msgs.append("深圳中院10表未填写第三人信息")
    if company_filled and re.search(r"[0-9A-Z]{18}[。；;]$", rc[6][5].text.strip()):
        msgs.append("深圳中院10表统一社会信用代码后残留标点")


def check_szzy_service(d, msgs):
    chunks = [p.text for p in d.paragraphs]
    for table in d.tables:
        for row in table.rows:
            chunks.extend(c.text for c in unique_row_cells(row))
    all_text = "\n".join(chunks)
    if "广东省深圳市中级人民法院" not in all_text:
        msgs.append("深圳中院11表抬头法院不正确")
    if "适用于深圳市两级法院" not in all_text:
        msgs.append("深圳中院11表缺少深圳市两级法院适用范围")
    if all_text.count("☑短信送达") < 2:
        msgs.append("深圳中院11表当事人或诉讼文书代收人未勾选短信送达")
    if "☑执行" not in all_text:
        msgs.append("深圳中院11表未勾选执行阶段授权")
    if len(d.tables) < 2:
        msgs.append("深圳中院11表缺少告知事项页")
        return
    rc = [unique_row_cells(row) for row in d.tables[0].rows]
    if len(rc) < 12:
        msgs.append("深圳中院11表结构不完整")
        return
    if not rc[0][1].text.strip():
        msgs.append("深圳中院11表案由为空")
    if not rc[0][3].text.strip():
        msgs.append("深圳中院11表案号为空")
    if not rc[1][2].text.strip():
        msgs.append("深圳中院11表当事人名称为空")
    if not rc[1][4].text.strip():
        msgs.append("深圳中院11表当事人证件号码或统一社会信用代码为空")
    if not rc[3][2].text.strip().startswith("□微法院") or "☑短信送达" not in rc[3][2].text:
        msgs.append("深圳中院11表当事人电子送达方式缺失")
    if not rc[3][4].text.strip():
        msgs.append("深圳中院11表当事人电子送达地址为空")
    if not rc[5][2].text.strip():
        msgs.append("深圳中院11表当事人邮寄送达地址为空")
    if not rc[6][2].text.strip():
        msgs.append("深圳中院11表诉讼文书代收人姓名为空")
    if not rc[7][2].text.strip() or not rc[7][4].text.strip():
        msgs.append("深圳中院11表诉讼文书代收人证件信息不完整")
    if "☑短信送达" not in rc[8][2].text:
        msgs.append("深圳中院11表诉讼文书代收人未勾选短信送达")


def check(path, avoid):
    d = Document(path)
    msgs = []
    notes = []
    missing = count_missing_fonts(path)
    if missing:
        prefix = path.name[:2]
        # 要素式申请书对阵要素式模板；其余按文件名前缀找同名模板
        tpl = [ELEMENT_TPL] if "要素式" in path.name else sorted(TEMPLATES.glob(prefix + "*.docx"))
        if is_szzy_clue(path) or is_szzy_service(path):
            notes.append(f"提示：缺字体字号 {missing} 处，均为深圳中院专版表格原有")
        elif not tpl:
            msgs.append(f"缺字体字号 {missing} 处（未找到对应模板，无法比对）")
        else:
            mine = missing_font_texts(path)
            theirs = missing_font_texts(tpl[0])
            added = mine - theirs
            if not added:
                notes.append(f"提示：缺字体字号 {missing} 处，均为模板原有，属原样")
            else:
                msgs.append(
                    f"缺字体字号 {missing} 处，其中 {len(added)} 条为新增"
                    "（疑似改动丢失，需修）：" + "；".join(sorted(added)[:5])
                )

    dup = 0
    for p in d.paragraphs:
        if not re.match(r"^[1-9][.、]", p.text.strip()):
            continue
        pPr = p._p.find(qn("w:pPr"))
        if pPr is None:
            continue
        npr = pPr.find(qn("w:numPr"))
        if npr is None:
            continue
        nid = npr.find(qn("w:numId"))
        if nid is not None and nid.get(qn("w:val")) not in (None, "0"):
            dup += 1
    if dup:
        msgs.append(f"编号重复 {dup} 处（自动编号 + 手写序号）")

    colored = 0
    for _, r in runs_of(d):
        rPr = r._element.rPr
        if rPr is None:
            continue
        if rPr.find(qn("w:highlight")) is not None:
            colored += 1
        c = rPr.find(qn("w:color"))
        if c is not None and c.get(qn("w:val")) not in OK_COLORS:
            colored += 1
    if colored:
        msgs.append(f"非黑字/高亮 {colored} 处")

    if path.name.startswith("02_"):
        p = next((q for q in d.paragraphs if q.text.startswith("现委托以上受委托人在我方与")), None)
        if p is None:
            msgs.append("未找到授权委托书“委托事项”正文")
        else:
            prefix = "现委托以上受委托人在我方与"
            suffix = "申请强制执行一案中"
            between = "之间"
            text = p.text
            if prefix in text and between in text and suffix in text:
                party_start = text.index(prefix) + len(prefix)
                party_end = text.index(between, party_start)
                cause_end = text.index(suffix, party_end + len(between))
                expected = [
                    text[party_start:party_end],
                    text[party_end + len(between):cause_end],
                ]
                groups, current = [], []
                for r in p.runs:
                    if r.underline:
                        current.append(r.text)
                    elif current:
                        groups.append("".join(current))
                        current = []
                if current:
                    groups.append("".join(current))
                missing_underlines = [s for s in expected if s and s not in groups]
                if missing_underlines:
                    msgs.append("02委托事项下划线缺失：" + "；".join(missing_underlines))
            else:
                msgs.append("02委托事项正文结构不完整，无法核对下划线")

    if path.name.startswith("05_收款帐户确认书_"):
        p = next((q for q in d.paragraphs if q.text.startswith("户           名：")), None)
        if p is None:
            msgs.append("未找到05账户确认书“户名”行")
        else:
            tail = p.text.split("：", 1)[1] if "：" in p.text else ""
            lead = len(tail) - len(tail.lstrip(" "))
            name = tail.strip()
            trail = len(tail) - len(tail.rstrip(" "))
            expected = max(1, 17 - len(name))
            if lead != expected or trail != expected:
                msgs.append(
                    f"05户名两侧空格应为{expected}个，当前为{lead}/{trail}个"
                )

    if is_szzy_service(path):
        check_szzy_service(d, msgs)

    if path.name.startswith("11_") and not is_szzy_service(path):
        t = d.tables[0]
        rc = [row_cells(row) for row in t.rows]
        if not rc[0][1].text.strip():
            msgs.append("11表首行案号为空")

        def check_econtact(row_i, label, require_identity=False, require_sms=False, require_online=False):
            cell = rc[row_i][2]
            text = cell.text.replace("\n", "")
            groups = underlined_groups(cell)
            if require_sms and "☑同意手机短信送达" not in text:
                msgs.append(f"11表{label}短信送达未勾选")
            if require_online and "☑同意采用人民法院在线服务网" not in text:
                msgs.append(f"11表{label}在线服务送达未勾选")
            if "手机号码：" not in text:
                msgs.append(f"11表{label}缺少手机号码栏")
                return
            phone = text.split("手机号码：", 1)[1].split("公民身份号码：", 1)[0]
            phone = phone.split("□同意微信送达", 1)[0].strip()
            if not phone:
                msgs.append(f"11表{label}电子送达手机号为空")
            elif not any(phone in g for g in groups):
                msgs.append(f"11表{label}电子送达手机号缺少下划线")
            if require_identity:
                if "公民身份号码：" not in text:
                    msgs.append(f"11表{label}缺少身份号码栏")
                    return
                identity = text.split("公民身份号码：", 1)[1].strip()
                if not identity:
                    msgs.append(f"11表{label}身份号码/统一社会信用代码为空")
                elif not any(identity in g for g in groups):
                    msgs.append(f"11表{label}身份号码/统一社会信用代码缺少下划线")

        if "☑同意手机短信送达" not in rc[3][2].text:
            msgs.append("11表当事人短信送达未勾选")
        if "□同意微信送达" not in rc[3][2].text:
            msgs.append("11表当事人微信送达应保持未勾选")
        check_econtact(4, "当事人", require_identity=True, require_online=True)
        check_econtact(8, "诉讼代理人", require_sms=True)
        if "□同意微信送达" not in rc[8][2].text:
            msgs.append("11表诉讼代理人微信送达应保持未勾选")
        check_econtact(9, "诉讼代理人", require_identity=True, require_online=True)

    if is_szzy_clue(path):
        check_szzy_clue(d, msgs)

    if path.name.startswith("10_") and not is_szzy_clue(path):
        for table in d.tables:
            for row in table.rows:
                for cell in row.cells:
                    for value in cell.text.splitlines():
                        if re.search(r"[0-9A-Z]{18}[。；;]\s*$", value.strip()):
                            msgs.append("10表统一社会信用代码后残留标点：" + value.strip())
                            break
        id_styles = set()
        for _, run in runs_of(d):
            text = run.text.strip()
            if re.fullmatch(r"\d{17}[\dXx]", text) and run.font.size is not None:
                id_styles.add((round(run.font.size.pt, 1), bool(run.font.bold)))
        if id_styles and (len(id_styles) > 1 or any(is_bold for _, is_bold in id_styles)):
            detail = "、".join(f"{size:g}磅{'加粗' if bold else '常规'}" for size, bold in sorted(id_styles))
            msgs.append(f"10表各被执行人证件号码字号/字重不一致：{detail}")

    if path.name.startswith("03") and "撤销" in path.name and "授权" in path.name:
        ps = d.paragraphs
        for heading in ("变更后的受委托人一", "变更后的受委托人二"):
            hi = next((i for i, p in enumerate(ps) if p.text.startswith(heading)), None)
            if hi is None:
                msgs.append("03" + heading + "结构不完整")
                continue
            wu = next((p for p in ps[hi + 1:] if p.text.startswith("工作单位：")), None)
            phone = next((p for p in ps[hi + 1:] if p.text.startswith("联系电话：")), None)
            if wu is None or phone is None:
                msgs.append("03" + heading + "缺少工作单位或联系电话栏")
                continue
            unit_gap = wu.text.split("工作单位：广东", 1)[1].split("律师事务所", 1)[0].strip(" \u3000")
            title_gap = wu.text.split("职务：", 1)[1].strip(" \u3000")
            phone_gap = phone.text.split("联系电话：", 1)[1].strip(" \u3000")
            if unit_gap or title_gap or phone_gap:
                msgs.append("03" + heading + "的单位、职务或联系电话未留空")
            for p in (wu, phone):
                if not any(r.underline and not r.text.strip(" \u3000") for r in p.runs):
                    msgs.append("03" + heading + "空白下划线缺失")
                    break

    with zipfile.ZipFile(path) as z:
        xml = z.read("word/document.xml").decode("utf-8", "ignore")
    text = re.sub(r"<[^>]+>", "", xml)
    nos = sorted(set(CASE_NO.findall(text)))
    # 要素式申请会同时填写执行依据案号与保全案号（如“执保”“财保”），
    # 只要存在唯一的主案号，就不属于串案。
    main_nos = [n for n in nos if "执保" not in n and "财保" not in n]
    if len(nos) > 1 and len(main_nos) != 1:
        msgs.append("出现多个案号：" + "，".join(nos))
    hits = [a for a in avoid if a and a in text]
    if hits:
        msgs.append("疑似旧案残留：" + "，".join(hits))

    ps = d.paragraphs
    i_sum = next((i for i, q in enumerate(ps) if q.text.startswith("（以上各项暂合计")), None)
    i_zhi = next((i for i, q in enumerate(ps) if q.text.startswith("此致")), None)
    if i_sum is not None and i_zhi is not None:
        empty = sum(
            1 for q in ps[i_sum + 1 : i_zhi]
            if not q.text.strip() and not q._p.xpath('.//w:br[@w:type="page"]')
        )
        if empty:
            msgs.append(f"落款前多余空段 {empty} 个")

    return msgs, notes


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        raise SystemExit(1)
    folder = Path(sys.argv[1])
    avoid = sys.argv[2:]
    files = sorted(
        f for f in folder.glob("*.docx") if not f.name.startswith("~$")
    )
    print(f"检查目录：{folder}")
    bad = 0
    if not any(f.name.startswith("03") and "撤销" in f.name and "授权" in f.name for f in files):
        print("  缺少    03_撤销暨变更授权委托书_申请人.docx（所有法院均须提交）")
        bad += 1
    for f in files:
        try:
            msgs, notes = check(f, avoid)
        except Exception as exc:  # 打不开的（锁文件、加密、损坏）单列，不中断整批
            bad += 1
            print(f"  打不开  {f.name}  -> {type(exc).__name__}: {exc}")
            continue
        if msgs:
            bad += 1
            print("  需处理  " + f.name + "  ->  " + "；".join(msgs))
        else:
            print("  通过    " + f.name + (("  " + "；".join(notes)) if notes else ""))
    print(f"共 {len(files)} 份，需处理 {bad} 份")
