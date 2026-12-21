"""把审阅者填写的底稿生成三级清单、Word 意见表及原稿批注。"""
import argparse
import hashlib
import json
import re
from collections import Counter
from datetime import date
from pathlib import Path
from shutil import copyfileobj
from tempfile import TemporaryDirectory
from zipfile import BadZipFile

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from lxml.etree import XMLSyntaxError
from native_comments import annotate, extract
from replies import list_comments, reply

LEVELS = ("本科", "研究生", "基础版")
ALIASES = {"基础修改版": "基础版"}
DIMS = ("选题依据与价值", "核心问题与边界", "文献综述与评述", "概念与论证思路",
        "方法与材料", "提纲与问题对应", "法源与文献时效", "预期贡献与工作量",
        "研究条件与合规", "进度与预案")
FRAME_STEPS = ("发现问题", "分析问题", "解决问题")
GRADES = ("必须修改", "建议修改", "通过")
PREFIX = dict(zip(GRADES, ("必须改", "建议改", "保留")))
PENDING = "待补材料"
OPINIONS = ("同意开题", "修改后同意开题", "重新开题", "暂缓判断")
CONFIRM = "审阅人确认或调整意见　___________________________________"
PLAN, ORIGINAL, THREADS = "审查底稿.json", "原文定位.json", "原批注.json"
TABLE, LIST, COPY = "开题审查意见表.docx", "三级问题清单.md", "开题报告_审阅批注.docx"


def digest(path):
    if not path:
        return ""
    if path.suffix.lower() != ".docx":
        raise ValueError("--docx 仅接受普通 .docx 原稿")
    return hashlib.sha256(path.read_bytes()).hexdigest()


def fresh(folder, filenames):
    folder.mkdir(parents=True, exist_ok=True)
    for name in filenames:
        if (folder / name).exists():
            raise FileExistsError(f"{folder / name} 已存在，请使用新目录")


def save_json(path, obj):
    with path.open("x", encoding="utf-8") as f:
        json.dump(obj, f, ensure_ascii=False, indent=2)


def level_name(data):
    if data["档次"] == "基础版":
        return data.get("培养层次", "本科")
    return data["档次"]


def prepare(args):
    files = [PLAN] + ([ORIGINAL, THREADS] if args.docx else [])
    fresh(args.work, files)
    level = ALIASES.get(args.level, args.level)
    degree = getattr(args, "degree", None)
    check(not degree or level == "基础版" or level == degree, "学段与审查档次冲突")
    data = {
        "档次": level, "校验值": digest(args.docx), "题目": "", "专业": "未提供",
        "姓名": "", "学号": "", "日期": date.today().isoformat(), "审查范围": "",
        "校规依据": "未提供院校细则，按通用开题要求审查。",
        "对照": [[""] * 5], "核验": [["", "待核", "", ""]], "面谈": [],
        "结论": {"建议": "", "审查意见": "", "依据编号": []},
        "审查": [dict(维度=d, 等级="", 位置="", 依据="", 修改="", 验收="", 批注=None) for d in DIMS],
    }
    if level == "基础版":
        data["培养层次"] = degree or "本科"
        if args.docx:
            data["研究框架"] = dict.fromkeys(FRAME_STEPS, "")
    if args.docx:
        paras = extract(args.docx)
        if not paras:
            raise ValueError("没有可定位的正文，请检查是否为扫描稿")
        existing = list_comments(args.docx)
        save_json(args.work / ORIGINAL, paras)
        if existing:
            save_json(args.work / THREADS, existing)
    save_json(args.work / PLAN, data)
    print("请阅读原稿并填写", args.work / PLAN)


def check(ok, message):
    if not ok:
        raise ValueError(message)


def filled(value):
    return isinstance(value, str) and bool(value.strip())


def check_action(action, result, tag):
    check(filled(action) and filled(result), f"{tag} 请写明具体做法和完成标志")
    for value in (action, result):
        core = value.strip().rstrip("。！!. ")
        check(core and not core.endswith(("？", "?")), f"{tag} 请给出操作或可核对的结果，不能只留问题")
        check(not re.fullmatch(r"(请|建议|需要|应当|可以|可|务必|再|进一步|适当|认真|对照要求)*"
                               r"(完善|修改|补充|加强|明确|细化|调整|查阅|核对|规范|优化)"
                               r"(一下|内容|材料|相关内容|相关文献|文献|引用|论证|分析|提纲|表述|结构|逻辑|格式|研究方法|文献综述)?", core),
              f"{tag} 改法太空泛，请指明改哪句话、补什么或交什么")
    check(action.strip() != result.strip(), f"{tag} 完成标志不能照抄做法")


def student_note(row, note, code, simple, framework=None):
    grade, tag = row["等级"], f"〔{code}〕"
    kind = note.get("类型", PREFIX[grade])
    check(kind == PREFIX[grade] or (kind == "提问式" and grade == "建议修改"),
          f"{tag} 批注类型与等级不符")
    hint = note.get("提示", note.get("文字", ""))
    check(isinstance(hint, str), f"{tag} 批注提示应为文字")
    if kind == "提问式":
        check(hint.rstrip().endswith(("？", "?")), f"{tag} 提问后仍须有可执行的改法")
    if grade == "通过" and "做法" not in note:
        text = hint.strip() or row["依据"].strip()
    else:
        if framework is not None and grade in GRADES[:2]:
            check(isinstance(framework, dict), "〔06〕请按底稿填写研究框架的三个环节")
            lines = []
            for step in FRAME_STEPS:
                line = framework.get(step)
                check(filled(line), f"〔06〕研究框架缺少“{step}”的逐章改法，请补入研究内容总批")
                lines.append(line.strip())
            check(len(set(lines)) == len(lines), "〔06〕三个环节需要分别写明各章任务")
            opening = note.get("做法", "")
            check(isinstance(opening, str), "〔06〕总批开头请填写文字")
            how = "\n".join(filter(None, [opening.strip(), *lines]))
        else:
            how = note.get("做法", row["修改"])
        done = note.get("结果", row["验收"])
        check_action(how, done, tag)
        parts = [hint, how, done]
        # 兼容旧底稿。单写“文字”不能绕开做法与完成标志。
        sep = "\n" if framework is not None else ""
        text = sep.join(dict.fromkeys(
            s.strip() if s.strip().endswith(("。","？","！","…",".","!","?")) else s.strip()+"。"
            for s in parts if s.strip()))
    if simple:
        return text
    return f"【{kind}】{tag}{text}"


def prepare_notes(data, need_notes):
    rows, notes, skipped = data["审查"], [], []
    check(isinstance(rows, list), "审查须为数组")
    seen = {d: [] for d in DIMS}
    for i, row in enumerate(rows, 1):
        tag = f"第 {i} 项"
        d, grade = row["维度"], row["等级"]
        check(d in DIMS and grade in GRADES + ("",), f"{tag} 维度或等级不正确")
        if seen[d]:
            check(grade in GRADES[:2] and all(g in GRADES[:2] for g in seen[d]),
                  f"{d} 重复或评级冲突")
        seen[d].append(grade)
        for key in ("位置", "依据", "修改", "验收"):
            row.setdefault(key, "")
            check(isinstance(row[key], str), f"{tag} {key} 需填文字")
        check(filled(row["位置"]) and filled(row["依据"]), f"{tag} 须定位并写明依据")
        if grade != "通过":
            check(filled(row["修改"]), f"{tag} 须填修改动作或需补的材料")
        if grade in GRADES[:2]:
            check_action(row["修改"], row["验收"], tag)
        # 固定使用维度序号，同一维度有多条时追加项次。
        code = f"{DIMS.index(d) + 1:02d}"
        if len(seen[d]) > 1:
            code += f"-{len(seen[d])}"
        row["编号"] = code
        if not need_notes:
            continue
        # 新基础版底稿的第06项首条承担框架总批。旧底稿和局部批注沿用原格式。
        overall = data["档次"] == "基础版" and code == "06" and "研究框架" in data
        note = row.get("批注")
        if not note:
            if grade in GRADES[:2] or (overall and grade == "通过"):
                why = row.get("未批注原因")
                label = "研究内容框架总批" if overall else "批注"
                check(filled(why), f"〔{code}〕请补{label}锚点或未批注原因")
                skipped.append(f"{code}　{why}")
            continue
        check(grade and isinstance(note, dict), f"{tag} 批注字段不正确")
        if overall:
            check(isinstance(data["研究框架"], dict), "〔06〕请保留研究框架的三个字段")
        text = student_note(row, note, code, data["档次"] == "基础版",
                            data["研究框架"] if overall else None)
        if "回复" in note:
            check(not {"pid", "anchor", "end_pid"}.intersection(note), f"{tag} 回复和新建批注只能选一种")
            notes.append(dict(reply_to=str(note["回复"]), text=text))
        else:
            item = dict(pid=note["pid"], anchor=note["anchor"], text=text)
            if "end_pid" in note:
                item["end_pid"] = note["end_pid"]
            notes.append(item)
    missing = [d for d in DIMS if not seen[d]]
    check(not missing, "缺少维度 " + "、".join(missing))
    return notes, skipped


def validate(data, args):
    check(isinstance(data, dict) and data.get("档次") in LEVELS, "请选择本科、研究生或基础版")
    check(level_name(data) in LEVELS[:2], "培养层次应为本科或研究生")
    check(digest(args.docx) == data["校验值"], "请使用初始化时同一版原稿，换稿后需重新定位")
    for key in ("题目", "专业", "日期", "审查范围", "校规依据"):
        check(filled(data.get(key)), f"请填写{key}")
    for key, n in (("对照", 5), ("核验", 4)):
        check(isinstance(data[key], list) and data[key], f"{key} 至少一行")
        for i, row in enumerate(data[key], 1):
            check(isinstance(row, list) and len(row) == n and all(map(filled, row)),
                  f"{key} 第 {i} 行须有 {n} 格非空文字")
            if key == "核验":
                check(row[1] in ("已核实", "部分核实", "待核"), "请核对核验状态")
    check(isinstance(data.get("面谈", []), list) and all(map(filled, data.get("面谈", []))),
          "面谈须为问题字符串数组")
    notes, skipped = prepare_notes(data, bool(args.docx and not args.no_comments))
    decision = data.get("结论")
    check(isinstance(decision, dict) and decision.get("建议") in OPINIONS, "请拟定开题建议")
    body = decision.get("审查意见")
    check(filled(body) and body.strip() not in OPINIONS and "待审阅人确认" not in body
          and "【待补" not in body, "请依据实际审查情况写出完整评语")
    ids = decision.get("依据编号")
    valid = {row["编号"]: row["等级"] for row in data["审查"]}
    check(isinstance(ids, list) and ids and all(c in valid for c in ids), "请引用有效的审查编号")
    if decision["建议"] == "同意开题":
        check("必须修改" not in valid.values(), "尚有必须修改项，请复核开题建议及分项等级")
    if decision["建议"] in OPINIONS[1:3]:
        check(any(valid[c] == "必须修改" for c in ids), "请将影响开题的关键问题列入必须修改并引用其编号")
    return notes, skipped


def conclusion(data):
    d = data["结论"]
    choice = d["建议"]
    lead = "现有材料不足，暂缓判断。" if choice == "暂缓判断" else f"建议{choice}。"
    return lead, d["审查意见"].strip(), "审查依据　" + "、".join(f"〔{i}〕" for i in d["依据编号"])


def summary(data):
    counts = Counter(row["等级"] for row in data["审查"])
    return (f"必须修改 {counts[GRADES[0]]} 项，建议修改 {counts[GRADES[1]]} 项，"
            f"单项通过 {counts[GRADES[2]]} 项，待补材料 {counts['']} 项。"
            "“通过”仅指相应维度。")


def checklist(data, skipped):
    lines = [f'# {level_name(data)}开题审查 · 三级问题清单', "", data["题目"], "",
             data["审查范围"], "", summary(data), ""]
    for g in GRADES + ("",):
        group = [r for r in data["审查"] if r["等级"] == g]
        if not group and not g:
            continue
        lines += ["## " + (g or PENDING), ""]
        if not group:
            lines += ["无。", ""]
        for r in group:
            lines += [f'### 〔{r["编号"]}〕{r["维度"]}　{r["位置"]}', "", r["依据"], ""]
            if g != "通过":
                lines += [("**修改**　" if g else "**请补**　") + r["修改"], ""]
            if g in GRADES[:2]:
                lines += ["**验收**　" + r["验收"], ""]
    if skipped:
        lines += ["## 未单独批注的事项", "", *["- " + x for x in skipped], ""]
    lead, body, refs = conclusion(data)
    lines += ["## 审查结论（AI 拟稿，待审阅人确认）", "", f"**{lead}** {body}", "", refs, "",
              "本清单含未公开的开题材料，仅供审阅与修改。", ""]
    return "\n".join(lines)


# Word 意见表。中文按宋体排印，标题使用黑体。
def prop(parent, name, **attrs):
    node = OxmlElement("w:" + name)
    for key, value in attrs.items():
        node.set(qn("w:" + key), str(value))
    parent.append(node)
    return node


def style_run(p, text, bold=False, size=11, color="20252C"):
    run = p.add_run(text)
    run.font.name = "Times New Roman"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体" if bold else "宋体")
    run.font.size, run.font.bold = Pt(size), bold
    run.font.color.rgb = RGBColor.from_string(color)
    return run


def new_document():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21.59), Cm(27.94)
    sec.left_margin = sec.right_margin = sec.top_margin = sec.bottom_margin = Cm(2.54)
    for name, size in [("Normal", 12), ("Title", 18), ("Heading 1", 15)]:
        st = doc.styles[name]
        st.font.name, st.font.size = "Times New Roman", Pt(size)
        fonts = st.element.get_or_add_rPr().rFonts
        for k in ("asciiTheme", "hAnsiTheme", "eastAsiaTheme"):
            fonts.attrib.pop(qn("w:" + k), None)
        fonts.set(qn("w:eastAsia"), "宋体" if name == "Normal" else "黑体")
        st.font.color.rgb = RGBColor.from_string("000000")
        fmt = st.paragraph_format
        fmt.line_spacing = 1.1
        fmt.space_before, fmt.space_after = Pt(0 if name != "Heading 1" else 12), Pt(6)
        if name != "Normal":
            fmt.keep_with_next = True
        for border in st.element.xpath("./w:pPr/w:pBdr"):
            border.getparent().remove(border)
    foot = sec.footer.paragraphs[0]
    foot.alignment = WD_ALIGN_PARAGRAPH.CENTER
    prop(foot._p, "fldSimple", instr="PAGE")
    doc.core_properties.title = "开题审查意见表"
    doc.core_properties.author = "开题审阅"
    return doc


def grid(doc, headers, widths, rows):
    t = doc.add_table(rows=1, cols=len(widths))
    t.alignment, t.autofit = WD_TABLE_ALIGNMENT.CENTER, False
    props = t._tbl.tblPr
    edges = prop(props, "tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        prop(edges, edge, val="single", sz=5, color="D1D9DF")
    margins = prop(props, "tblCellMar")
    for side, tw in (("top", 70), ("bottom", 70), ("left", 95), ("right", 95)):
        prop(margins, side, w=tw, type="dxa")
    for col, width in zip(t.columns, widths):
        col.width = Cm(width)
    for i, values in enumerate([headers, *rows]):
        tr = t.rows[0] if i == 0 else t.add_row()
        trprops = tr._tr.get_or_add_trPr()
        if max(len(v) for v in values) < 300:
            prop(trprops, "cantSplit")
        if i == 0:
            prop(trprops, "tblHeader")
        for j, (cell, val, width) in enumerate(zip(tr.cells, values, widths)):
            cell.width = Cm(width)
            if not i or i % 2 == 0:
                prop(cell._tc.get_or_add_tcPr(), "shd", fill="DFEAF1" if not i else "F5F8FA")
            p = cell.paragraphs[0]
            fmt = p.paragraph_format
            fmt.space_before = fmt.space_after = Pt(0)
            fmt.line_spacing, fmt.keep_with_next = 1.1, not i
            fmt.widow_control = False
            if i and j == 0:
                label, _, detail = val.partition("\n")
                style_run(p, label, True, 10.5, "213E54")
                if detail:
                    style_run(p, "\n" + detail, size=10.5)
            elif i and j == 1 and val in GRADES + (PENDING,):
                color = {"必须修改": "9C3324", "建议修改": "855600", "通过": "205D48"}.get(val, "404850")
                style_run(p, val, True, 10.5, color)
            else:
                style_run(p, val, not i, 10.5 if not i else 11, "162D41" if not i else "20252C")
    return t


def make_table(data, path):
    doc = new_document()
    title = doc.add_paragraph(style="Title")
    style_run(title, level_name(data) + "开题审查意见表", True, 18, "000000")
    p = doc.add_paragraph()
    style_run(p, data["题目"], True, 13)
    meta = [data["专业"]] if data["专业"] != "未提供" else ["专业待补"]
    meta += [str(data[k]) for k in ("姓名", "学号") if data.get(k)]
    meta.extend([data["日期"], "AI 辅助初稿"])
    style_run(doc.add_paragraph(), "　".join(meta), size=11, color="415569")
    for key in ("审查范围", "校规依据"):
        p = doc.add_paragraph()
        style_run(p, key + "　", True)
        style_run(p, data[key])
    doc.add_heading("一、分项审查", 1)
    p = doc.add_paragraph()
    style_run(p, summary(data))
    p.paragraph_format.keep_with_next = True
    rows = []
    for r in data["审查"]:
        g = r["等级"]
        req = "—" if g == "通过" else r["修改"]
        if g in GRADES[:2]:
            req += "\n验收　" + r["验收"]
        if not g:
            req = PENDING + "　" + req
        rows.append([r["编号"] + "  " + r["维度"] + "\n" + r["位置"],
                     g, r["依据"], req])
    grid(doc, ["编号、维度与位置", "等级", "依据与影响", "修改与验收"], [3.9, 2.15, 4.95, 5.5], rows)
    doc.add_heading("二、研究方法与提纲对照", 1)
    grid(doc, ["子问题", "材料", "方法与操作", "提纲位置", "预期产出"],
         [3.5, 3.1, 4.45, 2.45, 3], data["对照"])
    doc.add_heading("三、来源与时效核验", 1)
    grid(doc, ["核验对象", "状态", "出处与日期", "发现及影响"], [3.4, 2.25, 5.25, 5.6], data["核验"])
    doc.add_heading("四、审查结论（AI 拟稿，待审阅人确认）", 1)
    lead, body, refs = conclusion(data)
    p = doc.add_paragraph()
    p.paragraph_format.keep_together = True
    p.paragraph_format.keep_with_next = True
    style_run(p, lead, True, 12, "213E54")
    style_run(p, body, size=12)
    p = doc.add_paragraph()
    style_run(p, refs, size=10.5, color="415569")
    p.paragraph_format.keep_with_next = True
    if data.get("面谈"):
        doc.add_heading("面谈提示", 1)
    for i, q in enumerate(data.get("面谈", []), 1):
        p = doc.add_paragraph()
        style_run(p, f"{i}.  {q}")
    confirm = doc.add_paragraph()
    confirm.paragraph_format.keep_with_next = True
    confirm.paragraph_format.space_before = Pt(12)
    style_run(confirm, CONFIRM, True, 11)
    sign = doc.add_paragraph()
    sign.paragraph_format.space_before = Pt(48)
    style_run(sign, "审阅人签名　________________　　　日期　____ 年 ____ 月 ____ 日", size=11)
    doc.save(path)
    saved = Document(path)
    check(len(saved.tables) == 3 and [len(t.rows) - 1 for t in saved.tables] ==
          [len(rows), len(data["对照"]), len(data["核验"])], "意见表行数不一致")
    check(any(p.text == CONFIRM for p in saved.paragraphs), "审阅人确认位缺失")
    check(any(p.text == lead + body for p in saved.paragraphs), "审查结论回读失败")
    for table, expected in zip(saved.tables, (rows, data["对照"], data["核验"])):
        for tr, values in zip(list(table.rows)[1:], expected):
            check([c.text for c in tr.cells] == values, "意见表文字回读不一致，请检查特殊字符")


def build(args):
    data = json.loads((args.work / PLAN).read_text(encoding="utf-8-sig"))
    notes, skipped = validate(data, args)
    fresh_notes = [n for n in notes if "reply_to" not in n]
    replies = [n for n in notes if "reply_to" in n]
    files = [TABLE, LIST] + ([COPY] if notes else [])
    fresh(args.out, [TABLE, LIST, COPY])
    with TemporaryDirectory(dir=args.work) as tmp:
        folder = Path(tmp)
        target = folder / COPY
        src = args.docx
        if fresh_notes:
            interim = folder / "含批注.docx" if replies else target
            check(annotate(src, interim, fresh_notes) == len(fresh_notes), "新增批注数量错误")
            src = interim
        if replies:
            check(reply(src, target, replies) == len(replies), "回复数量错误")
        if notes:
            check(extract(target) == extract(args.docx), "批注后报告内容发生变化")
            old = list_comments(args.docx)
            actual = list_comments(target)
            check(len(actual) == len(old) + len(notes), "批注总数异常")
            indexed = {c["id"]: c for c in actual}
            check(all(c == indexed.get(c["id"]) for c in old), "原有批注或回复发生变化")
        make_table(data, folder / TABLE)
        (folder / LIST).write_text(checklist(data, skipped), encoding="utf-8")
        check(digest(args.docx) == data["校验值"], "生成期间原件发生变化，需重新核对")
        for name in files:
            with (folder / name).open("rb") as src, (args.out / name).open("xb") as dst:
                copyfileobj(src, dst)
    print(json.dumps(dict(交付文件=files, 新增批注=len(fresh_notes), 新增回复=len(replies), 未批注=skipped,
                          统计=summary(data)), ensure_ascii=False, indent=2))


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)
    first = sub.add_parser("prepare", help="创建底稿并提取可供定位的原文")
    second = sub.add_parser("build", help="核对底稿并输出文件")
    for cmd in (first, second):
        cmd.add_argument("--work", type=Path, required=True, help="本次工作目录")
        cmd.add_argument("--docx", type=Path, help="原稿文件路径")
    first.add_argument("--level", choices=LEVELS + tuple(ALIASES), required=True)
    first.add_argument("--degree", choices=LEVELS[:2], help="基础版的培养层次，默认本科")
    second.add_argument("--out", type=Path, required=True, help="交付目录")
    second.add_argument("--no-comments", action="store_true", help="只生成清单和意见表")
    args = parser.parse_args()
    try:
        (prepare if args.command == "prepare" else build)(args)
    except (ValueError, KeyError, TypeError, OSError, BadZipFile, XMLSyntaxError) as err:
        parser.error(f"未完成，请检查输入。{err}")


if __name__ == "__main__":
    main()
