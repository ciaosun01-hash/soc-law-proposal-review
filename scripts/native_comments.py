"""Word 原生批注。依赖 lxml。段号按正文和表格中非空段落的文档顺序生成。"""
from collections import defaultdict
from copy import copy, deepcopy
from datetime import datetime, timezone
from pathlib import Path
from shutil import copyfileobj
from tempfile import TemporaryFile
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
REL = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
CT = "{http://schemas.openxmlformats.org/package/2006/content-types}Override"
TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
DOC, NOTES = "word/document.xml", "word/comments.xml"
RELS, TYPES = "word/_rels/document.xml.rels", "[Content_Types].xml"
SPACE = "{http://www.w3.org/XML/1998/namespace}space"
SKIP = {W + s for s in ("pPr", "rPr", "del", "moveFrom", "drawing", "pict", "object", "txbxContent")}
CHARS = {W + "tab": "\t", W + "br": "\n", W + "cr": "\n",
         W + "noBreakHyphen": "\u2011", W + "softHyphen": "\u00ad"}
SAFE = set(CHARS) | {W + "rPr", W + "t"}
MARKS = (W + "commentRangeStart", W + "commentRangeEnd", W + "commentReference")
CONTAINERS = {W + s for s in ("body", "tbl", "tr", "tc", "document")}
UNSAFE_PROPS = {W + s for s in ("ins", "del", "moveFrom", "moveTo", "vanish", "webHidden",
                               "sectPr", "pPrChange", "rPrChange", "numberingChange")}


def _read(z, name):
    if name not in z.namelist():
        raise ValueError(f"缺少 {name}，请使用普通 Word .docx 文件")
    root = ET.fromstring(z.read(name), ET.XMLParser(resolve_entities=False, no_network=True))
    if root.getroottree().docinfo.doctype:
        raise ValueError(f"{name} 包含不支持的 DTD")
    return root


def _text(e):
    if e.tag == W + "t":
        return e.text or ""
    if e.tag in CHARS:
        return CHARS[e.tag]
    if e.tag in SKIP:
        return ""
    return "".join(_text(child) for child in e)


def _paragraphs(doc):
    body = doc.find(W + "body")
    if body is None:
        raise ValueError("未找到标准 Word 正文，请另存为普通 .docx")
    result = {}
    for p in body.iter(W + "p"):
        if any(a.tag in SKIP or a.tag == W + "p" for a in p.iterancestors()):
            continue
        if _text(p).strip():
            result[f"P{len(result) + 1}"] = p
    return result


def extract(path):
    """提取可见文本供选择锚点。段落内的超链接、域和修订等仍须避开。"""
    with ZipFile(path) as z:
        return [{"pid": pid, "text": _text(p)}
                for pid, p in _paragraphs(_read(z, DOC)).items()]


def _whole_paras(paras, pid, end_pid):
    """按原文定位取连续整段。段号跳过空段，因此还要核对 XML 相邻关系。"""
    if not isinstance(end_pid, str) or end_pid not in paras:
        raise ValueError(f"{pid} 的结束段号 end_pid 无效，请重新提取原件")
    ids = list(paras)
    span = ids[ids.index(pid):ids.index(end_pid) + 1]
    start = paras[pid]
    if (len(span) < 2 or start.getparent().tag not in (W + "body", W + "tc")
            or any(a.tag not in CONTAINERS for a in start.iterancestors())
            or any(paras[a].getnext() is not paras[b] for a, b in zip(span, span[1:]))):
        raise ValueError(f"{pid} 至 {end_pid} 必须是正文或同一单元格内顺序相邻的非空段落")
    return span


def _plan(paras, notes):
    groups = defaultdict(list)
    ranges, reserved = {}, set()
    for i, note in enumerate(notes, 1):
        if not isinstance(note, dict) or not all(isinstance(note.get(k), str) and note[k].strip()
                                                for k in ("pid", "anchor", "text")):
            raise ValueError(f"第 {i} 条批注缺少非空的 pid、anchor 或 text")
        pid, anchor = note["pid"], note["anchor"]
        if pid not in paras:
            raise ValueError(f"第 {i} 条批注找不到段号 {pid}，请重新提取原件")
        if "end_pid" in note:
            span = _whole_paras(paras, pid, note["end_pid"])
            if anchor != "\n".join(_text(paras[k]) for k in span):
                raise ValueError(f"第 {i} 条跨段批注须用单个换行拼接各段完整原文")
            if any(k in reserved or k in groups for k in span):
                raise ValueError(f"第 {i} 条跨段批注与其他批注重叠，请合并或另选锚点")
            reserved.update(span)
            ranges[i - 1] = span
            continue
        text = _text(paras[pid])
        start = text.find(anchor)
        if start < 0:
            raise ValueError(f"第 {i} 条批注在 {pid} 未命中，请从原文逐字复制")
        if text.find(anchor, start + 1) >= 0:
            raise ValueError(f"第 {i} 条批注在 {pid} 有多个匹配，请延长锚点")
        end = start + len(anchor)
        if pid in reserved or any(start < b and end > a for a, b, _ in groups[pid]):
            raise ValueError(f"第 {i} 条批注与 {pid} 的其他批注重叠，请合并或另选锚点")
        groups[pid].append((start, end, i - 1))
    return groups, ranges


def _split(run, pos):
    """把纯文本 run 拆成等格式的左右两段，原位保留左边并返回右边。"""
    right = deepcopy(run)
    for a, b in zip(list(run), list(right)):
        if a.tag == W + "rPr":
            continue
        text = _text(a)
        if pos >= len(text):
            right.remove(b)
        elif pos <= 0:
            run.remove(a)
        else:
            a.text, b.text = text[:pos], text[pos:]
            a.set(SPACE, "preserve")
            b.set(SPACE, "preserve")
        pos -= len(text)
    run.addnext(right)
    return right


def _field_runs(doc):
    # 复合域的结果可能跨段，更新域时其中的批注会丢失。
    depth, runs = 0, set()
    for r in doc.iter(W + "r"):
        if depth:
            runs.add(r)
        for f in r.findall(W + "fldChar"):
            kind = f.get(W + "fldCharType")
            depth = max(0, depth + (kind == "begin") - (kind == "end"))
    return runs


def _commented_runs(doc):
    # 原批注可能跨越整个选区，起止标记都在选区外。
    active, runs = set(), set()
    for e in doc.iter(MARKS[0], MARKS[1], W + "r"):
        if e.tag == MARKS[0]:
            active.add(e.get(W + "id"))
        elif e.tag == MARKS[1]:
            active.discard(e.get(W + "id"))
        elif active:
            runs.add(e)
    return runs


def _mark_whole(paras, span, cid, protected):
    # 不拆段、不拆 run，整批先检查，再在首尾各插一个标记。
    for pid in span:
        p = paras[pid]
        if (any(c.tag not in (W + "pPr", W + "r") for c in p)
                or any(r in protected or any(x.tag not in SAFE for x in r) for r in p.findall(W + "r"))
                or any(e.tag in UNSAFE_PROPS for e in p.iter())):
            raise ValueError(f"{pid} 含域、已有批注、修订、标记或复杂对象，不能作跨段选区")
    _markers(paras[span[0]].find(W + "r"), paras[span[-1]][-1], cid)


def _mark(p, pid, start, end, cid, fields):
    parts, pos = [], 0
    for child in p:
        stop = pos + len(_text(child))
        if start < stop and pos < end:
            parts.append((child, pos, stop))
        pos = stop
    if (not parts or any(a.tag not in CONTAINERS for a in p.iterancestors())
            or any(c.tag != W + "r" or c in fields or any(x.tag not in SAFE for x in c)
                   or c.find(W + "rPr/" + W + "vanish") is not None for c, _, _ in parts)):
        raise ValueError(f"{pid} 的锚点涉及域、已有批注、链接、修订、标记或复杂对象，请另选连续的普通文字")
    left, lo, _ = parts[0]
    right, _, hi = parts[-1]
    if end < hi:
        _split(right, end - parts[-1][1])
    if start > lo:
        new = _split(left, start - lo)
        if right is left:
            right = new
        left = new
    _markers(left, right, cid)


def _markers(left, right, cid):
    left.addprevious(ET.Element(MARKS[0], {W + "id": cid}))
    close = ET.Element(MARKS[1], {W + "id": cid})
    right.addnext(close)
    ref = ET.Element(W + "r")
    ET.SubElement(ET.SubElement(ref, W + "rPr"), W + "rStyle", {W + "val": "CommentReference"})
    ET.SubElement(ref, MARKS[2], {W + "id": cid})
    close.addnext(ref)


def _append(root, cid, author, text):
    now = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    comment = ET.SubElement(root, W + "comment", {W + "id": cid, W + "author": author, W + "date": now})
    p = ET.SubElement(comment, W + "p")
    ET.SubElement(ET.SubElement(p, W + "pPr"), W + "pStyle", {W + "val": "CommentText"})
    ref = ET.SubElement(p, W + "r")
    ET.SubElement(ET.SubElement(ref, W + "rPr"), W + "rStyle", {W + "val": "CommentReference"})
    ET.SubElement(ref, W + "annotationRef")
    r = ET.SubElement(p, W + "r")
    for i, line in enumerate(text.split("\n")):
        if i:
            ET.SubElement(r, W + "br")
        ET.SubElement(r, W + "t", {SPACE: "preserve"}).text = line


def _parts(z, create=False):
    rels, types = _read(z, RELS), _read(z, TYPES)
    links = [x for x in rels.findall(REL) if x.get("Type") == TYPE]
    overrides = [x for x in types.findall(CT) if x.get("PartName") == "/" + NOTES]
    if create and NOTES not in z.namelist() and not links and not overrides:
        ids = {r.get("Id") for r in rels}
        rid = next(f"rId{i}" for i in range(1, len(ids) + 2) if f"rId{i}" not in ids)
        ET.SubElement(rels, REL, Id=rid, Type=TYPE, Target="comments.xml")
        ET.SubElement(types, CT, PartName="/" + NOTES, ContentType=MIME)
        comments = ET.Element(W + "comments", nsmap={"w": W[1:-1]})
    else:
        if (len(links) != 1 or links[0].get("Target") not in ("comments.xml", "/" + NOTES)
                or links[0].get("TargetMode") == "External"
                or len(overrides) != 1 or overrides[0].get("ContentType") != MIME):
            raise ValueError("批注关系或内容类型异常，不能安全写入")
        comments = _read(z, NOTES)
        if comments.tag != W + "comments":
            raise ValueError("批注部件格式异常")
    return comments, rels, types


def _verify(stream, before, old, expected, author):
    with ZipFile(stream) as z:
        comments, _, _ = _parts(z)
        doc = _read(z, DOC)
        paras = _paragraphs(doc)
        if before != {k: _text(p) for k, p in paras.items()}:
            raise ValueError("批注后原文发生变化")
        entries = comments.findall(W + "comment")
        if len(entries) != len(old) + len(expected):
            raise ValueError("批注数量核对失败")
        if any(ET.tostring(a) != ET.tostring(b) for a, b in zip(old, entries)):
            raise ValueError("原有批注发生变化")
        for c, (cid, note) in zip(entries[len(old):], expected.items()):
            if (c.get(W + "id") != cid or c.get(W + "author") != author or _text(c) != note["text"]):
                raise ValueError(f"批注 {cid} 的作者或内容核对失败")
            start, end, ref = ([e for e in doc.iter(tag) if e.get(W + "id") == cid] for tag in MARKS)
            p = paras[note["pid"]]
            q = paras[note.get("end_pid", note["pid"])]
            if not (len(start) == len(end) == len(ref) == 1 and start[0].getparent() is p
                    and end[0].getparent() is q and end[0].getnext() is ref[0].getparent()
                    and ref[0].getparent().tag == W + "r"):
                raise ValueError(f"批注 {cid} 的范围标记或引用核对失败")
            if p is q:
                actual = "".join(_text(e) for e in p[p.index(start[0])+1:p.index(end[0])])
            else:
                span = _whole_paras(paras, note["pid"], note["end_pid"])
                if start[0].getnext() is not p.find(W + "r") or ref[0].getparent() is not q[-1]:
                    raise ValueError(f"批注 {cid} 未覆盖完整的首尾段")
                actual = "\n".join(_text(paras[k]) for k in span)
            if actual != note["anchor"]:
                raise ValueError(f"批注 {cid} 的定位核对失败")


def annotate(src, dst, notes, author="开题审阅"):
    """在全新 dst 写入逐条验证过的批注副本，返回新增数量。任何锚点失败则整批不交付。"""
    src, dst = Path(src), Path(dst)
    if src.resolve() == dst.resolve() or dst.exists():
        raise FileExistsError(f"请另选新文件名，禁止覆盖原件或已有文件 {dst}")
    if not isinstance(author, str) or not author.strip() or not notes:
        raise ValueError("批注作者与清单不能为空")
    with ZipFile(src) as z, TemporaryFile(dir=dst.parent) as tmp:
        names = z.namelist()
        if len(set(names)) != len(names) or any(n.lower().startswith("_xmlsignatures/") for n in names):
            raise ValueError("文档存在重复部件或数字签名，不能安全写入")
        if "word/settings.xml" in names:
            protection = _read(z, "word/settings.xml").find(W + "documentProtection")
            if protection is not None and protection.get(W + "enforcement") in ("1", "true", "on"):
                raise ValueError("文档已启用保护，请提供允许批注的未保护副本")
        doc = _read(z, DOC)
        paras = _paragraphs(doc)
        before = {k: _text(p) for k, p in paras.items()}
        groups, ranges = _plan(paras, notes)
        comments, rels, types = _parts(z, create=True)
        old = comments.findall(W + "comment")
        used = old + [e for e in doc.iter(*MARKS)]
        first = max([-1] + [int(e.get(W + "id", "")) for e in used]) + 1
        expected = {str(first + i): n for i, n in enumerate(notes)}
        protected = _field_runs(doc) | _commented_runs(doc)
        for i, span in ranges.items():
            _mark_whole(paras, span, str(first + i), protected)
        for pid, spans in groups.items():
            for a, b, i in sorted(spans, reverse=True):
                _mark(paras[pid], pid, a, b, str(first + i), protected)
        for cid, note in expected.items():
            _append(comments, cid, author, note["text"])
        changes = {DOC: doc, NOTES: comments}
        if NOTES not in names:
            changes.update({RELS: rels, TYPES: types})
        with ZipFile(tmp, "w", ZIP_DEFLATED) as out:
            out.comment = z.comment
            for info in z.infolist():
                if info.filename not in changes:
                    out.writestr(copy(info), z.read(info))
            for name, root in changes.items():
                out.writestr(name, ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True))
        _verify(tmp, before, old, expected, author)
        tmp.seek(0)
        target = dst.open("xb")
        try:
            with target:
                copyfileobj(tmp, target)
        except BaseException:
            dst.unlink(missing_ok=True)
            raise
    return len(expected)
