"""为 Word 正文中的原生范围批注追加一级回复。与 native_comments.py 同目录使用。"""
from copy import copy
from itertools import takewhile
from pathlib import Path
from secrets import randbelow
from shutil import copyfileobj
from tempfile import TemporaryFile
from zipfile import ZIP_DEFLATED, ZipFile

from lxml import etree as ET

from native_comments import (CT, DOC, MARKS, MIME, NOTES, REL, RELS, TYPES, W,
                             _append, _field_runs, _parts, _read, _text)

EX, IDS, UTC = ("word/comments" + n + ".xml" for n in ("Extended", "Ids", "Extensible"))
NS = "{http://schemas.microsoft.com/office/word/"
PID = NS + "2010/wordml}paraId"
E, I, U = NS + "2012/wordml}", NS + "2016/wordml/cid}", NS + "2018/wordml/cex}"
RID = "http://schemas.microsoft.com/office/{}/relationships/{}"
TRUE = ("1", "true", "on")


def _load(z):
    comments, links, types = _parts(z)
    parts = {NOTES: comments}
    for name, version, tag in ((EX, "2011", E + "commentsEx"),
                               (IDS, "2016/09", I + "commentsIds"),
                               (UTC, "2018/08", U + "commentsExtensible")):
        stem = Path(name).stem
        rel = RID.format(version, stem)
        mime = MIME.replace("comments+", stem + "+")
        refs = [r for r in links.findall(REL) if r.get("Type") == rel]
        defs = [t for t in types.findall(CT) if t.get("PartName") == "/" + name]
        if name not in z.namelist() and not refs and not defs:
            continue
        root = _read(z, name)
        if (len(refs) != 1 or refs[0].get("Target") not in (stem + ".xml", "/" + name)
                or refs[0].get("TargetMode") == "External" or len(defs) != 1
                or defs[0].get("ContentType") != mime or root.tag != tag):
            raise ValueError(f"{name} 批注关系或内容类型异常")
        parts[name] = root
    if UTC in parts and IDS not in parts:
        raise ValueError("批注缺少 commentsIds.xml，无法对应扩展数据")
    if EX not in parts:
        ids = {r.get("Id") for r in links}
        rid = next(f"rId{i}" for i in range(1, len(ids) + 2) if f"rId{i}" not in ids)
        ET.SubElement(links, REL, Id=rid, Type=RID.format("2011", "commentsExtended"),
                      Target="commentsExtended.xml")
        ET.SubElement(types, CT, PartName="/" + EX, ContentType=MIME.replace("comments+", "commentsExtended+"))
        parts.update({EX: ET.Element(E + "commentsEx", nsmap={"w15": E[1:-1]}),
                      RELS: links, TYPES: types})
    return parts


def _rows(parts):
    entries, owners, extra = {}, {}, {}
    for c in parts[NOTES].findall(W + "comment"):
        cid, ps = c.get(W + "id", ""), list(c.iter(W + "p"))
        if not cid.isascii() or not cid.isdecimal() or cid in entries or not ps:
            raise ValueError(f"批注 {cid} 缺少段落、编号无效或重复")
        entries[cid] = c, ps
        pid = ps[-1].get(PID)
        if pid:
            if pid in owners:
                raise ValueError("原批注段落标识重复")
            owners[pid] = cid
    for x in parts[EX].findall(E + "commentEx"):
        pid = x.get(E + "paraId")
        if pid not in owners or pid in extra:
            raise ValueError("批注扩展与原批注无法唯一对应")
        extra[pid] = x.attrib
    rows = []
    for cid, (c, ps) in entries.items():
        info = extra.get(ps[-1].get(PID), {})
        parent = info.get(E + "paraIdParent")
        done = info.get(E + "done", "0")
        if parent is not None and (parent not in owners or owners[parent] == cid):
            raise ValueError(f"批注 {cid} 的父项异常")
        if done not in (*TRUE, "0", "false", "off"):
            raise ValueError(f"批注 {cid} 的解决状态异常")
        rows.append(dict(id=cid, author=c.get(W + "author", ""),
                         text="\n".join(_text(p) for p in ps), resolved=done in TRUE,
                         parent=owners.get(parent)))
    return rows


def list_comments(path):
    """按 comments.xml 中的次序返回 id、author、text、resolved、parent。"""
    with ZipFile(path) as z:
        if NOTES not in z.namelist() and next(_read(z, DOC).iter(*MARKS), None) is None:
            return []
        return _rows(_load(z))


def _anchor(doc, cid):
    # 只在范围边界旁追加标记，不拆分文字或修订。支持表格单元格内跨段。
    marks = [e for e in doc.iter(*MARKS) if e.get(W + "id") == cid]
    err = ValueError(f"批注 {cid} 缺少唯一、安全的正文范围与引用")
    if tuple(e.tag for e in marks) != MARKS:
        raise err
    start, end, ref = marks
    run = ref.getparent()
    edge = end.getparent() if end.getparent().tag == W + "ins" and end.getnext() is None else end
    left, right = start.getparent(), edge.getparent()
    if (left.tag != W + "p" or right.tag != W + "p" or left.getparent() is not right.getparent()
            or any(a.tag not in {W + t for t in ("tc", "tr", "tbl", "body", "document")}
                   for a in left.iterancestors())
            or edge.getnext() is not run or run.tag != W + "r"
            or any(e.tag not in (W + "rPr", MARKS[2]) for e in run)):
        raise err
    nodes = left.getparent().iter()
    next(e for e in nodes if e is start)
    span = list(takewhile(lambda e: e is not end, nodes))
    if (not any(e.tag == W + "t" and (e.text or "").strip() for e in span)
            or any(e.tag in (W + "fldChar", W + "fldSimple", W + "txbxContent") for e in span)
            or run in _field_runs(doc)):
        raise err
    return start, edge, run


def _register(parts, doc):
    used = {p.get(PID) for root in (doc, parts[NOTES]) for p in root.iter(W + "p")}
    used.update(e.get(I + "durableId") for e in parts.get(IDS, ()))
    existing = {e.get(E + "paraId") for e in parts[EX]}
    mapped = {e.get(I + "paraId") for e in parts.get(IDS, ())}

    def fresh():
        while True:
            value = f"{randbelow(0x7fffffff) + 1:08X}"
            if value not in used:
                used.add(value)
                return value

    def register(c, parent=None):
        p = list(c.iter(W + "p"))[-1]
        if PID not in p.attrib:
            p.set(PID, fresh())
        pid = p.get(PID)
        if pid not in existing:
            x = ET.SubElement(parts[EX], E + "commentEx", {E + "paraId": pid, E + "done": "0"})
            if parent:
                x.set(E + "paraIdParent", parent)
        if IDS in parts and pid not in mapped:
            durable = fresh()
            ET.SubElement(parts[IDS], I + "commentId", {I + "paraId": pid, I + "durableId": durable})
            if UTC in parts and parent:
                ET.SubElement(parts[UTC], U + "commentExtensible",
                              {U + "durableId": durable, U + "dateUtc": c.get(W + "date")})
        return pid
    return register


def _verify(tmp, original, rows, added):
    with ZipFile(tmp) as z:
        if _rows(_load(z)) != rows + added:
            raise ValueError("原批注或回复的编号、作者、内容、状态、父项核对失败")
        doc = _read(z, DOC)
        for row in added:
            start, end, run = _anchor(doc, row["id"])
            pstart, _, prun = _anchor(doc, row["parent"])
            if start.getprevious() is not pstart or end.getprevious() is not prun:
                raise ValueError("回复与父批注范围不一致")
            for node in (start, end, run):
                node.getparent().remove(node)
        if ET.tostring(doc) != original:
            raise ValueError("回复后原文、修订或原批注范围发生变化")


def reply(src, dst, notes, author="开题审阅"):
    """在新副本中逐条回复未解决的顶层批注，每位作者每条限回复一次。"""
    src, dst = Path(src), Path(dst)
    if src.resolve() == dst.resolve() or dst.exists():
        raise FileExistsError(f"请另选新文件名，禁止覆盖原件或已有文件 {dst}")
    if not isinstance(author, str) or not author.strip() or not notes:
        raise ValueError("回复作者和清单不能为空")
    with ZipFile(src) as z, TemporaryFile(dir=dst.parent) as tmp:
        names = z.namelist()
        if len(set(names)) != len(names) or any(n.lower().startswith("_xmlsignatures/") for n in names):
            raise ValueError("文档存在重复部件或数字签名，不能安全写入")
        if "word/settings.xml" in names:
            lock = _read(z, "word/settings.xml").find(W + "documentProtection")
            if lock is not None and lock.get(W + "enforcement") in TRUE:
                raise ValueError("文档已启用保护，请提供未保护副本")
        parts, doc = _load(z), _read(z, DOC)
        original, rows, added = ET.tostring(doc), _rows(parts), []
        allowed = {r["id"] for r in rows if not r["resolved"] and r["parent"] is None}
        allowed -= {r["parent"] for r in rows if r["author"] == author}
        register = _register(parts, doc)
        parents = {c.get(W + "id"): register(c) for c in parts[NOTES].findall(W + "comment")}
        first = max([-1] + list(map(int, parents)) + [int(e.get(W + "id")) for e in doc.iter(*MARKS)]) + 1
        for i, note in enumerate(notes):
            if not isinstance(note, dict) or not all(isinstance(note.get(k), str) and note[k].strip()
                                                   for k in ("reply_to", "text")):
                raise ValueError(f"第 {i+1} 条回复需要非空字符串 reply_to 和 text")
            parent, text, cid = note["reply_to"], note["text"], str(first + i)
            if parent not in allowed:
                raise ValueError(f"批注 {parent} 不存在、已解决、是子项或已由同一作者回复")
            allowed.remove(parent)
            start, _, run = _anchor(doc, parent)
            start.addnext(ET.Element(MARKS[0], {W + "id": cid}))
            end = ET.Element(MARKS[1], {W + "id": cid})
            run.addnext(end)
            ref = ET.Element(W + "r")
            ET.SubElement(ref, MARKS[2], {W + "id": cid})
            end.addnext(ref)
            _append(parts[NOTES], cid, author, text)
            register(parts[NOTES][-1], parents[parent])
            added.append(dict(id=cid, author=author, text=text, resolved=False, parent=parent))
        parts[DOC] = doc
        with ZipFile(tmp, "w", ZIP_DEFLATED) as out:
            out.comment = z.comment
            for info in z.infolist():
                if info.filename not in parts:
                    out.writestr(copy(info), z.read(info))
            for name, root in parts.items():
                out.writestr(name, ET.tostring(root, encoding="UTF-8", xml_declaration=True, standalone=True))
        _verify(tmp, original, rows, added)
        tmp.seek(0)
        target = dst.open("xb")
        try:
            with target:
                copyfileobj(tmp, target)
        except BaseException:
            dst.unlink(missing_ok=True)
            raise
    return len(added)
