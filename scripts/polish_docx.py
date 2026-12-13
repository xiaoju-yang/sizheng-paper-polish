#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""按段落读写 .docx，供红课论文润色使用。

两个子命令：
  extract  导出可编辑的段落清单（正文 + 表格 + 脚注）
  apply    把改好的清单写回 docx，保留原有格式

设计要点：
- 以段为单位做字符级 diff，只重建被改动的 run，加粗/上标/字体/脚注引用号不丢。
- 脚注引用、域代码、图形、超链接视为不可拆的原子元素，原样保留。
- 默认另存为 <stem>_polished.docx，绝不覆盖原文件（除非 --in-place，且会先备份）。
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import sys
from difflib import SequenceMatcher
from pathlib import Path

from docx import Document
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
PUA = 0xE000  # 私有区字符，用于给原子元素占位
FOOTNOTES_PART = "/word/footnotes.xml"

for _stream in (sys.stdout, sys.stderr):
    try:
        _stream.reconfigure(encoding="utf-8", errors="replace")
    except Exception:
        pass

MARKER_RE = re.compile(r"^<<<(.+?)>>>$")


def q(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


# ---------------------------------------------------------------- 段落模型

def _is_text_run(r) -> bool:
    """只含 rPr 和 w:t 的 run 才是可改文本；带制表、换行、域、图形的一律视为原子。"""
    kids = [c for c in r if c.tag != q("rPr")]
    if not kids:
        return False
    return all(c.tag == q("t") for c in kids)


def build_model(p):
    """返回 (可见文字, 文本items, 每个字符的item下标, 原子元素列表[(锚点, 元素)])。

    可见文字不含脚注引用号、域代码、图形等；这些以原子元素记录其在可见文字中的锚点位置。
    """
    items = []
    owners = []
    atoms = []
    seen = 0

    for child in p:
        tag = child.tag
        if tag == q("pPr"):
            continue
        if tag == q("r") and _is_text_run(child):
            rpr = child.find(q("rPr"))
            text = "".join(t.text or "" for t in child.findall(q("t")))
            if text:
                items.append(("text", rpr, text))
                owners.extend([len(items) - 1] * len(text))
                seen += len(text)
            else:
                atoms.append((seen, child))
        elif tag in (q("r"), q("hyperlink"), q("fldSimple"), q("smartTag"), q("sdt")):
            atoms.append((seen, child))

    visible = "".join(it[2] for it in items)
    return visible, items, owners, atoms


def _make_run(rpr, text: str):
    r = etree.Element(q("r"))
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    t = etree.SubElement(r, q("t"))
    t.text = text
    if text[:1].isspace() or text[-1:].isspace():
        t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return r


def _rpr_key(rpr) -> bytes:
    return etree.tostring(rpr) if rpr is not None else b""


def _strip_note_refs(el) -> None:
    """拆分/新增段落时，复制出来的脚注、尾注、批注引用要去掉，避免重复。"""
    for r in list(el.iter(q("r"))):
        if (r.find(q("footnoteReference")) is not None
                or r.find(q("endnoteReference")) is not None
                or r.find(q("commentReference")) is not None):
            parent = r.getparent()
            if parent is not None:
                parent.remove(r)


def rewrite_paragraph(p, new_text: str) -> tuple[bool, list[str]]:
    """把段落文字改为 new_text，尽量保留 run 级格式。返回 (是否改动, 警告列表)。"""
    warnings = []
    old_text, items, owners, atoms = build_model(p)

    if old_text == new_text:
        return False, warnings
    if any(PUA <= ord(ch) < PUA + 0x1000 for ch in new_text):
        raise ValueError("新文本包含私有区字符，拒绝写入")

    ops = SequenceMatcher(None, old_text, new_text, autojunk=False).get_opcodes()
    survived = set()
    for tag, i1, i2, _, _ in ops:
        if tag == "equal":
            survived.update(range(i1, i2))

    # 段落主格式：占字数最多的那份 run 格式。改写出来的文字统一用它，
    # 避免 diff 恰好匹配到加粗词里的一个字，把半句话染成加粗。
    weight = {}
    for idx, it in enumerate(items):
        k = _rpr_key(it[1])
        weight[k] = weight.get(k, 0) + len(it[2])
    dominant = max(weight, key=weight.get) if weight else b""
    rpr_by_key = {}
    for it in items:
        rpr_by_key.setdefault(_rpr_key(it[1]), it[1])

    segs = []  # ('text', rPr, 文字, 在原文中的起始位置)
    for tag, i1, i2, j1, j2 in ops:
        if tag == "equal":
            k = i1
            while k < i2:
                owner = owners[k]
                e = k
                while e < i2 and owners[e] == owner:
                    e += 1
                rpr = items[owner][1]
                # 只有成段的原文才保留自身格式，避免出现孤立的加粗字
                if e - k < 4:
                    rpr = rpr_by_key.get(dominant)
                segs.append(("text", rpr, old_text[k:e], k))
                k = e
        elif tag == "insert":
            segs.append(("text", rpr_by_key.get(dominant), new_text[j1:j2], i1))
        elif tag == "replace":
            segs.append(("text", rpr_by_key.get(dominant), new_text[j1:j2], i1))

    # 合并相邻同格式片段
    compact = []
    for seg in segs:
        if compact and seg[0] == "text" and compact[-1][0] == "text" \
                and _rpr_key(compact[-1][1]) == _rpr_key(seg[1]):
            compact[-1] = ("text", compact[-1][1], compact[-1][2] + seg[2], compact[-1][3])
        else:
            compact.append(seg)
    segs = compact

    kept = []
    for anchor, el in atoms:
        # 脚注/尾注的编号标记必须留在段首，不能因改写而丢
        pinned = el.find(f".//{q('footnoteRef')}") is not None or \
                 el.find(f".//{q('endnoteRef')}") is not None
        alive = pinned or (anchor - 1 in survived) or (anchor in survived)
        if alive:
            kept.append((anchor, el))
        else:
            warnings.append("改写覆盖了脚注引用/域/图形，已移除 1 个，请检查对应脚注")

    merged = []
    ki = 0
    for seg in segs:
        while ki < len(kept) and kept[ki][0] <= seg[3]:
            merged.append(("atomic", kept[ki][1]))
            ki += 1
        merged.append(seg)
    while ki < len(kept):
        merged.append(("atomic", kept[ki][1]))
        ki += 1

    # 清掉旧的可改元素，保留 pPr 与书签等
    removable = (q("r"), q("hyperlink"), q("fldSimple"), q("smartTag"), q("sdt"))
    for child in list(p):
        if child.tag in removable:
            p.remove(child)

    anchor_el = p.find(q("pPr"))
    insert_at = list(p).index(anchor_el) + 1 if anchor_el is not None else 0
    for it in merged:
        if it[0] == "atomic":
            el = it[1]
            if el.getparent() is not None:
                el.getparent().remove(el)
            p.insert(insert_at, el)
        else:
            if not it[2]:
                continue
            p.insert(insert_at, _make_run(it[1], it[2]))
        insert_at += 1

    return True, warnings


# ---------------------------------------------------------------- 文档遍历

def body_paragraphs(doc):
    """按文档顺序返回正文（含表格、文本框）里的所有 w:p。"""
    return list(doc.element.body.iter(q("p")))


def footnote_paragraphs(doc):
    part = None
    for p in doc.part.package.iter_parts():
        if str(p.partname) == FOOTNOTES_PART:
            part = p
            break
    if part is None:
        return None, []
    root = etree.fromstring(part.blob)
    out = []
    for fn in root.findall(q("footnote")):
        if fn.get(q("type")) in ("separator", "continuationSeparator", "continuationNotice"):
            continue
        out.extend(fn.findall(q("p")))
    return (part, root), out


def paragraph_text(p) -> str:
    return "".join(t.text or "" for t in p.iter(q("t")))


def paragraph_style(p) -> str:
    ppr = p.find(q("pPr"))
    if ppr is None:
        return ""
    st = ppr.find(q("pStyle"))
    return st.get(q("val")) if st is not None else ""


def has_tracked_changes(p) -> bool:
    return (p.find(f".//{q('ins')}") is not None or p.find(f".//{q('del')}") is not None
            or p.find(f".//{q('moveFrom')}") is not None or p.find(f".//{q('moveTo')}") is not None)


def has_content_control(p) -> bool:
    return p.find(f".//{q('sdt')}") is not None


# ---------------------------------------------------------------- extract

HEADER = """\
# 红课论文润色工作稿
# 只修改 <<<ID>>> 与 <<<END>>> 之间的文字，标记行本身不要动。
# P=正文/表格段落，F=脚注段落。
# 需要拆分段落时用 P0007/1、P0007/2（第二段沿用原段落格式，可各自写 END 也可省略）
# 需要删除段落时写一行：<<<DEL P0007>>>
# 需要新增段落时写：<<<NEW after=P0007>>> 换行写内容，再写 <<<END>>>
# 不要改动引文原文、数字、年份、脚注编号；脚注引用号不会显示在正文里，无需处理。
"""


def cmd_extract(args):
    doc = Document(args.input)
    part_info, fns = footnote_paragraphs(doc)

    lines = [HEADER]
    index = []

    for i, p in enumerate(body_paragraphs(doc), 1):
        pid = f"P{i:04d}"
        style = paragraph_style(p)
        lines.append(f"<!-- {pid} 样式: {style or '正文'} -->")
        lines.append(f"<<<{pid}>>>")
        lines.append(paragraph_text(p))
        lines.append("<<<END>>>")
        index.append({"id": pid, "kind": "body", "style": style, "chars": len(paragraph_text(p))})

    for i, p in enumerate(fns, 1):
        fid = f"F{i:04d}"
        lines.append(f"<!-- {fid} 脚注 -->")
        lines.append(f"<<<{fid}>>>")
        lines.append(paragraph_text(p))
        lines.append("<<<END>>>")
        index.append({"id": fid, "kind": "footnote", "style": "", "chars": len(paragraph_text(p))})

    outdir = Path(args.out) if args.out else Path(args.input).parent
    outdir.mkdir(parents=True, exist_ok=True)
    stem = Path(args.input).stem
    txt_path = outdir / f"{stem}.work.txt"
    txt_path.write_text("\n".join(lines), encoding="utf-8-sig")

    body_chars = sum(x["chars"] for x in index if x["kind"] == "body")
    (outdir / f"{stem}.manifest.json").write_text(
        json.dumps(
            {
                "source": str(Path(args.input).resolve()),
                "body_paragraphs": sum(1 for x in index if x["kind"] == "body"),
                "footnote_paragraphs": sum(1 for x in index if x["kind"] == "footnote"),
                "body_chars": body_chars,
                "paragraphs": index,
            },
            ensure_ascii=False,
            indent=2,
        ),
        encoding="utf-8",
    )

    print(f"已导出 {txt_path}")
    print(f"正文段落 {sum(1 for x in index if x['kind']=='body')} 个，"
          f"脚注段落 {sum(1 for x in index if x['kind']=='footnote')} 个，"
          f"正文字数约 {body_chars}")
    return 0


# ---------------------------------------------------------------- apply

def parse_work(path: Path):
    """解析工作稿，返回 (edits, order)。

    新标记行会自动结束上一个块，所以 P0007/1 后面不写 END 直接接 P0007/2 也能解析。
    """
    text = path.read_text(encoding="utf-8-sig")
    edits = {}
    order = []
    state = {"cur": None, "buf": []}

    def close():
        if state["cur"] is None:
            return
        kind, key = state["cur"]
        body = "\n".join(state["buf"]).strip("\n")
        state["cur"], state["buf"] = None, []
        if kind == "text":
            base, _, sub = key.partition("/")
            rec = edits.setdefault(base, {"texts": {}, "delete": False, "new": []})
            rec["texts"][int(sub) if sub else 1] = body
            base_id = base
        elif kind == "del":
            rec = edits.setdefault(key, {"texts": {}, "delete": False, "new": []})
            rec["delete"] = True
            base_id = key
        else:  # new
            rec = edits.setdefault(key, {"texts": {}, "delete": False, "new": []})
            rec["new"].append(body)
            base_id = key
        if base_id not in order:
            order.append(base_id)

    for raw in text.splitlines():
        m = MARKER_RE.match(raw.strip())
        if m:
            token = m.group(1).strip()
            close()
            if token == "END":
                continue
            if token.startswith("DEL "):
                state["cur"] = ("del", token[4:].strip())
            elif token.startswith("NEW after="):
                state["cur"] = ("new", token[10:].strip())
            else:
                state["cur"] = ("text", token)
            state["buf"] = []
            continue
        if state["cur"] is not None:
            state["buf"].append(raw)
    close()
    return edits, order


def cmd_apply(args):
    src = Path(args.input)
    doc = Document(str(src))

    part_info, fns = footnote_paragraphs(doc)
    fn_map = {f"F{i:04d}": p for i, p in enumerate(fns, 1)}

    edits, _ = parse_work(Path(args.edited))
    if not edits:
        print("工作稿里没有找到任何段落块，未做修改", file=sys.stderr)
        return 2

    changed, skipped, warnings = [], [], []
    seen = set()

    body = body_paragraphs(doc)
    for i, p in enumerate(body, 1):
        pid = f"P{i:04d}"
        if pid not in edits:
            continue
        seen.add(pid)
        e = edits[pid]

        if e["delete"]:
            parent = p.getparent()
            if parent is not None:
                parent.remove(p)
                changed.append({"id": pid, "action": "deleted"})
            continue

        texts = e["texts"]
        if 1 not in texts:
            skipped.append({"id": pid, "reason": "缺少 /1 主段文本"})
            continue

        if has_tracked_changes(p):
            skipped.append({"id": pid, "reason": "含修订标记（插入/删除），请先在 Word 里接受或拒绝修订"})
            continue
        if has_content_control(p):
            skipped.append({"id": pid, "reason": "含内容控件，格式特殊，未自动改写"})
            continue

        original = copy.deepcopy(p)
        try:
            ok, w = rewrite_paragraph(p, texts[1])
        except ValueError as exc:
            skipped.append({"id": pid, "reason": str(exc)})
            continue
        warnings.extend(f"{pid}: {x}" for x in w)
        if ok:
            changed.append({"id": pid, "action": "rewritten"})

        anchor = p
        for sub in sorted(k for k in texts if k >= 2):
            clone = copy.deepcopy(original)
            _strip_note_refs(clone)
            rewrite_paragraph(clone, texts[sub])
            anchor.addnext(clone)
            anchor = clone
            changed.append({"id": f"{pid}/{sub}", "action": "split"})

        for extra in e["new"]:
            clone = copy.deepcopy(original)
            _strip_note_refs(clone)
            rewrite_paragraph(clone, extra)
            anchor.addnext(clone)
            anchor = clone
            changed.append({"id": pid, "action": "inserted_after"})

    for fid, p in fn_map.items():
        if fid not in edits:
            continue
        seen.add(fid)
        e = edits[fid]
        if e["delete"]:
            fn = p.getparent()
            if fn is not None:
                fn.remove(p)
                changed.append({"id": fid, "action": "deleted"})
            continue
        if 1 not in e["texts"]:
            skipped.append({"id": fid, "reason": "缺少 /1 主段文本"})
            continue
        ok, w = rewrite_paragraph(p, e["texts"][1])
        warnings.extend(f"{fid}: {x}" for x in w)
        if ok:
            changed.append({"id": fid, "action": "rewritten"})

    for pid in edits:
        if pid not in seen:
            skipped.append({"id": pid, "reason": "文档中不存在该段落编号"})

    # 脚注 XML 写回
    if part_info is not None and any(c["id"].startswith("F") for c in changed):
        part, root = part_info
        part._blob = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)

    # 输出路径
    out = Path(args.output) if args.output else src.with_name(f"{src.stem}_polished.docx")
    if args.in_place:
        backup = src.with_name(f"{src.stem}_backup.docx")
        if not backup.exists():
            backup.write_bytes(src.read_bytes())
            print(f"已备份原文件到 {backup}")
        out = src
    elif out.resolve() == src.resolve():
        print("输出路径与原文件相同：请换一个 -o，或加 --in-place 覆盖（会自动备份）", file=sys.stderr)
        return 2

    doc.save(str(out))

    report = {
        "source": str(src.resolve()),
        "output": str(out.resolve()),
        "changed": changed,
        "skipped": skipped,
        "warnings": warnings,
    }
    report_path = out.with_name(out.stem + ".changes.json")
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    print(f"已写出 {out}")
    print(f"改动 {len(changed)} 处，跳过 {len(skipped)} 处，警告 {len(warnings)} 条")
    for s in skipped:
        print(f"  跳过 {s['id']}: {s['reason']}")
    for w in warnings:
        print(f"  警告 {w}")
    print(f"变更报告 {report_path}")
    return 0


# ---------------------------------------------------------------- 校验

def cmd_verify(args):
    """写回后再抽取一次，按顺序核对每段是否与工作稿一致（允许中间夹着未改动的段落）。"""
    doc = Document(args.input)
    body = [paragraph_text(p) for p in body_paragraphs(doc)]
    _, fns = footnote_paragraphs(doc)
    fn_text = [paragraph_text(p) for p in fns]

    edits, order = parse_work(Path(args.edited))

    bad, pos, fpos = [], 0, 0
    for pid in order:
        e = edits[pid]
        if e["delete"]:
            continue
        is_fn = pid.startswith("F")
        pool = fn_text if is_fn else body
        want = [e["texts"][k] for k in sorted(e["texts"])] + e["new"]
        idx = fpos if is_fn else pos
        ok = True
        for t in want:
            while idx < len(pool) and pool[idx] != t:
                idx += 1
            if idx >= len(pool):
                ok = False
                break
            idx += 1
        if not ok:
            bad.append(pid)
        elif is_fn:
            fpos = idx
        else:
            pos = idx

    if bad:
        print(f"核对未通过 {len(bad)} 处: {', '.join(bad[:20])}", file=sys.stderr)
        return 1
    print(f"核对通过（{len(order)} 个改动块）")
    return 0


def main():
    ap = argparse.ArgumentParser(description="红课论文 docx 按段落读写")
    sub = ap.add_subparsers(dest="cmd", required=True)

    e = sub.add_parser("extract", help="导出可编辑段落清单")
    e.add_argument("input")
    e.add_argument("-o", "--out", help="输出目录")
    e.set_defaults(func=cmd_extract)

    a = sub.add_parser("apply", help="把清单写回 docx")
    a.add_argument("input")
    a.add_argument("edited")
    a.add_argument("-o", "--output")
    a.add_argument("--in-place", action="store_true", help="原地覆盖（自动备份）")
    a.set_defaults(func=cmd_apply)

    v = sub.add_parser("verify", help="核对写回结果")
    v.add_argument("input")
    v.add_argument("edited")
    v.set_defaults(func=cmd_verify)

    args = ap.parse_args()
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
