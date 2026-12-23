"""Find the errors that make Word say "unreadable content"."""
import posixpath

from lxml import etree

from .ooxml import NS, PPR_ORDER, RPR_ORDER, TBLPR_ORDER, W, Package, local, parse_xml


def problems(path):
    out = []
    pkg = Package(path)
    trees = {}
    for name, data in pkg.files.items():
        if name.endswith((".xml", ".rels")):
            try:
                trees[name] = parse_xml(data)
            except etree.XMLSyntaxError as e:
                out.append(f"{name}: broken XML: {e}")
    for name, tree in trees.items():
        if name.endswith(".rels"):
            folder = posixpath.dirname(posixpath.dirname(name))
            for r in tree:
                target = r.get("Target", "")
                full = target[1:] if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
                if r.get("TargetMode") != "External" and not target.startswith("#") and full not in pkg.files:
                    out.append(f"{name}: {r.get('Id')} points to a missing file: {target}")
        for tag, order in (("pPr", PPR_ORDER), ("rPr", RPR_ORDER), ("tblPr", TBLPR_ORDER)):
            bad = 0
            for e in tree.iter(W + tag):
                idx = [order.index(local(k)) for k in e if local(k) in order]
                bad += idx != sorted(set(idx))
            if bad:
                out.append(f"{name}: {bad} <w:{tag}> with settings in the wrong order or double")
        bad = sum(1 for tc in tree.iter(W + "tc") if len(tc) == 0 or tc[-1].tag not in (W + "p", W + "sdt"))
        if bad:
            out.append(f"{name}: {bad} table cells that do not end with a paragraph")
    if "word/styles.xml" in trees:
        for s in trees["word/styles.xml"].findall("w:style", NS):
            if s.find(W + "name") is None:
                out.append(f"word/styles.xml: style {s.get(W + 'styleId')} has no name")
    return out
