"""Deterministic SVG composition, source edits and geometry verification."""

import sys

sys.dont_write_bytecode = True
from common import *
from collections import Counter, defaultdict
import math, unicodedata, heapq, itertools, copy

STYLE = read(HERE.parent / "resources" / "schematic_styles.json")
GRAM = STYLE["relations"]
INK = STYLE["ink"]
VISIBLE = {
    "path",
    "polygon",
    "polyline",
    "rect",
    "circle",
    "ellipse",
    "line",
    "text",
    "image",
    "use",
    "tspan",
}
MAY = re.compile(
    r"\b(may|might|could|possible|putative|unknown|uncertain|unconfirmed|hypothes\w*|correlat\w*|associat\w*|suggest\w*|proposed|not established)\b|推测|可能|未知|不确定|相关|尚未|假设",
    re.I,
)
VERBS = {
    "activate": r"activat\w*|stimulat\w*|激活|促进",
    "inhibit": r"inhibit\w*|suppress\w*|repress\w*|抑制",
    "feedback": r"feed[s ]*back|反馈",
    "bind": r"bind\w*|结合",
    "flow": r"feed[s]?|flows? to|→|流向",
    "causal": r"causes?|导致",
}


def clean(s):
    return re.sub(r"\s+", " ", str(s)).strip()


def text_width(t, size):
    def units(c):
        if unicodedata.east_asian_width(c) in "WF":
            return 1.04
        if c in "ilI|!.,:; '":
            return 0.31
        if c in "wmMW%@":
            return 0.91
        return 0.71 if c.isupper() else 0.57

    return round(sum(map(units, t)) * size, 2)


def contains(q, label):
    return bool(
        re.search(
            (r"(?<![A-Za-z0-9])" if re.match(r"[A-Za-z0-9]", label) else "")
            + re.escape(label)
            + (r"(?![A-Za-z0-9])" if re.search(r"[A-Za-z0-9]$", label) else ""),
            q,
        )
    )


def check_label(db, src, label, loc):
    recs = resolve(db, src, loc)
    quote = clean(" ".join(r["quote"] for r in recs))
    if label and (
        contains(quote, clean(label))
        or any(clean(label) == clean(str(v)) for a in recs for row in a.get("values", []) for v in row)
    ):
        return
    if label and re.fullmatch(r"[-+−]?\d+(\.\d+)?\s*[^0-9\s]+", label):
        n, u = re.match(r"([-+−]?\d+(?:\.\d+)?)\s*(.+)", label).groups()
        if any(
            n in row and any(contains(h, u) for h in a["headers"])
            for a in recs
            for row in a.get("values", [])
        ):
            return
    fail(
        "evidence",
        loc,
        f"Copy {label!r} exactly (case and units) from the cited text/cell or correct src. Evidence: {quote[:125]}",
    )


def relation_check(db, e, items):
    a, b = e["from"], e["to"]
    x, y = items[a]["label"], items[b]["label"]
    k = e["type"]
    qs = [clean(r["quote"]) for r in resolve(db, e["src"], e["id"])]
    parts = [
        p for q in qs for p in re.split(r"[。；;!?]|(?<!\d)\.\s+", q) if contains(p, x) and contains(p, y)
    ]
    if not parts and not (any(contains(q, x) for q in qs) and any(contains(q, y) for q in qs)):
        if not e.get("basis"):
            fail(
                "evidence",
                e["id"],
                'Cite the relation and both endpoints; for a nonverbatim inference provide "basis" and use putative.',
            )
        if k not in ("putative", "unknown"):
            fail("semantics", e["id"], 'Use "type":"putative" or cite direct support for both endpoints.')
    if k in ("putative", "unknown"):
        return
    for p in parts:
        for a1, b1, reverse in ((x, y, False), (y, x, True)):
            match = re.search(re.escape(a1) + r"(.{1,55}?)" + re.escape(b1), p)
            if not match:
                continue
            mid = match[1].strip()
            if (
                MAY.search(mid)
                or re.search(r"\b(?:not|never)\b|未证实", mid, re.I)
                or (MAY.search(p) and p.count(",") < 2 and len(parts) == 1)
            ):
                fail("semantics", e["id"], 'Uncertain evidence. Use "type":"putative" or "unknown".')
            for kind, rx in VERBS.items():
                if re.fullmatch(
                    r"(?:(?:is|was|directly|positively|negatively)\s+)*(?:" + rx + r")(?: by)?", mid, re.I
                ):
                    rev = reverse != mid.lower().endswith(" by")
                    if (rev and k not in ("bind", "complex", "parallel")) or (
                        kind != k and not (k == "feedback" and kind in ("activate", "inhibit"))
                    ):
                        fail(
                            "semantics",
                            e["id"],
                            f"Check direction and type against {p[:120]!r}. Expected {kind}.",
                        )
    for r in resolve(db, e["src"]):
        for row in r.get("values", []):
            if x in row and y in row:
                if any(MAY.search(v) for v in row):
                    fail("semantics", e["id"], 'Use "type":"unknown" for uncertain table rows.')
                for v in row:
                    if v in GRAM and v != k:
                        fail("semantics", e["id"], f"Table states {v}; copy the relation type.")
                if any(
                    h.lower() in ("from", "source", "upstream") and val == y
                    for h, val in zip(r["headers"], row)
                ) and k not in ("parallel", "bind", "complex"):
                    fail("semantics", e["id"], "Swap from/to to match the source column.")


def normalize(spec, db):
    s = copy.deepcopy(spec)
    items = {}
    groups = []
    nodes = []
    edges = []
    for kind, out in [("groups", groups), ("nodes", nodes)]:
        for j, a in enumerate(s.get(kind, [])):
            key = str(a.get("id", ""))
            if not key or key in items:
                fail("spec", f"{kind}[{j}]", 'Use a unique "id".')
            a["id"] = key
            a["group"] = str(a.get("group") or a.get("parent") or "")
            a["src"] = refs(a.get("src"))
            bound = [a.get(f + "_cell") for f in ("label", "category", "value") if a.get(f + "_cell")]
            by_sheet = defaultdict(set)
            for keyref in bound:
                mat = re.fullmatch(r"(S\d+)![a-zA-Z]+(\d+)", keyref)
                if mat:
                    by_sheet[mat[1]].add(int(mat[2]))
            if any(len(rows) > 1 for rows in by_sheet.values()) and not a.get("binding_note"):
                fail(
                    "evidence",
                    key,
                    "Use cells in one record row or document transposed/joined data in binding_note.",
                )
            for field in ("label", "category", "value", "unit"):
                ref = a.get(field + "_cell")
                if ref:
                    a[field] = cell(db, ref)
                    a["src"] += refs(ref)
                a[field] = clean(a.get(field, ""))
                if field == "label" or a[field]:
                    check_label(db, [ref] if ref else a["src"], a[field], key + "." + field)
            a["src"] = refs(a["src"])
            if a["value"] and a["label"] and not bound:
                records = resolve(db, a["src"], key)
                pairs = [
                    row
                    for rec in records
                    for row in rec.get("values", [])
                    if a["label"] in row and len(row) > 1
                ]
                if (
                    pairs
                    and not any(a["value"] in row for row in pairs)
                    and not any("values" not in r and contains(r["quote"], a["value"]) for r in records)
                ):
                    fail(
                        "evidence",
                        key + ".value",
                        "Use the value on the same row as the label, or bind each physical cell explicitly.",
                    )
            a["kind"] = "group" if kind == "groups" else "node"
            a["note"] = " ".join(v for v in [a["value"], a["unit"]] if v)
            out.append(a)
            items[key] = a
    if not nodes:
        fail("spec", "nodes", 'Provide nodes with "id","label","src".')
    relations = s.get("edges", s.get("relations", []))
    for j, e in enumerate(relations):
        k = e.get("type", "flow")
        k = {
            "upstream_downstream": "flow",
            "activation": "activate",
            "inhibition": "inhibit",
            "binding": "bind",
            "correlation": "unknown",
            "association": "unknown",
            "causation": "causal",
        }.get(k, k)
        if e.get("certainty") in ("unknown", "putative", "uncertain", "hypothetical", "low"):
            k = "unknown" if k == "unknown" else "putative"
        e.update(
            type=k,
            id=str(e.get("id", f"edge-{j + 1}")),
            src=refs(e.get("src")),
            label=clean(e.get("label", "")),
        )
        if e["id"] in items or any(x["id"] == e["id"] for x in edges):
            fail("spec", e["id"], "Use a unique edge id.")
        if k not in GRAM:
            fail("semantics", e["id"], "Choose " + " / ".join(GRAM))
        a, b = str(e.get("from")), str(e.get("to"))
        if a not in items or b not in items:
            fail("topology", e["id"], "from/to must name existing node IDs.")
        e.update({"from": a, "to": b})
        if e["label"]:
            try:
                check_label(db, e["src"], e["label"], e["id"] + ".label")
            except Problem:
                fail(
                    "evidence",
                    e["id"] + ".label",
                    "Remove the optional edge label. The relation glyph and legend are automatic. Use only a verbatim short phrase if required.",
                )
        relation_check(db, e, items)
        if k == "contain":
            if items[a]["kind"] != "group" or items[b]["group"] not in ("", a):
                fail("topology", e["id"], "Use a group as container and one matching parent.")
            items[b]["group"] = a
        elif k == "parallel":
            if items[a]["group"] != items[b]["group"]:
                fail("topology", e["id"], "Align siblings in the same group.")
        elif any(items[t]["kind"] != "node" for t in (a, b)):
            fail("topology", e["id"], "Link nodes inside groups, not enclosing frames.")
        edges.append(e)
    children = defaultdict(list)
    for key, a in items.items():
        parent = a["group"]
        visited = {key}
        while parent:
            if parent in visited or parent not in items or items[parent]["kind"] != "group":
                fail("topology", key, "Fix unknown/cyclic parent group.")
            visited.add(parent)
            parent = items[parent]["group"]
        children[a["group"]].append(key)
    for g in groups:
        if not children[g["id"]]:
            fail("topology", g["id"], "Assign at least one node to this group.")
    if s.get("palette") and (
        not isinstance(s["palette"], list)
        or not all(re.fullmatch(r"#[0-9A-Fa-f]{6}", c) for c in s["palette"])
    ):
        fail("spec", "palette", 'Use a hex array such as ["#0072B2","#D55E00"].')
    if s.get("title"):
        check_label(db, s.get("title_src"), s["title"], "title")
    return s, items, groups, nodes, edges, children


def box(x, y, w, h):
    return (x, y, x + w, y + h)


def pad(r, d):
    return r[0] - d, r[1] - d, r[2] + d, r[3] + d


def overlap(a, b):
    return max(0, min(a[2], b[2]) - max(a[0], b[0])) * max(0, min(a[3], b[3]) - max(a[1], b[1]))


def inside(a, b):
    return a[0] >= b[0] and a[1] >= b[1] and a[2] <= b[2] and a[3] <= b[3]


def center(r):
    return ((r[0] + r[2]) / 2, (r[1] + r[3]) / 2)


def extent(a, b):
    return min(a[0], b[0]), min(a[1], b[1]), max(a[0], b[0]), max(a[1], b[1])


def cross(a, b, r):
    q = extent(a, b)
    return q[0] < r[2] and q[2] > r[0] and q[1] < r[3] and q[3] > r[1]


def wrap(t, limit=188):
    lines = []
    line = ""
    for piece in re.findall(r"[\u3400-\u9fff]|[^\s\u3400-\u9fff]+\s*|\s+", t):
        if line and text_width(line + piece, 17) > limit:
            lines.append(line.strip())
            line = ""
        line += piece
    return lines + [line.strip()]


def layout(items, groups, nodes, edges, children, s):
    for a in nodes:
        a["lines"] = wrap(a["label"])
        w = max([text_width(t, 17) for t in a["lines"]] + [text_width(a["note"], 15)])
        a["size"] = (max(128, math.ceil(w) + 54), 58 + 21 * (len(a["lines"]) - 1) + 16 * bool(a["note"]))
    for e in edges:
        if e["type"] == "parallel":
            a, b = items[e["from"]], items[e["to"]]
            if "row" not in a and "row" not in b and "col" not in a and "col" not in b:
                a["row"] = b["row"] = 0

    def pack(k):
        kids = children[k]
        cols = int((items[k] if k else s).get("cols", min(4, len(kids)))) or 1
        slots = {}
        widths = defaultdict(int)
        heights = defaultdict(int)
        for j, key in enumerate(kids):
            a = items[key]
            if a["kind"] == "group":
                pack(key)
            row = int(a.get("row", j // cols))
            c = int(a.get("col", j % cols))
            while (row, c) in slots:
                c += 1
            slots[row, c] = a
            w, h = a["size"]
            widths[c] = max(w, widths[c])
            heights[row] = max(h, heights[row])

        def starts(lengths, start, gap):
            coords = {}
            for i in sorted(lengths):
                coords[i] = start
                start += lengths[i] + gap
            return coords, start - gap

        gx, gy = (30, 56) if k else (0, 0)
        gap = 76 if any(items[t]["kind"] == "node" for t in kids) else 38
        xs, w = starts(widths, gx, gap)
        ys, h = starts(heights, gy, 58)
        for (r, c), a in slots.items():
            u, v = a["size"]
            a["offset"] = (xs[c] + (widths[c] - u) / 2, ys[r] + (heights[r] - v) / 2)
        if k:
            returns = any(
                e["from"] in kids
                and e["to"] in kids
                and e["type"] not in ("contain", "parallel")
                and (
                    kids.index(e["from"]) >= kids.index(e["to"])
                    or abs(kids.index(e["from"]) - kids.index(e["to"])) > 1
                )
                for e in edges
            )
            items[k]["size"] = (
                max(w + gx, math.ceil(text_width(items[k]["label"], 16)) + 52),
                h + (55 if returns else 30),
            )
        return w, h

    w, h = pack("")

    def place(k, x, y):
        for child in children[k]:
            a = items[child]
            dx, dy = a["offset"]
            a["box"] = box(x + dx, y + dy, *a["size"])
            if a["kind"] == "group":
                place(child, x + dx, y + dy)

    top = 85 if s.get("title") else 40
    place("", 44, top)
    cross_return = any(
        items[e["from"]]["group"] != items[e["to"]]["group"]
        and abs(center(items[e["from"]]["box"])[1] - center(items[e["to"]]["box"])[1]) < 5
        and abs(center(items[e["from"]]["box"])[0] - center(items[e["to"]]["box"])[0]) > 300
        for e in edges
        if e["type"] not in ("contain", "parallel")
    )
    return w + 88, h + top + (66 if cross_return else 44)


def simplify(points):
    ans = []
    for p in points:
        if ans and p == ans[-1]:
            continue
        if len(ans) >= 2 and (ans[-2][0] == ans[-1][0] == p[0] or ans[-2][1] == ans[-1][1] == p[1]):
            ans.pop()
        ans.append(p)
    return ans


def route(edges, items, nodes, groups, W, H):
    # Ports meet straight segments of the rounded node border. Bend and reuse penalties
    # are evaluated over orthogonal visibility lanes around inflated obstacles.
    obstacles = [pad(a["box"], 9) for a in nodes]
    obstacles += [
        box(g["box"][0] + 4, g["box"][1] + 3, text_width(g["label"], 16) + 32, 34) for g in groups
    ]
    used = Counter()
    traces = []
    badges = []

    def clear(p, q):
        return not any(cross(p, q, r) for r in obstacles)

    def port(r, d, index):
        x, y = center(r)
        l, t, u, b = r
        offset = [0, -14, 14, -23, 23][index % 5]
        if d in "NS":
            return (x + offset, t if d == "N" else b)
        return (l if d == "W" else u, y + offset)

    delta = {"N": (0, -1), "S": (0, 1), "W": (-1, 0), "E": (1, 0)}

    def step(p, d, distance=19):
        return tuple(a + distance * b for a, b in zip(p, delta[d]))

    def cost(p, q):
        l = abs(p[0] - q[0]) + abs(p[1] - q[1])
        for a, b in traces:
            if cross(p, q, pad(extent(a, b), 3)):
                l += 92 if (a[0] == b[0]) == (p[0] == q[0]) else 19
        return l

    def search(start, end):
        xs = {start[0], end[0], 18, W - 18, (start[0] + end[0]) / 2}
        ys = {start[1], end[1], H - 18, 46 if H > 90 else 18, (start[1] + end[1]) / 2}
        for x, y, u, v in obstacles:
            xs.update([x - 4, u + 4])
            ys.update([y - 4, v + 4])
        xs = sorted(xs)
        ys = sorted(ys)
        q = [(0, 0, start, 2, [])]
        seen = set()
        while q:
            _, score, p, d, prev = heapq.heappop(q)
            if p == end:
                return score, simplify(prev + [p])
            if (p, d) in seen:
                continue
            seen.add((p, d))
            for axis, seq in enumerate((xs, ys)):
                j = seq.index(p[axis])
                for n in (j + 1, j - 1):
                    if 0 <= n < len(seq):
                        v = (seq[n], p[1]) if axis == 0 else (p[0], seq[n])
                        if (v, axis) in seen or not clear(p, v):
                            continue
                        val = score + cost(p, v) + (34 if d != 2 and d != axis else 0)
                        heapq.heappush(
                            q, (val + abs(v[0] - end[0]) + abs(v[1] - end[1]), val, v, axis, prev + [p])
                        )
        return None

    for e in edges:
        if e["type"] in ("parallel", "contain"):
            continue
        a, b = e["from"], e["to"]
        r, t = items[a]["box"], items[b]["box"]
        x, y = center(r)
        u, v = center(t)
        h, k = ("E", "W") if u > x else ("W", "E")
        j, l = ("S", "N") if v > y else ("N", "S")
        pref = [(h, k), (j, l)] if abs(u - x) >= abs(v - y) else [(j, l), (h, k)]
        distant = abs(u - x) > max(r[2] - r[0], t[2] - t[0]) + 145
        if e["type"] == "feedback" or (distant and abs(y - v) < 5):
            pref = [("S", "S"), ("N", "N")] + pref
        options = []
        for idx, (d, f) in enumerate(dict.fromkeys(pref + list(itertools.product("ENSW", repeat=2)))):
            if (a == b and d == f) or used[a, d] >= 5 or used[b, f] >= 5:
                continue
            p = port(r, d, used[a, d])
            q = port(t, f, used[b, f])
            distance = (
                37
                if d == f == "S"
                and items[a]["group"] == items[b]["group"]
                and abs(y - v) < 5
                and items[a]["group"]
                else 19
            )
            if d == f == "S" and distant and abs(y - v) < 5 and items[a]["group"] != items[b]["group"]:
                distance = min(65, H - 15 - max(p[1], q[1]))
            ps, qs = step(p, d, distance), step(q, f, distance)
            if any(cross(p, ps, ob) for ob in obstacles if ob != pad(r, 9)) or any(
                cross(q, qs, ob) for ob in obstacles if ob != pad(t, 9)
            ):
                continue
            if not clear(ps, ps) or not clear(qs, qs):
                continue
            penalty = idx * 8 + 55 * (used[a, d] + used[b, f])
            if options and penalty + abs(ps[0] - qs[0]) + abs(ps[1] - qs[1]) >= min(options)[0]:
                continue
            if (ps[0] == qs[0] or ps[1] == qs[1]) and clear(ps, qs):
                result = (cost(ps, qs), [ps, qs])
            else:
                result = search(ps, qs)
            if result:
                score, path = result
                pts = simplify([p] + path + [q])
                if len(pts) < 2:
                    continue
                if any(not clear(m, n) for m, n in zip(path, path[1:])):
                    continue
                if any(
                    cross(m, n, ob)
                    for m, n in zip(pts, pts[1:])
                    for ob in [pad(z["box"], -1) for z in nodes]
                ):
                    continue
                options.append((score + penalty + 26 * (len(pts) - 2), d, f, pts))
        if not options:
            fail("overlap", e["id"], "Free a lane by moving a sibling to another row or col.")
        _, d, f, pts = min(options)
        used[a, d] += 1
        used[b, f] += 1
        e.update(ports=[d, f], points=pts)
        segments = list(zip(pts, pts[1:]))
        traces.extend(segments)
        note = ("? " if e["type"] in ("unknown", "putative") else "") + e.get("label", "")
        if note.strip():
            note = note.strip()
            width = text_width(note, 15) + 12
            places = []
            for m, n in segments:
                dx, dy = n[0] - m[0], n[1] - m[1]
                for f1 in (0.5, 0.36, 0.64):
                    for ox, oy in (
                        [(0, -16), (0, 16)] if dx else [(width / 2 + 6, 0), (-width / 2 - 6, 0)]
                    ):
                        cx, cy = m[0] + f1 * dx + ox, m[1] + f1 * dy + oy
                        bb = box(cx - width / 2, cy - 10, width, 20)
                        if (
                            inside(bb, (1, 1, W - 1, H - 1))
                            and not any(overlap(bb, r1) for r1 in obstacles + badges)
                            and not any(cross(p1, p2, bb) for p1, p2 in traces)
                        ):
                            border = any(
                                overlap(bb, pad(g["box"], 2)) and not inside(bb, pad(g["box"], -2))
                                for g in groups
                            )
                            places.append(
                                (10000 * int(border) - abs(dx) - abs(dy), len(places), cx, cy, bb)
                            )
            if not places:
                fail("overlap", e["id"], "Shorten optional edge label or put target on another row.")
            _, _, cx, cy, bb = min(places)
            e["badge"] = (cx, cy, note)
            badges.append(bb)
            obstacles.append(bb)


def fmt(v):
    return ("%0.3f" % v).rstrip("0").rstrip(".") if isinstance(v, float) else str(v)


def coords(pts):
    return " ".join(fmt(x) + "," + fmt(y) for x, y in pts)


def element_id(role, key):
    return role + "-" + sha(str(key).encode())[:14]


def attrs(role, key, src, entity="", relation="", certainty="stated", group="", **extra):
    return {
        "id": element_id(role, key),
        "data-role": role,
        "data-src": " ".join(refs(src)),
        "data-entity": entity,
        "data-relation": relation,
        "data-certainty": certainty,
        "data-group": group,
        **{"data-" + k.replace("_", "-"): str(v) for k, v in extra.items()},
    }


def draw(spec, db):
    s, items, groups, nodes, edges, children = normalize(spec, db)
    W, H = layout(items, groups, nodes, edges, children, s)
    if s.get("title"):
        W = max(W, text_width(s["title"], 21) + 88)
    W = max(345, W)
    route(edges, items, nodes, groups, W, H)
    palette = s.get("palette") or STYLE["palette"]
    cats = list(dict.fromkeys(a["category"] for a in nodes if a["category"]))
    categories = {name: (i, palette[i % len(palette)]) for i, name in enumerate(cats)}
    zh = s.get("language", "").startswith("zh") or (
        "language" not in s and re.search(r"[\u3400-\u9fff]", "".join(a["label"] for a in items.values()))
    )
    font = s.get("font") or (db["environment"]["cjk"] if zh else None) or db["environment"]["latin"]
    entries = []
    for name in cats:
        entries.append(("category", name, name, refs([a["src"] for a in nodes if a["category"] == name])))
    for kind in dict.fromkeys(e["type"] for e in edges):
        entries.append(
            (
                "relation",
                kind,
                GRAM[kind][int(bool(zh))],
                refs([e["src"] for e in edges if e["type"] == kind]),
            )
        )
    x = 34
    y = H + 31
    legend = []
    for kind, key, label, src in entries:
        width = text_width(label, 15) + (52 if kind == "category" else 86)
        if x + width > W - 10 and x > 34:
            x = 34
            y += 34
        W = max(W, x + width + 12)
        legend.append((x, y, kind, key, label, src))
        x += width
    height = y + 27 if legend else H
    preset = STYLE["presets"].get(s.get("preset"), STYLE["presets"]["journal"])
    mm = float(s.get("width_mm", preset["width_mm"]))
    if not 20 <= mm <= 2000:
        fail("spec", "width_mm", "Choose a physical width between 20 and 2000 mm.")
    root = ET.Element(
        "{" + NS + "}svg",
        {
            "width": fmt(mm) + "mm",
            "height": fmt(mm * height / W) + "mm",
            "viewBox": f"0 0 {fmt(W)} {fmt(height)}",
            "font-family": font,
            "version": "1.1",
        },
    )
    layers = {
        key: ET.SubElement(root, "g", id="layer-" + key)
        for key in ["groups", "edges", "nodes", "labels", "legend"]
    }

    def add(parent, kind, meta, **kw):
        params = {k.replace("_", "-"): fmt(v) for k, v in kw.items() if v is not None}
        return ET.SubElement(
            layers[parent] if isinstance(parent, str) else parent, kind, {**meta, **params}
        )

    def text(parent, t, x, y, size, meta, anchor="middle", bold=False, fill=INK):
        obj = add(
            parent,
            "text",
            meta,
            x=x,
            y=y + size * 0.335,
            font_size=size,
            font_family=font,
            font_weight="bold" if bold else "normal",
            text_anchor=anchor,
            fill=fill,
        )
        obj.text = t

    def child(meta, part):
        return {**meta, "data-owner": meta["id"], "id": element_id(part, meta["id"]), "data-role": part}

    def symbol(parent, cx, cy, category, meta):
        i, color = categories[category]
        z = 7
        sym = child(meta, "symbol")
        sym.update({"data-category": category, "data-shape": str(i)})
        if i % 8 == 0:
            add(parent, "circle", sym, cx=cx, cy=cy, r=z, fill=color)
        elif i % 8 == 1:
            add(parent, "rect", sym, x=cx - z, y=cy - z, width=14, height=14, fill=color)
        elif i % 8 == 2:
            add(
                parent,
                "polygon",
                sym,
                points=coords([(cx, cy - 8), (cx - 8, cy + 7), (cx + 8, cy + 7)]),
                fill=color,
            )
        elif i % 8 == 3:
            add(
                parent,
                "polygon",
                sym,
                points=coords([(cx, cy - 9), (cx - 8, cy), (cx, cy + 9), (cx + 8, cy)]),
                fill=color,
            )
        elif i % 8 == 4:
            add(parent, "circle", sym, cx=cx, cy=cy, r=6, stroke=color, stroke_width=3, fill="none")
        elif i % 8 == 5:
            add(
                parent,
                "rect",
                sym,
                x=cx - z,
                y=cy - z,
                width=14,
                height=14,
                stroke=color,
                stroke_width=3,
                fill="none",
            )
        else:
            pts = [
                (
                    cx + math.cos(j * math.pi / 6) * (9 if j % 2 == 0 else (4 if i % 8 == 6 else 8)),
                    cy + math.sin(j * math.pi / 6) * (9 if j % 2 == 0 else (4 if i % 8 == 6 else 8)),
                )
                for j in range(12)
            ]
            add(parent, "polygon", sym, points=coords(pts), fill=color, stroke=INK, stroke_width=0.7)

    def link(parent, pts, kind, m):
        _, _, color, end = GRAM[kind]
        p = add(
            parent,
            "polyline",
            m,
            points=coords(pts),
            fill="none",
            stroke=color,
            stroke_width=2.6,
            stroke_linejoin="round",
            stroke_dasharray="7 5" if kind in ("putative", "unknown") else None,
        )
        p.set("data-endpoint", end)

        def tip(a, b, name):
            dx, dy = b[0] - a[0], b[1] - a[1]
            length = math.hypot(dx, dy)
            u, v = dx / length, dy / length

            def xy(i, j):
                return (b[0] - i * u + j * v, b[1] - i * v - j * u)

            def line(part, points, width=2.8):
                add(
                    parent,
                    "polyline",
                    child(m, part),
                    points=coords(points),
                    fill="none",
                    stroke=color,
                    stroke_width=width,
                )

            if end == "bar":
                add(
                    parent,
                    "polyline",
                    child(m, "clearance"),
                    points=coords([xy(-0.5, 0), xy(5, 0)]),
                    fill="none",
                    stroke="white",
                    stroke_width=3.2,
                )
                line(name, [xy(5, -10), xy(5, 10)], 4)
            elif end == "none":
                add(
                    parent,
                    "circle",
                    child(m, name),
                    cx=xy(4, 0)[0],
                    cy=xy(4, 0)[1],
                    r=3.5,
                    fill="white",
                    stroke=color,
                    stroke_width=2,
                )
            elif end == "squares":
                add(
                    parent,
                    "rect",
                    child(m, name),
                    x=xy(4, 0)[0] - 4,
                    y=xy(4, 0)[1] - 4,
                    width=8,
                    height=8,
                    fill=color,
                )
            elif end == "open":
                line(name, [xy(11, 6), b, xy(11, -6)])
            else:
                add(
                    parent,
                    "polygon",
                    child(m, name),
                    points=coords([b, xy(12, 6), xy(12, -6)]),
                    fill=color,
                )
                if end == "double":
                    line("boost", [xy(19, 6), xy(12, 0), xy(19, -6)], 2.4)
                if end == "loop":
                    add(
                        parent,
                        "circle",
                        child(m, "ring"),
                        cx=xy(19, 0)[0],
                        cy=xy(19, 0)[1],
                        r=4,
                        stroke=color,
                        stroke_width=2,
                        fill="white",
                    )
                if end == "diamond":
                    add(
                        parent,
                        "polygon",
                        child(m, "cause"),
                        points=coords([xy(13, 0), xy(19, 5), xy(25, 0), xy(19, -5)]),
                        fill=color,
                    )

        tip(pts[-2], pts[-1], "head")
        if end in ("both", "squares", "none"):
            tip(pts[1], pts[0], "tail")

    if s.get("title"):
        text("labels", s["title"], 44, 31, 21, attrs("title", "heading", s["title_src"]), "start", True)

    def frame(k, depth):
        for key in children[k]:
            g = items[key]
            if g["kind"] != "group":
                continue
            x, y, u, v = g["box"]
            m = attrs("group", key, g["src"], key, "contain", group=k)
            add(
                "groups",
                "rect",
                m,
                x=x,
                y=y,
                width=u - x,
                height=v - y,
                rx=14,
                fill=["#F1F6FA", "#FFFFFF", "#F5F8F6"][depth % 3],
                stroke="#91A9BA",
                stroke_width=1.4,
            )
            text(
                "labels",
                g["label"],
                x + 16,
                y + 21,
                16,
                child(m, "group-label"),
                "start",
                True,
                "#345368",
            )
            frame(key, depth + 1)

    frame("", 0)
    for a in nodes:
        x, y, u, v = a["box"]
        cx, cy = center(a["box"])
        key = a["id"]
        cat = a["category"]
        m = attrs("node", key, a["src"], key, group=a["group"], category=cat)
        color = categories[cat][1] if cat else "#316182"
        add(
            "nodes",
            "rect",
            m,
            x=x,
            y=y,
            width=u - x,
            height=v - y,
            rx=9,
            stroke=color,
            stroke_width=2,
            fill="#FFFFFF",
        )
        if cat:
            symbol("nodes", x + 18, cy, cat, m)
            cx += 10
        pos = cy - 10.5 * (len(a["lines"]) - 1) - (10 if a["note"] else 0)
        for j, t in enumerate(a["lines"]):
            text("labels", t, cx, pos + 21 * j, 17, child(m, "label-" + str(j)), bold=True)
        if a["note"]:
            text(
                "labels", a["note"], cx, pos + 21 * len(a["lines"]), 15, child(m, "value"), fill="#364D5B"
            )
    for e in edges:
        k = e["type"]
        a, b = e["from"], e["to"]
        m = attrs(
            "edge",
            e["id"],
            e["src"],
            a + " " + b,
            k,
            "uncertain" if k in ("putative", "unknown") else "stated",
            items[a]["group"],
            edge=e["id"],
            source=a,
            target=b,
            ports=" ".join(e.get("ports", [])),
        )
        if k in ("parallel", "contain"):
            add("groups", "g", m)
        else:
            link("edges", e["points"], k, m)
            if "badge" in e:
                x, y, label = e["badge"]
                text("labels", label, x, y, 15, child(m, "edge-label"), bold=True, fill=GRAM[k][2])
    if legend:
        src = refs([e[-1] for e in legend])
        add(
            "legend",
            "line",
            attrs("separator", "legend", src),
            x1=30,
            y1=H,
            x2=W - 30,
            y2=H,
            stroke="#B6C9D5",
            stroke_width=1.2,
        )
    for x, y, kind, key, label, src in legend:
        m = attrs(
            "legend",
            kind + key,
            src,
            relation=key if kind == "relation" else "",
            category=key if kind == "category" else "",
            certainty="uncertain" if key in ("putative", "unknown") else "stated",
        )
        g = add("legend", "g", m)
        if kind == "category":
            symbol(g, x + 8, y, key, m)
            x += 25
        else:
            if key in ("contain", "parallel"):
                for j in range(2):
                    nested = key == "contain"
                    add(
                        g,
                        "rect",
                        child(m, "sample" + str(j)),
                        x=x + j * (10 if nested else 21),
                        y=y - 9 + (5 if nested and j else 0),
                        width=(40 - 20 * j) if nested else 16,
                        height=(18 - 10 * j) if nested else 18,
                        rx=2,
                        stroke=GRAM[key][2],
                        fill="none",
                        stroke_width=1.7,
                    )
            else:
                link(g, [(x, y), (x + 41, y)], key, child(m, "sample"))
                if key in ("putative", "unknown"):
                    text(g, "?", x + 51, y, 15, child(m, "question"), bold=True)
            x += 62
        text(g, label, x, y, 15, child(m, "legend-label"), "start")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True), dict(
        nodes=nodes,
        groups=groups,
        edges=edges,
        legend=[entry[1:3] for entry in entries],
        categories=categories,
        font=font,
        width_mm=mm,
        viewBox=root.get("viewBox"),
        changes=[],
    )


def signature(root):
    """Include order, inherited transforms, clipping, visibility and marker geometry."""
    ignore = {
        "fill",
        "stroke",
        "color",
        "font-size",
        "font-weight",
        "font-style",
        "font-family",
        "stroke-width",
        "stop-color",
        "text-decoration",
    }

    def structural(style):
        return re.sub(
            r"(?<![-\w])(?:fill|stroke|color|stop-color|font-family|font-size|font-weight|font-style|stroke-width)\s*:\s*[^;}]+",
            lambda m: (
                m[0].split(":")[0].strip() + ":*"
                if m[0].split(":", 1)[1].strip() not in ("none", "transparent")
                else m[0]
            ),
            style,
        )

    def rec(e):
        a = []
        for k, v in sorted(e.attrib.items()):
            if k.startswith("data-") or k == "id":
                continue
            if k in ignore and v not in ("none", "transparent"):
                continue
            if k == "style":
                v = structural(v)
            a.append((k, v))
        return (
            tag(e),
            a,
            structural(e.text or "") if tag(e) == "style" else "",
            [rec(c) for c in e if isinstance(c.tag, str)],
        )

    return sha(packed(rec(root)).encode())


def edit(s, db):
    path = s.get("source_svg", s.get("source", ""))
    if path not in db.get("originals", {}):
        fail("artifact", "source_svg", "Use the exact relative .svg path from prepare.")
    root = svg_root(db["originals"][path].encode())
    source = next(f["id"] for f in db["files"] if f["source_file"] == path)
    before = signature(root)
    changes = []
    els = list(root.iter())
    edits = list(s.get("edits", []))
    for old, new in s.get("replace_text", {}).items():
        edits.append({"text": old, "new": new, "src": s.get("src")})
    colors = s.get("colors", s.get("color_map", {}))
    if s.get("font"):
        edits.append({"tag": "text", "set": {"font-family": s["font"]}})
    for j, e in enumerate(els):
        if not isinstance(e.tag, str):
            continue
        key = e.get("id") or element_id("original", path + "@" + str(j))
        kind = tag(e)
        if kind in VISIBLE or kind == "g":
            m = attrs(
                "original",
                key,
                [source],
                e.get("data-entity", key),
                e.get("data-relation", ""),
                e.get("data-certainty", "stated"),
                e.get("data-group", ""),
            )
            for k, v in m.items():
                if k not in ("id", "data-role") or k not in e.attrib:
                    e.set(k, v)
            e.set("id", key)
            e.set("data-index", str(j))
        if colors:

            def swap(t):
                def replace(match):
                    for x, y in colors.items():
                        if x.lower() == match[0].lower():
                            if not re.fullmatch(
                                r"#[\da-fA-F]{3}(?:[\da-fA-F]{3})?|[a-zA-Z]+|rgb\([0-9., %]+\)", y
                            ):
                                fail("spec", "colors", "Use a visible hex color.")
                            changes.append(
                                dict(id=key, field="paint", before=match[0], after=y, src=source)
                            )
                            return y
                    return match[0]

                return re.sub(
                    "|".join(
                        re.escape(x) + r"(?![\da-zA-Z])" for x in sorted(colors, key=len, reverse=True)
                    ),
                    replace,
                    t,
                    flags=re.I,
                )

            def css(t):
                return re.sub(
                    r"(?<![-\w])(?:stroke|fill|color|stop-color)\s*:\s*[^;}]+", lambda m: swap(m[0]), t
                )

            for k, v in list(e.attrib.items()):
                if k in ("fill", "stroke", "color", "stop-color") and not v.startswith("url("):
                    e.set(k, swap(v))
                if k == "style":
                    e.set(k, css(v))
            if kind == "style":
                e.text = css(e.text or "")
    for old in colors:
        if not any(c["before"].lower() == old.lower() for c in changes):
            fail("spec", "colors." + old, "Copy the actual paint token from the SVG inventory.")
    for i, op in enumerate(edits):
        count = 0
        for j, e in enumerate(els):
            if tag(e) not in VISIBLE | {"g"}:
                continue
            if op.get("id") and op["id"] not in (e.get("id"), f"@{j}"):
                continue
            if op.get("tag") and tag(e) != op["tag"]:
                continue
            if "text" in op and (tag(e) != "text" or clean("".join(e.itertext())) != op["text"]):
                continue
            if not set(op) & {"id", "text", "tag"}:
                fail("spec", f"edits[{i}]", "Select id, text or tag.")
            count += 1
            fields = dict(op.get("set", {}))
            if "new" in op:
                fields["text"] = op["new"]
            for k, v in fields.items():
                v = str(v)
                cite = op.get("src") or s.get("src") or source
                if k == "text" and tag(e) in ("text", "tspan"):
                    old = "".join(e.itertext())
                    check_label(db, cite, v, f"edits[{i}].text")
                    leaves = [x for x in e.iter() if (x.text or "").strip()]
                    if len(leaves) != 1 or any((x.tail or "").strip() for x in list(e.iter())[1:]):
                        fail(
                            "topology",
                            e.get("id"),
                            "Select a single tspan by ID to preserve styled runs.",
                        )
                    leaves[0].text = v
                elif k in (
                    "fill",
                    "stroke",
                    "font-family",
                    "font-size",
                    "font-weight",
                    "font-style",
                    "stroke-width",
                    "color",
                ):
                    if re.search(r"[;{}]|url\(|^(none|transparent|0(?:px|pt)?)$", v, re.I):
                        fail("topology", k, "Use a visible style value.")
                    style = e.get("style", "")
                    pattern = r"(?<![-\w])" + k + r"\s*:\s*([^;]+)"
                    old = e.get(k)
                    if re.search(pattern, style):
                        old = re.search(pattern, style)[1]
                        e.set("style", re.sub(pattern, lambda m: k + ":" + v, style))
                    else:
                        e.set(k, v)
                else:
                    fail(
                        "topology",
                        f"edits[{i}].{k}",
                        "Use rebuild for geometric, marker or visibility changes.",
                    )
                e.set("data-src", " ".join(refs([source, cite])))
                changes.append(dict(id=e.get("id"), field=k, before=old, after=v, src=cite))
        if not count:
            fail("spec", f"edits[{i}]", "No match. Copy the exact text or @index from prepare.")
    if before != signature(root):
        fail("topology", "geometry", "Restore the original structure or choose rebuild.")
    if not changes:
        fail("spec", "edits", "Specify a text, color or font change.")
    if not any(tag(e) == "text" for e in els):
        fail("artifact", path, "Text is outlined; use rebuild with original labels.")
    return ET.tostring(root, encoding="utf-8", xml_declaration=True), dict(
        source=path,
        geometry=before,
        changes=changes,
        viewBox=root.get("viewBox"),
        font=s.get("font", "original"),
    )


def generate(spec, db):
    mode = spec.get("mode", "generate")
    if mode == "edit":
        mode = spec.get("strategy", spec.get("edit_mode", "inplace"))
    if mode == "inplace":
        return edit(spec, db)
    if mode not in ("generate", "create", "new", "rebuild"):
        fail("spec", "mode", "Choose generate, edit/inplace or rebuild.")
    raw, plan = draw(spec, db)
    if mode == "rebuild":
        name = spec.get("source_svg", spec.get("source", ""))
        old = next((f for f in db["files"] if f["source_file"] == name), None)
        if not old:
            fail("artifact", "source", "Specify the actual input path to preserve in a rebuild.")
        prior = spec.get("before", {})
        if name in db.get("originals", {}):
            r = svg_root(db["originals"][name].encode())
            for k, role in [("nodes", "node"), ("edges", "edge"), ("legend", "legend")]:
                prior.setdefault(
                    k,
                    [
                        {"id": e.get("id"), "attributes": dict(e.attrib), "label": "".join(e.itertext())}
                        for e in r.iter()
                        if e.get("data-role") == role
                    ]
                    or None,
                )
        plan["diff"] = {
            "source": old,
            "original_inventory": db.get("svg", {}).get(name),
            "reason": spec.get("reason", "structure or data remapping"),
            "comparison": {
                k: {
                    "before": prior.get(k),
                    "after": plan[k],
                    "review": "inspect original" if prior.get(k) == None else "compare records",
                }
                for k in ("nodes", "edges", "legend")
            },
        }
        plan["changes"] = [{"strategy": "rebuild", "source": name, "diff": "before_after_diff.json"}]
    return raw, plan


def points(e):
    return [tuple(map(float, p.split(","))) for p in e.get("points").split()]


def rect(e):
    return box(*(float(e.get(k)) for k in ("x", "y", "width", "height")))


def textbox(e):
    fs = float(e.get("font-size", "16"))
    w = text_width("".join(e.itertext()), fs)
    x, y = float(e.get("x")), float(e.get("y"))
    return box(x - w / 2 if e.get("text-anchor") == "middle" else x, y - 0.85 * fs, w, fs * 1.08)


def readback(path, plan, db, expected):
    # The disk DOM is authoritative. Reconstruct geometry independently of route/layout.
    root = svg_root(Path(path).read_bytes())
    ref = svg_root(expected)
    inplace = "geometry" in plan
    if inplace and signature(root) != plan["geometry"]:
        fail(
            "topology",
            "geometry",
            "Restore viewBox, visible structure, inherited transforms and endpoints.",
        )

    def index(r):
        return {e.get("id"): e for e in r.iter() if e.get("id")}

    actual = index(root)
    want = index(ref)
    if len(actual) != sum(bool(e.get("id")) for e in root.iter()):
        fail("topology", "ids", "Remove duplicate element IDs.")
    if set(actual) != set(want):
        fail(
            "topology",
            sorted(set(actual) ^ set(want))[:5],
            "Restore missing or unexpected elements from the spec.",
        )
    warnings = []
    counts = Counter()
    mapping = []
    reverse = defaultdict(list)
    for key, e in actual.items():
        orig = want[key]
        if e.tag != orig.tag or e.attrib != orig.attrib or e.text != orig.text:
            diff = next(
                (k for k in sorted(set(e.attrib) | set(orig.attrib)) if e.get(k) != orig.get(k)), "text"
            )
            fail(
                "topology" if diff != "text" else "semantics",
                key + "." + diff,
                "Restore expected " + str(orig.get(diff, orig.text))[:110],
            )
        role = e.get("data-role")
        if not role:
            continue
        counts[role] += 1
        src = refs(e.get("data-src"))
        ev = resolve(db, src, key)
        if inplace:
            for index_in_map, record in enumerate(ev):
                if record["source_file"] == plan["source"]:
                    idx = int(e.get("data-index", 0))
                    record = {
                        **record,
                        "element_index": idx,
                        "quote": db["original_snippets"].get(str(idx), ""),
                    }
                    ev[index_in_map] = record
        record = dict(
            id=key,
            tag=tag(e),
            role=role,
            label="".join(e.itertext()) if tag(e) in ("text", "tspan") else "",
            **{k[5:]: v for k, v in e.attrib.items() if k.startswith("data-") and k != "data-role"},
            sources=ev,
            version=VERSION,
        )
        mapping.append(record)
        for c in src:
            reverse[c].append(key)

    def tree(r):
        return [(tag(e), e.attrib, e.text, e.tail, len(e)) for e in r.iter()]

    if tree(root) != tree(ref):
        fail("topology", "document", "Restore original parent order, styles and viewBox.")
    report = dict(
        counts=dict(counts),
        elements=len(mapping),
        source_coverage=sum(bool(r["sources"]) for r in mapping) / max(1, len(mapping)),
        live_text=sum(tag(e) == "text" for e in root.iter()),
        paths=sum(tag(e) == "path" for e in root.iter()),
        illegal_overlaps=[],
        soft_warning=warnings,
    )
    if inplace:
        report.update(
            geometry_sha256=signature(root),
            geometry_invariant=True,
            layout_scope="source geometry and render text bounds; arbitrary CSS, masks and outlined lettering require review",
        )
        return report, mapping, reverse
    if report["paths"] or not report["live_text"]:
        fail("artifact", "text", "Use editable text only.")
    vb = tuple(map(float, root.get("viewBox").split()))
    texts = {k: textbox(e) for k, e in actual.items() if tag(e) == "text"}
    boxes = {
        kind: {e.get("data-entity"): rect(e) for e in actual.values() if e.get("data-role") == kind}
        for kind in ("node", "group")
    }
    nodes, groups = boxes["node"], boxes["group"]
    for kind, ps in [("node", "nodes"), ("edge", "edges"), ("group", "groups"), ("legend", "legend")]:
        if counts[kind] != len(plan[ps]):
            fail("topology", ps, "Restore all entries in the source plan.")
    for k, r in {**nodes, **groups, **texts}.items():
        if not inside(r, pad(vb, 1)):
            fail("overlap", k, "Shorten label or expand the canvas.")
    for kind, bs in [("node", nodes), ("group", groups)]:
        for key, r in bs.items():
            parent = actual[element_id(kind, key)].get("data-group")
            if parent and not inside(r, groups[parent]):
                fail("topology", key, "Keep the child inside its declared group.")
    for k, r in texts.items():
        meta = actual[k]
        owner = meta.get("data-entity")
        if owner in nodes and not inside(r, pad(nodes[owner], 2)):
            fail("overlap", k, "Split or shorten the label.")
        for name, n in nodes.items():
            if name != owner and overlap(n, r) > 5:
                fail("overlap", k, "Separate text from node " + name)
    for objs in [texts, nodes]:
        for (k, r), (j, t) in itertools.combinations(objs.items(), 2):
            if overlap(r, t) > min((r[2] - r[0]) * (r[3] - r[1]), (t[2] - t[0]) * (t[3] - t[1])) * 0.12:
                fail("overlap", k + " / " + j, "Move a sibling to the next row or trim labels.")
    for n in plan["nodes"]:
        key = n["id"]
        lines = [
            e.text
            for e in actual.values()
            if e.get("data-entity") == key and e.get("data-role", "").startswith("label-")
        ]
        if re.sub(r"\s", "", "".join(lines)) != re.sub(r"\s", "", n["label"]):
            fail("semantics", key, "Restore exact source spelling.")
        if n["category"]:
            legend = actual[element_id("symbol", element_id("legend", "category" + n["category"]))]
            symbol = actual[element_id("symbol", element_id("node", key))]
            if any(
                symbol.get(k) != legend.get(k) for k in ("data-shape", "fill", "stroke", "data-category")
            ):
                fail("semantics", key, "Restore category swatch.")
    for e in plan["edges"]:
        k = e["type"]
        a, b = e["from"], e["to"]
        key = e["id"]
        if k == "contain":
            if not inside({**nodes, **groups}[b], groups[a]):
                fail("topology", key, "Nest the child.")
            continue
        if k == "parallel":
            p, q = [center({**nodes, **groups}[z]) for z in (a, b)]
            if min(abs(x - y) for x, y in zip(p, q)) > 1:
                fail("topology", key, "Put parallel siblings on one row or column.")
            continue
        line = actual[element_id("edge", key)]
        pts = points(line)
        for pt, name in [(pts[0], a), (pts[-1], b)]:
            x, y, u, v = nodes[name]
            if not (x <= pt[0] <= u and y <= pt[1] <= v and (pt[0] in (x, u) or pt[1] in (y, v))):
                fail("topology", key, "Reconnect port on " + name)
        for p, q in zip(pts, pts[1:]):
            if any(cross(p, q, pad(r, -0.5)) for r in nodes.values()) or any(
                cross(p, q, r) for r in texts.values()
            ):
                fail("overlap", key, "Free a route by changing row or col.")
        sample = actual[element_id("sample", element_id("legend", "relation" + k))]
        if any(line.get(f) != sample.get(f) for f in ("stroke", "stroke-dasharray", "data-endpoint")):
            fail("semantics", key, "Synchronize legend endpoint and line.")
        if k in ("putative", "unknown") and (
            not line.get("stroke-dasharray")
            or not actual[element_id("edge-label", line.get("id"))].text.startswith("?")
        ):
            fail("semantics", key, "Use a dashed line and question mark.")
    smallest = min(float(t.get("font-size")) for t in actual.values() if tag(t) == "text")
    report["min_pt"] = round(smallest * plan["width_mm"] * 72 / 25.4 / vb[2], 2)
    if report["min_pt"] < 8:
        warnings.append("Text below 8 pt at requested width. Use fewer columns or increase width.")
    report["text_bounds"] = "Unicode advance estimates in SVG user units"
    return report, mapping, reverse


def replay(folder):
    db = read(folder / "evidence.json")
    spec = read(folder / "schematic_spec.json")
    if (folder / "data").exists():
        from prepare import tables, table_record

        for k, table in list(db["tables"].items()):
            path = folder / "data" / table["source_file"]
            if path.exists():
                rows = dict(tables(path))[table["sheet"]]
                db["tables"][k] = table_record(table["source_file"], table["sheet"], rows, digest(path))
    raw, _ = generate(spec, db)
    write(folder / "replayed.svg", raw)
    print(sha(raw))


if __name__ == "__main__":
    replay(HERE.parent)
