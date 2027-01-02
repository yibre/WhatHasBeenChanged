"""
diff_engine_ppt.py — 두 파워포인트 파일의 변경점을 오브젝트 단위로 추적하는 엔진.

브라우저(Pyodide)와 일반 CPython에서 동일하게 동작하고, 표준 라이브러리만 쓴다.

알고리즘
  1. 슬라이드를 내용이 아니라 고유 ID(sldId / creationId)로 짝짓는다.
  2. 짝지어진 슬라이드 안에서 오브젝트도 ID로 짝짓는다.
     - 번호(cNvPr id)는 삭제 후 재사용될 수 있으므로, 생성 시 붙는 creationId가 양쪽에 있고
       서로 다르면 다른 오브젝트로 본다. 즉 지우고 새로 만든 것은 '삭제 + 추가'다.
  3. 짝지어진 오브젝트의 위치·크기·회전·텍스트·그림을 비교한다.

CLI 사용:
    python diff_engine_ppt.py 이전.pptx 이후.pptx
    python diff_engine_ppt.py 이전.pptx 이후.pptx --json out.json
"""

from __future__ import annotations

import hashlib
import io
import json
import posixpath
import zipfile
from bisect import bisect_left
from xml.etree import ElementTree as ET

from diff_engine_word import _check_not_encrypted, _mkkey, _to_bytes, _word_diff

__all__ = ["compare", "DEFAULTS"]

# 상태 코드 — 엑셀/워드 엔진과 동일
SAME, MOD, ADD, DEL = 0, 1, 2, 3

DEFAULTS = {
    "ignore_case": False,
    "ignore_space": False,
    "trim": True,
}

EMU_PER_PT = 12700
TOLERANCE = 3600            # 0.01cm. 저장할 때 생기는 반올림 오차는 이동으로 보지 않는다
ROT_TOLERANCE = 6000        # 0.1도 (단위: 1/60000도)
SHAPE_TAGS = {"sp": "shape", "pic": "picture", "graphicFrame": "frame", "cxnSp": "line", "grpSp": "group"}


# ---------------------------------------------------------------- XML 도우미
# 네임스페이스는 일반 저장본과 Strict Open XML 저장본이 서로 달라서, 태그 이름만 보고 찾는다.

def _ln(el) -> str:
    return el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""


def _kid(el, *path):
    for name in path:
        if el is None:
            return None
        el = next((c for c in el if _ln(c) == name), None)
    return el


def _desc(el, name):
    return next((e for e in el.iter() if _ln(e) == name), None) if el is not None else None


def _rel_attr(el, name):
    """r:id, r:embed 처럼 네임스페이스가 붙은 속성."""
    return next((v for k, v in el.attrib.items() if k.endswith("}" + name)), None)


def _rels(z, part: str) -> dict:
    folder, base = posixpath.split(part)
    try:
        root = ET.fromstring(z.read(f"{folder}/_rels/{base}.rels"))
    except KeyError:
        return {}
    out = {}
    for r in root:
        if r.get("TargetMode") == "External":
            continue
        target = r.get("Target", "")
        path = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
        out[r.get("Id")] = (r.get("Type", "").rsplit("/", 1)[-1], path)
    return out


# ---------------------------------------------------------------- 오브젝트 읽기

def _xfrm(el):
    """(x, y, w, h, rot) 또는 위치가 직접 적혀 있지 않으면 None."""
    x = _kid(el, "xfrm")
    if x is None:
        x = _kid(el, "spPr", "xfrm")
    if x is None:
        x = _kid(el, "grpSpPr", "xfrm")
    off, ext = _kid(x, "off"), _kid(x, "ext")
    if off is None or ext is None:
        return None
    return (int(off.get("x", 0)), int(off.get("y", 0)), int(ext.get("cx", 0)), int(ext.get("cy", 0)), int(x.get("rot", 0)))


def _nv(el):
    """이름·ID가 들어 있는 nvXxxPr 요소."""
    return next((c for c in el if _ln(c).startswith("nv")), None)


def _placeholder(el):
    return _kid(_nv(el), "nvPr", "ph") if _nv(el) is not None else None


def _para_text(p) -> str:
    parts = []
    for node in p:
        tag = _ln(node)
        if tag == "r":
            tx = _kid(node, "t")
            parts.append((tx.text or "") if tx is not None else "")
        elif tag == "br":
            parts.append("\n")
        elif tag == "fld" and not node.get("type", "").startswith(("slidenum", "datetime")):
            # 쪽 번호·날짜는 저절로 바뀌는 값이라 뺀다
            tx = _kid(node, "t")
            parts.append((tx.text or "") if tx is not None else "")
    return "".join(parts)


def _body_text(body) -> str:
    return "\n".join(_para_text(p) for p in body if _ln(p) == "p") if body is not None else ""


def _shape_text(el, kind) -> str:
    if kind == "frame":
        tbl = _desc(el, "tbl")
        if tbl is None:
            return ""
        return "\n".join(
            " | ".join(_body_text(_kid(tc, "txBody")) for tc in tr if _ln(tc) == "tc")
            for tr in tbl if _ln(tr) == "tr"
        )
    return _body_text(_kid(el, "txBody"))


def _children(tree):
    """도형 트리의 자식 도형. AlternateContent는 첫 번째 선택지만 본다."""
    for el in tree:
        if _ln(el) == "AlternateContent":
            choice = _kid(el, "Choice")
            if choice is None:
                choice = _kid(el, "Fallback")
            if choice is not None:
                yield from _children(choice)
        elif _ln(el) in SHAPE_TAGS:
            yield el


class _Deck:
    def __init__(self, data: bytes):
        try:
            self.z = zipfile.ZipFile(io.BytesIO(data))
            pres = ET.fromstring(self.z.read("ppt/presentation.xml"))
        except (zipfile.BadZipFile, KeyError) as e:
            raise ValueError("NOT_A_PPT_FILE") from e
        self._ph_cache: dict = {}
        self._hash: dict = {}

        size = _kid(pres, "sldSz")
        self.size = (int(size.get("cx")), int(size.get("cy"))) if size is not None else (9144000, 6858000)

        rels = _rels(self.z, "ppt/presentation.xml")
        self.slides = []
        slide_ids = _kid(pres, "sldIdLst")
        for s in (slide_ids if slide_ids is not None else ()):
            rel = rels.get(_rel_attr(s, "id"))
            if rel:
                self.slides.append(self._read_slide(rel[1], s.get("id"), len(self.slides) + 1))

    def _read_slide(self, part, sid, no):
        root = ET.fromstring(self.z.read(part))
        rels = _rels(self.z, part)
        layout = next((p for t, p in rels.values() if t == "slideLayout"), None)
        tree = _kid(root, "cSld", "spTree")
        # 슬라이드의 creationId는 cSld 바로 아래 확장 영역에 있다 (도형의 것과 섞이지 않게 범위를 좁힌다)
        cid = _desc(_kid(root, "cSld", "extLst"), "creationId")
        shapes: list = []
        if tree is not None:
            self._walk(tree, rels, layout, shapes, (1.0, 1.0, 0.0, 0.0))
        title = next((s["text"] for s in shapes if s["title"] and s["text"].strip()), "")
        return {"id": sid, "cid": cid.get("val") if cid is not None else None,
                "no": no, "title": " ".join(title.split())[:80], "shapes": shapes}

    def _walk(self, tree, rels, layout, out, tf):
        """tf: 그룹 안 좌표를 슬라이드 좌표로 바꾸는 (배율x, 배율y, 이동x, 이동y)."""
        sx, sy, dx, dy = tf
        for el in _children(tree):
            kind = SHAPE_TAGS[_ln(el)]
            nv = _nv(el)
            c = _kid(nv, "cNvPr")
            if c is None:
                continue
            ph = _placeholder(el)
            box = _xfrm(el) or (self._inherited(ph, layout) if ph is not None else None)
            cid = _desc(_kid(c, "extLst"), "creationId")
            sz = next((r.get("sz") for r in el.iter() if _ln(r) == "rPr" and r.get("sz")), None) if kind != "group" else None
            is_title = ph is not None and ph.get("type") in ("title", "ctrTitle")
            out.append({
                "id": c.get("id"), "cid": cid.get("id") if cid is not None else None,
                "name": c.get("name") or "", "kind": kind, "title": is_title,
                "box": box,     # 비교용: 그룹 안이면 그룹 기준 좌표 (그룹만 옮겼을 때 자식까지 이동으로 잡지 않게)
                "abs": (box[0] * sx + dx, box[1] * sy + dy, box[2] * sx, box[3] * sy, box[4]) if box else None,
                "text": _shape_text(el, kind) if kind != "group" else "",
                "fs": int(sz) / 100 if sz else (32 if is_title else 18),
                "img": self._image_hash(el, rels) if kind == "picture" else None,
            })
            if kind == "group":
                x = _kid(el, "grpSpPr", "xfrm")
                cho, che = _kid(x, "chOff"), _kid(x, "chExt")
                inner = tf
                if box and cho is not None and che is not None:
                    gx = box[2] / (int(che.get("cx", 0)) or box[2] or 1)
                    gy = box[3] / (int(che.get("cy", 0)) or box[3] or 1)
                    inner = (sx * gx, sy * gy,
                             dx + sx * (box[0] - int(cho.get("x", 0)) * gx),
                             dy + sy * (box[1] - int(cho.get("y", 0)) * gy))
                self._walk(el, rels, layout, out, inner)

    def _image_hash(self, el, rels):
        blip = _desc(el, "blip")
        rel = rels.get(_rel_attr(blip, "embed")) if blip is not None else None
        if not rel:
            return None
        if rel[1] not in self._hash:
            try:
                self._hash[rel[1]] = hashlib.sha1(self.z.read(rel[1])).hexdigest()
            except KeyError:
                self._hash[rel[1]] = None
        return self._hash[rel[1]]

    def _placeholders(self, part):
        """레이아웃/마스터에 있는 자리 표시자들과 그 상위(마스터) 경로."""
        if part not in self._ph_cache:
            found = []
            tree = _kid(ET.fromstring(self.z.read(part)), "cSld", "spTree")
            for el in (_children(tree) if tree is not None else ()):
                ph = _placeholder(el)
                if ph is not None:
                    found.append((ph.get("type", "obj"), ph.get("idx", "0"), _xfrm(el)))
            master = next((p for t, p in _rels(self.z, part).values() if t == "slideMaster"), None)
            self._ph_cache[part] = (found, master)
        return self._ph_cache[part]

    def _inherited(self, ph, layout):
        """위치를 직접 지정하지 않은 자리 표시자는 레이아웃 → 마스터 순으로 위치를 물려받는다."""
        if not layout:
            return None
        typ, idx = ph.get("type", "obj"), ph.get("idx", "0")
        found, master = self._placeholders(layout)
        hit = next((f for f in found if f[1] == idx and (idx != "0" or f[0] == typ)), None) \
            or next((f for f in found if f[0] == typ), None)
        if hit and hit[2]:
            return hit[2]
        if not master:
            return None
        base = hit[0] if hit else typ
        base = {"ctrTitle": "title"}.get(base, base if base in ("title", "dt", "ftr", "sldNum") else "body")
        return next((f[2] for f in self._placeholders(master)[0] if f[0] == base), None)


# ---------------------------------------------------------------- 짝짓기

def _match(la, lb, extra=lambda a, b: True):
    """ID로 짝짓는다. creationId가 같으면 우선, 없으면 번호로 본다. {a 위치: b 위치}"""
    pairs, used = {}, set()

    def by(key, ok):
        ia, ib = {}, {}
        for i, a in enumerate(la):
            if i not in pairs and key(a) is not None:
                ia.setdefault(key(a), []).append(i)
        for j, b in enumerate(lb):
            if j not in used and key(b) is not None:
                ib.setdefault(key(b), []).append(j)
        for k, xs in ia.items():
            ys = ib.get(k, [])
            if len(xs) == 1 and len(ys) == 1 and ok(la[xs[0]], lb[ys[0]]) and extra(la[xs[0]], lb[ys[0]]):
                pairs[xs[0]] = ys[0]
                used.add(ys[0])

    by(lambda s: (s["id"], s["cid"]) if s["cid"] else None, lambda a, b: True)
    by(lambda s: s["cid"], lambda a, b: True)
    # 번호만 같은 경우: 양쪽 다 creationId가 있는데 여기까지 왔다면 서로 다른 것이다
    by(lambda s: s["id"], lambda a, b: not (a["cid"] and b["cid"]))
    return pairs


def _moved_slides(pairs):
    """순서가 바뀐 슬라이드. 가장 긴 '순서 유지' 묶음(LIS)에 들지 못한 것만 고른다."""
    seq = [pairs[i] for i in sorted(pairs)]
    tails, at, prev = [], [], [-1] * len(seq)
    for k, v in enumerate(seq):
        p = bisect_left(tails, v)
        prev[k] = at[p - 1] if p else -1
        if p == len(tails):
            tails.append(v)
            at.append(k)
        else:
            tails[p], at[p] = v, k
    keep, k = set(), at[-1] if at else -1
    while k >= 0:
        keep.add(seq[k])
        k = prev[k]
    return set(seq) - keep


# ---------------------------------------------------------------- 비교

def _pt(box):
    return [round(v / EMU_PER_PT, 2) for v in box[:4]] + [round(box[4] / 60000, 1)] if box else None


def _geometry_changes(a, b):
    if not a or not b:
        return []
    out = []
    resized = abs(a[2] - b[2]) > TOLERANCE or abs(a[3] - b[3]) > TOLERANCE
    if abs(a[0] - b[0]) > TOLERANCE or abs(a[1] - b[1]) > TOLERANCE:
        out.append("move")
    if resized:
        out.append("resize")
    turn = abs(a[4] - b[4]) % 21600000
    if min(turn, 21600000 - turn) > ROT_TOLERANCE:
        out.append("rotate")
    return out


def _plain(s, state):
    return {"s": state, "name": s["name"], "kind": s["kind"], "fs": s["fs"],
            "text": s["text"], "box": _pt(s["abs"])}


def _diff_slide(sa, sb, key, summary):
    la, lb = sa["shapes"], sb["shapes"]
    pairs = _match(la, lb, lambda a, b: a["kind"] == b["kind"])
    back = {j: i for i, j in pairs.items()}
    out = []
    for i, a in enumerate(la):
        if i not in pairs:
            out.append(_plain(a, DEL))
            summary["obj_del"] += 1
    for j, b in enumerate(lb):
        if j not in back:
            out.append(_plain(b, ADD))
            summary["obj_add"] += 1
            continue
        a = la[back[j]]
        ch = _geometry_changes(a["box"], b["box"])
        item = _plain(b, SAME)
        if ch:
            summary["obj_move"] += 1
            item["old"] = _pt(a["abs"])
            # 목록에 적을 좌표: 그룹 안 오브젝트는 그룹 기준이라 비교에 쓴 값을 그대로 보여준다
            item["from"], item["to"] = _pt(a["box"]), _pt(b["box"])
        if key(a["text"]) != key(b["text"]):
            ch.append("text")
            summary["obj_text"] += 1
            item["o"] = a["text"]
            item["d"] = _word_diff(a["text"], b["text"])[0]
        if a["img"] and b["img"] and a["img"] != b["img"]:
            ch.append("image")
            summary["obj_image"] += 1
        if ch:
            item["s"], item["ch"] = MOD, ch
        out.append(item)
    return out


def compare(a_bytes, b_bytes, options=None, name_a="이전", name_b="이후") -> str:
    """두 파워포인트 파일을 비교하고 결과를 JSON 문자열로 돌려준다."""
    opts = dict(DEFAULTS)
    if options:
        opts.update(json.loads(options) if isinstance(options, str) else dict(options))
    a_bytes, b_bytes = _to_bytes(a_bytes), _to_bytes(b_bytes)
    decks = []
    for data, name in ((a_bytes, name_a), (b_bytes, name_b)):
        _check_not_encrypted(data, name)
        try:
            decks.append(_Deck(data))
        except ValueError as e:
            raise ValueError(f"{e}:{name}") from e
    da, db = decks

    key = _mkkey(opts)
    summary = dict.fromkeys(
        ("slide_add", "slide_del", "slide_move", "obj_add", "obj_del", "obj_move", "obj_text", "obj_image"), 0)
    pairs = _match(da.slides, db.slides)
    back = {j: i for i, j in pairs.items()}
    moved = _moved_slides(pairs)
    summary["slide_move"] = len(moved)

    # 삭제된 슬라이드는 이전 파일에서 바로 앞에 있던 슬라이드 뒤에 끼워 보여준다
    after: dict = {}
    anchor = -1
    for i, s in enumerate(da.slides):
        if i in pairs:
            anchor = pairs[i]
        else:
            after.setdefault(anchor, []).append(s)

    slides = []

    def put_deleted(j):
        for s in after.get(j, []):
            summary["slide_del"] += 1
            slides.append({"s": DEL, "a": s["no"], "b": None, "title": s["title"],
                           "shapes": [_plain(x, SAME) for x in s["shapes"]]})

    put_deleted(-1)
    for j, sb in enumerate(db.slides):
        if j in back:
            sa = da.slides[back[j]]
            shapes = _diff_slide(sa, sb, key, summary)
            changed = j in moved or any(x["s"] != SAME for x in shapes)
            slides.append({"s": MOD if changed else SAME, "a": sa["no"], "b": sb["no"], "title": sb["title"],
                           "moved": j in moved, "shapes": shapes if changed else []})
        else:
            summary["slide_add"] += 1
            slides.append({"s": ADD, "a": None, "b": sb["no"], "title": sb["title"],
                           "shapes": [_plain(x, SAME) for x in sb["shapes"]]})
        put_deleted(j)

    return json.dumps({
        "ok": True,
        "files": {"a": name_a, "b": name_b},
        "options": opts,
        "size": {"a": [v / EMU_PER_PT for v in da.size], "b": [v / EMU_PER_PT for v in db.size]},
        "size_changed": da.size != db.size,
        # 짝지어진 슬라이드가 하나도 없으면 ID가 새로 매겨진 파일일 가능성이 크다
        "no_match": bool(da.slides and db.slides and not pairs),
        "summary": summary,
        "slides": slides,
    }, ensure_ascii=False)


def reset() -> None:
    """다른 엔진과 모양을 맞추기 위한 함수. 이 엔진은 캐시를 두지 않는다."""


# ---------------------------------------------------------------- CLI

def _cli():
    import argparse
    import os

    p = argparse.ArgumentParser(description="두 파워포인트 파일의 변경점을 비교합니다.")
    p.add_argument("old")
    p.add_argument("new")
    p.add_argument("--ignore-case", action="store_true")
    p.add_argument("--ignore-space", action="store_true")
    p.add_argument("--json", help="결과 JSON 저장 경로")
    a = p.parse_args()

    with open(a.old, "rb") as f:
        ab = f.read()
    with open(a.new, "rb") as f:
        bb = f.read()
    out = compare(ab, bb, {"ignore_case": a.ignore_case, "ignore_space": a.ignore_space},
                  os.path.basename(a.old), os.path.basename(a.new))
    res = json.loads(out)
    print(f"{res['files']['a']}  →  {res['files']['b']}")
    print("  " + " · ".join(f"{k} {v}" for k, v in res["summary"].items()))
    mark = {MOD: "~", ADD: "+", DEL: "-"}
    for s in res["slides"]:
        if s["s"] == SAME:
            continue
        print(f"{mark[s['s']]} 슬라이드 {s['a'] or '-'} → {s['b'] or '-'} {s['title']}{' (순서 이동)' if s.get('moved') else ''}")
        for x in s["shapes"]:
            if x["s"] != SAME:
                print(f"    {mark[x['s']]} {x['name']} {','.join(x.get('ch', []))}")
    if a.json:
        with open(a.json, "w", encoding="utf-8") as f:
            f.write(out)
        print(f"JSON 저장: {a.json}")


if __name__ == "__main__":
    _cli()
