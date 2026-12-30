# -*- coding: utf-8 -*-
"""DOCX report generation from an archived exemplar of the same category."""
import os, re, copy
from docx import Document


from docx.oxml import OxmlElement
from docx.oxml.ns import qn as _qn

def _apply_bold(run, val):
    """Set/clear BOTH w:b and w:bCs (Arabic/complex-script bold) — python-docx only touches w:b."""
    try:
        run.bold = val
    except Exception:
        pass
    try:
        rPr = run._r.get_or_add_rPr()
        bcs = rPr.find(_qn('w:bCs'))
        if val is None:
            if bcs is not None:
                rPr.remove(bcs)
        else:
            if bcs is None:
                bcs = OxmlElement('w:bCs')
                bel = rPr.find(_qn('w:b'))
                if bel is not None:
                    bel.addnext(bcs)
                else:
                    rPr.insert(0, bcs)
            bcs.set(_qn('w:val'), '1' if val else '0')
    except Exception:
        pass

def _apply_underline(run, val):
    """Set/clear underline (w:u); val None removes it."""
    try:
        run.underline = val
    except Exception:
        pass

def _norm(s):
    s = (s or "").replace("\u00a0", " ")
    s = s.replace("أ", "ا").replace("إ", "ا").replace("آ", "ا").replace("ى", "ي").replace("ة", "ه")
    s = re.sub(r"[ـ\u064b-\u065f]", "", s)
    return s.strip()

def _ptext(p):
    return "".join(r.text for r in p.runs).strip() or p.text.strip()

def _anchor_run(p):
    """Pick the run that carries the paragraph's dominant formatting (longest text)."""
    if not p.runs:
        return None
    return max(p.runs, key=lambda r: len(r.text or ""))

def set_para_text(p, text, keep_first_font=True):
    runs = p.runs
    if not runs:
        p.add_run(text)
        return
    anchor = max(runs, key=lambda r: len(r.text or ""))
    anchor.text = text
    try:
        _apply_bold(anchor, None)   # never inherit bold (w:b AND w:bCs) from a header run
        _apply_underline(anchor, None)
    except Exception:
        pass
    for r in runs:
        if r is not anchor:
            r._element.getparent().remove(r._element)

def set_labeled_para(p, label, rest):
    """Write 'label' bold (like the office models) followed by normal (non-bold) value text."""
    runs = p.runs
    if not runs:
        r0 = p.add_run(label); _apply_bold(r0, True); _apply_underline(r0, None)
        r1 = p.add_run(rest); _apply_bold(r1, None); _apply_underline(r1, None)
        return
    first = runs[0]
    first.text = label
    try:
        _apply_bold(first, True)
        _apply_underline(first, None)
    except Exception:
        pass
    for r in runs[1:]:
        r._element.getparent().remove(r._element)
    try:
        from docx.text.run import Run
        nr = copy.deepcopy(first._element)
        run2 = Run(nr, p)
        run2.text = rest
        _apply_bold(run2, None)
        _apply_underline(run2, None)
        first._element.addnext(nr)
    except Exception:
        r1 = p.add_run(rest); _apply_bold(r1, None)

def _insert_after(p, text):
    new_p = copy.deepcopy(p._p)
    # remove extra runs/children except pPr
    for child in list(new_p):
        if child.tag.endswith('}pPr'):
            continue
        new_p.remove(child)
    p._p.addnext(new_p)
    from docx.text.paragraph import Paragraph
    np = Paragraph(new_p, p._parent)
    # clone run props from source first run
    if p.runs:
        from copy import deepcopy
        anchor = _anchor_run(p)
        r = np.add_run(text)
        try:
            if anchor is not None and anchor._r.rPr is not None:
                r._element.insert(0, deepcopy(anchor._r.rPr))
        except Exception:
            pass
    else:
        np.add_run(text)
    return np

SIDE_LABELS = [("N", ("من الشمال", "من شمال")), ("S", ("من الجنوب", "من جنوب")), ("E", ("من الشرق", "من شرق")),
               ("W", ("من الغرب", "من غرب"))]
BOUND_LABELS = {
    "N": "من الشمال", "S": "من الجنوب", "E": "من الشرق", "W": "من الغرب",
    "NE": "من الشمال الشرقي", "NW": "من الشمال الغربي",
    "SE": "من الجنوب الشرقي", "SW": "من الجنوب الغربي",
}


_AREA_RE = re.compile(r"[0-9\u0660-\u0669]+(?:[.,][0-9\u0660-\u0669]+)?\s*(?:هكتار|سآر|آر|م2|م²|متر\s*مربع)")
_GRP_RE = re.compile(r"(?:مجموعة\s*(?:ملكية|الملكية)?\s*(?:رقم|عدد)?|مجموعة\s+)\s*([0-9\u0660-\u0669]+)")
_SEC_RE = re.compile(r"قسم\s*[:：]?\s*([0-9\u0660-\u0669]+)")
_BOUND_RE = re.compile(r"^\s*من\s+(?:الشمال|الجنوب|الشرق|الغرب|الشمال\s+الشرقي|الشمال\s+الغربي|الجنوب\s+الشرقي|الجنوب\s+الغربي)\s*[:：]")

def _bold_ranges_para(p):
    """Bold ONLY: area values (all area numbers+units), group number and section number.
    Never bold header values (المرجع/الولاية/الدائرة/البلدية/الطالب/التاريخ/البطاقة...),
    and never bold boundary paragraphs starting with 'من الشمال/الجنوب/الشرق/الغرب'."""
    try:
        txt = p.text or ""
        if not txt or not any(ch.isdigit() for ch in txt):
            return
        ranges = []
        if "مساح" in txt:
            for m in _AREA_RE.finditer(txt):
                ranges.append((m.start(), m.end()))
        for rx in (_GRP_RE, _SEC_RE):
            for m in rx.finditer(txt):
                ranges.append((m.start(1), m.end(1)))
        if not ranges:
            return
        # merge ranges
        ranges.sort()
        merged = []
        for a, b in ranges:
            if merged and a <= merged[-1][1]:
                merged[-1] = (merged[-1][0], max(merged[-1][1], b))
            else:
                merged.append((a, b))
        from docx.text.run import Run
        pos = 0
        for r in list(p.runs):
            rt = r.text or ""
            L = len(rt)
            r0, r1 = pos, pos + L
            pos = r1
            inter = [(max(a, r0), min(b, r1)) for a, b in merged if max(a, r0) < min(b, r1)]
            if not inter or L == 0:
                continue
            cuts = set([0, L])
            for a, b in inter:
                cuts.add(a - r0); cuts.add(b - r0)
            cuts = sorted(x for x in cuts if 0 <= x <= L)
            orig_bold = r.bold
            try:
                for j in range(len(cuts) - 1):
                    s0, s1 = cuts[j], cuts[j + 1]
                    if s1 <= s0:
                        continue
                    seg = rt[s0:s1]
                    inside = any(a <= r0 + s0 and r0 + s1 <= b for a, b in merged)
                    nr = copy.deepcopy(r._element)
                    nr_run = Run(nr, r._parent)
                    nr_run.text = seg
                    if inside:
                        _apply_bold(nr_run, True)
                    # outside: keep cloned original run formatting untouched
                    r._element.addprevious(nr)
                r._element.getparent().remove(r._element)
            except Exception:
                pass
    except Exception:
        pass

def _bold_numbers(doc):
    try:
        for p in doc.paragraphs:
            _bold_ranges_para(p)
        for tb in getattr(doc, "tables", []) or []:
            for row in tb.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        _bold_ranges_para(p)
    except Exception as ex:
        print("bold err", ex)

def generate_report(template_path, out_path, F):
    """F keys: ref, year, wilaya, daira, commune, demandeur, hon, born_suffix, id_suffix,
    receive_par, inspect_par, designation, parts (list), boundaries {N,S,E,W}, legal, docs (list),
    done_date, title (optional)"""
    doc = Document(template_path)
    paras = doc.paragraphs
    # locate section headings
    head_idx = {}
    for i, p in enumerate(paras):
        t = _norm(_ptext(p))
        for key, kw in (("docs", "الوثائق المقدمه"), ("inspect", "المعاينه الميدانيه"), ("designation", "التعيين"),
                        ("bounds", "الموقع و الحدود"), ("legal_head", "الطبيعه القانونيه"),
                        ("parts_head", "تكوين الحصص"), ("end", "اعتبارا ان مهمه")):
            if kw in t and key not in head_idx:
                head_idx[key] = i

    # 1. simple label replacements
    for p in paras:
        t = _norm(_ptext(p))
        if t.startswith("المرجع"):
            set_labeled_para(p, "المرجع:", f" {F.get('ref','')} / {F.get('year','')}.")
        elif t.startswith("الولايه"):
            set_labeled_para(p, "الولاية:", f" {F.get('wilaya','')}.")
        elif t.startswith("الدا") and "ر" in t[:8]:
            set_labeled_para(p, "الدائرة:", f" {F.get('daira','')}.")
        elif t.startswith("البلديه"):
            set_labeled_para(p, "البلدية:", f" {F.get('commune','')}.")
        elif t.startswith("الطالب"):
            _apps = F.get("applicants") or []
            if len(_apps) >= 2:
                _names = [str(a.get("name") or "").strip() for a in _apps if str(a.get("name") or "").strip()]
                set_labeled_para(p, "الطالبان:", f" - {_names[0]}.")
                _cur = p
                for _nm in _names[1:]:
                    _np = _insert_after(_cur, " - " + _nm + ".")
                    try:
                        set_para_text(_np, " - " + _nm + ".")
                    except Exception:
                        pass
                    _cur = _np
            else:
                set_labeled_para(p, "الطالب:", f" {F.get('demandeur','')}.")

    # helper: next non-empty paragraph after a short section heading (robust across templates)
    def _next_after_heading(kw_norm):
        try:
            for i, p in enumerate(paras):
                tp = _ptext(p)
                if kw_norm in _norm(tp) and len(tp.strip()) <= 70:
                    for j in range(i + 1, min(i + 6, len(paras))):
                        if _ptext(paras[j]):
                            return paras[j]
        except Exception:
            pass
        return None

    # 2. receive paragraph: match text OR paragraph right after «استلام الملف» heading
    rp = None
    for p in paras:
        t = re.sub(r"\s+", " ", _norm(_ptext(p)))
        if ("تقدم" in t and "مكتبنا" in t) or "تقدم الي مكتبنا" in t or "تقدمت الي مكتبنا" in t:
            rp = p; break
    if rp is None:
        rp = _next_after_heading(_norm("استلام الملف"))
    if rp is not None:
        _rpars = F.get("receive_pars")
        if isinstance(_rpars, (list, tuple)) and len(_rpars) >= 2:
            set_para_text(rp, _rpars[0])
            _cur = rp
            for _rt in _rpars[1:]:
                _np = _insert_after(_cur, _rt)
                try:
                    set_para_text(_np, _rt)
                except Exception:
                    pass
                _cur = _np
        else:
            set_para_text(rp, F.get("receive_par", _ptext(rp)))

    # 3. inspection paragraph: match text OR paragraph right after «المعاينة الميدانية» heading
    ip = None
    for p in paras:
        t = re.sub(r"\s+", " ", _norm(_ptext(p)))
        if "انتقلنا رفقه" in t or "انتقلنا رفقة" in _ptext(p):
            ip = p; break
    if ip is None:
        ip = _next_after_heading(_norm("المعاينه الميدانيه"))
    if ip is not None:
        set_para_text(ip, F.get("inspect_par", _ptext(ip)))

    # 4. designation paragraph (+ extra parts lines)
    desig_p = None
    for p in paras:
        if "يتمثل العقار" in _ptext(p):
            desig_p = p
            break
    if desig_p is not None and F.get("designation"):
        # remove stale bullet/group lines inherited from the template after designation
        try:
            di_pos = paras.index(desig_p)
            stop_d = len(paras)
            for k in ("bounds", "legal_head", "parts_head", "end"):
                if head_idx.get(k) is not None and head_idx[k] > di_pos:
                    stop_d = min(stop_d, head_idx[k])
            for old_p in paras[di_pos + 1:stop_d]:
                ot = _ptext(old_p)
                if ot and (ot.lstrip().startswith(("-", "•", "–", "—", "*")) or "مجموعة ملكية رقم" in ot or "على المخطط القديم" in ot):
                    old_p._p.getparent().remove(old_p._p)
        except Exception:
            pass
        set_para_text(desig_p, F["designation"])
        anchor = desig_p
        for line in (F.get("parts") or []):
            if line.strip():
                anchor = _insert_after(anchor, line)
    elif F.get("parts") and head_idx.get("designation") is not None:
        anchor = paras[head_idx["designation"]]
        for line in F["parts"]:
            if line.strip():
                anchor = _insert_after(anchor, line)

    # 5. boundaries — exact side labels; diagonal parcels use «من الشمال الشرقي…» like models
    bparas = []
    for p in paras:
        tt = _ptext(p)
        if re.match(r"^\s*من\s+(?:الشمال|الجنوب|الشرق|الغرب|الشمال\s+الشرقي|الشمال\s+الغربي|الجنوب\s+الشرقي|الجنوب\s+الغربي)\s*[:：]", tt):
            bparas.append(p)
    bmap = F.get("boundaries") or {}
    # map each «من ...:» paragraph to ITS OWN side key (never zip by order: a missing side
    # used to shift the following values one paragraph up and leave the last one stale).
    for p in bparas:
        tt = _ptext(p)
        key = None
        for _k, _lb in sorted(BOUND_LABELS.items(), key=lambda kv: -len(kv[1])):
            if tt.strip().startswith(_lb):
                key = _k; break
        if not key:
            continue
        val = str(bmap.get(key) or "").strip()
        if val in ("أرض فضاء", "فضاء"):
            val = ""
        if not val:
            # vacant side → write nothing at all (remove the whole «من ...:» paragraph)
            try:
                p._p.getparent().remove(p._p)
            except Exception:
                pass
            continue
        set_labeled_para(p, BOUND_LABELS[key] + ":", " " + val + ".")

    # 5b. location sentence in "الموقع و الحدود"
    for p in paras:
        t = _norm(_ptext(p))
        if t.startswith("يتواجد العقار ببلديه") or t.startswith("يقع العقار ببلديه"):
            set_para_text(p, f"يتواجد العقار ببلدية و دائرة {F.get('daira','')}، ولاية {F.get('wilaya','')} و هو محدد كالآتي:")
            break

    # 6. legal paragraph = paragraph after الطبيعة القانونية heading (one paragraph per group)
    li = head_idx.get("legal_head")
    if li is not None:
        stop_l = len(paras)
        for k in ("bounds", "parts_head", "docs", "end"):
            if head_idx.get(k) is not None and head_idx[k] > li:
                stop_l = min(stop_l, head_idx[k])
        legal_block = [p for p in paras[li + 1:stop_l] if _ptext(p)]
        if legal_block and F.get("legal"):
            legal_lines = [x.strip() for x in str(F.get("legal")).splitlines() if x.strip()]
            if legal_lines:
                set_para_text(legal_block[0], legal_lines[0])
                anchor = legal_block[0]
                for _ln in legal_lines[1:]:
                    anchor = _insert_after(anchor, _ln)
                for stale in legal_block[1:]:
                    try:
                        stale._p.getparent().remove(stale._p)
                    except Exception:
                        pass

    # 7. documents section — ID card + levant plan are NOT «وثائق مقدمة» (user rule):
    # show the heading only when real attachments/contracts are listed.
    di = head_idx.get("docs")
    _raw_docs = [d.strip() for d in (F.get("docs") or []) if d and d.strip()]
    _keep_words = ("عقد", "بيع", "إيجار", "ملكية", "توثيق", "حكم", "قرار", "رخصة",
                   "شهادة", "وثيقة", "اتفاقية", "محضر", "سند", "فريضة", "قسيمة")
    _drop_words = ("بطاقة تعريف", "بطاقة التعريف", "مخطط الرفع", "الرفع الطبوغرافي", "رفع طبوغرافي",
                   "جواز السفر", "جواز سفر", "رخصة السياقة", "رخصة سياقة", "رخصة القيادة", "وثيقة الهوية")
    docs = []
    for _d in _raw_docs:
        _dl = _d.replace("ـ", "")
        if any(k in _dl for k in _drop_words):
            continue
        docs.append(_d)
    if di is not None:
        # determine end of docs block
        stop = len(paras)
        for k in ("inspect", "designation", "bounds", "end"):
            if head_idx.get(k) is not None and head_idx[k] > di:
                stop = min(stop, head_idx[k])
        block = [p for p in paras[di + 1:stop] if _ptext(p)]
        if docs:
            if block:
                set_para_text(block[0], docs[0])
                anchor = block[0]
                for d in docs[1:]:
                    anchor = _insert_after(anchor, d)
                for p in block[1:]:
                    p._p.getparent().remove(p._p)
            else:
                anchor = paras[di]
                for d in docs:
                    anchor = _insert_after(anchor, d)
        else:
            # remove docs lines AND the heading when no real documents/contracts were given
            for p in block:
                p._p.getparent().remove(p._p)
            try:
                paras[di]._p.getparent().remove(paras[di]._p)
            except Exception:
                pass
    elif docs:
        # insert docs heading + lines right before "التعيين" heading
        di_anchor = head_idx.get("designation", 0)
        if di_anchor > 0:
            prev = paras[di_anchor - 1]
            anchor = prev
            # insert heading by cloning the "التعيين" heading style
            from copy import deepcopy
            from docx.text.paragraph import Paragraph
            newp = deepcopy(paras[di_anchor]._p)
            prev._p.addnext(newp)
            hp = Paragraph(newp, prev._parent)
            for r in list(hp.runs):
                r._element.getparent().remove(r._element)
            hp.add_run("الوثائق المقدمة:")
            anchor = hp
            for d in docs:
                anchor = _insert_after(anchor, d)

    # 8. done date
    for p in paras:
        if "حرر بتاريخ" in p.text:
            set_para_text(p, f"حرر بتاريخ: {F.get('done_date','')}")
            break

    # 9. optional title line
    if F.get("title"):
        for p in paras:
            if p.text.strip() == "تقرير خبرة":
                set_para_text(p, F["title"])
                break

    _bold_numbers(doc)
    doc.save(out_path)
    return out_path
