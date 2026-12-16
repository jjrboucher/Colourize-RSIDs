import tkinter as tk
from tkinter import ttk, filedialog, colorchooser, messagebox, scrolledtext
import zipfile
import xml.etree.ElementTree as ET
import re
import os
import posixpath
import tempfile
import shutil
import logging
import atexit
import hashlib
import json
import io
import colorsys
import platform
import subprocess
import socket
import getpass
from datetime import datetime, timezone
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.shared import Pt, Inches
from lxml import etree as LET

try:
    import win32com.client
except ImportError:
    win32com = None

APP_NAME = 'Word rsidR Colorizer'
APP_VERSION = '2.0'

# ---------------------------------------------------------------------------
# Logger
# ---------------------------------------------------------------------------
logging.basicConfig(level=logging.DEBUG,
                    format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# ---------------------------------------------------------------------------
# Colour palette  (Microsoft Word–inspired)
# ---------------------------------------------------------------------------
C = {
    'ribbon_bg':         '#2B579A',
    'ribbon_btn_hover':  '#1E4480',
    'ribbon_btn_press':  '#16336B',
    'ribbon_fg':         '#FFFFFF',
    'sidebar_bg':        '#EFF3F8',
    'sidebar_border':    '#C7D3E8',
    'sidebar_header_bg': '#2B579A',
    'sidebar_header_fg': '#FFFFFF',
    'row_bg':            '#FFFFFF',
    'row_bg_alt':        '#F5F8FD',
    'row_hover':         '#DCE8F8',
    'row_border':        '#D6E0EF',
    'row_fg':            '#1A1A1A',
    'swatch_empty':      '#E0E0E0',
    'reset_fg':          '#2B579A',
    'preview_bg':        '#F1F1F1',
    'page_bg':           '#FFFFFF',
    'page_shadow':       '#CCCCCC',
    'status_bg':         '#2B579A',
    'status_fg':         '#FFFFFF',
    'app_bg':            '#F3F3F3',
    'divider':           '#C7D3E8',
    'text_muted':        '#5A6A80',
}

# ---------------------------------------------------------------------------
# Story parts: body, headers, footers, footnotes, endnotes and comments
# ---------------------------------------------------------------------------
# Version 1.6 reads and writes every part of the package that holds visible
# text, using structured XML (lxml, installed with python-docx). Earlier
# versions edited word/document.xml only, with regular expressions.
W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
MC_NS = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
# Namespaces Word uses for comment and tracked-change details (v1.9 timeline).
W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml'
W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml'
W16CID_NS = 'http://schemas.microsoft.com/office/word/2016/wordml/cid'
W16CEX_NS = 'http://schemas.microsoft.com/office/word/2018/wordml/cex'
W16DU_NS = 'http://schemas.microsoft.com/office/word/2023/wordml/word16du'
# Parts that describe comments further, read when present (Word's own names).
COMMENT_DETAIL_PARTS = {'ids': 'word/commentsIds.xml',
                        'extensible': 'word/commentsExtensible.xml',
                        'extended': 'word/commentsExtended.xml'}


def _w(tag):
    return f'{{{W_NS}}}{tag}'


MC_FALLBACK = f'{{{MC_NS}}}Fallback'

# Relationship types (last segment of the Type URI) of the parts that hold
# visible text, and the order in which they are shown in preview and report.
STORY_KINDS = ('header', 'footer', 'footnotes', 'endnotes', 'comments')
KIND_ORDER = {'body': 0, 'header': 1, 'footer': 2,
              'footnotes': 3, 'endnotes': 4, 'comments': 5}
KIND_HEADINGS = {'body': 'Body', 'footnotes': 'Footnotes',
                 'endnotes': 'Endnotes', 'comments': 'Comments'}

# Child elements of w:rPr in the order the schema requires (CT_RPr). w:color
# must follow the elements listed before it, or Word may reject the file.
RPR_ORDER = ['rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps',
             'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint',
             'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing',
             'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u', 'effect',
             'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang',
             'eastAsianLayout', 'specVanish', 'oMath']
_RPR_BEFORE_COLOR = {_w(t) for t in RPR_ORDER[:RPR_ORDER.index('color')]}

_SEQ_RE = re.compile(r'\bSEQ\s+([^\s\\]+)', re.IGNORECASE)


def _parse_xml(data):
    """Parse XML bytes from the package without resolving entities or
    touching the network (the document is untrusted evidence)."""
    parser = LET.XMLParser(resolve_entities=False, no_network=True)
    return LET.fromstring(data, parser)


def _serialize_xml(root):
    return LET.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True)


def _natural_key(name):
    return [int(t) if t.isdigit() else t for t in re.split(r'(\d+)', name)]


def _discover_story_parts(zf):
    """Return [(part_name, kind, relationship_id)] for every text-bearing
    part, found through word/_rels/document.xml.rels."""
    parts = [('word/document.xml', 'body', None)]
    try:
        rels = _parse_xml(zf.read('word/_rels/document.xml.rels'))
    except KeyError:
        return parts
    names = set(zf.namelist())
    found = []
    for rel in rels.iter(f'{{{PKG_REL_NS}}}Relationship'):
        if rel.get('TargetMode') == 'External':
            continue
        kind = (rel.get('Type') or '').rsplit('/', 1)[-1]
        if kind not in STORY_KINDS:
            continue
        target = rel.get('Target') or ''
        if target.startswith('/'):
            name = target.lstrip('/')
        else:
            name = posixpath.normpath(posixpath.join('word', target))
        if name in names:
            found.append((name, kind, rel.get('Id')))
    found.sort(key=lambda t: (KIND_ORDER[t[1]], _natural_key(t[0])))
    return parts + found


def _header_footer_labels(body_root, found_parts):
    """Describe where each header and footer is used, for example
    'Header (section 1, first page)'."""
    rid_to_name = {rid: name for name, kind, rid in found_parts
                   if kind in ('header', 'footer')}
    type_words = {'default': 'default', 'first': 'first page', 'even': 'even pages'}
    uses = {}
    section = 0
    for sect in body_root.iter(_w('sectPr')):
        parent = sect.getparent()
        if parent is not None and parent.tag == _w('sectPrChange'):
            continue  # a record of earlier section properties, not a section
        section += 1
        for ref in sect:
            if ref.tag not in (_w('headerReference'), _w('footerReference')):
                continue
            name = rid_to_name.get(ref.get(f'{{{R_NS}}}id'))
            if name:
                kind = ref.get(_w('type'), 'default')
                uses.setdefault(name, []).append(
                    f'section {section}, {type_words.get(kind, kind)}')
    labels = {}
    for name, kind, _rid in found_parts:
        if kind in ('header', 'footer'):
            title = kind.capitalize()
            where = uses.get(name)
            labels[name] = (f'{title} ({"; ".join(where)})' if where else
                            f'{title} ({posixpath.basename(name)}, not used by any section)')
    return labels


def _caption_style_ids(zf):
    """Style IDs of the built-in Caption style (its ID can differ by language)."""
    ids = set()
    try:
        root = _parse_xml(zf.read('word/styles.xml'))
    except KeyError:
        return {'Caption'}
    for style in root.iter(_w('style')):
        name = style.find(_w('name'))
        if name is not None and (name.get(_w('val')) or '').strip().lower() == 'caption':
            ids.add(style.get(_w('styleId')))
    return ids or {'Caption'}


def _walk(elem):
    """Yield elem and its descendants in document order, skipping
    mc:Fallback content, which repeats the mc:Choice content for older
    readers and would otherwise be shown and counted twice."""
    yield elem
    for child in elem:
        if isinstance(child.tag, str) and child.tag != MC_FALLBACK:
            yield from _walk(child)


def _owning_paragraph(elem):
    return next(elem.iterancestors(_w('p')), None)


def _effective_rsid(run):
    """The run's own w:rsidR, otherwise its paragraph's w:rsidR."""
    rsid = run.get(_w('rsidR'))
    if rsid:
        return rsid
    para = _owning_paragraph(run)
    return para.get(_w('rsidR')) if para is not None else None


def _in_fallback(elem):
    return any(a.tag == MC_FALLBACK for a in elem.iterancestors())


def _paragraph_runs(para):
    """Runs belonging to this paragraph itself: not to a text box inside it,
    and not to an mc:Fallback copy."""
    runs = []
    for run in para.iter(_w('r')):
        for anc in run.iterancestors():
            if anc.tag == MC_FALLBACK:
                break
            if anc.tag == _w('p'):
                if anc is para:
                    runs.append(run)
                break
    return runs


def _run_text(run):
    """Visible text of a run, in order. Deleted text (w:delText) and field
    codes (w:instrText) are not visible and are left out."""
    out = []
    for child in run:
        tag = child.tag
        if tag == _w('t'):
            out.append(child.text or '')
        elif tag == _w('tab'):
            out.append('\t')
        elif tag in (_w('br'), _w('cr')):
            out.append('\n')
        elif tag == _w('noBreakHyphen'):
            out.append('-')
    return ''.join(out)


def _caption_label(para, caption_ids):
    """'Caption (Figure)' or 'Caption (Table)' when the paragraph holds a SEQ
    field (as Insert Caption creates), 'Caption' when it only uses the Caption
    style, otherwise None."""
    instr = []
    for el in para.iter(_w('instrText'), _w('fldSimple')):
        if _owning_paragraph(el) is not para or _in_fallback(el):
            continue
        if el.tag == _w('instrText'):
            instr.append(el.text or '')
        else:
            instr.append(el.get(_w('instr')) or '')
    match = _SEQ_RE.search(' '.join(instr))
    if match:
        return f'Caption ({match.group(1)})'
    pstyle = para.find(f'{_w("pPr")}/{_w("pStyle")}')
    if pstyle is not None and pstyle.get(_w('val')) in caption_ids:
        return 'Caption'
    return None


def _formatting_changes(runs):
    """[(text, typed_in, formatted_in)] for runs whose w:rsidRPr (the session
    in which the run's formatting last changed) differs from the run's
    effective w:rsidR (the session the application colours by). Adjacent
    runs with the same pair of sessions are merged."""
    out, last = [], None
    for run in runs:
        text = _run_text(run)
        formatted = run.get(_w('rsidRPr'))
        typed = _effective_rsid(run)
        if not text or not formatted or formatted == typed:
            last = None
            continue
        if last is not None and out[last][1:] == (typed, formatted):
            out[last] = (out[last][0] + text, typed, formatted)
        else:
            out.append((text, typed, formatted))
            last = len(out) - 1
    return [entry for entry in out if entry[0].strip()]


def _deleted_formatting(runs):
    """[(text, typed in, formatted in, deleted in)] for deleted runs whose
    w:rsidRPr differs from their effective rsidR."""
    out = []
    for run in runs:
        text, fmt = _deleted_text(run), run.get(_w('rsidRPr'))
        typed = _effective_rsid(run)
        if text.strip() and fmt and fmt != typed:
            out.append((text, typed, fmt, run.get(_w('rsidDel')) or ''))
    return out


def _describe_textless_paragraph(para, deleted=None):
    """What a paragraph without visible text holds."""
    if deleted:
        text = ''.join(d[0] for d in deleted).strip()
        who = sorted({d[2] for d in deleted if d[2]})
        return (f'only text deleted with Track Changes ({_excerpt(text, 60)}), deleted in '
                f'{", ".join(who) or "an unrecorded session"}')
    def own(elem):
        return _owning_paragraph(elem) is para and not _in_fallback(elem)
    found = []
    if any(own(e) for e in para.iter(_w('drawing'), _w('pict'), _w('object'))):
        found.append('picture, shape or object')
    breaks = {e.get(_w('type')) for e in para.iter(_w('br')) if own(e)}
    if 'page' in breaks:
        found.append('page break')
    if 'column' in breaks:
        found.append('column break')
    if para.find(f'{_w("pPr")}/{_w("sectPr")}') is not None:
        found.append('section break')
    return ', '.join(found) or 'nothing (blank line)'


RSID_ATTRIBUTE_MEANINGS = (
    ('rsidR', 'paragraph mark or run inserted'),
    ('rsidRPr', 'run formatting changed'),
    ('rsidP', 'paragraph formatting changed'),
    ('rsidRDefault', 'default for the runs of a paragraph'),
    ('rsidDel', 'text deleted (tracked changes)'),
    ('rsidTr', 'table row properties'),
    ('rsidSect', 'section properties'),
)


def _rsid_attribute_usage(parts):
    """{rsid: {attribute name: count}} for every w:rsid* attribute in the parts."""
    prefix = f'{{{W_NS}}}rsid'
    usage = {}
    for part in parts:
        for el in _walk(part['root']):
            for key, val in el.attrib.items():
                if key.startswith(prefix):
                    name = key.split('}', 1)[1]
                    counts = usage.setdefault(val, {})
                    counts[name] = counts.get(name, 0) + 1
    return usage


_REF_KINDS = {_w('footnoteReference'): 'footnotes',
              _w('endnoteReference'): 'endnotes',
              _w('commentReference'): 'comments'}


def _records_in(container, part_name, heading, item, caption_ids,
                page_ref=None, main_story=False, ref_map=None):
    """One record per paragraph with visible text inside *container*.

    A record says where the paragraph is (heading, item, table cell, text box,
    caption), how to find its page, its paragraph number and its text as
    (text, effective rsidR) segments.
    """
    records = []
    table_numbers, table_rows, row_cells, box_counts = {}, {}, {}, {}
    main_no = local_no = 0
    for el in _walk(container):
        if el.tag == _w('tbl'):
            table_numbers[el] = len(table_numbers) + 1
            continue
        if el.tag != _w('p'):
            continue

        chain, box = [], None
        for anc in el.iterancestors():
            if anc is container:
                break
            if anc.tag == _w('tc'):
                row = next(anc.iterancestors(_w('tr')), None)
                tbl = next(anc.iterancestors(_w('tbl')), None)
                if row is None or tbl is None:
                    continue
                if tbl not in table_rows:
                    table_rows[tbl] = [r for r in tbl.iter(_w('tr'))
                                       if next(r.iterancestors(_w('tbl')), None) is tbl]
                if row not in row_cells:
                    row_cells[row] = [c for c in row.iter(_w('tc'))
                                      if next(c.iterancestors(_w('tr')), None) is row]
                chain.append(f'Table {table_numbers.get(tbl, "?")}, '
                             f'row {table_rows[tbl].index(row) + 1}, '
                             f'cell {row_cells[row].index(anc) + 1}')
            elif anc.tag == _w('txbxContent'):
                if box is None:
                    box = anc
                chain.append('Text box')
        chain.reverse()

        if box is None and main_story:
            main_no += 1
            para_no, pref = str(main_no), ('body', main_no)
            for ref in el.iter(*_REF_KINDS):
                ref_map.setdefault((_REF_KINDS[ref.tag], ref.get(_w('id'))), main_no)
        elif box is not None:
            box_counts[box] = box_counts.get(box, 0) + 1
            para_no = f'{box_counts[box]} (text box)'
            if main_story:
                pref = ('body', main_no)  # page of the paragraph that anchors the box
                chain = [c if c != 'Text box' else f'Text box in paragraph {main_no}' for c in chain]
            else:
                pref = page_ref
        else:
            local_no += 1
            para_no, pref = str(local_no), page_ref

        caption = _caption_label(el, caption_ids)
        if caption:
            chain.append(caption)

        runs = _paragraph_runs(el)
        segments = [(_run_text(r), _effective_rsid(r)) for r in runs]
        rpr_same = [(_run_text(r), _effective_rsid(r)) for r in runs
                    if _run_text(r) and r.get(_w('rsidRPr'))
                    and r.get(_w('rsidRPr')) == _effective_rsid(r)]
        segments = [(t, r) for t, r in segments if t]
        has_text = bool(''.join(t for t, _ in segments).strip())
        deleted = _deleted_segments(runs)  # v2.0-dev.6: text deleted with Track Changes
        mark_del = el.find(f'{_w("pPr")}/{_w("rPr")}/{_w("del")}')
        pstyle = el.find(f'{_w("pPr")}/{_w("pStyle")}')
        context = ', '.join(chain)
        location = item or heading
        if context:
            location = f'{location} – {context}'
        records.append({
            'part': part_name, 'heading': heading, 'item': item,
            'context': context, 'location': location, 'page_ref': pref,
            'para': para_no, 'para_rsid': el.get(_w('rsidR')),
            'segments': segments, 'has_text': has_text,
            # Edits the application does not colourize (listed in the report):
            'fmt_runs': _formatting_changes(runs) if has_text else [],
            'rsid_p': el.get(_w('rsidP')),
            'style': pstyle.get(_w('val')) if pstyle is not None else None,
            'contains': None if has_text else _describe_textless_paragraph(el, deleted),
            'deleted': deleted, 'all_segments': _all_segments(runs) if deleted else None,
            'fmt_deleted': _deleted_formatting(runs) if deleted else [],
            'mark_deleted': (el.get(_w('rsidDel')) or '') if mark_del is not None else None,
            # v1.9: the paragraph element (to place tracked changes and
            # comments) and runs whose w:rsidRPr equals their effective rsidR.
            'p': el, 'rpr_same': rpr_same,
        })
    return records


def _collect_story_records(parts, caption_ids):
    """Records for every story part, in preview/report order, and a map
    from (note or comment kind, id) to the body paragraph holding its mark."""
    records, ref_map = [], {}
    for part in parts:
        kind, root, name = part['kind'], part['root'], part['name']
        if kind == 'body':
            body = root.find(_w('body'))
            if body is not None:
                records += _records_in(body, name, 'Body', '', caption_ids,
                                       main_story=True, ref_map=ref_map)
        elif kind in ('header', 'footer'):
            records += _records_in(root, name, part['label'], '', caption_ids)
        elif kind in ('footnotes', 'endnotes'):
            word = 'Footnote' if kind == 'footnotes' else 'Endnote'
            number = 0
            for note in root.findall(_w(kind[:-1])):
                if note.get(_w('type')) not in (None, 'normal'):
                    continue  # separators and continuation notices
                number += 1
                records += _records_in(note, name, part['label'], f'{word} {number}',
                                       caption_ids, page_ref=(kind, note.get(_w('id'))))
        elif kind == 'comments':
            for comment in root.findall(_w('comment')):
                cid = comment.get(_w('id'))
                author = comment.get(_w('author')) or 'unknown author'
                records += _records_in(comment, name, part['label'],
                                       f'Comment {cid} – {author}', caption_ids,
                                       page_ref=('comments', cid))
    return records, ref_map


def _deletion_of(run):
    """('Deleted' or 'Moved away', author, date) for a run inside w:del or
    w:moveFrom, else None. A run holding w:delText outside them counts as deleted."""
    for anc in run.iterancestors():
        if anc.tag == _w('del'):
            return 'Deleted', anc.get(_w('author')) or '', anc.get(_w('date')) or ''
        if anc.tag == _w('moveFrom'):
            return 'Moved away', anc.get(_w('author')) or '', anc.get(_w('date')) or ''
        if anc.tag == _w('p'):
            break
    if run.find(_w('delText')) is not None:
        return 'Deleted', '', ''
    return None


def _deleted_segments(runs):
    """[(text, typed in, deleted in, kind)] for the text of these runs deleted
    with Track Changes (w:delText in w:del or w:moveFrom), adjacent runs with
    the same sessions combined. Typed in is the run's effective rsidR, the
    same rule as for visible text; deleted in is its w:rsidDel."""
    out, joinable = [], False
    for run in runs:
        text = _deleted_text(run)
        if not text:
            if _run_text(run):
                joinable = False  # visible text between two deletions keeps them apart
            continue
        how = _deletion_of(run) or ('Deleted', '', '')
        key = (_effective_rsid(run), run.get(_w('rsidDel')), how[0])
        if joinable and out and out[-1][1:] == key:
            out[-1] = (out[-1][0] + text,) + key
        else:
            out.append((text,) + key)
        joinable = True
    return out


def _all_segments(runs):
    """[(text, typed in, deleted in or None)] for visible and deleted text in
    reading order; deleted in is '' for a deletion without w:rsidDel."""
    out = []
    for run in runs:
        vis, gone = _run_text(run), _deleted_text(run)
        if vis:
            out.append((vis, _effective_rsid(run), None))
        if gone:
            out.append((gone, _effective_rsid(run), run.get(_w('rsidDel')) or ''))
    return out


def _deleted_text(run):
    """Text of a run deleted with Track Changes on (w:delText)."""
    out = []
    for child in run:
        if child.tag == _w('delText'):
            out.append(child.text or '')
        elif child.tag == _w('tab'):
            out.append('\t')
    return ''.join(out)


# Elements Word writes for changes made with Track Changes on. Each carries
# w:author and, normally, w:date.
TRACKED_CHANGES = {
    'ins': 'Text inserted', 'del': 'Text deleted',
    'moveFrom': 'Text moved (from here)', 'moveTo': 'Text moved (to here)',
    'rPrChange': 'Text formatting changed', 'pPrChange': 'Paragraph formatting changed',
    'sectPrChange': 'Section formatting changed', 'tblPrChange': 'Table formatting changed',
    'trPrChange': 'Table row formatting changed', 'tcPrChange': 'Table cell formatting changed',
    'cellIns': 'Table cell inserted', 'cellDel': 'Table cell deleted',
}


def _tracked_change_events(parts, rec_by_p):
    """One event per tracked change in every story part: its kind, author,
    date as recorded (w:date), UTC date where Word also wrote one
    (w16du:dateUtc), the sessions of the text concerned and that text.
    Adjacent changes of the same kind, author and date in one paragraph are
    combined."""
    events = []
    for part in parts:
        for el in _walk(part['root']):
            if not isinstance(el.tag, str) or not el.tag.startswith(f'{{{W_NS}}}'):
                continue
            name = el.tag.split('}', 1)[1]
            if name not in TRACKED_CHANGES:
                continue
            kind = TRACKED_CHANGES[name]
            parent = el.getparent()
            para = _owning_paragraph(el)
            runs = [r for r in el.iter(_w('r')) if not _in_fallback(r)]
            if name in ('ins', 'del') and parent is not None and parent.tag == _w('rPr'):
                # w:ins or w:del in a paragraph mark's properties.
                kind = 'Paragraph mark inserted' if name == 'ins' else 'Paragraph mark deleted'
                text = ''
                sessions = {para.get(_w('rsidR')) if name == 'ins' else para.get(_w('rsidDel'))} \
                    if para is not None else set()
            elif name in ('ins', 'moveTo'):
                text = ''.join(_run_text(r) for r in runs)
                sessions = {_effective_rsid(r) for r in runs if _run_text(r)}
            elif name in ('del', 'moveFrom'):
                text = ''.join(_deleted_text(r) for r in runs)
                sessions = {r.get(_w('rsidDel')) for r in runs}
            elif name == 'rPrChange':
                run = parent.getparent() if parent is not None else None
                if run is not None and run.tag == _w('r'):
                    text = _run_text(run) or _deleted_text(run)
                    sessions = {run.get(_w('rsidRPr'))}
                else:
                    text, sessions = '', set()
            elif name == 'pPrChange' and para is not None:
                text = ''.join(_run_text(r) for r in _paragraph_runs(para))
                sessions = {para.get(_w('rsidP'))}
            else:
                text, sessions = '', set()
            rec = rec_by_p.get(id(para)) if para is not None else None
            event = {'kind': kind, 'author': el.get(_w('author')) or '',
                     'date': el.get(_w('date')) or '',
                     'utc': el.get(f'{{{W16DU_NS}}}dateUtc') or '',
                     'sessions': {s for s in sessions if s}, 'text': text,
                     'rec': rec, 'part': part['name']}
            last = events[-1] if events else None
            if (last is not None and last['rec'] is rec and rec is not None
                    and all(last[k] == event[k] for k in ('kind', 'author', 'date', 'utc'))):
                last['text'] += text
                last['sessions'] |= event['sessions']
            else:
                events.append(event)
    return events


def _comment_events(parts, detail_roots, rec_by_p):
    """One event per comment: author, date as recorded, UTC date from
    word/commentsExtensible.xml where present, whether it is a reply or
    marked done (word/commentsExtended.xml), its text and the sessions of
    that text."""
    w14_para = f'{{{W14_NS}}}paraId'
    ext, ids, cex = (detail_roots.get(k) for k in ('extended', 'ids', 'extensible'))
    extended = {}
    if ext is not None:
        for ce in ext.iter(f'{{{W15_NS}}}commentEx'):
            extended[ce.get(f'{{{W15_NS}}}paraId')] = (ce.get(f'{{{W15_NS}}}paraIdParent'),
                                                       ce.get(f'{{{W15_NS}}}done'))
    durable = {}
    if ids is not None:
        for ci in ids.iter(f'{{{W16CID_NS}}}commentId'):
            durable[ci.get(f'{{{W16CID_NS}}}paraId')] = ci.get(f'{{{W16CID_NS}}}durableId')
    utc_by_durable = {}
    if cex is not None:
        for ce in cex.iter(f'{{{W16CEX_NS}}}commentExtensible'):
            utc_by_durable[ce.get(f'{{{W16CEX_NS}}}durableId')] = ce.get(f'{{{W16CEX_NS}}}dateUtc')
    events = []
    for part in parts:
        if part['kind'] != 'comments':
            continue
        for comment in part['root'].findall(_w('comment')):
            paras = [p for p in comment.iter(_w('p')) if not _in_fallback(p)]
            runs = [r for p in paras for r in _paragraph_runs(p)]
            para_ids = [p.get(w14_para) for p in paras if p.get(w14_para)]
            last_id = para_ids[-1] if para_ids else None
            parent_id, done = extended.get(last_id, (None, None))
            kind = 'Comment reply' if parent_id else 'Comment'
            if done == '1':
                kind += ' (marked done)'
            utc = utc_by_durable.get(durable.get(last_id)) if last_id else None
            events.append({
                'kind': kind, 'author': comment.get(_w('author')) or '',
                'date': comment.get(_w('date')) or '', 'utc': utc or '',
                'sessions': {_effective_rsid(r) for r in runs if _run_text(r)} - {None},
                'text': '\n'.join(''.join(_run_text(r) for r in _paragraph_runs(p)) for p in paras).strip(),
                'rec': rec_by_p.get(id(paras[0])) if paras else None,
                'part': part['name']})
    return events


def _add_table(doc, headers, rows, size=None, widths=None):
    """A report table with a header row; size sets the font size in points,
    widths the column widths in inches. For the HTML report the rows are
    kept as data; size and widths apply to Word only."""
    rows = list(rows)
    if isinstance(doc, _ReportTee):
        tables = [_add_table(d, headers, rows, size, widths) for d in doc.docs]
        return next((t for t in tables if t is not None), None)
    if isinstance(doc, _HtmlDoc):
        doc.add_table_data(headers, rows)
        return None
    t = doc.add_table(rows=1, cols=len(headers))
    t.style = 'Table Grid'
    for cell, title in zip(t.rows[0].cells, headers):
        cell.text = title
    for row in rows:
        for cell, value in zip(t.add_row().cells, row):
            cell.text = str(value)
    if widths:
        t.autofit = False
        for column, width in zip(t.columns, widths):
            column.width = Inches(width)
        for r in t.rows:
            for cell, width in zip(r.cells, widths):
                cell.width = Inches(width)
    if size:
        for r in t.rows:
            for cell in r.cells:
                for para in cell.paragraphs:
                    for run in para.runs:
                        run.font.size = Pt(size)
    return t


def _set_orientation(doc, landscape):
    """Start a new page in landscape or portrait orientation (Word only)."""
    if isinstance(doc, _ReportTee):
        for d in doc.docs:
            _set_orientation(d, landscape)
        return
    if isinstance(doc, _HtmlDoc):
        return
    current = doc.sections[-1]
    width, height = current.page_width, current.page_height
    section = doc.add_section(WD_SECTION.NEW_PAGE)
    section.orientation = WD_ORIENT.LANDSCAPE if landscape else WD_ORIENT.PORTRAIT
    if (width < height) == landscape:
        width, height = height, width
    section.page_width, section.page_height = width, height


def _excerpt(text, limit=120):
    text = ' '.join(text.split())
    return text if len(text) <= limit else text[:limit].rstrip() + '\u2026'


def _pages_text(pages):
    """'4', '2–7', '—' (headers and footers only) or '?'."""
    nums = sorted(p for p in pages if isinstance(p, int))
    if nums:
        text = str(nums[0]) if nums[0] == nums[-1] else f'{nums[0]}\u2013{nums[-1]}'
        return text + (' (some ?)' if '?' in pages else '')
    if '?' in pages:
        return '?'
    return '\u2014' if pages else ''


def _set_run_colour(run, hex_color):
    """Give a run a direct colour, replacing any colour (including a theme
    colour) it already has, and keeping w:rPr in schema order."""
    rpr = run.find(_w('rPr'))
    if rpr is None:
        rpr = LET.Element(_w('rPr'))
        run.insert(0, rpr)
    for old in rpr.findall(_w('color')):
        rpr.remove(old)
    color = LET.Element(_w('color'))
    color.set(_w('val'), hex_color)
    position = 0
    for index, child in enumerate(rpr):
        if child.tag in _RPR_BEFORE_COLOR:
            position = index + 1
    rpr.insert(position, color)


def _colour_story_part(root, color_map):
    """Colour every run whose effective rsidR has a colour, including runs in
    mc:Fallback copies so older readers show the same colours.

    Returns (runs coloured, text runs coloured); the second count leaves out
    runs with no visible text and mc:Fallback copies.
    """
    runs = text_runs = deleted_runs = 0
    for run in root.iter(_w('r')):
        colour = color_map.get(_effective_rsid(run))
        if colour is None:
            continue
        _set_run_colour(run, colour)
        runs += 1
        if _run_text(run).strip() and not _in_fallback(run):
            text_runs += 1
        elif _deleted_text(run).strip() and not _in_fallback(run):
            deleted_runs += 1
    return runs, text_runs, deleted_runs

# ---------------------------------------------------------------------------
# Forensic helpers
# ---------------------------------------------------------------------------
CORE_NS = {
    'cp':      'http://schemas.openxmlformats.org/package/2006/metadata/core-properties',
    'dc':      'http://purl.org/dc/elements/1.1/',
    'dcterms': 'http://purl.org/dc/terms/',
}
APP_NS_URI = 'http://schemas.openxmlformats.org/officeDocument/2006/extended-properties'

def _compute_file_hashes(path):
    """Return a dict with sha256, md5 and size for the file at *path*."""
    sha256 = hashlib.sha256()
    md5 = hashlib.md5()
    size = 0
    with open(path, 'rb') as f:
        for chunk in iter(lambda: f.read(65536), b''):
            sha256.update(chunk)
            md5.update(chunk)
            size += len(chunk)
    return {
        'sha256': sha256.hexdigest().upper(),
        'md5':    md5.hexdigest().upper(),
        'size':   size,
    }

def _get_text(parent, xpath, ns):
    """Helper: return the .text of the first matching element, or None."""
    if parent is None:
        return None
    elem = parent.find(xpath, ns)
    if elem is None or elem.text is None:
        return None
    return elem.text.strip() or None

def _extract_core_metadata(extracted_dir):
    """Parse docProps/core.xml; returns a dict. Missing fields are None."""
    path = os.path.join(extracted_dir, 'docProps', 'core.xml')
    meta = {
        'title':            None,
        'subject':          None,
        'creator':          None,
        'keywords':         None,
        'description':      None,
        'last_modified_by': None,
        'revision':         None,
        'created':          None,
        'modified':         None,
        'category':         None,
        'content_status':   None,
        'last_printed':     None,
    }
    if not os.path.isfile(path):
        return meta
    try:
        root = ET.parse(path).getroot()
        meta['title']            = _get_text(root, 'dc:title',           CORE_NS)
        meta['subject']          = _get_text(root, 'dc:subject',         CORE_NS)
        meta['creator']          = _get_text(root, 'dc:creator',         CORE_NS)
        meta['keywords']         = _get_text(root, 'cp:keywords',        CORE_NS)
        meta['description']      = _get_text(root, 'dc:description',     CORE_NS)
        meta['last_modified_by'] = _get_text(root, 'cp:lastModifiedBy',  CORE_NS)
        meta['revision']         = _get_text(root, 'cp:revision',         CORE_NS)
        meta['created']          = _get_text(root, 'dcterms:created',    CORE_NS)
        meta['modified']         = _get_text(root, 'dcterms:modified',   CORE_NS)
        meta['category']         = _get_text(root, 'cp:category',        CORE_NS)
        meta['content_status']   = _get_text(root, 'cp:contentStatus',   CORE_NS)
        meta['last_printed']     = _get_text(root, 'cp:lastPrinted',     CORE_NS)
    except Exception as exc:
        logger.warning(f'Failed to parse core.xml: {exc}')
    return meta

def _extract_app_metadata(extracted_dir):
    """Parse docProps/app.xml; returns a dict. Missing fields are None."""
    path = os.path.join(extracted_dir, 'docProps', 'app.xml')
    fields = ['Application', 'AppVersion', 'Company', 'Manager',
              'Template', 'TotalTime', 'Pages', 'Words', 'Characters',
              'CharactersWithSpaces', 'Lines', 'Paragraphs', 'DocSecurity']
    meta = {f: None for f in fields}
    if not os.path.isfile(path):
        return meta
    try:
        root = ET.parse(path).getroot()
        ns = {'a': APP_NS_URI}
        for f in fields:
            meta[f] = _get_text(root, f'a:{f}', ns)
    except Exception as exc:
        logger.warning(f'Failed to parse app.xml: {exc}')
    return meta

def _format_value(v):
    """Render a metadata value for the log; show '(not set)' if blank."""
    if v is None or v == '':
        return '(not set)'
    return v

def _now_utc_iso():
    return datetime.now(timezone.utc).strftime('%Y-%m-%d %H:%M:%S UTC')

def _now_utc_filename_stamp():
    return datetime.now(timezone.utc).strftime('%Y%m%d-%H%M%S')

def _hex_to_rgb_triple(hex_color):
    """Convert '#RRGGBB' to '(R, G, B)' string."""
    h = hex_color.lstrip('#')
    try:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        return f'({r}, {g}, {b})'
    except Exception:
        return '(?, ?, ?)'

def _relative_luminance(r, g, b):
    """WCAG relative luminance for 0–1 RGB components."""
    def lin(c):
        return c / 12.92 if c <= 0.03928 else ((c + 0.055) / 1.055) ** 2.4
    return 0.2126 * lin(r) + 0.7152 * lin(g) + 0.0722 * lin(b)

AUTO_COLOUR_METHOD = ('hue from MD5(rsid); lightness reduced until contrast '
                      'with white is at least 4.5:1')

def _auto_colour_for_rsid(rsid):
    """Return a deterministic '#RRGGBB' colour for *rsid*.

    The same rsid always gets the same colour, in every document and every
    session, so an editing session can be recognised across files. The hue
    comes from an MD5 hash of the rsid (so similar rsids do not get similar
    colours); saturation is kept high so the text is clearly coloured, and
    lightness is lowered until the colour has at least 4.5:1 contrast against
    a white page (the WCAG level for body text).
    """
    digest = hashlib.md5(rsid.strip().upper().encode('ascii', 'ignore')).digest()
    hue = int.from_bytes(digest[0:2], 'big') / 65536.0
    sat = 0.70 + (digest[2] / 255.0) * 0.25          # 0.70 – 0.95
    light = 0.30 + (digest[3] / 255.0) * 0.15        # 0.30 – 0.45
    while True:
        rgb = [round(c * 255) for c in colorsys.hls_to_rgb(hue, light, sat)]
        lum = _relative_luminance(*(c / 255.0 for c in rgb))
        if 1.05 / (lum + 0.05) >= 4.5 or light <= 0.05:
            break
        light -= 0.02
    return '#{:02X}{:02X}{:02X}'.format(*rgb)

def _section(title):
    """Format a forensic-style section banner."""
    dashes = '-' * max(0, 80 - len(title) - 6)
    return f'----- {title} {dashes}'

# ---------------------------------------------------------------------------
# Custom widgets
# ---------------------------------------------------------------------------
# ── v2.0: editor check, session classes, metadata checks, hidden text,
# language and font, and file paths ────────────────────────────────────────

# Session values written by Hancom Office whatever the session (Joun et al. 2018).
HANCOM_RSIDS = {'002764DB', '00506824'}

# Word's highlight colour names (ST_HighlightColor) as hex.
HIGHLIGHT_HEX = {
    'black': '000000', 'blue': '0000FF', 'cyan': '00FFFF', 'green': '00FF00',
    'magenta': 'FF00FF', 'red': 'FF0000', 'yellow': 'FFFF00', 'white': 'FFFFFF',
    'darkBlue': '000080', 'darkCyan': '008080', 'darkGreen': '008000',
    'darkMagenta': '800080', 'darkRed': '800000', 'darkYellow': '808000',
    'darkGray': '808080', 'lightGray': 'C0C0C0'}

# Text smaller than this (in points) is reported as hard to see.
TINY_FONT_PT = 3

# Field codes that name another file or address.
_FIELD_PATH_RE = re.compile(
    r'^\s*(INCLUDEPICTURE|INCLUDETEXT|LINK|HYPERLINK|DDEAUTO|DDE|IMPORT|RD)\b\s*(.*)$',
    re.IGNORECASE | re.DOTALL)
_USER_FOLDER_RE = re.compile(r'[\\/](?:Users|Documents and Settings|home)[\\/]([^\\/:*?"<>|]+)',
                             re.IGNORECASE)


def _local(tag):
    return tag.split('}', 1)[1] if isinstance(tag, str) and '}' in tag else tag


def _on(elem):
    """True for a w:onOffType element that is present and not switched off."""
    if elem is None:
        return False
    return (elem.get(_w('val')) or 'true').lower() not in ('false', '0', 'off')


class _StyleResolver:
    """Run properties as Word applies them: the run's own w:rPr, then its
    character style, then its paragraph's style, then the document defaults,
    following w:basedOn. Table styles, themes and conditional formatting are
    not applied."""

    def __init__(self, styles_root):
        self.styles = {}
        self.default_rpr = None
        self.default_para = None
        if styles_root is None:
            return
        for st in styles_root.iter(_w('style')):
            sid = st.get(_w('styleId'))
            if sid:
                self.styles[sid] = st
            if st.get(_w('type')) == 'paragraph' and st.get(_w('default')) in ('1', 'true', 'on'):
                self.default_para = sid
        self.default_rpr = styles_root.find(f'{_w("docDefaults")}/{_w("rPrDefault")}/{_w("rPr")}')

    def _chain(self, sid):
        seen = []
        while sid and sid in self.styles and sid not in seen:
            seen.append(sid)
            based = self.styles[sid].find(_w('basedOn'))
            sid = based.get(_w('val')) if based is not None else None
        return [self.styles[s].find(_w('rPr')) for s in seen]

    def rpr_chain(self, run):
        """[(source, w:rPr)] from the run outward."""
        out = [('direct', run.find(_w('rPr')))]
        rstyle = run.find(f'{_w("rPr")}/{_w("rStyle")}')
        if rstyle is not None:
            out += [('character style', r) for r in self._chain(rstyle.get(_w('val')))]
        para = _owning_paragraph(run)
        pstyle = para.find(f'{_w("pPr")}/{_w("pStyle")}') if para is not None else None
        psid = pstyle.get(_w('val')) if pstyle is not None else self.default_para
        out += [('paragraph style', r) for r in self._chain(psid)]
        out.append(('document default', self.default_rpr))
        return [(src, r) for src, r in out if r is not None]

    def find(self, run, tag):
        """(element, source) of the first w:rPr child *tag* that applies."""
        for src, rpr in self.rpr_chain(run):
            el = rpr.find(_w(tag))
            if el is not None:
                return el, src
        return None, None


def _paragraph_shading(run):
    para = _owning_paragraph(run)
    shd = para.find(f'{_w("pPr")}/{_w("shd")}') if para is not None else None
    fill = shd.get(_w('fill')) if shd is not None else None
    return fill.upper() if fill and fill.lower() != 'auto' else None


def _hard_to_see(run, styles):
    """Reasons why visible text in *run* may not be seen in Word."""
    reasons = []
    vanish, src = styles.find(run, 'vanish')
    if _on(vanish):
        reasons.append(f'Hidden (w:vanish, {src})')
    colour_el, csrc = styles.find(run, 'color')
    colour = theme = None
    if colour_el is not None:
        colour = (colour_el.get(_w('val')) or '').upper()
        theme = colour_el.get(_w('themeColor'))
        if colour == 'AUTO':
            colour = None
    background, bg_name = None, None
    hl, _ = styles.find(run, 'highlight')
    if hl is not None and hl.get(_w('val')) not in (None, 'none'):
        background, bg_name = HIGHLIGHT_HEX.get(hl.get(_w('val'))), f'highlight {hl.get(_w("val"))}'
    if background is None:
        shd, _ = styles.find(run, 'shd')
        fill = shd.get(_w('fill')) if shd is not None else None
        if fill and fill.lower() != 'auto':
            background, bg_name = fill.upper(), f'shading {fill.upper()}'
    if background is None:
        fill = _paragraph_shading(run)
        if fill:
            background, bg_name = fill, f'paragraph shading {fill}'
    if colour and background and colour == background:
        reasons.append(f'Text colour {colour} is the same as its background ({bg_name}; colour from {csrc})')
    elif (colour == 'FFFFFF' or theme in ('background1', 'light1')) and background in (None, 'FFFFFF'):
        what = f'theme colour {theme}' if theme in ('background1', 'light1') else 'colour FFFFFF'
        reasons.append(f'White text ({what}, {csrc}) on a white or unshaded background')
    size, ssrc = styles.find(run, 'sz')
    try:
        points = int(size.get(_w('val'))) / 2 if size is not None else None
    except (TypeError, ValueError):
        points = None
    if points is not None and points < TINY_FONT_PT:
        reasons.append(f'Very small font ({points:g} pt, {ssrc})')
    return reasons


def _run_language(run, styles):
    """(language, set directly on the run)."""
    el, src = styles.find(run, 'lang')
    if el is None or not el.get(_w('val')):
        return 'not recorded', False
    return el.get(_w('val')), src == 'direct'


def _run_font(run, styles):
    """(font name, set directly on the run). Theme fonts are named by role."""
    for src, rpr in styles.rpr_chain(run):
        fonts = rpr.find(_w('rFonts'))
        if fonts is None:
            continue
        name = fonts.get(_w('ascii')) or fonts.get(_w('hAnsi'))
        if name:
            return name, src == 'direct'
        theme = fonts.get(_w('asciiTheme')) or fonts.get(_w('hAnsiTheme'))
        if theme:
            role = 'headings' if theme.startswith('major') else 'body'
            return f'theme font ({role})', src == 'direct'
    return 'not recorded', False


def _path_notes(value):
    """Plain description of what a path or address reveals."""
    v = value.strip()
    low = v.lower()
    notes = []
    if low.startswith(('http://', 'https://', 'mailto:', 'ftp://')):
        notes.append('Web or mail address')
    elif low.startswith('file:') or re.match(r'^[a-z]:[\\/]', low) or v.startswith(('\\\\', '//')) \
            or v.startswith('/'):
        notes.append('Network path' if v.startswith(('\\\\', '//')) or low.startswith('file:////')
                     else 'Local path')
    m = _USER_FOLDER_RE.search(v.replace('%20', ' '))
    if m:
        notes.append(f'user folder "{m.group(1)}"')
    return ', '.join(notes) if notes else 'Name or relative path'


def _looks_like_path(value):
    v = (value or '').strip()
    return bool(v) and (('\\' in v) or ('/' in v) or bool(re.search(r'\.[A-Za-z0-9]{2,5}$', v)))


def _field_target(code):
    """(field type, first argument) for a field that names a file or
    address, else None."""
    m = _FIELD_PATH_RE.match(code or '')
    if not m:
        return None
    kind, rest = m.group(1).upper(), m.group(2).strip()
    if kind == 'LINK':  # LINK ProgId "path" "item"
        q = re.findall(r'"([^"]*)"', rest)
        arg = q[0] if q else rest.split()[1] if len(rest.split()) > 1 else rest
    else:
        q = re.match(r'"([^"]*)"', rest)
        arg = q.group(1) if q else (rest.split()[0] if rest.split() else '')
        if not q and arg.startswith('\\'):
            return None  # a switch such as \l, not a target
    return kind, arg.replace('\\\\', '\\')


def _parse_core_date(value):
    if not value:
        return None
    try:
        return datetime.fromisoformat(value.strip().replace('Z', '+00:00'))
    except ValueError:
        return None


# ── v2.0-dev.2: other dates, package integrity, ordering hints ──────────────

_MONTHS = {m.lower(): i for i, m in enumerate(
    ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
     'September', 'October', 'November', 'December'], 1)}
_MONTHS.update({k[:3]: v for k, v in list(_MONTHS.items())})
_MONTHS['sept'] = 9
_MONTH_RE = r'(January|February|March|April|May|June|July|August|September|October|November|December|' \
            r'Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sept|Sep|Oct|Nov|Dec)\.?'
# Dates written in text: 2026-12-14, 14 December 2026, December 14, 2026,
# 14/12/2026 and 12/14/2026 (the last two resolved only when unambiguous).
_WRITTEN_DATE_RE = re.compile(
    r'\b(?:(?P<iy>\d{4})-(?P<im>\d{1,2})-(?P<id>\d{1,2})'
    r'|(?P<dd>\d{1,2})(?:st|nd|rd|th)?\s+' + _MONTH_RE.replace('(', '(?P<dm>', 1) + r',?\s+(?P<dy>\d{4})'
    r'|' + _MONTH_RE.replace('(', '(?P<mm>', 1) + r'\s+(?P<md>\d{1,2})(?:st|nd|rd|th)?,?\s+(?P<my>\d{4})'
    r'|(?P<n1>\d{1,2})[/.](?P<n2>\d{1,2})[/.](?P<ny>\d{4}))\b', re.IGNORECASE)

_DATE_FIELDS = ('DATE', 'TIME', 'SAVEDATE', 'PRINTDATE', 'CREATEDATE')
_DATE_FIELD_MEANING = {
    'DATE': 'DATE field: the date when Word last updated the field (normally when the document was '
            'last opened or printed)',
    'TIME': 'TIME field: the time when Word last updated the field',
    'SAVEDATE': 'SAVEDATE field: the last save date as at the last field update',
    'PRINTDATE': 'PRINTDATE field: the last print date as at the last field update',
    'CREATEDATE': 'CREATEDATE field: the created date as at the last field update',
}


def _written_dates(text):
    """[(as written, ISO date or None)] for dates written in *text*."""
    out = []
    for m in _WRITTEN_DATE_RE.finditer(text or ''):
        g = m.groupdict()
        try:
            if g['iy']:
                y, mo, d = int(g['iy']), int(g['im']), int(g['id'])
            elif g['dy']:
                y, mo, d = int(g['dy']), _MONTHS[g['dm'].lower().rstrip('.')], int(g['dd'])
            elif g['my']:
                y, mo, d = int(g['my']), _MONTHS[g['mm'].lower().rstrip('.')], int(g['md'])
            else:
                a, b, y = int(g['n1']), int(g['n2']), int(g['ny'])
                if a > 12 >= b:
                    d, mo = a, b
                elif b > 12 >= a:
                    mo, d = a, b
                elif a == b:
                    d = mo = a
                else:
                    out.append((m.group(0), None))  # day and month cannot be told apart
                    continue
            out.append((m.group(0), datetime(y, mo, d).strftime('%Y-%m-%d')))
        except (ValueError, KeyError):
            continue
    return out


def _exif_dates(data):
    """{tag name: value} for the dates and camera details in a JPEG's EXIF
    block, or a PNG's tIME chunk. Only the first 256 KB are read."""
    out = {}
    data = data[:262144]
    if data[:8] == b'\x89PNG\r\n\x1a\n':
        pos = 8
        while pos + 8 <= len(data):
            length = int.from_bytes(data[pos:pos + 4], 'big')
            ctype = data[pos + 4:pos + 8]
            if ctype == b'tIME' and length == 7:
                c = data[pos + 8:pos + 15]
                out['PNG tIME'] = (f'{int.from_bytes(c[0:2], "big"):04d}-{c[2]:02d}-{c[3]:02d}'
                                   f'T{c[4]:02d}:{c[5]:02d}:{c[6]:02d}Z')
            if ctype == b'IEND':
                break
            pos += 12 + length
        return out
    if data[:2] != b'\xff\xd8':
        return out
    pos = 2
    while pos + 4 <= len(data) and data[pos] == 0xFF:
        marker, size = data[pos + 1], int.from_bytes(data[pos + 2:pos + 4], 'big')
        if marker == 0xE1 and data[pos + 4:pos + 10] == b'Exif\x00\x00':
            tiff = data[pos + 10:pos + 2 + size]
            break
        if marker in (0xDA, 0xD9):
            return out
        pos += 2 + size
    else:
        return out
    if len(tiff) < 8 or tiff[:2] not in (b'II', b'MM'):
        return out
    order = 'little' if tiff[:2] == b'II' else 'big'

    def u(off, n):
        return int.from_bytes(tiff[off:off + n], order)

    names = {0x0132: 'EXIF DateTime', 0x9003: 'EXIF DateTimeOriginal',
             0x9004: 'EXIF DateTimeDigitized', 0x010F: 'Camera make', 0x0110: 'Camera model',
             0x0131: 'Software'}

    def read_ifd(off, depth=0):
        if off <= 0 or off + 2 > len(tiff) or depth > 2:
            return
        for i in range(u(off, 2)):
            e = off + 2 + 12 * i
            if e + 12 > len(tiff):
                return
            tag, typ, count = u(e, 2), u(e + 2, 2), u(e + 4, 4)
            if tag == 0x8769:
                read_ifd(u(e + 8, 4), depth + 1)
            elif tag in names and typ == 2:
                voff = e + 8 if count <= 4 else u(e + 8, 4)
                raw = tiff[voff:voff + count].split(b'\x00', 1)[0]
                val = raw.decode('ascii', 'replace').strip()
                if val:
                    if 'Date' in names[tag] and re.match(r'^\d{4}:\d\d:\d\d \d\d:\d\d:\d\d$', val):
                        val = val[:10].replace(':', '-') + 'T' + val[11:]
                    out[names[tag]] = val

    read_ifd(u(4, 4))
    return out


_RSID_FORM = re.compile(r'^[0-9A-F]{8}$')


# ── v2.0-dev.3: HTML report ──────────────────────────────────────────────────
# The HTML report is a folder: index.html, one page per report part, and no
# other files. Every page carries its own styles, script and data, so it
# works offline in any browser and loads nothing from the network.

# Navigation groups for the HTML report, by part title.
HTML_GROUPS = [
    ('Examination', ['Examination Details', 'File Under Examination', 'Document Metadata',
                     'Metadata Consistency Checks', 'Editor and Session Record Check',
                     'Package Integrity Checks', 'Parts Examined', 'Locations and Page Numbers']),
    ('Sessions', ['Session Map', 'rsidR Values Discovered', 'Session Classification', 'Session Ordering Hints',
                  'Session Profile', 'Language and Font by Session']),
    ('Findings', ['Summary of Findings', 'Timeline', 'Text Pasted from Another Document',
                  'Hidden or Hard-to-See Text', 'File Paths and Links',
                  'Edits Not Colourized by This Application']),
    ('Text', ['Text by rsidR Value']),
]
HTML_START_HERE = ['Summary of Findings', 'Session Map', 'Timeline', 'Session Profile', 'Text by rsidR Value']
HTML_TEXT_PAGE = 'text-by-rsidr-value.html'
GUIDE_FILE = 'MS_Word_rsidR_colorizer_guide.pdf'
# Where the user guide explains each report section: (section number, section title).
# Guide section numbers are kept from build 2.0-dev.4 on; new sections are added at the end.
GUIDE_REFS = {
    'Examination Details': ('6.2', 'Report Contents'),
    'File Under Examination': ('6.2', 'Report Contents'),
    'Document Metadata': ('6.2', 'Report Contents'),
    'Metadata Consistency Checks': ('6.7', 'Metadata Consistency Checks'),
    'Editor and Session Record Check': ('6.8', 'Editor and Session Record Check'),
    'Package Integrity Checks': ('6.13', 'Package Integrity Checks'),
    'Parts Examined': ('6.2', 'Report Contents'),
    'rsidR Values Discovered': ('6.2', 'Report Contents'),
    'Session Classification': ('6.9', 'Session Classification'),
    'Session Ordering Hints': ('6.14', 'Session Ordering Hints'),
    'Summary of Findings': ('6.2', 'Report Contents'),
    'Locations and Page Numbers': ('6.2', 'Report Contents'),
    'Session Profile': ('6.4', 'Session Profile'),
    'Session Map': ('6.16', 'The HTML Report'),
    'Timeline': ('6.5', 'Timeline'),
    'Text Pasted from Another Document': ('6.6', 'Text Pasted from Another Document'),
    'Language and Font by Session': ('6.10', 'Language and Font by Session'),
    'Hidden or Hard-to-See Text': ('6.11', 'Hidden or Hard-to-See Text'),
    'File Paths and Links': ('6.12', 'File Paths and Links'),
    'Edits Not Colourized by This Application': ('6.3', 'Edits Not Colourized'),
    'Text by rsidR Value': ('6.18', 'Searching the Text of All Sessions'),
    'Overview': ('6.16', 'The HTML Report'),
}


def _guide_ref_text(title):
    """The footnote pointing a report section to the user guide, or None."""
    ref = GUIDE_REFS.get(title)
    if not ref:
        return None
    return f'See section {ref[0]}, "{ref[1]}", in the user guide ({GUIDE_FILE}) for version {APP_VERSION}.'
# Card text for parts that open with a table or a drawing instead of a paragraph.
HTML_DESCS = {
    'Summary of Findings': 'One line for each check and section, with the result and where to read more.',
    'Session Map': 'The document drawn by session: where each session wrote, page by page, with filters '
                   'for class, findings, size and page range.',
    'Text by rsidR Value': 'The text of each session, with its location, page and paragraph. Pick a value from '
                           'the list to show its text, or search the text of all sessions to find which '
                           'sessions typed a word or phrase.',
}

_HTML_CSS = r'''
:root { --word:#2B579A; --word-dark:#1E3F73; --word-mid:#185ABD; --word-light:#DCE6F4; --word-pale:#F3F6FB;
  --ink:#1F1F1F; --muted:#5C6370; --line:#D5DBE5; --warn:#8A5300; --warn-bg:#FFF4CE; }
* { box-sizing:border-box; }
html, body { margin:0; height:100%; }
body { font:14px/1.45 "Segoe UI", Calibri, Arial, sans-serif; color:var(--ink); background:#fff; display:flex; flex-direction:column; }
a { color:var(--word-mid); }
a:focus, button:focus, input:focus, select:focus { outline:2px solid #000; outline-offset:1px; }
#bar { background:var(--word); color:#fff; padding:10px 20px; display:flex; align-items:center; gap:18px; flex:0 0 auto; }
#bar .logo { font-weight:700; background:#fff; color:var(--word); width:30px; height:30px; display:grid; place-items:center; border-radius:3px; font-size:16px; }
#bar h1 { margin:0; font-size:18px; font-weight:600; }
#bar .sub { font-size:12px; opacity:.9; }
#bar .right { margin-left:auto; text-align:right; font-size:12px; opacity:.95; }
#wrap { flex:1; display:flex; min-height:0; }
nav { flex:0 0 250px; background:var(--word-pale); border-right:1px solid var(--line); overflow-y:auto; padding:10px 0 20px; }
nav .grp { font-size:11px; letter-spacing:.06em; text-transform:uppercase; color:var(--muted); padding:14px 18px 4px; }
nav a { display:block; padding:6px 18px 6px 15px; color:var(--ink); text-decoration:none; border-left:3px solid transparent; font-size:13.5px; }
nav a:hover { background:var(--word-light); }
nav a.on { border-left-color:var(--word); background:#fff; font-weight:600; color:var(--word-dark); }
nav a.on::before { content:"\25B8 "; }
main { flex:1; overflow-y:auto; padding:18px 28px 40px; min-width:0; }
main h2 { font-size:22px; color:var(--word-dark); margin:0 0 10px; font-weight:600; }
main h3 { font-size:16px; color:var(--word-dark); margin:22px 0 6px; border-bottom:1px solid var(--line); padding-bottom:3px; }
main p { max-width:110ch; margin:6px 0 10px; }
.tbl { margin:10px 0 18px; }
.tools { display:flex; gap:10px; align-items:center; flex-wrap:wrap; margin-bottom:6px; font-size:12.5px; color:var(--muted); }
.tools input[type=search] { padding:5px 8px; border:1px solid #AEB7C5; border-radius:3px; font:inherit; min-width:260px; }
button, .btn { font:inherit; font-size:12.5px; padding:4px 10px; border:1px solid #AEB7C5; background:#fff; color:var(--ink); border-radius:3px; cursor:pointer; text-decoration:none; }
button:hover, .btn:hover { background:var(--word-light); }
button:disabled { opacity:.45; cursor:default; }
table.data { border-collapse:collapse; width:100%; font-size:12.5px; }
table.data th { background:var(--word); color:#fff; text-align:left; padding:6px 8px; position:sticky; top:0; cursor:pointer; white-space:nowrap; font-weight:600; }
table.data th .arr { opacity:.85; margin-left:4px; }
table.data { table-layout:fixed; }
table.data.static { table-layout:auto; }
table.data td { border-bottom:1px solid var(--line); padding:5px 8px; vertical-align:top; white-space:pre-wrap; overflow-wrap:break-word; }
table.data th { white-space:normal; }
details.loc { background:var(--word-pale); border-left:4px solid var(--word); padding:6px 12px; margin:10px 0; font-size:13px; max-width:110ch; }
details.loc summary { cursor:pointer; color:var(--word-dark); font-weight:600; }
.guideref { font-size:12.5px; color:var(--ink); margin-top:28px; border-top:1px solid var(--line); padding-top:8px; max-width:110ch; }
h2 sup a { font-size:12px; text-decoration:none; }
table.data tr:nth-child(even) td { background:var(--word-pale); }
table.data tr:hover td { background:#E6EEF9; }
.pager { display:flex; gap:6px; align-items:center; margin-top:6px; font-size:12.5px; color:var(--muted); }
a.sv { font-family:Consolas, "Courier New", monospace; font-weight:600; text-decoration:none; border-bottom:1px dotted; }
.mark, mark { background:#FFE873; color:inherit; padding:0 1px; }
del.tc { color:#8A1C1C; text-decoration:line-through; text-decoration-color:#8A1C1C; }
.find { background:var(--word-pale); border:1px solid var(--line); border-radius:4px; padding:10px 12px; margin:6px 0 14px; }
.find > label[for] { font-weight:600; color:var(--word-dark); margin-right:8px; }
.find .opts { margin-top:6px; }
.find label.opt { margin-right:16px; font-size:13px; }
.find input[type=search] { padding:6px 9px; border:1px solid #AEB7C5; border-radius:3px; font:inherit; min-width:380px; }
.find .hint { font-size:12px; color:var(--muted); margin-top:4px; }
.banner { background:#FFF8D6; border-left:4px solid #E3B341; padding:6px 10px; margin:8px 0; font-size:13px; }
.banner a { margin-left:10px; }
.split .list .head { padding:4px 10px; font-size:12px; color:var(--muted); border-bottom:1px solid var(--line); }
.badge { display:inline-block; white-space:nowrap; padding:0 6px; border-radius:3px; font-size:11.5px; font-weight:600; border:1px solid; }
.badge.check { color:var(--warn); background:var(--warn-bg); border-color:#E3B341; }
.badge.check::before { content:"\26A0 "; }
.badge.ok { color:#1E4620; background:#E3F1E4; border-color:#7FB685; }
.badge.ok::before { content:"\2713 "; }
.cards { display:grid; grid-template-columns:repeat(auto-fill, minmax(280px, 1fr)); gap:12px; margin:8px 0 18px; }
.card { border:1px solid var(--line); border-top:4px solid var(--word); border-radius:4px; padding:10px 12px; background:#fff; text-decoration:none; color:var(--ink); display:block; }
.card:hover { box-shadow:0 2px 8px rgba(43,87,154,.18); }
.card .t { font-weight:600; color:var(--word-dark); }
.card .d { font-size:12.5px; color:var(--muted); margin-top:3px; }
.card .n { font-size:20px; font-weight:600; margin-top:4px; }
.card.zero { border-top-color:#AEB7C5; }
.card.zero .n { color:var(--muted); }
.split { display:flex; gap:16px; min-height:0; }
.split .list { flex:0 0 300px; border:1px solid var(--line); border-radius:4px; max-height:75vh; display:flex; flex-direction:column; }
.split .list input { margin:8px; padding:5px 8px; border:1px solid #AEB7C5; border-radius:3px; font:inherit; }
.split .list .items { overflow-y:auto; flex:1; }
.split .list a { display:flex; justify-content:space-between; padding:5px 10px; text-decoration:none; color:var(--ink); border-left:3px solid transparent; font-family:Consolas, monospace; font-size:13px; }
.split .list a span { font-family:"Segoe UI", sans-serif; color:var(--muted); font-size:12px; }
.split .list a:hover { background:var(--word-light); }
.split .list a.on { border-left-color:var(--word); background:var(--word-pale); font-weight:700; }
.split .pane { flex:1; min-width:0; }
.split .pane h3:first-child { margin-top:0; }
.note { background:var(--word-pale); border-left:4px solid var(--word); padding:8px 12px; margin:10px 0; font-size:13px; max-width:110ch; }
.foot { color:var(--muted); font-size:12px; margin-top:14px; border-top:1px solid var(--line); padding-top:8px; }
#tip { position:fixed; pointer-events:none; background:#1F1F1F; color:#fff; padding:6px 8px; border-radius:3px; font-size:12px; max-width:460px; display:none; z-index:10; }
.mono { font-family:Consolas, "Courier New", monospace; }
@media print { nav, #bar .right, .tools, .pager { display:none; } main { overflow:visible; } }
'''

_HTML_JS = r'''
"use strict";
const R = JSON.parse(document.getElementById('report-data').textContent);
const SESS = new Set(R.sessions || []);
const $ = id => document.getElementById(id);
function esc(s) { return String(s).replace(/[&<>"]/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c])); }
function hlRegex(q) {
  // The search text as a regular expression: any run of spaces matches any run of white space.
  const parts = q.trim().split(/\s+/).filter(Boolean).map(x => x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'));
  if (!parts.length) return null;
  // Whole words only: no letter or digit just before or after the match.
  const whole = new URLSearchParams(location.hash.slice(1)).get('w') === '1';
  return whole ? new RegExp('(?<![\\p{L}\\p{N}])' + parts.join('\\s+') + '(?![\\p{L}\\p{N}])', 'giu') : new RegExp(parts.join('\\s+'), 'gi');
}
function markText(text, re) {
  // Escaped text with each match of re wrapped in <mark>.
  if (!re) return esc(text);
  let out = '', last = 0; re.lastIndex = 0; let m;
  while ((m = re.exec(text))) { if (!m[0].length) { re.lastIndex++; continue; }
    out += esc(text.slice(last, m.index)) + '<mark>' + esc(m[0]) + '</mark>'; last = m.index + m[0].length; }
  return out + esc(text.slice(last));
}
function cell(v, re) {
  let h = re ? markText(String(v), re) : esc(v);
  if (R.hasText) h = h.replace(/\b[0-9A-F]{8}\b/g, m => SESS.has(m) ? `<a class="sv" href="${R.textPage}#s=${m}" title="Show the text of session ${m}">${m}</a>` : m);
  if (h === 'Check') h = '<span class="badge check">Check</span>';
  else if (h === 'Consistent') h = '<span class="badge ok">Consistent</span>';
  return h;
}
function colgroup(t) {
  // Column widths from the text they hold: the header and the longer cells of the first 400 rows,
  // between 6 and 60 characters, so no column is crushed by a long one beside it.
  const n = t.h.length, w = [], f = [];
  for (let c = 0; c < n; c++) {
    const lens = t.r.slice(0, 400).map(r => Math.max(...String(r[c] ?? '').split(/\n/).map(x => x.length))).sort((a, b) => a - b);
    const p90 = lens.length ? lens[Math.floor(lens.length * 0.9)] : 0;
    const word = Math.max(0, ...t.r.slice(0, 400).flatMap(r => String(r[c] ?? '').split(/\s+/).map(x => x.length)));
    const head = Math.max(...String(t.h[c]).split(/\s+/).map(x => x.length + 2));
    w.push(Math.min(60, Math.max(6, p90, Math.min(word, 24), head)));
    f.push(Math.max(4, Math.min(word, 24), head));
  }
  // Widths in pixels: about 7.2 px a character at 12.5 px, plus 16 px of padding. Each column has
  // an ideal width (its longer cells, up to 60 characters) and a floor (its longest word, up to 24,
  // so dates and session values are never broken). Spare width goes to the long columns; when
  // space is short, every column gives up width in proportion to what it has above its floor, and
  // the table scrolls sideways only when all columns are at their floors.
  t.w = w; t.f = f;
  return '<colgroup>' + w.map(() => '<col>').join('') + '</colgroup>';
}
function sizeCols(host, t) {
  const px = x => x * 7.2 + 16, avail = host.clientWidth || 900;
  let widths = t.w.map(px);
  const ideal = widths.reduce((a, x) => a + x, 0);
  if (ideal <= avail) {
    const longs = t.w.map((x, i) => x > 28 ? i : -1).filter(i => i >= 0);
    const grow = longs.length ? longs : widths.map((_, i) => i), weight = grow.reduce((a, i) => a + widths[i], 0);
    grow.forEach(i => widths[i] += (avail - ideal) * widths[i] / weight);
  } else {
    const floors = t.f.map(px), slack = widths.reduce((a, x, i) => a + Math.max(0, x - floors[i]), 0);
    const k = slack ? Math.min(1, (ideal - avail) / slack) : 0;
    widths = widths.map((x, i) => x - Math.max(0, x - floors[i]) * k);
  }
  host.querySelectorAll('col').forEach((c, i) => c.style.width = widths[i].toFixed(0) + 'px');
  host.querySelector('table').style.width = widths.reduce((a, x) => a + x, 0).toFixed(0) + 'px';
}
function makeTable(host, t) {
  const st = { q: '', col: -1, dir: 1, page: 0, size: 100 };
  host.innerHTML = `<div class="tools"><input type="search" placeholder="Search this table" aria-label="Search this table">
    <span class="count"></span><button class="csv" title="Save these rows as a CSV file">Save as CSV</button></div>
    <div style="overflow-x:auto"><table class="data">${colgroup(t)}<thead><tr>${t.h.map((h, i) => `<th data-i="${i}" scope="col">${esc(h)}<span class="arr"></span></th>`).join('')}</tr></thead><tbody></tbody></table></div>
    <div class="pager"><button class="prev">◀ Previous</button><span class="pg"></span><button class="next">Next ▶</button></div>`;
  const inp = host.querySelector('input'), body = host.querySelector('tbody');
  const num = s => { const m = String(s).replace(/,/g, '').match(/^-?\d+(\.\d+)?/); return m ? parseFloat(m[0]) : null; };
  function rows() {
    let r = t.r;
    if (st.q) { const q = st.q.toLowerCase(); r = r.filter(x => x.some(c => String(c).toLowerCase().includes(q))); }
    if (st.col >= 0) {
      const c = st.col; r = r.slice().sort((a, b) => { const x = num(a[c]), y = num(b[c]);
        if (x !== null && y !== null) return (x - y) * st.dir; return String(a[c]).localeCompare(String(b[c])) * st.dir; });
    }
    return r;
  }
  function draw() {
    const r = rows(), pages = Math.max(1, Math.ceil(r.length / st.size)); st.page = Math.min(st.page, pages - 1);
    body.innerHTML = r.slice(st.page * st.size, (st.page + 1) * st.size).map(x => '<tr>' + x.map(c => `<td>${cell(c, t.hl)}</td>`).join('') + '</tr>').join('');
    host.querySelector('.count').textContent = `${r.length.toLocaleString()} of ${t.r.length.toLocaleString()} rows`;
    host.querySelector('.pg').textContent = `page ${st.page + 1} of ${pages}`;
    host.querySelector('.prev').disabled = st.page === 0; host.querySelector('.next').disabled = st.page >= pages - 1;
    host.querySelector('.pager').style.display = pages > 1 ? '' : 'none';
    host.querySelectorAll('th').forEach(th => th.querySelector('.arr').textContent = +th.dataset.i === st.col ? (st.dir > 0 ? '▲' : '▼') : '');
  }
  inp.addEventListener('input', () => { st.q = inp.value; st.page = 0; draw(); });
  host.querySelectorAll('th').forEach(th => th.addEventListener('click', () => { const i = +th.dataset.i; st.dir = st.col === i ? -st.dir : 1; st.col = i; draw(); }));
  host.querySelector('.prev').addEventListener('click', () => { st.page--; draw(); });
  host.querySelector('.next').addEventListener('click', () => { st.page++; draw(); });
  host.querySelector('.csv').addEventListener('click', () => {
    const q = v => '"' + String(v).replace(/"/g, '""') + '"';
    const csv = [t.h, ...rows()].map(r => r.map(q).join(',')).join('\r\n');
    const a = document.createElement('a'); a.href = URL.createObjectURL(new Blob(['﻿' + csv], {type: 'text/csv'}));
    a.download = (t.name || 'table') + '.csv'; a.click();
  });
  draw(); sizeCols(host, t);
  window.addEventListener('resize', () => sizeCols(host, t));
}
function renderBlocks(host, blocks) {
  host.innerHTML = '';
  blocks.forEach(b => {
    if (b[0] === 'h') { const e = document.createElement(b[1] <= 2 ? 'h3' : 'h4'); e.textContent = b[2]; host.appendChild(e); }
    else if (b[0] === 'p') { const e = document.createElement('p'); e.innerHTML = cell(b[1]); host.appendChild(e); }
    else if (b[0] === 't') { const e = document.createElement('div'); e.className = 'tbl'; host.appendChild(e); makeTable(e, b[1]); }
    else if (b[0] === 'n') { const e = document.createElement('details'); e.className = 'loc';
      e.innerHTML = `<summary>${esc(b[1])}</summary>` + b[2].map(x => `<p>${esc(x)}</p>`).join(''); host.appendChild(e); }
  });
}
function hashParams() { return new URLSearchParams(location.hash.slice(1)); }
function fparams(o) { const h = hashParams(); ['w', 'd'].forEach(k => { if (h.get(k) && o.find) o[k] = h.get(k); }); return new URLSearchParams(o); }
function setHash(o) { const p = new URLSearchParams(); Object.entries(o).forEach(([k, v]) => { if (v) p.set(k, v); }); location.hash = p.toString(); }
function searchAll(q) {
  // Search the whole text of every paragraph, so a phrase typed partly in one session and partly in
  // another is found too. Each match is attributed to the sessions that typed its characters.
  const T = R.textSearch, re = hlRegex(q); if (!T || !re) return null;
  const withDel = hashParams().get('d') !== '0';
  const bySess = {}, across = []; let total = 0, inDel = 0; const paraHits = new Set();
  const entry = s => bySess[s] || (bySess[s] = { own: 0, across: 0, del: 0, deletedBy: 0, hits: [], rows: new Set() });
  T.paras.forEach((p, pi) => {
    const v = paraView(p, withDel), text = v.text; if (!text) return; re.lastIndex = 0; let m;
    while ((m = re.exec(text))) {
      if (!m[0].length) { re.lastIndex++; continue; }
      const a = m.index, b = a + m[0].length, who = new Set(), gone = new Set(); let pos = 0, delChars = 0, chars = 0;
      for (let k = 0; k < v.segs.length; k += 3) { const s = v.segs[k], n = v.segs[k + 1], d = v.segs[k + 2];
        if (pos < b && pos + n > a) { const piece = text.slice(Math.max(pos, a), Math.min(pos + n, b)), real = piece.replace(/\s/g, '').length;
          if (real) { who.add(s); chars += real; if (d !== -2) { gone.add(d); delChars += real; } } }
        pos += n; }
      total++; paraHits.add(pi);
      const ids = [...who].filter(s => s >= 0).sort((x, y) => x - y), unknown = who.has(-1);
      const dels = [...gone].filter(s => s >= 0).sort((x, y) => x - y);
      const del = !delChars ? '' : delChars === chars ? 'deleted' : 'partly deleted'; if (del) inDel++;
      const hit = { pi, a, b, ids, unknown, del, dels, delUnknown: gone.has(-1), v };
      ids.forEach(s => { const e = entry(s);
        if (ids.length === 1 && !unknown) e.own++; else e.across++; if (del) e.del++; e.hits.push(hit); e.rows.add(p[0] + '\u0001' + p[2]); });
      dels.forEach(s => { const e = entry(s); e.deletedBy++; if (!ids.includes(s)) e.hits.push(hit); e.rows.add(p[0] + '\u0001' + p[2]); });
      if (ids.length > 1 || unknown || del) across.push(hit);
    }
  });
  return { q, re, total, inDel, withDel, paras: paraHits.size, bySess, across };
}
function paraView(p, withDel) {
  // The paragraph's text and pieces, with or without the text deleted with Track Changes.
  if (withDel) return { text: p[4], segs: p[3] };
  if (!p.vis) { let text = '', pos = 0; const segs = [];
    for (let k = 0; k < p[3].length; k += 3) { const n = p[3][k + 1];
      if (p[3][k + 2] === -2) { text += p[4].slice(pos, pos + n); segs.push(p[3][k], n, -2); } pos += n; }
    p.vis = { text, segs }; }
  return p.vis;
}
function excerpt(hit, re) {
  // The match in context: the match marked, deleted text struck through.
  const v = hit.v, text = v.text, a = Math.max(0, hit.a - 60), b = Math.min(text.length, hit.b + 60);
  let out = a > 0 ? '…' : '', pos = 0;
  for (let k = 0; k < v.segs.length; k += 3) { const n = v.segs[k + 1], deleted = v.segs[k + 2] !== -2;
    const s0 = Math.max(pos, a), s1 = Math.min(pos + n, b);
    if (s0 < s1) { const cut = [s0, Math.max(s0, Math.min(s1, hit.a)), Math.max(s0, Math.min(s1, hit.b)), s1];
      for (let j = 0; j < 3; j++) { if (cut[j] >= cut[j + 1]) continue; let h = esc(text.slice(cut[j], cut[j + 1]));
        if (j === 1) h = '<mark>' + h + '</mark>'; if (deleted) h = '<del class="tc" title="Deleted with Track Changes">' + h + '</del>'; out += h; } }
    pos += n; }
  return out + (b < text.length ? '…' : '');
}
function sessLink(v, q) { return `<a class="sv" href="#${fparams({s: v, find: q})}" title="Show the text of session ${v} with the matches">${v}</a>`; }
function renderResults(pane, res) {
  const T = R.textSearch, q = res.q, ids = Object.keys(res.bySess).map(Number);
  const head = `<h3>Search results for “${esc(q)}”</h3>`;
  if (!res.total) { pane.innerHTML = head + `<p>Not found in the text of any session.</p>`; return; }
  const tot = e => e.own + e.across + e.deletedBy;
  ids.sort((x, y) => tot(res.bySess[y]) - tot(res.bySess[x]) || (T.sessions[x] < T.sessions[y] ? -1 : 1));
  const crossN = res.across.filter(x => x.ids.length > 1 || x.unknown).length;
  let h = head + `<p>Found <b>${res.total.toLocaleString()}</b> time${res.total === 1 ? '' : 's'} in ${res.paras.toLocaleString()} paragraph${res.paras === 1 ? '' : 's'}, in text typed or deleted in <b>${ids.length}</b> session${ids.length === 1 ? '' : 's'}`
    + (res.withDel ? (res.inDel ? `; <b>${res.inDel.toLocaleString()}</b> ${res.inDel === 1 ? 'is' : 'are'} in text deleted with Track Changes (struck through)` : '; none in text deleted with Track Changes') : '; text deleted with Track Changes was not searched')
    + (crossN ? `; ${crossN.toLocaleString()} ${crossN === 1 ? 'was' : 'were'} typed across more than one session` : '')
    + `. Matches in deleted text or typed across sessions are also listed below the table. Click a session value to show its text with the matches.</p>`;
  h += `<div style="overflow-x:auto"><table class="data static"><thead><tr><th>Session (rsidR)</th><th>Matches typed in this session</th><th>Matches typed partly in this session</th><th>Of these, in deleted text</th><th>Matches deleted in this session</th><th>Tracked-change and comment dates</th><th>First match</th></tr></thead><tbody>`;
  ids.forEach(s => { const e = res.bySess[s], v = T.sessions[s], d = T.dates[v];
    h += `<tr><td>${sessLink(v, q)}</td><td>${e.own.toLocaleString()}</td><td>${e.across.toLocaleString()}</td><td>${e.del.toLocaleString()}</td><td>${e.deletedBy.toLocaleString()}</td><td>${d ? esc(d[0] === d[1] ? d[0] : d[0] + ' to ' + d[1]) : '<span style="color:var(--muted)">none recorded</span>'}</td><td>${excerpt(e.hits[0], res.re)}</td></tr>`; });
  h += `</tbody></table></div>`;
  if (res.across.length) {
    const cap = 500, list = res.across.slice(0, cap);
    h += `<h3>Matches typed across sessions or in deleted text</h3><p>Matches typed partly in one session and partly in another (or in text with no session value), so no single session's table holds the whole phrase, and matches in text deleted with Track Changes, which is struck through.</p>`;
    h += `<div style="overflow-x:auto"><table class="data static"><thead><tr><th>Location</th><th>Page #</th><th>Paragraph #</th><th>Typed in</th><th>Deleted with Track Changes</th><th>Text</th></tr></thead><tbody>`;
    const join = names => names.length > 1 ? names.slice(0, -1).join(', ') + ' and ' + names[names.length - 1] : (names[0] || '');
    list.forEach(x => { const p = T.paras[x.pi], names = x.ids.map(s => sessLink(T.sessions[s], q));
      if (x.unknown) names.push('text with no session value');
      const dn = x.dels.map(s => sessLink(T.sessions[s], q)); if (x.delUnknown) dn.push('an unrecorded session');
      const del = x.del ? `${x.del === 'deleted' ? 'Deleted' : 'Partly deleted'} in ${join(dn)}` : '';
      h += `<tr><td>${esc(p[0])}</td><td>${esc(p[1])}</td><td>${esc(p[2])}</td><td>${join(names)}</td><td>${del}</td><td>${excerpt(x, res.re)}</td></tr>`; });
    h += `</tbody></table></div>` + (res.across.length > cap ? `<p class="hint">The first ${cap} of ${res.across.length.toLocaleString()} are shown; make the search more specific to see the rest.</p>` : '');
  }
  pane.innerHTML = h;
}
function renderPart() {
  const host = $('content');
  if (!R.subs) { renderBlocks(host, R.blocks); return; }
  // Many subsections: a searchable list on the left, one subsection shown at a time.
  renderBlocks(host, R.blocks);
  if (R.textSearch) {
    const f = document.createElement('div'); f.className = 'find';
    f.innerHTML = `<label for="findall">Search all tables</label><input type="search" id="findall" placeholder="A word or phrase typed in the document" aria-describedby="findall-hint">
      <button id="findgo">Search</button> <button id="findclear">Clear</button>
      <div class="opts"><label class="opt"><input type="checkbox" id="findwhole"> Whole words only</label> <label class="opt"><input type="checkbox" id="finddel" checked> Include text deleted with Track Changes (struck through)</label></div>
      <div class="hint" id="findall-hint">Searches the text of every session and lists the sessions that typed it, including phrases typed partly in one session and partly in another. Not case-sensitive. Text deleted with Track Changes is searched unless unticked, and is struck through in the results. To filter the rows of one session, use Search this table instead.</div>`;
    host.appendChild(f);
  }
  const sp = document.createElement('div'); sp.className = 'split';
  sp.innerHTML = `<div class="list"><input type="search" placeholder="Find a value" aria-label="Find a value"><div class="head"></div><div class="items"></div></div><div class="pane"></div>`;
  host.appendChild(sp);
  const items = sp.querySelector('.items'), pane = sp.querySelector('.pane'), inp = sp.querySelector('input'), lhead = sp.querySelector('.head');
  let res = null;
  function find(q) { const key = q + '\u0001' + hashParams().get('w') + '\u0001' + hashParams().get('d'); if (!res || res.key !== key) { res = q ? searchAll(q) : null; if (res) res.key = key; } return res; }
  function list() {
    const q = inp.value.trim().toUpperCase(), fq = hashParams().get('find'), r = fq ? find(fq) : null;
    let subs = R.subs.filter(s => !q || s.k.includes(q)), count = s => s.n;
    if (r) { const hit = new Set(Object.keys(r.bySess).map(i => R.textSearch.sessions[i]));
      subs = subs.filter(s => hit.has(s.k)); const idx = Object.fromEntries(R.textSearch.sessions.map((v, i) => [v, i]));
      count = s => { const e = r.bySess[idx[s.k]]; return e.own + e.across + e.deletedBy; };
      lhead.textContent = `${subs.length} session${subs.length === 1 ? '' : 's'} with “${fq}” (matches)`; lhead.style.display = ''; }
    else { lhead.textContent = ''; lhead.style.display = 'none'; }
    items.innerHTML = subs.map(s => `<a href="#${fparams(r ? {s: s.k, find: fq} : {s: s.k})}" data-k="${esc(s.k)}" title="${r ? 'matches' : 'rows of text'}">${esc(s.k)}<span>${count(s).toLocaleString()}</span></a>`).join('');
    mark();
  }
  function mark() { const k = hashParams().get('s'); items.querySelectorAll('a').forEach(a => a.classList.toggle('on', a.dataset.k === k)); }
  function show() {
    const hp = hashParams(), k = hp.get('s'), fq = hp.get('find') || '', all = hp.get('all');
    const fi = $('findall'); if (fi && document.activeElement !== fi) fi.value = fq;
    if ($('findwhole')) $('findwhole').checked = hp.get('w') === '1';
    if ($('finddel')) $('finddel').checked = hp.get('d') !== '0';
    list();
    if (fq && !k) { renderResults(pane, find(fq)); return; }
    const s = R.subs.find(x => x.k === k) || R.subs[0];
    if (!s) { pane.textContent = 'Nothing to show.'; return; }
    let blocks = s.b, banner = '';
    if (fq) {
      const r = find(fq), si = R.textSearch.sessions.indexOf(s.k), e = r && r.bySess[si];
      const re = hlRegex(fq), rows = e ? e.rows : new Set();
      blocks = s.b.map(b => b[0] !== 't' ? b : ['t', Object.assign({}, b[1], { hl: re, r: all ? b[1].r : b[1].r.filter(x => rows.has(x[0] + '\u0001' + x[2])) })]);
      const shown = blocks.filter(b => b[0] === 't').reduce((a, b) => a + b[1].r.length, 0);
      banner = `<div class="banner">` + (!e && !all ? `“${esc(fq)}” was not found in the text of ${s.k}.` : all ? `All ${s.n.toLocaleString()} rows of ${s.k}, with “${esc(fq)}” marked.` : `${shown.toLocaleString()} of ${s.n.toLocaleString()} rows of ${s.k}: the paragraphs where “${esc(fq)}” was found` + (e && e.across ? `. ${e.across} match${e.across === 1 ? ' was' : 'es were'} typed partly in another session or in deleted text, so those rows may hold only part of the phrase and are not marked` : '') + '. Rows of deleted text say so under Tracked deletion.')
        + `<a href="#${fparams(all ? {s: s.k, find: fq} : {s: s.k, find: fq, all: 1})}">${all ? 'Show only rows with matches' : 'Show all rows of ' + s.k}</a>`
        + `<a href="#${fparams({find: fq})}">◀ Back to search results</a></div>`;
    }
    renderBlocks(pane, blocks);
    const h = document.createElement('h3'); h.textContent = `rsidR value ${s.k}: ${s.n.toLocaleString()} row${s.n === 1 ? '' : 's'}`;
    pane.prepend(h); if (banner) h.insertAdjacentHTML('afterend', banner); mark();
  }
  inp.addEventListener('input', list); window.addEventListener('hashchange', show);
  if (R.textSearch) {
    const go = () => { const q = $('findall').value.trim(); setHash(q ? { find: q, w: $('findwhole').checked ? '1' : '', d: $('finddel').checked ? '' : '0' } : { s: hashParams().get('s') }); };
    $('findwhole').addEventListener('change', () => { if ($('findall').value.trim()) go(); });
    $('finddel').addEventListener('change', () => { if ($('findall').value.trim()) go(); });
    $('findall').addEventListener('keydown', e => { if (e.key === 'Enter') go(); });
    $('findall').addEventListener('search', go);
    $('findgo').addEventListener('click', go);
    $('findclear').addEventListener('click', () => { $('findall').value = ''; setHash({ s: hashParams().get('s') }); });
  }
  show();
}
document.addEventListener('DOMContentLoaded', () => { if ($('content')) renderPart(); if (window.initMap) initMap(); });
'''

_HTML_MAP_JS = r'''
function initMap() {
  const D = R.map; if (!D) return;
  const FLAGS = {P:'Text pasted from another document', T:'Tracked change', C:'Comment', H:'Hidden or hard-to-see text',
    F:'Formatting changed in this session', D:'Date (picture, embedded file, field or written)', L:'File path or link',
    A:'Language other than the main one', G:'_GoBack bookmark (cursor at last save)', X:'Text deleted with Track Changes (typed or deleted in this session)'};
  const S = D.sessions, PARAS = D.paras, N = PARAS.length;
  const plen = PARAS.map(p => { let n = 0; for (let k = 1; k < p[4].length; k += 2) n += p[4][k]; return Math.max(n, 8); });
  const cum = new Float64Array(N + 1); for (let i = 0; i < N; i++) cum[i + 1] = cum[i] + plen[i];
  const firstParaOfPage = {}; PARAS.forEach((p, i) => { if (p[0] && !(p[0] in firstParaOfPage)) firstParaOfPage[p[0]] = i; });
  const tot = {}; PARAS.forEach(p => { if (p[0]) for (let k = 1; k < p[4].length; k += 2) tot[p[0]] = (tot[p[0]] || 0) + p[4][k]; });
  S.forEach(s => { s.paras = []; s.pages = new Set(); s.finds = []; });
  PARAS.forEach((p, i) => { for (let k = 0; k < p[4].length; k += 2) { const s = S[p[4][k]]; s.paras.push([i, p[4][k + 1]]); if (p[0]) s.pages.add(p[0]); } });
  D.findings.forEach(f => { if (f[2] >= 0) S[f[2]].finds.push(f); });
  S.forEach((s, i) => { s.i = i; s.flagSet = new Set(s.flags.split(''));
    const per = {}; s.paras.forEach(([i, n]) => { const pg = PARAS[i][0]; if (pg) per[pg] = (per[pg] || 0) + n; });
    let best = 0, run = 0; for (let pg = 1; pg <= D.pages; pg++) { if (per[pg] && per[pg] / tot[pg] > 0.5) { run++; best = Math.max(best, run); } else run = 0; } s.block = best; });
  const classes = {}; S.forEach(s => classes[s.cls] = (classes[s.cls] || 0) + 1);
  $('m-classes').innerHTML = Object.entries(classes).sort((a, b) => b[1] - a[1]).map(([c, n]) => `<label><input type="checkbox" class="cls" value="${esc(c)}" checked> ${esc(c)} (${n})</label>`).join(' ');
  const fc = {}; S.forEach(s => s.flagSet.forEach(f => fc[f] = (fc[f] || 0) + 1));
  $('m-flags').innerHTML = Object.keys(FLAGS).filter(k => fc[k]).map(k => `<label title="${FLAGS[k]}"><input type="checkbox" class="flg" value="${k}"> <b>${k}</b> ${FLAGS[k]} (${fc[k]})</label>`).join(' ');
  let range = [1, D.pages || 1], selected = null, rows = [], drag = null;
  function paraRange() { if (!D.pages) return [0, N]; const a = firstParaOfPage[range[0]] ?? 0; let b = N;
    if (range[1] < D.pages) for (let pg = range[1] + 1; pg <= D.pages; pg++) if (pg in firstParaOfPage) { b = firstParaOfPage[pg]; break; } return [a, b]; }
  function apply() {
    const q = $('m-q').value.trim().toUpperCase(), cls = new Set([...document.querySelectorAll('.cls:checked')].map(e => e.value));
    const flg = [...document.querySelectorAll('.flg:checked')].map(e => e.value), all = $('m-all').checked;
    const minc = +$('m-minc').value || 0, blk = $('m-block').checked ? (+$('m-blockp').value || 1) : 0, [a, b] = paraRange();
    rows = S.filter(s => (!q || s.v.includes(q)) && cls.has(s.cls) && s.chars >= minc && (!blk || s.block >= blk)
      && (!flg.length || (all ? flg.every(f => s.flagSet.has(f)) : flg.some(f => s.flagSet.has(f))))
      && (s.paras.some(([i]) => i >= a && i < b) || s.finds.some(f => f[1] >= a && f[1] < b)));
    const key = $('m-sort').value;
    rows.sort({first: (x, y) => x.first - y.first, chars: (x, y) => y.chars - x.chars, places: (x, y) => y.places - x.places,
      value: (x, y) => x.v < y.v ? -1 : 1, date: (x, y) => (x.dates ? x.dates[0] : '~') < (y.dates ? y.dates[0] : '~') ? -1 : 1}[key]);
    draw();
  }
  const LABEL = 250, PADR = 16, STRIP_H = 54, AXIS = 22;
  function xmap(width) { const [a, b] = paraRange(), x0 = cum[a], span = (cum[b] - cum[a]) || 1, W = width - LABEL - PADR;
    return { a, b, x: i => LABEL + (cum[i] - x0) / span * W, w: i => plen[i] / span * W,
      inv: px => { const t = x0 + (px - LABEL) / W * span; let lo = a, hi = b - 1; while (lo < hi) { const m = (lo + hi + 1) >> 1; if (cum[m] <= t) lo = m; else hi = m - 1; } return lo; } }; }
  function setup(c, w, h) { const r = window.devicePixelRatio || 1; c.width = w * r; c.height = h * r; c.style.width = w + 'px'; c.style.height = h + 'px'; const g = c.getContext('2d'); g.setTransform(r, 0, 0, r, 0, 0); return g; }
  function rh() { return $('m-compact').checked ? 8 : 20; }
  function draw() {
    const width = $('m-lanes-wrap').clientWidth, M = xmap(width), set = new Set(rows.map(s => s.i));
    const g = setup($('m-strip'), width, STRIP_H + AXIS + 6);
    g.font = '12px Segoe UI, sans-serif'; g.fillStyle = '#1F1F1F'; g.fillText('Document', 8, 20);
    g.fillStyle = '#5C6370'; g.fillText(D.pages ? `pages ${range[0]}–${range[1]}` : 'pages not known', 8, 36);
    for (let i = M.a; i < M.b; i++) { let x = M.x(i); const p = PARAS[i];
      for (let k = 0; k < p[4].length; k += 2) { const s = S[p[4][k]], w = p[4][k + 1] / plen[i] * M.w(i);
        const on = selected !== null ? s.i === selected : set.has(s.i);
        g.fillStyle = on ? ($('m-colour').checked ? s.colour : '#333') : '#E3E7EE'; g.fillRect(x, 6, Math.max(w, 0.4), STRIP_H - 12); x += w; } }
    g.fillStyle = '#000';
    D.findings.forEach(f => { if (f[1] >= M.a && f[1] < M.b && (selected !== null ? f[2] === selected : set.has(f[2]))) g.fillRect(M.x(f[1]), STRIP_H - 6, 1.5, 6); });
    if (D.pages) { g.fillStyle = '#5C6370'; g.strokeStyle = '#AEB7C5'; const span = range[1] - range[0] + 1, step = span > 150 ? 25 : span > 60 ? 10 : span > 20 ? 5 : 1;
      for (let pg = range[0]; pg <= range[1]; pg++) if (pg === range[0] || pg % step === 0) { const i = firstParaOfPage[pg]; if (i === undefined) continue; const x = M.x(i);
        g.beginPath(); g.moveTo(x, STRIP_H); g.lineTo(x, STRIP_H + 6); g.stroke(); g.fillText(String(pg), x - 6, STRIP_H + 18); } }
    if (drag) { g.fillStyle = 'rgba(43,87,154,.2)'; g.fillRect(Math.min(drag[0], drag[1]), 0, Math.abs(drag[1] - drag[0]), STRIP_H); }
    const RH = rh(), l = setup($('m-lanes'), width, Math.max(rows.length * RH + 8, 60));
    rows.forEach((s, r) => { const y = 4 + r * RH;
      if (s.i === selected) { l.fillStyle = '#DCE6F4'; l.fillRect(0, y, width, RH); } else if (r % 2 === 0) { l.fillStyle = '#F3F6FB'; l.fillRect(0, y, width, RH); }
      if (RH > 10) { l.fillStyle = s.colour; l.fillRect(8, y + 5, 10, 10); l.fillStyle = '#1F1F1F'; l.font = '12px Consolas, monospace'; l.fillText(s.v, 24, y + 14);
        l.fillStyle = '#5C6370'; l.font = '11px Segoe UI, sans-serif'; l.fillText((s.chars ? s.chars.toLocaleString() + ' ch' : s.cls.toLowerCase()) + (s.root ? ' · root' : ''), 112, y + 14);
        l.fillStyle = '#000'; l.font = 'bold 11px Segoe UI, sans-serif'; l.fillText(s.flags, 214, y + 14); }
      l.fillStyle = '#333'; s.paras.forEach(([i, n]) => { if (i >= M.a && i < M.b) l.fillRect(M.x(i), y + 2, Math.max(n / plen[i] * M.w(i), 1), RH - 4); });
      l.fillStyle = '#B00020'; s.finds.forEach(f => { if (f[1] >= M.a && f[1] < M.b) l.fillRect(M.x(f[1]) - 1, y + RH - 3, 3, 3); }); });
    $('m-summary').innerHTML = `<b>${rows.length}</b> of ${S.length} sessions shown` + (D.pages ? ` · pages <b>${range[0]}–${range[1]}</b>` : '') +
      (selected !== null ? ` · selected <b class="mono">${S[selected].v}</b> (<a href="${R.textPage}#s=${S[selected].v}">show its text</a>)` : '');
  }
  function tip(e, h) { const t = $('tip'); t.innerHTML = h; t.style.display = 'block'; t.style.left = Math.min(e.clientX + 14, innerWidth - 480) + 'px'; t.style.top = (e.clientY + 14) + 'px'; }
  const strip = $('m-strip');
  strip.addEventListener('mousedown', e => { if (D.pages) drag = [e.offsetX, e.offsetX]; });
  strip.addEventListener('mousemove', e => { if (drag) { drag[1] = e.offsetX; draw(); return; }
    const M = xmap($('m-lanes-wrap').clientWidth); if (e.offsetX < LABEL) { $('tip').style.display = 'none'; return; }
    const p = PARAS[M.inv(e.offsetX)], who = []; for (let k = 0; k < p[4].length; k += 2) who.push(`<b class="mono">${S[p[4][k]].v}</b> ${p[4][k + 1]}`);
    tip(e, `Page ${p[0] || '—'} · ${esc(p[2])} · paragraph ${esc(p[3])}<br>${who.join(', ')}<br>${esc(p[5])}`); });
  strip.addEventListener('mouseleave', () => $('tip').style.display = 'none');
  window.addEventListener('mouseup', () => { if (!drag) return; const d = drag; drag = null;
    if (Math.abs(d[1] - d[0]) < 4) { selected = null; draw(); return; }
    const M = xmap($('m-lanes-wrap').clientWidth), p0 = PARAS[M.inv(Math.min(d[0], d[1]))][0] || range[0], p1 = PARAS[M.inv(Math.max(d[0], d[1]))][0] || range[1];
    range = [p0, Math.max(p0, p1)]; $('m-p0').value = range[0]; $('m-p1').value = range[1]; apply(); });
  $('m-lanes').addEventListener('mousemove', e => { const s = rows[Math.floor((e.offsetY - 4) / rh())]; if (!s) { $('tip').style.display = 'none'; return; }
    const M = xmap($('m-lanes-wrap').clientWidth);
    if (e.offsetX < LABEL) { tip(e, `<b class="mono">${s.v}</b> · ${esc(s.cls)}<br>${s.chars.toLocaleString()} characters in ${s.places} places, ${s.pages.size} pages` +
      (s.dates ? `<br>recorded dates ${s.dates[0]} to ${s.dates[1]}` : '') + (s.flags ? `<br>${s.flags.split('').map(f => FLAGS[f]).join('; ')}` : '')); return; }
    const i = M.inv(e.offsetX), p = PARAS[i]; let n = 0; for (let k = 0; k < p[4].length; k += 2) if (p[4][k] === s.i) n += p[4][k + 1];
    const f = s.finds.filter(f => Math.abs(M.x(f[1]) - e.offsetX) < 4);
    tip(e, `<b class="mono">${s.v}</b> · page ${p[0] || '—'} · ${esc(p[2])}, paragraph ${esc(p[3])}<br>${n ? n + ' characters from this session here' : 'no text from this session here'}<br>${esc(p[5])}` + f.map(x => `<br><b>${x[0]}</b> ${esc(x[3])}`).join('')); });
  $('m-lanes').addEventListener('mouseleave', () => $('tip').style.display = 'none');
  $('m-lanes').addEventListener('click', e => { const s = rows[Math.floor((e.offsetY - 4) / rh())]; if (s) { selected = s.i === selected ? null : s.i; draw(); } });
  ['m-q', 'm-minc', 'm-blockp'].forEach(id => $(id).addEventListener('input', apply));
  ['m-sort', 'm-block', 'm-colour', 'm-compact', 'm-all'].forEach(id => $(id).addEventListener('change', apply));
  document.querySelectorAll('.cls, .flg').forEach(e => e.addEventListener('change', apply));
  function setRange() { const a = Math.max(1, Math.min(D.pages, +$('m-p0').value || 1)); range = [a, Math.max(a, Math.min(D.pages, +$('m-p1').value || D.pages))]; apply(); }
  $('m-p0').addEventListener('change', setRange); $('m-p1').addEventListener('change', setRange);
  $('m-pall').addEventListener('click', () => { range = [1, D.pages || 1]; $('m-p0').value = 1; $('m-p1').value = D.pages; apply(); });
  $('m-p0').value = 1; $('m-p1').value = D.pages || 1; if (!D.pages) document.querySelectorAll('.m-pages').forEach(e => e.style.display = 'none');
  window.addEventListener('resize', draw); apply();
}
'''

_HTML_MAP_BODY = '''
<p>The top strip is the document in reading order (body, then headers, footers, notes and comments), coloured by
session; width follows the number of characters. Below, one row per session in grey, so the map can be read
without colour. Black ticks under the strip and red ticks in the rows mark findings. Drag across the strip to
zoom to those pages; click a row to select a session; hover for details.</p>
<div class="note">__PAGES_NOTE__</div>
<div class="tools">
  <input type="search" id="m-q" placeholder="Find a session value" aria-label="Find a session value">
  <span class="m-pages">Pages <input type="number" id="m-p0" min="1" style="width:70px"> to <input type="number" id="m-p1" min="1" style="width:70px"> <button id="m-pall">All pages</button></span>
  <label>Order rows by <select id="m-sort"><option value="first">first appearance</option><option value="chars">characters written</option>
    <option value="places">places edited</option><option value="value">session value</option><option value="date">earliest recorded date</option></select></label>
</div>
<div class="tools"><span>Class:</span> <span id="m-classes"></span></div>
<div class="tools"><span>Only sessions with:</span> <span id="m-flags"></span> <label><input type="checkbox" id="m-all"> all ticked (otherwise any)</label></div>
<div class="tools"><label>At least <input type="number" id="m-minc" value="0" min="0" style="width:80px"> characters</label>
  <label><input type="checkbox" id="m-block"> wrote a block of at least <input type="number" id="m-blockp" value="2" min="1" style="width:50px"> pages</label>
  <label><input type="checkbox" id="m-colour" checked> session colours in the strip</label> <label><input type="checkbox" id="m-compact"> compact rows</label></div>
<div class="tools" id="m-summary"></div>
<canvas id="m-strip"></canvas>
<div id="m-lanes-wrap" style="max-height:70vh; overflow:auto; border-top:1px solid var(--line)"><canvas id="m-lanes"></canvas></div>
<p class="foot">Letters: P pasted from another document, T tracked change, C comment, H hidden or hard-to-see text,
F formatting changed in this session, D date, L file path or link, A language other than the main one,
G _GoBack bookmark (the cursor at the last save), X text deleted with Track Changes (typed or deleted in this
session; deleted text is not drawn in the strip, which shows the document as it reads now).</p>
'''


def _slug(title):
    return re.sub(r'[^a-z0-9]+', '-', title.lower()).strip('-') + '.html'


def _json_for_html(obj):
    """JSON that is safe inside a <script> element."""
    return json.dumps(obj, ensure_ascii=False, separators=(',', ':')).replace('</', '<\\/').replace('<!--', '<\\!--')


class _HtmlDoc:
    """Collects the report as parts for the HTML report. It offers the few
    python-docx methods the report sections use, so the same section code
    writes both formats."""

    def __init__(self):
        self.title = 'RSID Forensic Mapping Report'
        self.intro = []
        self.parts = []
        self.specials = {}

    def _blocks(self):
        return self.parts[-1]['blocks'] if self.parts else self.intro

    def add_heading(self, text, level=1):
        if level == 0:
            self.title = text
        elif level == 1:
            self.parts.append({'title': text, 'slug': _slug(text), 'blocks': []})
        else:
            self._blocks().append(['h', level, text])
        return None

    def add_paragraph(self, text=''):
        self._blocks().append(['p', text])
        return None

    def add_table_data(self, headers, rows):
        name = re.sub(r'[^A-Za-z0-9]+', '_', self.parts[-1]['title'] if self.parts else 'table')
        self._blocks().append(['t', {'h': [str(h) for h in headers],
                                     'r': [[str(c) for c in row] for row in rows], 'name': name}])

    def add_special(self, kind, title, payload):
        self.parts.append({'title': title, 'slug': _slug(title), 'blocks': [], 'special': kind})
        self.specials[kind] = payload


class _ReportTee:
    """Sends each report call to a Word document and an _HtmlDoc."""

    def __init__(self, *docs):
        self.docs = [d for d in docs if d is not None]

    def add_heading(self, text, level=1):
        note = _guide_ref_text(text) if level == 1 else None
        for d in self.docs:
            heading = d.add_heading(text, level=level)
            if note and isinstance(d, _HtmlDoc):
                d.parts[-1]['guide'] = note
            elif note:
                _add_footnote(d, heading, note)

    def add_paragraph(self, text=''):
        for d in self.docs:
            d.add_paragraph(text)


_FOOTNOTES_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml'
_FOOTNOTES_RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes'


def _footnotes_root(doc):
    """The w:footnotes element of a python-docx Document, adding the part,
    its separators and settings the first time."""
    root = getattr(doc, '_rsid_footnotes', None)
    if root is not None:
        return root
    from docx.opc.part import XmlPart
    from docx.opc.packuri import PackURI
    from docx.oxml import parse_xml
    xml = (f'<w:footnotes xmlns:w="{W_NS}">'
           '<w:footnote w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" '
           'w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>'
           '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" '
           'w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>'
           '</w:footnotes>')
    part = XmlPart(PackURI('/word/footnotes.xml'), _FOOTNOTES_CT, parse_xml(xml), doc.part.package)
    doc.part.relate_to(part, _FOOTNOTES_RT)
    settings = doc.settings.element
    if settings.find(_w('footnotePr')) is None:
        pr = parse_xml(f'<w:footnotePr xmlns:w="{W_NS}"><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>')
        anchor = next((settings.find(_w(t)) for t in ('endnotePr', 'compat', 'docVars', 'rsids')
                       if settings.find(_w(t)) is not None), None)
        if anchor is not None:
            anchor.addprevious(pr)
        else:
            settings.append(pr)
    doc._rsid_footnotes = part.element
    return part.element


def _add_footnote(doc, paragraph, text):
    """Add a footnote holding text, with its reference mark at the end of
    paragraph, to a python-docx Document."""
    from docx.oxml import parse_xml
    root = _footnotes_root(doc)
    fid = max([int(f.get(_w('id'))) for f in root.findall(_w('footnote'))] + [0]) + 1
    sup = '<w:rPr><w:vertAlign w:val="superscript"/></w:rPr>'
    root.append(parse_xml(
        f'<w:footnote xmlns:w="{W_NS}" w:id="{fid}"><w:p><w:pPr><w:spacing w:after="0"/></w:pPr>'
        f'<w:r>{sup}<w:footnoteRef/></w:r><w:r><w:rPr><w:sz w:val="18"/></w:rPr>'
        f'<w:t xml:space="preserve"> {html_escape(text)}</w:t></w:r></w:p></w:footnote>'))
    paragraph._p.append(parse_xml(f'<w:r xmlns:w="{W_NS}">{sup}<w:footnoteReference w:id="{fid}"/></w:r>'))


def _html_docs(doc):
    docs = doc.docs if isinstance(doc, _ReportTee) else [doc]
    return [d for d in docs if isinstance(d, _HtmlDoc)]


def _html_page(title, nav_html, header_right, body_html, data, scripts=''):
    return ('<!DOCTYPE html>\n<html lang="en"><head><meta charset="utf-8">'
            '<meta name="viewport" content="width=device-width, initial-scale=1">'
            f'<title>{html_escape(title)}</title><style>{_HTML_CSS}</style></head><body>'
            '<div id="bar"><div class="logo" aria-hidden="true">R</div><div><h1>'
            f'{html_escape(title)}</h1><div class="sub">RSID Forensic Mapping Report</div></div>'
            f'<div class="right">{header_right}</div></div>'
            f'<div id="wrap"><nav aria-label="Report parts">{nav_html}</nav><main>{body_html}</main></div>'
            '<div id="tip" role="tooltip"></div>'
            f'<script type="application/json" id="report-data">{_json_for_html(data)}</script>'
            f'<script>{_HTML_JS}{scripts}</script></body></html>')


def html_escape(text):
    return (str(text).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
            .replace('"', '&quot;'))




class RibbonButton(tk.Button):
    def __init__(self, parent, **kw):
        kw.setdefault('bg', C['ribbon_bg'])
        kw.setdefault('fg', C['ribbon_fg'])
        kw.setdefault('activebackground', C['ribbon_btn_hover'])
        kw.setdefault('activeforeground', C['ribbon_fg'])
        kw.setdefault('relief', tk.FLAT)
        kw.setdefault('bd', 0)
        kw.setdefault('padx', 16)
        kw.setdefault('pady', 6)
        kw.setdefault('cursor', 'hand2')
        kw.setdefault('font', ('Segoe UI', 9))
        super().__init__(parent, **kw)
        self.bind('<Enter>', lambda e: self.config(bg=C['ribbon_btn_hover']))
        self.bind('<Leave>', lambda e: self.config(bg=C['ribbon_bg']))
        self.bind('<ButtonPress-1>', lambda e: self.config(bg=C['ribbon_btn_press']))
        self.bind('<ButtonRelease-1>', lambda e: self.config(bg=C['ribbon_btn_hover']))

class SidebarButton(tk.Button):
    def __init__(self, parent, **kw):
        kw.setdefault('bg', C['ribbon_bg'])
        kw.setdefault('fg', C['ribbon_fg'])
        kw.setdefault('activebackground', C['ribbon_btn_hover'])
        kw.setdefault('activeforeground', C['ribbon_fg'])
        kw.setdefault('relief', tk.FLAT)
        kw.setdefault('bd', 0)
        kw.setdefault('padx', 10)
        kw.setdefault('pady', 5)
        kw.setdefault('cursor', 'hand2')
        kw.setdefault('font', ('Segoe UI', 8))
        super().__init__(parent, **kw)
        self.bind('<Enter>', lambda e: self.config(bg=C['ribbon_btn_hover']))
        self.bind('<Leave>', lambda e: self.config(bg=C['ribbon_bg']))

class RsidRow(tk.Frame):
    def __init__(self, parent, rsid, count, on_pick, on_reset, row_index, **kw):
        bg = C['row_bg'] if row_index % 2 == 0 else C['row_bg_alt']
        super().__init__(parent, bg=bg, **kw)
        self._bg = bg
        self.rsid = rsid

        self.swatch = tk.Canvas(self, width=22, height=22,
                                bg=bg, highlightthickness=1,
                                highlightbackground=C['row_border'],
                                cursor='hand2')
        self.swatch.pack(side=tk.LEFT, padx=(8, 6), pady=6)
        self._draw_swatch(C['swatch_empty'])
        self.swatch.bind('<Button-1>', lambda e: on_pick(rsid))

        self.lbl_frame = tk.Frame(self, bg=bg)
        self.lbl_frame.pack(side=tk.LEFT, fill=tk.X, expand=True, pady=6)

        self.rsid_lbl = tk.Label(self.lbl_frame, text=rsid,
                                 font=('Consolas', 9, 'bold'),
                                 bg=bg, fg=C['row_fg'], cursor='hand2')
        self.rsid_lbl.pack(anchor=tk.W)
        self.rsid_lbl.bind('<Button-1>', lambda e: on_pick(rsid))

        self.count_lbl = tk.Label(self.lbl_frame,
                                  text=f'{count} occurrence{"s" if count != 1 else ""}',
                                  font=('Segoe UI', 7),
                                  bg=bg, fg=C['text_muted'])
        self.count_lbl.pack(anchor=tk.W)

        self.reset_lbl = tk.Label(self, text='Reset',
                                  font=('Segoe UI', 8, 'underline'),
                                  bg=bg, fg=C['reset_fg'], cursor='hand2')
        self.reset_lbl.pack(side=tk.RIGHT, padx=(4, 10))
        self.reset_lbl.bind('<Button-1>', lambda e: on_reset(rsid))

        for widget in (self, self.lbl_frame, self.rsid_lbl,
                       self.count_lbl, self.swatch, self.reset_lbl):
            widget.bind('<Enter>', self._on_enter)
            widget.bind('<Leave>', self._on_leave)

    def _draw_swatch(self, color):
        self.swatch.delete('all')
        self.swatch.create_rectangle(2, 2, 20, 20, fill=color,
                                     outline=C['row_border'])

    def set_color(self, hex_color):
        self._draw_swatch(hex_color)
        self.swatch.config(highlightbackground='#888888')

    def clear_color(self):
        self._draw_swatch(C['swatch_empty'])
        self.swatch.config(highlightbackground=C['row_border'])

    def _on_enter(self, _e):
        self._set_row_bg(C['row_hover'])

    def _on_leave(self, _e):
        # <Leave> also fires when the pointer moves from the row onto one of
        # its own child widgets. Only revert to the base colour if the pointer
        # has genuinely left this row, otherwise the background flickers
        # back to white as the mouse moves across the row.
        x, y = self.winfo_pointerxy()
        widget = self.winfo_containing(x, y)
        while widget is not None:
            if widget is self:
                return
            widget = getattr(widget, 'master', None)
        self._set_row_bg(self._bg)

    def _set_row_bg(self, color):
        # Recolour every part of the row, including lbl_frame (the container
        # behind the rsid/count labels) so the hover fill is solid with no
        # white showing through.
        for w in (self, self.lbl_frame, self.swatch,
                  self.rsid_lbl, self.count_lbl, self.reset_lbl):
            try:
                w.config(bg=color)
            except Exception:
                pass

def _reveal_in_file_manager(path):
    """Open the folder holding *path* in the system file manager, with the
    file selected where the platform supports it."""
    path = os.path.normpath(os.path.abspath(path))
    folder = os.path.dirname(path)
    system = platform.system()
    if system == 'Windows':
        if os.path.exists(path):
            subprocess.Popen(['explorer', '/select,', path])
        else:
            os.startfile(folder)
    elif system == 'Darwin':
        subprocess.Popen(['open', '-R', path] if os.path.exists(path) else ['open', folder])
    else:
        subprocess.Popen(['xdg-open', folder])


def _open_with_default_app(path):
    """Open a file with the application the system associates with it
    (Microsoft Word, for a .docx report)."""
    system = platform.system()
    if system == 'Windows':
        os.startfile(path)
    elif system == 'Darwin':
        subprocess.Popen(['open', path])
    else:
        subprocess.Popen(['xdg-open', path])


class ReportProgressDialog(tk.Toplevel):
    """Modal window shown while the RSID report is generated: a progress bar
    and the current step. While it is open the main window takes no input,
    so another document cannot be opened or saved, and the main window
    cannot be closed. Each step() lets Tk redraw the windows."""

    def __init__(self, parent):
        super().__init__(parent)
        self.parent = parent
        self.withdraw()
        self.title('Generating RSID Report')
        self.configure(bg=C['page_bg'])
        self.resizable(False, False)
        self.transient(parent)
        tk.Label(self, text='Generating the RSID report…', font=('Segoe UI', 10, 'bold'),
                 bg=C['ribbon_bg'], fg=C['ribbon_fg'], padx=16, pady=10,
                 anchor=tk.W).pack(fill=tk.X)
        body = tk.Frame(self, bg=C['page_bg'], padx=16, pady=12)
        body.pack(fill=tk.BOTH, expand=True)
        self.step_var = tk.StringVar(value='Starting')
        tk.Label(body, textvariable=self.step_var, font=('Segoe UI', 9),
                 bg=C['page_bg'], fg=C['row_fg'], anchor=tk.W, width=56).pack(fill=tk.X)
        self.bar = ttk.Progressbar(body, orient=tk.HORIZONTAL, length=400,
                                   mode='determinate', maximum=100)
        self.bar.pack(fill=tk.X, pady=(8, 4))
        tk.Label(body, text='Please wait. Other actions are unavailable until the report is saved.',
                 font=('Segoe UI', 8), bg=C['page_bg'], fg=C['text_muted'],
                 anchor=tk.W).pack(fill=tk.X)
        # Closing either window mid-report would leave a partial report.
        self.protocol('WM_DELETE_WINDOW', self.bell)
        parent.protocol('WM_DELETE_WINDOW', parent.bell)
        self.update_idletasks()
        width = self.winfo_reqwidth()
        x = parent.winfo_rootx() + (parent.winfo_width() - width) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_reqheight()) // 3
        self.geometry(f'+{max(x, 0)}+{max(y, 0)}')
        self.deiconify()
        self.grab_set()
        self.parent.config(cursor='watch')
        self.update()

    def step(self, text, percent):
        """Show the current step and how far the report has got (0-100)."""
        self.step_var.set(text)
        self.bar['value'] = max(0, min(100, percent))
        self.update()

    def close(self):
        self.parent.config(cursor='')
        self.parent.protocol('WM_DELETE_WINDOW', self.parent.destroy)
        self.grab_release()
        self.destroy()


class ReportFormatDialog(tk.Toplevel):
    """Modal window asking which RSID report formats to write: a Word
    document, an HTML report (a folder opened in a web browser), or both.
    result is a set ('docx', 'html') or None for Not now."""

    def __init__(self, parent, default, opening):
        super().__init__(parent)
        self.withdraw()
        self.result = None
        self.title('Generate RSID Report')
        self.configure(bg=C['page_bg'])
        self.resizable(False, False)
        self.transient(parent)
        tk.Label(self, text='Generate an RSID report for this document?' if opening else 'Generate the RSID report',
                 font=('Segoe UI', 10, 'bold'), bg=C['ribbon_bg'], fg=C['ribbon_fg'], padx=16, pady=10,
                 anchor=tk.W).pack(fill=tk.X)
        body = tk.Frame(self, bg=C['page_bg'], padx=16, pady=10)
        body.pack(fill=tk.BOTH, expand=True)
        tk.Label(body, text=('The report records the examination details, the file\'s hashes and metadata, '
                             'the checks and findings, and the text of each rsidR value with its location, '
                             'page and paragraph. No other record of the source document is written until a '
                             'report is generated or a colourized copy is saved.'),
                 font=('Segoe UI', 9), bg=C['page_bg'], fg=C['row_fg'], justify=tk.LEFT,
                 wraplength=460, anchor=tk.W).pack(fill=tk.X)
        tk.Label(body, text='Write the report as:', font=('Segoe UI', 9, 'bold'), bg=C['page_bg'],
                 fg=C['row_fg'], anchor=tk.W).pack(fill=tk.X, pady=(10, 2))
        self.docx_var = tk.BooleanVar(value='docx' in default)
        self.html_var = tk.BooleanVar(value='html' in default)
        for var, label, note in (
                (self.docx_var, 'Word document (.docx)', 'One document to print, file or edit.'),
                (self.html_var, 'HTML report (a folder; opens in a web browser)',
                 'An overview page linking to each part and the logs, with searchable and sortable tables, '
                 'a list of sessions to step through, and an interactive session map. Works offline.')):
            tk.Checkbutton(body, text=label, variable=var, command=self._sync, font=('Segoe UI', 9),
                           bg=C['page_bg'], fg=C['row_fg'], activebackground=C['page_bg'],
                           anchor=tk.W).pack(fill=tk.X)
            tk.Label(body, text=note, font=('Segoe UI', 8), bg=C['page_bg'], fg=C['text_muted'],
                     justify=tk.LEFT, wraplength=440, anchor=tk.W).pack(fill=tk.X, padx=(24, 0))
        tk.Label(body, text=('Page numbers need Microsoft Word and can take a moment on long documents. '
                             'You can also generate the report later with Generate Report.'),
                 font=('Segoe UI', 8), bg=C['page_bg'], fg=C['text_muted'], justify=tk.LEFT,
                 wraplength=460, anchor=tk.W).pack(fill=tk.X, pady=(10, 0))
        bar = tk.Frame(self, bg=C['sidebar_bg'], padx=16, pady=10)
        bar.pack(fill=tk.X)
        RibbonButton(bar, text='Not now', command=self.destroy).pack(side=tk.RIGHT)
        self.ok_btn = RibbonButton(bar, text='Generate', command=self._ok)
        self.ok_btn.pack(side=tk.RIGHT, padx=(0, 8))
        self._sync()
        self.bind('<Escape>', lambda e: self.destroy())
        self.bind('<Return>', lambda e: self._ok())
        self.protocol('WM_DELETE_WINDOW', self.destroy)
        self.update_idletasks()
        width = max(self.winfo_reqwidth(), 460)
        x = parent.winfo_rootx() + (parent.winfo_width() - width) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_reqheight()) // 3
        self.geometry(f'+{max(x, 0)}+{max(y, 0)}')
        self.deiconify()
        self.grab_set()
        self.ok_btn.focus_set()
        self.wait_window()

    def _sync(self):
        """Generate needs at least one format."""
        self.ok_btn.config(state=tk.NORMAL if self.docx_var.get() or self.html_var.get() else tk.DISABLED)

    def _ok(self):
        chosen = {k for k, v in (('docx', self.docx_var), ('html', self.html_var)) if v.get()}
        if chosen:
            self.result = chosen
            self.destroy()


class FilesCreatedDialog(tk.Toplevel):
    """Modal window listing the files an action created, with Open Folder
    (opens the folder of the first file listed) and Close."""

    def __init__(self, parent, title, heading, files):
        # files: list of (description, path) or (description, None, message).
        # A path of None with no message means the file could not be written;
        # the earlier warning gave the reason.
        super().__init__(parent)
        self.withdraw()
        self.title(title)
        self.configure(bg=C['page_bg'])
        self.resizable(False, False)
        self.transient(parent)

        tk.Label(self, text=heading, font=('Segoe UI', 10, 'bold'),
                 bg=C['ribbon_bg'], fg=C['ribbon_fg'], padx=16, pady=10,
                 anchor=tk.W).pack(fill=tk.X)

        body = tk.Frame(self, bg=C['page_bg'], padx=16, pady=8)
        body.pack(fill=tk.BOTH, expand=True)
        self._folder_target = None
        for entry in files:
            description, file_path = entry[0], entry[1]
            message = entry[2] if len(entry) > 2 else None
            tk.Label(body, text=description, font=('Segoe UI', 8),
                     bg=C['page_bg'], fg=C['text_muted'], anchor=tk.W).pack(fill=tk.X, pady=(8, 0))
            if file_path:
                if self._folder_target is None:
                    self._folder_target = file_path
                tk.Label(body, text=os.path.basename(file_path), font=('Segoe UI', 9, 'bold'),
                         bg=C['page_bg'], fg=C['row_fg'], anchor=tk.W).pack(fill=tk.X)
                tk.Label(body, text=os.path.dirname(file_path), font=('Segoe UI', 8),
                         bg=C['page_bg'], fg=C['text_muted'], anchor=tk.W,
                         justify=tk.LEFT, wraplength=520).pack(fill=tk.X)
            elif message:
                tk.Label(body, text=message, font=('Segoe UI', 9, 'italic'),
                         bg=C['page_bg'], fg=C['text_muted'], anchor=tk.W,
                         justify=tk.LEFT, wraplength=520).pack(fill=tk.X)
            else:
                tk.Label(body, text='Not written. See the warning shown before this window.',
                         font=('Segoe UI', 9), bg=C['page_bg'], fg='#A4262C',
                         anchor=tk.W).pack(fill=tk.X)

        bar = tk.Frame(self, bg=C['sidebar_bg'], padx=16, pady=10)
        bar.pack(fill=tk.X)
        close_btn = RibbonButton(bar, text='Close', command=self.destroy)
        close_btn.pack(side=tk.RIGHT)
        if self._folder_target:
            RibbonButton(bar, text='Open Folder', command=self._open_folder).pack(side=tk.RIGHT, padx=(0, 8))

        self.bind('<Escape>', lambda e: self.destroy())
        self.protocol('WM_DELETE_WINDOW', self.destroy)

        # Centre over the main window, then make the window modal.
        self.update_idletasks()
        width = max(self.winfo_reqwidth(), 420)
        x = parent.winfo_rootx() + (parent.winfo_width() - width) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_reqheight()) // 3
        self.geometry(f'{width}x{self.winfo_reqheight()}+{max(x, 0)}+{max(y, 0)}')
        self.deiconify()
        self.grab_set()
        close_btn.focus_set()
        self.wait_window()

    def _open_folder(self):
        try:
            _reveal_in_file_manager(self._folder_target)
        except Exception as exc:
            logger.exception('Could not open folder')
            messagebox.showerror('Open Folder', f'Could not open the folder:\n{exc}', parent=self)
            return
        self.destroy()


# ---------------------------------------------------------------------------
# Main WordRsidColorizer Application
# ---------------------------------------------------------------------------
class WordRsidColorizer:
    def __init__(self, root):
        self.root = root
        self.root.title(f'{APP_NAME}  v{APP_VERSION}')
        self.root.geometry('1280x820')
        self.root.minsize(900, 600)
        self.root.configure(bg=C['app_bg'])

        self.current_file = None
        self.opened_at = None             # UTC time the open document was read and hashed
        self.report_path = None           # RSID report generated for the open document (HTML index if any)
        self.report_docx_path = None      # its Word version, if one was written
        self.html_report_path = None      # index.html of its HTML version, if one was written
        self.html_index_ctx = None
        self.html_logs = []
        self.report_btn = None            # ribbon button: Generate Report / Open Report
        self.report_in_progress = False   # True while the RSID report is being generated
        self.rsid_colors = {}
        self.auto_assigned = set()       # rsids whose current colour came from auto-colour
        self.auto_excluded = set()       # rsids reset while auto-colour is on: left uncoloured
        self.auto_colour_var = None      # BooleanVar for the auto-colour checkbox
        self.rsid_rows = {}
        self.rsid_dividers = {}          # divider frames keyed by rsid, for filter show/hide
        self.rsid_order = []             # rsid values in display order, for filter re-pack
        self.filter_var = None           # StringVar for the filter entry
        self.filter_clear_btn = None     # '×' label shown when filter is non-empty
        self.rsid_counts = {}            
        self.parts = []                  # story parts: body, headers, footers, notes, comments
        self.records = []                # one record per paragraph with visible text
        self.ref_map = {}                # (kind, id) -> body paragraph with the note/comment mark
        self.last_save_stats = {}        # part name -> text runs coloured in the last save
        self.temp_dir = None
        self._cached_page_map = {}

        # Forensic state
        self.source_hashes = None        
        self.source_metadata_core = {}
        self.source_metadata_app = {}

        self.namespaces = {
            'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
        }
        ET.register_namespace('w', self.namespaces['w'])

        self._build_ui()
        atexit.register(self._cleanup_temp)

    def _build_menu(self):
        """Build the application window top menubar hierarchy."""
        self.menubar = tk.Menu(self.root)
        self.report_menu = tk.Menu(self.menubar, tearoff=0)
        self.report_menu.add_command(label='Generate RSID Report…', command=self.generate_report)
        self.menubar.add_cascade(label='Reports', menu=self.report_menu)
        self.root.config(menu=self.menubar)


    def _build_paragraph_page_map(self, progress=None):
        """
        Returns {paragraph_number: page_number}. Requires Microsoft Word and pywin32.
        The mapping is generated once per report and cached to minimize COM calls.
        """
        if hasattr(self, "_cached_page_map") and self._cached_page_map:
            return self._cached_page_map

        page_map = {}
        if win32com is None or not self.current_file:
            if progress:
                progress('Microsoft Word automation is not available: page numbers will show "?"', 60)
            return page_map

        word = None
        doc = None
        try:
            if progress:
                progress('Starting Microsoft Word to find page numbers', 3)
            word = win32com.client.DispatchEx('Word.Application')
            word.Visible = False
            word.ScreenUpdating = False
            word.DisplayAlerts = False

            doc = word.Documents.Open(
                os.path.abspath(self.current_file),
                ReadOnly=True,
                AddToRecentFiles=False,
                Visible=False
            )

            wdActiveEndAdjustedPageNumber = 1
            para_count = doc.Paragraphs.Count

            for idx in range(1, para_count + 1):
                page_map[idx] = doc.Paragraphs(idx).Range.Information(
                    wdActiveEndAdjustedPageNumber
                )
                if progress and (idx % 10 == 0 or idx == para_count):
                    progress(f'Finding page numbers in Word: paragraph {idx:,} of {para_count:,}',
                             5 + 60 * idx // max(para_count, 1))

            self._cached_page_map = page_map

        except Exception as exc:
            logger.warning(f'Unable to determine page numbers: {exc}')
        finally:
            if doc:
                doc.Close(False)
            if word:
                word.Quit()

        return page_map

        word = None
        doc = None
        try:
            word = win32com.client.Dispatch('Word.Application')
            word.Visible = False
            doc = word.Documents.Open(os.path.abspath(self.current_file), ReadOnly=True)

            wdActiveEndAdjustedPageNumber = 1
            for idx in range(1, doc.Paragraphs.Count + 1):
                rng = doc.Paragraphs(idx).Range
                page_map[idx] = rng.Information(wdActiveEndAdjustedPageNumber)
        except Exception as exc:
            logger.warning(f'Unable to determine page numbers: {exc}')
        finally:
            if doc:
                doc.Close(False)
            if word:
                word.Quit()

        return page_map

    def generate_report(self, formats=None):
        """Forensic report: for each active rsidR value, the text it covers in
        the body, headers, footers, footnotes, endnotes and comments. formats
        is a set holding 'docx', 'html' or both; None asks."""
        if getattr(self, 'report_in_progress', False):
            return  # a report is already being generated
        if not self.current_file or not self.parts:
            messagebox.showwarning('Warning', 'No document loaded.')
            return
        if formats is None:
            formats = self._ask_report_formats(opening=False)
            if not formats:
                return

        base = os.path.splitext(os.path.basename(self.current_file))[0]
        want_docx, want_html = 'docx' in formats, 'html' in formats
        if want_docx:
            title, ext, types = 'Save RSID Report', '.docx', [('Word Documents', '*.docx'), ('All Files', '*.*')]
        else:
            title, ext, types = ('Save RSID Report (HTML: a folder is created with this name)', '.html',
                                 [('HTML report', '*.html'), ('All Files', '*.*')])
        save_path = filedialog.asksaveasfilename(
            title=title, defaultextension=ext,
            initialdir=os.path.dirname(self.current_file),
            initialfile=f'{base}_rsid_report_{_now_utc_filename_stamp()}{ext}',
            filetypes=types)
        if not save_path:
            return
        stem = os.path.splitext(os.path.abspath(save_path))[0]
        docx_path = stem + '.docx' if want_docx else None
        html_dir = None
        if want_html:
            html_dir, n = stem + '_html', 2
            while os.path.exists(html_dir):  # never write into an existing folder
                html_dir, n = f'{stem}_html_{n}', n + 1
        source = os.path.abspath(self.current_file)
        if docx_path and os.path.abspath(docx_path) == source:
            messagebox.showerror('Report Error', 'Choose a different file name: the source '
                                 'document must not be overwritten.')
            return

        progress = ReportProgressDialog(self.root)
        self.report_in_progress = True
        try:
            error = self._generate_report_to(docx_path, progress.step, html_dir=html_dir)
        finally:
            self.report_in_progress = False
            progress.close()
        if error is None:
            files = []
            if docx_path:
                files.append(('RSID report (Word document)', os.path.abspath(docx_path)))
            if html_dir:
                files.append(('RSID report (HTML: open index.html in a web browser)', self.html_report_path))
            FilesCreatedDialog(self.root, 'RSID Report Saved', 'The RSID report has been saved.', files)
        else:
            messagebox.showerror('Report Error', f'Failed to generate report framework:\n{error}')

    def _ask_report_formats(self, opening):
        """Ask which report formats to write. Returns a set, or None for not now."""
        dialog = ReportFormatDialog(self.root, getattr(self, 'report_formats_default', None) or {'docx'},
                                    opening)
        if dialog.result:
            self.report_formats_default = set(dialog.result)
        return dialog.result

    def _generate_report_to(self, save_path, step, html_dir=None):
        """Build the report and save it to save_path (a .docx; None for no
        Word report) and, when html_dir is given, write the HTML report folder
        there. step(text, percent) reports progress. Returns None once saved,
        or the exception."""
        try:
            step('Starting the report', 1)
            word = Document() if save_path else None
            html = _HtmlDoc() if html_dir else None
            doc = _ReportTee(word, html)
            doc.add_heading('RSID Forensic Mapping Report', level=0)
            doc.add_paragraph(f'Source document: {os.path.basename(self.current_file)}')
            self._add_examination_sections(doc)

            page_map = self._build_paragraph_page_map(progress=step)
            step('Reading tracked changes and comments', 66)
            events = self._timeline_events()
            _set_orientation(doc, landscape=True)
            step('Writing the Session Profile', 68)
            self._add_profile_section(doc, page_map, events)
            if html is not None:
                step('Preparing the Session Map', 70)
                html.add_special('map', 'Session Map', self._session_map_data(page_map))
                html.specials['text'] = self._text_search_data(page_map, events)
            step('Writing the Timeline', 72)
            self._add_timeline_section(doc, page_map, events)
            step('Writing Text Pasted from Another Document', 73)
            self._add_pasted_section(doc, page_map)
            step('Writing Language and Font by Session', 74)
            self._add_language_font_section(doc)
            step('Writing Hidden or Hard-to-See Text', 75)
            self._add_hidden_section(doc, page_map)
            step('Writing File Paths and Links', 76)
            self._add_paths_section(doc, page_map)
            _set_orientation(doc, landscape=False)
            step('Writing Edits Not Colourized', 78)
            self._add_uncolourized_section(doc, page_map)
            doc.add_heading('Text by rsidR Value', level=1)
            doc.add_paragraph(
                'For each session, the text whose effective rsidR is that session value. From version 2.0 '
                'the tables also list text deleted with Track Changes (w:delText), one row per deleted passage, '
                'with Tracked deletion saying so: under the session that typed it (its effective rsidR, the same '
                'rule as for visible text), "Deleted in" the session in its w:rsidDel; and under the session that '
                'deleted it, "Deleted in this session" with the session that typed it. Text moved with Track '
                'Changes is listed at its new place as visible text and at its old place as "Moved away". Rows '
                'with an empty Tracked deletion column are text that is in the document now.')
            deleters = {d[2] for rec in self.records for d in rec['deleted'] if d[2]}
            typed_del = {d[1] for rec in self.records for d in rec['deleted'] if d[1]}
            active_rsids = sorted({r for r, c in self.rsid_counts.items() if c > 0} | deleters | typed_del)

            for number, rsid in enumerate(active_rsids, 1):
                step(f'Writing Text by rsidR Value: {number:,} of {len(active_rsids):,}',
                     80 + 13 * number // max(len(active_rsids), 1))
                rows = []
                for rec in self.records:
                    text = ''.join(t for t, r in rec['segments'] if r == rsid)
                    if not text.strip() and rec['para_rsid'] == rsid:
                        text = ''.join(t for t, _ in rec['segments'])
                    text = text.strip()
                    page = self._page_for(rec['page_ref'], page_map)
                    if text:
                        rows.append((rec['location'], page, rec['para'], text, ''))
                    for dtext, typed, deleted_in, how in rec['deleted']:
                        dtext = dtext.strip()
                        if not dtext:
                            continue
                        verb = 'Moved away' if how == 'Moved away' else 'Deleted'
                        if typed == rsid:
                            note = (f'{verb} in this session (tracked)' if deleted_in == rsid
                                    else f'{verb} in {deleted_in or "an unrecorded session"} (tracked)')
                            rows.append((rec['location'], page, rec['para'], dtext, note))
                        elif deleted_in == rsid:
                            rows.append((rec['location'], page, rec['para'], dtext,
                                         f'{verb} in this session; typed in {typed or "unknown"} (tracked)'))
                if not rows:
                    continue
                doc.add_heading(f'RSID Value Reference: {rsid}', level=2)
                _add_table(doc, ('Location', 'Page #', 'Paragraph #', 'Extracted Text Segments',
                                 'Tracked deletion'), rows)

            if word is not None:
                step('Saving the Word report', 93)
                word.save(save_path)
            if html is not None:
                self.html_report_path = self._write_html_report(html, html_dir, save_path, step)
            step('Report saved', 100)
            # Open Report opens the HTML index when there is one, else the Word report.
            self.report_path = self.html_report_path if html is not None else os.path.abspath(save_path)
            self.report_docx_path = os.path.abspath(save_path) if save_path else None
            self._update_report_button()
            return None
        except Exception as exc:
            logger.exception('Failed to generate report')
            return exc

    def _environment_items(self):
        """(label, value) pairs describing the tool and computer."""
        try:
            user = getpass.getuser()
        except Exception:
            user = '(unknown)'
        return [('Tool', f'{APP_NAME} v{APP_VERSION}'), ('Python', platform.python_version()),
                ('Platform', platform.platform()), ('Host', socket.gethostname()), ('OS user', user)]

    def _metadata_items(self):
        """(label, value) pairs of the source document's stored properties."""
        c = self.source_metadata_core or {}
        a = self.source_metadata_app or {}
        return [
            ('Title', c.get('title')), ('Subject', c.get('subject')),
            ('Author (creator)', c.get('creator')), ('Last modified by', c.get('last_modified_by')),
            ('Created', c.get('created')), ('Last modified', c.get('modified')),
            ('Last printed', c.get('last_printed')),
            ('Revision number', c.get('revision')), ('Keywords', c.get('keywords')),
            ('Description', c.get('description')), ('Category', c.get('category')),
            ('Content status', c.get('content_status')),
            ('Application', a.get('Application')), ('App version', a.get('AppVersion')),
            ('Company', a.get('Company')), ('Manager', a.get('Manager')),
            ('Template', a.get('Template')), ('Total edit minutes', a.get('TotalTime')),
            ('Pages', a.get('Pages')), ('Words', a.get('Words')),
            ('Characters', a.get('Characters')), ('Document security', a.get('DocSecurity')),
        ]

    def _recheck_source_hashes(self):
        """Hash the source document again and compare with the hashes taken
        when it was opened."""
        try:
            now = _compute_file_hashes(self.current_file)
        except Exception as exc:
            return f'Could not be read again: {exc}'
        if self.source_hashes and now['sha256'] == self.source_hashes['sha256'] \
                and now['md5'] == self.source_hashes['md5']:
            return 'Match the hashes above: the file is unchanged since it was opened'
        return (f'DO NOT MATCH: the file changed after it was opened. SHA-256 now {now["sha256"]}, '
                f'MD5 now {now["md5"]}, size now {now["size"]:,} bytes. The report describes the '
                f'file as it was when opened.')

    def _add_examination_sections(self, doc):
        """Report sections that were the examination log up to v1.9.2: the
        examination details, the file, its metadata, the parts read, the
        rsidR values and a summary of the findings."""
        def pairs(rows, widths=(2.2, 4.3)):
            _add_table(doc, ('Item', 'Value'), [(k, _format_value(v)) for k, v in rows],
                       size=9, widths=widths)

        report_time = datetime.now(timezone.utc)
        doc.add_heading('Examination Details', level=1)
        pairs([('Report generated', report_time.strftime('%Y-%m-%d %H:%M:%S UTC')),
               ('Source document opened and hashed', self.opened_at or 'Unknown')]
              + self._environment_items())

        doc.add_heading('File Under Examination', level=1)
        h = self.source_hashes or {}
        pairs([('File name', os.path.basename(self.current_file)),
               ('File path', self.current_file),
               ('File size', f'{h["size"]:,} bytes' if h else 'Unknown'),
               ('SHA-256 (when opened)', h.get('sha256', 'Unknown')),
               ('MD5 (when opened)', h.get('md5', 'Unknown')),
               ('Hashes when this report was generated', self._recheck_source_hashes())])

        doc.add_heading('Document Metadata', level=1)
        doc.add_paragraph('Properties stored in docProps/core.xml and docProps/app.xml, as found in the '
                          'file. They can be edited, and dates depend on the clock of the computer that '
                          'saved the document.')
        pairs(self._metadata_items())
        self._add_metadata_checks_section(doc, report_time)
        self._add_editor_section(doc)
        self._add_package_section(doc)

        doc.add_heading('Parts Examined', level=1)
        counts = {}
        for rec in self.records:
            if rec['has_text']:
                counts[rec['part']] = counts.get(rec['part'], 0) + 1
        _add_table(doc, ('Part', 'Description', 'Paragraphs with text'),
                   [(p['name'], p['label'], counts.get(p['name'], 0)) for p in self.parts],
                   size=9, widths=(2.2, 3.0, 1.3))

        doc.add_heading('rsidR Values Discovered', level=1)
        active = sorted(((r, c) for r, c in self.rsid_counts.items() if c > 0),
                        key=lambda x: (-x[1], x[0]))
        root = getattr(self, 'rsid_root', None)
        doc.add_paragraph(
            f'Values listed in the w:rsids table of word/settings.xml that are found as w:rsidR in the '
            f'parts examined: {len(active)}. Occurrences counts the w:rsidR attributes holding each '
            f'value ({sum(c for _, c in active):,} in all), as shown in the application\'s rsidR list. '
            f'Document root (w:rsidRoot): {root or "not recorded"}.')
        if active:
            _add_table(doc, ('rsidR value', 'Occurrences'),
                       [(r + (' (root)' if r == root else ''), f'{c:,}') for r, c in active],
                       size=9, widths=(2.2, 1.3))

        self._add_classes_section(doc)
        events = self._timeline_events()
        self._add_ordering_section(doc, {}, events)

        doc.add_heading('Summary of Findings', level=1)
        events = self._timeline_events()
        dated = sorted((e['date'] or e['utc']) for e in events if e['date'] or e['utc'])
        tracked = [e for e in events if not e['kind'].startswith('Comment')]
        pasted = self._pasted_runs()
        values = sorted({fmt for _rec, _t, _typed, fmt in pasted})
        formatted, para_formatted, textless, no_text_sessions = self._uncolourized_edits()
        rows = [('Tracked changes (see Timeline)', f'{len(tracked):,}'),
                ('Comments (see Timeline)', f'{len(events) - len(tracked):,}'),
                ('Tracked changes and comments with a recorded date',
                 f'{len(dated):,}' + (f', from {dated[0]} to {dated[-1]} (as recorded)' if dated else '')),
                ('Passages pasted from another document (see Text Pasted from Another Document)',
                 f'{len(pasted):,}')]
        gone_pasted = [x for rec in self.records for x in rec['fmt_deleted'] if x[2] not in set(self.rsid_counts)]
        if gone_pasted:
            rows[-1] = (rows[-1][0], rows[-1][1] + f' (and {len(gone_pasted):,} later deleted with Track Changes)')
        for fmt in values:
            n = sum(1 for x in pasted if x[3] == fmt)
            sessions = sorted({x[2] for x in pasted if x[3] == fmt and x[2]})
            rows.append((f'    rsidRPr {fmt}, not in settings.xml',
                         f'{n:,} passage(s), pasted in {", ".join(sessions) or "unknown"}'))
        dels = [d for rec in self.records for d in rec['deleted'] if d[0].strip()]
        rows.append(('Text deleted with Track Changes (see Text by rsidR Value)',
                     f'{sum(len(d[0]) for d in dels):,} characters in {len(dels):,} passage(s)'
                     + (f'; typed in {len({d[1] for d in dels if d[1]})} session(s), deleted in '
                        f'{", ".join(sorted({d[2] for d in dels if d[2]})) or "unrecorded sessions"}' if dels else '')))
        rows += [('Text formatted in a different session (see Edits Not Colourized)', f'{len(formatted):,}'),
                 ('Paragraph formatting changed in a different session', f'{len(para_formatted):,}'),
                 ('Paragraphs without text', f'{len(textless):,}'),
                 ('Sessions that left no visible text',
                  f'{len(no_text_sessions):,}' + (': ' + ', '.join(r for r, _ in no_text_sessions)
                                                  if no_text_sessions else ''))]
        classes = {}
        for cls, _where in self._session_classes().values():
            classes[cls] = classes.get(cls, 0) + 1
        checks = self._metadata_checks(report_time)
        lang = self._language_font_profile()
        totals = {}
        for f in lang.values():
            for (l, _d), n in f['langs'].items():
                totals[l] = totals.get(l, 0) + n
        main = max(totals, key=totals.get) if totals else None
        other_lang = sorted(r for r, f in lang.items()
                            if any(l not in (main, 'not recorded') for (l, _d) in f['langs']))
        paths = self._file_paths()
        users = sorted({n.split('"')[1] for *_x, n in paths if 'user folder' in n})
        rows = [('Signs of a program other than desktop Word (see Editor and Session Record Check)',
                 f'{len(self._editor_signs()):,}'),
                ('Metadata comparisons marked Check (see Metadata Consistency Checks)',
                 f'{sum(1 for *_x, ok in checks if not ok):,} of {len(checks):,}'),
                ('Session values by class (see Session Classification)',
                 '; '.join(f'{k}: {n:,}' for k, n in sorted(classes.items(), key=lambda kv: -kv[1]))
                 or 'none')] + rows + [
                ('Sessions with text in a language other than the main one'
                 + (f' ({main})' if main else '') + ' (see Language and Font by Session)',
                 f'{len(other_lang):,}' + (': ' + ', '.join(other_lang) if other_lang else '')),
                ('Hidden or hard-to-see passages (see Hidden or Hard-to-See Text)',
                 f'{len(self._hidden_runs()):,}'),
                ('Package checks marked Check (see Package Integrity Checks)',
                 f'{sum(1 for *_x, ok in self._package_checks() if not ok):,}'),
                ('Session ordering hints (see Session Ordering Hints)', self._hint_summary(events)),
                ('Other dates: pictures, embedded files, date fields, dates in the text and document '
                 'properties (see Timeline)', f'{len(self._other_dates()):,}'),
                ('File paths and links (see File Paths and Links)',
                 f'{len(paths):,}' + (f'; user folders: {", ".join(users)}' if users else ''))]
        _add_table(doc, ('Finding', 'Result'), rows, size=9, widths=(4.0, 2.5))

        doc.add_heading('Locations and Page Numbers', level=1)
        doc.add_paragraph(
            'Location gives the part of the document that holds the text (body, header, footer, '
            'footnote, endnote or comment) and, where relevant, its table cell, text box or caption. '
            'Paragraph # counts body paragraphs from the start of the document; for a text box, header, '
            'footer, note or comment it counts paragraphs within that item. Page # for a footnote, '
            'endnote or comment is the page of its reference mark in the body, and for a text box the '
            'page of the paragraph it is anchored to. Headers and footers appear on several pages and '
            'show "\u2014". Page numbers need Microsoft Word; "?" means a page could not be determined.')

    # ── v2.0 analyses ──────────────────────────────────────────────────────

    def _style_rsid_usage(self):
        """{rsid: {'styles.xml w:rsid': count, ...}} for session values in the
        styles and numbering parts: w:rsid* attributes and the w:rsid
        elements Word writes inside each style."""
        aux = getattr(self, 'aux_roots', {})
        usage = {}
        for name in ('word/styles.xml', 'word/numbering.xml'):
            root = aux.get(name)
            if root is None:
                continue
            short = name.split('/')[-1]
            for rsid, attrs in _rsid_attribute_usage([{'root': root}]).items():
                for attr, n in attrs.items():
                    key = f'{short} {attr}'
                    usage.setdefault(rsid, {})[key] = usage.get(rsid, {}).get(key, 0) + n
            for el in root.iter(_w('rsid')):
                val = el.get(_w('val'))
                if val:
                    key = f'{short} w:rsid'
                    usage.setdefault(val, {})[key] = usage.get(val, {}).get(key, 0) + 1
        return usage

    def _all_rsid_values(self):
        """Every session value in the w:rsids table, the story parts, and the
        styles and numbering parts."""
        return (set(self.rsid_counts) | set(_rsid_attribute_usage(self.parts))
                | set(self._style_rsid_usage()))

    def _editor_signs(self):
        """[(sign found, what it suggests, source)] about the program that
        wrote the document."""
        signs = []
        table = set(self.rsid_counts)
        in_text = set(_rsid_attribute_usage(self.parts))
        everything = self._all_rsid_values()
        app = self.source_metadata_app or {}
        names = set(getattr(self, 'package_names', ()))
        if not table and not in_text:
            signs.append(('No w:rsids table in word/settings.xml and no w:rsid attributes in the text',
                          'Written by a program that does not record editing sessions (for example '
                          'LibreOffice, OpenOffice or Apple TextEdit), or the values were removed. '
                          'Session analysis is not possible.',
                          'Didriksen 2014, 7.3; Spennemann et al. (SSRN), experiment 10'))
        elif not table:
            signs.append(('w:rsid attributes in the text but no w:rsids table in word/settings.xml',
                          'The table was removed or not written. The values in the text cannot be '
                          'checked against it, and text pasted from another document cannot be told apart.',
                          'ECMA-376 Part 1, 17.15.1.72'))
        elif not in_text:
            signs.append(('A w:rsids table but no w:rsid attributes in the text',
                          'The attributes were removed from the text, or the text was rewritten by '
                          'another program.', 'ECMA-376 Part 1'))
        if everything and everything <= {'00000000'}:
            signs.append(('Every session value is 00000000',
                          'Consistent with a document exported from Google Docs. Session analysis is '
                          'not possible.', 'Spennemann et al. (SSRN), experiment 9; Joun et al. 2018'))
        if 'word/document2.xml' in names:
            signs.append(('The main text is in word/document2.xml',
                          'Consistent with a document saved by Word Online.', 'Joun et al. 2018 and 2021'))
        odd = sorted(v for v in everything if v != '00000000' and not v.startswith('00'))
        if odd:
            signs.append((f'{len(odd)} of {len(everything)} session values do not start with 00 '
                          f'(for example {", ".join(odd[:3])})',
                          'Consistent with editing in Word Online.', 'Joun et al. 2018 and 2021'))
        if (app.get('AppVersion') or '').strip() == '00.0001':
            signs.append(('AppVersion in docProps/app.xml is 00.0001',
                          'Consistent with a document saved by Word Online.', 'Didriksen 2014, 4.3'))
        hancom = sorted(everything & HANCOM_RSIDS)
        if hancom:
            signs.append((f'Session value(s) {", ".join(hancom)}',
                          'Hancom Office writes these fixed values; sessions it recorded cannot be told apart.',
                          'Joun et al. 2018'))
        application = (app.get('Application') or '').strip()
        if application and 'microsoft' not in application.lower():
            signs.append((f'Application in docProps/app.xml is "{application}"',
                          'The last program to save the document was not Microsoft Word.',
                          'docProps/app.xml'))
        elif not application:
            signs.append(('No Application recorded in docProps/app.xml',
                          'Desktop Word records it; its absence suggests another program saved the document.',
                          'docProps/app.xml'))
        return signs

    def _session_classes(self):
        """{rsid: (class, where it appears)} for every session value found."""
        table = set(self.rsid_counts)
        usage = _rsid_attribute_usage(self.parts)
        style_usage = self._style_rsid_usage()
        visible = {r for rec in self.records for t, r in rec['segments'] if t.strip()}
        typed_del = {d[1] for rec in self.records for d in rec['deleted'] if d[0].strip()}
        pasted = {fmt for _rec, _t, _typed, fmt in self._pasted_runs()}
        pasted |= {x[2] for rec in self.records for x in rec['fmt_deleted'] if x[2] not in table}
        out = {}
        for rsid in sorted(self._all_rsid_values() | table):
            attrs = usage.get(rsid, {})
            if rsid in visible:
                cls = 'Text' if rsid in table else 'Text (value not in settings.xml)'
            elif rsid in typed_del:
                cls = 'Text later deleted with Track Changes (typed in this session)'
            elif rsid in pasted:
                cls = 'Text pasted from another document (formatting value)'
            elif attrs.get('rsidDel'):
                cls = 'Tracked deletion'
            elif attrs.get('rsidR'):
                cls = 'Paragraph marks or runs without visible text'
            elif attrs.get('rsidRPr') or attrs.get('rsidP'):
                cls = 'Formatting only'
            elif attrs:
                cls = 'Other attributes only (' + ', '.join(sorted(attrs)) + ')'
            elif rsid in style_usage:
                cls = 'Styles or numbering only (probably from the template)'
            else:
                cls = 'Not found in any part examined'
            if rsid not in table and not cls.startswith(('Text', 'Not found')):
                cls += ' (value not in settings.xml)'
            where = [f'{n} ×{c}' for n, c in sorted(attrs.items())]
            where += [f'{n} ×{c}' for n, c in sorted(style_usage.get(rsid, {}).items())]
            out[rsid] = (cls, ', '.join(where) or 'only in the w:rsids table')
        return out

    def _metadata_checks(self, report_time=None):
        """[(check, values, finding, consistent)] comparing stored properties."""
        c = self.source_metadata_core or {}
        a = self.source_metadata_app or {}
        checks = []
        created, modified = _parse_core_date(c.get('created')), _parse_core_date(c.get('modified'))
        printed = _parse_core_date(c.get('last_printed'))
        sessions = len(self.rsid_counts)
        try:
            revision = int(c.get('revision')) if c.get('revision') else None
        except ValueError:
            revision = None
        if revision is not None and sessions:
            diff = sessions - revision
            if diff > 3:
                checks.append(('Revision number and session count',
                               f'Revision {revision}; {sessions} session values in settings.xml',
                               f'{diff} more session values than revisions. The revision number restarts '
                               'at 1 after Save As while the session values are kept, and a template can '
                               'add values, so this is consistent with Save As or a template.', False))
            else:
                checks.append(('Revision number and session count',
                               f'Revision {revision}; {sessions} session values in settings.xml',
                               'Difference of 3 or less.', True))
        if created and modified:
            if modified < created:
                checks.append(('Created and last modified', f'{c.get("created")} / {c.get("modified")}',
                               'Last modified is earlier than created: a clock was wrong or a value was '
                               'edited.', False))
            gap = (modified - created).total_seconds() / 60
            try:
                total = int(a.get('TotalTime')) if a.get('TotalTime') else None
            except ValueError:
                total = None
            if total is not None and gap >= 0:
                if total > gap + 1:
                    checks.append(('Total editing time and time from created to last modified',
                                   f'{total:,} minutes of editing; {gap:,.0f} minutes from created to '
                                   'last modified',
                                   'Editing time is longer than the time between the two dates. The created '
                                   'date may have been reset (for example by Save As or copying the file), '
                                   'or a clock was changed.', False))
                else:
                    checks.append(('Total editing time and time from created to last modified',
                                   f'{total:,} minutes of editing; {gap:,.0f} minutes from created to '
                                   'last modified',
                                   'Editing time is not longer than the time between the two dates. Word '
                                   'can under-record editing time, so it is a lower bound.', True))
        if printed and created:
            if printed < created:
                checks.append(('Last printed and created', f'{c.get("last_printed")} / {c.get("created")}',
                               'Last printed is earlier than created: the print date was probably carried '
                               'over from the file this document was made from.', False))
            else:
                checks.append(('Last printed and created', f'{c.get("last_printed")} / {c.get("created")}',
                               'Printed after it was created.', True))
        author, last_by = (c.get('creator') or '').strip(), (c.get('last_modified_by') or '').strip()
        if author and last_by:
            same = author.lower() == last_by.lower()
            checks.append(('Author and last modified by', f'{author} / {last_by}',
                           'Same user name.' if same else
                           'Different user names: last saved on another installation or by another user.',
                           same))
        template_only = sum(1 for cls, _w2 in self._session_classes().values()
                            if cls.startswith('Styles or numbering only'))
        if template_only:
            checks.append(('Session values from the template',
                           f'{template_only:,} value(s) found only in styles or numbering; template '
                           f'{_format_value(a.get("Template"))}',
                           'Values found only in styles or numbering probably came from the template and '
                           'predate this document.', True))
        now = report_time or datetime.now(timezone.utc)
        for label, when in (('Created', created), ('Last modified', modified), ('Last printed', printed)):
            if when and when.tzinfo and when > now:
                checks.append((f'{label} and the time of this report', f'{when.isoformat()}',
                               f'{label} is later than the time of this report: a clock was wrong.', False))
        return checks

    def _hidden_runs(self):
        """[(record, text, session, reasons)] for text that may not be seen."""
        styles = _StyleResolver(getattr(self, 'aux_roots', {}).get('word/styles.xml'))
        out = []
        for rec in self.records:
            p = rec.get('p')
            if p is None:
                continue
            for run in _paragraph_runs(p):
                text = _run_text(run)
                if not text.strip():
                    continue
                reasons = _hard_to_see(run, styles)
                if reasons:
                    if out and out[-1][0] is rec and out[-1][2] == _effective_rsid(run) \
                            and out[-1][3] == reasons:
                        out[-1] = (rec, out[-1][1] + text, out[-1][2], reasons)
                    else:
                        out.append((rec, text, _effective_rsid(run), reasons))
        return out

    def _language_font_profile(self):
        """{rsid: {'langs': {(lang, direct): chars}, 'fonts': {(font, direct): chars}}}."""
        styles = _StyleResolver(getattr(self, 'aux_roots', {}).get('word/styles.xml'))
        prof = {}
        for rec in self.records:
            p = rec.get('p')
            if p is None:
                continue
            for run in _paragraph_runs(p):
                text = _run_text(run)
                if not text:
                    continue
                rsid = _effective_rsid(run) or '(none)'
                f = prof.setdefault(rsid, {'langs': {}, 'fonts': {}})
                key = _run_language(run, styles)
                f['langs'][key] = f['langs'].get(key, 0) + len(text)
                key = _run_font(run, styles)
                f['fonts'][key] = f['fonts'].get(key, 0) + len(text)
            for run in _paragraph_runs(p):  # v2.0-dev.6: deleted text, counted apart
                text = _deleted_text(run)
                if not text.strip():
                    continue
                f = prof.setdefault(_effective_rsid(run) or '(none)', {'langs': {}, 'fonts': {}})
                d = f.setdefault('deleted', {})
                lang = _run_language(run, styles)[0]
                d[lang] = d.get(lang, 0) + len(text)
        return prof

    def _file_paths(self):
        """[(where, page, session, kind, value, notes)] for file paths and
        addresses stored in the package."""
        rels = getattr(self, 'rels_roots', {})
        aux = getattr(self, 'aux_roots', {})
        rec_by_p = {id(rec['p']): rec for rec in self.records if rec.get('p') is not None}
        out, used = [], set()

        def rels_for(part_name):
            d, b = posixpath.split(part_name)
            return f'{d}/_rels/{b}.rels'

        def external(rels_name):
            root = rels.get(rels_name)
            found = {}
            if root is not None:
                for rel in root.iter(f'{{{PKG_REL_NS}}}Relationship'):
                    if rel.get('TargetMode') == 'External':
                        found[rel.get('Id')] = ((rel.get('Type') or '').rsplit('/', 1)[-1],
                                                rel.get('Target') or '')
            return found

        def place(elem, part):
            para = elem if elem.tag == _w('p') else _owning_paragraph(elem)
            rec = rec_by_p.get(id(para)) if para is not None else None
            if rec is not None:
                return f'{rec["location"]}, paragraph {rec["para"]}', rec
            return part['label'], None

        for part in self.parts:
            ext = external(rels_for(part['name']))
            for el in _walk(part['root']):
                if not isinstance(el.tag, str):
                    continue
                for key, val in el.attrib.items():
                    if key.startswith(f'{{{R_NS}}}') and val in ext:
                        kind, target = ext[val]
                        where, rec = place(el, part)
                        used.add((rels_for(part['name']), val))
                        run = el if el.tag == _w('r') else next(el.iterancestors(_w('r')), None)
                        session = _effective_rsid(run) if run is not None else (
                            rec['para_rsid'] if rec else '')
                        out.append((where, rec, session or '',
                                    f'Link ({kind})' if kind == _local(el.tag)
                                    else f'Link ({kind}, {_local(el.tag)})',
                                    target, _path_notes(target)))
                if _local(el.tag) in ('docPr', 'cNvPr', 'imagedata'):
                    for attr in ('descr', 'title', 'name', '{urn:schemas-microsoft-com:office:office}title'):
                        val = el.get(attr)
                        if val and _looks_like_path(val) and not re.match(r'^(Picture|Image|Grafik|Imagen)\s*\d+$', val):
                            where, rec = place(el, part)
                            out.append((where, rec, rec['para_rsid'] if rec else '',
                                        f'Picture {_local(attr)}', val, _path_notes(val)))
                if el.tag == _w('fldSimple'):
                    target = _field_target(el.get(_w('instr')))
                    if target:
                        where, rec = place(el, part)
                        run = el.find(_w('r'))
                        out.append((where, rec, _effective_rsid(run) if run is not None else
                                    (rec['para_rsid'] if rec else ''),
                                    f'{target[0]} field', target[1], _path_notes(target[1])))
            # Complex fields: the code is spread over w:instrText runs.
            stack = []
            for el in _walk(part['root']):
                if el.tag == _w('fldChar'):
                    t = el.get(_w('fldCharType'))
                    if t == 'begin':
                        stack.append({'code': '', 'run': el.getparent()})
                    elif t in ('separate', 'end') and stack:
                        f = stack[-1]
                        if not f.get('done'):
                            f['done'] = True
                            target = _field_target(f['code'])
                            if target:
                                where, rec = place(f['run'], part)
                                notes = _path_notes(target[1])
                                if f.get('deleted'):
                                    gone = f['run'].get(_w('rsidDel')) or 'an unrecorded session'
                                    notes = '; '.join(x for x in (f'In a field deleted with Track Changes in {gone}', notes) if x)
                                out.append((where, rec, _effective_rsid(f['run']) or '',
                                            f'{target[0]} field', target[1], notes))
                        if t == 'end':
                            stack.pop()
                elif el.tag in (_w('instrText'), _w('delInstrText')) and stack:
                    stack[-1]['code'] += el.text or ''
                    if el.tag == _w('delInstrText'):
                        stack[-1]['deleted'] = True
        for rels_name in sorted(rels):
            for rid, (kind, target) in external(rels_name).items():
                if (rels_name, rid) in used:
                    continue
                source = rels_name.replace('/_rels', '').replace('.rels', '')
                label = 'Attached template' if kind == 'attachedTemplate' else f'Link ({kind})'
                out.append((source, None, '', label, target, _path_notes(target)))
        settings = aux.get('word/settings.xml')
        if settings is not None:
            for el in settings.iter(_w('connectString'), _w('query'), _w('odso')):
                val = el.get(_w('val'))
                if val and _looks_like_path(val):
                    out.append(('word/settings.xml (mail merge)', None, '', f'Mail merge {_local(el.tag)}',
                                val, _path_notes(val)))
        return out

    # ── v2.0-dev.2 analyses ────────────────────────────────────────────────

    def _package_checks(self):
        """[(check, finding, consistent)] about the ZIP package and the
        w:rsids table."""
        checks = []
        infos = getattr(self, 'zip_dates', [])
        odd = [(n, d) for n, d in infos if tuple(d[:3]) != (1980, 1, 1) or any(d[3:])]
        if infos:
            if odd:
                shown = '; '.join(f'{n} ({d[0]:04d}-{d[1]:02d}-{d[2]:02d} {d[3]:02d}:{d[4]:02d})'
                                  for n, d in odd[:12])
                more = f'; and {len(odd) - 12} more' if len(odd) > 12 else ''
                checks.append(('ZIP entry dates',
                               f'{len(odd)} of {len(infos)} parts carry a real date, where Word writes '
                               f'1 January 1980 for every part: {shown}{more}. These parts were probably '
                               'written or rewritten by another program or by hand.', False))
            else:
                checks.append(('ZIP entry dates', f'All {len(infos)} parts carry 1 January 1980, as Word '
                               'writes them.', True))
        settings = getattr(self, 'aux_roots', {}).get('word/settings.xml')
        rsids = settings.find(f'.//{_w("rsids")}') if settings is not None else None
        if rsids is None:
            checks.append(('Session table (w:rsids)', 'No table in word/settings.xml.', False))
            return checks
        values = [el.get(_w('val')) or '' for el in rsids if el.tag == _w('rsid')]
        root = rsids.find(_w('rsidRoot'))
        bad = sorted({v for v in values if not _RSID_FORM.match(v)})
        if root is not None and not _RSID_FORM.match(root.get(_w('val')) or ''):
            bad.append(f'root {root.get(_w("val"))}')
        dups = sorted({v for v in values if values.count(v) > 1})
        disorder = [(a, b) for a, b in zip(values, values[1:]) if a.upper() > b.upper()]
        checks.append(('Session table form', 'Every value is 8 hexadecimal digits.' if not bad else
                       f'Values not in the form of 8 hexadecimal digits: {", ".join(bad)}.', not bad))
        checks.append(('Session table duplicates', 'No value is listed twice.' if not dups else
                       f'Listed more than once: {", ".join(dups)}.', not dups))
        checks.append(('Session table order',
                       f'The {len(values)} values are in ascending order, as Word writes them.' if not disorder
                       else f'{len(disorder)} place(s) out of ascending order, for example {disorder[0][0]} '
                            f'before {disorder[0][1]}. Word keeps the table sorted, so it was probably edited '
                            'outside Word.', not disorder))
        if root is not None and root.get(_w('val')) and root.get(_w('val')) not in values:
            checks.append(('Session table root', f'The root value {root.get(_w("val"))} is not also listed '
                           'as a w:rsid, as Word lists it.', False))
        return checks

    def _goback_session(self):
        """(record, session) at Word's _GoBack bookmark, or (None, None)."""
        rec_by_p = {id(rec['p']): rec for rec in self.records if rec.get('p') is not None}
        for part in self.parts:
            for el in _walk(part['root']):
                if el.tag == _w('bookmarkStart') and el.get(_w('name')) == '_GoBack':
                    para = _owning_paragraph(el)
                    rec = rec_by_p.get(id(para)) if para is not None else None
                    session, after = None, False
                    for node in (_walk(para) if para is not None else []):
                        if node is el:
                            after = True
                        elif node.tag == _w('r') and _run_text(node):
                            session = _effective_rsid(node)
                            if after:
                                break
                    if session is None and para is not None:
                        session = para.get(_w('rsidR'))
                    return rec, session
        return None, None

    def _ordering_hints(self, events):
        """{(earlier, later, reason): [count, first record]} and notes."""
        table = set(self.rsid_counts)
        hints = {}

        def add(a, b, reason, rec):
            if not a or not b or a == b:
                return
            h = hints.setdefault((a, b, reason), [0, rec])
            h[0] += 1

        for rec in self.records:
            for _text, typed, fmt in rec['fmt_runs']:
                if fmt in table and typed in table:
                    add(typed, fmt, 'Text formatting (w:rsidRPr) changed after the text was typed', rec)
            if rec['rsid_p'] and rec['para_rsid'] and rec['rsid_p'] in table:
                add(rec['para_rsid'], rec['rsid_p'],
                    'Paragraph formatting (w:rsidP) changed after the paragraph mark was made', rec)
        rec_by_p = {id(rec['p']): rec for rec in self.records if rec.get('p') is not None}
        for part in self.parts:
            for run in _walk(part['root']):
                if run.tag == _w('r') and run.get(_w('rsidDel')):
                    para = _owning_paragraph(run)
                    add(run.get(_w('rsidR')) or (para.get(_w('rsidR')) if para is not None else None),
                        run.get(_w('rsidDel')), 'Text deleted with Track Changes (w:rsidDel) after it was typed',
                        rec_by_p.get(id(para)) if para is not None else None)
        root = getattr(self, 'rsid_root', None)
        if root:
            for rsid, (cls, _where) in self._session_classes().items():
                if cls.startswith('Styles or numbering only'):
                    add(rsid, root, 'Found only in styles or numbering: probably from the template, '
                                    'before the document was created', None)
        dates = {}
        for ev in events:
            when = ev['date'] or ev['utc']
            for s in ev['sessions']:
                if when:
                    dates.setdefault(s, []).append(when)
        ranked = sorted(dates, key=lambda s: min(dates[s]))
        for a, b in zip(ranked, ranked[1:]):
            if max(dates[a]) < min(dates[b]):
                add(a, b, f'Recorded dates: {a} up to {max(dates[a])}, {b} from {min(dates[b])}', None)
        return hints

    def _other_dates(self):
        """Dated items other than tracked changes and comments, in the form
        of timeline events plus 'meaning'."""
        c = self.source_metadata_core or {}
        out = []

        def add(kind, when, meaning, text='', rec=None, sessions=(), part='', author=''):
            out.append({'kind': kind, 'author': author, 'date': when or '', 'utc': '',
                        'sessions': {s for s in sessions if s}, 'text': text, 'rec': rec,
                        'part': part, 'meaning': meaning})

        for key, kind, meaning in (
                ('created', 'Document created', 'Created date in docProps/core.xml. Save As and copying '
                                                'can reset it.'),
                ('modified', 'Document last saved', 'Last modified date in docProps/core.xml.'),
                ('last_printed', 'Document last printed', 'Last printed date in docProps/core.xml; it can '
                                                          'be carried over from another file.')):
            if c.get(key):
                add(kind, c.get(key), meaning, part='docProps/core.xml',
                    author=c.get('creator') if key == 'created' else
                    c.get('last_modified_by') if key == 'modified' else '')
        rec_by_p = {id(rec['p']): rec for rec in self.records if rec.get('p') is not None}
        rels = getattr(self, 'rels_roots', {})
        try:
            zf = zipfile.ZipFile(self.current_file)
            names = set(zf.namelist())
        except Exception:
            zf, names = None, set()
        for part in self.parts:
            d, b = posixpath.split(part['name'])
            rel_root = rels.get(f'{d}/_rels/{b}.rels')
            targets = {}
            if rel_root is not None:
                for rel in rel_root.iter(f'{{{PKG_REL_NS}}}Relationship'):
                    if rel.get('TargetMode') != 'External':
                        targets[rel.get('Id')] = posixpath.normpath(posixpath.join(d, rel.get('Target') or ''))
            seen = set()
            for el in _walk(part['root']):
                if not isinstance(el.tag, str):
                    continue
                for key in (f'{{{R_NS}}}embed', f'{{{R_NS}}}id'):
                    target = targets.get(el.get(key))
                    if not target or (target, id(el)) in seen or zf is None or target not in names:
                        continue
                    is_media = target.startswith('word/media/')
                    is_embed = target.startswith('word/embeddings/')
                    if not (is_media or is_embed):
                        continue
                    seen.add((target, id(el)))
                    para = _owning_paragraph(el)
                    rec = rec_by_p.get(id(para)) if para is not None else None
                    run = el if el.tag == _w('r') else next(el.iterancestors(_w('r')), None)
                    session = _effective_rsid(run) if run is not None else (para.get(_w('rsidR'))
                                                                             if para is not None else None)
                    name = posixpath.basename(target)
                    if is_media:
                        info = _exif_dates(zf.read(target))
                        extra = ', '.join(f'{k}: {v}' for k, v in info.items() if 'Date' not in k and 'tIME' not in k)
                        for k in ('EXIF DateTimeOriginal', 'EXIF DateTimeDigitized', 'EXIF DateTime', 'PNG tIME'):
                            if k in info:
                                add(f'Picture {k}', info[k],
                                    'Picture taken or saved: the session that added it is no earlier '
                                    '(the camera or computer clock can be wrong; EXIF has no time zone)',
                                    f'{name}' + (f' ({extra})' if extra else ''), rec, {session}, part['name'])
                    elif target.lower().endswith(('.docx', '.xlsx', '.pptx', '.docm', '.xlsm', '.pptm')):
                        try:
                            inner = zipfile.ZipFile(io.BytesIO(zf.read(target)))
                            core = _parse_xml(inner.read('docProps/core.xml'))
                        except Exception:
                            continue
                        ns = {'cp': CORE_NS['cp'], 'dc': CORE_NS['dc'], 'dcterms': CORE_NS['dcterms']}
                        who = (core.findtext('cp:lastModifiedBy', namespaces=ns) or
                               core.findtext('dc:creator', namespaces=ns) or '')
                        for tag, kind in (('dcterms:created', 'Embedded object created'),
                                          ('dcterms:modified', 'Embedded object last saved')):
                            when = core.findtext(tag, namespaces=ns)
                            if when:
                                add(kind, when, 'Created date inside the embedded file' if 'created' in kind
                                    else 'Last save inside the embedded file: the session that inserted it is '
                                    'no earlier', name, rec, {session}, part['name'], who)
                    elif is_embed:
                        add('Embedded object (not read)', '', 'An embedded OLE object; its own dates are not '
                            'read by this application', name, rec, {session}, part['name'])
            # Date fields: the result shown is the value at the last update.
            stack = []
            for el in _walk(part['root']):
                if el.tag == _w('fldChar'):
                    t = el.get(_w('fldCharType'))
                    if t == 'begin':
                        stack.append({'code': '', 'result': '', 'runs': [], 'in_result': False})
                    elif t == 'separate' and stack:
                        stack[-1]['in_result'] = True
                    elif t == 'end' and stack:
                        f = stack.pop()
                        word = (f['code'].split() or [''])[0].upper()
                        if word in _DATE_FIELDS and f['result'].strip():
                            run = f['runs'][0] if f['runs'] else None
                            para = _owning_paragraph(el)
                            add(f'{word} field shows', self._field_date(f['result'], f['code']),
                                _DATE_FIELD_MEANING[word], f'{f["code"].strip()} → {f["result"].strip()}',
                                rec_by_p.get(id(para)) if para is not None else None,
                                {_effective_rsid(run)} if run is not None else (), part['name'])
                elif el.tag == _w('instrText') and stack:
                    stack[-1]['code'] += el.text or ''
                elif el.tag == _w('r') and stack and stack[-1]['in_result'] and _run_text(el):
                    stack[-1]['result'] += _run_text(el)
                    stack[-1]['runs'].append(el)
                elif el.tag == _w('fldSimple'):
                    code = el.get(_w('instr')) or ''
                    word = (code.split() or [''])[0].upper()
                    runs = [r for r in el.iter(_w('r')) if _run_text(r)]
                    result = ''.join(_run_text(r) for r in runs)
                    if word in _DATE_FIELDS and result.strip():
                        para = _owning_paragraph(el)
                        add(f'{word} field shows', self._field_date(result, code), _DATE_FIELD_MEANING[word],
                            f'{code.strip()} → {result.strip()}',
                            rec_by_p.get(id(para)) if para is not None else None,
                            {_effective_rsid(runs[0])} if runs else (), part['name'])
                elif el.tag == _w('sdt'):
                    date = el.find(f'{_w("sdtPr")}/{_w("date")}')
                    if date is not None and date.get(_w('fullDate')):
                        runs = [r for r in el.iter(_w('r')) if _run_text(r)]
                        para = next(el.iter(_w('p')), None)
                        if para is None:
                            para = _owning_paragraph(el)
                        add('Date picker value', date.get(_w('fullDate')),
                            'Date chosen in a date content control', ''.join(_run_text(r) for r in runs),
                            rec_by_p.get(id(para)) if para is not None else None,
                            {_effective_rsid(r) for r in runs}, part['name'])
        # Dates written in the text, by the session that typed them; the
        # results of date fields and date pickers are listed above instead.
        shown = {}
        for e in out:
            if e['rec'] is not None and e['kind'].endswith(('field shows', 'picker value')):
                for written, _iso in _written_dates(e['text'].split('\u2192')[-1]):
                    shown[(id(e['rec']), written)] = shown.get((id(e['rec']), written), 0) + 1
        for rec in self.records:
            for text, rsid in rec['segments']:
                for written, iso in _written_dates(text):
                    if shown.get((id(rec), written)):
                        shown[(id(rec), written)] -= 1
                        continue
                    add('Date written in the text', iso or '', 'If the text describes something that had '
                        'already happened, the session that typed it is no earlier than this date'
                        + ('' if iso else '. Day and month cannot be told apart, so it is not placed in '
                           'date order'), written, rec, {rsid}, rec['part'])
        if zf is not None:
            zf.close()
        return out

    @staticmethod
    def _field_date(result, code=''):
        """ISO date shown by a date field, using its \\@ picture to tell day
        from month where the value alone cannot."""
        found = _written_dates(result)
        if found and found[0][1]:
            return found[0][1]
        pic = re.search(r'\\@\s*"?([^"]+)"?', code or '')
        nums = re.match(r'^\s*(\d{1,2})[/.](\d{1,2})[/.](\d{4})', result or '')
        if pic and nums:
            p = pic.group(1)
            m_pos, d_pos = p.find('M'), p.find('d')
            if m_pos >= 0 and d_pos >= 0:
                a, b, y = (int(x) for x in nums.groups())
                mo, d = (a, b) if m_pos < d_pos else (b, a)
                try:
                    return datetime(y, mo, d).strftime('%Y-%m-%d')
                except ValueError:
                    return ''
        return ''

    # ── v2.0-dev.2 report sections ─────────────────────────────────────────

    def _add_package_section(self, doc):
        doc.add_heading('Package Integrity Checks', level=1)
        doc.add_paragraph(
            'Word writes every part of the package with the date 1 January 1980, and keeps the w:rsids table '
            'in ascending order with each value as 8 hexadecimal digits (Didriksen 2014, 4.6.2; Joun et al. '
            '2018; Spennemann & Singh 2024). A part with a real date, or a table out of order, duplicated or '
            'malformed, points to a program other than Word or to editing by hand. A careful forger can '
            'reproduce both, and some legitimate tools write real dates, so a pass is not proof of '
            'integrity; a Check is a reason to look closer.')
        checks = self._package_checks()
        _add_table(doc, ('Check', 'Finding', 'Result'),
                   [(a, f, 'Consistent' if ok else 'Check') for a, f, ok in checks],
                   size=9, widths=(1.5, 4.2, 0.8))

    def _add_ordering_section(self, doc, page_map, events):
        hints = self._ordering_hints(events)
        doc.add_heading('Session Ordering Hints', level=1)
        doc.add_paragraph(
            'Session values are not in time order (Spennemann & Singh 2024), but some edits must follow '
            'others. Each row says that the first session came no later than the second, and why. This is '
            'a partial order, never a full sequence. Text pasted from another document is left out, because '
            'it carries values from elsewhere.')
        root = getattr(self, 'rsid_root', None)
        rec, goback = self._goback_session()
        notes = [f'First session: the document root (w:rsidRoot) is {root}, the session that created the '
                 'document (Joun et al. 2021).' if root else 'No document root (w:rsidRoot) is recorded.']
        if goback:
            where = f' ({rec["location"]}, paragraph {rec["para"]})' if rec else ''
            notes.append(f'Last edit: Word\'s hidden _GoBack bookmark, where the cursor was at the last save, '
                         f'is in text from session {goback}{where}. That session is a strong candidate for the '
                         'last session, though the bookmark marks the cursor, not necessarily an edit '
                         '(Joun et al. 2021).')
        else:
            notes.append('No _GoBack bookmark (the cursor position at the last save) was found.')
        for n in notes:
            doc.add_paragraph(n)
        pairs = {(a, b) for a, b, _r in hints}
        conflicts = sorted({tuple(sorted(p)) for p in pairs if (p[1], p[0]) in pairs})
        if hints:
            _add_table(doc, ('Earlier session', 'Later session', 'Why', 'Times seen', 'First place'),
                       [(a, b, reason, f'{n:,}',
                         f'{r["location"]}, paragraph {r["para"]}' if r else '—')
                        for (a, b, reason), (n, r) in sorted(hints.items(), key=lambda kv: (kv[0][0], kv[0][1]))],
                       size=8, widths=(0.8, 0.8, 2.6, 0.5, 1.8))
        else:
            doc.add_paragraph('No ordering hints found.')
        if conflicts:
            doc.add_paragraph(
                'Conflicting hints: ' + '; '.join(f'{a} and {b}' for a, b in conflicts) + '. Each is shown both '
                'before and after the other, which ordinary editing in Word does not produce; it is consistent '
                'with text moved between documents or edited outside Word.')

    # ── v2.0-dev.3: HTML report ────────────────────────────────────────────

    def _session_map_data(self, page_map):
        """Data for the interactive session map: sessions in order of first
        appearance, paragraphs with their sessions and pages, and findings."""
        recs = self.records
        classes = self._session_classes()
        events = self._timeline_events()
        pages, source = [], 'Word'
        for r in recs:
            pg = self._page_for(r['page_ref'], page_map) if r['heading'] == 'Body' else None
            pages.append(pg if isinstance(pg, int) else None)
        if not any(pages):  # no Word: count Word's saved page breaks instead
            source, page = 'saved', 1
            pages = []
            for r in recs:
                if r['heading'] == 'Body':
                    p = r.get('p')
                    if p is not None and next(p.iter(_w('lastRenderedPageBreak')), None) is not None:
                        page += 1
                    pages.append(page)
                else:
                    pages.append(None)
            if page == 1:
                source, pages = 'none', [None] * len(recs)
        order, chars, places, first = [], {}, {}, {}
        for i, r in enumerate(recs):
            prev = None
            for t, rs in r['segments']:
                if not rs or not t:
                    continue
                if rs not in first:
                    first[rs] = i
                    order.append(rs)
                chars[rs] = chars.get(rs, 0) + len(t)
                if rs != prev:
                    places[rs] = places.get(rs, 0) + 1
                prev = rs
        table = set(self.rsid_counts)
        for i, r in enumerate(recs):
            for _text, _typed, fmt in r['fmt_runs']:
                if fmt in table and fmt not in first:
                    first[fmt], chars[fmt], places[fmt] = i, 0, 0
                    order.append(fmt)
        order.sort(key=lambda rs: first[rs])
        idx = {rs: k for k, rs in enumerate(order)}
        dates = {}
        for e in events:
            d = e['date'] or e['utc']
            for s in e['sessions']:
                if d and s in idx:
                    dates.setdefault(s, []).append(d)
        rec_i = {id(r): i for i, r in enumerate(recs)}
        findings = []

        def add(kind, rec, s, text):
            if rec is not None and id(rec) in rec_i:
                findings.append([kind, rec_i[id(rec)], idx.get(s, -1), ' '.join((text or '').split())[:100]])

        for rec, text, typed, fmt in self._pasted_runs():
            add('P', rec, typed, f'pasted, source value {fmt}: {text}')
        for e in events:
            for s in (e['sessions'] or {None}):
                add('C' if e['kind'].startswith('Comment') else 'T', e['rec'], s, f'{e["kind"]} {e["date"]}: {e["text"]}')
        for rec, text, rsid, why in self._hidden_runs():
            add('H', rec, rsid, f'{why[0]}: {text}')
        for _where, rec, s, kind, val, _notes in self._file_paths():
            add('L', rec, s, f'{kind}: {val}')
        for e in self._other_dates():
            for s in (e['sessions'] or {None}):
                add('D', e['rec'], s, f'{e["kind"]} {e["date"]}: {e["text"]}')
        for rec in recs:
            for text, typed, fmt in rec['fmt_runs']:
                if fmt in table and fmt != typed:
                    add('F', rec, fmt, f'formatted text typed in {typed}: {text}')
        for rec in recs:  # v2.0-dev.6: text deleted with Track Changes
            for text, typed, gone, how in rec['deleted']:
                if text.strip():
                    add('X', rec, typed, f'{how} with Track Changes in {gone or "an unrecorded session"}: {text}')
                    if gone and gone != typed:
                        add('X', rec, gone, f'{how} here, typed in {typed or "unknown"}: {text}')
        grec, gs = self._goback_session()
        if grec is not None:
            add('G', grec, gs, '_GoBack bookmark: the cursor at the last save')
        flags = {}
        for k, _p, s, _t in findings:
            if s >= 0:
                flags.setdefault(s, set()).add(k)
        lang = self._language_font_profile()
        totals = {}
        for f in lang.values():
            for (l, _d), n in f['langs'].items():
                totals[l] = totals.get(l, 0) + n
        main = max(totals, key=totals.get) if totals else None
        for rs, f in lang.items():
            if rs in idx and any(l not in (main, 'not recorded') for (l, _d) in f['langs']):
                flags.setdefault(idx[rs], set()).add('A')
        sessions = [{'v': rs, 'cls': classes.get(rs, ('Text', ''))[0].split(' (')[0], 'chars': chars[rs],
                     'places': places[rs], 'first': first[rs], 'colour': self.rsid_colors.get(rs) or _auto_colour_for_rsid(rs),
                     'root': rs == getattr(self, 'rsid_root', None),
                     'dates': [min(dates[rs]), max(dates[rs])] if rs in dates else None,
                     'flags': ''.join(sorted(flags.get(k, set())))} for k, rs in enumerate(order)]
        paras = []
        for i, r in enumerate(recs):
            segs = []
            for t, rs in r['segments']:
                if rs in idx and t:
                    if segs and segs[-2] == idx[rs]:
                        segs[-1] += len(t)
                    else:
                        segs += [idx[rs], len(t)]
            text = ' '.join(''.join(t for t, _ in r['segments']).split())
            paras.append([pages[i], r['heading'], r['location'], str(r['para']), segs, text[:110]])
        return {'sessions': sessions, 'paras': paras, 'findings': findings,
                'pages': max([p for p in pages if p] or [0]), 'page_source': source}

    def _text_search_data(self, page_map, events):
        """Data for Search all tables on the Text by rsidR Value page: every
        paragraph's whole text, with the session (effective rsidR) that typed
        each run of characters, and the dates recorded for each session."""
        deleters = {d[2] for rec in self.records for d in rec['deleted'] if d[2]}
        typed_del = {d[1] for rec in self.records for d in rec['deleted'] if d[1]}
        values = sorted({r for r, c in self.rsid_counts.items() if c > 0} | deleters | typed_del)
        idx = {v: i for i, v in enumerate(values)}
        paras = []
        for rec in self.records:
            # Visible and deleted text in reading order; each piece as three numbers: the session
            # that typed it, its length, and -2 if visible, else the session that deleted it (-1 unknown).
            pieces = rec['all_segments'] or [(t, rs, None) for t, rs in rec['segments']]
            text = ''.join(t for t, _, _ in pieces)
            if not text.strip():
                continue
            segs = []
            for t, rs, gone in pieces:
                if not t:
                    continue
                k, d = idx.get(rs, -1), (-2 if gone is None else idx.get(gone, -1))
                if segs and segs[-3] == k and segs[-1] == d:
                    segs[-2] += len(t)
                else:
                    segs += [k, len(t), d]
            paras.append([rec['location'], str(self._page_for(rec['page_ref'], page_map)), str(rec['para']), segs, text])
        dates = {}
        for e in events:
            d = e['date'] or e['utc']
            for v in e['sessions']:
                if d and v in idx:
                    dates.setdefault(v, []).append(d)
        return {'sessions': values, 'paras': paras,
                'dates': {v: [min(d), max(d)] for v, d in dates.items()}}

    def _html_nav(self, parts, current):
        by_title = {p['title']: p for p in parts}
        out = [f'<a href="index.html"{" class=\"on\" aria-current=\"page\"" if current == "index.html" else ""}>Overview</a>']
        placed = set()
        for group, titles in HTML_GROUPS:
            items = [by_title[t] for t in titles if t in by_title]
            if not items:
                continue
            out.append(f'<div class="grp">{html_escape(group)}</div>')
            for p in items:
                placed.add(p['title'])
                on = ' class="on" aria-current="page"' if p['slug'] == current else ''
                out.append(f'<a href="{p["slug"]}"{on}>{html_escape(p["title"])}</a>')
        rest = [p for p in parts if p['title'] not in placed]
        if rest:
            out.append('<div class="grp">Other</div>')
            out += [f'<a href="{p["slug"]}"{" class=\"on\"" if p["slug"] == current else ""}>{html_escape(p["title"])}</a>'
                    for p in rest]
        out.append('<div class="grp">Files</div><a href="index.html#files">Report files and logs</a>')
        return ''.join(out)

    def _write_html_report(self, html, html_dir, docx_path, step):
        """Write the HTML report folder from the collected parts."""
        os.makedirs(html_dir, exist_ok=False)
        # Locations and Page Numbers only explains columns: in the HTML report it is shown, folded,
        # above the tables that have those columns instead of as a page of its own.
        loc = next((p for p in html.parts if p['title'] == 'Locations and Page Numbers'), None)
        if loc is not None:
            html.parts.remove(loc)
            texts = [b[1] for b in loc['blocks'] if b[0] == 'p']
            note = ['n', 'How to read the Location, Page # and Paragraph # columns', texts]
            for part in html.parts:
                for i, b in enumerate(part['blocks']):
                    if b[0] == 't' and ('Page #' in b[1]['h'] or 'Location' in b[1]['h']):
                        first = next(k for k, x in enumerate(part['blocks']) if x[0] in ('t', 'h'))
                        part['blocks'].insert(first, note)
                        break
        sessions = sorted(self._all_rsid_values())
        has_text = any(p['title'] == 'Text by rsidR Value' for p in html.parts)
        h = self.source_hashes or {}
        generated = _now_utc_iso()
        header_right = (f'Source: <b>{html_escape(os.path.basename(self.current_file))}</b><br>'
                        f'SHA-256 <span class="mono">{h.get("sha256", "unknown")}</span><br>'
                        f'Generated {generated} by {html_escape(APP_NAME)} v{APP_VERSION}')
        written = []
        for n, part in enumerate(html.parts, 1):
            step(f'Writing the HTML report: {part["title"]}', 94 + 5 * n // max(len(html.parts), 1))
            data = {'blocks': part['blocks'], 'sessions': sessions, 'hasText': has_text, 'textPage': HTML_TEXT_PAGE}
            subs = [b for b in part['blocks'] if b[0] == 'h' and b[1] == 2]
            if len(subs) > 12 or (part['title'] == 'Text by rsidR Value' and subs):  # a list on the left, one subsection at a time
                intro, groups = [], []
                for b in part['blocks']:
                    if b[0] == 'h' and b[1] == 2:
                        key = b[2].rsplit(':', 1)[-1].strip()
                        groups.append({'k': key, 'b': [], 'n': 0})
                    elif groups:
                        groups[-1]['b'].append(b)
                        if b[0] == 't':
                            groups[-1]['n'] += len(b[1]['r'])
                    else:
                        intro.append(b)
                data['blocks'], data['subs'] = intro, groups
                if part['title'] == 'Text by rsidR Value' and 'text' in html.specials:
                    data['textSearch'] = html.specials['text']
            guide = part.get('guide') or _guide_ref_text(part['title'])
            mark = '<sup><a href="#guide-ref" title="Where the user guide explains this section">1</a></sup>' if guide else ''
            body = f'<h2>{html_escape(part["title"])}{mark}</h2>'
            scripts = ''
            if part.get('special') == 'map':
                data['map'] = html.specials['map']
                src = data['map']['page_source']
                note = {'Word': 'Pages come from Microsoft Word.',
                        'saved': 'Microsoft Word was not available, so pages are counted from the page breaks Word '
                                 'saved in the document (w:lastRenderedPageBreak): pages as last laid out by Word, '
                                 'which can differ from the printed pages.',
                        'none': 'Page numbers are not known: Microsoft Word was not available and the document holds '
                                'no saved page breaks. The map is drawn by paragraph.'}[src]
                body += _HTML_MAP_BODY.replace('__PAGES_NOTE__', html_escape(note))
                scripts = _HTML_MAP_JS
            else:
                body += '<div id="content"></div>'
            if guide:
                body += f'<p class="guideref" id="guide-ref"><sup>1</sup> {html_escape(guide)}</p>'
            body += (f'<p class="foot">Part of the RSID report for {html_escape(os.path.basename(self.current_file))}. '
                     '<a href="index.html">Back to the overview</a>.</p>')
            page = _html_page(f'{part["title"]} – {os.path.basename(self.current_file)}',
                              self._html_nav(html.parts, part['slug']), header_right, body, data, scripts)
            path = os.path.join(html_dir, part['slug'])
            with open(path, 'w', encoding='utf-8') as f:
                f.write(page)
            hashes = _compute_file_hashes(path)
            first_p = HTML_DESCS.get(part['title']) or next((b[1] for b in part['blocks'] if b[0] == 'p'), '')
            rows = sum(len(b[1]['r']) for b in part['blocks'] if b[0] == 't')
            written.append({'title': part['title'], 'slug': part['slug'], 'sha256': hashes['sha256'],
                            'size': hashes['size'], 'desc': _excerpt(first_p, 170), 'rows': rows})
        docx = None
        if docx_path and os.path.isfile(docx_path):
            dh = _compute_file_hashes(docx_path)
            docx = {'path': os.path.abspath(docx_path), 'sha256': dh['sha256'], 'size': dh['size']}
        summary = next((p for p in html.parts if p['title'] == 'Summary of Findings'), None)
        summary_rows = next((b[1]['r'] for b in summary['blocks'] if b[0] == 't'), []) if summary else []
        self.html_index_ctx = {'dir': os.path.abspath(html_dir), 'parts': html.parts, 'written': written,
                               'header_right': header_right, 'generated': generated, 'docx': docx,
                               'summary': summary_rows, 'intro': html.intro, 'title': html.title}
        self.html_logs = []
        self._write_html_index()
        return os.path.join(os.path.abspath(html_dir), 'index.html')

    def _write_html_index(self, updated=None):
        """Write (or rewrite, after a colourized copy is saved) index.html."""
        ctx = self.html_index_ctx
        by_title = {w['title']: w for w in ctx['written']}
        h = self.source_hashes or {}

        def link_for(label):
            m = re.search(r'\(see ([^)]+)\)', label)
            target = by_title.get(m.group(1).strip()) if m else None
            return target['slug'] if target else None

        out = ['<h2>Overview<sup><a href="#guide-ref" title="Where the user guide explains this report">1</a></sup></h2>',
               f'<p>Source document <b>{html_escape(os.path.basename(self.current_file))}</b>, opened and hashed '
               f'{html_escape(self.opened_at or "at an unknown time")}. SHA-256 <span class="mono">{h.get("sha256", "unknown")}</span>, '
               f'MD5 <span class="mono">{h.get("md5", "unknown")}</span>. This HTML report holds the same content as the Word '
               'report, arranged by part; each table can be searched, sorted and saved as CSV, and session values '
               'link to the text of that session.</p>', '<h3>Start here</h3><div class="cards">']
        for t in HTML_START_HERE:
            w = by_title.get(t)
            if w:
                out.append(f'<a class="card" href="{w["slug"]}"><div class="t">{html_escape(t)}</div>'
                           f'<div class="d">{html_escape(w["desc"])}</div></a>')
        out.append('</div>')
        if ctx['summary']:
            out.append('<h3>Summary of findings</h3><div class="cards">')
            for row in ctx['summary']:
                label, value = row[0], row[1] if len(row) > 1 else ''
                slug = link_for(label)
                clean = re.sub(r'\s*\(see [^)]+\)', '', label).strip()
                tag = 'a' if slug else 'div'
                href = f' href="{slug}"' if slug else ''
                value = str(value)
                lead = re.match(r'\d+(?:,\d{3})*(?: of \d+(?:,\d{3})*)?', value)
                if len(value) <= 12 and ';' not in value:
                    big, small = value, ''  # the whole result fits as the figure
                elif lead:
                    big, small = lead.group(0), value[lead.end():].lstrip(' :;,')
                else:
                    big, small = '', value
                zero = big in ('0', 'None', 'none')
                out.append(f'<{tag} class="card{" zero" if zero else ""}"{href}><div class="t">{html_escape(clean)}</div>'
                           + (f'<div class="n">{html_escape(big)}</div>' if big else '')
                           + (f'<div class="d">{html_escape(small)}</div>' if small else '') + f'</{tag}>')
            out.append('</div>')
        for group, titles in HTML_GROUPS:
            ws = [by_title[t] for t in titles if t in by_title]
            if not ws:
                continue
            out.append(f'<h3>{html_escape(group)}</h3><div class="cards">')
            for w in ws:
                rows = f'{w["rows"]:,} table rows' if w['rows'] else ''
                out.append(f'<a class="card" href="{w["slug"]}"><div class="t">{html_escape(w["title"])}</div>'
                           f'<div class="d">{html_escape(w["desc"])}</div><div class="d">{rows}</div></a>')
            out.append('</div>')
        out.append('<h3 id="files">Report files and logs</h3>')
        files = []
        if ctx['docx']:
            rel = os.path.relpath(ctx['docx']['path'], ctx['dir']).replace(os.sep, '/')
            files.append(['Word report', rel, ctx['docx']['sha256'], f'{ctx["docx"]["size"]:,}'])
        for w in ctx['written']:
            files.append([f'HTML page: {w["title"]}', w['slug'], w['sha256'], f'{w["size"]:,}'])
        out.append('<p>Files written for this report, with the SHA-256 of each as written. index.html itself is '
                   'not listed, because it cannot hold its own hash.</p>')
        out.append(self._html_static_table(['File', 'Name', 'SHA-256', 'Bytes'], files, link_col=1))
        out.append('<h3>Colourization logs</h3>')
        if self.html_logs:
            out.append('<p>Each Save As writes a colourized copy and its log; this list is updated each time.</p>')
            out.append(self._html_static_table(
                ['Saved (UTC)', 'Colourized copy', 'SHA-256 of copy', 'Colourization log', 'SHA-256 of log'],
                [[l['time'], l['copy_rel'], l['copy_sha'], l['log_rel'], l['log_sha']] for l in self.html_logs],
                link_col=(1, 3)))
        else:
            out.append('<p>No colourized copy has been saved from this opening of the document yet. When one is '
                       'saved, its log is added here.</p>')
        out.append(f'<p class="guideref" id="guide-ref"><sup>1</sup> {html_escape(_guide_ref_text("Overview"))}</p>')
        stamp = f'Index written {ctx["generated"]}' + (f'; updated {updated} after Save As' if updated else '') + '.'
        out.append(f'<p class="foot">{html_escape(stamp)} {html_escape(APP_NAME)} v{APP_VERSION}.</p>')
        page = _html_page(f'{ctx["title"]} – {os.path.basename(self.current_file)}',
                          self._html_nav(ctx['parts'], 'index.html'), ctx['header_right'], ''.join(out),
                          {'blocks': [], 'sessions': [], 'hasText': False, 'textPage': HTML_TEXT_PAGE})
        with open(os.path.join(ctx['dir'], 'index.html'), 'w', encoding='utf-8') as f:
            f.write(page)

    @staticmethod
    def _html_static_table(headers, rows, link_col=None):
        cols = link_col if isinstance(link_col, tuple) else (link_col,)
        head = ''.join(f'<th scope="col">{html_escape(h)}</th>' for h in headers)
        body = []
        for r in rows:
            cells = []
            for i, c in enumerate(r):
                if i in cols and c:
                    cells.append(f'<td><a href="{html_escape(c)}">{html_escape(c)}</a></td>')
                else:
                    cells.append(f'<td class="{"mono" if len(str(c)) == 64 else ""}">{html_escape(c)}</td>')
            body.append('<tr>' + ''.join(cells) + '</tr>')
        return f'<div style="overflow-x:auto"><table class="data static"><thead><tr>{head}</tr></thead><tbody>{"".join(body)}</tbody></table></div>'

    def _html_report_add_log(self, copy_path, log_path):
        """After Save As, add the colourized copy and its log to index.html."""
        ctx = getattr(self, 'html_index_ctx', None)
        if not ctx or not os.path.isdir(ctx['dir']) or not log_path:
            return False

        def rel(p):
            try:
                return os.path.relpath(p, ctx['dir']).replace(os.sep, '/')
            except ValueError:  # another drive
                return 'file:///' + os.path.abspath(p).replace(os.sep, '/')

        self.html_logs.append({'time': _now_utc_iso(), 'copy_rel': rel(copy_path),
                               'copy_sha': _compute_file_hashes(copy_path)['sha256'],
                               'log_rel': rel(log_path), 'log_sha': _compute_file_hashes(log_path)['sha256']})
        self._write_html_index(updated=_now_utc_iso())
        return True


    # ── v2.0 report sections ───────────────────────────────────────────────

    def _add_editor_section(self, doc):
        doc.add_heading('Editor and Session Record Check', level=1)
        doc.add_paragraph(
            'Session values are reliable only in documents saved by desktop Microsoft Word. Other programs '
            'remove them, write zeros or fixed values, or use a different form. These signs are checked:')
        signs = self._editor_signs()
        if signs:
            _add_table(doc, ('Sign found', 'What it suggests', 'Source'), signs, size=9,
                       widths=(2.3, 3.0, 1.2))
        else:
            doc.add_paragraph('No sign of a program other than desktop Microsoft Word was found. This does '
                              'not prove that only desktop Word edited the document.')

    def _add_metadata_checks_section(self, doc, report_time):
        doc.add_heading('Metadata Consistency Checks', level=1)
        doc.add_paragraph(
            'Comparisons between the stored properties. A value marked Check is not proof of anything: '
            'each has an ordinary explanation as well as a suspicious one, and every date depends on the '
            'clock of the computer that saved the document.')
        checks = self._metadata_checks(report_time)
        if checks:
            _add_table(doc, ('Comparison', 'Values', 'Finding', 'Result'),
                       [(a, b, f, 'Consistent' if ok else 'Check') for a, b, f, ok in checks],
                       size=9, widths=(1.4, 1.6, 2.9, 0.7))
        else:
            doc.add_paragraph('The stored properties needed for these comparisons are missing.')

    def _add_classes_section(self, doc):
        doc.add_heading('Session Classification', level=1)
        root = getattr(self, 'rsid_root', None)
        doc.add_paragraph(
            'Every session value found in word/settings.xml, the parts examined, word/styles.xml and '
            'word/numbering.xml, with what it is recorded on. Text: the effective rsidR of visible text. '
            'Values found only in styles or numbering probably came from the template and predate the '
            'document (Spennemann & Singh 2024). The document root (w:rsidRoot) is the session that '
            'created the document.')
        rows = [(r + (' (root)' if r == root else ''), cls, where)
                for r, (cls, where) in self._session_classes().items()]
        if rows:
            _add_table(doc, ('Session value', 'Class', 'Where it appears'), rows, size=8,
                       widths=(1.1, 2.4, 3.0))
        else:
            doc.add_paragraph('No session values found.')

    def _add_language_font_section(self, doc):
        prof = self._language_font_profile()
        doc.add_heading('Language and Font by Session', level=1)
        doc.add_paragraph(
            'Characters of visible text in each language and font, for each rsidR value. Word tags text '
            'with the keyboard language in use when it was typed (w:lang), so a session in a language used '
            'nowhere else in the document can point to typing on a different computer or keyboard '
            '(Didriksen 2014, 4.3). A language or font set directly on the text is marked "direct"; '
            'otherwise it comes from a style or the document defaults. Theme fonts are not resolved to a '
            'name. Many changes of font can point to reworked text (Johnson et al. 2022).')
        totals = {}
        for f in prof.values():
            for (lang, _d), n in f['langs'].items():
                totals[lang] = totals.get(lang, 0) + n
        main = max(totals, key=totals.get) if totals else None
        font_users = {}
        for rsid, f in prof.items():
            for (font, _d) in f['fonts']:
                font_users.setdefault(font, set()).add(rsid)

        def fmt(d):
            return '; '.join(f'{k} {n:,}' + (' (direct)' if direct else '')
                             for (k, direct), n in sorted(d.items(), key=lambda kv: -kv[1]))

        rows = []
        for rsid, f in sorted(prof.items(), key=lambda kv: -sum(kv[1]['langs'].values())):
            notes = []
            other = sorted({l for (l, _d) in f['langs'] if l != main and l != 'not recorded'})
            if other and main:
                notes.append(f'Language not the document\'s main one ({main}): {", ".join(other)}')
            only = sorted(font for (font, _d) in f['fonts']
                          if font_users.get(font) == {rsid} and len(prof) > 1 and font != 'not recorded')
            if only:
                notes.append(f'Font used by no other session: {", ".join(only)}')
            if f.get('deleted'):
                notes.append('Text later deleted with Track Changes, not counted in the columns: '
                             + '; '.join(f'{k} {n:,}' for k, n in sorted(f['deleted'].items(), key=lambda kv: -kv[1])))
            rows.append((rsid, fmt(f['langs']), fmt(f['fonts']), '; '.join(notes)))
        if rows:
            _add_table(doc, ('rsidR value', 'Languages (characters)', 'Fonts (characters)', 'Notes'),
                       rows, size=8, widths=(1.0, 2.6, 2.8, 2.6))
        else:
            doc.add_paragraph('No visible text found.')

    def _add_hidden_section(self, doc, page_map):
        hits = self._hidden_runs()
        doc.add_heading('Hidden or Hard-to-See Text', level=1)
        doc.add_paragraph(
            'Text that Word may not show or that a reader may not see: hidden text (w:vanish), white text '
            f'on a white or unshaded background, text the same colour as its highlight or shading, and text '
            f'smaller than {TINY_FONT_PT} points. White characters between words have been used to defeat '
            'plagiarism checkers (Johnson et al. 2022). Direct formatting, character and paragraph styles '
            'and document defaults are checked; table and cell shading, theme colours other than white, '
            'and text boxes on a coloured shape are not.')
        doc.add_paragraph(
            'The preview shows all of this text. In the colourized copy, coloured text takes its new colour, '
            'so white or same-colour text becomes visible there; hidden text stays hidden unless Word is set '
            'to show hidden text. Text visible in the copy but not in the source is listed here, not added '
            'by the application.')
        if hits:
            _add_table(doc, ('Location', 'Page #', 'Paragraph #', 'Text', 'Session (rsidR)', 'Why'),
                       [(rec['location'], self._page_for(rec['page_ref'], page_map), rec['para'],
                         _excerpt(text), rsid or '', '; '.join(reasons))
                        for rec, text, rsid, reasons in hits], size=8,
                       widths=(1.5, 0.5, 0.6, 2.8, 0.9, 2.7))
        else:
            doc.add_paragraph('None found.')

    def _add_paths_section(self, doc, page_map):
        items = self._file_paths()
        doc.add_heading('File Paths and Links', level=1)
        doc.add_paragraph(
            'File paths and addresses stored in the document: the attached template, links to other files '
            'and web addresses (external relationships), file names kept with pictures, and fields that '
            'insert or link another file (INCLUDEPICTURE, INCLUDETEXT, LINK, HYPERLINK, DDE). A path can '
            'show the user name, computer or network share in use when it was added (Didriksen 2014, 7.1). '
            'Session is the rsidR of the text holding the link or field, where there is one.')
        if items:
            _add_table(doc, ('Where', 'Page #', 'Session', 'Kind', 'Path or address', 'Notes'),
                       [(where, self._page_for(rec['page_ref'], page_map) if rec else '—', session,
                         kind, value, notes) for where, rec, session, kind, value, notes in items],
                       size=8, widths=(1.6, 0.5, 0.8, 1.3, 3.4, 1.4))
        else:
            doc.add_paragraph('None found.')

    def _uncolourized_edits(self):
        """Edits the application records but does not colourize: text
        formatted in a different session, paragraph formatting changed in a
        different session, paragraphs without text, and sessions that left
        no visible text."""
        table = set(self.rsid_counts)
        formatted = [(rec, text, typed, fmt) for rec in self.records
                     for text, typed, fmt in rec['fmt_runs'] if fmt in table]
        para_formatted = [rec for rec in self.records
                          if rec['rsid_p'] and rec['para_rsid'] and rec['rsid_p'] != rec['para_rsid']]
        textless = [rec for rec in self.records if not rec['has_text']]
        visible = {r for rec in self.records for t, r in rec['segments'] if t.strip()}
        usage = _rsid_attribute_usage(self.parts)
        for rsid, attrs in self._style_rsid_usage().items():  # v2.0
            usage.setdefault(rsid, {}).update(attrs)
        no_text_sessions = [(rsid, usage.get(rsid, {})) for rsid in sorted(self.rsid_counts)
                            if rsid not in visible]
        return formatted, para_formatted, textless, no_text_sessions

    def _pasted_runs(self):
        """[(record, text, rsidR, rsidRPr)] for text whose w:rsidRPr is not in
        the w:rsids table of word/settings.xml. Word keeps the formatting
        session value of text copied from another Word document but does not
        add it to this document's table, so such text was most likely pasted
        from another document."""
        table = set(self.rsid_counts)
        return [(rec, text, typed, fmt) for rec in self.records
                for text, typed, fmt in rec['fmt_runs'] if fmt not in table]

    def _timeline_events(self):
        """Tracked changes and comments, each with its recorded date(s)."""
        rec_by_p = {id(rec['p']): rec for rec in self.records if rec.get('p') is not None}
        return (_tracked_change_events(self.parts, rec_by_p)
                + _comment_events(self.parts, getattr(self, 'comment_details', {}) or {}, rec_by_p))

    def _session_profile(self, page_map, events):
        """{rsid: figures} for every session with recorded activity."""
        table = set(self.rsid_counts)
        prof = {}

        def get(rsid):
            return prof.setdefault(rsid, {
                'chars': 0, 'words': 0, 'paras': 0, 'places': 0, 'largest': 0,
                'parts': [], 'pages': set(), 'fmt_runs': 0, 'fmt_paras': 0,
                'rpr_same': 0, 'deleted': 0, 'typed_deleted': 0, 'dates': []})

        for rec in self.records:
            if rec['para_rsid']:
                get(rec['para_rsid'])['paras'] += 1
            stretches = []
            for text, rsid in rec['segments']:
                if stretches and stretches[-1][1] == rsid:
                    stretches[-1][0] += text
                else:
                    stretches.append([text, rsid])
            for text, rsid in stretches:
                if not rsid or not text.strip():
                    continue
                f = get(rsid)
                f['chars'] += len(text)
                f['words'] += len(text.split())
                f['places'] += 1
                f['largest'] = max(f['largest'], len(text))
                if rec['heading'] not in f['parts']:
                    f['parts'].append(rec['heading'])
                f['pages'].add(self._page_for(rec['page_ref'], page_map))
            for _text, _typed, fmt in rec['fmt_runs']:
                if fmt in table:
                    get(fmt)['fmt_runs'] += 1
            if rec['rsid_p'] and rec['para_rsid'] and rec['rsid_p'] != rec['para_rsid']:
                get(rec['rsid_p'])['fmt_paras'] += 1
            for text, rsid in rec.get('rpr_same', []):
                get(rsid)['rpr_same'] += len(text)
            for text, typed, _gone, _how in rec['deleted']:
                if typed:
                    get(typed)['typed_deleted'] += len(text)
        for part in self.parts:
            for run in _walk(part['root']):
                if run.tag == _w('r') and run.get(_w('rsidDel')):
                    get(run.get(_w('rsidDel')))['deleted'] += len(_deleted_text(run))
        for ev in events:
            when = ev['date'] or ev['utc']
            if when:
                for rsid in ev['sessions']:
                    get(rsid)['dates'].append(when)
        return prof

    def _add_profile_section(self, doc, page_map, events):
        """Session Profile: what each session (save interval) did."""
        prof = self._session_profile(page_map, events)
        table = set(self.rsid_counts)
        root = getattr(self, 'rsid_root', None)
        doc.add_heading('Session Profile', level=1)
        doc.add_paragraph(
            'One row for each rsidR value with recorded activity, most text first. Word gives a new value '
            'to each save after an edit, so a row describes one save interval, not necessarily one sitting.')
        doc.add_paragraph(
            'Characters and words: visible text whose effective rsidR is this value (words are pieces of text '
            'separated by spaces; a word typed across two sessions counts in both). Paragraphs created: '
            'paragraph marks with this w:rsidR. Places: separate stretches of this session\'s text, counted '
            'within each paragraph. Formatting changed: passages of text (w:rsidRPr; adjacent runs combined) and paragraphs (w:rsidP) last '
            'formatted in this session. Matching rsidRPr: characters in runs whose w:rsidRPr equals their '
            'rsidR. This is consistent with text pasted in this session, but it also occurs in ordinary typing and '
            'when text is formatted in the session in which it was typed, so on its own it is weak evidence. Deleted: characters deleted with Track Changes '
            'on in this session (w:rsidDel); deletions made without Track Changes leave no record. Typed here, later deleted: characters typed in this session and later deleted with Track Changes (from version 2.0). Dated events: tracked changes and '
            'comments linked to this session, given as the number of events, then the earliest and latest date as recorded (see Timeline).')
        rows = []
        for rsid, f in sorted(prof.items(), key=lambda kv: (-kv[1]['chars'], kv[0])):
            label = rsid
            if rsid == root:
                label += ' (root)'
            if rsid not in table:
                label += ' (not in settings.xml)'
            dates = sorted(f['dates'])
            if not dates:
                dated = ''
            elif len(dates) == 1:
                dated = f'1 event, on {dates[0]}'
            elif dates[-1] == dates[0]:
                dated = f'{len(dates)} events, all on {dates[0]}'
            else:
                dated = f'{len(dates)} events, from {dates[0]} to {dates[-1]}'
            rows.append((label, f'{f["chars"]:,}', f'{f["words"]:,}', f['paras'], f['places'],
                         f'{f["largest"]:,}', '; '.join(f['parts']), _pages_text(f['pages']),
                         f'{f["fmt_runs"]} / {f["fmt_paras"]}', f'{f["rpr_same"]:,}',
                         f'{f["deleted"]:,}', f'{f["typed_deleted"]:,}', dated))
        if rows:
            _add_table(doc, ('rsidR value', 'Characters', 'Words', 'Paragraphs created', 'Places',
                             'Largest stretch (characters)', 'Parts', 'Pages',
                             'Formatting changed (passages / paragraphs)', 'Matching rsidRPr (characters)',
                             'Deleted in this session, tracked (characters)',
                             'Typed here, later deleted, tracked (characters)', 'Dated events'), rows, size=8,
                       widths=(0.85, 0.55, 0.5, 0.6, 0.45, 0.6, 1.1, 0.45, 0.7, 0.65, 0.6, 0.6, 1.25))
        else:
            doc.add_paragraph('No session activity was found.')
        quiet = len(table - set(prof))
        if quiet:
            doc.add_paragraph(
                f'{quiet} other rsidR value(s) in word/settings.xml have no recorded activity in the parts '
                'examined; see Sessions that left no visible text.')

    def _hint_summary(self, events):
        hints = self._ordering_hints(events)
        pairs = {(a, b) for a, b, _r in hints}
        conflicts = {tuple(sorted(p)) for p in pairs if (p[1], p[0]) in pairs}
        return f'{len(pairs):,} pair(s) of sessions' + (f'; {len(conflicts):,} conflicting' if conflicts else '')

    def _add_timeline_section(self, doc, page_map, events):
        """Timeline: tracked changes, comments and, from v2.0, other dates in
        the package, in date order."""
        doc.add_heading('Timeline', level=1)
        doc.add_paragraph(
            'Dates recorded in the document, in order of Date (as recorded): tracked changes (made with '
            'Track Changes on) and comments, with the sessions (rsidR, or rsidDel for deletions) of the text '
            'concerned; and, from version 2.0, the document properties (created, last saved, last printed), '
            'dates kept in pictures (EXIF or PNG) and embedded Office files, the values shown by date fields '
            'and date content controls, and dates written in the text. What the date shows says how each '
            'bears on when a session took place: most give only an earliest possible date for the session '
            'that added the item.')
        doc.add_paragraph(
            'Date (as recorded) is w:date for tracked changes and comments. Word can write the local time of '
            'the computer there even though the value ends in Z, so treat its time zone as unconfirmed. UTC '
            'date is filled only where Word also wrote a UTC value (w16du:dateUtc for tracked changes, '
            'word/commentsExtensible.xml for comments). EXIF dates have no time zone. All dates come from the '
            'clock of the computer or camera that wrote them and can be wrong or altered. Accepting or '
            'rejecting tracked changes removes their records, and edits made without Track Changes have no '
            'date.')
        tracked_meaning = {True: 'When the comment was written', False: 'When the change was made'}
        other = self._other_dates()
        dated = [dict(e, meaning=tracked_meaning[e['kind'].startswith('Comment')])
                 for e in events if e['date'] or e['utc']]
        dated += [e for e in other if e['date']]
        dated.sort(key=lambda e: (e['date'] or e['utc'], e['utc']))
        not_placed = [e for e in other if not e['date']]
        tracked_undated = sum(1 for e in events if not (e['date'] or e['utc']))
        rows = []
        for e in dated + not_placed:
            rec = e['rec']
            rows.append((e['date'] or 'not in date order', e['utc'] or '', e['kind'], e['author'],
                         ', '.join(sorted(e['sessions'])),
                         rec['location'] if rec else e['part'],
                         self._page_for(rec['page_ref'], page_map) if rec else '\u2014',
                         _excerpt(e['text']) or '(no text)', e['meaning']))
        if rows:
            _add_table(doc, ('Date (as recorded)', 'UTC date', 'Event', 'Author', 'Session(s)',
                             'Location', 'Page #', 'Text', 'What the date shows'), rows, size=8,
                       widths=(1.0, 1.0, 0.9, 0.7, 0.7, 1.1, 0.4, 1.5, 1.7))
        else:
            doc.add_paragraph('No dates were found.')
        if tracked_undated:
            doc.add_paragraph(f'{tracked_undated} tracked change(s) or comment(s) carry no date and are not listed.')

    def _add_pasted_section(self, doc, page_map):
        """Text whose formatting session value is not in word/settings.xml."""
        pasted = self._pasted_runs()
        doc.add_heading('Text Pasted from Another Document', level=1)
        doc.add_paragraph(
            'Text whose w:rsidRPr value is not listed in the w:rsids table of word/settings.xml. When '
            'formatted text is copied from another Word document, Word keeps the session value of its '
            'formatting but does not add it to this document\'s table (Didriksen 2014; Joun et al. 2021). '
            'This text was therefore most likely pasted from another Word document, in the session shown '
            'as Pasted in (rsidR).')
        doc.add_paragraph(
            'Only text that carried a w:rsidRPr in the source document keeps it. Text pasted as plain text '
            '(Keep Text Only), text whose formatting was replaced on pasting, and text never reformatted '
            'in its source arrive without one, so an empty table does not show that nothing was pasted.')
        table = set(self.rsid_counts)
        gone = [(rec, text, typed, fmt, deleted_in) for rec in self.records
                for text, typed, fmt, deleted_in in rec['fmt_deleted'] if fmt not in table]
        if gone:
            doc.add_paragraph(
                'Rows marked "Deleted in" are pasted text that was later deleted with Track Changes; it is '
                'not in the document now (from version 2.0).')
        if pasted or gone:
            _add_table(doc, ('Location', 'Page #', 'Paragraph #', 'Text', 'Pasted in (rsidR)',
                             'Source session (rsidRPr, not in settings.xml)', 'Tracked deletion'),
                       [(rec['location'], self._page_for(rec['page_ref'], page_map), rec['para'],
                         text.strip(), typed, fmt, '') for rec, text, typed, fmt in pasted]
                       + [(rec['location'], self._page_for(rec['page_ref'], page_map), rec['para'],
                           text.strip(), typed, fmt, f'Deleted in {d or "an unrecorded session"}')
                          for rec, text, typed, fmt, d in gone], size=8,
                       widths=(1.4, 0.5, 0.6, 3.0, 1.0, 1.4, 1.1))
        else:
            doc.add_paragraph('None found.')

    def _add_uncolourized_section(self, doc, page_map):
        """Report section listing edits that are not colourized, for manual
        review by a qualified examiner."""
        formatted, para_formatted, textless, no_text_sessions = self._uncolourized_edits()

        def table(headers, rows):
            _add_table(doc, headers, rows)

        def excerpt(rec, limit=100):
            text = ''.join(t for t, _ in rec['segments']).strip()
            return text if len(text) <= limit else text[:limit].rstrip() + '\u2026'

        doc.add_heading('Edits Not Colourized by This Application', level=1)
        doc.add_paragraph(
            'The application deals with the text: it colours text by the session in which it was typed '
            '(its effective rsidR). Word also records sessions that changed formatting or added paragraphs '
            'without text. The application does not colourize these edits. They are listed here so that a '
            'qualified examiner can manually examine the formatting applied in a different session.')
        doc.add_paragraph(
            'These attributes record only the last session in which formatting changed. They do not say '
            'what changed (for example bold or a different font), and their absence does not prove that '
            'no later formatting took place.')

        doc.add_heading('Text formatted in a different session', level=2)
        doc.add_paragraph('Text whose w:rsidRPr is not listed in word/settings.xml is not included here; '
                          'it is listed under Text Pasted from Another Document.')
        if formatted:
            table(('Location', 'Page #', 'Paragraph #', 'Text', 'Typed in (rsidR)', 'Formatted in (rsidRPr)'),
                  [(rec['location'], self._page_for(rec['page_ref'], page_map), rec['para'],
                    text.strip(), typed, fmt) for rec, text, typed, fmt in formatted])
        else:
            doc.add_paragraph('None found.')

        doc.add_heading('Paragraph formatting changed in a different session', level=2)
        if para_formatted:
            table(('Location', 'Page #', 'Paragraph #', 'Paragraph (style)', 'Paragraph rsidR',
                   'Formatted in (rsidP)'),
                  [(rec['location'], self._page_for(rec['page_ref'], page_map), rec['para'],
                    (excerpt(rec) or '(no text)') + (f' [{rec["style"]}]' if rec['style'] else ''),
                    rec['para_rsid'], rec['rsid_p']) for rec in para_formatted])
        else:
            doc.add_paragraph('None found.')

        doc.add_heading('Paragraphs without text', level=2)
        if textless:
            table(('Location', 'Page #', 'Paragraph #', 'Contains', 'Added in (rsidR)'),
                  [(rec['location'], self._page_for(rec['page_ref'], page_map), rec['para'],
                    rec['contains'], rec['para_rsid'] or '') for rec in textless])
        else:
            doc.add_paragraph('None found.')

        doc.add_heading('Sessions that left no visible text', level=2)
        doc.add_paragraph(
            'rsidR values listed in word/settings.xml that are not the effective rsidR of any visible '
            'text. Their edits may be formatting, paragraphs without text, or text later deleted. '
            'Attributes: ' + '; '.join(f'{name}: {meaning}' for name, meaning in RSID_ATTRIBUTE_MEANINGS) + '.')
        typed_del = {}
        for rec in self.records:
            for text, typed, _gone, _how in rec['deleted']:
                if typed:
                    typed_del[typed] = typed_del.get(typed, 0) + len(text)
        if no_text_sessions:
            table(('rsidR value', 'Where it appears'),
                  [(rsid, (', '.join(f'{name} \u00d7{count}' for name, count in sorted(attrs.items()))
                           or 'Not found in any part examined')
                    + (f'; typed {typed_del[rsid]:,} characters later deleted with Track Changes (see Text by '
                       'rsidR Value)' if rsid in typed_del else '')) for rsid, attrs in no_text_sessions])
        else:
            doc.add_paragraph('None found.')

    def _page_for(self, page_ref, page_map):
        """Page number for a record: its own body paragraph, the paragraph
        holding a note or comment mark, or '—' for headers and footers."""
        if page_ref is None:
            return '—'
        kind, key = page_ref
        if kind == 'body':
            return page_map.get(key, '?')
        para_no = self.ref_map.get((kind, key))
        return page_map.get(para_no, '?') if para_no else '?'

    def _build_ui(self):
        ribbon = tk.Frame(self.root, bg=C['ribbon_bg'], height=48)
        ribbon.pack(fill=tk.X, side=tk.TOP)
        ribbon.pack_propagate(False)

        tk.Label(ribbon, text='W  rsidR Colorizer',
                 font=('Segoe UI', 12, 'bold'),
                 bg=C['ribbon_bg'], fg=C['ribbon_fg'],
                 padx=16).pack(side=tk.LEFT, pady=8)

        tk.Frame(ribbon, bg='#4A72B0', width=1).pack(side=tk.LEFT, fill=tk.Y, pady=8)

        RibbonButton(ribbon, text='Open Document', command=self.select_file).pack(side=tk.LEFT, padx=(12, 2), pady=8)
        RibbonButton(ribbon, text='Save As…', command=self.save_document_as).pack(side=tk.LEFT, padx=2, pady=8)
        self.report_btn = RibbonButton(ribbon, text='Generate Report', command=self.report_action)
        self.report_btn.pack(side=tk.LEFT, padx=(12, 2), pady=8)

        status_bar = tk.Frame(self.root, bg=C['status_bg'], height=26)
        status_bar.pack(fill=tk.X, side=tk.BOTTOM)
        status_bar.pack_propagate(False)

        self.status_var = tk.StringVar(value='No document loaded')
        tk.Label(status_bar, textvariable=self.status_var,
                 font=('Segoe UI', 8), bg=C['status_bg'],
                 fg=C['status_fg'], padx=12, anchor=tk.W).pack(fill=tk.X, expand=True, pady=4)

        self.file_strip = tk.Frame(self.root, bg='#1E4480', height=28)
        self.file_strip.pack(fill=tk.X)
        self.file_strip.pack_propagate(False)

        self.file_label = tk.Label(self.file_strip, text='', font=('Segoe UI', 8),
                                   bg='#1E4480', fg='#BED0F0', padx=14, anchor=tk.W)
        self.file_label.pack(fill=tk.X, expand=True, pady=5)

        content = tk.Frame(self.root, bg=C['app_bg'])
        content.pack(fill=tk.BOTH, expand=True)

        self._build_sidebar(content)
        tk.Frame(content, bg=C['divider'], width=1).pack(side=tk.LEFT, fill=tk.Y)
        self._build_preview(content)

    def _build_sidebar(self, parent):
        sidebar = tk.Frame(parent, bg=C['sidebar_bg'], width=290)
        sidebar.pack(side=tk.LEFT, fill=tk.Y)
        sidebar.pack_propagate(False)

        hdr = tk.Frame(sidebar, bg=C['sidebar_header_bg'], height=36)
        hdr.pack(fill=tk.X)
        hdr.pack_propagate(False)
        tk.Label(hdr, text='rsidR VALUES', font=('Segoe UI', 8, 'bold'),
                 bg=C['sidebar_header_bg'], fg=C['sidebar_header_fg'], padx=12).pack(side=tk.LEFT, pady=8)

        SidebarButton(hdr, text='Clear All', command=self.clear_all_colors, padx=8, pady=3,
                      font=('Segoe UI', 8)).pack(side=tk.RIGHT, padx=8, pady=6)

        # ── Auto-colour toggle ────────────────────────────────────────────────
        # Its own row: a third control in the header would crowd the 290 px
        # sidebar, and a checkbox shows clearly whether auto-colour is on.
        auto_bar = tk.Frame(sidebar, bg=C['sidebar_bg'])
        auto_bar.pack(fill=tk.X, padx=8, pady=(6, 0))
        self.auto_colour_var = tk.BooleanVar(value=False)
        tk.Checkbutton(auto_bar, text='Auto-colour  (your own choices are kept)',
                       variable=self.auto_colour_var,
                       command=self.toggle_auto_colours,
                       font=('Segoe UI', 8), bg=C['sidebar_bg'], fg=C['row_fg'],
                       activebackground=C['sidebar_bg'], selectcolor='#FFFFFF',
                       cursor='hand2', anchor=tk.W).pack(side=tk.LEFT)

        # ── Filter bar ────────────────────────────────────────────────────────
        filter_bar = tk.Frame(sidebar, bg=C['sidebar_bg'])
        filter_bar.pack(fill=tk.X, padx=8, pady=(6, 0))

        tk.Label(filter_bar, text='Filter:',
                 font=('Segoe UI', 8), bg=C['sidebar_bg'],
                 fg=C['text_muted']).pack(side=tk.LEFT, padx=(0, 4))

        self.filter_var = tk.StringVar()
        self.filter_var.trace_add('write', lambda *_: self._apply_filter())

        # Bordered frame that visually wraps the entry + clear button together
        filter_entry_frame = tk.Frame(filter_bar, bg='#FFFFFF',
                                      highlightbackground=C['sidebar_border'],
                                      highlightthickness=1)
        filter_entry_frame.pack(side=tk.LEFT, fill=tk.X, expand=True)

        filter_entry = tk.Entry(
            filter_entry_frame, textvariable=self.filter_var,
            font=('Consolas', 9), bg='#FFFFFF', fg=C['row_fg'],
            relief=tk.FLAT, bd=0, insertbackground=C['row_fg'])
        filter_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(4, 0), ipady=4)

        self.filter_clear_btn = tk.Label(
            filter_entry_frame, text='×',
            font=('Segoe UI', 10, 'bold'), bg='#FFFFFF',
            fg=C['text_muted'], cursor='hand2', padx=5)
        self.filter_clear_btn.bind('<Button-1>', lambda e: self._clear_filter())
        # Revealed by _apply_filter once the entry is non-empty

        tk.Frame(sidebar, bg=C['sidebar_border'], height=1).pack(fill=tk.X, pady=(6, 0))

        scroll_wrapper = tk.Frame(sidebar, bg=C['sidebar_bg'])
        scroll_wrapper.pack(fill=tk.BOTH, expand=True)

        self.canvas = tk.Canvas(scroll_wrapper, bg=C['sidebar_bg'], highlightthickness=0)
        # Pack the scrollbar before the expanding canvas so it remains visible.
        self.rsid_scrollbar = ttk.Scrollbar(scroll_wrapper, orient='vertical', command=self.canvas.yview)
        self.scrollable_frame = tk.Frame(self.canvas, bg=C['sidebar_bg'])

        self.scrollable_frame.bind('<Configure>', lambda e: self.canvas.configure(scrollregion=self.canvas.bbox('all')))
        self.canvas_window = self.canvas.create_window((0, 0), window=self.scrollable_frame, anchor='nw')
        self.canvas.configure(yscrollcommand=self.rsid_scrollbar.set)

        self.rsid_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.canvas.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)

        self.canvas.bind('<MouseWheel>', self._on_mousewheel)
        self.canvas.bind('<Button-4>', self._on_mousewheel)
        self.canvas.bind('<Button-5>', self._on_mousewheel)
        self.canvas.bind('<Configure>', self._on_canvas_configure)

        self.sidebar_placeholder = tk.Label(
            self.scrollable_frame, text='Open a document to\nview rsidR values.',
            font=('Segoe UI', 9), bg=C['sidebar_bg'], fg=C['text_muted'], justify=tk.CENTER)
        self.sidebar_placeholder.pack(pady=40)

    def _build_preview(self, parent):
        preview_outer = tk.Frame(parent, bg=C['preview_bg'])
        preview_outer.pack(side=tk.RIGHT, fill=tk.BOTH, expand=True)

        prev_hdr = tk.Frame(preview_outer, bg='#E0E0E0', height=32)
        prev_hdr.pack(fill=tk.X)
        prev_hdr.pack_propagate(False)
        tk.Label(prev_hdr, text='DOCUMENT PREVIEW', font=('Segoe UI', 8, 'bold'),
                 bg='#E0E0E0', fg='#555555', padx=14).pack(side=tk.LEFT, pady=8)

        page_frame = tk.Frame(preview_outer, bg=C['preview_bg'])
        page_frame.pack(fill=tk.BOTH, expand=True, padx=20, pady=16)

        shadow = tk.Frame(page_frame, bg=C['page_shadow'])
        shadow.pack(fill=tk.BOTH, expand=True)

        page = tk.Frame(shadow, bg=C['page_bg'])
        page.pack(fill=tk.BOTH, expand=True, padx=2, pady=2)

        self.preview_text = scrolledtext.ScrolledText(
            page, wrap=tk.WORD, state=tk.DISABLED, font=('Cambria', 11), bg=C['page_bg'], fg='#1A1A1A',
            relief=tk.FLAT, bd=0, padx=32, pady=24, selectbackground='#BDD7EE')
        self.preview_text.pack(fill=tk.BOTH, expand=True)

    def _on_mousewheel(self, event):
        if event.delta:
            self.canvas.yview_scroll(int(-1 * (event.delta / 120)), 'units')
        else:
            if event.num == 4:
                self.canvas.yview_scroll(-1, 'units')
            elif event.num == 5:
                self.canvas.yview_scroll(1, 'units')

    def _on_canvas_configure(self, event):
        self.canvas.itemconfig(self.canvas_window, width=event.width)

    def _bind_mousewheel_recursive(self, widget):
        """Recursively binds scroll events up to the canvas component framework."""
        widget.bind('<MouseWheel>', self._on_mousewheel)
        widget.bind('<Button-4>', self._on_mousewheel)
        widget.bind('<Button-5>', self._on_mousewheel)
        for child in widget.winfo_children():
            self._bind_mousewheel_recursive(child)

    def select_file(self):
        if getattr(self, 'report_in_progress', False):
            return  # the progress window is open; it takes the input
        path = filedialog.askopenfilename(
            title='Select Word Document',
            filetypes=[('Word Documents', '*.docx'), ('All Files', '*.*')])
        if path:
            self.current_file = os.path.abspath(path)
            self.rsid_colors.clear()
            self.auto_assigned.clear()
            self.auto_excluded.clear()
            filename = os.path.basename(self.current_file)
            self.file_label.config(text=f'  {filename}')
            self.root.title(f'{APP_NAME}  v{APP_VERSION}  –  {filename}')
            self.load_document()

    def load_document(self):
        self.opened_at = None
        self.report_path = None
        self.report_docx_path = None
        self.html_report_path = None
        self.html_index_ctx = None
        self.html_logs = []
        self._update_report_button()
        try:
            if self.temp_dir:
                shutil.rmtree(self.temp_dir, ignore_errors=True)
            self.temp_dir = tempfile.mkdtemp()
            # The page map belongs to one document: without this, a report on
            # a second document would reuse the first document's page numbers.
            self._cached_page_map = {}

            self.opened_at = _now_utc_iso()
            self.source_hashes = _compute_file_hashes(self.current_file)

            with zipfile.ZipFile(self.current_file, 'r') as z:
                z.extractall(self.temp_dir)

            self.file_label.config(text=f'  {os.path.basename(self.current_file)}    |    MD5: {self.source_hashes["md5"]}')

            self.source_metadata_core = _extract_core_metadata(self.temp_dir)
            self.source_metadata_app  = _extract_app_metadata(self.temp_dir)

            settings_path = os.path.join(self.temp_dir, 'word', 'settings.xml')
            rsid_values = self.extract_rsid_values(settings_path)
            self.load_story_parts()

            self.rsid_counts = self.count_rsid_usage(rsid_values)
            self.editor_sign_count = len(self._editor_signs())
            self.create_rsid_rows(rsid_values)
            if self.auto_colour_var is not None and self.auto_colour_var.get():
                self._apply_auto_colours()
            self.update_preview()
            self._update_status()

            self._offer_report()
        except Exception as exc:
            logger.exception('Failed to load document')
            messagebox.showerror('Error', f'Failed to load document:\n{exc}')

    def _update_report_button(self):
        if self.report_btn is not None:
            self.report_btn.config(text='Open Report' if self.report_path else 'Generate Report')

    def report_action(self):
        """Ribbon button: open the report already generated for this document,
        or generate one. The report does not depend on colours, so one report
        per opened document is enough; reopening the document starts afresh."""
        if getattr(self, 'report_in_progress', False):
            return  # the progress window is open; it takes the input
        if not self.report_path:
            self.generate_report()
            return
        if os.path.isfile(self.report_path):
            try:
                _open_with_default_app(self.report_path)
            except Exception as exc:
                logger.exception('Could not open report')
                messagebox.showerror('Open Report', f'Could not open the report:\n{self.report_path}\n\n{exc}')
            return
        missing = self.report_path
        self.report_path = None
        self._update_report_button()
        if messagebox.askyesno(
                'Report Not Found',
                f'The RSID report generated for this document can no longer be found:\n{missing}\n\n'
                'It may have been moved, renamed or deleted. Generate a new report?',
                parent=self.root):
            self.generate_report()

    def _offer_report(self):
        """After a document opens, offer to generate the RSID report, which
        helps the examiner decide which rsidR values to colour. The examiner
        picks Word, HTML or both, or Not now."""
        if not self.parts:
            return
        formats = self._ask_report_formats(opening=True)
        if formats:
            self.generate_report(formats)

    def save_document_as(self):
        if getattr(self, 'report_in_progress', False):
            return  # the progress window is open; it takes the input
        if not self.current_file or not self.parts:
            messagebox.showwarning('Warning', 'No document loaded.')
            return
        # Suggest a new, timestamped name so earlier colourized copies are kept
        # unless the user deliberately picks an existing file (the dialog then
        # asks before replacing it).
        base = os.path.splitext(os.path.basename(self.current_file))[0]
        save_path = filedialog.asksaveasfilename(
            title='Save Colourized Copy As', defaultextension='.docx',
            initialdir=os.path.dirname(self.current_file),
            initialfile=f'{base}_colourized_{_now_utc_filename_stamp()}.docx',
            filetypes=[('Word Documents', '*.docx'), ('All Files', '*.*')])
        if save_path:
            self._write_document(save_path)

    def _write_document(self, save_path):
        try:
            if os.path.abspath(save_path) == os.path.abspath(self.current_file):
                messagebox.showerror('Save Error', 'Choose a different file name: the source '
                                     'document must not be overwritten.')
                return
            modified, self.last_save_stats = self.build_modified_parts()
            with zipfile.ZipFile(self.current_file, 'r') as zip_in, \
                 zipfile.ZipFile(save_path, 'w') as zip_out:
                for item in zip_in.infolist():
                    if item.filename in modified:
                        info = zipfile.ZipInfo(filename=item.filename, date_time=item.date_time)
                        zip_out.writestr(info, modified[item.filename], compress_type=item.compress_type)
                    else:
                        zip_out.writestr(item, zip_in.read(item.filename))

            out_path = os.path.abspath(save_path)
            logger.info(f'Document saved to {out_path}')

            output_hashes = _compute_file_hashes(out_path)
            log_path = self._write_colourization_log(out_path, output_hashes)
            files = [('Colourized document', out_path),
                     ('Colourization log', log_path)]
            reports = [(label, path) for label, path in
                       (('RSID report (Word document, generated earlier)', self.report_docx_path),
                        ('RSID report (HTML, generated earlier)', self.html_report_path)) if path]
            if self.html_report_path and os.path.isfile(self.html_report_path):
                try:
                    if self._html_report_add_log(out_path, log_path):
                        reports[-1] = ('RSID report (HTML; its index now lists this copy and log)',
                                       self.html_report_path)
                except Exception:
                    logger.exception('Could not update the HTML report index')
            for label, path in reports:
                if os.path.isfile(path):
                    files.append((label, path))
                else:
                    files.append((label, None, f'Generated earlier but can no longer be found: {path}'))
            if not reports:
                files.append(('RSID report', None,
                              'Not generated for this document yet. Use Generate Report to create it.'))
            FilesCreatedDialog(self.root, 'Colourized Copy Saved',
                               'The colourized copy has been saved.', files)
        except Exception as exc:
            logger.exception('Failed to save document')
            messagebox.showerror('Save Error', f'Failed to save document:\n{exc}')

    def extract_rsid_values(self, settings_path):
        rsid_values = set()
        self.rsid_root = None
        try:
            root = ET.parse(settings_path).getroot()
            rsids_elem = root.find('.//w:rsids', self.namespaces)
            if rsids_elem is not None:
                rsid_root = rsids_elem.find('./w:rsidRoot', self.namespaces)
                if rsid_root is not None:
                    val = rsid_root.get(f'{{{self.namespaces["w"]}}}val')
                    if val:
                        rsid_values.add(val)
                        self.rsid_root = val
                for tag in ('w:rsid', 'w:rsidR'):
                    for elem in rsids_elem.findall(f'./{tag}', self.namespaces):
                        val = elem.get(f'{{{self.namespaces["w"]}}}val')
                        if val:
                            rsid_values.add(val)
            else:
                logger.warning('No <w:rsids> element found in settings.xml')
            logger.info(f'Extracted {len(rsid_values)} rsid values')
        except Exception as exc:
            logger.exception('Error extracting rsid values')
        return sorted(rsid_values)

    def load_story_parts(self):
        """Read every text-bearing part of the package: the body, headers,
        footers, footnotes, endnotes and comments."""
        with zipfile.ZipFile(self.current_file, 'r') as zf:
            found = _discover_story_parts(zf)
            parts = [{'name': name, 'kind': kind, 'root': _parse_xml(zf.read(name))}
                     for name, kind, _rid in found]
            caption_ids = _caption_style_ids(zf)
            names = set(zf.namelist())
            self.comment_details = {key: _parse_xml(zf.read(name))
                                    for key, name in COMMENT_DETAIL_PARTS.items() if name in names}
            # v2.0: parts read for the editor check, session classes, styles
            # and file paths.
            self.package_names = sorted(names)
            self.zip_dates = [(i.filename, i.date_time) for i in zf.infolist()]
            self.aux_roots, self.rels_roots = {}, {}
            for name in ('word/settings.xml', 'word/styles.xml', 'word/numbering.xml'):
                if name in names:
                    try:
                        self.aux_roots[name] = _parse_xml(zf.read(name))
                    except Exception:
                        logger.warning(f'Could not read {name}')
            for name in names:
                if name.endswith('.rels'):
                    try:
                        self.rels_roots[name] = _parse_xml(zf.read(name))
                    except Exception:
                        logger.warning(f'Could not read {name}')
        labels = _header_footer_labels(parts[0]['root'], found)
        for part in parts:
            part['label'] = labels.get(part['name']) or KIND_HEADINGS.get(part['kind'], part['name'])
        self.parts = parts
        self.records, self.ref_map = _collect_story_records(parts, caption_ids)
        logger.info('Story parts loaded: ' + ', '.join(p['name'] for p in parts))

    def count_rsid_usage(self, rsid_values):
        """Count w:rsidR attributes in every story part (mc:Fallback copies
        are not counted twice)."""
        counts = {r: 0 for r in rsid_values}
        attr = _w('rsidR')
        try:
            for part in self.parts:
                for elem in _walk(part['root']):
                    val = elem.get(attr)
                    if val and val in counts:
                        counts[val] += 1
        except Exception:
            logger.exception('Error counting rsid usage')
        return counts

    def create_rsid_rows(self, rsid_values):
        for w in self.scrollable_frame.winfo_children():
            w.destroy()
        self.rsid_rows.clear()
        self.rsid_dividers.clear()
        self.rsid_order.clear()
        self.sidebar_placeholder = None

        counts = self.rsid_counts
        active = [(r, c) for r, c in counts.items() if c > 0]

        if not active:
            tk.Label(self.scrollable_frame, text='No active rsidR values found.',
                     font=('Segoe UI', 9), bg=C['sidebar_bg'], fg=C['text_muted']).pack(pady=20)
            return

        active.sort(key=lambda x: x[1], reverse=True)
        for idx, (rsid, count) in enumerate(active):
            row = RsidRow(self.scrollable_frame, rsid, count,
                          on_pick=self.select_color, on_reset=self.reset_color, row_index=idx)
            row.pack(fill=tk.X)
            div = tk.Frame(self.scrollable_frame, bg=C['row_border'], height=1)
            div.pack(fill=tk.X)
            self.rsid_rows[rsid] = row
            self.rsid_dividers[rsid] = div
            self.rsid_order.append(rsid)
            self._bind_mousewheel_recursive(row)

        self.scrollable_frame.update_idletasks()
        self.canvas.configure(scrollregion=self.canvas.bbox('all'))
        self._apply_filter()

    def _apply_filter(self):
        if not self.filter_var or not self.rsid_order:
            return
        query = self.filter_var.get().strip().upper()

        # Show or hide the × button depending on whether there is text to clear
        if query:
            self.filter_clear_btn.pack(side=tk.RIGHT)
        else:
            self.filter_clear_btn.pack_forget()

        # Unpack every row and divider so we can re-pack only the matches in order
        for rsid in self.rsid_order:
            row = self.rsid_rows.get(rsid)
            div = self.rsid_dividers.get(rsid)
            if row:
                row.pack_forget()
            if div:
                div.pack_forget()

        for rsid in self.rsid_order:
            if not query or query in rsid.upper():
                row = self.rsid_rows.get(rsid)
                div = self.rsid_dividers.get(rsid)
                if row:
                    row.pack(fill=tk.X)
                if div:
                    div.pack(fill=tk.X)

        self.scrollable_frame.update_idletasks()
        self.canvas.configure(scrollregion=self.canvas.bbox('all'))

    def _clear_filter(self):
        if self.filter_var:
            self.filter_var.set('')

    def select_color(self, rsid):
        color = colorchooser.askcolor(title=f'Choose colour for rsid {rsid}')
        if color[1]:
            self.rsid_colors[rsid] = color[1]
            self.auto_assigned.discard(rsid)   # a hand-picked colour always wins
            self.auto_excluded.discard(rsid)
            if rsid in self.rsid_rows:
                self.rsid_rows[rsid].set_color(color[1])
            self.update_preview()
            self._update_status()

    def reset_color(self, rsid):
        """Step one level back.

        - A hand-picked colour returns to the automatic colour while
          auto-colour is on, otherwise to no colour.
        - An automatic colour is removed. Auto-colour then leaves this rsid
          uncoloured until auto-colour is turned off and on again or another
          document is opened. (Before v1.7.1, Reset re-applied the same
          automatic colour, so it appeared to do nothing.)
        """
        auto_on = self.auto_colour_var is not None and self.auto_colour_var.get()
        was_manual = rsid in self.rsid_colors and rsid not in self.auto_assigned
        self.rsid_colors.pop(rsid, None)
        self.auto_assigned.discard(rsid)
        row = self.rsid_rows.get(rsid)
        if auto_on and was_manual:
            colour = _auto_colour_for_rsid(rsid)
            self.rsid_colors[rsid] = colour
            self.auto_assigned.add(rsid)
            self.auto_excluded.discard(rsid)
            if row:
                row.set_color(colour)
        else:
            if auto_on:
                self.auto_excluded.add(rsid)
            if row:
                row.clear_color()
        self.update_preview()
        self._update_status()

    def clear_all_colors(self):
        """Remove every colour, manual and automatic, and turn auto-colour off."""
        for rsid in list(self.rsid_colors):
            self.rsid_colors.pop(rsid)
            if rsid in self.rsid_rows:
                self.rsid_rows[rsid].clear_color()
        self.auto_assigned.clear()
        self.auto_excluded.clear()
        if self.auto_colour_var is not None:
            self.auto_colour_var.set(False)
        self.update_preview()
        self._update_status()

    def toggle_auto_colours(self):
        """Checkbox handler: add or remove the automatic colours."""
        if self.auto_colour_var.get():
            self._apply_auto_colours()
        else:
            self._remove_auto_colours()
        self.update_preview()
        self._update_status()

    def _apply_auto_colours(self):
        """Give each rsid that has no hand-picked colour its automatic colour.
        Applies to every rsid, including rows hidden by the filter."""
        for rsid, row in self.rsid_rows.items():
            if rsid in self.rsid_colors and rsid not in self.auto_assigned:
                continue  # keep the user's own choice
            if rsid in self.auto_excluded:
                continue  # the user reset this value while auto-colour was on
            colour = _auto_colour_for_rsid(rsid)
            self.rsid_colors[rsid] = colour
            self.auto_assigned.add(rsid)
            row.set_color(colour)

    def _remove_auto_colours(self):
        """Remove only the automatic colours; hand-picked colours stay.
        Values reset while auto-colour was on are no longer set aside, so
        turning auto-colour on again colours them too."""
        for rsid in list(self.auto_assigned):
            self.rsid_colors.pop(rsid, None)
            if rsid in self.rsid_rows:
                self.rsid_rows[rsid].clear_color()
        self.auto_assigned.clear()
        self.auto_excluded.clear()

    def update_preview(self):
        if not self.parts:
            return
        try:
            text = self.preview_text
            text.config(state=tk.NORMAL)
            text.delete(1.0, tk.END)

            for rsid, color in self.rsid_colors.items():
                text.tag_configure(f'rsid_{rsid}', foreground=color, font=('Cambria', 11, 'bold'))
            text.tag_configure('default', font=('Cambria', 11), foreground='#1A1A1A')
            text.tag_configure('deleted', overstrike=True)
            text.tag_configure('heading', font=('Segoe UI', 9, 'bold'), foreground=C['ribbon_bg'])
            text.tag_configure('item', font=('Segoe UI', 9, 'bold'), foreground=C['text_muted'])
            text.tag_configure('context', font=('Segoe UI', 8, 'italic'), foreground=C['text_muted'])

            last_heading = last_item = last_context = None
            for rec in self.records:
                if not rec['has_text'] and not rec['deleted']:
                    continue
                if rec['heading'] != last_heading:
                    gap = '\n' if last_heading is not None else ''
                    text.insert(tk.END, f'{gap}── {rec["heading"].upper()} ──\n\n', 'heading')
                    last_heading, last_item, last_context = rec['heading'], None, None
                if rec['item'] and rec['item'] != last_item:
                    text.insert(tk.END, f'{rec["item"]}\n', 'item')
                    last_item, last_context = rec['item'], None
                if rec['context'] != last_context:
                    if rec['context']:
                        text.insert(tk.END, f'[{rec["context"]}]\n', 'context')
                    last_context = rec['context']
                pieces = rec['all_segments'] or [(t, r, None) for t, r in rec['segments']]
                for segment, rsid, gone in pieces:
                    tag = f'rsid_{rsid}' if rsid and rsid in self.rsid_colors else 'default'
                    if gone is not None:  # deleted with Track Changes: struck through
                        text.insert(tk.END, segment, (tag, 'deleted'))
                    else:
                        text.insert(tk.END, segment, tag)
                text.insert(tk.END, '\n\n')
            text.config(state=tk.DISABLED)
        except Exception:
            logger.exception('Error updating preview')

    def build_modified_parts(self):
        """Colour runs in every story part. Returns ({part name: new XML
        bytes} for the parts that changed, {part name: text runs coloured}).

        Preview, report and save share one rule: a run's own w:rsidR, else its
        paragraph's w:rsidR (the paragraph inside a text box, for box text).
        """
        if not self.parts:
            raise RuntimeError('No document loaded.')
        color_map = {rsid: color.lstrip('#').upper() for rsid, color in self.rsid_colors.items()}
        modified, stats = {}, {}
        self.last_save_deleted = {}
        if not color_map:
            return modified, stats
        with zipfile.ZipFile(self.current_file, 'r') as zf:
            for part in self.parts:
                root = _parse_xml(zf.read(part['name']))
                runs, text_runs, deleted_runs = _colour_story_part(root, color_map)
                stats[part['name']] = text_runs
                self.last_save_deleted[part['name']] = deleted_runs
                if runs:
                    modified[part['name']] = _serialize_xml(root)
        logger.info('Coloured parts: ' + (', '.join(modified) or 'none'))
        return modified, stats

    def _common_log_header(self, log_type):
        try:
            user = getpass.getuser()
        except Exception:
            user = '(unknown)'
        return (
            '=' * 80 + '\n'
            f'{APP_NAME.upper()} — {log_type.upper()} LOG\n'
            + '=' * 80 + '\n'
            f'Log generated:        {_now_utc_iso()}\n'
            f'Tool:                {APP_NAME} v{APP_VERSION}\n'
            f'Python:              {platform.python_version()}\n'
            f'Platform:            {platform.platform()}\n'
            f'Host:                {socket.gethostname()}\n'
            f'OS user:             {user}\n'
            '\n'
        )

    def _format_file_block(self, path, hashes):
        return (
            f'File name:           {os.path.basename(path)}\n'
            f'File path:           {path}\n'
            f'File size:           {hashes["size"]:,} bytes\n'
            f'SHA-256:             {hashes["sha256"]}\n'
            f'MD5:                 {hashes["md5"]}\n'
        )

    def _format_metadata_block(self):
        return ''.join(f'{label + ":":<21}{_format_value(value)}\n'
                       for label, value in self._metadata_items())

    def _write_colourization_log(self, output_path, output_hashes):
        try:
            log_dir = os.path.dirname(output_path) or '.'
            base = os.path.splitext(os.path.basename(output_path))[0]
            log_path = os.path.join(log_dir, f'{base}_colourization_{_now_utc_filename_stamp()}.log')

            if self.rsid_colors:
                rows = [f'{"RSID Value":<14}{"Occurrences":>12}  {"Colour (hex)":<14}{"RGB":<18}{"Assigned":<8}']
                rows.append('-' * 68)
                items = sorted(self.rsid_colors.items(), key=lambda kv: -self.rsid_counts.get(kv[0], 0))
                for rsid, hex_c in items:
                    occ = self.rsid_counts.get(rsid, 0)
                    source = 'Auto' if rsid in self.auto_assigned else 'Manual'
                    rows.append(f'{rsid:<14}{occ:>12}  {hex_c.upper():<14}{_hex_to_rgb_triple(hex_c):<18}{source:<8}')
                rows.append('')
                rows.append(f'{"Part":<28}{"Text runs coloured":>20}')
                rows.append('-' * 48)
                for part in self.parts:
                    rows.append(f'{part["name"]:<28}{self.last_save_stats.get(part["name"], 0):>20}')
                colour_block = '\n'.join(rows) + '\n'
                total_coloured = sum(self.rsid_counts.get(r, 0) for r in self.rsid_colors)
                auto_on = bool(self.auto_colour_var is not None and self.auto_colour_var.get())
                text_runs = sum(self.last_save_stats.values())
                summary = (f'rsidR values coloured: {len(self.rsid_colors)} of {len(self.rsid_counts)} discovered\n'
                           f'Occurrences:           {total_coloured} (w:rsidR attributes holding the coloured values)\n'
                           f'Text runs coloured:    {text_runs} (runs with visible text changed in the saved file)\n'
                           f'Deleted runs coloured: {sum(getattr(self, "last_save_deleted", {}).values())} '
                           f'(runs of text deleted with Track Changes, coloured by the session that typed them)\n'
                           f'Auto-colour:           {"On" if auto_on else "Off"}'
                           f' ({len(self.auto_assigned)} automatic, '
                           f'{len(self.rsid_colors) - len(self.auto_assigned)} manual)\n'
                           f'Auto-colour method:    {AUTO_COLOUR_METHOD}\n\n')
            else:
                colour_block = '(No rsidR values were assigned a colour.)\n'
                summary = ''

            content = (
                self._common_log_header('Colourization')
                + _section('ORIGINAL (SOURCE) FILE') + '\n'
                + self._format_file_block(self.current_file, self.source_hashes)
                + '\n'
                + _section('COLOURIZED (OUTPUT) FILE') + '\n'
                + self._format_file_block(output_path, output_hashes)
                + '\n'
                + _section('ORIGINAL DOCUMENT METADATA') + '\n'
                + self._format_metadata_block()
                + '\n'
                + _section('COLOUR ASSIGNMENTS') + '\n'
                + summary
                + colour_block
                + '\n'
                + '=' * 80 + '\n'
                + 'End of colourization log.\n'
            )

            with open(log_path, 'w', encoding='utf-8') as f:
                f.write(content)
            logger.info(f'Colourization log written: {log_path}')
            return log_path
        except Exception as exc:
            logger.exception('Failed to write colourization log')
            messagebox.showwarning('Log Warning', f'Document saved, but colourization log could not be written:\n{exc}')
            return None

    def _update_status(self):
        total = len(self.rsid_rows)
        coloured = len(self.rsid_colors)
        if total:
            auto = len(self.auto_assigned)
            auto_note = f'  ({auto} automatic, {coloured - auto} manual)' if auto else ''
            self.status_var.set(f'  {coloured} of {total} rsidR value{"s" if total != 1 else ""} '
                                f'assigned a colour{auto_note}')
        elif self.current_file:
            self.status_var.set('  No active rsidR values found')
        else:
            self.status_var.set('  No document loaded')
        signs = getattr(self, 'editor_sign_count', 0) if self.current_file else 0
        if signs:
            self.status_var.set(f'{self.status_var.get()}   \u2022   Warning: {signs} sign(s) that a program '
                                f'other than desktop Word saved this document (see the report)')

    def _cleanup_temp(self):
        if self.temp_dir:
            shutil.rmtree(self.temp_dir, ignore_errors=True)
            self.temp_dir = None
        self._cached_page_map = {}

    def __del__(self):
        self._cleanup_temp()

# ---------------------------------------------------------------------------
def main():
    root = tk.Tk()
    try:
        root.tk.call('tk', 'scaling', 1.25)
    except Exception:
        pass
    app = WordRsidColorizer(root)
    root.mainloop()

if __name__ == '__main__':
    main()