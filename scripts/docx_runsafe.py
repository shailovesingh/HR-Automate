"""Run-safe DOCX text substitution.

python-docx is not importable in this environment (pip is broken: Python 3.12
is missing distutils, and there is no sudo to apt-install python3-docx). This
module implements the same operation directly against the OOXML using only
the standard library: zipfile + xml.etree.ElementTree.

Word frequently splits one visible word across multiple <w:r> runs. A naive
paragraph.text.replace() silently fails to find text that spans runs. The
core primitive here, `runsafe_replace`, operates on the paragraph's
*concatenated* text to find a target substring, then rebuilds only the runs
that substring touches - preserving every other run's <w:rPr> (font, size,
bold, color) exactly, and preserving the original formatting of any run that
is only partially covered (a prefix/suffix survives with its own rPr).
"""
from __future__ import annotations

import io
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
DOCUMENT_PART = "word/document.xml"
_ROOT_TAG_RE = re.compile(r"<w:document\b[^>]*>")


def qn(tag: str) -> str:
    return f"{{{W_NS}}}{tag}"


def _register_namespaces_from_bytes(xml_bytes: bytes) -> None:
    """Keep the original prefixes, including ones declared on inner elements like a: and pic:."""
    seen_prefixes, seen_uris = set(), set()
    for prefix, uri in re.findall(r'xmlns:([\w-]+)="([^"]+)"', xml_bytes.decode("utf-8")):
        # A file may reuse one prefix for two namespaces in different scopes (HR's Fixed Bonus
        # does with wp14); ElementTree's registry is global, so the first (root) one wins and
        # the other gets a generated prefix, which is still valid XML. 'ns<N>' is reserved.
        if re.fullmatch(r"ns\d+", prefix) or prefix in seen_prefixes or uri in seen_uris:
            continue
        seen_prefixes.add(prefix)
        seen_uris.add(uri)
        ET.register_namespace(prefix, uri)


def _restore_root_tag(serialized: str, original_root_tag: str) -> str:
    """ElementTree drops every namespace the elements don't use, but mc:Ignorable and
    mc:Choice Requires name prefixes in attribute values. Word rejects a file whose
    mc:Ignorable names an undeclared prefix, so the source's root tag is put back whole."""
    match = _ROOT_TAG_RE.search(serialized)
    declared = re.findall(r'xmlns:([\w-]+)="[^"]*"', original_root_tag)
    extra = "".join(
        f' xmlns:{prefix}="{uri}"'
        for prefix, uri in re.findall(r'xmlns:([\w-]+)="([^"]*)"', match.group(0))
        if prefix not in declared
    )
    return serialized[: match.start()] + original_root_tag[:-1] + extra + ">" + serialized[match.end() :]


def get_run_text(run: ET.Element) -> str:
    return "".join(t.text or "" for t in run.findall(qn("t")))


def set_run_text(run: ET.Element, text: str) -> None:
    """Replace a run's visible text, collapsing to exactly one <w:t>,
    preserving the run's existing <w:rPr> and any non-text children
    (e.g. w:br) are left alone - only w:t elements are touched."""
    existing_t = run.findall(qn("t"))
    for t in existing_t[1:]:
        run.remove(t)
    if existing_t:
        t = existing_t[0]
    else:
        t = ET.SubElement(run, qn("t"))
        # keep w:t ordered after w:rPr if present
        rpr = run.find(qn("rPr"))
        if rpr is not None:
            run.remove(t)
            idx = list(run).index(rpr) + 1
            run.insert(idx, t)
    t.text = text
    if text != text.strip() or text == "":
        t.set(f"{{{XML_NS}}}space", "preserve")
    elif "space" in t.attrib.get(f"{{{XML_NS}}}space", ""):
        pass


def runsafe_replace(paragraph: ET.Element, old_text: str, new_text: str) -> bool:
    """Find `old_text` in the paragraph's concatenated run text and replace
    it with `new_text`, touching only the runs it spans. Returns True if a
    replacement was made, False if old_text was not found (caller decides
    whether that's an error - we never silently no-op on a required field).
    """
    runs = paragraph.findall(qn("r"))
    if not runs:
        return False
    texts = [get_run_text(r) for r in runs]
    full = "".join(texts)
    idx = full.find(old_text)
    if idx == -1:
        return False
    end = idx + len(old_text)

    offsets = []
    pos = 0
    for t in texts:
        offsets.append((pos, pos + len(t)))
        pos += len(t)

    first_run_idx = last_run_idx = None
    for i, (s, e) in enumerate(offsets):
        if s < end and e > idx:
            if first_run_idx is None:
                first_run_idx = i
            last_run_idx = i
    assert first_run_idx is not None and last_run_idx is not None

    prefix = texts[first_run_idx][: idx - offsets[first_run_idx][0]]
    suffix = texts[last_run_idx][end - offsets[last_run_idx][0] :]

    if first_run_idx == last_run_idx:
        set_run_text(runs[first_run_idx], prefix + new_text + suffix)
    else:
        set_run_text(runs[first_run_idx], prefix + new_text)
        if suffix:
            set_run_text(runs[last_run_idx], suffix)
        else:
            # Nothing left of the last covered run - remove it entirely
            # rather than leaving a clutter empty <w:t>, so a token that
            # spans N whole runs collapses cleanly to exactly one run.
            paragraph.remove(runs[last_run_idx])
        for i in range(last_run_idx - 1, first_run_idx, -1):
            paragraph.remove(runs[i])
    return True


def runsafe_replace_required(paragraph: ET.Element, old_text: str, new_text: str, where: str) -> None:
    if not runsafe_replace(paragraph, old_text, new_text):
        raise ValueError(
            f"Expected to find {old_text!r} in paragraph ({where}) but did not. "
            "Template structure has likely changed - do not proceed silently."
        )


@dataclass
class DocxDocument:
    zip_infos: list
    part_bytes: dict  # part name -> raw bytes, all parts except document.xml
    root: ET.Element
    root_tag: str

    @classmethod
    def load(cls, path: str) -> "DocxDocument":
        with zipfile.ZipFile(path, "r") as zf:
            infos = zf.infolist()
            part_bytes = {}
            document_xml = None
            for info in infos:
                data = zf.read(info.filename)
                if info.filename == DOCUMENT_PART:
                    document_xml = data
                else:
                    part_bytes[info.filename] = data
        if document_xml is None:
            raise ValueError(f"{path} has no {DOCUMENT_PART}")
        _register_namespaces_from_bytes(document_xml)
        root = ET.fromstring(document_xml)
        root_tag = _ROOT_TAG_RE.search(document_xml.decode("utf-8")).group(0)
        return cls(zip_infos=infos, part_bytes=part_bytes, root=root, root_tag=root_tag)

    def body(self) -> ET.Element:
        return self.root.find(qn("body"))

    def body_paragraphs(self) -> list:
        """Direct <w:p> children of the body, in document order (P0, P1, ...
        matching the indices used throughout analysis/template_structure.md).
        Paragraphs inside tables are NOT included here - use table_cell()."""
        return [c for c in self.body() if c.tag == qn("p")]

    def tables(self) -> list:
        return [c for c in self.body() if c.tag == qn("tbl")]

    def table_cell_paragraph(self, table_index: int, row: int, col: int) -> ET.Element:
        tbl = self.tables()[table_index]
        tr = tbl.findall(qn("tr"))[row]
        tc = tr.findall(qn("tc"))[col]
        paras = tc.findall(qn("p"))
        return paras[0]

    def save(self, path: str) -> None:
        body = _restore_root_tag(ET.tostring(self.root, encoding="unicode"), self.root_tag)
        xml_bytes = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n' + body).encode("utf-8")
        buf = io.BytesIO()
        with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
            for info in self.zip_infos:
                if info.filename == DOCUMENT_PART:
                    zf.writestr(info, xml_bytes)
                else:
                    zf.writestr(info, self.part_bytes[info.filename])
        with open(path, "wb") as f:
            f.write(buf.getvalue())

    def extract_all_placeholders(self) -> set:
        found = set()
        for p in self.root.iter(qn("p")):
            text = "".join(get_run_text(r) for r in p.findall(qn("r")))
            found.update(re.findall(r"\{\{[A-Z0-9_]+\}\}", text))
        return found
