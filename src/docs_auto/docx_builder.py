from __future__ import annotations

import copy
import io
import os
import tempfile
import zipfile
import zlib
from pathlib import Path

from docx import Document
from docx.document import Document as DocxDocument
from docx.image.exceptions import UnrecognizedImageError
from docx.opc.constants import CONTENT_TYPE as CT
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.opc.exceptions import OpcError
from docx.opc.packuri import PackURI
from docx.opc.part import Part
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.parts.numbering import NumberingPart
from docx.shared import Mm
from lxml import etree

from docs_auto.config import LayoutConfig, MarginsMm, PageSizeMm
from docs_auto.normalizer import normalize_document, normalize_docx
from docs_auto.template import (
    apply_letterhead_header,
    read_pdf_page_size_mm,
    render_letterhead_png,
)

_DOCX_ERRORS = (
    zipfile.BadZipFile,
    OpcError,
    KeyError,
    ValueError,
    etree.XMLSyntaxError,
    zlib.error,
    EOFError,
)


def _save_docx_atomic(doc: DocxDocument, output_path: Path) -> None:
    output_path = Path(output_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(
        dir=str(output_path.parent),
        prefix=".docs_auto_",
        suffix=".docx",
    )
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        doc.save(str(tmp_path))
        os.replace(tmp_path, output_path)
    except BaseException:
        tmp_path.unlink(missing_ok=True)
        raise


def build_pdf_letterhead_docs(
    input_docx: Path,
    content_docx: Path,
    letterhead_docx: Path | None,
    letterhead_pdf: Path,
    config: LayoutConfig,
) -> PageSizeMm:
    """Build normalized content-only DOCX and optional behind-text letterhead DOCX."""
    page_size = read_pdf_page_size_mm(letterhead_pdf)
    normalize_docx(input_docx, content_docx, config, page_size)

    if letterhead_docx is not None:
        png_path = render_letterhead_png(letterhead_pdf)
        lh_doc = Document(str(content_docx))
        apply_letterhead_header(lh_doc, png_path, page_size)
        _save_docx_atomic(lh_doc, letterhead_docx)

    return page_size


def _clone_part_into_package(target_part: Part, reltype: str, dst_package) -> Part:
    """Copy a media or auxiliary part into dst_package with a collision-free partname."""
    if reltype == RT.IMAGE:
        try:
            return dst_package.get_or_add_image_part(io.BytesIO(target_part.blob))
        except UnrecognizedImageError:
            ext = Path(str(target_part.partname)).suffix.lstrip(".") or "bin"
            partname = dst_package.next_partname(f"/word/media/image%d.{ext}")
            return Part(partname, target_part.content_type, target_part.blob, dst_package)

    orig_path = Path(str(target_part.partname))
    ext = orig_path.suffix.lstrip(".") or "bin"
    parent = str(orig_path.parent).rstrip("/")
    template = f"{parent}/imported%d.{ext}"
    partname = dst_package.next_partname(template)
    return Part(partname, target_part.content_type, target_part.blob, dst_package)


def _copy_body_relationships(
    elem,
    src_part,
    dst_part,
    rel_map: dict[str, str],
) -> None:
    """Remap external hyperlinks and embedded media relationships onto dst_part safely."""
    for node in elem.iter():
        for attr_name in (qn("r:id"), qn("r:embed"), qn("r:link")):
            old_rid = node.get(attr_name)
            if not old_rid or old_rid not in src_part.rels:
                continue
            if old_rid not in rel_map:
                rel = src_part.rels[old_rid]
                if rel.is_external:
                    new_rid = dst_part.relate_to(
                        rel._target,
                        rel.reltype,
                        is_external=True,
                    )
                else:
                    cloned_part = _clone_part_into_package(
                        rel.target_part,
                        rel.reltype,
                        dst_part.package,
                    )
                    new_rid = dst_part.relate_to(cloned_part, rel.reltype)
                rel_map[old_rid] = new_rid
            node.set(attr_name, rel_map[old_rid])


def _strip_inline_sect_prs(elem) -> None:
    """Remove paragraph-level <w:sectPr> breaks so template headers/footers stay intact."""
    for ppr in elem.iter(qn("w:pPr")):
        for sect_pr in list(ppr.findall(qn("w:sectPr"))):
            ppr.remove(sect_pr)


def _get_numbering_element(doc_part, *, create: bool = False):
    for rel in doc_part.rels.values():
        if rel.reltype == RT.NUMBERING:
            return rel.target_part.element
    if not create:
        return None
    numbering_xml = OxmlElement("w:numbering")
    num_part = NumberingPart(
        PackURI("/word/numbering.xml"),
        CT.WML_NUMBERING,
        numbering_xml,
        doc_part.package,
    )
    doc_part.relate_to(num_part, RT.NUMBERING)
    return num_part.element


def _copy_and_remap_numbering(
    elem,
    src_part,
    dst_part,
    num_id_map: dict[str, str],
) -> None:
    """Import referenced list numbering definitions from src_part into dst_part."""
    num_id_nodes = list(elem.iter(qn("w:numId")))
    if not num_id_nodes:
        return

    src_num_el = _get_numbering_element(src_part, create=False)
    if src_num_el is None:
        return

    dst_num_el = _get_numbering_element(dst_part, create=True)

    existing_abs_ids = {
        int(el.get(qn("w:abstractNumId")))
        for el in dst_num_el.findall(qn("w:abstractNum"))
        if el.get(qn("w:abstractNumId"), "").isdigit()
    }
    existing_num_ids = {
        int(el.get(qn("w:numId")))
        for el in dst_num_el.findall(qn("w:num"))
        if el.get(qn("w:numId"), "").isdigit()
    }
    next_abs_id = max(existing_abs_ids, default=-1) + 1
    next_num_id = max(existing_num_ids, default=0) + 1

    src_nums = {
        el.get(qn("w:numId")): el
        for el in src_num_el.findall(qn("w:num"))
        if el.get(qn("w:numId")) is not None
    }
    src_abs = {
        el.get(qn("w:abstractNumId")): el
        for el in src_num_el.findall(qn("w:abstractNum"))
        if el.get(qn("w:abstractNumId")) is not None
    }

    for node in num_id_nodes:
        old_val = node.get(qn("w:val"))
        if not old_val or old_val == "0":
            continue
        if old_val not in num_id_map:
            src_num = src_nums.get(old_val)
            if src_num is None:
                continue
            cloned_num = copy.deepcopy(src_num)
            abs_ref = cloned_num.find(qn("w:abstractNumId"))
            if abs_ref is not None:
                old_abs_val = abs_ref.get(qn("w:val"))
                src_abs_el = src_abs.get(old_abs_val) if old_abs_val is not None else None
                if src_abs_el is not None:
                    cloned_abs = copy.deepcopy(src_abs_el)
                    new_abs_val = str(next_abs_id)
                    next_abs_id += 1
                    cloned_abs.set(qn("w:abstractNumId"), new_abs_val)
                    abs_ref.set(qn("w:val"), new_abs_val)
                    # ECMA-376 requires all <w:abstractNum> elements before <w:num>
                    first_num = dst_num_el.find(qn("w:num"))
                    if first_num is not None:
                        first_num.addprevious(cloned_abs)
                    else:
                        dst_num_el.append(cloned_abs)
            new_num_val = str(next_num_id)
            next_num_id += 1
            cloned_num.set(qn("w:numId"), new_num_val)
            dst_num_el.append(cloned_num)
            num_id_map[old_val] = new_num_val
        node.set(qn("w:val"), num_id_map[old_val])


def build_from_docx_template(
    input_docx: Path,
    output_docx: Path,
    template_docx: Path,
    config: LayoutConfig,
) -> None:
    """Populate a custom letterhead DOCX template with normalized input body content."""
    input_docx = Path(input_docx)
    template_docx = Path(template_docx)
    if not input_docx.is_file():
        raise FileNotFoundError(f"Input DOCX not found: {input_docx}")
    if not template_docx.is_file():
        raise FileNotFoundError(f"Template DOCX not found: {template_docx}")

    try:
        tpl_doc = Document(str(template_docx))
    except _DOCX_ERRORS as exc:
        raise ValueError(f"Invalid template DOCX file: {template_docx}") from exc

    try:
        src_doc = Document(str(input_docx))
    except _DOCX_ERRORS as exc:
        raise ValueError(f"Invalid DOCX file: {input_docx}") from exc

    tpl_sec = tpl_doc.sections[0]
    page_size = PageSizeMm(
        width=tpl_sec.page_width.mm if tpl_sec.page_width else 210.0,
        height=tpl_sec.page_height.mm if tpl_sec.page_height else 297.0,
    )
    if config.margins_explicit:
        effective_margins = config.margins
        page_size.validate_margins(effective_margins)
        for sec in tpl_doc.sections:
            sec.top_margin = Mm(effective_margins.top)
            sec.bottom_margin = Mm(effective_margins.bottom)
            sec.left_margin = Mm(effective_margins.left)
            sec.right_margin = Mm(effective_margins.right)
    else:
        effective_margins = MarginsMm(
            top=tpl_sec.top_margin.mm if tpl_sec.top_margin else config.margins.top,
            bottom=tpl_sec.bottom_margin.mm if tpl_sec.bottom_margin else config.margins.bottom,
            left=tpl_sec.left_margin.mm if tpl_sec.left_margin else config.margins.left,
            right=tpl_sec.right_margin.mm if tpl_sec.right_margin else config.margins.right,
        )

    effective_cfg = LayoutConfig(
        margins=effective_margins,
        font_name=config.font_name,
        font_size_pt=config.font_size_pt,
        text_color_hex=config.text_color_hex,
        line_spacing=config.line_spacing,
        mode=config.mode,
        margins_explicit=config.margins_explicit,
    )
    normalize_document(src_doc, effective_cfg, page_size)

    tpl_body = tpl_doc.element.body
    sect_pr = tpl_body.find(qn("w:sectPr"))
    for child in list(tpl_body):
        if child.tag != qn("w:sectPr"):
            tpl_body.remove(child)

    rel_map: dict[str, str] = {}
    num_id_map: dict[str, str] = {}
    for child in list(src_doc.element.body):
        if child.tag == qn("w:sectPr"):
            continue
        cloned = copy.deepcopy(child)
        _strip_inline_sect_prs(cloned)
        _copy_body_relationships(cloned, src_doc.part, tpl_doc.part, rel_map)
        _copy_and_remap_numbering(cloned, src_doc.part, tpl_doc.part, num_id_map)
        if sect_pr is not None:
            sect_pr.addprevious(cloned)
        else:
            tpl_body.append(cloned)

    _save_docx_atomic(tpl_doc, output_docx)
