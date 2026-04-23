#!/usr/bin/env python3
"""
Assemblage éditorial CCQ — V5.1 Premium

Objectif
--------
Assembler automatiquement le livre CCQ à partir de deux sources :
- une archive/dossier V2 avec la base historique
- une archive/dossier V3 avec les chapitres réduits pour l'édition A5

Cette V5.1 ajoute par rapport à la V5 :
- un sommaire "chapitres seuls" par défaut
- une normalisation plus forte des ouvertures de chapitres
- une suppression des blocs de métadonnées parasites en tête de chapitre
  (titre du livre, sous-titre, version, auteur, doublons d'ouverture)
- une harmonisation plus nette des styles internes dans le document final
- un mode optionnel pour réafficher le vrai titre de chaque chapitre dans le corps

Dépendances
-----------
pip install python-docx docxcompose lxml
"""

from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
import tempfile
import uuid
import zipfile
from dataclasses import dataclass, replace
from pathlib import Path
from typing import Any, Iterable

from docx import Document
from docx.enum.section import WD_SECTION_START
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt
from docx.text.paragraph import Paragraph

try:
    from docxcompose.composer import Composer
except ImportError as exc:  # pragma: no cover
    Composer = None
    DOCXCOMPOSE_IMPORT_ERROR = exc
else:
    DOCXCOMPOSE_IMPORT_ERROR = None

try:
    from lxml import etree
except ImportError as exc:  # pragma: no cover
    etree = None
    LXML_IMPORT_ERROR = exc
else:
    LXML_IMPORT_ERROR = None

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W_NS}

ALIGNMENTS = {
    "left": WD_ALIGN_PARAGRAPH.LEFT,
    "center": WD_ALIGN_PARAGRAPH.CENTER,
    "right": WD_ALIGN_PARAGRAPH.RIGHT,
}

IGNORED_PREFIXES = ("~$",)
FRONT_ORDER = [
    "front/00-couverture-a4.docx",
    "front/01-page-de-titre.docx",
    "front/02-mentions-legales.docx",
    "front/03-dedicace.docx",
    "front/04-remerciements.docx",
    "front/05-avant-propos.docx",
    "front/06-preface.docx",
]
BACK_ORDER = [
    "back/Annexe-Principes-Physique-Quantique-CCQ.docx",
    "back/Annexe-Experiences-Fondatrices-Physique-Quantique-CCQ.docx",
    "back/Annexe-Interpretations-Physique-Quantique-CCQ.docx",
    "back/Annexe-Limites-Abus-Faux-Usages-Quantique-CCQ.docx",
    "back/Bibliographie-CCQ.docx",
    "back/Glossaire-CCQ.docx",
]

GENERIC_SECTION_TITLES = {
    "ouverture du chapitre",
    "chapô",
    "chapo",
    "chapô du chapitre",
    "enjeu, question centrale et promesse",
    "introduction du chapitre",
    "version v3 optimisée pour édition imprimée",
    "version v3 – optimisation éditoriale pour édition imprimée",
    "version v3 - optimisation éditoriale pour édition imprimée",
    "placer le temps au centre",
    "entrer dans le chapitre",
    "entrer dans le cœur de la quantique",
}

TITLE_STYLE_HINTS = {
    "title",
    "subtitle",
    "ccq title",
    "ccq subtitle",
    "subtlecenter",
    "booksubtitle",
    "bookline",
    "chapterno",
    "chapterhero",
    "chaptertitle",
    "ap title",
    "ap subtitle",
}

HEADING_STYLE_HINTS = {
    "heading 1",
    "heading 2",
    "heading 3",
    "ccq heading1",
    "ccq heading2",
    "ccq heading 1",
    "ccq heading 2",
    "customheading1",
    "customheading2",
    "ccqh1",
    "ccqh2",
    "sectionband",
    "chapthero",
}

STYLE_MAP = {
    "ccq title": "Title",
    "ccq subtitle": "Subtitle",
    "subtlecenter": "Subtitle",
    "chaptertitle": "Title",
    "chapterhero": "Title",
    "chapterno": "Title",
    "booksubtitle": "Subtitle",
    "bookline": "Subtitle",
    "ccq heading1": "Heading 1",
    "ccq heading 1": "Heading 1",
    "customheading1": "Heading 1",
    "ccqh1": "Heading 1",
    "sectionband": "Heading 1",
    "ccq heading2": "Heading 2",
    "ccq heading 2": "Heading 2",
    "customheading2": "Heading 2",
    "ccqh2": "Heading 2",
}


class BuildConfigError(RuntimeError):
    pass


class MarkerNotFoundError(RuntimeError):
    pass


@dataclass
class ChapterInfo:
    code: str
    source_path: Path
    chapter_label: str
    title: str
    key_sections: list[str]
    word_count: int


@dataclass
class SourceSelection:
    front_docs: list[Path]
    body_docs: list[ChapterInfo]
    back_docs: list[Path]


def require_dependencies() -> None:
    missing = []
    if Composer is None:
        missing.append(f"docxcompose ({DOCXCOMPOSE_IMPORT_ERROR})")
    if etree is None:
        missing.append(f"lxml ({LXML_IMPORT_ERROR})")
    if missing:
        joined = "\n- ".join(missing)
        raise SystemExit(
            "Dépendances manquantes. Installez-les dans votre terminal VS Code :\n\n"
            "pip install python-docx docxcompose lxml\n\n"
            f"Détails :\n- {joined}"
        )


def is_valid_docx(path: Path) -> bool:
    return path.is_file() and path.suffix.lower() == ".docx" and not path.name.startswith(IGNORED_PREFIXES)


def extract_source(path: Path, name: str, work_dir: Path) -> Path:
    if path.is_dir():
        return path.resolve()
    if path.suffix.lower() != ".zip":
        raise BuildConfigError(f"La source {name} doit être un dossier ou un fichier .zip : {path}")
    target = work_dir / f"src_{name}"
    target.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(path, "r") as zf:
        zf.extractall(target)
    return target.resolve()


def resolve_existing_path(relative_path: str, preferred_roots: Iterable[Path]) -> Path | None:
    for root in preferred_roots:
        candidate = root / relative_path
        if is_valid_docx(candidate):
            return candidate.resolve()
    return None


def body_file_mapping() -> list[tuple[str, str, str, str]]:
    mapping: list[tuple[str, str, str, str]] = []
    mapping.append(("CH00", "CCQ-CH00-V3.docx", "CCQ-introduction-V2.docx", "Introduction générale"))
    for idx in range(1, 20):
        code = f"CH{idx:02d}"
        mapping.append((code, f"CCQ-{code}-V3.docx", f"CCQ-{code}-V2.docx", f"Chapitre {idx}"))
    mapping.append(("CH20", "CCQ-CH20-V3.docx", "CCQ-Conclusion-V2.docx", "Conclusion générale"))
    return mapping


def non_empty_paragraphs(doc: Document) -> list[Any]:
    return [p for p in doc.paragraphs if p.text and p.text.strip()]


def paragraph_style_name(paragraph) -> str:
    try:
        return str(paragraph.style.name).strip()
    except Exception:
        return ""


def clean_heading_text(text: str) -> str:
    text = re.sub(r"\s+", " ", text or "").strip()
    text = re.sub(r"^CHAPITRE\s+\d+\s*[—–:-]?\s*", "", text, flags=re.IGNORECASE)
    text = re.sub(r"^Chapitre\s+\d+\s*[—–:-]?\s*", "", text, flags=re.IGNORECASE)
    text = re.sub(r"^Chapitre\s+0+\s*[—–:-]?\s*", "", text, flags=re.IGNORECASE)
    text = re.sub(r"^\d+(?:\.\d+)*\.?\s+", "", text)
    text = re.sub(r"^\d+\s*[—–:-]\s*", "", text)
    return text.strip(" -—–:\t")


def chapter_number_from_code(code: str) -> int | None:
    if code in {"CH00", "CH20"}:
        return None
    return int(code[-2:])


def is_forbidden_chapter_title(text: str) -> bool:
    normalized = clean_heading_text(text).strip().lower()
    compact = re.sub(r"\s+", " ", normalized)
    if not normalized:
        return True
    if compact in {
        "physique quantique, champ d’information et devenir collectif de l’humanité",
        "physique quantique, champ d'information et devenir collectif de l'humanité",
        "mr abderrahman el hisse",
        "m. abderrahman el hisse",
        "—",
    }:
        return True
    if "version v3" in compact or "optimisation editoriale" in compact or "optimisée pour édition imprimée" in compact or "texte optimisé" in compact:
        return True
    if compact in GENERIC_SECTION_TITLES:
        return True
    return False


def is_generic_title(text: str) -> bool:
    normalized = clean_heading_text(text).strip().lower()
    compact = re.sub(r"\s+", " ", normalized)
    if not normalized:
        return True
    if normalized in GENERIC_SECTION_TITLES:
        return True
    if compact in {
        "conscience collective quantique",
        "physique quantique, champ d’information et devenir collectif de l’humanité",
        "physique quantique, champ d'information et devenir collectif de l'humanité",
        "mr abderrahman el hisse",
        "m. abderrahman el hisse",
        "—",
    }:
        return True
    if "version v3" in compact or "optimisation editoriale" in compact or "optimisée pour édition imprimée" in compact or "texte optimisé" in compact:
        return True
    if "dossier pro" in compact:
        return True
    return False


def iter_candidate_titles(doc: Document) -> list[str]:
    titles: list[str] = []
    paras = non_empty_paragraphs(doc)[:18]
    for p in paras:
        style_name = paragraph_style_name(p).lower()
        text = p.text.strip()
        if not text:
            continue
        if style_name in TITLE_STYLE_HINTS or style_name in HEADING_STYLE_HINTS or style_name == "normal":
            titles.append(text)
    return titles


def extract_chapter_title(doc_path: Path, fallback_title: str) -> str:
    doc = Document(str(doc_path))
    candidates = iter_candidate_titles(doc)

    for idx, raw in enumerate(candidates[:-1]):
        if re.fullmatch(r"chapitre\s+\d+", raw.strip(), flags=re.IGNORECASE):
            nxt = clean_heading_text(candidates[idx + 1])
            if nxt and not is_forbidden_chapter_title(nxt):
                return nxt

    paras = non_empty_paragraphs(doc)[:24]
    strong_title_styles = {"chapterhero", "chaptertitle", "title", "ccq heading1", "ccq heading 1", "chapterno"}
    for p in paras:
        style_name = paragraph_style_name(p).lower()
        cleaned = clean_heading_text(p.text.strip())
        if style_name in strong_title_styles and cleaned and not is_forbidden_chapter_title(cleaned):
            if re.fullmatch(r"chapitre\s+\d+", p.text.strip(), flags=re.IGNORECASE):
                continue
            return cleaned

    for p in paras[:8]:
        cleaned = clean_heading_text(p.text.strip())
        if not cleaned or is_forbidden_chapter_title(cleaned):
            continue
        if any(token in cleaned.lower() for token in ("introduction générale", "conclusion générale")):
            return cleaned
        if len(cleaned) <= 90 and not cleaned.endswith('.'):
            return cleaned

    for raw in candidates:
        cleaned = clean_heading_text(raw)
        if cleaned and not is_generic_title(cleaned):
            return cleaned

    if "introduction" in fallback_title.lower():
        return "Introduction générale"
    if "conclusion" in fallback_title.lower():
        return "Conclusion générale"
    return fallback_title


def extract_key_sections(doc_path: Path, chapter_title: str, limit: int = 3) -> list[str]:
    doc = Document(str(doc_path))
    sections: list[str] = []

    def maybe_add(text: str) -> None:
        cleaned = clean_heading_text(text)
        normalized = cleaned.lower()
        if not cleaned or is_generic_title(cleaned):
            return
        if normalized == chapter_title.lower():
            return
        if normalized in {s.lower() for s in sections}:
            return
        sections.append(cleaned)

    top_level = {"heading 1", "ccq heading1", "ccq heading 1", "customheading1", "ccqh1", "sectionband"}
    second_level = {"heading 2", "ccq heading2", "ccq heading 2", "customheading2", "ccqh2"}

    for allowed in (top_level, second_level):
        for p in non_empty_paragraphs(doc):
            style_name = paragraph_style_name(p).lower()
            text = p.text.strip()
            if style_name in allowed:
                maybe_add(text)
                if len(sections) >= limit:
                    return sections[:limit]

    if len(sections) < limit:
        for p in non_empty_paragraphs(doc):
            style_name = paragraph_style_name(p).lower()
            text = p.text.strip()
            if style_name == "normal" and len(text) < 90 and re.match(r"^\d+(?:\.\d+)*", text):
                maybe_add(text)
                if len(sections) >= limit:
                    break

    return sections[:limit]


def count_words(doc_path: Path) -> int:
    doc = Document(str(doc_path))
    full_text = "\n".join(p.text for p in doc.paragraphs)
    return len(re.findall(r"\b\w+\b", full_text, flags=re.UNICODE))


def discover_sources(v2_root: Path, v3_root: Path, key_sections_per_chapter: int) -> SourceSelection:
    front_docs: list[Path] = []
    for rel in FRONT_ORDER:
        hit = resolve_existing_path(rel, [v3_root, v2_root])
        if hit:
            front_docs.append(hit)

    body_docs: list[ChapterInfo] = []
    for code, v3_name, v2_name, fallback_title in body_file_mapping():
        source_path = resolve_existing_path(v3_name, [v3_root])
        if source_path is None:
            source_path = resolve_existing_path(v2_name, [v2_root])
        if source_path is None:
            raise BuildConfigError(f"Chapitre manquant pour {code} : aucun fichier trouvé en V3 ou V2.")
        title = extract_chapter_title(source_path, fallback_title=fallback_title)
        if code == "CH00":
            chapter_label = "Introduction générale"
        elif code == "CH20":
            chapter_label = "Conclusion générale"
        else:
            chapter_label = f"Chapitre {int(code[-2:])}"
        key_sections = extract_key_sections(source_path, chapter_title=title, limit=key_sections_per_chapter)
        body_docs.append(
            ChapterInfo(
                code=code,
                source_path=source_path,
                chapter_label=chapter_label,
                title=title,
                key_sections=key_sections,
                word_count=count_words(source_path),
            )
        )

    back_docs: list[Path] = []
    for rel in BACK_ORDER:
        hit = resolve_existing_path(rel, [v3_root, v2_root])
        if hit:
            back_docs.append(hit)

    return SourceSelection(front_docs=front_docs, body_docs=body_docs, back_docs=back_docs)


def add_page_break(paragraph) -> None:
    run = paragraph.add_run()
    br = OxmlElement("w:br")
    br.set(qn("w:type"), "page")
    run._r.append(br)


def create_page_break_docx(output_path: Path) -> Path:
    doc = Document()
    p = doc.add_paragraph("")
    add_page_break(p)
    doc.save(output_path)
    return output_path


def create_blank_pages_docx(output_path: Path, pages: int) -> Path:
    doc = Document()
    doc.add_paragraph("")
    for _ in range(max(0, pages - 1)):
        add_page_break(doc.add_paragraph(""))
    doc.save(output_path)
    return output_path


def add_book_style(doc: Document) -> None:
    section = doc.sections[0]
    section.page_width = Inches(5.83)
    section.page_height = Inches(8.27)
    section.top_margin = Inches(0.75)
    section.bottom_margin = Inches(0.75)
    section.left_margin = Inches(0.72)
    section.right_margin = Inches(0.72)


def style_exists(doc: Document, style_name: str) -> bool:
    try:
        doc.styles[style_name]
        return True
    except Exception:
        return False


def set_paragraph_style_safe(doc: Document, paragraph, preferred_style: str, fallback: str | None = None) -> None:
    for candidate in [preferred_style, fallback]:
        if candidate and style_exists(doc, candidate):
            paragraph.style = doc.styles[candidate]
            return


def remove_paragraph(paragraph) -> None:
    element = paragraph._element
    parent = element.getparent()
    if parent is not None:
        parent.remove(element)


def prepend_paragraph(doc: Document, text: str, style_name: str | None = None, alignment: int | None = None) -> Paragraph:
    if doc.paragraphs:
        first_para = doc.paragraphs[0]
        new_p = OxmlElement("w:p")
        first_para._p.addprevious(new_p)
        paragraph = Paragraph(new_p, first_para._parent)
    else:
        paragraph = doc.add_paragraph()
    if style_name and style_exists(doc, style_name):
        paragraph.style = doc.styles[style_name]
    if alignment is not None:
        paragraph.alignment = alignment
    if text:
        paragraph.add_run(text)
    return paragraph


def is_book_title_line(text: str) -> bool:
    compact = re.sub(r"\s+", " ", (text or "").strip().lower())
    return compact in {
        "conscience collective quantique",
        "physique quantique, champ d’information et devenir collectif de l’humanité",
        "physique quantique, champ d'information et devenir collectif de l'humanité",
    }


def is_version_line(text: str) -> bool:
    compact = re.sub(r"\s+", " ", (text or "").strip().lower())
    return "version v3" in compact or "édition imprimée" in compact or "optimisation éditoriale" in compact


def is_author_line(text: str) -> bool:
    compact = re.sub(r"\s+", " ", (text or "").strip().lower())
    return compact in {"mr abderrahman el hisse", "m. abderrahman el hisse", "abderrahman el hisse"}


def is_chapter_meta_line(text: str, chapter: ChapterInfo) -> bool:
    raw = re.sub(r"\s+", " ", (text or "").strip())
    compact = raw.lower()
    title_compact = re.sub(r"\s+", " ", chapter.title.strip().lower())
    if not raw:
        return False
    if is_book_title_line(raw) or is_version_line(raw) or is_author_line(raw):
        return True

    num = chapter_number_from_code(chapter.code)
    if chapter.code == "CH00":
        if "introduction générale" in compact and ("chapitre 00" in compact or compact == "introduction générale"):
            return True
        if compact == title_compact:
            return True
    elif chapter.code == "CH20":
        if compact == "conclusion générale" or ("conclusion générale" in compact and "chapitre 20" in compact):
            return True
        if re.fullmatch(r"chapitre\s+20", compact):
            return True
        if compact == title_compact:
            return True
    else:
        if re.fullmatch(rf"chapitre\s+{num}", compact, flags=re.IGNORECASE):
            return True
        if re.fullmatch(rf"chapitre\s+0*{num}\s*[—–:-].+", raw, flags=re.IGNORECASE):
            return True
        if compact == title_compact:
            return True

    return False


def looks_like_generic_heading_text(text: str) -> bool:
    cleaned = clean_heading_text(text)
    if not cleaned:
        return False
    compact = re.sub(r"\s+", " ", cleaned.strip().lower())
    return compact in GENERIC_SECTION_TITLES


def is_exact_version_banner(text: str) -> bool:
    compact = re.sub(r"\s+", " ", (text or "").strip().lower())
    return compact in {
        "version v3 optimisée pour édition imprimée",
        "version v3 – optimisation éditoriale pour édition imprimée",
        "version v3 - optimisation éditoriale pour édition imprimée",
    }


def remove_generic_headings_and_banners(doc: Document, chapter: ChapterInfo) -> None:
    to_remove: list[Any] = []
    for p in list(doc.paragraphs):
        raw = p.text.strip()
        if not raw:
            continue
        cleaned = clean_heading_text(raw)
        compact = re.sub(r"\s+", " ", cleaned.strip().lower())
        if looks_like_generic_heading_text(raw):
            to_remove.append(p)
            continue
        if is_exact_version_banner(raw):
            to_remove.append(p)
            continue
        if compact == re.sub(r"\s+", " ", chapter.chapter_label.strip().lower()) or compact == re.sub(r"\s+", " ", chapter.title.strip().lower()):
            # retire les doublons résiduels après réinjection du bloc standardisé
            if paragraph_style_name(p).lower() in {"title", "subtitle", "heading 1", "heading 2", "ccq title", "ccq subtitle", "ccq heading1", "ccq heading 1"}:
                to_remove.append(p)
                continue
    for p in to_remove:
        remove_paragraph(p)


def trim_empty_paragraphs(doc: Document) -> None:
    paragraphs = list(doc.paragraphs)
    previous_kept_empty = False
    for p in paragraphs:
        txt = p.text.strip()
        style_name = paragraph_style_name(p).lower()
        if txt:
            previous_kept_empty = False
            continue
        # Tous les blancs dans le corps sont supprimés. La respiration est gérée par les styles.
        remove_paragraph(p)
        previous_kept_empty = False


def compact_chapter_layout(doc: Document) -> None:
    for p in doc.paragraphs:
        style_name = paragraph_style_name(p).lower()
        txt = p.text.strip()
        fmt = p.paragraph_format
        if style_name == "title":
            fmt.keep_with_next = True
            fmt.page_break_before = False
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(4)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif style_name == "subtitle":
            fmt.keep_with_next = True
            fmt.page_break_before = False
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(8)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif style_name == "heading 1":
            fmt.keep_with_next = True
            fmt.page_break_before = False
            fmt.space_before = Pt(8)
            fmt.space_after = Pt(2)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        elif style_name == "heading 2":
            fmt.keep_with_next = True
            fmt.space_before = Pt(6)
            fmt.space_after = Pt(1)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        elif style_name == "heading 3":
            fmt.keep_with_next = True
            fmt.space_before = Pt(4)
            fmt.space_after = Pt(1)
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        elif style_name == "normal" and txt:
            fmt.space_before = Pt(0)
            fmt.space_after = Pt(3)
            fmt.keep_with_next = False
            if p.alignment is None:
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY


def harmonize_source_paragraph_styles(doc: Document) -> None:
    for p in doc.paragraphs:
        style_name = paragraph_style_name(p).lower()
        target = STYLE_MAP.get(style_name)
        if target and style_exists(doc, target):
            p.style = doc.styles[target]


def strip_leading_metadata(doc: Document, chapter: ChapterInfo) -> None:
    removable: list[Any] = []
    non_empty_seen = 0
    for p in list(doc.paragraphs):
        txt = p.text.strip()
        if not txt:
            if non_empty_seen == 0:
                removable.append(p)
                continue
            continue
        non_empty_seen += 1
        if non_empty_seen > 14:
            break
        if is_chapter_meta_line(txt, chapter):
            removable.append(p)
            continue
        break
    for p in removable:
        remove_paragraph(p)


def insert_standardized_opener(doc: Document, chapter: ChapterInfo, body_chapter_heading: str) -> None:
    items: list[tuple[str, str, int | None]] = []
    items.append((chapter.chapter_label, "Title", WD_ALIGN_PARAGRAPH.CENTER))
    if chapter.code not in {"CH00", "CH20"} and body_chapter_heading == "chapter-and-title":
        items.append((chapter.title, "Subtitle", WD_ALIGN_PARAGRAPH.CENTER))
    elif chapter.code in {"CH00", "CH20"}:
        # introduction et conclusion gardent une entrée simple et nette
        pass

    for text, style_name, alignment in reversed(items):
        prepend_paragraph(doc, text, style_name=style_name, alignment=alignment)


def preprocess_body_doc(source_docx: Path, chapter: ChapterInfo, output_docx: Path, body_chapter_heading: str) -> Path:
    doc = Document(str(source_docx))
    harmonize_source_paragraph_styles(doc)
    strip_leading_metadata(doc, chapter)
    remove_generic_headings_and_banners(doc, chapter)
    trim_empty_paragraphs(doc)
    insert_standardized_opener(doc, chapter, body_chapter_heading=body_chapter_heading)
    compact_chapter_layout(doc)
    trim_empty_paragraphs(doc)
    doc.save(str(output_docx))
    return output_docx


def prepare_premium_body_docs(selection: SourceSelection, work_dir: Path, body_chapter_heading: str) -> SourceSelection:
    prepared_body: list[ChapterInfo] = []
    out_dir = work_dir / "premium_body"
    out_dir.mkdir(parents=True, exist_ok=True)
    for chapter in selection.body_docs:
        out_path = out_dir / f"{chapter.code}_premium.docx"
        preprocess_body_doc(chapter.source_path, chapter, out_path, body_chapter_heading=body_chapter_heading)
        prepared_body.append(replace(chapter, source_path=out_path))
    return SourceSelection(front_docs=selection.front_docs, body_docs=prepared_body, back_docs=selection.back_docs)


def set_update_fields_on_open(docx_path: Path) -> None:
    tmp_dir = Path(tempfile.mkdtemp(prefix="book_builder_patch_"))
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            zf.extractall(tmp_dir)

        settings_path = tmp_dir / "word" / "settings.xml"
        settings_path.parent.mkdir(parents=True, exist_ok=True)

        parser = etree.XMLParser(remove_blank_text=False)
        if settings_path.exists():
            tree = etree.parse(str(settings_path), parser)
            root = tree.getroot()
        else:
            root = etree.Element(f"{{{W_NS}}}settings", nsmap={"w": W_NS})
            tree = etree.ElementTree(root)

        update_fields = root.find("w:updateFields", namespaces=NS)
        if update_fields is None:
            update_fields = etree.Element(f"{{{W_NS}}}updateFields")
            root.insert(0, update_fields)
        update_fields.set(f"{{{W_NS}}}val", "true")

        tree.write(str(settings_path), xml_declaration=True, encoding="UTF-8", standalone="yes")

        with zipfile.ZipFile(docx_path, "w", compression=zipfile.ZIP_DEFLATED) as out_zip:
            for file_path in tmp_dir.rglob("*"):
                if file_path.is_file():
                    out_zip.write(file_path, file_path.relative_to(tmp_dir).as_posix())
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def iter_body_children(root):
    body = root.find(f"{{{W_NS}}}body")
    if body is None:
        raise MarkerNotFoundError("Corps du document introuvable dans document.xml")
    return list(body), body


def ordered_section_properties(root) -> list[Any]:
    children, _ = iter_body_children(root)
    sections = []
    for child in children:
        if child.tag == f"{{{W_NS}}}p":
            sect = child.find("w:pPr/w:sectPr", namespaces=NS)
            if sect is not None:
                sections.append(sect)
        elif child.tag == f"{{{W_NS}}}sectPr":
            sections.append(child)
    return sections


def find_boundary_section_index(root, marker_text: str) -> int:
    children, _ = iter_body_children(root)
    current_section_index = -1
    marker_seen = False

    for child in children:
        if child.tag == f"{{{W_NS}}}p":
            texts = child.xpath(".//w:t/text()", namespaces=NS)
            full_text = "".join(texts)
            if marker_text in full_text:
                marker_seen = True

            sect = child.find("w:pPr/w:sectPr", namespaces=NS)
            if sect is not None:
                current_section_index += 1
                if marker_seen:
                    return current_section_index
        elif child.tag == f"{{{W_NS}}}sectPr":
            current_section_index += 1
            if marker_seen:
                return current_section_index

    raise MarkerNotFoundError(f"Marqueur interne introuvable ou sans rupture de section associée : {marker_text}")


def remove_marker_paragraphs(root, marker_values: list[str]) -> None:
    children, body = iter_body_children(root)
    to_remove = []
    for child in children:
        if child.tag != f"{{{W_NS}}}p":
            continue
        texts = child.xpath(".//w:t/text()", namespaces=NS)
        full_text = "".join(texts)
        if any(marker in full_text for marker in marker_values):
            to_remove.append(child)
    for p in to_remove:
        body.remove(p)


def ensure_pg_num_type(sect_pr):
    pg_num_type = sect_pr.find("w:pgNumType", namespaces=NS)
    if pg_num_type is None:
        pg_num_type = etree.Element(f"{{{W_NS}}}pgNumType")
        insert_at = 0
        for idx, child in enumerate(list(sect_pr)):
            if child.tag in {f"{{{W_NS}}}headerReference", f"{{{W_NS}}}footerReference"}:
                insert_at = idx + 1
            else:
                break
        sect_pr.insert(insert_at, pg_num_type)
    return pg_num_type


def set_section_page_number_format(sect_pr, fmt: str | None, start: int | None) -> None:
    if fmt is None and start is None:
        pg = sect_pr.find("w:pgNumType", namespaces=NS)
        if pg is not None:
            sect_pr.remove(pg)
        return

    pg = ensure_pg_num_type(sect_pr)
    if fmt is not None:
        pg.set(f"{{{W_NS}}}fmt", fmt)
    if start is None:
        pg.attrib.pop(f"{{{W_NS}}}start", None)
    else:
        pg.set(f"{{{W_NS}}}start", str(start))


def patch_pagination_xml(docx_path: Path, markers: dict[str, str]) -> dict[str, Any]:
    tmp_dir = Path(tempfile.mkdtemp(prefix="book_builder_pagv5_"))
    try:
        with zipfile.ZipFile(docx_path, "r") as zf:
            zf.extractall(tmp_dir)

        document_xml = tmp_dir / "word" / "document.xml"
        parser = etree.XMLParser(remove_blank_text=False)
        tree = etree.parse(str(document_xml), parser)
        root = tree.getroot()

        sections = ordered_section_properties(root)
        if not sections:
            raise MarkerNotFoundError("Aucune section détectée dans le document final.")

        front_boundary_idx = find_boundary_section_index(root, markers["front_start"])
        body_boundary_idx = find_boundary_section_index(root, markers["body_start"])
        if front_boundary_idx >= body_boundary_idx:
            raise MarkerNotFoundError("Le marqueur des liminaires doit apparaître avant celui du corps.")

        prefront_range = range(0, front_boundary_idx + 1)
        front_range = range(front_boundary_idx + 1, body_boundary_idx + 1)
        body_range = range(body_boundary_idx + 1, len(sections))

        if len(front_range) == 0 or len(body_range) == 0:
            raise MarkerNotFoundError("Les zones liminaires/corps n'ont pas pu être détectées correctement.")

        for idx, sect in enumerate(sections):
            if idx in prefront_range:
                set_section_page_number_format(sect, None, None)
            elif idx in front_range:
                set_section_page_number_format(sect, "lowerRoman", 1 if idx == front_range.start else None)
            elif idx in body_range:
                set_section_page_number_format(sect, "decimal", 1 if idx == body_range.start else None)

        remove_marker_paragraphs(root, list(markers.values()))
        tree.write(str(document_xml), xml_declaration=True, encoding="UTF-8", standalone="yes")

        with zipfile.ZipFile(docx_path, "w", compression=zipfile.ZIP_DEFLATED) as out_zip:
            for file_path in tmp_dir.rglob("*"):
                if file_path.is_file():
                    out_zip.write(file_path, file_path.relative_to(tmp_dir).as_posix())

        return {
            "prefront_range": (prefront_range.start, prefront_range.stop),
            "front_range": (front_range.start, front_range.stop),
            "body_range": (body_range.start, body_range.stop),
        }
    finally:
        shutil.rmtree(tmp_dir, ignore_errors=True)


def add_page_number_field(paragraph) -> None:
    run = paragraph.add_run()
    fld_begin = OxmlElement("w:fldChar")
    fld_begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = r" PAGE \\* MERGEFORMAT "
    fld_sep = OxmlElement("w:fldChar")
    fld_sep.set(qn("w:fldCharType"), "separate")
    text = OxmlElement("w:t")
    text.text = "1"
    fld_end = OxmlElement("w:fldChar")
    fld_end.set(qn("w:fldCharType"), "end")
    run._r.append(fld_begin)
    run._r.append(instr)
    run._r.append(fld_sep)
    run._r.append(text)
    run._r.append(fld_end)


def clear_footer(section) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False
    for paragraph in list(footer.paragraphs):
        p_el = paragraph._element
        parent = p_el.getparent()
        if parent is not None:
            parent.remove(p_el)


def reset_footer_with_page_number(section, alignment: str = "center") -> None:
    clear_footer(section)
    paragraph = section.footer.add_paragraph()
    paragraph.alignment = ALIGNMENTS.get(alignment, WD_ALIGN_PARAGRAPH.CENTER)
    add_page_number_field(paragraph)


def apply_page_number_visibility(docx_path: Path, ranges: dict[str, Any], footer_alignment: str) -> None:
    doc = Document(str(docx_path))
    pre_start, pre_stop = ranges.get("prefront_range", (0, 0))
    front_start, front_stop = ranges["front_range"]
    body_start, body_stop = ranges["body_range"]

    for idx, section in enumerate(doc.sections):
        in_prefront = pre_start <= idx < pre_stop
        in_front = front_start <= idx < front_stop
        in_body = body_start <= idx < body_stop
        if in_prefront:
            clear_footer(section)
        elif in_front or in_body:
            reset_footer_with_page_number(section, alignment=footer_alignment)
        else:
            clear_footer(section)

    doc.save(str(docx_path))


def normalize_final_styles(docx_path: Path, enforce_font_name: str | None = None) -> None:
    doc = Document(str(docx_path))

    for idx, section in enumerate(doc.sections):
        if idx == 0:
            continue  # on garde la couverture telle quelle
        section.page_width = Inches(5.83)
        section.page_height = Inches(8.27)
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)
        section.left_margin = Inches(0.72)
        section.right_margin = Inches(0.72)

    def tune_style(name: str, size: float | None = None, bold: bool | None = None, italic: bool | None = None,
                   alignment: int | None = None, space_before: float | None = None, space_after: float | None = None,
                   line_spacing: float | None = None) -> None:
        if not style_exists(doc, name):
            return
        style = doc.styles[name]
        if size is not None:
            style.font.size = Pt(size)
        if bold is not None:
            style.font.bold = bold
        if italic is not None:
            style.font.italic = italic
        if enforce_font_name:
            style.font.name = enforce_font_name
            try:
                style._element.rPr.rFonts.set(qn("w:eastAsia"), enforce_font_name)
            except Exception:
                pass
        if alignment is not None:
            style.paragraph_format.alignment = alignment
        if space_before is not None:
            style.paragraph_format.space_before = Pt(space_before)
        if space_after is not None:
            style.paragraph_format.space_after = Pt(space_after)
        if line_spacing is not None:
            style.paragraph_format.line_spacing = line_spacing

    tune_style("Normal", size=10.5, alignment=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=4, line_spacing=1.15)
    tune_style("Title", size=18, bold=True, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=4, line_spacing=1.0)
    tune_style("Subtitle", size=11.5, italic=False, alignment=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=8, line_spacing=1.0)
    tune_style("Heading 1", size=13.0, bold=True, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_before=8, space_after=2, line_spacing=1.0)
    tune_style("Heading 2", size=11.25, bold=True, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_before=6, space_after=1.5, line_spacing=1.0)
    tune_style("Heading 3", size=10.75, bold=True, italic=False, alignment=WD_ALIGN_PARAGRAPH.LEFT, space_before=4, space_after=1.5, line_spacing=1.0)

    for p in doc.paragraphs:
        style_name = paragraph_style_name(p).lower()
        txt = p.text.strip()
        if style_name == "title":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif style_name == "subtitle":
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif style_name in {"heading 1", "heading 2", "heading 3"}:
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        elif style_name == "normal" and txt:
            if p.alignment is None:
                p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY

    doc.save(str(docx_path))


def create_premium_toc_docx(output_path: Path, chapters: list[ChapterInfo], toc_mode: str, subtitle_limit: int) -> Path:
    doc = Document()
    add_book_style(doc)

    title = doc.add_paragraph()
    title.style = doc.styles["Title"]
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run("Sommaire")
    run.bold = True
    run.font.size = Pt(20)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.style = doc.styles["Subtitle"] if style_exists(doc, "Subtitle") else doc.styles["Normal"]
    if toc_mode == "chapter-only":
        r = sub.add_run("Titres de chapitres harmonisés")
    else:
        r = sub.add_run("Titres de chapitres et repères éditoriaux")
    r.font.size = Pt(10.5)

    doc.add_paragraph("")

    for chapter in chapters:
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(6)
        p.paragraph_format.space_after = Pt(2)
        rr = p.add_run(chapter.chapter_label)
        rr.bold = True
        rr.font.size = Pt(12)

        if toc_mode != "chapter-only":
            for item in chapter.key_sections[:subtitle_limit]:
                bp = doc.add_paragraph(style="List Bullet")
                bp.paragraph_format.left_indent = Inches(0.18)
                rb = bp.add_run(item)
                rb.font.size = Pt(10.25)

    doc.save(output_path)
    return output_path


def create_section_boundary_docx(output_path: Path, marker_text: str) -> Path:
    doc = Document()
    p = doc.add_paragraph()
    run = p.add_run(marker_text)
    run.font.hidden = True
    doc.add_section(WD_SECTION_START.NEW_PAGE)
    doc.save(output_path)
    return output_path


def inject_control_docs(items: list[dict[str, Any]], work_dir: Path) -> tuple[list[dict[str, Any]], dict[str, str]]:
    front_marker = f"__CCQ_FRONT_START__{uuid.uuid4().hex}"
    body_marker = f"__CCQ_BODY_START__{uuid.uuid4().hex}"
    result: list[dict[str, Any]] = []

    for item in items:
        if item["label"] == "Page de titre":
            marker_path = create_section_boundary_docx(work_dir / "_front_start_marker.docx", front_marker)
            result.append({"label": "__control_front__", "type": "control", "path": marker_path})
        if item["label"] == "Chap00 - Introduction générale":
            marker_path = create_section_boundary_docx(work_dir / "_body_start_marker.docx", body_marker)
            result.append({"label": "__control_body__", "type": "control", "path": marker_path})
        result.append(item)

    return result, {"front_start": front_marker, "body_start": body_marker}


def append_doc_with_optional_break(composer: Composer, page_break_docx: Path, previous_meta: dict[str, Any] | None, current_meta: dict[str, Any], current_path: Path, insert_breaks: bool) -> None:
    prev_is_control = previous_meta is not None and previous_meta.get("type") == "control"
    curr_is_control = current_meta.get("type") == "control"

    if insert_breaks and not prev_is_control and not curr_is_control:
        composer.append(Document(str(page_break_docx)))

    composer.append(Document(str(current_path)))


def build_manifest(selection: SourceSelection, output_dir: Path, manifest_name: str) -> Path:
    total_words = sum(ch.word_count for ch in selection.body_docs)
    data = {
        "front_docs": [str(p) for p in selection.front_docs],
        "body_docs": [
            {
                "code": ch.code,
                "source_path": str(ch.source_path),
                "chapter_label": ch.chapter_label,
                "title": ch.title,
                "key_sections": ch.key_sections,
                "word_count": ch.word_count,
            }
            for ch in selection.body_docs
        ],
        "back_docs": [str(p) for p in selection.back_docs],
        "body_total_words": total_words,
    }
    manifest_path = output_dir / manifest_name
    manifest_path.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
    return manifest_path


def build_items(selection: SourceSelection, toc_docx: Path) -> list[dict[str, Any]]:
    items: list[dict[str, Any]] = []

    front_labels = [
        "Couverture A4",
        "Page de titre",
        "Mentions légales / copyright",
        "Dédicace",
        "Remerciements",
        "Avant-propos",
        "Préface",
    ]

    for label, path in zip(front_labels, selection.front_docs):
        items.append({"label": label, "type": "docx", "path": path})
        if label == "Couverture A4":
            items.append({"label": "Page de garde", "type": "blank_pages", "pages": 1})

    items.append({"label": "Sommaire", "type": "docx", "path": toc_docx})

    for chapter in selection.body_docs:
        if chapter.code == "CH00":
            label = "Chap00 - Introduction générale"
        elif chapter.code == "CH20":
            label = "Chap20 - Conclusion générale"
        else:
            label = f"{chapter.code.replace('CH', 'Chap')} - {chapter.chapter_label}"
        items.append({"label": label, "type": "docx", "path": chapter.source_path})

    back_labels = [
        "Annexe - Principes de la physique quantique",
        "Annexe - Expériences fondatrices de la physique quantique",
        "Annexe - Interprétations de la physique quantique",
        "Annexe - Limites, abus et faux usages du mot quantique",
        "Bibliographie",
        "Glossaire",
    ]
    for label, path in zip(back_labels, selection.back_docs):
        items.append({"label": label, "type": "docx", "path": path})

    return items


def prepare_item_doc(item: dict[str, Any], work_dir: Path, counter: int) -> Path:
    if item.get("type") == "docx":
        return Path(item["path"]).resolve()
    if item.get("type") == "blank_pages":
        return create_blank_pages_docx(work_dir / f"{counter:03d}_blank.docx", int(item.get("pages", 1)))
    if item.get("type") == "control":
        return Path(item["path"]).resolve()
    raise BuildConfigError(f"Type non supporté : {item.get('type')}")


def build_book(
    v2_source: Path,
    v3_source: Path,
    output_docx: Path,
    manifest_path: Path | None,
    key_sections_per_chapter: int = 3,
    insert_page_breaks: bool = True,
    footer_alignment: str = "center",
    toc_mode: str = "chapter-only",
    body_chapter_heading: str = "chapter-only",
    font_name: str | None = None,
) -> tuple[Path, Path | None]:
    require_dependencies()
    output_docx = output_docx.resolve()
    output_docx.parent.mkdir(parents=True, exist_ok=True)

    with tempfile.TemporaryDirectory(prefix="ccq_v5_build_") as tmp:
        work_dir = Path(tmp)
        v2_root = extract_source(v2_source.resolve(), "v2", work_dir)
        v3_root = extract_source(v3_source.resolve(), "v3", work_dir)

        selection = discover_sources(v2_root=v2_root, v3_root=v3_root, key_sections_per_chapter=key_sections_per_chapter)
        selection = prepare_premium_body_docs(selection, work_dir=work_dir, body_chapter_heading=body_chapter_heading)
        toc_docx = create_premium_toc_docx(work_dir / "sommaire_v5_1_premium.docx", selection.body_docs, toc_mode=toc_mode, subtitle_limit=key_sections_per_chapter)
        items = build_items(selection, toc_docx=toc_docx)
        items_with_controls, markers = inject_control_docs(items, work_dir)

        page_break_docx = create_page_break_docx(work_dir / "_page_break.docx")
        prepared: list[tuple[dict[str, Any], Path]] = []
        for idx, item in enumerate(items_with_controls, start=1):
            prepared.append((item, prepare_item_doc(item, work_dir, idx)))

        first_item, first_path = prepared[0]
        base_doc = Document(str(first_path))
        composer = Composer(base_doc)
        prev = first_item
        for current_meta, current_path in prepared[1:]:
            append_doc_with_optional_break(
                composer,
                page_break_docx=page_break_docx,
                previous_meta=prev,
                current_meta=current_meta,
                current_path=current_path,
                insert_breaks=insert_page_breaks,
            )
            prev = current_meta

        composer.save(str(output_docx))
        ranges = patch_pagination_xml(output_docx, markers)
        apply_page_number_visibility(output_docx, ranges, footer_alignment=footer_alignment)
        normalize_final_styles(output_docx, enforce_font_name=font_name)
        set_update_fields_on_open(output_docx)

        manifest_out = manifest_path.resolve() if manifest_path else (output_docx.parent / "ccq_manifest_v5_1.json")
        manifest_out.parent.mkdir(parents=True, exist_ok=True)
        manifest_tmp = build_manifest(selection, output_docx.parent, manifest_name="ccq_manifest_v5_1.json")
        if manifest_out != manifest_tmp:
            shutil.copy2(manifest_tmp, manifest_out)
        return output_docx, manifest_out


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Assemblage éditorial CCQ V5.1.1 Premium à partir des archives V2 et V3.")
    parser.add_argument("--v2", required=False, type=Path, default=None, help="Archive .zip ou dossier de la base V2")
    parser.add_argument("--v3", required=False, type=Path, default=None, help="Archive .zip ou dossier de la base V3")
    parser.add_argument("--output", required=False, type=Path, default=None, help="Fichier DOCX de sortie")
    parser.add_argument("--manifest", type=Path, default=None, help="Chemin du manifeste JSON de sortie")
    parser.add_argument("--key-sections-per-chapter", type=int, default=3, help="Nombre max d'intertitres retenus quand le sommaire n'est pas en mode chapitre seul")
    parser.add_argument("--no-page-breaks", action="store_true", help="Désactive les sauts de page automatiques entre pièces")
    parser.add_argument("--footer-alignment", choices=list(ALIGNMENTS.keys()), default="center", help="Alignement des numéros de page")
    parser.add_argument("--toc-mode", choices=["chapter-only", "chapter-and-key-sections"], default="chapter-only", help="Mode du sommaire")
    parser.add_argument("--body-chapter-heading", choices=["chapter-only", "chapter-and-title"], default="chapter-and-title", help="Bloc d'ouverture visible pour les chapitres numérotés")
    parser.add_argument("--font-name", default=None, help="Nom de police à imposer globalement, par exemple Garamond")
    parser.add_argument("--workdir", type=Path, default=None, help="Dossier de recherche automatique des archives quand --v2/--v3 ne sont pas fournis")
    return parser.parse_args()


def _candidate_names(kind: str) -> list[str]:
    if kind == "v2":
        return [
            "assemblage_v2_BACK.zip",
            "assemblage_v2_back.zip",
            "assemblage_v2.zip",
            "assemblage_v2_BACK",
            "assemblage_v2_back",
            "assemblage_v2",
        ]
    if kind == "v3":
        return [
            "assemblage_v3_14_04_2026.zip",
            "assemblage_v3.zip",
            "assemblage_v3_14_04_2026",
            "assemblage_v3",
        ]
    raise ValueError(kind)


def _find_source(kind: str, roots: list[Path]) -> Path | None:
    names = _candidate_names(kind)
    seen: set[str] = set()
    ordered_roots: list[Path] = []
    for root in roots:
        if not root:
            continue
        try:
            resolved = root.resolve()
        except Exception:
            resolved = root
        key = str(resolved)
        if key not in seen and resolved.exists():
            seen.add(key)
            ordered_roots.append(resolved)

    for root in ordered_roots:
        for name in names:
            candidate = root / name
            if candidate.exists():
                return candidate.resolve()

    for root in ordered_roots:
        for pattern in ["*.zip", "*"]:
            try:
                items = sorted(root.glob(pattern))
            except Exception:
                items = []
            for item in items:
                lname = item.name.lower()
                if kind == "v2" and "assemblage_v2" in lname:
                    return item.resolve()
                if kind == "v3" and "assemblage_v3" in lname:
                    return item.resolve()
    return None


def resolve_runtime_paths(args: argparse.Namespace) -> argparse.Namespace:
    script_dir = Path(__file__).resolve().parent
    cwd = Path.cwd().resolve()
    workdir = (args.workdir or cwd).resolve()
    roots = [workdir, cwd, script_dir, workdir.parent, script_dir.parent]

    if args.v2 is None:
        args.v2 = _find_source("v2", roots)
    if args.v3 is None:
        args.v3 = _find_source("v3", roots)

    if args.output is None:
        args.output = (workdir / "sortie" / "CCQ-Livre-v5_1_1-premium-A5.docx").resolve()
    else:
        args.output = args.output.resolve()

    if args.manifest is None:
        args.manifest = (args.output.parent / "ccq_manifest_v5_1_1.json").resolve()
    else:
        args.manifest = args.manifest.resolve()

    missing = []
    if args.v2 is None:
        missing.append("archive V2 introuvable")
    if args.v3 is None:
        missing.append("archive V3 introuvable")
    if missing:
        searched = "
- ".join(str(p) for p in roots)
        raise BuildConfigError(
            "Configuration incomplète : " + ", ".join(missing) + "
"
            "Placez les archives dans le dossier courant ou lancez le script avec :
"
            "  --v2 <chemin_v2> --v3 <chemin_v3> [--output <docx>]

"
            "Dossiers inspectés :
- " + searched
        )

    return args


def main() -> None:
    args = parse_args()
    try:
        args = resolve_runtime_paths(args)
        print("[INFO] Paramètres résolus :")
        print(f"  V2      : {args.v2}")
        print(f"  V3      : {args.v3}")
        print(f"  Sortie  : {args.output}")
        print(f"  Manifeste : {args.manifest}")
        out_docx, out_manifest = build_book(
            v2_source=args.v2,
            v3_source=args.v3,
            output_docx=args.output,
            manifest_path=args.manifest,
            key_sections_per_chapter=max(1, args.key_sections_per_chapter),
            insert_page_breaks=not args.no_page_breaks,
            footer_alignment=args.footer_alignment,
            toc_mode=args.toc_mode,
            body_chapter_heading=args.body_chapter_heading,
            font_name=args.font_name,
        )
    except (BuildConfigError, MarkerNotFoundError) as exc:
        print(f"[ERREUR] {exc}", file=sys.stderr)
        raise SystemExit(2)
    except Exception as exc:  # pragma: no cover
        print(f"[ERREUR INATTENDUE] {exc}", file=sys.stderr)
        raise SystemExit(1)

    print(f"[OK] Livre assemblé : {out_docx}")
    if out_manifest:
        print(f"[OK] Manifeste : {out_manifest}")
    print("Conseil : ouvrez ensuite le DOCX dans Word et faites Ctrl+A puis F9 pour actualiser tous les champs.")


if __name__ == "__main__":
    main()
