#!/usr/bin/env python3
"""Build CWYW test packages, audit manuscripts and normalize compact EndNote fields."""

from __future__ import annotations

import argparse
import base64
import hashlib
import html
import ipaddress
import json
import re
import secrets
import shutil
import socket
import string
import sys
import tempfile
import time
import urllib.request
import zipfile
from collections import Counter
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Sequence, Tuple
from urllib.parse import urlsplit
from xml.etree import ElementTree as ET


if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")


W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
DC_NS = "http://purl.org/dc/elements/1.1/"
DCTERMS_NS = "http://purl.org/dc/terms/"
XSI_NS = "http://www.w3.org/2001/XMLSchema-instance"
REQUIRED_RECORD_FIELDS = (
    "id", "type", "authors", "year", "title", "journal", "volume",
    "issue", "pages", "doi", "url", "pdf_url", "pdf_filename", "context_zh",
)
VERSION = "1.3.0"
MAX_DOCX_MEMBERS = 1000
MAX_DOCX_UNCOMPRESSED_BYTES = 100 * 1024 * 1024
WINDOWS_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL", *(f"COM{index}" for index in range(1, 10)),
    *(f"LPT{index}" for index in range(1, 10)),
}


def esc(value: Any) -> str:
    return html.escape(str(value), quote=False)


def attr(value: Any) -> str:
    return html.escape(str(value), quote=True)


def utc_now() -> str:
    return datetime.now(timezone.utc).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def write_text(path: Path, value: str) -> None:
    with path.open("w", encoding="utf-8", newline="\n") as handle:
        handle.write(value)


def contains_control_characters(value: str) -> bool:
    return any(ord(char) < 32 or ord(char) == 127 for char in value)


def validate_https_url(url: str, label: str) -> str:
    parsed = urlsplit(url)
    if parsed.scheme.lower() != "https" or not parsed.hostname:
        raise ValueError(f"{label} must use HTTPS and include a host")
    if parsed.username or parsed.password:
        raise ValueError(f"{label} must not contain credentials")
    return parsed.hostname


def validate_public_https_url(url: str, label: str) -> None:
    hostname = validate_https_url(url, label)
    if hostname.lower() == "localhost" or hostname.lower().endswith(".localhost"):
        raise ValueError(f"{label} resolves to a local host")
    try:
        addresses = socket.getaddrinfo(hostname, 443, type=socket.SOCK_STREAM)
    except socket.gaierror as exc:
        raise ValueError(f"{label} host could not be resolved: {hostname}") from exc
    for address in {item[4][0].split("%", 1)[0] for item in addresses}:
        if not ipaddress.ip_address(address).is_global:
            raise ValueError(f"{label} resolves to a non-public address")


class PublicHTTPSRedirectHandler(urllib.request.HTTPRedirectHandler):
    def redirect_request(self, req: Any, fp: Any, code: int, msg: str,
                         headers: Any, newurl: str) -> Any:
        validate_public_https_url(newurl, "redirected PDF URL")
        return super().redirect_request(req, fp, code, msg, headers, newurl)


def validate_pdf_filename(value: str, index: int) -> None:
    if (not value or len(value) > 180 or value in {".", ".."}
            or value[-1] in {" ", "."}
            or re.search(r'[<>:"/\\|?*\x00-\x1f]', value)
            or Path(value).suffix.lower() != ".pdf"
            or Path(value).stem.upper() in WINDOWS_RESERVED_NAMES):
        raise ValueError(f"record {index} has an unsafe PDF filename")


def load_records(path: Path) -> List[Dict[str, Any]]:
    with path.open("r", encoding="utf-8") as handle:
        records = json.load(handle)
    if not isinstance(records, list) or not records:
        raise ValueError("records JSON must be a non-empty array")
    seen = set()
    seen_pdf_filenames = set()
    validated: List[Dict[str, Any]] = []
    for index, raw in enumerate(records, start=1):
        if not isinstance(raw, dict):
            raise ValueError(f"record {index} must be an object")
        missing = [key for key in REQUIRED_RECORD_FIELDS if key not in raw]
        if missing:
            raise ValueError(f"record {index} is missing: {', '.join(missing)}")
        if raw["type"] != "Journal Article":
            raise ValueError(f"record {index} has unsupported type: {raw['type']}")
        if not isinstance(raw["authors"], list) or not raw["authors"]:
            raise ValueError(f"record {index} must contain at least one author")
        record_id = str(raw["id"])
        if record_id in seen:
            raise ValueError(f"duplicate record id: {record_id}")
        seen.add(record_id)
        record = {key: raw[key] for key in REQUIRED_RECORD_FIELDS}
        record["authors"] = [str(author) for author in raw["authors"]]
        if any(contains_control_characters(author) for author in record["authors"]):
            raise ValueError(f"record {index} authors must be single-line text")
        for key in REQUIRED_RECORD_FIELDS:
            if key != "authors":
                record[key] = str(record[key])
                if contains_control_characters(record[key]):
                    raise ValueError(f"record {index} field {key} must be single-line text")
        validate_https_url(record["pdf_url"], f"record {index} PDF URL")
        validate_pdf_filename(record["pdf_filename"], index)
        filename_key = record["pdf_filename"].casefold()
        if filename_key in seen_pdf_filenames:
            raise ValueError(f"duplicate PDF filename: {record['pdf_filename']}")
        seen_pdf_filenames.add(filename_key)
        validated.append(record)
    return validated


def family_name(author: str) -> str:
    if "," in author:
        return author.split(",", 1)[0].strip()
    parts = author.split()
    return parts[-1] if parts else author


def label_for(record: Dict[str, Any]) -> str:
    base = re.sub(r"[^A-Za-z0-9]+", "", family_name(record["authors"][0]))
    return f"Portable{base}{record['year']}"


def add_text(parent: ET.Element, tag: str, text: str) -> ET.Element:
    node = ET.SubElement(parent, tag)
    node.text = text
    return node


def endnote_record_xml(record: Dict[str, Any], recnum: int, db_id: str, timestamp: int) -> str:
    root = ET.Element("EndNote")
    cite = ET.SubElement(root, "Cite")
    add_text(cite, "Author", family_name(record["authors"][0]))
    add_text(cite, "Year", record["year"])
    add_text(cite, "RecNum", str(recnum))
    display = ET.SubElement(cite, "DisplayText")
    style = ET.SubElement(display, "style", {"face": "superscript"})
    style.text = f"[{recnum}]"
    item = ET.SubElement(cite, "record")
    add_text(item, "rec-number", str(recnum))
    foreign = ET.SubElement(item, "foreign-keys")
    key = ET.SubElement(foreign, "key", {"app": "EN", "db-id": db_id, "timestamp": str(timestamp)})
    key.text = str(recnum)
    ref_type = ET.SubElement(item, "ref-type", {"name": "Journal Article"})
    ref_type.text = "17"
    contributors = ET.SubElement(item, "contributors")
    authors = ET.SubElement(contributors, "authors")
    for author in record["authors"]:
        add_text(authors, "author", author)
    titles = ET.SubElement(item, "titles")
    add_text(titles, "title", record["title"])
    add_text(titles, "secondary-title", record["journal"])
    periodical = ET.SubElement(item, "periodical")
    add_text(periodical, "full-title", record["journal"])
    if record["pages"]:
        add_text(item, "pages", record["pages"])
    if record["volume"]:
        add_text(item, "volume", record["volume"])
    if record["issue"]:
        add_text(item, "number", record["issue"])
    dates = ET.SubElement(item, "dates")
    add_text(dates, "year", record["year"])
    add_text(item, "label", label_for(record))
    urls = ET.SubElement(item, "urls")
    related = ET.SubElement(urls, "related-urls")
    add_text(related, "url", record["url"])
    if record["doi"]:
        add_text(item, "electronic-resource-num", record["doi"])
    return ET.tostring(root, encoding="unicode", short_empty_elements=False)


def field_run(field_type: str) -> str:
    return f'<w:r><w:fldChar w:fldCharType="{field_type}"/></w:r>'


def text_run(text: str, *, preserve: bool = False, superscript: bool = False, bold: bool = False) -> str:
    props = ""
    if superscript or bold:
        bits = []
        if bold:
            bits.append("<w:b/>")
        if superscript:
            bits.extend(("<w:noProof/>", '<w:vertAlign w:val="superscript"/>'))
        props = f"<w:rPr>{''.join(bits)}</w:rPr>"
    space = ' xml:space="preserve"' if preserve else ""
    return f"<w:r>{props}<w:t{space}>{esc(text)}</w:t></w:r>"


def paragraph(text: str = "", style: str = "", ppr: str = "", runs: str = "") -> str:
    properties = []
    if style:
        properties.append(f'<w:pStyle w:val="{attr(style)}"/>')
    if ppr:
        properties.append(ppr)
    prop_xml = f"<w:pPr>{''.join(properties)}</w:pPr>" if properties else ""
    body = runs if runs else text_run(text)
    return f"<w:p>{prop_xml}{body}</w:p>"


def citation_paragraph(record: Dict[str, Any], recnum: int, db_id: str, timestamp: int) -> str:
    code = f" ADDIN EN.CITE {endnote_record_xml(record, recnum, db_id, timestamp)}"
    context = record["context_zh"].rstrip()
    if context.endswith("。"):
        context = context[:-1].rstrip()
    runs = "".join((
        text_run(context), field_run("begin"),
        f'<w:r><w:instrText xml:space="preserve">{esc(code)}</w:instrText></w:r>',
        field_run("separate"), text_run(f"[{recnum}]", superscript=True),
        field_run("end"), text_run("。"),
    ))
    return paragraph(ppr="<w:keepLines/>", runs=runs)


def bibliography_text(record: Dict[str, Any]) -> str:
    families = [family_name(author).upper() for author in record["authors"]]
    author_text = ", ".join(families[:3]) + (", et al." if len(families) > 3 else "")
    volume_issue = record["volume"]
    if record["issue"]:
        volume_issue += f"({record['issue']})"
    locator = ": ".join(value for value in (volume_issue, record["pages"]) if value)
    tail = f", {locator}" if locator else ""
    return f"{author_text}. {record['title']} [J]. {record['journal']}, {record['year']}{tail}. DOI: {record['doi']}."


def reflist_paragraphs(records: Sequence[Dict[str, Any]]) -> str:
    output = []
    for index, record in enumerate(records, start=1):
        prefix = ""
        if index == 1:
            prefix = "".join((
                field_run("begin"),
                '<w:r><w:instrText xml:space="preserve"> ADDIN EN.REFLIST </w:instrText></w:r>',
                field_run("separate"),
            ))
        runs = prefix + text_run(f"[{index}]") + '<w:r><w:tab/></w:r>' + text_run(bibliography_text(record))
        output.append(paragraph(
            style="EndNoteBibliography",
            ppr='<w:spacing w:after="0"/><w:ind w:left="720" w:hanging="720"/>',
            runs=runs,
        ))
    output.append(paragraph(runs=field_run("end")))
    return "".join(output)


def document_xml(records: Sequence[Dict[str, Any]], db_id: str, timestamp: int, generated_at: str) -> str:
    citations = "".join(citation_paragraph(record, index, db_id, timestamp)
                        for index, record in enumerate(records, start=1))
    metadata_runs = text_run("测试文献：", bold=True) + text_run(f"{len(records)} 篇开放获取期刊论文")
    instruction_runs = text_run("验证操作：", bold=True) + text_run(
        "在 Word 的 EndNote 选项卡打开 Edit & Manage Citation(s)，切换输出样式，再运行 Update Citations and Bibliography。"
    )
    content = "".join((
        paragraph("ENDNOTE · CITE WHILE YOU WRITE", style="Kicker"),
        paragraph("EndNote 识别测试", style="Title"),
        paragraph("可移植的动态引文、Traveling Library 与参考文献表样例", style="Subtitle"),
        paragraph(runs=metadata_runs, style="Metadata"),
        paragraph(runs=instruction_runs, style="Metadata"),
        paragraph(f"生成时间：{generated_at}", style="Metadata"),
        paragraph("测试正文", style="Heading1"), citations,
        paragraph("结构校验已随生成流程完成。目标电脑上的 EndNote CWYW 插件负责应用级编辑、样式切换和更新操作。", style="Callout"),
        paragraph("参考文献", style="Heading1"), reflist_paragraphs(records),
    ))
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="{W_NS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml">
  <w:body>{content}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1134" w:right="1276" w:bottom="1134" w:left="1276" w:header="567" w:footer="567" w:gutter="0"/>
      <w:cols w:space="708"/><w:docGrid w:linePitch="312"/>
    </w:sectPr>
  </w:body>
</w:document>'''


def styles_xml() -> str:
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{W_NS}">
  <w:docDefaults>
    <w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>
    <w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="300" w:lineRule="auto"/></w:pPr></w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="Kicker"><w:name w:val="Kicker"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="180" w:after="40"/></w:pPr><w:rPr><w:b/><w:color w:val="2E74B5"/><w:sz w:val="19"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:after="80"/></w:pPr><w:rPr><w:b/><w:color w:val="0B2545"/><w:sz w:val="48"/><w:szCs w:val="48"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="260"/></w:pPr><w:rPr><w:color w:val="5B6570"/><w:sz w:val="25"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="Metadata"><w:name w:val="Metadata"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="60"/></w:pPr><w:rPr><w:sz w:val="21"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="Heading1"><w:name w:val="Heading 1"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="300" w:after="140"/></w:pPr><w:rPr><w:b/><w:color w:val="2E74B5"/><w:sz w:val="32"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="Callout"><w:name w:val="Callout"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="120" w:after="120"/><w:ind w:left="180" w:right="180"/><w:shd w:val="clear" w:fill="F4F6F9"/></w:pPr><w:rPr><w:color w:val="5B6570"/><w:sz w:val="20"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="EndNoteBibliography"><w:name w:val="EndNote Bibliography"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:noProof/></w:rPr></w:style>
  <w:style w:type="paragraph" w:customStyle="1" w:styleId="EndNoteBibliographyTitle"><w:name w:val="EndNote Bibliography Title"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/></w:pPr><w:rPr><w:noProof/></w:rPr></w:style>
</w:styles>'''


def settings_xml(db_id: str, record_count: int) -> str:
    instant = "<ENInstantFormat><Enabled>1</Enabled><ScanUnformatted>1</ScanUnformatted><ScanChanges>1</ScanChanges><Suspended>0</Suspended></ENInstantFormat>"
    layout = "<ENLayout><Style>Numbered</Style><LeftDelim>{</LeftDelim><RightDelim>}</RightDelim><FontName>Calibri</FontName><FontSize>11</FontSize><ReflistTitle></ReflistTitle><StartingRefnum>1</StartingRefnum><FirstLineIndent>0</FirstLineIndent><HangingIndent>720</HangingIndent><LineSpacing>0</LineSpacing><SpaceAfter>0</SpaceAfter><HyperlinksEnabled>0</HyperlinksEnabled><HyperlinksVisible>0</HyperlinksVisible><EnableBibliographyCategories>0</EnableBibliographyCategories></ENLayout>"
    ids = "".join(f"<item>{number}</item>" for number in range(1, record_count + 1))
    libraries = f'<Libraries><item db-id="{db_id}">Portable_EndNote_Test<record-ids>{ids}</record-ids></item></Libraries>'
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="{W_NS}">
  <w:zoom w:percent="100"/><w:proofState w:spelling="clean" w:grammar="clean"/><w:defaultTabStop w:val="720"/>
  <w:docVars>
    <w:docVar w:name="EN.InstantFormat" w:val="{attr(instant)}"/>
    <w:docVar w:name="EN.Layout" w:val="{attr(layout)}"/>
    <w:docVar w:name="EN.Libraries" w:val="{attr(libraries)}"/>
  </w:docVars>
  <w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>
</w:settings>'''


def core_xml(generated_at: str) -> str:
    return f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="{CP_NS}" xmlns:dc="{DC_NS}" xmlns:dcterms="{DCTERMS_NS}" xmlns:xsi="{XSI_NS}">
  <dc:title>EndNote CWYW Recognition Test</dc:title><dc:subject>Portable native EndNote field smoke test</dc:subject>
  <dc:creator>Mao EndNote</dc:creator><cp:keywords>EndNote; CWYW; ADDIN EN.CITE; ADDIN EN.REFLIST</cp:keywords>
  <dcterms:created xsi:type="dcterms:W3CDTF">{generated_at}</dcterms:created>
  <dcterms:modified xsi:type="dcterms:W3CDTF">{generated_at}</dcterms:modified>
</cp:coreProperties>'''


CONTENT_TYPES = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
</Types>'''

ROOT_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>'''

DOCUMENT_RELS = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
</Relationships>'''

APP_XML = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
  <Application>Mao EndNote</Application><AppVersion>1.1</AppVersion>
</Properties>'''


def build_docx(path: Path, records: Sequence[Dict[str, Any]], db_id: str, timestamp: int, generated_at: str) -> None:
    parts = {
        "[Content_Types].xml": CONTENT_TYPES, "_rels/.rels": ROOT_RELS,
        "word/document.xml": document_xml(records, db_id, timestamp, generated_at),
        "word/_rels/document.xml.rels": DOCUMENT_RELS, "word/styles.xml": styles_xml(),
        "word/settings.xml": settings_xml(db_id, len(records)),
        "docProps/core.xml": core_xml(generated_at), "docProps/app.xml": APP_XML,
    }
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for name, value in parts.items():
            archive.writestr(name, value.encode("utf-8"))


def download_pdf(url: str, destination: Path, max_bytes: int = 50 * 1024 * 1024) -> Dict[str, Any]:
    digest = hashlib.sha256()
    size = 0
    temp = destination.with_suffix(destination.suffix + ".part")
    try:
        validate_public_https_url(url, "PDF URL")
        request = urllib.request.Request(url, headers={
            "User-Agent": f"Mozilla/5.0 Mao-EndNote/{VERSION}",
            "Accept": "application/pdf,application/octet-stream;q=0.9,*/*;q=0.8",
        })
        opener = urllib.request.build_opener(PublicHTTPSRedirectHandler())
        with opener.open(request, timeout=45) as response, temp.open("wb") as handle:
            validate_public_https_url(response.geturl(), "final PDF URL")
            declared_size = response.headers.get("Content-Length")
            if declared_size and int(declared_size) > max_bytes:
                raise ValueError(f"PDF exceeds {max_bytes} bytes")
            head = response.read(8192)
            if not head.startswith(b"%PDF-"):
                raise ValueError("response is not a PDF")
            handle.write(head); digest.update(head); size += len(head)
            while True:
                chunk = response.read(65536)
                if not chunk:
                    break
                size += len(chunk)
                if size > max_bytes:
                    raise ValueError(f"PDF exceeds {max_bytes} bytes")
                handle.write(chunk); digest.update(chunk)
        temp.replace(destination)
        return {"status": "downloaded", "path": f"papers/{destination.name}",
                "bytes": size, "sha256": digest.hexdigest()}
    except Exception as exc:
        if temp.exists():
            temp.unlink()
        return {"status": "failed", "error": f"{type(exc).__name__}: {exc}"}


def enw_text(records: Sequence[Dict[str, Any]]) -> str:
    blocks = []
    for record in records:
        lines = ["%0 Journal Article", *(f"%A {author}" for author in record["authors"]),
                 f"%D {record['year']}", f"%T {record['title']}", f"%J {record['journal']}"]
        for tag, key in (("%V", "volume"), ("%N", "issue"), ("%P", "pages"),
                         ("%R", "doi"), ("%U", "url")):
            if record[key]:
                lines.append(f"{tag} {record[key]}")
        lines.append(f"%F {label_for(record)}")
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks) + "\n"


def ris_text(records: Sequence[Dict[str, Any]]) -> str:
    blocks = []
    for record in records:
        lines = ["TY  - JOUR", *(f"AU  - {author}" for author in record["authors"]),
                 f"PY  - {record['year']}", f"TI  - {record['title']}", f"JO  - {record['journal']}"]
        for tag, key in (("VL", "volume"), ("IS", "issue"), ("SP", "pages"),
                         ("DO", "doi"), ("UR", "url")):
            if record[key]:
                lines.append(f"{tag}  - {record[key]}")
        lines.append("ER  -")
        blocks.append("\n".join(lines))
    return "\n\n".join(blocks) + "\n"


def guide_text(record_count: int, pdf_downloaded: int) -> str:
    return f"""EndNote CWYW 识别测试包

本包包含 {record_count} 条完整 Traveling Library 记录。EndNote_CWYW_Test.docx 的正文引文使用 ADDIN EN.CITE 原生字段，文末参考文献表使用 ADDIN EN.REFLIST 原生字段。

打开 Word 文档后，把光标放在任一引文编号上，在 EndNote 选项卡中选择 Edit & Manage Citation(s)。随后切换输出样式并运行 Update Citations and Bibliography，正文与文末列表应同步更新。

需要建立本地文献库时，可导入 EndNote_Test_References.enw；也可导入 EndNote_Test_References.ris，并选择 Reference Manager (RIS) 过滤器。导入文件保留可移植元数据，不包含生成电脑的本地附件路径。

papers 文件夹中成功下载了 {pdf_downloaded} 篇 PDF。可在 EndNote 中把这些文件作为附件加入对应记录。

manifest.json 保存随机种子、文献元数据、PDF 校验值以及离线结构验证结果。离线验证覆盖 DOCX、EndNote 字段和 Traveling Library 的内部一致性。Word 与 EndNote CWYW 的编辑、样式切换和更新结果由目标电脑上的插件完成。
"""


def qname(local: str) -> str:
    return f"{{{W_NS}}}{local}"


def _complex_fields(document: ET.Element) -> Tuple[List[Dict[str, Any]], List[str]]:
    """Reconstruct complex Word fields, including split instruction nodes and fldData."""
    fields: List[Dict[str, Any]] = []
    stack: List[Dict[str, Any]] = []
    errors: List[str] = []
    preceding_character: Dict[Optional[ET.Element], str] = {}

    def visit(node: ET.Element, paragraph: Optional[ET.Element] = None) -> None:
        if node.tag == qname("p"):
            paragraph = node
            preceding_character[paragraph] = ""
        if node.tag == qname("fldChar"):
            field_type = node.attrib.get(qname("fldCharType"), "")
            if field_type == "begin":
                data = node.find(qname("fldData"))
                stack.append({
                    "code_parts": [],
                    "field_data": "" if data is None else "".join(data.itertext()),
                    "data_node": data,
                    "children": [],
                    "has_separate": False,
                    "has_end": False,
                    "result_parts": [],
                    "paragraph": paragraph,
                    "preceding_character": preceding_character.get(paragraph, ""),
                })
            elif field_type == "separate":
                if not stack:
                    errors.append("field separator without a begin marker")
                else:
                    stack[-1]["has_separate"] = True
            elif field_type == "end":
                if not stack:
                    errors.append("field end without a begin marker")
                else:
                    field = stack.pop()
                    field["has_end"] = True
                    field["code"] = "".join(field.pop("code_parts"))
                    field["result_text"] = "".join(field.pop("result_parts"))
                    if stack:
                        stack[-1]["children"].append(field)
                    fields.append(field)
        elif node.tag == qname("instrText") and stack:
            stack[-1]["code_parts"].append(node.text or "")
        elif node.tag == qname("t"):
            visible = (node.text or "").translate(str.maketrans("", "", "\ufeff\u2060\u200b")).rstrip()
            if visible:
                preceding_character[paragraph] = visible[-1]
            for field in stack:
                if field["has_separate"]:
                    field["result_parts"].append(node.text or "")
        for child in node:
            visit(child, paragraph)

    visit(document)
    if stack:
        errors.append(f"{len(stack)} complex fields are not closed")
    return fields, errors


def _is_primary_cite(code: str) -> bool:
    return bool(re.fullmatch(r"ADDIN\s+EN\.CITE(?:\s+<EndNote>.*</EndNote>)?\s*",
                             code.strip(), flags=re.DOTALL))


def _citation_payload(field: Dict[str, Any]) -> str:
    code = str(field["code"]).strip()
    inline = re.fullmatch(r"ADDIN\s+EN\.CITE\s+(<EndNote>.*</EndNote>)\s*",
                          code, flags=re.DOTALL)
    if inline:
        return inline.group(1)
    if not re.fullmatch(r"ADDIN\s+EN\.CITE\s*", code):
        raise ValueError(f"not a primary EndNote citation: {code[:80]}")
    encoded = re.sub(r"\s+", "", str(field.get("field_data", "")))
    if not encoded:
        raise ValueError("compact EndNote citation has no w:fldData payload")
    return base64.b64decode(encoded, validate=True).decode("utf-8-sig").rstrip("\x00")


def encode_field_data(payload: bytes) -> str:
    """Encode the original UTF-8 XML without reserializing its record contents."""
    payload = payload.rstrip(b"\x00")
    payload.decode("utf-8-sig")
    if ET.fromstring(payload).tag != "EndNote":
        raise ValueError("not an EndNote payload")
    data = payload + b"\x00" * (len(payload) % 2)
    return base64.encodebytes(data).decode("ascii").replace("\n", "\r\n")


def _compact_pair(field: Dict[str, Any]) -> List[Dict[str, Any]]:
    children = [child for child in field["children"]
                if re.fullmatch(r"ADDIN\s+EN\.CITE\.DATA", child["code"].strip())]
    if not re.fullmatch(r"ADDIN\s+EN\.CITE", field["code"].strip()):
        if children or field["data_node"] is not None:
            raise ValueError("ambiguous inline and compact citation data")
        return []
    if len(children) != 1 or not children[0]["field_data"] or not field["field_data"]:
        raise ValueError("compact citation requires a paired EN.CITE.DATA payload")
    pair = [field, children[0]]
    decoded = [base64.b64decode("".join(item["field_data"].split()), validate=True) for item in pair]
    if decoded[0].rstrip(b"\x00") != decoded[1].rstrip(b"\x00"):
        raise ValueError("conflicting EN.CITE and EN.CITE.DATA payloads; use an intact donor")
    return pair


def _valid_field_encoding(text: str) -> bool:
    lines = (text[:-1] if text.endswith("\n") else text).split("\n")
    if not lines or not 1 <= len(lines[-1]) <= 76 or any(len(line) != 76 for line in lines[:-1]):
        return False
    if any(character.isspace() and character != "\n" for character in text):
        return False
    data = base64.b64decode("".join(lines), validate=True)
    return len(data) % 2 == 0 and not data.endswith(b"\x00\x00")


def _package_limits(archive: zipfile.ZipFile) -> List[str]:
    members = archive.infolist()
    errors = []
    if len(members) > MAX_DOCX_MEMBERS:
        errors.append(f"DOCX contains too many ZIP members: {len(members)}")
    if len(set(archive.namelist())) != len(members):
        errors.append("duplicate DOCX member names")
    if sum(member.file_size for member in members) > MAX_DOCX_UNCOMPRESSED_BYTES:
        errors.append(f"DOCX uncompressed size exceeds {MAX_DOCX_UNCOMPRESSED_BYTES} bytes")
    for member in members:
        if (member.file_size > 1024 * 1024 and member.compress_size > 0
                and member.file_size / member.compress_size > 500):
            errors.append(f"suspicious ZIP compression ratio: {member.filename}")
            break
    return errors


def verify_docx(
    path: Path,
    expected_cites: Optional[int] = None,
    expected_records: Optional[int] = None,
    expected_cite_nodes: Optional[int] = None,
    expected_bibliography_entries: Optional[int] = None,
    manuscript: bool = False,
) -> Dict[str, Any]:
    errors: List[str] = []
    required = {"[Content_Types].xml", "_rels/.rels", "word/document.xml",
                "word/_rels/document.xml.rels", "word/styles.xml", "word/settings.xml"}
    try:
        with zipfile.ZipFile(path) as archive:
            errors.extend(_package_limits(archive))
            if errors:
                return {"status": "offline_structure_fail", "errors": errors}
            bad_member = archive.testzip()
            if bad_member:
                errors.append(f"CRC failure: {bad_member}")
            missing = sorted(required - set(archive.namelist()))
            if missing:
                errors.append("missing OOXML parts: " + ", ".join(missing))
            if errors:
                return {"status": "offline_structure_fail", "errors": errors}
            document = ET.fromstring(archive.read("word/document.xml"))
            settings = ET.fromstring(archive.read("word/settings.xml"))
            styles = ET.fromstring(archive.read("word/styles.xml"))
    except Exception as exc:
        return {"status": "offline_structure_fail", "errors": [f"{type(exc).__name__}: {exc}"]}

    fields, field_errors = _complex_fields(document)
    errors.extend(field_errors)
    cite_fields = [field for field in fields if _is_primary_cite(str(field["code"]))]
    cite_data_fields = [field for field in fields
                        if re.fullmatch(r"ADDIN\s+EN\.CITE\.DATA\s*", str(field["code"]).strip())]
    reflist_fields = [field for field in fields
                      if re.fullmatch(r"ADDIN\s+EN\.REFLIST\s*", str(field["code"]).strip())]
    for field in fields:
        code = field["code"].strip()
        if (re.match(r"ADDIN\s+EN\.CITE\b", code) and not _is_primary_cite(code)
                and not re.fullmatch(r"ADDIN\s+EN\.CITE\.DATA", code)):
            errors.append("malformed or unsupported EN.CITE instruction")
    if expected_cites is not None and len(cite_fields) != expected_cites:
        errors.append(f"expected {expected_cites} primary citations, found {len(cite_fields)}")
    if not cite_fields:
        errors.append("no primary ADDIN EN.CITE fields found")
    if len(reflist_fields) != 1:
        errors.append(f"expected one ADDIN EN.REFLIST field, found {len(reflist_fields)}")

    db_ids = set()
    identities: Counter = Counter()
    record_titles = {}
    wrapped_errors = []
    invalid_fields = []
    paired = 0
    recnums: List[int] = []
    for index, field in enumerate(cite_fields, start=1):
        if (field["preceding_character"] == "。" and
                re.fullmatch(r"\[\d+(?:\s*[-–—,，]\s*\d+)*\]", str(field["result_text"]).strip())):
            errors.append(f"citation field {index} follows Chinese full stop; place citation before 。")
        if not field["has_separate"] or not field["has_end"]:
            errors.append(f"citation field {index} is missing a separator or end marker")
            continue
        try:
            pair = _compact_pair(field)
            if pair:
                paired += 1
                if not all(_valid_field_encoding(item["field_data"]) for item in pair):
                    wrapped_errors.append(index)
            endnote = ET.fromstring(_citation_payload(field))
            cites = endnote.findall("./Cite")
            if not cites:
                raise ValueError("embedded EndNote XML has no Cite nodes")
            if any(cite.findtext("RecNum", "").strip() == "0" or
                   "!!! INVALID CITATION !!!" in "".join(cite.itertext()).upper() for cite in cites):
                invalid_fields.append(index)
                raise ValueError("INVALID CITATION or RecNum=0; recover from an intact document or library")
            displays = [str(field["result_text"])] + [
                "".join(node.itertext()) for node in endnote.findall("./Cite/DisplayText")
            ]
            if not displays[0].strip():
                raise ValueError("empty citation result")
            for text in displays:
                plain = text.translate(str.maketrans("", "", "\ufeff\u2060\u200b"))
                if plain != text and re.fullmatch(r"\[\d+(?:\s*[-–—,，]\s*\d+)*\]", plain.strip()):
                    raise ValueError("numeric citation display contains hidden spacing characters (U+FEFF/U+2060/U+200B)")
            if re.fullmatch(r"\[\d+(?:\s*[-–—,，]\s*\d+)*\]", displays[0].strip()):
                if len(displays) != 2 or displays[0].strip() != displays[1].strip():
                    raise ValueError("numeric field result differs from embedded DisplayText")
            for cite in cites:
                recnum = int(cite.findtext("./RecNum", "0"))
                record_recnum = int(cite.findtext("./record/rec-number", "0"))
                key = cite.find("./record/foreign-keys/key")
                if key is None:
                    raise ValueError("missing foreign key")
                key_recnum = int(key.text or "0")
                if recnum <= 0 or len({recnum, record_recnum, key_recnum}) != 1:
                    raise ValueError(
                        f"record-number mismatch: RecNum={recnum}, record={record_recnum}, key={key_recnum}"
                    )
                db_id = key.attrib.get("db-id", "")
                if not db_id:
                    raise ValueError(f"record {recnum} has an empty db-id")
                title = cite.find("./record/titles/title")
                if title is None or not "".join(title.itertext()).strip():
                    raise ValueError(f"record {recnum} has no embedded title")
                title_text = " ".join("".join(title.itertext()).casefold().split())
                if record_titles.setdefault((db_id, recnum), title_text) != title_text:
                    raise ValueError(f"record {recnum} has conflicting titles within one library")
                display = cite.find("./DisplayText/style")
                if display is not None and not (display.text or "").strip():
                    raise ValueError(f"record {recnum} has an empty DisplayText/style")
                db_ids.add(db_id)
                recnums.append(recnum)
                identities[(db_id, recnum)] += 1
        except Exception as exc:
            errors.append(f"citation field {index} has invalid EndNote data: {type(exc).__name__}: {exc}")

    unique_recnums = sorted(set(recnums))
    if paired != len(cite_data_fields):
        errors.append("orphaned or malformed EN.CITE.DATA field")
    if manuscript:
        if expected_records is not None and len(identities) != expected_records:
            errors.append(f"expected {expected_records} distinct library records, found {len(identities)}")
    elif expected_records is not None:
        expected_set = list(range(1, expected_records + 1))
        if unique_recnums != expected_set:
            missing_records = sorted(set(expected_set) - set(unique_recnums))
            extra_records = sorted(set(unique_recnums) - set(expected_set))
            errors.append(f"record coverage mismatch; missing={missing_records}, extra={extra_records}")
    elif unique_recnums and (unique_recnums[0] != 1 or unique_recnums[-1] != len(unique_recnums)):
        errors.append(f"citation record numbers are not contiguous: {unique_recnums}")
    if expected_cite_nodes is not None and len(recnums) != expected_cite_nodes:
        errors.append(f"expected {expected_cite_nodes} Cite nodes, found {len(recnums)}")
    if not manuscript and len(db_ids) != 1:
        errors.append(f"citations use {len(db_ids)} db-id values")

    style_ids = set()
    for style in styles.findall(qname("style")):
        style_id = style.attrib.get(qname("styleId"), "")
        name = style.find(qname("name"))
        style_name = "" if name is None else name.attrib.get(qname("val"), "")
        if style_id == "EndNoteBibliography" or re.fullmatch(r"EndNote\s*Bibliography", style_name):
            style_ids.add(style_id)
    if not style_ids:
        errors.append("EndNote Bibliography style is missing")

    paragraphs = document.findall(f".//{qname('body')}/{qname('p')}")
    bibliography_paragraphs = []
    for para in paragraphs:
        style = para.find(f"./{qname('pPr')}/{qname('pStyle')}")
        text = "".join(node.text or "" for node in para.findall(f".//{qname('t')}"))
        if (style is not None and style.attrib.get(qname("val"), "") in style_ids
                and text.strip()):
            bibliography_paragraphs.append(para)
    if (expected_bibliography_entries is not None
            and len(bibliography_paragraphs) != expected_bibliography_entries):
        errors.append(
            f"expected {expected_bibliography_entries} bibliography entries, "
            f"found {len(bibliography_paragraphs)}"
        )
    if manuscript and not bibliography_paragraphs:
        errors.append("no non-empty bibliography entries found")

    docvars = {node.attrib.get(qname("name"), ""): node.attrib.get(qname("val"), "")
               for node in settings.findall(f".//{qname('docVar')}")}
    for name in ("EN.InstantFormat", "EN.Layout", "EN.Libraries"):
        if name not in docvars:
            errors.append(f"document variable is missing: {name}")
    library_state = "missing"
    if "EN.Libraries" in docvars:
        try:
            libraries = ET.fromstring(docvars["EN.Libraries"])
            items = libraries.findall("./item")
            if items:
                library_state = "linked"
                for item in items:
                    library_db = item.attrib.get("db-id", "")
                    library_ids = {int(node.text or "0") for node in item.findall("./record-ids/item")}
                    cited = {num for database, num in identities if database == library_db}
                    if library_db not in db_ids:
                        errors.append("EN.Libraries db-id does not match citation fields")
                    if library_ids != (cited if manuscript else set(unique_recnums)):
                        errors.append("EN.Libraries record ids do not match cited-record coverage")
            elif libraries.tag == "Libraries" and not list(libraries):
                library_state = "traveling-library"
            else:
                raise ValueError("library item missing from a non-empty EN.Libraries value")
        except Exception as exc:
            errors.append(f"invalid EN.Libraries XML: {type(exc).__name__}: {exc}")

    visible_text = "".join(node.text or "" for node in document.findall(f".//{qname('t')}"))
    invalid_visible = visible_text.upper().count("!!! INVALID CITATION !!!")
    if invalid_visible:
        errors.append(f"visible INVALID CITATION placeholders: {invalid_visible}")
    if re.search(r"\{[^{}]+#\d+[^{}]*\}", visible_text):
        errors.append("temporary EndNote citations remain in visible text")
    if "[CWYW-PENDING-" in visible_text:
        errors.append("a CWYW verification probe remains in visible text")

    occurrence_histogram = {str(key): value for key, value in sorted(Counter(recnums).items())}
    if manuscript:
        occurrence_histogram = {f"{database}:{num}": count for (database, num), count in sorted(identities.items())}
    can_normalize = bool(wrapped_errors) and not errors
    errors.extend(f"citation field {index}: noncanonical fldData wrapping or padding" for index in wrapped_errors)
    return {
        "status": "offline_structure_pass" if not errors else "offline_structure_fail",
        "mode": "manuscript" if manuscript else "test-package",
        "unique_records": len(identities),
        "can_normalize": can_normalize,
        "noncanonical_fields": wrapped_errors,
        "invalid_citation_fields": invalid_fields,
        "visible_invalid_citations": invalid_visible,
        "cite_fields": len(cite_fields),
        "cite_data_fields": len(cite_data_fields),
        "cite_nodes": len(recnums),
        "reflist_fields": len(reflist_fields),
        "record_numbers": unique_recnums,
        "record_occurrence_histogram": occurrence_histogram,
        "db_id_count": len(db_ids),
        "library_state": library_state,
        "bibliography_entries": len(bibliography_paragraphs),
        "errors": errors,
    }


def create_zip(source: Path, destination: Path) -> None:
    with zipfile.ZipFile(destination, "w", compression=zipfile.ZIP_DEFLATED) as archive:
        for path in sorted(source.rglob("*")):
            relative = path.relative_to(source).as_posix()
            if path.is_dir():
                archive.writestr(relative.rstrip("/") + "/", b"")
            else:
                archive.write(path, relative)


def build_command(args: argparse.Namespace) -> int:
    script_dir = Path(__file__).resolve().parent
    records_path = Path(args.records_json).expanduser().resolve() if args.records_json else script_dir.parent / "assets" / "open_access_records.json"
    pool = load_records(records_path)
    if args.count < 1 or args.count > len(pool):
        raise ValueError(f"--count must be between 1 and {len(pool)}")
    output = Path(args.output).expanduser().resolve()
    if output.exists() and any(output.iterdir()):
        raise FileExistsError(f"output directory is not empty: {output}")
    output.mkdir(parents=True, exist_ok=True)
    zip_path = Path(str(output) + ".zip")
    if zip_path.exists():
        raise FileExistsError(f"ZIP already exists: {zip_path}")

    seed = args.seed if args.seed is not None else secrets.randbits(64)
    selected = sorted(
        pool,
        key=lambda record: hashlib.sha256(
            f"{seed}\0{record['id']}".encode("utf-8")
        ).digest(),
    )[:args.count]
    db_id = "".join(secrets.choice(string.ascii_lowercase + string.digits) for _ in range(36))
    timestamp = int(time.time())
    generated_at = utc_now()
    papers = output / "papers"
    papers.mkdir(exist_ok=True)
    pdf_results: Dict[str, Dict[str, Any]] = {}
    for record in selected:
        pdf_results[record["id"]] = ({"status": "skipped_offline"} if args.offline else
                                      download_pdf(record["pdf_url"], papers / record["pdf_filename"]))

    docx_path = output / "EndNote_CWYW_Test.docx"
    build_docx(docx_path, selected, db_id, timestamp, generated_at)
    write_text(output / "EndNote_Test_References.enw", enw_text(selected))
    write_text(output / "EndNote_Test_References.ris", ris_text(selected))
    verification = verify_docx(
        docx_path,
        expected_cites=args.count,
        expected_records=args.count,
        expected_cite_nodes=args.count,
        expected_bibliography_entries=args.count,
    )
    downloaded = sum(result.get("status") == "downloaded" for result in pdf_results.values())
    write_text(output / "使用说明.txt", guide_text(args.count, downloaded))
    manifest_records = []
    for recnum, record in enumerate(selected, start=1):
        item = dict(record); item["recnum"] = recnum; item["pdf"] = pdf_results[record["id"]]
        manifest_records.append(item)
    manifest = {
        "generator": f"mao-endnote/{VERSION}", "generated_at": generated_at,
        "seed": seed, "db_id": db_id, "record_count": args.count,
        "records": manifest_records, "verification": verification,
        "runtime_test": "runtime_not_tested",
    }
    write_text(output / "manifest.json", json.dumps(manifest, ensure_ascii=False, indent=2) + "\n")
    create_zip(output, zip_path)
    report = {
        "status": verification["status"], "output_directory": str(output),
        "docx": str(docx_path), "zip": str(zip_path), "seed": seed,
        "selected_record_ids": [record["id"] for record in selected],
        "pdf_downloaded": downloaded,
        "pdf_failed": sum(result.get("status") == "failed" for result in pdf_results.values()),
        "verification": verification, "runtime_test": "runtime_not_tested",
    }
    print(json.dumps(report, ensure_ascii=False, indent=2))
    if verification["status"] != "offline_structure_pass":
        return 2
    if args.require_pdfs and downloaded != args.count:
        return 3
    return 0


def _normalize_xml(raw: bytes, indices: List[int]) -> bytes:
    document = ET.fromstring(raw)
    fields, errors = _complex_fields(document)
    if errors:
        raise ValueError("unbalanced fields")
    citations = [field for field in fields if _is_primary_cite(field["code"])]
    replacements = {}
    for index in indices:
        for item in _compact_pair(citations[index - 1]):
            payload = base64.b64decode("".join(item["field_data"].split()), validate=True)
            replacements[item["data_node"]] = encode_field_data(payload).encode("ascii")
    nodes = list(document.iter(qname("fldData")))
    matches = list(re.finditer(rb"<w:fldData\b[^>]*>([^<]*)</w:fldData>", raw))
    if len(nodes) != len(matches) or len(replacements) != 2 * len(indices):
        raise ValueError("unsupported fldData layout; no output written")
    chunks = []
    offset = 0
    for node, match in zip(nodes, matches):
        if node in replacements:
            if match.group(1).replace(b"\r\n", b"\n") != node.text.encode("utf-8"):
                raise ValueError("ambiguous fldData content; no output written")
            chunks.extend((raw[offset:match.start(1)], replacements[node]))
            offset = match.end(1)
    chunks.append(raw[offset:])
    return b"".join(chunks)


def normalize_command(args: argparse.Namespace) -> int:
    source = Path(args.docx).expanduser()
    output = Path(args.output).expanduser()
    if output.exists() or output.suffix.lower() != ".docx":
        raise ValueError("choose a new .docx output path; never overwrite the source")
    before = verify_docx(source, manuscript=True)
    if not before.get("can_normalize"):
        if not before["errors"]:
            print(json.dumps({"status": "already_normalized", "written": False}))
            return 0
        print(json.dumps({"status": "normalization_refused", "errors": before["errors"]}, ensure_ascii=False))
        return 2
    indices = before["noncanonical_fields"]
    with tempfile.TemporaryDirectory(prefix="mao-endnote-") as work:
        candidate = Path(work) / "candidate.docx"
        with zipfile.ZipFile(source) as original, zipfile.ZipFile(candidate, "w") as target:
            if _package_limits(original) or any(name.startswith("_xmlsignatures/") for name in original.namelist()):
                raise ValueError("unsupported or digitally signed package")
            target.comment = original.comment
            for member in original.infolist():
                data = original.read(member)
                if member.filename == "word/document.xml":
                    data = _normalize_xml(data, indices)
                target.writestr(member, data)
        after = verify_docx(candidate, manuscript=True)
        if after["errors"] or any(before[key] != after[key] for key in (
                "cite_fields", "cite_data_fields", "record_occurrence_histogram", "bibliography_entries")):
            raise ValueError("normalized document failed revalidation; no output written")
        with candidate.open("rb") as checked, output.open("xb") as destination:
            shutil.copyfileobj(checked, destination)
    print(json.dumps({"status": after["status"], "normalized_fields": len(indices),
                      "written": True, "output": str(output)}, ensure_ascii=False))
    return 0


def verify_command(args: argparse.Namespace) -> int:
    report = verify_docx(
        Path(args.docx).expanduser().resolve(),
        expected_cites=args.expected_cites,
        expected_records=args.expected_records,
        expected_cite_nodes=args.expected_cite_nodes,
        expected_bibliography_entries=args.expected_bibliography_entries,
        manuscript=args.manuscript,
    )
    print(json.dumps(report, ensure_ascii=False, indent=2))
    return 0 if report["status"] == "offline_structure_pass" else 2


def make_parser() -> argparse.ArgumentParser:
    result = argparse.ArgumentParser(description=__doc__)
    result.add_argument("--version", action="version", version=f"%(prog)s {VERSION}")
    commands = result.add_subparsers(dest="command", required=True)
    build = commands.add_parser("build", help="build a portable EndNote test package")
    build.add_argument("--output", required=True, help="new or empty output directory")
    build.add_argument("--count", type=int, default=3, help="number of records to select")
    build.add_argument("--seed", type=int, help="selection seed for reproducibility")
    build.add_argument("--records-json", help="custom journal-record pool")
    build.add_argument("--offline", action="store_true", help="skip PDF downloads")
    build.add_argument("--require-pdfs", action="store_true", help="return status 3 if any PDF download fails")
    build.set_defaults(func=build_command)
    verify = commands.add_parser("verify", help="verify native EndNote fields in a DOCX")
    verify.add_argument("docx", help="DOCX file to inspect")
    verify.add_argument("--expected-cites", type=int, help="required primary ADDIN EN.CITE field count")
    verify.add_argument("--manuscript", action="store_true", help="allow sparse record IDs and multiple libraries")
    verify.add_argument("--expected-records", type=int, help="record coverage 1..N, or distinct (db-id, RecNum) count in manuscript mode")
    verify.add_argument("--expected-cite-nodes", type=int, help="required total embedded Cite-node count")
    verify.add_argument("--expected-bibliography-entries", type=int,
                        help="required non-empty bibliography paragraph count")
    verify.set_defaults(func=verify_command)
    normalize = commands.add_parser("normalize", help="rewrap intact paired EndNote payloads in a new DOCX")
    normalize.add_argument("docx", help="original DOCX")
    normalize.add_argument("--output", required=True, help="new DOCX path; never overwritten")
    normalize.set_defaults(func=normalize_command)
    return result


def main(argv: Optional[Sequence[str]] = None) -> int:
    args = make_parser().parse_args(argv)
    try:
        return int(args.func(args))
    except Exception as exc:
        print(json.dumps({"status": "error", "error": f"{type(exc).__name__}: {exc}"}, ensure_ascii=False), file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
