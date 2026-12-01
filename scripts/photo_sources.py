"""Embedded source identities for full-deck photo uniqueness checks."""
import hashlib
import json
from pathlib import Path
from lxml import etree

NS = "urn:ppt-template-skill:photo-sources:v1"
URI = "{0901C290-958F-4F21-BC38-824DC85691CB}"


def source_identity(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def store_photo_sources(prs, sources):
    ext_tag = "{http://schemas.openxmlformats.org/presentationml/2006/main}extLst"
    ext_list = prs._element.find(ext_tag)
    if ext_list is None:
        ext_list = etree.SubElement(prs._element, ext_tag)
    for item in list(ext_list):
        if item.get("uri") == URI:
            ext_list.remove(item)
    ext = etree.SubElement(ext_list, "{http://schemas.openxmlformats.org/presentationml/2006/main}ext", uri=URI)
    node = etree.SubElement(ext, "{" + NS + "}sources")
    node.text = json.dumps(sources)


def read_photo_sources(prs):
    nodes = prs._element.findall(".//{" + NS + "}sources")
    return json.loads(nodes[0].text) if nodes else None
