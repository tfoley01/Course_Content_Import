#!/usr/bin/env python3
"""
batch_docx_to_blackboard_qti11.py

Finds all docx files matching "*_modified_questions.docx" in a folder
and converts each to a Blackboard QTI 1.1 zip package.

Dependencies:
  pip install python-docx lxml
"""

import argparse, re, zipfile, glob
from pathlib import Path
from uuid import uuid4
from docx import Document
from lxml import etree

QNUM_PATTERN = re.compile(r'^\s*(\d+)\)\s*(.+)$')
CHOICE_PATTERN = re.compile(r'^\*?([A-Z])\)\s*(.+)$')

class Question:
    def __init__(self, qtype, prompt, choices=None, correct=None):
        self.qtype = qtype
        self.prompt = prompt.strip()
        self.choices = choices or []
        self.correct = correct

# -------------------- Parsing --------------------
def load_questions(path: Path):
    doc = Document(str(path))
    lines = [(p.text or "").strip() for p in doc.paragraphs if p.text.strip()]
    questions, i = [], 0
    while i < len(lines):
        if lines[i] == "TF":
            i += 1
            m = QNUM_PATTERN.match(lines[i])
            if not m: raise ValueError("Expected numbered TF question")
            _, prompt = m.groups()
            i += 1
            ans = lines[i].strip().upper()
            if ans not in ("TRUE", "FALSE"): raise ValueError("TF must be TRUE or FALSE")
            questions.append(Question("tf", prompt, correct=ans.title()))
            i += 1
            continue

        m = QNUM_PATTERN.match(lines[i])
        if m:
            _, prompt = m.groups()
            i += 1
            choices, correct_idx = [], None
            while i < len(lines) and not QNUM_PATTERN.match(lines[i]) and lines[i] != "TF":
                cm = CHOICE_PATTERN.match(lines[i])
                if cm:
                    _, text = cm.groups()
                    if lines[i].startswith("*"): correct_idx = len(choices)
                    choices.append(text.strip())
                i += 1
            if correct_idx is None:
                raise ValueError(f"No correct option marked in: {prompt}")
            questions.append(Question("mcq", prompt, choices, correct_idx))
            continue
        i += 1
    return questions

# -------------------- QTI Builders --------------------
def mattext(parent, text):
    material = etree.SubElement(parent, "material")
    mt = etree.SubElement(material, "mattext", texttype="text/plain")
    mt.text = text
    return material

def build_mc_item(item_id, title, prompt, choices, correct_index):
    item = etree.Element("item", ident=item_id, title=title)
    presentation = etree.SubElement(item, "presentation")
    mattext(presentation, prompt)
    response_lid = etree.SubElement(presentation, "response_lid", ident="response1", rcardinality="Single")
    render_choice = etree.SubElement(response_lid, "render_choice")

    choice_idents = []
    for idx, choice in enumerate(choices):
        cid = f"opt{idx+1}"
        choice_idents.append(cid)
        rl = etree.SubElement(render_choice, "response_label", ident=cid)
        mattext(rl, choice)

    resprocessing = etree.SubElement(item, "resprocessing")
    outcomes = etree.SubElement(resprocessing, "outcomes")
    etree.SubElement(outcomes, "decvar", varname="SCORE", vartype="Decimal", minvalue="0", maxvalue="100")
    respcondition = etree.SubElement(resprocessing, "respcondition", **{"continue": "No"})
    cv = etree.SubElement(respcondition, "conditionvar")
    etree.SubElement(cv, "varequal", respident="response1").text = choice_idents[correct_index]
    etree.SubElement(respcondition, "setvar", varname="SCORE", action="Set").text = "100"
    return item

def build_tf_item(item_id, title, prompt, correct_tf):
    choices = ["True", "False"]
    correct_index = 0 if correct_tf == "True" else 1
    return build_mc_item(item_id, title, prompt, choices, correct_index)

def build_assessment(questions, title):
    root = etree.Element("questestinterop")
    assessment = etree.SubElement(root, "assessment", ident=str(uuid4()), title=title)
    section = etree.SubElement(assessment, "section", ident="root_section")
    for idx, q in enumerate(questions, start=1):
        item_id = f"Q{idx}-{uuid4()}"
        if q.qtype == "mcq":
            item = build_mc_item(item_id, f"Question {idx}", q.prompt, q.choices, q.correct)
        elif q.qtype == "tf":
            item = build_tf_item(item_id, f"Question {idx}", q.prompt, q.correct)
        section.append(item)
    return etree.tostring(root, pretty_print=True, xml_declaration=True, encoding="UTF-8")

def build_manifest(main_href="assessment.xml"):
    manifest = etree.Element("manifest", identifier=f"MANIFEST-{uuid4()}")
    etree.SubElement(manifest, "organizations")
    resources = etree.SubElement(manifest, "resources")
    res = etree.SubElement(resources, "resource", identifier="RES-1", type="imsqti_xmlv1p1", href=main_href)
    etree.SubElement(res, "file", href=main_href)
    return etree.tostring(manifest, pretty_print=True, xml_declaration=True, encoding="UTF-8")

def write_zip(outzip: Path, assessment_xml, manifest_xml):
    with zipfile.ZipFile(str(outzip), "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("assessment.xml", assessment_xml)
        zf.writestr("imsmanifest.xml", manifest_xml)

# -------------------- Main --------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("-d", "--directory", type=Path, default=Path("."), help="Folder to scan for docx files")
    args = ap.parse_args()

    files = sorted(args.directory.glob("*_modified_questions.docx"))
    if not files:
        print("No files matching '*_modified_questions.docx' found.")
        return

    for file in files:
        print(f"Processing: {file.name}")
        qs = load_questions(file)
        assessment_xml = build_assessment(qs, file.stem)
        manifest_xml = build_manifest("assessment.xml")
        outzip = file.with_suffix(".zip")
        write_zip(outzip, assessment_xml, manifest_xml)
        print(f"Created: {outzip.name}")

if __name__ == "__main__":
    main()
