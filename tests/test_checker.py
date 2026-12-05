import importlib.util
import pathlib
import re

import docx
from docx.shared import Pt

spec = importlib.util.spec_from_file_location(
    "a11y_check", pathlib.Path(__file__).resolve().parents[1] / "a11y_check.py")
a11y = importlib.util.module_from_spec(spec)
spec.loader.exec_module(a11y)


def run(path, exempt=False):
    r = a11y.R(str(path), exempt)
    a11y.check_docx(r)
    return {t for t, _ in r.fails}


def test_contrast_math():
    assert a11y.contrast("000000", "FFFFFF") > 20
    assert a11y.contrast("777777", "FFFFFF") < 4.5


def test_bare_docx_fails_title_and_headings(tmp_path):
    p = tmp_path / "bare.docx"
    d = docx.Document()
    d.add_paragraph("Hello")
    d.save(p)
    kinds = run(p)
    assert "ADA-TITLE" in kinds and "ADA-HEADINGS" in kinds


def test_small_font_and_low_contrast_fail(tmp_path):
    p = tmp_path / "small.docx"
    d = docx.Document()
    d.core_properties.title = "T"
    d.add_heading("Heading", 1)
    run_ = d.add_paragraph().add_run("tiny pale text")
    run_.font.size = Pt(8)
    run_.font.color.rgb = docx.shared.RGBColor(0xAA, 0xAA, 0xAA)
    d.save(p)
    kinds = run(p)
    assert "ADA-FONT" in kinds and "ADA-CONTRAST" in kinds


def test_forbidden_text_and_exemption(tmp_path):
    a11y.FORBID[:] = [(re.compile(r"\b\d{10}\b"), "10-digit ID")]
    try:
        p = tmp_path / "id.docx"
        d = docx.Document()
        d.core_properties.title = "T"
        d.add_heading("Heading", 1)
        d.add_paragraph("Ref 1234567890 inside.")
        d.save(p)
        assert "FORBIDDEN-TEXT" in run(p)
        assert "FORBIDDEN-TEXT" not in run(p, exempt=True)
    finally:
        a11y.FORBID[:] = []
