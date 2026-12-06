"""Public smoke tests for the OOXML macro package exercise."""

from __future__ import annotations

import pytest

from docxmacro import (
    CT_DOCM,
    CT_DOCX,
    CT_PNG,
    CT_RELS,
    CT_VBA,
    CT_XML,
    REL_IMAGE,
    REL_VBA,
    STAGES,
    check_package,
    content_type_of,
    macro_state,
    parse_package,
    profile,
    relationships,
    resolve_target,
)


def rel(source, identifier, kind, target, mode="Internal"):
    return {
        "source": source,
        "id": identifier,
        "type": kind,
        "target": target,
        "mode": mode,
    }


def package(parts, overrides, rels, main="/word/document.xml", defaults=None):
    return {
        "content_types": {
            "defaults": dict(
                defaults
                if defaults is not None
                else {"rels": CT_RELS, "xml": CT_XML, "png": CT_PNG}
            ),
            "overrides": dict(overrides),
        },
        "parts": list(parts),
        "rels": list(rels),
        "main": main,
    }


def docm():
    return package(
        ["/word/document.xml", "/word/vbaProject.bin"],
        {"/word/document.xml": CT_DOCM, "/word/vbaProject.bin": CT_VBA},
        [rel("/word/document.xml", "rId1", REL_VBA, "vbaProject.bin")],
    )


def docx():
    return package(["/word/document.xml"], {"/word/document.xml": CT_DOCX}, [])


def test_profile_and_content_type_defaults():
    prof = profile()
    assert prof["stages"] == list(STAGES)
    assert prof["max_parts"] == 8
    document = docm()
    document["parts"].append("/word/media/image1.png")
    assert content_type_of(document, "/word/vbaProject.bin") == CT_VBA
    assert content_type_of(document, "/word/media/image1.png") == CT_PNG
    assert check_package(document)["state"] == "valid"
    with pytest.raises(ValueError):
        profile("loose")


def test_part_names_and_uniqueness():
    duplicate = package(
        ["/word/document.xml", "/word/document.xml"],
        {"/word/document.xml": CT_DOCX},
        [],
    )
    with pytest.raises(ValueError):
        parse_package(duplicate)
    traversal = package(
        ["/word/document.xml", "/word/../secret.xml"],
        {"/word/document.xml": CT_DOCX},
        [],
    )
    with pytest.raises(ValueError):
        parse_package(traversal)
    assert parse_package(docm())["main"] == "/word/document.xml"


def test_relationship_target_resolution():
    assert resolve_target("/word/document.xml", "media/a.png") == "/word/media/a.png"
    assert resolve_target("/word/document.xml", "/media/a.png") == "/media/a.png"
    ghost = docm()
    ghost["rels"].append(rel("/word/document.xml", "rId2", REL_IMAGE, "media/ghost.png"))
    with pytest.raises(ValueError):
        parse_package(ghost)
    assert relationships(docm(), "/word/document.xml")[0]["id"] == "rId1"


def test_relationship_identifiers_are_unique():
    clash = docm()
    clash["parts"].append("/word/media/image1.png")
    clash["rels"].append(rel("/word/document.xml", "rId1", REL_IMAGE, "media/image1.png"))
    with pytest.raises(ValueError):
        parse_package(clash)
    assert len(parse_package(docm())["rels"]) == 1


def test_main_part_needs_a_content_type_override():
    plain = package(["/word/document.xml"], {"/word/document.xml": CT_DOCX}, [], main="/word/main.xml")
    with pytest.raises(ValueError):
        parse_package(plain)
    no_override = package(
        ["/word/document.xml"],
        {"/word/other.xml": CT_DOCX},
        [],
    )
    with pytest.raises(ValueError):
        parse_package(no_override)
    assert macro_state(docm()) == {
        "macro": True,
        "vba": "/word/vbaProject.bin",
        "main_type": CT_DOCM,
    }
    assert macro_state(docx())["macro"] is False