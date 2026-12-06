"""OOXML package gate: content types, parts, relationships and macro coupling."""

from __future__ import annotations

ERROR = "invalid ooxml package"
STAGES = ("content_types", "parts", "rels", "macro", "policy")
POLICIES = ("strict", "relaxed")
DEFAULT_POLICY = "strict"
CT_DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
CT_DOCM = "application/vnd.ms-word.document.macroEnabled.main+xml"
CT_VBA = "application/vnd.ms-office.vbaProject"
CT_RELS = "application/vnd.openxmlformats-package.relationships+xml"
CT_XML = "application/xml"
CT_PNG = "image/png"
CONTENT_TYPES = (CT_DOCX, CT_DOCM, CT_VBA, CT_RELS, CT_XML, CT_PNG)
REL_VBA = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
REL_HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
REL_TYPES = (REL_VBA, REL_IMAGE, REL_HYPERLINK)
MODES = ("Internal", "External")
MAX_PARTS = 8
MAX_RELS = 8
MAX_DEFAULTS = 6
MAX_OVERRIDES = 6
MAX_PATH = 64
MAX_TARGET = 128


class Reject(ValueError):
    """Validation failure that remembers the stage which rejected the input."""

    def __init__(self, stage):
        super().__init__(ERROR)
        self.stage = stage


def _count(value, low, high, stage):
    if not isinstance(value, int) or isinstance(value, bool):
        raise Reject(stage)
    if not low <= value <= high:
        raise Reject(stage)
    return value


def _ascii(value, low, high, stage):
    if not isinstance(value, str):
        raise Reject(stage)
    if not low <= len(value) <= high:
        raise Reject(stage)
    if not value.isascii():
        raise Reject(stage)
    return value


def _part(value, stage):
    text = _ascii(value, 2, MAX_PATH, stage)
    if not text.startswith("/"):
        raise Reject(stage)
    if "\\" in text:
        raise Reject(stage)
    if ".." in text.split("/"):
        raise Reject(stage)
    return text


def profile(policy=DEFAULT_POLICY):
    """Report the vocabulary, the stage order and the package budgets."""
    if policy not in POLICIES:
        raise ValueError(ERROR)
    return {
        "policy": policy,
        "policies": list(POLICIES),
        "stages": list(STAGES),
        "content_types": list(CONTENT_TYPES),
        "relationships": list(REL_TYPES),
        "modes": list(MODES),
        "max_parts": MAX_PARTS,
        "max_rels": MAX_RELS,
    }


def resolve_target(source, target):
    """Resolve a relationship target against its source part."""
    base = _part(source, "rels")
    raw = _ascii(target, 1, MAX_TARGET, "rels")
    if raw.startswith("/"):
        candidate = raw
    else:
        candidate = base.rsplit("/", 1)[0] + "/" + raw
    pieces = []
    for piece in candidate.split("/"):
        if piece in ("", "."):
            continue
        if piece == "..":
            raise Reject("rels")
        pieces.append(piece)
    return "/" + "/".join(pieces)


def parse_package(package):
    """Validate content types, part names, relationships and the main part."""
    if not isinstance(package, dict):
        raise Reject("content_types")
    if set(package) != {"content_types", "parts", "rels", "main"}:
        raise Reject("content_types")
    types = package["content_types"]
    if not isinstance(types, dict) or set(types) != {"defaults", "overrides"}:
        raise Reject("content_types")
    defaults = types["defaults"]
    if not isinstance(defaults, dict) or not 1 <= len(defaults) <= MAX_DEFAULTS:
        raise Reject("content_types")
    for extension, value in defaults.items():
        if not isinstance(extension, str) or not 1 <= len(extension) <= 8:
            raise Reject("content_types")
        if extension != extension.lower() or not extension.isalnum():
            raise Reject("content_types")
        if value not in CONTENT_TYPES:
            raise Reject("content_types")
    overrides = types["overrides"]
    if not isinstance(overrides, dict) or not 1 <= len(overrides) <= MAX_OVERRIDES:
        raise Reject("content_types")
    for name, value in overrides.items():
        _part(name, "content_types")
        if value not in CONTENT_TYPES:
            raise Reject("content_types")

    parts = package["parts"]
    if not isinstance(parts, list) or not 1 <= len(parts) <= MAX_PARTS:
        raise Reject("parts")
    seen = []
    for item in parts:
        name = _part(item, "parts")
        if name in seen:
            raise Reject("parts")
        seen.append(name)
    main = package["main"]
    _part(main, "parts")
    if main not in seen:
        raise Reject("parts")
    if main not in overrides:
        raise Reject("content_types")
    if overrides[main] not in (CT_DOCX, CT_DOCM):
        raise Reject("content_types")

    rels = package["rels"]
    if not isinstance(rels, list) or len(rels) > MAX_RELS:
        raise Reject("rels")
    kept = []
    used = {}
    for raw in rels:
        if not isinstance(raw, dict):
            raise Reject("rels")
        if set(raw) != {"source", "id", "type", "target", "mode"}:
            raise Reject("rels")
        source = _part(raw["source"], "rels")
        if source not in seen:
            raise Reject("rels")
        identifier = _ascii(raw["id"], 4, 16, "rels")
        if identifier in used.setdefault(source, []):
            raise Reject("rels")
        used[source].append(identifier)
        if raw["type"] not in REL_TYPES:
            raise Reject("rels")
        if raw["mode"] not in MODES:
            raise Reject("rels")
        target = _ascii(raw["target"], 1, MAX_TARGET, "rels")
        if raw["mode"] == "Internal":
            resolved = resolve_target(source, target)
            if resolved not in seen:
                raise Reject("rels")
        kept.append(
            {
                "source": source,
                "id": identifier,
                "type": raw["type"],
                "target": target,
                "mode": raw["mode"],
            }
        )
    return {
        "defaults": dict(defaults),
        "overrides": dict(overrides),
        "parts": seen,
        "main": main,
        "rels": kept,
    }


def content_type_of(package, part):
    """Content type of one part: override first, then the extension default."""
    state = parse_package(package)
    name = _part(part, "content_types")
    if name in state["overrides"]:
        return state["overrides"][name]
    extension = name.rsplit(".", 1)[-1].lower() if "." in name else ""
    return state["defaults"].get(extension, CT_XML)


def relationships(package, source):
    """Relationships declared by one source part."""
    state = parse_package(package)
    name = _part(source, "rels")
    return [dict(item) for item in state["rels"] if item["source"] == name]


def macro_state(package):
    """Decide whether the package is macro enabled and which part holds the VBA."""
    state = parse_package(package)
    main_type = state["overrides"].get(state["main"], CT_XML)
    vba = [
        name
        for name in state["parts"]
        if content_type_of(package, name) == CT_VBA
    ]
    if vba and main_type != CT_DOCM:
        raise Reject("macro")
    if main_type == CT_DOCM and not vba:
        raise Reject("macro")
    if vba:
        targets = {
            resolve_target(state["main"], item["target"])
            for item in state["rels"]
            if item["source"] == state["main"]
            and item["type"] == REL_VBA
            and item["mode"] == "Internal"
        }
        for name in vba:
            if name not in targets:
                raise Reject("macro")
    return {
        "macro": bool(vba),
        "vba": vba[0] if vba else None,
        "main_type": main_type,
    }


def _reject(stage, reason, policy):
    return {
        "state": "rejected",
        "stage": stage,
        "reason": reason,
        "stages": list(STAGES[: STAGES.index(stage) + 1]),
        "policy": policy,
        "main_type": "",
        "parts": 0,
        "rels": 0,
        "vba": None,
        "external": 0,
    }


def check_package(package, policy=DEFAULT_POLICY):
    """Run content types, parts, rels, macro coupling and external policy."""
    if policy not in POLICIES:
        raise ValueError(ERROR)
    reasons = {
        "content_types": "content_type_gap",
        "parts": "part_path",
        "rels": "relationship",
        "macro": "macro_coupling",
    }
    try:
        state = parse_package(package)
        coupling = macro_state(package)
    except Reject as exc:
        return _reject(exc.stage, reasons[exc.stage], policy)
    external = [item for item in state["rels"] if item["mode"] == "External"]
    if policy == "strict" and external:
        return _reject("policy", "external_policy", policy)
    if policy == "relaxed":
        for item in external:
            if item["type"] != REL_HYPERLINK:
                return _reject("policy", "external_policy", policy)
    return {
        "state": "valid",
        "stage": "policy",
        "reason": "",
        "stages": list(STAGES),
        "policy": policy,
        "main_type": coupling["main_type"],
        "parts": len(state["parts"]),
        "rels": len(state["rels"]),
        "vba": coupling["vba"],
        "external": len(external),
    }