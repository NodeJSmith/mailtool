"""Every Outlook COM member bridge.py names must exist in Outlook's type library.

pywin32's late binding resolves names only when the line runs, and `_safe_get_attr` turns
a missing name into its default, so a misspelled or invented member passes every unit test
that uses a hand-written fake. tests/data/outlook_members.json is a snapshot of Outlook's
type library (tests/data/snapshot_outlook_members.py), so this runs without Outlook.

It catches a name that exists on no Outlook class. It can't tell whether a real member
belongs to the object it's used on (`attachment.Subject` passes), and it doesn't check
lowercase names, `[Field]` names inside Restrict filters, or names built at runtime.

The check is case-sensitive although Outlook isn't, so names keep Outlook's own spelling.
"""

import ast
import json
import pathlib

import pytest

ROOT = pathlib.Path(__file__).resolve().parent.parent
BRIDGE = ROOT / "src" / "mailtool" / "bridge.py"
SNAPSHOT = ROOT / "tests" / "data" / "outlook_members.json"

# Capitalized names in bridge.py that aren't Outlook members.
NOT_OUTLOOK = {
    "Dispatch": "win32com.client.Dispatch",
    "GetActiveObject": "win32com.client.GetActiveObject",
    "GetIDsOfNames": "IDispatch, on a COM object's _oleobj_",
    "Invoke": "IDispatch, on a COM object's _oleobj_",
    "IGNORECASE": "re.IGNORECASE",
}

# Calls whose second argument names a COM member: _safe_get_attr(obj, "Name", default).
NAME_ARG_CALLS = {
    "_safe_get_attr",
    "getattr",
    "hasattr",
    "setattr",
    "set_com_ref",
    "texts",
}


def annotation_nodes(tree):
    """Every node inside a type annotation; annotations never reach COM."""
    annotations = []
    for node in ast.walk(tree):
        if isinstance(node, ast.arg | ast.AnnAssign) and node.annotation is not None:
            annotations.append(node.annotation)
        elif isinstance(node, ast.FunctionDef | ast.AsyncFunctionDef) and node.returns:
            annotations.append(node.returns)
    return {id(n) for a in annotations for n in ast.walk(a)}


def com_member_names(source):
    """Capitalized attribute names outside annotations, plus member names passed as
    strings to getattr-style calls."""
    tree = ast.parse(source)
    skip = annotation_nodes(tree)
    names = set()
    for node in ast.walk(tree):
        if id(node) in skip:
            continue
        if isinstance(node, ast.Attribute) and node.attr[:1].isupper():
            names.add(node.attr)
        elif isinstance(node, ast.Call):
            func = node.func
            called = (
                func.attr
                if isinstance(func, ast.Attribute)
                else getattr(func, "id", None)
            )
            if called in NAME_ARG_CALLS and len(node.args) >= 2:
                arg = node.args[1]
                if (
                    isinstance(arg, ast.Constant)
                    and isinstance(arg.value, str)
                    and arg.value[:1].isupper()
                ):
                    names.add(arg.value)
    return names


@pytest.mark.unit
def test_bridge_uses_only_outlook_members():
    outlook = set(json.loads(SNAPSHOT.read_text(encoding="utf-8")))

    unknown = sorted(
        com_member_names(BRIDGE.read_text(encoding="utf-8"))
        - outlook
        - set(NOT_OUTLOOK)
    )

    assert unknown == [], f"not in Outlook's type library: {unknown}"


@pytest.mark.unit
def test_finds_attribute_and_string_member_names():
    source = (
        'item.Respond(4, True)\nself._safe_get_attr(a, "ContentType", None)\nre.compile("x")\n'
        "def f(m: re.Match[str]) -> re.Pattern[str]: x: re.Match = m"
    )

    assert com_member_names(source) == {"Respond", "ContentType"}


@pytest.mark.unit
def test_allowlist_holds_no_outlook_member():
    outlook = set(json.loads(SNAPSHOT.read_text(encoding="utf-8")))

    assert set(NOT_OUTLOOK) & outlook == set()
