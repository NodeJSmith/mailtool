"""
Inbox rules: unit tests with fake COM objects, plus one live round trip.
"""

import contextlib
import json
import sys
from types import SimpleNamespace

import pytest

from mailtool import cli
from mailtool.bridge import (
    DISPATCH_PROPERTYPUTREF,
    MailtoolError,
    OutlookBridge,
    rule_to_dict,
)

from .conftest import TEST_PREFIX

DELETED_ITEMS_ID = "deleted-items-id"


class FakeOleObj:
    """Records IDispatch::Invoke calls; a by-reference put of Folder sets it.

    `value` is the folder's own _oleobj_, whose `owner` points back at the
    FakeFolder, the way set_com_ref passes the raw IDispatch."""

    def __init__(self, owner):
        self.owner = owner
        self.invokes = []

    def GetIDsOfNames(self, name):  # noqa: N802 - mirrors Outlook COM API
        return {"Folder": 7}[name]

    def Invoke(self, dispid, lcid, flags, result_wanted, value):  # noqa: N802 - mirrors Outlook COM API
        self.invokes.append((dispid, flags, value))
        if flags == DISPATCH_PROPERTYPUTREF:
            self.owner.Folder = value.owner


class FakeFolder:
    """A mail folder in a store whose Deleted Items folder has DELETED_ITEMS_ID."""

    def __init__(self, path, entry_id="folder-id"):
        self.FolderPath = path
        self.EntryID = entry_id
        self._oleobj_ = SimpleNamespace(owner=self)
        self.Store = SimpleNamespace(
            GetDefaultFolder=lambda kind: SimpleNamespace(EntryID=DELETED_ITEMS_ID)
        )
        self.Session = SimpleNamespace(CompareEntryIDs=lambda a, b: a == b)


class FakeMoveAction:
    """Like pywin32's late binding: a plain `Folder = x` assignment is lost."""

    def __init__(self):
        self.Enabled = False
        self._folder = None
        self._oleobj_ = FakeOleObj(self)

    @property
    def Folder(self):  # noqa: N802 - mirrors Outlook COM API
        return self._folder

    @Folder.setter
    def Folder(self, value):  # noqa: N802 - mirrors Outlook COM API
        if isinstance(value, FakeFolder):
            self._folder = value


def text_condition(attr):
    return SimpleNamespace(Enabled=False, **{attr: None})


class FakeRule:
    def __init__(self, name, order=1):
        self.Name = name
        self.Enabled = False
        self.ExecutionOrder = order
        self.IsLocalRule = False
        self.Conditions = SimpleNamespace(
            SenderAddress=text_condition("Address"), Subject=text_condition("Text")
        )
        self.Exceptions = SimpleNamespace(Subject=text_condition("Text"))
        self.Actions = SimpleNamespace(
            MoveToFolder=FakeMoveAction(),
            Delete=SimpleNamespace(Enabled=False),
            Stop=SimpleNamespace(Enabled=False),
        )
        self.executed = []

    def Execute(self, show_progress, folder, include_subfolders, option):  # noqa: N802 - mirrors Outlook COM API
        self.executed.append(folder)
        folder.Items.Count -= 1


class FakeRules(list):
    def __init__(self, *rules, fail_save=False):
        super().__init__(rules)
        self.fail_save = fail_save
        self.saves = 0

    def Create(self, name, rule_type):  # noqa: N802 - mirrors Outlook COM API
        rule = FakeRule(name, order=len(self) + 1)
        self.append(rule)
        return rule

    def Remove(self, name):  # noqa: N802 - mirrors Outlook COM API
        self[:] = [r for r in self if r.Name != name]

    def Save(self, show_progress):  # noqa: N802 - mirrors Outlook COM API
        if self.fail_save:
            raise RuntimeError("One or more rules cannot be saved")
        self.saves += 1


def fake_bridge(rules, folders=None):
    """An OutlookBridge whose rules and folders come from fakes, not Outlook."""
    bridge = OutlookBridge.__new__(OutlookBridge)
    folders = folders if folders is not None else {}
    bridge.get_rules = lambda: rules
    bridge.get_folder_by_name = lambda folder_name: folders.get(folder_name)
    return bridge


@pytest.mark.unit
def test_create_rule_sets_folder_by_reference():
    rules = FakeRules()
    target = FakeFolder("\\\\me\\Inbox\\Alerts\\CDCT")
    bridge = fake_bridge(rules, {"Inbox\\Alerts\\CDCT": target})

    result = bridge.create_rule(
        "CDCT large copy",
        ["Orion-Data-Copy-Hub@orion.com"],
        subject=["Large Copy Notice"],
        except_subject=["Failure"],
        move_to="Inbox\\Alerts\\CDCT",
    )

    move = rules[0].Actions.MoveToFolder
    assert move._oleobj_.invokes == [(7, DISPATCH_PROPERTYPUTREF, target._oleobj_)]
    assert rules.saves == 1
    assert result == {
        "name": "CDCT large copy",
        "enabled": True,
        "order": 1,
        "local_only": False,
        "from": ["Orion-Data-Copy-Hub@orion.com"],
        "subject": ["Large Copy Notice"],
        "except_subject": ["Failure"],
        "move_to": "\\\\me\\Inbox\\Alerts\\CDCT",
        "delete": False,
    }


@pytest.mark.unit
def test_create_rule_delete_action():
    rules = FakeRules()
    result = fake_bridge(rules).create_rule(
        "Scheduler noise", ["oriondba@orion.com"], subject=["a b c"], delete=True
    )
    assert result["delete"] is True
    assert result["move_to"] is None


@pytest.mark.unit
@pytest.mark.parametrize(
    ("kwargs", "message"),
    [
        ({"from_addresses": []}, "at least one sender"),
        ({"move_to": None, "delete": False}, "exactly one action"),
        ({"move_to": "X", "delete": True}, "exactly one action"),
    ],
)
def test_create_rule_rejects_bad_arguments(kwargs, message):
    args = {"from_addresses": ["a@b.c"], "move_to": None, "delete": True} | kwargs
    with pytest.raises(MailtoolError, match=message):
        fake_bridge(FakeRules()).create_rule("r", **args)


@pytest.mark.unit
def test_create_rule_refuses_existing_name():
    with pytest.raises(MailtoolError, match="already exists"):
        fake_bridge(FakeRules(FakeRule("dup"))).create_rule(
            "dup", ["a@b.c"], delete=True
        )


@pytest.mark.unit
def test_failed_save_raises_and_drops_the_unsaved_rule():
    rules = FakeRules(fail_save=True)
    with pytest.raises(MailtoolError, match="Saving inbox rule 'r' failed"):
        fake_bridge(rules).create_rule("r", ["a@b.c"], delete=True)
    assert list(rules) == []


@pytest.mark.unit
def test_bare_missing_folder_name_is_an_error():
    with pytest.raises(MailtoolError, match="Folder not found: Nowhere"):
        fake_bridge(FakeRules()).create_rule("r", ["a@b.c"], move_to="Nowhere")


class FakeFolderTree:
    """A folder with named children that can grow, for _ensure_folder."""

    def __init__(self, name):
        self.Name = name
        self.Folders = FakeChildren()


class FakeChildren(list):
    def __getitem__(self, key):
        if isinstance(key, str):
            raise KeyError(key)
        return super().__getitem__(key)

    def Add(self, name):  # noqa: N802 - mirrors Outlook COM API
        child = FakeFolderTree(name)
        self.append(child)
        return child


@pytest.mark.unit
def test_missing_folder_path_is_created_under_the_account_root():
    root = FakeFolderTree("me")
    inbox = root.Folders.Add("Inbox")
    bridge = fake_bridge(FakeRules())
    bridge._get_root = lambda: root

    folder, created = bridge._ensure_folder("Inbox\\Alerts\\CDCT")

    assert created is True
    assert [f.Name for f in inbox.Folders] == ["Alerts"]
    assert folder is inbox.Folders[0].Folders[0]
    assert folder.Name == "CDCT"


@pytest.mark.unit
def test_run_rule_reports_counts():
    rule = FakeRule("r")
    inbox = SimpleNamespace(Items=SimpleNamespace(Count=10))
    bridge = fake_bridge(FakeRules(rule))
    bridge._resolve_folder = lambda folder: (inbox, folder)
    assert bridge.run_rule("r") == {
        "name": "r",
        "folder": "Inbox",
        "items_before": 10,
        "items_after": 9,
    }
    assert rule.executed == [inbox]


@pytest.mark.unit
def test_delete_and_run_require_an_existing_rule():
    bridge = fake_bridge(FakeRules())
    with pytest.raises(MailtoolError, match="No inbox rule named 'gone'"):
        bridge.delete_rule("gone")
    with pytest.raises(MailtoolError, match="No inbox rule named 'gone'"):
        bridge.run_rule("gone")


@pytest.mark.unit
def test_rule_to_dict_reports_a_move_to_deleted_items_as_delete():
    """Exchange saves a delete action as a move to Deleted Items."""
    rule = FakeRule("noise")
    move = rule.Actions.MoveToFolder
    move.Enabled = True
    move.Folder = FakeFolder("\\\\me\\Deleted Items", entry_id=DELETED_ITEMS_ID)

    described = rule_to_dict(rule)

    assert described["delete"] is True
    assert described["move_to"] is None


@pytest.mark.unit
def test_rule_to_dict_reports_disabled_conditions_as_empty():
    rule = FakeRule("plain")
    rule.Conditions.Subject.Text = ("ignored",)
    assert rule_to_dict(rule)["subject"] == []


@pytest.mark.unit
def test_cli_rules_create_passes_flags(monkeypatch, capsys):
    calls = {}

    class StubBridge:
        def create_rule(self, name, from_addresses, **kwargs):
            calls.update(name=name, from_addresses=from_addresses, **kwargs)
            return {"name": name}

    argv = [
        "mailtool",
        "rules",
        "create",
        "--name",
        "n",
        "--from",
        "a@b.c",
        "--from",
        "d@e.f",
        "--subject",
        "Successfully Scheduled a new flow run",
        "--except-subject",
        "Refused",
        "--delete",
    ]
    monkeypatch.setattr(sys, "argv", argv)
    monkeypatch.setattr(sys, "platform", "win32")
    monkeypatch.setattr(cli, "_check_pywin32", lambda: None)
    monkeypatch.setattr(cli, "OutlookBridge", StubBridge)
    cli.main()

    assert calls == {
        "name": "n",
        "from_addresses": ["a@b.c", "d@e.f"],
        "subject": ["Successfully Scheduled a new flow run"],
        "except_subject": ["Refused"],
        "move_to": None,
        "delete": True,
    }
    assert json.loads(capsys.readouterr().out)["status"] == "success"


@pytest.mark.unit
def test_cli_rules_create_needs_an_action(monkeypatch, capsys):
    argv = ["mailtool", "rules", "create", "--name", "n", "--from", "a@b.c"]
    monkeypatch.setattr(sys, "argv", argv)
    monkeypatch.setattr(sys, "platform", "win32")
    monkeypatch.setattr(cli, "_check_pywin32", lambda: None)
    with pytest.raises(SystemExit) as exc:
        cli.main()
    assert exc.value.code == 2


def test_live_delete_rule_reads_back_as_delete(bridge):
    """Outlook keeps a delete action as a move to Deleted Items; list_rules hides that."""
    name = f"{TEST_PREFIX}delete rule"
    try:
        rule = bridge.create_rule(
            name, ["nobody@example.invalid"], subject=["mailtool live"], delete=True
        )
        assert rule["delete"] is True
        assert rule["move_to"] is None
    finally:
        with contextlib.suppress(MailtoolError):
            bridge.delete_rule(name)


def test_live_rule_round_trip(bridge):
    """Create a rule moving to a new folder, check Outlook kept the folder, delete it."""
    name = f"{TEST_PREFIX}rule round trip"
    folder_path = f"Inbox\\{TEST_PREFIX}rules"
    try:
        rule = bridge.create_rule(
            name,
            ["nobody@example.invalid"],
            subject=["mailtool live rule test"],
            except_subject=["never"],
            move_to=folder_path,
        )
        assert rule["move_to"].endswith(f"\\Inbox\\{TEST_PREFIX}rules")
        assert rule["local_only"] is False
        assert rule["created_folder"] == folder_path
        listed = [r for r in bridge.list_rules() if r["name"] == name]
        assert listed
        assert listed[0]["subject"] == ["mailtool live rule test"]
        assert bridge.delete_rule(name) is True
        assert all(r["name"] != name for r in bridge.list_rules())
    finally:
        with contextlib.suppress(MailtoolError):
            bridge.delete_rule(name)
        folder = bridge.get_folder_by_name(folder_path)
        if folder is not None:
            folder.Delete()
