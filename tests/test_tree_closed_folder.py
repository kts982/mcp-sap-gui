"""A node in a closed folder: SAP GUI takes the click without an error and
may do nothing, so the folders above it are opened first."""

# ruff: noqa: N802 - the names are those of the SAP GUI Scripting API

from unittest.mock import MagicMock

import pytest

from mcp_sap_gui.sap_controller import SAPGUIController

TREE = "wnd[2]/shellcont/shell"


class FakeTree:
    """ROOT > GROUP > LEAF, and a leaf on the top level. As seen live, a
    selection or a double-click on a node nobody can see does nothing."""

    Id = TREE
    PARENT = {"ROOT": "", "GROUP": "ROOT", "LEAF": "GROUP", "TOP": ""}

    def __init__(self, open_folders=()):
        self.open, self.done = set(open_folders), []

    def GetParent(self, key):
        return self.PARENT[key]

    def GetHierarchyLevel(self, key):
        return 0 if self.PARENT[key] == "" else 1

    def IsFolderExpanded(self, key):
        return key in self.open

    def ExpandNode(self, key):
        self.open.add(key)
        self.done.append(("expand", key))

    def _seen(self, key):
        parent = self.PARENT[key]
        return not parent or parent in self.open and self._seen(parent)

    def _act(self, what, *args):
        if self._seen(args[0]):
            self.done.append((what, *args))

    def SelectNode(self, key):
        self._act("select", key)

    def SelectItem(self, key, item):
        self._act("select_item", key, item)

    def DoubleClickNode(self, key):
        self._act("double_click", key)

    def DoubleClickItem(self, key, item):
        self._act("double_click_item", key, item)

    def ClickLink(self, key, item):
        self._act("link", key, item)


@pytest.fixture
def act():
    controller = SAPGUIController.__new__(SAPGUIController)
    controller._require_session = MagicMock()
    controller._check_on_top = MagicMock()
    controller.get_screen_info = MagicMock(return_value={})

    def run(tree, name, *args):
        controller._find_element = MagicMock(return_value=tree)
        method = getattr(SAPGUIController, name)
        return getattr(method, "__wrapped__", method)(controller, TREE, *args)

    return run


@pytest.mark.parametrize("name, args, last", [
    ("select_tree_node", ("LEAF",), ("select", "LEAF")),
    ("double_click_tree_node", ("LEAF",), ("double_click", "LEAF")),
    ("double_click_tree_item", ("LEAF", "C1"), ("double_click_item", "LEAF", "C1")),
    ("click_tree_link", ("LEAF", "C1"), ("link", "LEAF", "C1")),
])
def test_the_closed_folders_above_are_opened_first(act, name, args, last):
    tree = FakeTree()
    result = act(tree, name, *args)
    assert tree.done[:2] == [("expand", "ROOT"), ("expand", "GROUP")]
    assert tree.done[-1] == last
    assert result["folders_opened"] == ["ROOT", "GROUP"]
    assert "error" not in result


def test_only_the_closed_ones(act):
    tree = FakeTree(open_folders=["ROOT"])
    assert act(tree, "double_click_tree_node", "LEAF")["folders_opened"] == ["GROUP"]
    assert ("expand", "ROOT") not in tree.done


@pytest.mark.parametrize("open_folders, key", [(["ROOT", "GROUP"], "LEAF"), ([], "TOP")])
def test_nothing_is_opened_for_a_node_on_the_screen(act, open_folders, key):
    tree = FakeTree(open_folders)
    result = act(tree, "double_click_tree_node", key)
    assert "folders_opened" not in result
    assert [step for step in tree.done if step[0] == "expand"] == []
    assert tree.done[-1] == ("double_click", key)


def test_the_folder_of_the_node_itself_stays_as_it_is(act):
    tree = FakeTree(open_folders=["ROOT"])
    result = act(tree, "double_click_tree_node", "GROUP")
    assert "folders_opened" not in result and "GROUP" not in tree.open


def test_a_tree_that_does_not_name_parents_gets_the_click_all_the_same(act):
    tree = FakeTree(open_folders=["ROOT", "GROUP"])
    tree.GetParent = MagicMock(side_effect=Exception("not supported"))
    assert act(tree, "double_click_tree_node", "LEAF")["status"] == "double_clicked"
    assert tree.done[-1] == ("double_click", "LEAF")
