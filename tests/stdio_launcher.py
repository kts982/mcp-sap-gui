"""Start the server as ``python -m mcp_sap_gui.server`` does, with the user's
folder of the test's choice.

    python stdio_launcher.py APPDATA_FOLDER [machine-wide-file=FILE] [server options]

The server asks Windows for the AppData folder of the account it runs as
(``policy._account_appdata``) and reads no variable for it, so the
environment of a child process can no longer keep the rules of the PC the
suite runs on out of a test. This launcher replaces that lookup in the child
and then runs the server module as ``__main__``, which is what ``python -m``
does: the module the tools live in is ``__main__``, and
``mcp_sap_gui.server`` is not imported under its own name. That is the state
``tests/test_stdio_gate.py`` exists for.

The same for the registry value that names a machine-wide rules file
(``systems._machine_values``): the child sees a registry that names no file,
or the file the test gives.

Nothing else is replaced: the options, the environment, the ``.env`` file and
the transport are those of a server a client starts.
"""

import os
import runpy
import sys

LAUNCHER = os.path.abspath(__file__)
# Not a server option: the launcher takes it out of the arguments.
_MACHINE_FILE = "machine-wide-file="


def server_args(appdata, *options, machine_file=None) -> list[str]:
    """Arguments for ``sys.executable``: the server over stdio, with
    *appdata* as the AppData folder of the user and, when given,
    *machine_file* as the file the registry names."""
    named = [] if machine_file is None else [f"{_MACHINE_FILE}{machine_file}"]
    return [LAUNCHER, str(appdata), *named, *options]


def main() -> None:
    folder = sys.argv[1]
    # As under -m: the working directory leads the path, not this folder.
    if sys.path and os.path.abspath(sys.path[0]) == os.path.dirname(LAUNCHER):
        sys.path[0] = os.getcwd()

    from mcp_sap_gui import policy, systems

    policy._account_appdata = lambda: folder
    options = sys.argv[2:]
    named = []
    if options and options[0].startswith(_MACHINE_FILE):
        path = options.pop(0)[len(_MACHINE_FILE):]
        named = [("64-bit", path, 1), ("32-bit", path, 1)]
    systems._machine_values = lambda: named
    sys.argv = [sys.argv[0], *options]
    runpy.run_module("mcp_sap_gui.server", run_name="__main__", alter_sys=True)


if __name__ == "__main__":
    main()
