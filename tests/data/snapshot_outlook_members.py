"""Write every member name in Outlook's type library to tests/data/outlook_members.json.

test_com_member_names.py checks bridge.py against this snapshot, so CI can catch a COM
member Outlook doesn't have without a running Outlook. Rerun it on Windows, in mailtool's
own environment, after adding a member the test rejects that Outlook does have:

    uv run python tests/data/snapshot_outlook_members.py
"""

import inspect
import json
import pathlib
import sys

from win32com.client import gencache

OUTLOOK_TYPELIB = ("{00062FFF-0000-0000-C000-000000000046}", 0, 9, 6)
SNAPSHOT = pathlib.Path(__file__).resolve().parent / "outlook_members.json"


def outlook_members():
    module = gencache.EnsureModule(*OUTLOOK_TYPELIB)
    if module is None:
        sys.exit("Outlook's type library isn't registered on this machine")
    names = set()
    for _, cls in inspect.getmembers(module, inspect.isclass):
        names |= set(getattr(cls, "_prop_map_get_", {}))
        names |= set(getattr(cls, "_prop_map_put_", {}))
        names |= {
            name
            for name, value in vars(cls).items()
            if name[:1].isupper() and callable(value)
        }
    return sorted(names)


def main():
    if len(sys.argv) > 1:
        sys.exit(__doc__)
    names = outlook_members()
    SNAPSHOT.write_text(
        json.dumps(names, indent=0) + "\n", encoding="utf-8", newline="\n"
    )
    print(f"wrote {len(names)} members to {SNAPSHOT}")


if __name__ == "__main__":
    main()
