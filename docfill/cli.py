"""Администрирование из командной строки (внутри контейнера или на сервере):

    python -m docfill.cli create-client "ООО Ромашка"
    python -m docfill.cli list-clients
    python -m docfill.cli rotate-key <id>
"""

from __future__ import annotations

import sys

from docfill import tenants


def main(argv: list[str]) -> int:
    if not argv:
        print(__doc__)
        return 2
    cmd, args = argv[0], argv[1:]
    if cmd == "create-client" and args:
        c, key = tenants.create(" ".join(args))
        print(f"id: {c.id}\nname: {c.name}\napi_key: {key}\n(ключ показан один раз — сохраните его)")
    elif cmd == "list-clients":
        for c in tenants.list_all():
            print(f"{c.id}  {c.key_prefix}…  {c.name}")
    elif cmd == "rotate-key" and args:
        key = tenants.rotate_key(args[0])
        print(f"api_key: {key}" if key else "нет такого клиента")
    else:
        print(__doc__)
        return 2
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
