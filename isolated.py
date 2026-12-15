"""Dedicated console entry point. Install in a root-owned, read-only deployment."""
from pathlib import Path
import sys

if __name__ == "__main__":
    if not sys.flags.isolated or Path(__file__).resolve().parent != Path("/opt/audit-flow"):
        raise SystemExit("请从受保护的专用环境启动。")
    sys.path.insert(0, "/opt/audit-flow")
    if sys.argv[1:] == ["selftest"]:
        from deploy.verify import verify
        verify()
        raise SystemExit(0)
    from core.v2.cli import main
    raise SystemExit(main(sys.argv[1:]))
