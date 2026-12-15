"""Synthetic-only check inside the same unit as the interactive application."""
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory

from core.v2.boundary import protected_root, require
from core.v2.demo import demo


def verify():
    root = protected_root()
    # Repeat actual IPv4 and IPv6 socket-creation probes after exec.
    subprocess.run([sys.executable, "-I", "-B", "-c",
                    "import sys; sys.path.insert(0, '/opt/audit-flow'); "
                    "from core.v2.boundary import no_sockets; no_sockets()"], check=True, timeout=30)
    with TemporaryDirectory(dir=root) as tmp:
        batch, passed = demo(Path(tmp))
        require(passed and (batch / "001_底稿.xlsx").is_file())
    print("Protected synthetic run and inherited network policy verified.")
