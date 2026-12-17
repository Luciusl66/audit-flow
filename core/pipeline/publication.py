"""Keep all staged files on the output volume until validation is complete."""

from contextlib import contextmanager
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from uuid import uuid4

from core.run_lock import run_lock
from core.schema import AuditError


def review_name(name):
    path = Path(name)
    return path.with_stem(f"{path.stem}（待复核）")


@contextmanager
def staging_area(output, single_name):
    if single_name:
        claim = output / f".claim-{Path(single_name).stem.lower()}"
        busy = "同名底稿正在生成。"
    else:
        claim = output / ".claim-00_master_tb"
        busy = "另一个批量底稿任务正在生成。"
    with run_lock(claim, busy):
        if single_name:
            approved = output / single_name
            if any(os.path.lexists(path) for path in (approved, review_name(approved))):
                raise AuditError("同名底稿或待复核底稿已存在。")
        with TemporaryDirectory(prefix=".run-", dir=output) as directory:
            yield Path(directory)


def publish_single(output, source, name, passed):
    destination = output / name
    if not passed:
        destination = review_name(destination)
    if os.name == "nt":
        source.rename(destination)
    else:
        os.link(source, destination)
    return destination


def publish_batch(output, staged, passed, scratch):
    names = [(source, Path(name) if passed else review_name(name)) for source, name in staged]
    folder = scratch / "publish"
    folder.mkdir()
    for source, name in names:
        source.rename(folder / name)
    destination = output / f"批次_{uuid4().int % 10**16:016d}"
    if os.path.lexists(destination):
        raise AuditError("批次目录已存在，请重试。")
    # The scratch directory and destination are on the same filesystem.
    folder.rename(destination)
    return [destination / name for _, name in names]
