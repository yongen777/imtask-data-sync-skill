#!/usr/bin/env python3
"""从本地目录或 Windows UNC 共享目录抓取最新的稳定报表。"""
import argparse
import hashlib
import json
import shutil
import stat
import sys
import time
from fnmatch import fnmatch
from pathlib import Path
from tempfile import NamedTemporaryFile
from uuid import uuid4


TABLE_EXTENSIONS = {".csv", ".xlsx"}
QUIET_SECONDS = 1.5
CHUNK_BYTES = 1024 * 1024


def file_version(path: Path) -> tuple[int, int, int] | None:
    try:
        info = path.stat()
    except FileNotFoundError:
        return None
    if not stat.S_ISREG(info.st_mode):
        return None
    return info.st_mtime_ns, info.st_size, info.st_ino


def newest_table(watch_dir: Path, pattern: str, ignored: set[Path]) -> tuple[Path, tuple[int, int, int]] | None:
    candidates = []
    for path in watch_dir.iterdir():
        if path in ignored or path.name.startswith("~$"):
            continue
        # 只接受最终表格后缀，.tmp、.part 和 .crdownload 不参与排序。
        if path.suffix.lower() not in TABLE_EXTENSIONS or not fnmatch(path.name, pattern):
            continue
        version = file_version(path)
        if version is not None:
            candidates.append((path, version))
    return max(candidates, key=lambda item: (item[1][0], item[0].name), default=None)


def load_state(path: Path | None) -> dict:
    if path is None:
        return {}
    try:
        state = json.loads(path.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        return {}
    if not isinstance(state, dict) or not isinstance(state.get("sha256"), str):
        raise ValueError("状态文件须包含 sha256 字段")
    return state


def save_state(path: Path, sha256: str, source: Path, mtime_ns: int) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with NamedTemporaryFile(dir=path.parent, suffix=".tmp", encoding="utf-8", mode="w", delete=False) as stream:
            temporary = Path(stream.name)
            json.dump({"sha256": sha256, "file_name": source.name, "mtime_ns": mtime_ns}, stream)
        temporary.replace(path)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def skipped(reason: str, **extra) -> dict:
    return {"ok": True, "skipped": True, "reason": reason, **extra}


def fetch(args: argparse.Namespace) -> dict:
    watch_dir = args.watch_dir.resolve()
    output = args.output.resolve()
    state_file = args.state_file.resolve() if args.state_file else None
    archive_dir = args.archive_dir.resolve() if args.archive_dir else None
    if state_file == output:
        raise ValueError("--state-file 与 --output 须使用不同文件")
    if archive_dir == watch_dir:
        raise ValueError("归档目录须与监听目录分开")

    history = load_state(state_file)
    ignored = {output}
    if state_file:
        ignored.add(state_file)
    candidate = newest_table(watch_dir, args.pattern, ignored)
    if candidate is None:
        return skipped("no_new_file")
    source, version = candidate
    # 归档或移走最新表后，历史上更早的表不应被当作新报表。
    last_mtime = history.get("mtime_ns")
    if type(last_mtime) is int and (version[0], source.name) < (last_mtime, str(history.get("file_name", ""))):
        return skipped("no_new_file")

    time.sleep(QUIET_SECONDS)
    if file_version(source) != version:
        return skipped("file_unstable")

    output.parent.mkdir(parents=True, exist_ok=True)
    digest = hashlib.sha256()
    copied = 0
    temporary = None
    try:
        with NamedTemporaryFile(dir=output.parent, suffix=".tmp", delete=False) as stream:
            temporary = Path(stream.name)
            try:
                with source.open("rb") as reader:
                    while chunk := reader.read(CHUNK_BYTES):
                        digest.update(chunk)
                        stream.write(chunk)
                        copied += len(chunk)
            except FileNotFoundError:
                return skipped("file_unstable")
            except PermissionError as exc:
                if getattr(exc, "winerror", None) in (32, 33):
                    return skipped("file_unstable")
                raise
        if file_version(source) != version or copied != version[1]:
            return skipped("file_unstable")
        sha256 = digest.hexdigest()
        if sha256 == history.get("sha256"):
            return skipped("same_sha256", sha256=sha256)
        temporary.replace(output)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)

    if state_file:
        save_state(state_file, sha256, source, version[0])
    result = {"ok": True, "skipped": False, "source": str(source), "output": str(output),
              "sha256": sha256, "bytes": copied}
    if archive_dir:
        try:
            if file_version(source) != version:
                raise OSError("源文件已变化，跳过归档")
            archive_dir.mkdir(parents=True, exist_ok=True)
            destination = archive_dir / source.name
            if destination.exists():
                destination = destination.with_name(f"{source.stem}-{uuid4().hex[:8]}{source.suffix}")
            shutil.move(str(source), str(destination))
            result["archived_to"] = str(destination)
        except OSError as exc:
            # 输出和去重状态均已保存，归档失败可单独处理。
            result["archive_warning"] = str(exc)
    return result


def main() -> int:
    parser = argparse.ArgumentParser(description="从本地文件夹或内网共享盘抓取最新报表")
    parser.add_argument("--watch-dir", type=Path, required=True, help="监听目录，只扫描这一层")
    parser.add_argument("--output", type=Path, required=True, help="抓取文件输出路径")
    parser.add_argument("--pattern", default="*", help="文件名通配，默认匹配全部报表")
    parser.add_argument("--state-file", type=Path, help="记录上次抓取的 SHA-256，重复内容自动跳过")
    parser.add_argument("--archive-dir", type=Path, help="安全复制成功后移动原文件到此归档目录")
    try:
        result = fetch(parser.parse_args())
    except (OSError, ValueError) as exc:
        print(json.dumps({"ok": False, "error": str(exc)}))
        return 1
    print(json.dumps(result))
    return 0


if __name__ == "__main__":
    sys.exit(main())
