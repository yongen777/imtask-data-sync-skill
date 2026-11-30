#!/usr/bin/env python3
"""交互式或通过标准输入保存 IMTask 上传令牌。"""

import argparse
import getpass
import os
import re
import sys
import warnings
from pathlib import Path
from tempfile import NamedTemporaryFile


SOURCE_KEY_RE = re.compile(r"[A-Za-z0-9_-]{2,64}")
PERSONAL_TOKEN_FILE = "my.token"
PERSONAL_TOKEN_RE = re.compile(r"imt_u_[A-Za-z0-9_-]{43}")


def token_directory() -> Path:
    if os.name == "nt":
        local_app_data = os.environ.get("LOCALAPPDATA")
        root = Path(local_app_data) if local_app_data else Path.home() / "AppData" / "Local"
        return root / "IMTaskDataInbox"
    return Path.home() / ".imtask_data_inbox"


def save_token(source_key: str | None, token: str) -> Path:
    directory = token_directory()
    directory.mkdir(mode=0o700, parents=True, exist_ok=True)
    destination = directory / (f"{source_key}.token" if source_key is not None else PERSONAL_TOKEN_FILE)
    if source_key is None and destination.exists():
        existing = destination.read_text(encoding="utf-8-sig").strip()
        if existing and not PERSONAL_TOKEN_RE.fullmatch(existing):
            raise ValueError("my.token 中已有独立令牌，请先将旧令牌另存并用 --token-file 指定，再保存个人令牌。")
    temporary = None
    try:
        with NamedTemporaryFile(
            mode="w", encoding="utf-8", dir=directory, prefix=".token-", delete=False,
        ) as handle:
            temporary = Path(handle.name)
            handle.write(token)
        os.replace(temporary, destination)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)
    return destination


def main() -> int:
    parser = argparse.ArgumentParser(description="保存 IMTask 上传令牌", allow_abbrev=False)
    scope_options = parser.add_mutually_exclusive_group()
    scope_options.add_argument("--source-key", help="保存指定数据源的独立令牌")
    scope_options.add_argument("--personal", action="store_true", help="保存个人通用令牌为 my.token")
    token_options = parser.add_mutually_exclusive_group()
    token_options.add_argument("--token", help="直接提供令牌，自动化调用优先使用标准输入")
    token_options.add_argument("--token-stdin", action="store_true", help="从标准输入读取一条令牌")
    args, extra = parser.parse_known_args()
    if extra:
        parser.error("存在无法识别的参数，请使用 --help 查看用法")
    if args.token_stdin and args.source_key is None and not args.personal:
        parser.error("--token-stdin 需同时指定 --personal 或 --source-key")

    interactive_token = args.token is None and not args.token_stdin
    try:
        source_key = args.source_key
        if source_key is None and not args.personal:
            source_key = input("请输入数据源键（保存个人通用令牌请直接按回车）：") or None
        if source_key is not None:
            if not SOURCE_KEY_RE.fullmatch(source_key):
                raise ValueError("数据源键须为 2–64 位英文字母、数字、下划线或连字符。")
            if source_key.lower() == "my":
                raise ValueError("my.token 用于个人令牌。数据源 my 的独立令牌请另存并通过 --token-file 指定。")

        if args.token_stdin:
            # 允许调用方为标准输入追加一个换行，保留其他空白以便校验。
            line = sys.stdin.read()
            token = line[:-2] if line.endswith("\r\n") else line.removesuffix("\n")
        elif interactive_token:
            with warnings.catch_warnings():
                warnings.simplefilter("error", getpass.GetPassWarning)
                token = getpass.getpass("请粘贴上传令牌（粘贴后屏幕不显示属正常，直接回车即可）：")
        else:
            token = args.token

        if not token or any(character.isspace() for character in token):
            raise ValueError("上传令牌不能为空，也不能包含空格或换行。")
        if source_key is None and not PERSONAL_TOKEN_RE.fullmatch(token):
            raise ValueError("请使用后台「我的个人上传令牌」生成的 imt_u_ 开头的令牌。")
        if not token.startswith("imt_"):
            print("提示：新版令牌通常以 imt_ 开头，旧版令牌也可以保存。", file=sys.stderr)
            if interactive_token and input("确认继续保存？[y/N] ").strip().lower() not in ("y", "yes", "是"):
                print("已取消保存。")
                return 1

        destination = save_token(source_key, token)
    except getpass.GetPassWarning:
        print("错误：当前终端无法隐藏输入，请双击批处理或使用 --token-stdin。", file=sys.stderr)
        return 1
    except (EOFError, KeyboardInterrupt):
        print("\n已取消保存。", file=sys.stderr)
        return 1
    except ValueError as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
    except OSError:
        print("错误：无法保存令牌，请检查本地令牌目录的写入权限。", file=sys.stderr)
        return 1

    prefix = token[:8] if len(token) > 8 else "*" * len(token)
    print(f"令牌前缀：{prefix}...")
    print(f"令牌长度：{len(token)}")
    print(f"保存路径：{destination}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
