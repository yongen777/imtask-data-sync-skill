#!/usr/bin/env python3
"""IMTask 统一数据接入跨机上传工具（仅依赖 Python 标准库）。"""
import argparse
import http.client
import json
import os
import secrets
import sys
from pathlib import Path
from urllib.parse import urlparse

if __package__:
    from .save_token import PERSONAL_TOKEN_FILE, PERSONAL_TOKEN_RE, SOURCE_KEY_RE, token_directory
else:
    from save_token import PERSONAL_TOKEN_FILE, PERSONAL_TOKEN_RE, SOURCE_KEY_RE, token_directory

MAX_BYTES = 20 * 1024 * 1024


def read_token(token_arg: str | None, token_file: str | None, source_key: str | None = None) -> str:
    if token_arg is not None:
        token = token_arg.strip()
        if not token:
            raise SystemExit("错误：--token 不能为空")
        return token
    if token_file is not None:
        token = Path(token_file).read_text(encoding="utf-8-sig").strip()
        if not token:
            raise SystemExit("错误：--token-file 指定的文件没有令牌")
        return token
    directory = token_directory()
    if source_key is not None:
        if not SOURCE_KEY_RE.fullmatch(source_key):
            raise SystemExit("错误：数据源键无效")
        independent = directory / f"{source_key}.token"
        if independent.is_file():
            token = independent.read_text(encoding="utf-8-sig").strip()
            if token:
                return token
    personal = directory / PERSONAL_TOKEN_FILE
    if personal.is_file():
        token = personal.read_text(encoding="utf-8-sig").strip()
        # 早期版本允许数据源 my 使用同名独立文件，该令牌只能用于原来的数据源。
        if PERSONAL_TOKEN_RE.fullmatch(token):
            return token
    env = os.environ.get("IMT_DATA_INBOX_TOKEN", "").strip()
    if env:
        return env
    raise SystemExit("错误：未找到上传令牌，请双击「双击配置令牌.bat」配置个人令牌，或传入 --token-file")


def redact_token(value, token: str):
    """即使服务返回了令牌，终端与任务日志也只得到脱敏数据。"""
    if isinstance(value, str):
        return value.replace(token, "<已脱敏>")
    if isinstance(value, list):
        return [redact_token(item, token) for item in value]
    if isinstance(value, dict):
        return {(redact_token(key, token) if len(token) >= 8 else key): redact_token(item, token)
                for key, item in value.items()}
    return value


def upload(base_url: str, source_key: str, file_path: Path, token: str) -> dict:
    if not token or any(char.isspace() for char in token):
        raise SystemExit("错误：上传令牌不能为空或包含空白字符")
    try:
        token.encode("latin-1")
    except UnicodeEncodeError:
        raise SystemExit("错误：上传令牌包含 HTTP 请求头不支持的字符") from None
    if not SOURCE_KEY_RE.fullmatch(source_key):
        raise SystemExit(f"错误：非法数据源键 {source_key!r}")
    if not file_path.is_file():
        raise SystemExit(f"错误：文件不存在 {file_path}")
    ext = file_path.suffix.lower()
    if ext not in (".csv", ".xlsx"):
        raise SystemExit(f"错误：仅支持 .csv / .xlsx，当前为 {ext}")
    payload = file_path.read_bytes()
    if len(payload) > MAX_BYTES:
        raise SystemExit("错误：文件超过 20MB 上限")

    parsed = urlparse(base_url.rstrip("/"))
    if parsed.scheme not in ("http", "https") or not parsed.hostname:
        raise SystemExit(f"错误：非法服务地址 {base_url!r}")

    boundary = "----IMTaskBoundary" + secrets.token_hex(12)
    ctype = "text/csv" if ext == ".csv" else "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    body = (
        f"--{boundary}\r\n"
        f'Content-Disposition: form-data; name="file"; filename="{file_path.name}"\r\n'
        f"Content-Type: {ctype}\r\n\r\n"
    ).encode("utf-8") + payload + f"\r\n--{boundary}--\r\n".encode("utf-8")

    conn_cls = http.client.HTTPSConnection if parsed.scheme == "https" else http.client.HTTPConnection
    port = parsed.port or (443 if parsed.scheme == "https" else 80)
    conn = conn_cls(parsed.hostname, port, timeout=30)
    try:
        path = f"{parsed.path}/api/data-inbox/{source_key}/upload"
        headers = {
            "X-Data-Token": token,
            "Content-Type": f"multipart/form-data; boundary={boundary}",
            "Content-Length": str(len(body)),
        }
        conn.request("POST", path, body=body, headers=headers)
        resp = conn.getresponse()
        raw = resp.read().decode("utf-8", errors="replace")
        try:
            data = json.loads(raw)
        except ValueError:
            data = {"ok": False, "status": resp.status, "raw": raw}
        if not isinstance(data, dict):
            data = {"ok": False, "raw": raw}
        if resp.status >= 400 or not data.get("ok"):
            print(json.dumps(redact_token({"status": resp.status, **data}, token), ensure_ascii=False), file=sys.stderr)
            raise SystemExit(1)
        return data
    finally:
        conn.close()


def main():
    ap = argparse.ArgumentParser(description="上传标准 CSV/XLSX 到 IMTask 统一数据接入工作区")
    ap.add_argument("--base-url", required=True, help="例如 http://<业务主机>:9020")
    ap.add_argument("--source-key", required=True, help="后台配置的数据源键，如 inbox_test_01")
    ap.add_argument("--file", required=True, help="要上传的 CSV/XLSX 路径")
    ap.add_argument("--token", default=None, help="上传令牌（推荐优先用 --token-file 或环境变量）")
    ap.add_argument("--token-file", default=None, help="显式指定本机令牌文件；留空时自动查找")
    args = ap.parse_args()
    token = read_token(args.token, args.token_file, args.source_key)
    res = upload(args.base_url, args.source_key, Path(args.file), token)
    print(json.dumps(redact_token(res, token), ensure_ascii=False))


if __name__ == "__main__":
    main()
