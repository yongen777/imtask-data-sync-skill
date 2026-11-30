#!/usr/bin/env python3
"""用独立 Edge 登录态下载报表，清洗后上传到 IMTask。"""
import argparse
import json
import os
import re
import subprocess
import sys
from contextlib import contextmanager
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import urlsplit


ROOT = Path(__file__).resolve().parent
if ROOT.name == "examples":
    ROOT = ROOT.parent
SCRIPTS = ROOT / "scripts"
DEFAULT_LOGIN_PATTERN = r"(?:/|[?#&])(?:login|signin|sign-in|sso)(?:[/?#=&]|$)"


class JobError(RuntimeError):
    pass


def local_data() -> Path:
    if os.name == "nt":
        return Path(os.environ.get("LOCALAPPDATA") or Path.home() / "AppData" / "Local")
    return Path.home() / ".local" / "share"


@contextmanager
def exclusive_profile(directory: Path):
    directory.mkdir(parents=True, exist_ok=True)
    with (directory / ".imtask.lock").open("a+b") as lock:
        try:
            if os.name == "nt":
                import msvcrt

                lock.seek(0)
                msvcrt.locking(lock.fileno(), msvcrt.LK_NBLCK, 1)
            else:
                import fcntl

                fcntl.flock(lock.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
        except OSError:
            raise JobError("登录目录正在使用，请关闭同一数据源的人工登录窗口或等待上一轮结束。") from None
        yield


def require_report_session(page, args: argparse.Namespace) -> None:
    at_login = args.login_url_pattern.search(page.url)
    if args.login_url:
        expected = urlsplit(args.login_url)
        actual = urlsplit(page.url)
        at_login = at_login or (
            (actual.netloc, actual.path.rstrip("/")) == (expected.netloc, expected.path.rstrip("/"))
        )
    if at_login or (args.login_selector and page.locator(args.login_selector).first.is_visible()):
        raise JobError("导出页跳转到登录页或显示登录表单，请加 --login-only 人工续登。")


def export_report(page, args: argparse.Namespace, scratch: Path, timeout_error) -> Path:
    try:
        page.goto(args.report_url, wait_until="domcontentloaded")
        require_report_session(page, args)
        trigger = (page.locator(args.export_selector) if args.export_selector else
                   page.get_by_role(args.export_role, name=args.export_name, exact=True))
        trigger.wait_for(state="visible")
        with page.expect_download() as download:
            trigger.click()
        attachment = download.value
    except timeout_error:
        require_report_session(page, args)
        raise JobError("等待导出超时，请用 Playwright MCP 重新核对报告页、导出按钮和下载行为。") from None

    extension = Path(attachment.suggested_filename).suffix.lower()
    if extension not in (".csv", ".xlsx"):
        raise JobError("导出文件须为 CSV 或 XLSX，请核对导出按钮。")
    raw = scratch / f"report_raw{extension}"
    attachment.save_as(str(raw))
    return raw


def run_step(script: str, label: str, *options: str) -> dict:
    result = subprocess.run(
        [sys.executable, str(SCRIPTS / script), *options],
        env={**os.environ, "PYTHONIOENCODING": "utf-8"},
        capture_output=True, encoding="utf-8", errors="replace",
    )
    try:
        outcome = json.loads(result.stdout) if result.returncode == 0 else None
    except ValueError:
        outcome = None
    if not isinstance(outcome, dict) or outcome.get("ok") is not True:
        # 子脚本或服务的原始错误可能包含业务数据，只记录失败环节和退出码。
        raise JobError(f"{label}失败（退出码 {result.returncode}），请单独检查 {script} 的配置。")
    return outcome


def run_job(args: argparse.Namespace) -> dict:
    try:
        from playwright.sync_api import Error as PlaywrightError
        from playwright.sync_api import TimeoutError as PlaywrightTimeoutError
        from playwright.sync_api import sync_playwright
    except ImportError:
        raise JobError("请用任务使用的 Python 执行 pip install playwright。本模板复用已安装的 Edge，无需下载 Chromium 内核。") from None

    profile = local_data() / "IMTaskBrowserProfile" / args.source_key
    workspace = args.work_dir or local_data() / "IMTaskDataSync" / args.source_key
    workspace.mkdir(parents=True, exist_ok=True)
    with exclusive_profile(profile), TemporaryDirectory(prefix="export-", dir=workspace) as temp:
        scratch = Path(temp)
        try:
            with sync_playwright() as browser:
                context = browser.chromium.launch_persistent_context(
                    user_data_dir=str(profile), channel="msedge",
                    accept_downloads=True, headless=not args.login_only,
                )
                try:
                    page = context.pages[0] if context.pages else context.new_page()
                    page.set_default_timeout(args.timeout_ms)
                    if args.login_only:
                        page.goto(args.login_url or args.report_url, wait_until="domcontentloaded")
                        input("请在 Edge 窗口中完成登录并打开报表页，然后回到此处按回车保存登录状态：")
                        page.goto(args.report_url, wait_until="domcontentloaded")
                        require_report_session(page, args)
                        return {"ok": True, "login_only": True, "profile": str(profile)}
                    raw = export_report(page, args, scratch, PlaywrightTimeoutError)
                finally:
                    context.close()
        except PlaywrightError:
            raise JobError("Edge 无法启动或导出失败。请确认已安装 Edge、登录目录未被占用，再检查报表页。") from None

        clean = scratch / "report_clean.csv"
        normalized = run_step("normalize_table.py", "报表清洗",
                              "--input", str(raw), "--mapping", str(args.mapping), "--output", str(clean))
        if normalized.get("rows", 0) < 1:
            raise JobError("清洗后没有数据行，请检查表头映射与导出范围。")
        return run_step("upload_to_imtask.py", "上传 IMTask",
                        "--base-url", args.base_url, "--source-key", args.source_key, "--file", str(clean))


def main() -> int:
    parser = argparse.ArgumentParser(description="使用本机 Edge 导出业务报表并上传 IMTask")
    parser.add_argument("--source-key", required=True, help="IMTask 数据源键，同时标识独立 Edge 登录目录")
    parser.add_argument("--report-url", required=True, help="报表页面地址")
    parser.add_argument("--login-only", action="store_true", help="打开 Edge 窗口人工登录，仅保存登录态")
    parser.add_argument("--login-url", help="人工登录入口，默认打开报表页")
    parser.add_argument("--login-url-pattern", default=DEFAULT_LOGIN_PATTERN, help="识别登录重定向的 URL 正则")
    parser.add_argument("--login-selector", help="可选的登录表单定位器，用于识别同 URL 的登录页面")
    export = parser.add_mutually_exclusive_group()
    export.add_argument("--export-name", help="导出控件的完整可访问名称")
    export.add_argument("--export-selector", help="无法使用语义定位时，指定导出控件的唯一定位器")
    parser.add_argument("--export-role", default="button", help="语义定位角色，默认 button")
    parser.add_argument("--mapping", type=Path, help="清洗字段映射配置")
    parser.add_argument("--base-url", help="IMTask 业务地址")
    parser.add_argument("--work-dir", type=Path, help="临时报表工作目录，默认使用本机用户数据目录")
    parser.add_argument("--timeout-ms", type=int, default=60_000, help="导航和下载等待上限（毫秒）")
    args = parser.parse_args()
    if not re.fullmatch(r"[A-Za-z0-9_-]{2,64}", args.source_key):
        parser.error("数据源键须为 2–64 位英文字母、数字、下划线或连字符")
    try:
        for url in (args.report_url, args.login_url, args.base_url):
            if url is not None:
                parsed = urlsplit(url)
                if parsed.scheme not in ("http", "https") or not parsed.hostname:
                    raise ValueError
    except ValueError:
        parser.error("报表地址、登录入口和 IMTask 业务地址须使用有效的 HTTP(S) URL")
    if not args.login_only and not (args.mapping and args.base_url and (args.export_name or args.export_selector)):
        parser.error("定时模式须指定 --mapping、--base-url，以及 --export-name 或 --export-selector")
    if args.timeout_ms <= 0:
        parser.error("--timeout-ms 须为正整数")
    try:
        args.login_url_pattern = re.compile(args.login_url_pattern, re.I)
    except re.error:
        parser.error("--login-url-pattern 须为有效的正则表达式")
    try:
        print(json.dumps(run_job(args)))
    except (OSError, JobError, EOFError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
