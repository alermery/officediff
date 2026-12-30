"""Command line interface for officediff."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__, diff_files, render_html, render_text, write_html

_KINDS = {".docx": "docx", ".pptx": "pptx", ".xlsx": "xlsx"}


def _kind_of(path: Path) -> str:
    return _KINDS.get(path.suffix.lower(), "")


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="officediff",
        description="人类可读的 Office 文件语义级对比：docx / pptx / xlsx",
        epilog="示例：officediff 旧版.docx 新版.docx -o 对比报告.html\n"
               "本地服务：officediff serve --tls   （供 Office / WPS 任务窗格加载项调用，也可用浏览器直接打开）\n"
               "加载项：officediff addin -o ./addin-out   （导出 Word / Excel / PowerPoint 三份 manifest）",
    )
    p.add_argument("old", help="旧版本文件（.docx / .pptx / .xlsx）")
    p.add_argument("new", metavar="new", help="新版本文件（.docx / .pptx / .xlsx）")
    p.add_argument("-o", "--output", metavar="FILE",
                   help="输出文件；不指定则把文本摘要打印到终端")
    p.add_argument("-f", "--format", choices=["html", "text", "json"],
                   help="输出格式（默认：按 -o 扩展名推断，无 -o 时为 text）")
    p.add_argument("--open", action="store_true", help="生成 HTML 后自动用浏览器打开")
    p.add_argument("--fail-on-diff", action="store_true",
                   help="存在差异时以退出码 1 结束（适合 CI）")
    p.add_argument("--no-unchanged", action="store_true",
                   help="HTML 报告不包含未变更的内容（文件更大时更轻快）")
    p.add_argument("-V", "--version", action="version", version=f"officediff {__version__}")
    return p


def _infer_format(output: str | None, fmt: str | None) -> str:
    if fmt:
        return fmt
    if not output:
        return "text"
    ext = Path(output).suffix.lower()
    if ext in (".html", ".htm"):
        return "html"
    if ext == ".json":
        return "json"
    if ext in (".txt", ".text", ".md"):
        return "text"
    return "html"


def _emit(content: str, out_path: Path | None, label: str) -> None:
    if out_path is None:
        sys.stdout.write(content)
        if not content.endswith("\n"):
            sys.stdout.write("\n")
    else:
        out_path.write_text(content, encoding="utf-8")
        print(f"{label}：{out_path}")


def main(argv: list[str] | None = None) -> int:
    if argv is None:
        argv = sys.argv[1:]
    if argv and argv[0] in ("serve", "addin"):
        return _serve(argv[1:]) if argv[0] == "serve" else _addin(argv[1:])
    parser = build_parser()
    args = parser.parse_args(argv)

    old = Path(args.old).expanduser()
    new = Path(args.new).expanduser()
    for label, path in (("旧版本", old), ("新版本", new)):
        if not path.exists():
            print(f"错误：{label}文件不存在：{path}", file=sys.stderr)
            return 3
        if _kind_of(path) == "":
            print(f"错误：不支持的文件类型：{path.name}（仅支持 .docx / .pptx / .xlsx）",
                  file=sys.stderr)
            return 3

    kind_old, kind_new = _kind_of(old), _kind_of(new)
    if kind_old != kind_new:
        print(f"错误：两个文件类型不同（{old.name} 是 {kind_old}，{new.name} 是 {kind_new}）",
              file=sys.stderr)
        return 3

    fmt = _infer_format(args.output, args.format)
    try:
        report = diff_files(old, new)
    except Exception as exc:  # noqa: BLE001 - report a friendly message instead of a traceback
        print(f"错误：无法解析文件：{exc}", file=sys.stderr)
        return 3

    out_path: Path | None = Path(args.output).expanduser() if args.output else None
    if out_path is not None:
        out_path.parent.mkdir(parents=True, exist_ok=True)

    if fmt == "html":
        kwargs = {"include_unchanged": not args.no_unchanged}
        if out_path is not None:
            write_html(report, out_path, **kwargs)
            print(f"已生成报告：{out_path}（共 {report.stats.diff_count} 处差异）")
            if args.open:
                import webbrowser
                webbrowser.open(out_path.resolve().as_uri())
        else:
            sys.stdout.write(render_html(report, **kwargs))
            sys.stdout.write("\n")
    elif fmt == "json":
        _emit(json.dumps(report.to_dict(), ensure_ascii=False, indent=2), out_path, "已写入")
    else:
        _emit(render_text(report), out_path, "已写入")

    if args.fail_on_diff and report.stats.diff_count > 0:
        return 1
    return 0


def _serve(argv: list[str]) -> int:
    p = argparse.ArgumentParser(
        prog="officediff serve",
        description="启动本机对比服务：供 Word / Excel / PowerPoint / WPS 任务窗格加载项调用，"
                    "也可直接用浏览器打开任务窗格页面（浏览器模式）",
    )
    p.add_argument("--host", default="127.0.0.1", help="监听地址（默认 127.0.0.1，仅本机可访问）")
    p.add_argument("--port", type=int, default=8765, help="监听端口（默认 8765；0 表示随机空闲端口）")
    p.add_argument("--tls", action="store_true", help="启用 HTTPS（自签证书，存放于 --cert-dir）")
    p.add_argument("--cert", metavar="FILE", help="自定义证书（PEM，需与 --key 同时指定）")
    p.add_argument("--key", metavar="FILE", help="自定义私钥（PEM，需与 --cert 同时指定）")
    p.add_argument("--cert-dir", default=".officediff-certs", metavar="DIR",
                   help="自签证书目录（默认 .officediff-certs）")
    p.add_argument("--keep", type=int, default=6, metavar="N",
                   help="内存中保留的最近报告数（默认 6）")
    p.add_argument("--max-mb", type=int, default=50, metavar="MB",
                   help="单个上传文件大小上限（默认 50 MB）")
    p.add_argument("--data-dir", default=".officediff-history", metavar="DIR",
                   help="自动跟踪的版本历史目录（默认 .officediff-history）")
    p.add_argument("--history-keep", type=int, default=20, metavar="N",
                   help="每个文档保留的最近版本数（默认 20）")
    p.add_argument("--history-mb", type=int, default=500, metavar="MB",
                   help="版本快照总大小上限（默认 500 MB，超出清理最旧版本）")
    p.add_argument("--open", action="store_true", help="启动后用浏览器打开任务窗格页面")
    p.add_argument("--quiet", action="store_true", help="不打印访问日志")
    args = p.parse_args(argv)

    if (args.cert is None) != (args.key is None):
        print("错误：--cert 与 --key 必须同时指定", file=sys.stderr)
        return 3
    if (args.max_mb <= 0 or args.keep <= 0 or args.history_keep <= 0 or args.history_mb <= 0
            or args.port < 0 or args.port > 65535):
        print("错误：--max-mb / --keep / --history-keep / --history-mb 需为正整数，--port 需在 0-65535 之间",
              file=sys.stderr)
        return 3

    from .history import History
    from .server import App, ensure_selfsigned, make_server

    certfile = keyfile = None
    if args.cert:
        certfile, keyfile = Path(args.cert).expanduser(), Path(args.key).expanduser()
        for label, path in (("证书", certfile), ("私钥", keyfile)):
            if not path.is_file():
                print(f"错误：{label}文件不存在：{path}", file=sys.stderr)
                return 3
    elif args.tls:
        try:
            certfile, keyfile = ensure_selfsigned(args.cert_dir)
        except RuntimeError as exc:
            print(f"错误：{exc}", file=sys.stderr)
            return 3

    try:
        history = History(args.data_dir, keep_versions=args.history_keep,
                          max_total_bytes=args.history_mb * 1024 * 1024)
    except OSError as exc:
        print(f"错误：无法使用历史目录 {args.data_dir}：{exc}", file=sys.stderr)
        return 3
    app = App(keep=args.keep, max_bytes=args.max_mb * 1024 * 1024, quiet=args.quiet,
              history=history)
    try:
        srv = make_server(args.host, args.port, app=app, certfile=certfile,
                          keyfile=keyfile, quiet=args.quiet)
    except OSError as exc:
        print(f"错误：无法监听 {args.host}:{args.port}：{exc}", file=sys.stderr)
        return 3
    except Exception as exc:  # noqa: BLE001 - e.g. broken certificate files
        print(f"错误：无法启动服务：{exc}", file=sys.stderr)
        return 3

    port = srv.server_address[1]
    scheme = "https" if certfile else "http"
    shown = args.host if args.host not in ("127.0.0.1", "0.0.0.0", "::", "::1") else "localhost"
    base = f"{scheme}://{shown}:{port}"
    addin_dir = Path(__file__).resolve().parent / "addin"
    print(f"officediff {__version__} 本机服务已启动：{base}/")
    print(f"  浏览器模式：{base}/")
    print(f"  任务窗格页面：{base}/taskpane.html?office=1")
    print(f"  加载项清单目录：{addin_dir}")
    print(f"  版本历史目录：{history.dir.resolve()}（每个文档保留 {args.history_keep} 版，总上限 {args.history_mb} MB）")
    if args.tls and not args.cert:
        print("  已启用自签证书：首次使用需把证书加入系统受信任根（或手动信任），否则 Office / WPS 会拒绝加载")
        print(f"  证书位置：{Path(certfile).resolve()}")
    print(f"  内存保留最近 {args.keep} 份报告 · 单文件上限 {args.max_mb} MB · 按 Ctrl+C 停止")
    sys.stdout.flush()
    if args.open:
        import webbrowser
        webbrowser.open(f"{base}/")
    try:
        import signal

        def _on_term(signum, frame):  # noqa: ARG001 - turn SIGTERM into a clean shutdown
            raise KeyboardInterrupt

        signal.signal(signal.SIGTERM, _on_term)
    except (ImportError, ValueError, OSError):
        pass
    try:
        srv.serve_forever()
    except KeyboardInterrupt:
        print("\n已停止 officediff 服务")
    finally:
        srv.server_close()
    return 0


def _addin(argv: list[str]) -> int:
    p = argparse.ArgumentParser(
        prog="officediff addin",
        description="导出 Office 加载项清单（manifest）与任务窗格页面，方便侧载到 Word / Excel / PowerPoint",
    )
    p.add_argument("-o", "--out", default="officediff-addin", metavar="DIR",
                   help="导出目录（默认 ./officediff-addin）")
    p.add_argument("--url", default="https://localhost:8765", metavar="URL",
                   help="本机服务地址（默认 https://localhost:8765，对应 officediff serve --tls）")
    args = p.parse_args(argv)
    from .server import export_addin
    try:
        files = export_addin(args.out, base_url=args.url)
    except (OSError, ValueError) as exc:
        print(f"错误：{exc}", file=sys.stderr)
        return 3
    base = args.url.strip().rstrip("/")
    print(f"已导出加载项到：{Path(args.out).resolve()}")
    for item in files:
        print(f"  {item.name}")
    print(f"清单中的服务地址：{base}")
    print("侧载：Office → 插入 → 我的加载项 → 上传我的加载项 → 选择 manifest-word / manifest-excel / manifest-powerpoint.xml")
    print("启动服务：officediff serve --tls" if base.startswith("https://") else f"启动服务：officediff serve --port {args.url.rsplit(':', 1)[-1]}")
    return 0
