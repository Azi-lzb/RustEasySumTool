"""v0.2 两项终端菜单；文件选择完成后同步汇总，结果始终另存。"""

from __future__ import annotations

from collections.abc import Iterable
from pathlib import Path
import sys
import time
import unicodedata

from . import APP_NAME
from .dialogs import FileDialogs
from .engine import AggregationCancelled, AggregationError, aggregate, default_output_path
from .models import result_function_counts


def print_selection(
    template: str | Path,
    sources: Iterable[str | Path],
    output_dir: str | Path,
) -> None:
    """仅显示本次选择的路径及源文件总数，供菜单和批处理共用。"""
    print(f"模板：{template}")
    print("源文件：")
    count = 0
    for source in sources:
        print(f"  {source}")
        count += 1
    print(f"源文件总数：{count}")
    print(f"输出目录：{output_dir}")


def print_result(result) -> None:
    """输出完成统计；不遍历问题清单或展开逐文件提醒。"""
    print(
        f"汇总完成：{result.source_count} 个源文件、"
        f"{result.source_sheet_count} 张源工作表；"
        f"{result.template_sheet_count} 张模板工作表。"
    )
    counts = "，".join(f"{name}：{count}" for name, count in result_function_counts(result).items())
    print(f"规则：{result.rule_count} 条（{counts}）；用时 {result.duration_seconds:.2f} 秒。")
    print(f"结果已保存：{result.output_path}")
    selected_attr = getattr(result, "selected_source_count", None)
    if selected_attr is None:
        # 兼容旧调用方传入的精简结果对象，原摘要保持三行。
        return
    selected = selected_attr or result.source_count
    skipped = max(0, selected - result.source_count)
    duplicate_issues = [
        issue for issue in result.issues if getattr(issue, "code", "") == "duplicate_source"
    ]
    lock_issues = [
        issue for issue in result.issues if getattr(issue, "code", "") == "lock_file"
    ]
    line = f"来源对账：已选择 {selected} 份，参与汇总 {result.source_count} 份"
    if skipped:
        line += f"，跳过 {skipped} 份（~$临时锁文件 {len(lock_issues)} 份）"
    line += "。"
    print(line)
    if duplicate_issues:
        print(
            f"  ⚠ 检测到 {len(duplicate_issues)} 份重复来源：默认未自动去重，"
            "重复项已全部计入本次汇总。请核对后自行移除并重新运行。"
        )
        for issue in duplicate_issues:
            print(f"    重复来源：{issue.source_file}")
            print(f"      {issue.message}")
        print("    重复明细同时写入结果文件的“运行日志”页。")
    if lock_issues:
        for issue in lock_issues:
            print(f"  已跳过（Excel 临时锁文件，未参与计算）：{issue.source_file}")
        print("  锁文件明细同时写入结果文件的“运行日志”页。")


def _format_span(seconds: float) -> str:
    if seconds < 60:
        return f"{seconds:.0f}秒"
    total = round(seconds)
    return f"{total // 60}分{total % 60:02d}秒"


def _display_width(text: str) -> int:
    return sum(2 if unicodedata.east_asian_width(character) in "WF" else 1 for character in text)


def _clip_tail(text: str, width: int) -> str:
    if _display_width(text) <= width:
        return text
    kept = []
    remaining = max(1, width - 1)
    for character in reversed(text):
        size = 2 if unicodedata.east_asian_width(character) in "WF" else 1
        if size > remaining:
            break
        kept.append(character)
        remaining -= size
    return "…" + "".join(reversed(kept))


class ProgressReporter:
    """在真实终端刷新同一行；重定向到日志时逐行输出。"""

    def __init__(self, stream=None, *, width: int = 120):
        self.stream = sys.stdout if stream is None else stream
        self.tty = bool(getattr(self.stream, "isatty", lambda: False)())
        self.width = width
        self.started = time.monotonic()
        self.last_width = 0

    def __call__(self, done: int, total: int, message: str) -> None:
        if not self.tty:
            print(message, file=self.stream, flush=True)
            return
        if 0 < done < total:
            elapsed = max(0.001, time.monotonic() - self.started)
            rate = done / elapsed
            remaining = (total - done) / rate
            percent = done * 100 // total
            prefix = (
                f"读取进度 {done}/{total}（{percent}%） | 已用 {_format_span(elapsed)} | "
                f"{rate:.1f} 份/秒 | 剩余约 {_format_span(remaining)} | "
            )
            detail = _clip_tail(message.replace("\r", " ").replace("\n", " "),
                                max(8, self.width - _display_width(prefix) - 1))
            line = prefix + detail
            line_width = _display_width(line)
            self.stream.write("\r" + line + " " * max(0, self.last_width - line_width))
            self.stream.flush()
            self.last_width = max(self.last_width, line_width)
            return
        if self.last_width:
            self.stream.write("\r" + " " * self.last_width + "\r")
            self.last_width = 0
        self.stream.write(message + "\n")
        self.stream.flush()


def _brief(value) -> str:
    """避免多行异常消息把完整问题清单带入终端。"""
    lines = str(value).strip().splitlines()
    first_line = lines[0] if lines else ""
    return first_line if len(first_line) <= 240 else first_line[:237] + "..."


def print_failure(exc: BaseException) -> None:
    """失败时集中列出所有错误位置，普通提醒保留在运行日志。"""
    print(f"汇总失败：{_brief(exc) or type(exc).__name__}")
    for issue in getattr(exc, "issues", ()):
        if issue.severity == "error":
            print(issue.describe())


class SummaryMenu:
    """只保留选择并汇总、退出；不保存上一次选择以免取消后误用。"""

    def __init__(self, app_root: str | Path | None = None, config_path: str | Path | None = None) -> None:
        self.app_root = app_root
        self.config_path = config_path

    @staticmethod
    def print_menu() -> None:
        print(f"\n{APP_NAME}")
        print("1. 按模板公式汇总")
        print("2. 退出")

    def run(self) -> int:
        while True:
            try:
                self.print_menu()
                choice = input().strip()
                if choice == "2":
                    print("已退出。")
                    return 0
                if choice != "1":
                    print("无效选项，请输入 1 或 2。")
                    continue
                try:
                    self.start_aggregation()
                except KeyboardInterrupt:
                    print("\n已取消当前操作，返回主菜单。")
                except EOFError:
                    raise
                except AggregationCancelled:
                    print("汇总已取消，返回主菜单。")
                except Exception as exc:
                    print_failure(exc)
            except EOFError:
                print("\n输入结束，已退出。")
                return 0
            except KeyboardInterrupt:
                print("\n已退出。")
                return 130

    def start_aggregation(self) -> bool:
        with FileDialogs(self.app_root) as dialogs:
            template = dialogs.select_template()
            if not template:
                print("已取消，返回主菜单。")
                return False
            sources = dialogs.select_sources(template)
            if not sources:
                print("已取消，返回主菜单。")
                return False
            output_dir = dialogs.select_output_directory()
            if not output_dir:
                print("已取消，返回主菜单。")
                return False

        # 先释放 Tk，全部选择完成前不生成路径或调用引擎。
        print_selection(template, sources, output_dir)
        output_path = default_output_path(template, output_dir)
        if Path(output_path).exists():
            raise ValueError(f"输出文件已存在，未覆盖原文件：{output_path}")
        progress = ProgressReporter()
        try:
            if self.config_path is None:
                result = aggregate(template, sources, output_path, progress=progress)
            else:
                result = aggregate(
                    template, sources, output_path, progress=progress, config_path=self.config_path,
                )
        except KeyboardInterrupt:
            print(f"\n汇总已中断。保存阶段仍可能已生成文件，请检查：{output_path}")
            return False
        print_result(result)
        return True


def run_menu(config_path: str | Path | None = None) -> int:
    """正常退出或 EOF 返回 0；菜单处 Ctrl+C 返回 130。"""
    return SummaryMenu().run() if config_path is None else SummaryMenu(config_path=config_path).run()
