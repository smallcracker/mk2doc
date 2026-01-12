"""
调试工具模块 - 实现 DR-4~30

调试模式、性能监控、诊断工具集、崩溃恢复等
"""

import sys
import json
import traceback
import time
import psutil
from pathlib import Path
from datetime import datetime
from typing import Any, Optional, Dict, List, Callable
from contextlib import contextmanager
from functools import wraps
from dataclasses import dataclass, asdict


@dataclass
class PerformanceMetric:
    """性能指标 - DR-18"""
    name: str
    duration_ms: float
    memory_mb: float
    cpu_percent: float
    timestamp: str


class PerformanceMonitor:
    """性能监控器 - DR-18~19"""

    def __init__(self, logger, enabled: bool = True):
        self.logger = logger
        self.enabled = enabled
        self.metrics: List[PerformanceMetric] = []
        self.process = psutil.Process()
        self._start_memory = 0

    def start(self):
        """开始监控"""
        if self.enabled:
            self._start_memory = self.process.memory_info().rss / 1024 / 1024

    def record(self, name: str, duration_ms: float):
        """记录性能指标"""
        if not self.enabled:
            return

        memory_mb = self.process.memory_info().rss / 1024 / 1024
        cpu_percent = self.process.cpu_percent()

        metric = PerformanceMetric(
            name=name,
            duration_ms=duration_ms,
            memory_mb=memory_mb,
            cpu_percent=cpu_percent,
            timestamp=datetime.now().isoformat(),
        )
        self.metrics.append(metric)

        # 性能阈值警告 - DR-19
        self._check_thresholds(metric)

    def _check_thresholds(self, metric: PerformanceMetric):
        """检查性能阈值 - DR-19"""
        if "pandoc" in metric.name.lower() and metric.duration_ms > 5000:
            self.logger.warning(f"Pandoc 耗时过长: {metric.duration_ms:.0f}ms")

        if metric.duration_ms > 10000:
            self.logger.warning(f"操作耗时过长: {metric.name} - {metric.duration_ms:.0f}ms")

        if metric.memory_mb > 500:
            self.logger.warning(f"内存使用过高: {metric.memory_mb:.0f}MB")

    def get_summary(self) -> Dict[str, Any]:
        """获取性能摘要"""
        if not self.metrics:
            return {}

        total_time = sum(m.duration_ms for m in self.metrics)
        max_memory = max(m.memory_mb for m in self.metrics)

        return {
            "total_time_ms": total_time,
            "operations": len(self.metrics),
            "max_memory_mb": max_memory,
            "metrics": [asdict(m) for m in self.metrics],
        }

    def log_summary(self):
        """记录性能摘要"""
        if not self.enabled or not self.metrics:
            return

        summary = self.get_summary()
        self.logger.info(
            f"性能摘要: 总耗时 {summary['total_time_ms']:.0f}ms, "
            f"操作数 {summary['operations']}, "
            f"峰值内存 {summary['max_memory_mb']:.0f}MB"
        )


@contextmanager
def performance_context(name: str, monitor: PerformanceMonitor, logger):
    """性能监控上下文管理器"""
    start = time.time()
    try:
        yield
    finally:
        duration_ms = (time.time() - start) * 1000
        monitor.record(name, duration_ms)
        logger.trace(f"{name} 耗时: {duration_ms:.0f}ms")


class DiagnosticTool:
    """诊断工具集 - DR-21"""

    def __init__(self, config, logger):
        self.config = config
        self.logger = logger
        self.results: Dict[str, Any] = {}

    def run_all(self) -> Dict[str, Any]:
        """运行完整诊断套件"""
        self.logger.info("开始运行诊断...")

        self.check_python()
        self.check_dependencies()
        self.check_pandoc()
        self.check_word()
        self.check_clipboard()
        self.check_environment()

        return self.results

    def check_python(self):
        """检查 Python 环境"""
        self.logger.info("检查 Python 环境...")
        self.results["python"] = {
            "version": sys.version,
            "executable": sys.executable,
            "platform": sys.platform,
        }

    def check_dependencies(self):
        """检查 Python 依赖"""
        self.logger.info("检查 Python 依赖...")

        deps = {}
        try:
            import win32com
            deps["pywin32"] = "installed"
        except ImportError:
            deps["pywin32"] = "NOT INSTALLED"

        self.results["dependencies"] = deps

    def check_pandoc(self):
        """检查 Pandoc - DR-12"""
        self.logger.info("检查 Pandoc...")

        import shutil
        pandoc_path = shutil.which(self.config.pandoc_executable)

        result = {
            "executable": self.config.pandoc_executable,
            "in_path": pandoc_path is not None,
            "path": pandoc_path,
        }

        if pandoc_path:
            try:
                import subprocess
                proc = subprocess.run(
                    [pandoc_path, "--version"],
                    capture_output=True,
                    text=True,
                    timeout=5,
                )
                if proc.returncode == 0:
                    # 解析版本
                    version_line = proc.stdout.split("\n")[0]
                    result["version"] = version_line
                    result["usable"] = True
                else:
                    result["usable"] = False
            except Exception as e:
                result["error"] = str(e)
                result["usable"] = False
        else:
            result["usable"] = False

        self.results["pandoc"] = result

        if result["usable"]:
            self.logger.info(f"Pandoc 已安装: {result.get('version', 'unknown')}")
        else:
            self.logger.error("Pandoc 未安装或不可用")

    def check_word(self):
        """检查 Word - DR-15"""
        self.logger.info("检查 Word...")

        result = {
            "installed": False,
            "running": False,
            "version": None,
        }

        try:
            import win32com.client

            # 尝试连接
            try:
                word = win32com.client.GetActiveObject("Word.Application")
                result["running"] = True
                result["version"] = word.Version
                result["document_count"] = word.Documents.Count
                self.logger.info(f"Word 正在运行: 版本 {word.Version}, 文档数 {word.Documents.Count}")
            except Exception:
                self.logger.info("Word 未运行")

            # 尝试创建
            try:
                word = win32com.client.Dispatch("Word.Application")
                word.Quit()
                result["installed"] = True
            except Exception:
                result["installed"] = False

        except ImportError:
            result["error"] = "pywin32 not installed"

        self.results["word"] = result

    def check_clipboard(self):
        """检查剪贴板 - DR-10~11"""
        self.logger.info("检查剪贴板...")

        import win32clipboard

        result = {
            "formats": [],
            "has_text": False,
            "text_length": 0,
        }

        try:
            win32clipboard.OpenClipboard()
            try:
                # 检查格式
                format = 0
                while True:
                    format = win32clipboard.EnumClipboardFormats(format)
                    if format == 0:
                        break
                    result["formats"].append(format)

                # 检查文本
                if win32clipboard.IsClipboardFormatAvailable(1):  # CF_TEXT
                    result["has_text"] = True
                    text = win32clipboard.GetClipboardData()
                    result["text_length"] = len(text)
                    result["text_preview"] = text[:200] if text else ""

            finally:
                win32clipboard.CloseClipboard()

        except Exception as e:
            result["error"] = str(e)

        self.results["clipboard"] = result

    def check_environment(self):
        """检查环境变量"""
        self.logger.info("检查环境变量...")

        import os
        self.results["environment"] = {
            "PATH": os.environ.get("PATH", "")[:200],
            "MK2DOC_DEBUG": os.environ.get("MK2DOC_DEBUG"),
        }

    def print_report(self):
        """打印诊断报告"""
        print("\n" + "=" * 60)
        print("诊断报告".center(60))
        print("=" * 60)

        for category, data in self.results.items():
            print(f"\n[{category.upper()}]")
            print(json.dumps(data, indent=2, ensure_ascii=False))

        print("\n" + "=" * 60)


class CrashRecovery:
    """崩溃恢复 - DR-22~23"""

    def __init__(self, logger):
        self.logger = logger
        self.crash_dir = Path.home() / ".mk2doc" / "crashes"
        self.crash_dir.mkdir(parents=True, exist_ok=True)

    def handle_exception(self, exc_type, exc_value, exc_traceback):
        """处理未捕获异常"""
        if issubclass(exc_type, KeyboardInterrupt):
            # 允许 Ctrl+C 正常退出
            sys.__excepthook__(exc_type, exc_value, exc_traceback)
            return

        self.logger.critical("未捕获异常", exc_info=(exc_type, exc_value, exc_traceback))

        # 生成崩溃报告
        self._save_crash_report(exc_type, exc_value, exc_traceback)

    def _save_crash_report(self, exc_type, exc_value, exc_traceback):
        """保存崩溃报告 - DR-22"""
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        report_file = self.crash_dir / f"crash_report_{timestamp}.txt"

        report = [
            "=" * 60,
            "mk2doc 崩溃报告",
            "=" * 60,
            f"时间: {datetime.now().isoformat()}",
            f"异常类型: {exc_type.__name__}",
            f"异常消息: {exc_value}",
            "",
            "堆栈追踪:",
            "".join(traceback.format_exception(exc_type, exc_value, exc_traceback)),
            "",
            "系统信息:",
            f"Python: {sys.version}",
            f"平台: {sys.platform}",
        ]

        report_file.write_text("\n".join(report), encoding="utf-8")
        self.logger.error(f"崩溃报告已保存: {report_file}")


def setup_exception_handler(logger):
    """设置全局异常处理器"""
    crash_recovery = CrashRecovery(logger)
    sys.excepthook = crash_recovery.handle_exception


def timed(monitor: PerformanceMonitor, name: Optional[str] = None):
    """函数执行时间装饰器"""
    def decorator(func: Callable) -> Callable:
        @wraps(func)
        def wrapper(*args, **kwargs):
            metric_name = name or func.__name__
            start = time.time()
            try:
                result = func(*args, **kwargs)
                return result
            finally:
                duration_ms = (time.time() - start) * 1000
                monitor.record(metric_name, duration_ms)
        return wrapper
    return decorator


class DebugContext:
    """调试上下文 - DR-5"""

    def __init__(self, config, logger):
        self.config = config
        self.logger = logger
        self.performance_monitor = PerformanceMonitor(logger, config.get("debug.performanceTracking", True))
        self.temp_files: List[Path] = []

    def __enter__(self):
        self.performance_monitor.start()
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        self.performance_monitor.log_summary()

        # 清理临时文件（除非调试模式）
        if not self.config.keep_temp_files:
            self._cleanup_temp_files()

    def register_temp_file(self, path: Path):
        """注册临时文件"""
        self.temp_files.append(path)
        self.logger.trace(f"注册临时文件: {path}")

    def _cleanup_temp_files(self):
        """清理临时文件"""
        for temp_file in self.temp_files:
            try:
                if temp_file.is_file():
                    temp_file.unlink()
                    self.logger.trace(f"删除临时文件: {temp_file}")
                elif temp_file.is_dir():
                    import shutil
                    shutil.rmtree(temp_file)
                    self.logger.trace(f"删除临时目录: {temp_file}")
            except Exception as e:
                self.logger.warning(f"清理临时文件失败: {temp_file} - {e}")

        # 清空列表
        self.temp_files.clear()


def create_debug_context(config, logger):
    """创建调试上下文"""
    return DebugContext(config, logger)
