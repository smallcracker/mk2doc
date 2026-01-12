"""
日志系统模块 - 实现 DR-1~3

支持 6 级日志、多输出目标、结构化日志
"""

import logging
import sys
import json
from pathlib import Path
from datetime import datetime
from threading import current_thread
from typing import Any, Optional
from logging.handlers import RotatingFileHandler


# 添加 TRACE 级别
TRACE_LEVEL = 5
logging.addLevelName(TRACE_LEVEL, "TRACE")


class TraceLogger(logging.Logger):
    """支持 TRACE 级别的 Logger"""

    def trace(self, msg: str, *args, **kwargs):
        """记录 TRACE 级别日志"""
        if self.isEnabledFor(TRACE_LEVEL):
            self._log(TRACE_LEVEL, msg, args, **kwargs)


# 使用自定义 Logger
logging.setLoggerClass(TraceLogger)


class StructuredFormatter(logging.Formatter):
    """结构化日志格式化器 - DR-3"""

    def __init__(
        self,
        include_thread: bool = True,
        timestamp_format: str = "%Y-%m-%d %H:%M:%S.%f"
    ):
        super().__init__()
        self.include_thread = include_thread
        self.timestamp_format = timestamp_format

    def format(self, record: logging.LogRecord) -> str:
        # 时间戳（精确到毫秒）
        timestamp = datetime.fromtimestamp(record.created).strftime(self.timestamp_format)[:-3]

        # 线程 ID
        thread_id = current_thread().ident if self.include_thread else ""

        # 构建结构化日志
        log_data = {
            "timestamp": timestamp,
            "level": record.levelname,
            "module": record.name,
            "function": record.funcName,
            "line": record.lineno,
            "thread": thread_id,
            "message": record.getMessage(),
        }

        # 添加异常信息
        if record.exc_info:
            log_data["exception"] = self.formatException(record.exc_info)

        # 添加额外上下文
        if hasattr(record, "extra_context"):
            log_data["context"] = record.extra_context

        return json.dumps(log_data, ensure_ascii=False)


class ColoredConsoleFormatter(logging.Formatter):
    """带颜色的控制台格式化器 - DR-26"""

    # ANSI 颜色代码
    COLORS = {
        "CRITICAL": "\033[91m",  # 红色
        "ERROR": "\033[91m",     # 红色
        "WARNING": "\033[93m",   # 黄色
        "INFO": "\033[92m",      # 绿色
        "DEBUG": "\033[94m",     # 蓝色
        "TRACE": "\033[36m",     # 青色
    }
    RESET = "\033[0m"

    def __init__(self, timestamp_format: str = "%Y-%m-%d %H:%M:%S.%f"):
        super().__init__()
        self.timestamp_format = timestamp_format

    def format(self, record: logging.LogRecord) -> str:
        timestamp = datetime.fromtimestamp(record.created).strftime(self.timestamp_format)[:-3]
        level = record.levelname
        module = record.name
        message = record.getMessage()

        # 颜色
        color = self.COLORS.get(level, "")
        reset = self.RESET if color else ""

        # 线程
        thread = current_thread().ident

        result = f"{color}[{timestamp}] {level:8} {module}:{record.funcName}:{record.lineno}"
        if thread:
            result += f" [T:{thread}]"
        result += f" {reset}{message}"

        # 异常
        if record.exc_info:
            result += "\n" + self.formatException(record.exc_info)

        return result


class JSONFormatter(logging.Formatter):
    """JSON 格式化器 - 便于工具解析"""

    def format(self, record: logging.LogRecord) -> str:
        timestamp = datetime.fromtimestamp(record.created).isoformat()

        log_data = {
            "timestamp": timestamp,
            "level": record.levelname,
            "logger": record.name,
            "function": record.funcName,
            "line": record.lineno,
            "thread": current_thread().ident,
            "message": record.getMessage(),
        }

        if record.exc_info:
            log_data["exception"] = self.formatException(record.exc_info)

        if hasattr(record, "extra_context"):
            log_data["context"] = record.extra_context

        return json.dumps(log_data, ensure_ascii=False)


def setup_logger(
    name: str = "mk2doc",
    level: str = "INFO",
    log_file: Optional[str] = None,
    console_output: bool = True,
    json_output: bool = False,
    max_bytes: int = 10 * 1024 * 1024,  # 10MB
    backup_count: int = 5,
    timestamp_format: str = "%Y-%m-%d %H:%M:%S.%f",
) -> logging.Logger:
    """
    设置日志系统 - DR-1~3

    Args:
        name: Logger 名称
        level: 日志级别 (CRITICAL/ERROR/WARNING/INFO/DEBUG/TRACE)
        log_file: 日志文件路径
        console_output: 是否输出到控制台
        json_output: 是否使用 JSON 格式
        max_bytes: 单文件最大大小
        backup_count: 保留的历史文件数量
        timestamp_format: 时间戳格式

    Returns:
        配置好的 Logger 实例
    """
    logger = logging.getLogger(name)

    # 转换级别字符串
    level_map = {
        "CRITICAL": logging.CRITICAL,
        "ERROR": logging.ERROR,
        "WARNING": logging.WARNING,
        "INFO": logging.INFO,
        "DEBUG": logging.DEBUG,
        "TRACE": TRACE_LEVEL,
    }
    logger.setLevel(level_map.get(level.upper(), logging.INFO))

    # 清除现有处理器
    logger.handlers.clear()

    # 控制台输出
    if console_output:
        console_handler = logging.StreamHandler(sys.stdout)
        if json_output:
            console_handler.setFormatter(JSONFormatter())
        else:
            console_handler.setFormatter(ColoredConsoleFormatter(timestamp_format))
        logger.addHandler(console_handler)

    # 文件输出
    if log_file:
        log_path = Path(log_file)
        log_path.parent.mkdir(parents=True, exist_ok=True)

        file_handler = RotatingFileHandler(
            log_file,
            maxBytes=max_bytes,
            backupCount=backup_count,
            encoding="utf-8",
        )
        file_handler.setFormatter(StructuredFormatter(timestamp_format=timestamp_format))
        logger.addHandler(file_handler)

    return logger


def get_logger(name: str = "mk2doc") -> logging.Logger:
    """获取已配置的 Logger"""
    return logging.getLogger(name)


def log_with_context(logger: logging.Logger, level: str, msg: str, **context):
    """
    记录带上下文的日志

    Args:
        logger: Logger 实例
        level: 日志级别
        msg: 日志消息
        **context: 上下文数据
    """
    extra = {"extra_context": context} if context else {}
    log_func = getattr(logger, level.lower(), logger.info)
    log_func(msg, extra=extra)


# 默认 Logger 实例
_default_logger: Optional[logging.Logger] = None


def init_logger(config: dict):
    """
    根据配置初始化默认 Logger

    Args:
        config: 调试配置字典
    """
    global _default_logger

    debug_config = config.get("debug", {})

    _default_logger = setup_logger(
        name="mk2doc",
        level=debug_config.get("level", "INFO"),
        log_file=debug_config.get("logFile"),
        console_output=debug_config.get("consoleOutput", True),
        json_output=debug_config.get("jsonOutput", False),
        max_bytes=_parse_size(debug_config.get("maxLogSize", "10MB")),
        backup_count=debug_config.get("maxLogFiles", 5),
        timestamp_format=debug_config.get("timestampFormat", "%Y-%m-%d %H:%M:%S.%f"),
    )


def _parse_size(size_str: str) -> int:
    """解析大小字符串（如 '10MB'）为字节数"""
    size_str = size_str.upper().strip()
    if size_str.endswith("KB"):
        return int(size_str[:-2]) * 1024
    elif size_str.endswith("MB"):
        return int(size_str[:-2]) * 1024 * 1024
    elif size_str.endswith("GB"):
        return int(size_str[:-2]) * 1024 * 1024 * 1024
    else:
        return int(size_str)


def get_default_logger() -> logging.Logger:
    """获取默认 Logger"""
    global _default_logger
    if _default_logger is None:
        _default_logger = setup_logger()
    return _default_logger
