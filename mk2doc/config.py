"""
配置管理模块

读取 config.json、环境变量覆盖、命令行参数解析
"""

import os
import json
import argparse
from pathlib import Path
from typing import Any, Optional, Dict


# 默认配置 - 对应 DR-30
DEFAULT_CONFIG = {
    "hotkey": {
        "modifiers": "ctrl+alt",  # ctrl, alt, shift, win 的组合
        "key": "V",                # 按键
    },
    "pandoc": {
        "executable": "pandoc",
        "args": ["-f", "gfm", "--wrap=none"],
        "extraArgs": [],
        "timeout": 60,
    },
    "word": {
        "maxRetries": 3,
        "retryDelay": 0.5,
    },
    "tempFiles": {
        "keepTempFiles": False,
        "tempFileDir": None,  # None = 系统临时目录
    },
    "debug": {
        "enabled": False,
        "level": "INFO",
        "logFile": "mk2doc_debug.log",
        "consoleOutput": True,
        "jsonOutput": False,
        "keepTempFiles": False,
        "tempFileDir": None,
        "logPandocOutput": True,
        "logWordComCalls": True,
        "performanceTracking": True,
        "maxLogSize": "10MB",
        "maxLogFiles": 5,
        "colorOutput": True,
        "timestampFormat": "%Y-%m-%d %H:%M:%S.%f",
    },
}


class Config:
    """配置管理器"""

    def __init__(self, config_path: Optional[Path] = None):
        """
        初始化配置

        Args:
            config_path: 配置文件路径，默认为 ./config.json
        """
        self.config_path = config_path or Path(__file__).parent.parent / "config.json"
        self._config: Dict[str, Any] = {}
        self._cli_args: Optional[argparse.Namespace] = None
        self._load()

    def _load(self):
        """加载配置"""
        # 1. 从默认配置开始
        self._config = DEFAULT_CONFIG.copy()

        # 2. 从配置文件覆盖
        if self.config_path.exists():
            try:
                with open(self.config_path, "r", encoding="utf-8") as f:
                    file_config = json.load(f)
                self._deep_merge(self._config, file_config)
            except (json.JSONDecodeError, IOError) as e:
                print(f"Warning: Failed to load config file: {e}")

        # 3. 从环境变量覆盖
        self._load_from_env()

    def _deep_merge(self, base: dict, override: dict):
        """深度合并字典"""
        for key, value in override.items():
            if key in base and isinstance(base[key], dict) and isinstance(value, dict):
                self._deep_merge(base[key], value)
            else:
                base[key] = value

    def _load_from_env(self):
        """从环境变量加载配置"""
        # 调试开关
        if os.getenv("MK2DOC_DEBUG"):
            self.set("debug.enabled", os.getenv("MK2DOC_DEBUG").lower() in ("1", "true", "yes"))

        # 日志级别
        if os.getenv("MK2DOC_LOG_LEVEL"):
            self.set("debug.level", os.getenv("MK2DOC_LOG_LEVEL"))

        # 日志文件
        if os.getenv("MK2DOC_LOG_FILE"):
            self.set("debug.logFile", os.getenv("MK2DOC_LOG_FILE"))

    def parse_args(self, argv: Optional[list] = None) -> argparse.Namespace:
        """
        解析命令行参数

        Args:
            argv: 参数列表，默认为 sys.argv[1:]

        Returns:
            解析后的参数命名空间
        """
        parser = argparse.ArgumentParser(
            prog="mk2doc",
            description="Markdown 剪贴板 → Pandoc → Word 插入工具",
        )

        # 调试选项 - DR-4
        debug_group = parser.add_argument_group("调试选项")
        debug_group.add_argument(
            "--debug", "-d",
            action="store_true",
            help="启用调试模式",
        )
        debug_group.add_argument(
            "--verbose", "-v",
            action="count",
            default=0,
            help="增加日志详细程度 (-v=DEBUG, -vv=TRACE)",
        )
        debug_group.add_argument(
            "--log-file",
            type=str,
            help="指定日志文件路径",
        )

        # 诊断工具 - DR-21
        diag_group = parser.add_argument_group("诊断工具")
        diag_group.add_argument(
            "--diagnose",
            action="store_true",
            help="运行完整诊断套件",
        )
        diag_group.add_argument(
            "--test-clipboard",
            action="store_true",
            help="测试剪贴板读取",
        )
        diag_group.add_argument(
            "--dry-run",
            action="store_true",
            help="只检查不执行",
        )

        # 其他
        parser.add_argument(
            "--version",
            action="version",
            version="mk2doc 0.1.0",
        )
        parser.add_argument(
            "--config",
            type=str,
            help="指定配置文件路径",
        )

        self._cli_args = parser.parse_args(argv)

        # 应用命令行参数覆盖
        self._apply_cli_args()

        return self._cli_args

    def _apply_cli_args(self):
        """应用命令行参数到配置"""
        if not self._cli_args:
            return

        # --debug 启用调试模式
        if self._cli_args.debug:
            self.set("debug.enabled", True)
            self.set("debug.level", "DEBUG")

        # --verbose 设置日志级别
        if self._cli_args.verbose >= 1:
            self.set("debug.level", "DEBUG")
        if self._cli_args.verbose >= 2:
            self.set("debug.level", "TRACE")

        # --log-file
        if self._cli_args.log_file:
            self.set("debug.logFile", self._cli_args.log_file)

    def get(self, key: str, default: Any = None) -> Any:
        """
        获取配置值（支持点号分隔的路径）

        Args:
            key: 配置键，如 "debug.level" 或 "hotkey.modifiers"
            default: 默认值

        Returns:
            配置值
        """
        keys = key.split(".")
        value = self._config

        for k in keys:
            if isinstance(value, dict):
                value = value.get(k)
                if value is None:
                    return default
            else:
                return default

        return value

    def set(self, key: str, value: Any):
        """
        设置配置值（支持点号分隔的路径）

        Args:
            key: 配置键
            value: 配置值
        """
        keys = key.split(".")
        config = self._config

        for k in keys[:-1]:
            if k not in config:
                config[k] = {}
            config = config[k]

        config[keys[-1]] = value

    @property
    def is_debug(self) -> bool:
        """是否调试模式"""
        return self.get("debug.enabled", False)

    @property
    def log_level(self) -> str:
        """日志级别"""
        return self.get("debug.level", "INFO")

    @property
    def log_file(self) -> Optional[str]:
        """日志文件路径"""
        return self.get("debug.logFile")

    @property
    def keep_temp_files(self) -> bool:
        """是否保留临时文件"""
        return self.get("debug.keepTempFiles", False)

    @property
    def temp_file_dir(self) -> Optional[Path]:
        """临时文件目录"""
        dir_str = self.get("debug.tempFileDir") or self.get("tempFiles.tempFileDir")
        return Path(dir_str) if dir_str else None

    @property
    def hotkey_modifiers(self) -> str:
        """快捷键修饰符"""
        return self.get("hotkey.modifiers", "ctrl+alt")

    @property
    def hotkey_key(self) -> str:
        """快捷键按键"""
        return self.get("hotkey.key", "V")

    @property
    def pandoc_executable(self) -> str:
        """Pandoc 可执行文件路径"""
        return self.get("pandoc.executable", "pandoc")

    @property
    def pandoc_args(self) -> list:
        """Pandoc 基础参数"""
        return self.get("pandoc.args", ["-f", "gfm", "--wrap=none"])

    @property
    def pandoc_extra_args(self) -> list:
        """Pandoc 额外参数"""
        return self.get("pandoc.extraArgs", [])

    @property
    def pandoc_timeout(self) -> int:
        """Pandoc 超时时间（秒）"""
        return self.get("pandoc.timeout", 60)

    def __repr__(self) -> str:
        return f"Config(debug={self.is_debug}, log_level={self.log_level})"


# 全局配置实例
_config: Optional[Config] = None


def get_config(config_path: Optional[Path] = None) -> Config:
    """获取全局配置实例"""
    global _config
    if _config is None:
        _config = Config(config_path)
    return _config


def init_config(argv: Optional[list] = None) -> Config:
    """
    初始化全局配置（包括解析命令行参数）

    Args:
        argv: 命令行参数列表

    Returns:
        配置实例
    """
    global _config
    _config = Config()
    _config.parse_args(argv)
    return _config
