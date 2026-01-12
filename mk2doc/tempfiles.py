"""
临时文件管理 - 实现 DR-8~9

临时目录创建、调试模式保留、中间产物保留、清理策略
"""

import tempfile
import shutil
from pathlib import Path
from typing import Optional, List
from datetime import datetime
from contextlib import contextmanager


class TempFileManager:
    """临时文件管理器"""

    def __init__(self, config, logger):
        self.config = config
        self.logger = logger
        self._temp_dir: Optional[Path] = None
        self._files: List[Path] = []
        self._keep = config.keep_temp_files

    def create_temp_dir(self) -> Path:
        """
        创建临时目录 - DR-8

        Returns:
            临时目录路径
        """
        if self._keep:
            # 调试模式：保留到固定目录
            custom_dir = self.config.temp_file_dir
            if custom_dir:
                base_dir = Path(custom_dir)
            else:
                # 默认使用 %TEMP%\mk2doc_debug\%TIMESTAMP%\
                base_dir = Path(tempfile.gettempdir()) / "mk2doc_debug"

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            temp_dir = base_dir / f"mk2doc_{timestamp}"
            temp_dir.mkdir(parents=True, exist_ok=True)
            self.logger.info(f"创建临时目录（保留）: {temp_dir}")
        else:
            # 正常模式：使用系统临时目录
            temp_dir = Path(tempfile.mkdtemp(prefix="mk2doc_"))
            self.logger.trace(f"创建临时目录: {temp_dir}")

        self._temp_dir = temp_dir
        return temp_dir

    def get_temp_dir(self) -> Path:
        """获取当前临时目录"""
        if self._temp_dir is None:
            self.create_temp_dir()
        return self._temp_dir

    def create_temp_file(self, suffix: str, content: Optional[str] = None) -> Path:
        """
        创建临时文件 - DR-9

        Args:
            suffix: 文件后缀（如 .md, .docx）
            content: 文件内容（可选）

        Returns:
            临时文件路径
        """
        temp_dir = self.get_temp_dir()

        # 创建文件
        with tempfile.NamedTemporaryFile(
            dir=temp_dir,
            suffix=suffix,
            delete=False,
            mode="w" if content else "wb",
            encoding="utf-8" if content else None,
        ) as f:
            if content:
                f.write(content)
            temp_path = Path(f.name)

        self._files.append(temp_path)
        self.logger.trace(f"创建临时文件: {temp_path.name}")

        return temp_path

    def register_file(self, path: Path):
        """
        注册已存在的临时文件

        Args:
            path: 文件路径
        """
        self._files.append(path)
        self.logger.trace(f"注册临时文件: {path.name}")

    def list_files(self) -> List[Path]:
        """
        列出所有临时文件 - DR-8

        Returns:
            文件路径列表
        """
        return self._files.copy()

    def cleanup(self):
        """
        清理临时文件 - DR-8

        如果是调试模式（keep=True），则不删除
        """
        if self._keep:
            self.logger.info(f"保留临时文件: {self._temp_dir}")
            self._log_file_list()
            return

        if not self._temp_dir:
            return

        try:
            # 删除目录及所有内容
            shutil.rmtree(self._temp_dir)
            self.logger.debug(f"清理临时目录: {self._temp_dir}")

        except Exception as e:
            self.logger.warning(f"清理临时目录失败: {e}")

        self._temp_dir = None
        self._files.clear()

    def _log_file_list(self):
        """记录临时文件列表"""
        if not self._files:
            return

        self.logger.info(f"临时文件列表 ({len(self._files)} 个文件):")
        for f in self._files:
            size = f.stat().st_size if f.exists() else 0
            self.logger.info(f"  - {f.name} ({size} bytes)")

        if self._temp_dir:
            self.logger.info(f"临时目录: {self._temp_dir}")

    @contextmanager
    def temp_context(self):
        """
        临时文件上下文管理器

        用法:
            with temp_manager.temp_context():
                # 使用临时文件
                pass
            # 自动清理
        """
        temp_dir = self.create_temp_dir()
        try:
            yield temp_dir
        finally:
            self.cleanup()


class IntermediateFiles:
    """中间产物管理 - DR-9"""

    def __init__(self, temp_manager: TempFileManager):
        self.temp_manager = temp_manager
        self.input_md: Optional[Path] = None
        self.output_docx: Optional[Path] = None
        self.pandoc_stdout: Optional[Path] = None
        self.pandoc_stderr: Optional[Path] = None
        self.word_ops_log: Optional[Path] = None

    def create_input_file(self, markdown: str) -> Path:
        """创建输入 Markdown 文件"""
        self.input_md = self.temp_manager.create_temp_file(".md", markdown)
        self.temp_manager.logger.trace(f"输入文件: {self.input_md}")
        return self.input_md

    def create_output_file(self) -> Path:
        """创建输出 DOCX 文件路径"""
        self.output_docx = self.temp_manager.get_temp_dir() / "output.docx"
        self.temp_manager.register_file(self.output_docx)
        return self.output_docx

    def create_pandoc_logs(self) -> tuple[Path, Path]:
        """创建 Pandoc 日志文件"""
        temp_dir = self.temp_manager.get_temp_dir()
        self.pandoc_stdout = temp_dir / "pandoc_stdout.log"
        self.pandoc_stderr = temp_dir / "pandoc_stderr.log"
        return self.pandoc_stdout, self.pandoc_stderr

    def create_word_log(self) -> Path:
        """创建 Word 操作日志文件"""
        self.word_ops_log = self.temp_manager.get_temp_dir() / "word_ops.log"
        return self.word_ops_log

    def list_all(self) -> dict:
        """列出所有中间产物"""
        return {
            "input_md": str(self.input_md) if self.input_md else None,
            "output_docx": str(self.output_docx) if self.output_docx else None,
            "pandoc_stdout": str(self.pandoc_stdout) if self.pandoc_stdout else None,
            "pandoc_stderr": str(self.pandoc_stderr) if self.pandoc_stderr else None,
            "word_ops_log": str(self.word_ops_log) if self.word_ops_log else None,
        }


def create_temp_manager(config, logger) -> TempFileManager:
    """
    创建临时文件管理器

    Args:
        config: 配置对象
        logger: Logger 实例

    Returns:
        TempFileManager 实例
    """
    return TempFileManager(config, logger)
