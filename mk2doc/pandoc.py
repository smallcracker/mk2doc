"""
Pandoc 模块 - 实现 DR-12~14

版本检查、执行追踪、参数调试、转换调用
"""

import subprocess
import shutil
from pathlib import Path
from typing import Optional, List, Dict, Tuple
from dataclasses import dataclass


@dataclass
class PandocResult:
    """Pandoc 执行结果"""
    success: bool
    returncode: int
    stdout: str
    stderr: str
    duration_ms: float
    output_file: Optional[Path] = None


class PandocError(Exception):
    """Pandoc 错误"""
    pass


class PandocRunner:
    """Pandoc 运行器"""

    def __init__(self, config, logger):
        self.config = config
        self.logger = logger
        self.executable = config.pandoc_executable
        self._version_checked = False
        self._version = None

    def check_version(self) -> Tuple[bool, str]:
        """
        检查 Pandoc 版本 - DR-12

        Returns:
            (是否可用, 版本信息)
        """
        if self._version_checked:
            return self._version is not None, self._version or ""

        try:
            proc = subprocess.run(
                [self.executable, "--version"],
                capture_output=True,
                text=True,
                timeout=5,
            )

            if proc.returncode == 0:
                # 解析版本
                self._version = proc.stdout.split("\n")[0]
                self._version_checked = True
                self.logger.info(f"Pandoc 版本: {self._version}")
                return True, self._version
            else:
                self._version_checked = True
                return False, f"pandoc 返回码: {proc.returncode}"

        except FileNotFoundError:
            self._version_checked = True
            return False, "pandoc 未找到，请安装并添加到 PATH"
        except subprocess.TimeoutExpired:
            self._version_checked = True
            return False, "pandoc 响应超时"
        except Exception as e:
            self._version_checked = True
            return False, f"检查 pandoc 失败: {e}"

    def convert(
        self,
        input_file: Path,
        output_file: Path,
        extra_args: Optional[List[str]] = None,
    ) -> PandocResult:
        """
        转换 Markdown 到 DOCX

        Args:
            input_file: 输入 Markdown 文件
            output_file: 输出 DOCX 文件
            extra_args: 额外的 Pandoc 参数

        Returns:
            PandocResult 对象

        Raises:
            PandocError: 转换失败
        """
        # 首先检查版本
        if not self._version_checked:
            available, version = self.check_version()
            if not available:
                raise PandocError(f"Pandoc 不可用: {version}")

        # 预处理：替换 LaTeX 公式定界符
        # \[...\] -> $$...$$ (display math)
        # \(...\) -> $...$ (inline math)
        self._preprocess_latex_delimiters(input_file)

        # 构建命令 - DR-13
        args = self._build_args(input_file, output_file, extra_args)

        # 记录命令
        self._log_command(args)

        # 执行
        start_time = __import__("time").time()
        try:
            proc = subprocess.run(
                args,
                capture_output=True,
                text=True,
                timeout=self.config.pandoc_timeout,
                encoding="utf-8",
            )

            duration_ms = (__import__("time").time() - start_time) * 1000

            result = PandocResult(
                success=proc.returncode == 0,
                returncode=proc.returncode,
                stdout=proc.stdout,
                stderr=proc.stderr,
                duration_ms=duration_ms,
                output_file=output_file if proc.returncode == 0 else None,
            )

            # 记录结果 - DR-13
            self._log_result(result)

            if not result.success:
                raise PandocError(
                    f"Pandoc 转换失败 (返回码 {proc.returncode}): {proc.stderr}"
                )

            return result

        except subprocess.TimeoutExpired as e:
            duration_ms = (__import__("time").time() - start_time) * 1000
            self.logger.error(f"Pandoc 执行超时 ({self.config.pandoc_timeout}s)")
            raise PandocError(f"Pandoc 执行超时") from e

    def _build_args(
        self,
        input_file: Path,
        output_file: Path,
        extra_args: Optional[List[str]] = None,
    ) -> List[str]:
        """构建 Pandoc 命令行参数 - DR-14"""
        args = [self.executable]

        # 基础参数
        args.extend(self.config.pandoc_args)

        # 输出文件
        args.extend(["-o", str(output_file)])

        # 额外参数
        if self.config.pandoc_extra_args:
            args.extend(self.config.pandoc_extra_args)

        if extra_args:
            args.extend(extra_args)

        # 输入文件
        args.append(str(input_file))

        return args

    def _log_command(self, args: List[str]):
        """记录 Pandoc 命令 - DR-13"""
        if self.logger.isEnabledFor(20):  # DEBUG
            self.logger.debug(f"Pandoc 命令: {' '.join(args)}")
        else:
            # 简化记录
            args_str = " ".join(args[:5]) + " ..." if len(args) > 5 else " ".join(args)
            self.logger.info(f"执行 Pandoc: {args_str}")

    def _log_result(self, result: PandocResult):
        """记录 Pandoc 结果 - DR-13"""
        self.logger.info(
            f"Pandoc 完成: 耗时={result.duration_ms:.0f}ms, "
            f"返回码={result.returncode}"
        )

        # 记录 stderr（如果存在）
        if result.stderr:
            if self.config.get("debug.logPandocOutput", True):
                self.logger.debug(f"Pandoc stderr: {result.stderr}")

        # 记录 stdout（如果失败）
        if not result.success and result.stdout:
            self.logger.debug(f"Pandoc stdout: {result.stdout[:500]}")

    def _preprocess_latex_delimiters(self, input_file: Path):
        r"""
        预处理 LaTeX 公式定界符

        将 LaTeX 的 \(...\) 和 \[...\] 替换为 pandoc 兼容的 $...$ 和 $$...$$
        同时将公式内的换行替换为空格，以满足 Pandoc 对 display math 格式的要求

        Args:
            input_file: 输入 Markdown 文件
        """
        try:
            # 读取文件内容
            content = input_file.read_text(encoding="utf-8")

            original = content

            # 替换 display math: \[...\] -> $$...$$
            # 需要将公式内的换行替换为空格
            import re

            # 第一步：将 \[...\] 中的多行内容转换为单行
            def replace_display_math(match):
                # 提取公式内容（去掉定界符）
                formula_body = match.group(1)
                # 将换行和多余空格替换为单个空格
                formula_single_line = re.sub(r'\s+', ' ', formula_body)
                return f'$${formula_single_line}$$'

            content = re.sub(
                r'\\\[\s*(.+?)\s*\\\]',
                replace_display_math,
                content,
                flags=re.DOTALL  # 让 . 匹配换行
            )

            # 替换 inline math: \(...\) -> $...$
            content = re.sub(r'\\\(', '$', content)
            content = re.sub(r'\\\)', '$', content)

            # 如果内容有变化，写回文件
            if content != original:
                input_file.write_text(content, encoding="utf-8")
                count_open = original.count(r'\[') + original.count(r'\(')
                self.logger.debug(f"预处理 LaTeX 公式定界符: 处理了 {count_open} 处公式")

        except Exception as e:
            self.logger.warning(f"预处理 LaTeX 定界符失败: {e}")


class MockPandocRunner:
    """模拟 Pandoc 运行器（用于测试）"""

    def __init__(self, logger, mock_output: Optional[Path] = None):
        self.logger = logger
        self.mock_output = mock_output

    def check_version(self) -> Tuple[bool, str]:
        return True, "pandoc 3.0 (mock)"

    def convert(
        self,
        input_file: Path,
        output_file: Path,
        extra_args: Optional[List[str]] = None,
    ) -> PandocResult:
        self.logger.info(f"[MOCK] Pandoc 转换: {input_file} -> {output_file}")

        # 复制输入到输出（模拟）
        import shutil
        if self.mock_output and self.mock_output.exists():
            shutil.copy(self.mock_output, output_file)
        else:
            # 创建空 DOCX
            output_file.write_text(b"PK" + b"\x00" * 100)  # 假的 DOCX

        return PandocResult(
            success=True,
            returncode=0,
            stdout="",
            stderr="",
            duration_ms=100,
            output_file=output_file,
        )


def find_pandoc() -> Optional[str]:
    """
    查找 Pandoc 可执行文件

    Returns:
        Pandoc 路径或 None
    """
    return shutil.which("pandoc")


def create_pandoc_runner(config, logger, mock: bool = False) -> PandocRunner:
    """
    创建 Pandoc 运行器

    Args:
        config: 配置对象
        logger: Logger 实例
        mock: 是否使用模拟模式

    Returns:
        PandocRunner 实例
    """
    if mock:
        return MockPandocRunner(logger)
    return PandocRunner(config, logger)
