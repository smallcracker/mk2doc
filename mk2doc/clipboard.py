"""
剪贴板模块 - 实现 DR-10~11

读取剪贴板文本、剪贴板诊断、测试模式支持
"""

import win32clipboard
from typing import Optional, Tuple


class ClipboardError(Exception):
    """剪贴板错误"""
    pass


class ClipboardReader:
    """剪贴板读取器"""

    def __init__(self, logger):
        self.logger = logger

    def read_text(self) -> str:
        """
        读取剪贴板文本

        Returns:
            剪贴板中的文本内容

        Raises:
            ClipboardError: 剪贴板读取失败
        """
        start_time = __import__("time").time()

        try:
            win32clipboard.OpenClipboard()
            try:
                # 检查是否有文本格式
                if not win32clipboard.IsClipboardFormatAvailable(win32clipboard.CF_UNICODETEXT):
                    raise ClipboardError("剪贴板不包含文本")

                text = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)

                if not text or not text.strip():
                    raise ClipboardError("剪贴板为空")

                # 记录诊断信息 - DR-10
                elapsed_ms = (__import__("time").time() - start_time) * 1000
                self.logger.debug(
                    f"读取剪贴板: 长度={len(text)}, 耗时={elapsed_ms:.0f}ms"
                )

                if self.logger.isEnabledFor(10):  # TRACE level
                    self.logger.trace(f"剪贴板内容: {text[:200]}...")

                return text

            finally:
                win32clipboard.CloseClipboard()

        except Exception as e:
            self.logger.error(f"读取剪贴板失败: {e}")
            raise ClipboardError(f"读取剪贴板失败: {e}") from e

    def get_diagnostics(self) -> dict:
        """
        获取剪贴板诊断信息 - DR-10

        Returns:
            诊断信息字典
        """
        diagnostics = {
            "has_text": False,
            "text_length": 0,
            "formats": [],
            "encoding": "unknown",
            "has_unicode": False,
            "preview": "",
            "error": None,
        }

        try:
            win32clipboard.OpenClipboard()
            try:
                # 枚举所有格式
                format_id = 0
                while True:
                    format_id = win32clipboard.EnumClipboardFormats(format_id)
                    if format_id == 0:
                        break
                    try:
                        format_name = win32clipboard.GetClipboardFormatName(format_id)
                    except:
                        # 标准格式没有名称
                        format_names = {
                            1: "CF_TEXT",
                            13: "CF_UNICODETEXT",
                            49154: "CF_HTML",
                        }
                        format_name = format_names.get(format_id, f"Format_{format_id}")
                    diagnostics["formats"].append(format_name)

                # 检查 Unicode 文本
                if win32clipboard.IsClipboardFormatAvailable(win32clipboard.CF_UNICODETEXT):
                    diagnostics["has_unicode"] = True
                    text = win32clipboard.GetClipboardData(win32clipboard.CF_UNICODETEXT)
                    diagnostics["has_text"] = True
                    diagnostics["text_length"] = len(text)
                    diagnostics["preview"] = text[:200]

                    # 检测编码问题
                    try:
                        text.encode("utf-8")
                        diagnostics["encoding"] = "utf-8"
                    except:
                        diagnostics["encoding"] = "unknown"

            finally:
                win32clipboard.CloseClipboard()

        except Exception as e:
            diagnostics["error"] = str(e)
            self.logger.warning(f"获取剪贴板诊断信息失败: {e}")

        return diagnostics

    def print_diagnostics(self):
        """打印剪贴板诊断信息"""
        diag = self.get_diagnostics()

        print("\n剪贴板诊断:")
        print("-" * 40)
        print(f"包含文本: {diag['has_text']}")
        print(f"文本长度: {diag['text_length']}")
        print(f"编码: {diag['encoding']}")
        print(f"支持格式: {', '.join(diag['formats'][:10])}")
        if diag['preview']:
            print(f"预览: {diag['preview'][:100]}...")
        print()


class MockClipboard:
    """模拟剪贴板（用于测试） - DR-11"""

    def __init__(self, mock_content: str):
        self.mock_content = mock_content

    def read_text(self) -> str:
        return self.mock_content

    def get_diagnostics(self) -> dict:
        return {
            "has_text": True,
            "text_length": len(self.mock_content),
            "formats": ["MOCK"],
            "encoding": "utf-8",
            "has_unicode": True,
            "preview": self.mock_content[:200],
            "error": None,
        }


def create_clipboard_reader(logger, mock_content: Optional[str] = None):
    """
    创建剪贴板读取器

    Args:
        logger: Logger 实例
        mock_content: 模拟内容（用于测试）

    Returns:
        剪贴板读取器实例
    """
    if mock_content is not None:
        logger.info(f"使用模拟剪贴板: {len(mock_content)} 字符")
        return MockClipboard(mock_content)
    return ClipboardReader(logger)
