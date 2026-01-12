"""
快捷键监听模块 - 使用 RegisterHotKey Windows API

全局快捷键监听、消息循环、触发回调
"""

import ctypes
import ctypes.wintypes
from typing import Callable, Optional, Tuple


# Windows 常量
MOD_ALT = 0x0001
MOD_CONTROL = 0x0002
MOD_SHIFT = 0x0004
MOD_WIN = 0x0008

WM_HOTKEY = 0x0312

# Windows API
user32 = ctypes.windll.user32


class HotKeyError(Exception):
    """快捷键错误"""
    pass


class HotKeyManager:
    """全局快捷键管理器"""

    def __init__(self, logger):
        self.logger = logger
        self._hotkey_id = 1
        self._modifiers = 0
        self._vk = 0
        self._callback: Optional[Callable] = None
        self._registered = False
        self._running = False

    def parse_modifiers(self, mod_str: str) -> int:
        """
        解析修饰符字符串

        Args:
            mod_str: 修饰符字符串，如 "ctrl+alt" 或 "ctrl+shift+win"

        Returns:
            Windows 修饰符标志
        """
        modifiers = 0
        parts = mod_str.lower().replace(" ", "").split("+")

        for part in parts:
            if part == "ctrl" or part == "control":
                modifiers |= MOD_CONTROL
            elif part == "alt":
                modifiers |= MOD_ALT
            elif part == "shift":
                modifiers |= MOD_SHIFT
            elif part == "win" or part == "windows":
                modifiers |= MOD_WIN
            else:
                self.logger.warning(f"未知的修饰符: {part}")

        return modifiers

    def parse_key(self, key_str: str) -> int:
        """
        解析按键字符串

        Args:
            key_str: 按键字符串，如 "V" 或 "F1"

        Returns:
            虚拟键码
        """
        # 单个字母
        if len(key_str) == 1 and key_str.isalpha():
            return ord(key_str.upper())

        # 数字键
        if len(key_str) == 1 and key_str.isdigit():
            return ord(key_str)

        # 特殊键
        special_keys = {
            "F1": 0x70, "F2": 0x71, "F3": 0x72, "F4": 0x73, "F5": 0x74,
            "F6": 0x75, "F7": 0x76, "F8": 0x77, "F9": 0x78, "F10": 0x79,
            "F11": 0x7A, "F12": 0x7B,
            "SPACE": 0x20, "ENTER": 0x0D, "RETURN": 0x0D,
            "TAB": 0x09, "ESC": 0x1B, "ESCAPE": 0x1B,
            "BACKSPACE": 0x08, "DELETE": 0x2E, "INSERT": 0x2D,
            "HOME": 0x24, "END": 0x23,
            "LEFT": 0x25, "UP": 0x26, "RIGHT": 0x27, "DOWN": 0x28,
            "PAGEUP": 0x21, "PAGEDOWN": 0x22,
        }

        upper_key = key_str.upper()
        if upper_key in special_keys:
            return special_keys[upper_key]

        # 尝试 VK_* 常量
        try:
            return getattr(ctypes.wintypes, f"VK_{upper_key}")
        except AttributeError:
            raise HotKeyError(f"未知的按键: {key_str}")

    def register(
        self,
        modifiers: str,
        key: str,
        callback: Callable[[], None]
    ) -> bool:
        """
        注册全局快捷键

        Args:
            modifiers: 修饰符字符串（如 "ctrl+alt"）
            key: 按键字符串（如 "V"）
            callback: 触发时调用的函数

        Returns:
            是否注册成功

        Raises:
            HotKeyError: 注册失败
        """
        if self._registered:
            raise HotKeyError("快捷键已注册")

        self._modifiers = self.parse_modifiers(modifiers)
        self._vk = self.parse_key(key)
        self._callback = callback

        # 注册快捷键
        if not user32.RegisterHotKey(None, self._hotkey_id, self._modifiers, self._vk):
            error = ctypes.get_last_error()
            raise HotKeyError(f"注册快捷键失败，错误码: {error}")

        self._registered = True
        self.logger.info(f"注册快捷键: modifiers={modifiers}, key={key}")

        return True

    def unregister(self):
        """注销快捷键"""
        if self._registered:
            user32.UnregisterHotKey(None, self._hotkey_id)
            self._registered = False
            self.logger.info("注销快捷键")

    def _message_loop(self):
        """消息循环"""
        # 定义消息结构
        class MSG(ctypes.Structure):
            _fields_ = [
                ("hWnd", ctypes.wintypes.HWND),
                ("message", ctypes.wintypes.UINT),
                ("wParam", ctypes.wintypes.WPARAM),
                ("lParam", ctypes.wintypes.LPARAM),
                ("time", ctypes.wintypes.DWORD),
                ("pt", ctypes.wintypes.POINT),
            ]

        msg = MSG()
        lpmsg = ctypes.pointer(msg)

        self._running = True
        self.logger.info("消息循环启动")

        while self._running:
            # 获取消息
            b_ret = user32.GetMessageA(lpmsg, None, 0, 0)

            if b_ret == 0:  # WM_QUIT
                break
            if b_ret == -1:  # 错误
                self.logger.error("GetMessage 失败")
                break

            # 处理消息
            if msg.message == WM_HOTKEY:
                self.logger.trace(f"收到快捷键: id={msg.wParam}")
                self._on_hotkey()

            # 转发消息
            user32.TranslateMessage(lpmsg)
            user32.DispatchMessageA(lpmsg)

        self.logger.info("消息循环结束")

    def _on_hotkey(self):
        """快捷键触发回调"""
        if self._callback:
            try:
                self.logger.debug("执行快捷键回调")
                self._callback()
            except Exception as e:
                self.logger.error(f"快捷键回调执行失败: {e}", exc_info=True)

    def start(self):
        """启动消息循环（阻塞）"""
        if not self._registered:
            raise HotKeyError("快捷键未注册")

        self._message_loop()

    def stop(self):
        """停止消息循环"""
        self._running = False
        # 发送 WM_QUIT
        user32.PostQuitMessage(0)

    @property
    def is_registered(self) -> bool:
        """是否已注册"""
        return self._registered


def create_hotkey_manager(logger) -> HotKeyManager:
    """
    创建快捷键管理器

    Args:
        logger: Logger 实例

    Returns:
        HotKeyManager 实例
    """
    return HotKeyManager(logger)
