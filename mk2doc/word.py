"""
Word 模块 - 实现 DR-15~17

COM 连接和状态检测、操作日志、状态快照、文档插入
"""

import time
import ctypes
import ctypes.wintypes as wintypes
import win32gui
import win32com.client
import win32process
from typing import Optional, Dict, Any
from dataclasses import dataclass


@dataclass
class WordState:
    """Word 状态快照 - DR-17"""
    is_running: bool
    version: Optional[str]
    has_document: bool
    document_name: Optional[str]
    document_count: int
    selection_type: Optional[str]
    cursor_position: Optional[Dict[str, int]]


class WordError(Exception):
    """Word 操作错误"""
    pass


class WordClient:
    """Word COM 客户端"""

    def __init__(self, config, logger):
        self.config = config
        self.logger = logger
        self._app = None
        self._doc = None
        self._foreground_window_caption = None  # 存储前台窗口标题

    def connect(self) -> bool:
        """
        连接到 Word - DR-15

        Returns:
            是否连接成功

        Raises:
            WordError: 连接失败
        """
        # 获取前台窗口
        try:
            hwnd = win32gui.GetForegroundWindow()
            window_title = win32gui.GetWindowText(hwnd)
            self.logger.debug(f"前台窗口: {window_title}")
        except:
            self.logger.warning("无法获取前台窗口")
            hwnd = None
            window_title = ""

        # 枚举所有 Word 进程，找到包含前台文档的那个
        self._app, self._doc = self._find_word_with_foreground_document(hwnd, window_title)

        if not self._app or not self._doc:
            raise WordError("无法确定要插入的文档")

        # 记录状态
        state = self.get_state()
        self.logger.info(
            f"已连接 Word: 版本={state.version}, "
            f"文档={state.document_name}"
        )

        # 提示用户确认
        self.logger.info(f"注意：将插入到文档 '{state.document_name}'")

        return True

    def _find_word_with_foreground_document(self, hwnd, window_title) -> tuple:
        """枚举所有 Word 进程，找到包含前台文档的那个"""
        import win32process

        # 获取前台窗口的进程 ID
        foreground_pid = None
        if hwnd:
            try:
                _, foreground_pid = win32process.GetWindowThreadProcessId(hwnd)
                self.logger.debug(f"前台窗口进程 PID: {foreground_pid}")
            except:
                pass

        # Word 实例列表，存储 (app, 窗口句柄)
        word_instances_data = []

        # 方法1：通过 GetActiveObject 获取 Word 实例
        import win32com.client
        import pythoncom
        try:
            active_app = win32com.client.GetActiveObject("Word.Application")
            if active_app:
                word_instances_data.append((active_app, 0, "ActiveObject"))
        except:
            pass
            
        # 方法1.5: [新增] 通过 ROT (Running Object Table) 获取所有 Word 文档和 Application
        # 这对于多进程 Word (SDI) 或 COM 获取失败时非常有效
        try:
            context = pythoncom.CreateBindCtx(0)
            rot = pythoncom.GetRunningObjectTable()
            enum = rot.EnumRunning()
            
            while True:
                monikers = enum.Next()
                if not monikers:
                    break
                
                for moniker in monikers:
                    try:
                        display_name = moniker.GetDisplayName(context, None)
                        # 简单的过滤：检查是否像 Word 文档
                        if display_name.endswith(".doc") or display_name.endswith(".docx") or display_name.endswith(".docm") or "Word" in display_name:
                            unk = rot.GetObject(moniker)
                            try:
                                disp = unk.QueryInterface(pythoncom.IID_IDispatch)
                                obj = win32com.client.Dispatch(disp)
                                
                                # 尝试获取 Application
                                try:
                                    app = obj.Application
                                    # 将其添加到列表中
                                    # 注意：我们这里没有窗口句柄，所以用 0
                                    # 但我们有文档名称，这对匹配很有帮助
                                    word_instances_data.append((app, 0, f"ROT:{display_name}"))
                                    self.logger.debug(f"从 ROT 获取到 Word 实例: {display_name}")
                                except:
                                    # 也许它本身就是 Application？
                                    if "Word.Application" in display_name: # 极少见
                                         word_instances_data.append((obj, 0, f"ROT:{display_name}"))
                            except:
                                pass
                    except:
                        pass
        except Exception as e:
            self.logger.warning(f"枚举 ROT 失败: {e}")

        # 方法2：枚举所有 Word 窗口，通过窗口句柄获取对应的 Application
        try:
            word_windows = self._enum_word_windows()
            self.logger.debug(f"找到 {len(word_windows)} 个 Word 窗口")

            for whwnd, caption in word_windows:
                self.logger.debug(f"Word 窗口: {caption} (HWND={whwnd})")

                # 尝试通过窗口标题匹配（简单方法）
                # 如果前台窗口标题包含文档名，我们可以推断这是目标文档
                if window_title and foreground_pid:
                    # 获取这个窗口的进程 ID
                    try:
                        _, win_pid = win32process.GetWindowThreadProcessId(whwnd)
                        if win_pid == foreground_pid:
                            self.logger.info(f"找到前台窗口对应的 Word 窗口: {caption}")
                            # 标记这个匹配
                            self._foreground_window_caption = caption
                    except:
                        pass

                # 尝试从这个窗口获取 Word Application
                app = self._get_word_app_from_window(whwnd)
                if app:
                    word_instances_data.append((app, whwnd, caption))
                    self.logger.debug(f"从窗口获取到 Word 实例")
        except Exception as e:
            self.logger.warning(f"枚举 Word 窗口失败: {e}")

        self.logger.info(f"总共找到 {len(word_instances_data)} 个 Word 实例候选项")

        # 检查找到的 Word 实例
        best_match = (None, None)
        best_match_score = 0
        
        # 去重，只保留可用的 Application，避免重复检查
        checked_apps = []

        for app, whwnd, source_info in word_instances_data:
            try:
                # 检查 app 是否可用
                try:
                    # 尝试通过访问 Version 来测试对象是否存活
                    _ = app.Version
                except Exception as e:
                    self.logger.warning(f"跳过无效的 Word 实例 ({source_info}): {e}")
                    continue

                # 简单的去重逻辑：如果这个 app 对象已经在 checked_apps 里（基于 COM 指针比较可能不准确，
                # 但 Python 的 win32com 对象包装器应该是不同的实例），
                # 我们可以尝试比较 Application 的某些特征，例如 Caption 或 Path
                # 这里的简单去重：不做了，宁愿多检查几次，因为不同途径获取的对象可能指向同一进程但包装不同

                self.logger.debug(f"检查 Word 实例 ({source_info})，文档数: {app.Documents.Count}")

                # 列出这个实例的所有文档
                for i in range(app.Documents.Count):
                    try:
                        doc = app.Documents.Item(i + 1)
                        doc_name = doc.Name
                        
                        # 尝试获取文档窗口
                        doc_hwnd = 0
                        doc_caption = ""
                        doc_pid = None
                        
                        try:
                            if doc.Windows.Count > 0:
                                doc_window = doc.Windows(1)
                                doc_caption = doc_window.Caption
                                doc_hwnd = doc_window.Hwnd
                                
                                # 获取文档窗口的进程 ID
                                if doc_hwnd:
                                    _, doc_pid = win32process.GetWindowThreadProcessId(doc_hwnd)
                        except Exception as e:
                             self.logger.trace(f"    获取文档窗口信息失败: {e}")

                        # 匹配评分
                        score = 0
                        
                        # 1. 进程 ID 匹配 (最强证据)
                        if foreground_pid and doc_pid and doc_pid == foreground_pid:
                            score += 100
                            self.logger.info(f"    [匹配] 进程 ID 匹配: {doc_pid}")
                        
                        # 2. 如果 Word 窗口句柄和前台窗口句柄一致 (更强证据)
                        if hwnd and doc_hwnd and hwnd == doc_hwnd:
                             score += 200
                             self.logger.info(f"    [匹配] 窗口句柄完全匹配")

                        # 3. 标题匹配
                        if window_title:
                            if doc_name in window_title:
                                score += 50
                            if doc_caption and doc_caption in window_title:
                                score += 30
                            if doc_caption and window_title in doc_caption:
                                score += 20

                        # 4. 来源窗口匹配
                        if hasattr(self, '_foreground_window_caption') and self._foreground_window_caption:
                            if doc_name in self._foreground_window_caption:
                                score += 40
                            if self._foreground_window_caption in doc_caption:
                                score += 25
                        
                        # 特殊情况：如果是通过窗口获取的 app，且窗口句柄与前台窗口一致，且该文档属于该 app，加分
                        if whwnd and hwnd and whwnd == hwnd:
                             score += 80

                        self.logger.info(f"  文档: {doc_name} - '{doc_caption}' (PID={doc_pid}, 匹配分={score})")

                        if score > best_match_score:
                            best_match = (app, doc)
                            best_match_score = score
                            self.logger.info(f"    -> 新的最佳匹配!")

                    except Exception as e:
                        self.logger.trace(f"枚举文档失败: {e}")

            except Exception as e:
                self.logger.warning(f"检查 Word 实例失败 ({source_info}): {e}")

        # 如果找到匹配
        if best_match[0]:
            self.logger.info(f"选择最佳匹配文档 (分数={best_match_score})")
            return best_match

        # 回退：使用第一个可用的 Word 实例的活动文档
        for app, _, _ in word_instances_data:
             try:
                 if app.Documents.Count > 0:
                     self.logger.warning("未找到匹配文档，使用第一个可用 Word 实例的活动文档")
                     return (app, app.ActiveDocument)
             except:
                 pass

        return (None, None)

    def _enum_word_windows(self) -> list:
        """枚举所有 Word 窗口"""
        result = []

        def callback(hwnd, lParam):
            try:
                class_name = win32gui.GetClassName(hwnd)
                if class_name == 'OpusApp':  # Word 主窗口类名
                    caption = win32gui.GetWindowText(hwnd)
                    if caption:
                        result.append((hwnd, caption))
            except:
                pass
            return True

        try:
            win32gui.EnumWindows(callback, None)
        except Exception as e:
            self.logger.warning(f"EnumWindows 失败: {e}")

        return result

    def _get_word_app_from_window(self, hwnd):
        """从 Word 窗口句柄获取 Application 对象"""
        try:
            import pythoncom
            from ctypes import POINTER, byref

            # 定义 OBJID 客户端常量
            OBJID_CLIENT = -4

            # 获取 IID 的二进制数据
            iid_bytes = bytes(pythoncom.IID_IDispatch)
            
            # 创建 ctypes Buffer
            iid_buffer = (ctypes.c_ubyte * 16).from_buffer_copy(iid_bytes)

            # 定义 AccessibleObjectFromWindow 函数签名
            oleacc = ctypes.windll.oleacc
            oleacc.AccessibleObjectFromWindow.argtypes = [
                wintypes.HWND,
                wintypes.DWORD,
                ctypes.c_void_p,
                POINTER(ctypes.c_void_p)
            ]
            oleacc.AccessibleObjectFromWindow.restype = ctypes.c_long

            # 调用 AccessibleObjectFromWindow
            punk = ctypes.c_void_p()
            
            # 先尝试 OBJID_NATIVEOM (-16)，这通常直接返回 Word Window 对象
            OBJID_NATIVEOM = -16
            hr = oleacc.AccessibleObjectFromWindow(
                hwnd,
                OBJID_NATIVEOM,
                byref(iid_buffer),
                byref(punk)
            )
            
            if hr != 0:
                 # 如果失败，回退到 try OBJID_CLIENT (-4)
                 hr = oleacc.AccessibleObjectFromWindow(
                    hwnd,
                    OBJID_CLIENT,
                    byref(iid_buffer),
                    byref(punk)
                )

            if hr == 0 and punk:
                # 转换为 Word Application
                try:
                    dispatch = pythoncom.ObjectFromAddress(punk.value, pythoncom.IID_IDispatch)
                    
                    # 关键修改：我们需要小心地探测对象类型
                    # 有些对象在 pythoncom.ObjectFromAddress 后只是普通的 IDispatch
                    # 需要通过 win32com.client.Dispatch 包装才能使用 Invoke
                    
                    obj = win32com.client.Dispatch(dispatch)
                    
                    # Log 对象类型以便调试
                    # self.logger.debug(f"获取到 COM 对象: {obj}")

                    # 尝试获取 Application 属性
                    # 注意：如果权限不足或跨进程调用受限，这里可能会抛出异常
                    try:
                        app = obj.Application
                        self.logger.debug(f"通过 .Application 属性获取到 Word Application")
                        return app
                    except Exception:
                         pass

                    # 如果没有 Application 属性，检查是否直接是 Application
                    try:
                        _ = obj.Documents
                        self.logger.debug(f"直接获取到 Word Application")
                        return obj
                    except Exception:
                         pass
                         
                    self.logger.trace(f"获取的对象既没有 Application 也没有 Documents 属性")
                    return None

                except Exception as e:
                    self.logger.trace(f"ObjectFromAddress 转换/属性访问失败: {e}")
            else:
                self.logger.trace(f"AccessibleObjectFromWindow 失败: hr={hr}")

        except Exception as e:
            self.logger.trace(f"从窗口获取 Application 失败: {e}")

        return None

    def get_state(self) -> WordState:
        """
        获取 Word 状态快照 - DR-17

        Returns:
            WordState 对象
        """
        if not self._app:
            return WordState(
                is_running=False,
                version=None,
                has_document=False,
                document_name=None,
                document_count=0,
                selection_type=None,
                cursor_position=None,
            )

        try:
            version = self._app.Version
            doc_count = self._app.Documents.Count

            doc = None
            doc_name = None
            has_doc = False
            selection_type = None
            cursor_pos = None

            try:
                doc = self._app.ActiveDocument
                if doc:
                    has_doc = True
                    doc_name = doc.Name

                    # 选择信息
                    selection = self._app.Selection
                    selection_type = selection.Type  # 0=光标, 1=文本, etc.

                    # 光标位置
                    cursor_pos = {
                        "start": selection.Start,
                        "end": selection.End,
                        "paragraph": selection.Information(4) if hasattr(selection, "Information") else 0,
                    }
            except:
                pass

            return WordState(
                is_running=True,
                version=version,
                has_document=has_doc,
                document_name=doc_name,
                document_count=doc_count,
                selection_type=selection_type,
                cursor_position=cursor_pos,
            )

        except Exception as e:
            self.logger.warning(f"获取 Word 状态失败: {e}")
            return WordState(
                is_running=True,
                version=None,
                has_document=False,
                document_name=None,
                document_count=0,
                selection_type=None,
                cursor_position=None,
            )

    def insert_file(self, file_path: str) -> Dict[str, Any]:
        """
        在光标位置插入文件 - DR-16

        Args:
            file_path: 要插入的文件路径

        Returns:
            操作结果字典

        Raises:
            WordError: 插入失败
        """
        if not self._app or not self._doc:
            raise WordError("未连接到 Word")

        start_time = time.time()
        result = {
            "success": False,
            "duration_ms": 0,
            "error": None,
        }

        try:
            # 记录插入前状态
            before_state = self.get_state()
            self.logger.trace(f"插入前状态: {before_state}")

            # 执行插入 - DR-16
            # InsertFile 参数: FileName, Range, ConfirmConversions, Link, Attachment
            selection = self._app.Selection

            # 确保路径格式正确（使用绝对路径）
            from pathlib import Path
            abs_path = str(Path(file_path).resolve())

            self.logger.trace(f"插入文件路径: {abs_path}")

            selection.InsertFile(
                FileName=abs_path,
                ConfirmConversions=False,
                Link=False,
                Attachment=False
            )

            # 等待 Word 完成插入操作
            # 确保文件被完全读取（Word InsertFile 可能是异步的）
            import time as time_module
            time_module.sleep(0.5)  # 等待 500ms 让 Word 完成读取

            # 记录结果
            duration_ms = (time.time() - start_time) * 1000
            result["duration_ms"] = duration_ms
            result["success"] = True

            self.logger.info(f"文件插入成功: {file_path} ({duration_ms:.0f}ms)")

            # 记录插入后状态
            after_state = self.get_state()
            self.logger.trace(f"插入后状态: {after_state}")

        except Exception as e:
            duration_ms = (time.time() - start_time) * 1000
            result["duration_ms"] = duration_ms
            result["error"] = str(e)

            self.logger.error(f"文件插入失败: {e}")
            raise WordError(f"文件插入失败: {e}") from e

        return result

    def get_document_stats(self) -> Dict[str, int]:
        """
        获取文档统计信息 - DR-17

        Returns:
            统计信息字典
        """
        if not self._doc:
            return {}

        try:
            stats = self._doc.ComputeStatistics(2)  # 2 = wdStatisticWords
            return {
                "words": stats,
                "characters": self._doc.Characters.Count,
                "paragraphs": self._doc.Paragraphs.Count,
                "pages": self._doc.ComputeStatistics(1),  # 1 = wdStatisticPages
            }
        except Exception as e:
            self.logger.warning(f"获取文档统计失败: {e}")
            return {}

    def log_com_call(self, method: str, args: tuple = (), result: Any = None, duration_ms: float = 0):
        """
        记录 COM 调用 - DR-16

        Args:
            method: 方法名
            args: 参数元组
            result: 返回值
            duration_ms: 耗时
        """
        if self.config.get("debug.logWordComCalls", True):
            self.logger.trace(
                f"COM 调用: {method}({args[:2] if args else ''}) "
                f"-> {type(result).__name__ if result else None} "
                f"({duration_ms:.0f}ms)"
            )

    def disconnect(self):
        """断开连接"""
        self._doc = None
        self._app = None
        self.logger.debug("断开 Word 连接")


class MockWordClient:
    """模拟 Word 客户端（用于测试）"""

    def __init__(self, logger):
        self.logger = logger
        self._inserted_files = []

    def connect(self) -> bool:
        self.logger.info("[MOCK] 连接到 Word")
        return True

    def get_state(self) -> WordState:
        return WordState(
            is_running=True,
            version="16.0 (mock)",
            has_document=True,
            document_name="test.docx",
            document_count=1,
            selection_type="0",
            cursor_position={"start": 0, "end": 0},
        )

    def insert_file(self, file_path: str) -> Dict[str, Any]:
        self.logger.info(f"[MOCK] 插入文件: {file_path}")
        self._inserted_files.append(file_path)
        return {
            "success": True,
            "duration_ms": 50,
            "error": None,
        }

    def get_document_stats(self) -> Dict[str, int]:
        return {"words": 100, "characters": 500, "paragraphs": 5, "pages": 1}

    def disconnect(self):
        self.logger.debug("[MOCK] 断开 Word 连接")


def create_word_client(config, logger, mock: bool = False) -> WordClient:
    """
    创建 Word 客户端

    Args:
        config: 配置对象
        logger: Logger 实例
        mock: 是否使用模拟模式

    Returns:
        WordClient 实例
    """
    if mock:
        return MockWordClient(logger)
    return WordClient(config, logger)
