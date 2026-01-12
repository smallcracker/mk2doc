"""
mk2doc 主程序

Markdown 剪贴板 → Pandoc → Word 插入工具
"""

import sys
from pathlib import Path

from mk2doc.config import init_config, get_config
from mk2doc.logger import init_logger, get_logger
from mk2doc.debug import (
    DiagnosticTool,
    setup_exception_handler,
    create_debug_context,
)
from mk2doc.clipboard import create_clipboard_reader, ClipboardError
from mk2doc.pandoc import create_pandoc_runner, PandocError
from mk2doc.word import create_word_client, WordError
from mk2doc.tempfiles import create_temp_manager, IntermediateFiles
from mk2doc.hotkey import create_hotkey_manager, HotKeyError


class Mk2Doc:
    """mk2doc 主应用"""

    def __init__(self):
        # 初始化配置
        self.config = init_config()
        self.cli_args = self.config._cli_args

        # 初始化日志
        init_logger(self.config._config)
        self.logger = get_logger("mk2doc")

        # 设置异常处理
        setup_exception_handler(self.logger)

        # 初始化组件
        self.clipboard = None
        self.pandoc = None
        self.word = None
        self.temp_manager = None
        self.hotkey_manager = None

        self.logger.info(f"mk2doc 启动 (debug={self.config.is_debug})")

    def run(self):
        """运行应用"""
        # 处理诊断模式
        if self.cli_args.diagnose:
            return self._run_diagnose()

        # 处理剪贴板测试
        if self.cli_args.test_clipboard:
            return self._run_test_clipboard()

        # 处理 dry-run
        if self.cli_args.dry_run:
            return self._run_dry_run()

        # 正常运行模式
        self._run_normal()

    def _run_diagnose(self):
        """运行诊断模式"""
        self.logger.info("运行诊断模式...")
        diag = DiagnosticTool(self.config, self.logger)
        diag.run_all()
        diag.print_report()
        return 0

    def _run_test_clipboard(self):
        """测试剪贴板"""
        self.logger.info("测试剪贴板...")
        self.clipboard = create_clipboard_reader(self.logger)
        reader = self.clipboard
        diagnostics = reader.get_diagnostics()
        reader.print_diagnostics()
        return 0

    def _run_dry_run(self):
        """Dry-run 模式"""
        self.logger.info("Dry-run 模式...")
        self._init_components(mock=True)

        # 测试各组件
        self.logger.info("测试 Pandoc...")
        ok, version = self.pandoc.check_version()
        self.logger.info(f"Pandoc: {'OK' if ok else 'FAIL'} - {version}")

        self.logger.info("测试 Word...")
        try:
            self.word.connect()
            state = self.word.get_state()
            self.logger.info(f"Word: OK - 版本={state.version}")
            self.word.disconnect()
        except WordError as e:
            self.logger.error(f"Word: FAIL - {e}")

        return 0

    def _run_normal(self):
        """正常运行模式"""
        # 初始化组件
        self._init_components()

        # 注册快捷键
        try:
            self.hotkey_manager = create_hotkey_manager(self.logger)
            self.hotkey_manager.register(
                modifiers=self.config.hotkey_modifiers,
                key=self.config.hotkey_key,
                callback=self._on_hotkey,
            )
        except HotKeyError as e:
            self.logger.error(f"注册快捷键失败: {e}")
            return 1

        # 显示提示
        print("\n" + "=" * 50)
        print("mk2doc 正在运行".center(50))
        print("=" * 50)
        print(f"快捷键: {self.config.hotkey_modifiers}+{self.config.hotkey_key}")
        print("按 Ctrl+C 退出")
        print("=" * 50 + "\n")

        # 启动消息循环（阻塞）
        try:
            self.hotkey_manager.start()
        except KeyboardInterrupt:
            self.logger.info("收到退出信号")
            self.hotkey_manager.stop()
        finally:
            if self.hotkey_manager:
                self.hotkey_manager.unregister()

        return 0

    def _init_components(self, mock: bool = False):
        """初始化组件"""
        self.clipboard = create_clipboard_reader(self.logger)
        self.pandoc = create_pandoc_runner(self.config, self.logger, mock=mock)
        self.word = create_word_client(self.config, self.logger, mock=mock)
        self.temp_manager = create_temp_manager(self.config, self.logger)

    def _on_hotkey(self):
        """快捷键触发处理"""
        self.logger.info("快捷键触发")
        start_time = __import__("time").time()

        try:
            # 创建调试上下文
            with create_debug_context(self.config, self.logger) as debug_ctx:
                result = self._process_conversion(debug_ctx)

            duration_ms = (__import__("time").time() - start_time) * 1000

            if result["success"]:
                self.logger.info(f"转换成功: {duration_ms:.0f}ms")
                # 显示成功提示
                print(f"\r✓ 已插入 ({duration_ms/1000:.1f}s)    ")
            else:
                self.logger.error(f"转换失败: {result['error']}")
                print(f"\r✗ {result['error']}")

        except Exception as e:
            self.logger.error(f"处理失败: {e}", exc_info=True)
            print(f"\r✗ 错误: {e}")

    def _process_conversion(self, debug_ctx) -> dict:
        """
        处理转换流程

        Returns:
            结果字典
        """
        result = {"success": False, "error": None}

        # 1. 读取剪贴板
        try:
            markdown = self.clipboard.read_text()
            self.logger.info(f"读取剪贴板: {len(markdown)} 字符")
        except ClipboardError as e:
            result["error"] = f"剪贴板错误: {e}"
            return result

        # 2. 创建临时文件
        temp_dir = self.temp_manager.create_temp_dir()
        intermediate = IntermediateFiles(self.temp_manager)

        # 输入文件
        input_file = intermediate.create_input_file(markdown)

        # 输出文件
        output_file = intermediate.create_output_file()

        # 注册到调试上下文
        debug_ctx.register_temp_file(input_file)
        debug_ctx.register_temp_file(output_file)

        # 3. Pandoc 转换
        try:
            self.logger.info("开始 Pandoc 转换...")
            pandoc_result = self.pandoc.convert(input_file, output_file)
            self.logger.info(f"Pandoc 转换完成: {pandoc_result.duration_ms:.0f}ms")
        except PandocError as e:
            result["error"] = f"Pandoc 错误: {e}"
            return result

        # 4. 插入 Word
        try:
            # 连接 Word
            self.word.connect()

            # 插入文件
            insert_result = self.word.insert_file(str(output_file))
            self.logger.info(
                f"文件插入完成: {insert_result['duration_ms']:.0f}ms"
            )

            # 断开连接
            self.word.disconnect()

        except WordError as e:
            result["error"] = f"Word 错误: {e}"
            return result

        result["success"] = True
        return result


def main():
    """主入口"""
    app = Mk2Doc()
    try:
        exit_code = app.run()
        sys.exit(exit_code)
    except Exception as e:
        print(f"Fatal error: {e}")
        sys.exit(1)


if __name__ == "__main__":
    main()
