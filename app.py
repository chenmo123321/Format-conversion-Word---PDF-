# -*- coding: utf-8 -*-
"""批量格式转换器 · 统一入口（GUI + CLI 路由）。

  * 无参数：启动图形界面（双击 exe 即此模式）。
  * 带参数：按命令行模式运行（等同 converter.cli，例：批量格式转换器.exe 文件夹 -o 输出 --merge）。
  * --gui：强制启动图形界面。
  * --smoke-*：内部冒烟测试参数（开发/测试用）。
"""
import sys


def main(argv=None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv and argv[0] == "--gui":
        from converter.gui import main as gui_main
        return gui_main(argv[1:])
    if argv and argv[0].startswith("--smoke"):
        from converter.gui import main as gui_main
        return gui_main(argv)
    if argv:
        from converter.cli import main as cli_main
        return cli_main(argv)
    from converter.gui import main as gui_main
    return gui_main([])


if __name__ == "__main__":
    raise SystemExit(main())
