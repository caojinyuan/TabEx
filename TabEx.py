"""TabExplorer 启动入口；界面与功能代码位于 tabexplorer/ 目录。"""

# 版本号唯一来源：程序、打包脚本 2_build_exe.bat 与旧版本的检查更新都读取这一行。
APP_VERSION = "4.34"

from tabexplorer.optional_components import activate_optional_component_paths

activate_optional_component_paths()


if __name__ == "__main__":
    from multiprocessing import freeze_support
    freeze_support()
    import sys
    if len(sys.argv) > 1 and sys.argv[1] == '--shell-worker':
        from tabexplorer.shell_worker_process import main
        sys.exit(main())
    elif len(sys.argv) > 1 and sys.argv[1] == '--preview':
        from tabexplorer.preview import main
    else:
        from tabexplorer.app import main
    main()
