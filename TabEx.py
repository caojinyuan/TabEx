"""TabEx 启动入口；界面与功能代码位于 tabexplorer/ 目录。"""

# 版本号唯一来源：程序、打包脚本 2_build_exe.bat / 3_release.bat 与旧版本的检查更新都读取这一行。
APP_VERSION = "4.69"

# Set to True and restart (or rebuild the executable) to enable these features.
ENABLE_AI_MCP = False

from tabexplorer.optional_components import activate_optional_component_paths

activate_optional_component_paths()


if __name__ == "__main__":
    from multiprocessing import freeze_support
    freeze_support()
    import sys
    if ENABLE_AI_MCP and len(sys.argv) > 1 and sys.argv[1] == '--mcp-server':
        from tabexplorer.mcp_server import main
        sys.exit(main(sys.argv[2:]))
    elif len(sys.argv) > 1 and sys.argv[1] == '--shell-worker':
        from tabexplorer.shell_worker_process import main
        sys.exit(main())
    elif len(sys.argv) == 4 and sys.argv[1] == '--shell-recycle-worker':
        from tabexplorer.recycle_worker import main
        exit_code = main(sys.argv[2], sys.argv[3])
        if exit_code:
            sys.exit(exit_code)
    elif len(sys.argv) == 4 and sys.argv[1] == '--force-delete-elevated':
        from tabexplorer.force_delete import elevated_main
        sys.exit(elevated_main(sys.argv[2:]))
    elif len(sys.argv) > 1 and sys.argv[1] == '--apply-update':
        from tabexplorer.updater import apply_main
        sys.exit(apply_main(sys.argv[2:]))
    elif len(sys.argv) > 1 and sys.argv[1] == '--worktime-agent':
        from tabexplorer.worktime_agent import main
        sys.exit(main())
    elif len(sys.argv) > 1 and sys.argv[1] == '--preview-server':
        from tabexplorer.preview import server_main
        server_main(sys.argv[2:])
    elif len(sys.argv) > 1 and sys.argv[1] == '--preview':
        from tabexplorer.preview import main
        main()
    else:
        from tabexplorer.app import main
        main()
