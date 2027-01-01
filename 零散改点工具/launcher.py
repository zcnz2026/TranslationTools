"""安装包入口：先加载已下载的更新包（如有），再启动软件。源码运行仍直接用 app_gui.py。"""

import code_patch

if __name__ == "__main__":
    code_patch.boot()
