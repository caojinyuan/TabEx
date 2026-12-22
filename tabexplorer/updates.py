"""检查 GitHub 新版本。"""

from PyQt5.QtCore import pyqtSignal, Qt, QThread, QUrl

from .i18n import tr
from .constants import APP_VERSION
from .debuglog import debug_print


UPDATE_RELEASE_API = "https://api.github.com/repos/caojinyuan/TabEx/releases/latest"
UPDATE_SOURCE_URL = "https://raw.githubusercontent.com/caojinyuan/TabEx/{tag}/TabEx.py"
UPDATE_RELEASES_PAGE = "https://github.com/caojinyuan/TabEx/releases"
UPDATE_CHECK_INTERVAL_S = 24 * 60 * 60
UPDATE_CHECK_DELAY_MS = 30 * 1000


def _version_tuple(text):
    """'3.75' / 'v3.75' -> (3, 75)；无法识别返回 None。"""
    import re
    match = re.fullmatch(r'v?(\d+(?:\.\d+)*)', str(text or '').strip())
    return tuple(int(part) for part in match.group(1).split('.')) if match else None


def _fetch_latest_release(timeout=10):
    """查询 GitHub 最新发布，并读取该发布源码开头的 APP_VERSION（发布标签与软件版本号不同）。"""
    import json
    import re
    import urllib.request
    headers = {'User-Agent': f'TabEx/{APP_VERSION}', 'Accept': 'application/vnd.github+json'}
    request = urllib.request.Request(UPDATE_RELEASE_API, headers=headers)
    with urllib.request.urlopen(request, timeout=timeout) as response:
        release = json.loads(response.read(1024 * 1024).decode('utf-8'))
    tag = str(release.get('tag_name') or '')
    if not re.fullmatch(r'[A-Za-z0-9._-]{1,64}', tag):
        raise ValueError(tr("发布标签无效"))
    page = str(release.get('html_url') or '')
    if not page.startswith(UPDATE_RELEASES_PAGE + '/'):
        page = UPDATE_RELEASES_PAGE
    from . import updater
    try:
        manifest = updater.fetch_signed_manifest(release, timeout=timeout)
    except updater.UpdateError as error:
        # 签名或清单无效：不提供应用内安装，只提示发布页（防止被篡改的发布被自动安装）
        debug_print(f"[Update] signed manifest rejected for {tag}: {error}")
        manifest = None
    if manifest is not None:
        return {'tag': tag, 'version': manifest['version'], 'url': page, 'manifest': manifest}
    version = ''
    try:
        source = urllib.request.Request(UPDATE_SOURCE_URL.format(tag=tag),
                                        headers={'User-Agent': headers['User-Agent'], 'Range': 'bytes=0-4095'})
        with urllib.request.urlopen(source, timeout=timeout) as response:
            head = response.read(4096).decode('utf-8', 'replace')
        match = re.search(r'^APP_VERSION\s*=\s*["\']([^"\']+)["\']', head, re.M)
        if match and _version_tuple(match.group(1)):
            version = match.group(1)
    except Exception as error:
        debug_print(f"[Update] cannot read version of {tag}: {error}")
    return {'tag': tag, 'version': version, 'url': page}


def _update_error_text(error):
    import socket
    import urllib.error
    if isinstance(error, urllib.error.HTTPError):
        if error.code in (403, 429):
            return tr("GitHub 请求过于频繁，请稍后再试")
        return tr("GitHub 返回错误 {}").format(error.code)
    if isinstance(error, (socket.timeout, TimeoutError)):
        return tr("连接 GitHub 超时")
    if isinstance(error, urllib.error.URLError):
        return tr("无法连接 GitHub：{}").format(error.reason)
    return tr("无法读取发布信息：{}").format(error)


def _open_release_page(url):
    from PyQt5.QtGui import QDesktopServices
    target = url if str(url).startswith(UPDATE_RELEASES_PAGE + '/') else UPDATE_RELEASES_PAGE
    QDesktopServices.openUrl(QUrl(target))


class UpdateDownloadWorker(QThread):
    """下载、校验并解压签名发布包；完成后 result 含 staged 目录或 error。"""
    progressed = pyqtSignal(object, object)  # done, total（字节，可能超过 int32）
    completed = pyqtSignal(object)

    def __init__(self, manifest):
        super().__init__()
        self.manifest = manifest
        self._cancel = False

    def cancel(self):
        self._cancel = True

    def run(self):
        from . import updater
        try:
            staged = updater.prepare_update(self.manifest, progress=self.progressed.emit,
                                            cancelled=lambda: self._cancel)
            result = {'staged': staged, 'version': self.manifest['version']}
        except updater.UpdateCancelled:
            result = {'cancelled': True}
        except Exception as error:
            result = {'error': _update_error_text(error) if not isinstance(error, updater.UpdateError)
                      else str(error)}
        self.completed.emit(result)


def show_update_dialog(owner, result):
    """新版本提示窗口：显示更新说明；签名发布可一键下载安装，否则打开发布页。返回对话框。"""
    from PyQt5.QtWidgets import (QDialog, QHBoxLayout, QLabel, QPlainTextEdit, QProgressBar, QPushButton,
                                 QVBoxLayout)
    from . import theme as _theme
    from . import updater
    from .system import format_file_size

    manifest = result.get('manifest')
    url = result.get('url') or UPDATE_RELEASES_PAGE
    dialog = QDialog(owner)
    dialog.setWindowTitle(tr("发现新版本"))
    dialog.resize(560, 420)
    _theme.bind_style(dialog, _theme.DIALOG_CSS)
    layout = QVBoxLayout(dialog)
    layout.setContentsMargins(18, 16, 18, 16)
    layout.setSpacing(12)
    title = QLabel(tr("TabEx v{} 已发布，当前为 v{}").format(result.get('version', ''), APP_VERSION), dialog)
    font = title.font()
    font.setPointSizeF(font.pointSizeF() * 1.25)
    font.setBold(True)
    title.setFont(font)
    layout.addWidget(title)
    if manifest:
        size = format_file_size(manifest['package']['size'])
        status_text = tr("已通过发布签名校验 · 安装包 {}").format(size)
    else:
        status_text = tr("该发布未附带签名清单，只能从发布页手动下载")
    status = QLabel(status_text, dialog)
    status.setObjectName('tabexMutedLabel')
    status.setWordWrap(True)
    layout.addWidget(status)
    notes = QPlainTextEdit(dialog)
    notes.setReadOnly(True)
    notes.setFocusPolicy(Qt.NoFocus)
    notes.setPlainText((manifest or {}).get('notes') or tr("（无更新说明，请查看发布页）"))
    layout.addWidget(notes, 1)
    progress = QProgressBar(dialog)
    progress.setRange(0, 1000)
    progress.setTextVisible(True)
    progress.hide()
    layout.addWidget(progress)
    buttons = QHBoxLayout()
    buttons.setSpacing(8)
    page_button = QPushButton(tr("打开发布页"), dialog)
    page_button.setAutoDefault(False)
    page_button.clicked.connect(lambda: _open_release_page(url))
    buttons.addWidget(page_button)
    buttons.addStretch(1)
    later_button = QPushButton(tr("稍后"), dialog)
    later_button.setAutoDefault(False)
    later_button.clicked.connect(dialog.reject)
    buttons.addWidget(later_button)
    install_button = QPushButton(tr("下载并安装"), dialog)
    install_button.setObjectName('tabexPrimaryBtn')
    install_button.setDefault(True)
    buttons.addWidget(install_button)
    layout.addLayout(buttons)
    supported = bool(manifest) and updater.can_self_update()
    install_button.setVisible(bool(manifest))
    if manifest and not supported:
        install_button.setEnabled(False)
        install_button.setToolTip(tr("源码运行、单文件版或安装目录不可写时不支持应用内安装"))
    state = {'worker': None}

    def on_progress(done, total):
        progress.setValue(int(1000 * done / max(1, total)))
        progress.setFormat(f"{format_file_size(done)} / {format_file_size(total)}")

    def on_done(outcome):
        state['worker'] = None
        if outcome.get('cancelled'):
            progress.hide()
            install_button.setEnabled(True)
            install_button.setText(tr("下载并安装"))
            return
        if outcome.get('error'):
            progress.hide()
            install_button.setEnabled(True)
            install_button.setText(tr("重试"))
            status.setText(tr("更新失败：{}").format(outcome['error']))
            return
        status.setText(tr("新版本已下载并校验，重启 TabEx 即可完成安装"))
        install_button.setEnabled(True)
        install_button.setText(tr("立即重启并安装"))
        state['staged'] = outcome['staged']

    def start():
        staged = state.get('staged')
        if staged:
            restart = getattr(owner, 'restart_for_update', None)
            if restart is not None and restart(staged):
                dialog.accept()
            return
        worker = UpdateDownloadWorker(manifest)
        worker.progressed.connect(on_progress)
        worker.completed.connect(on_done)
        state['worker'] = worker
        install_button.setEnabled(False)
        install_button.setText(tr("正在下载..."))
        progress.setValue(0)
        progress.show()
        worker.start()

    def finished(_code):
        worker = state.get('worker')
        if worker is not None:
            worker.cancel()
            worker.wait(5000)

    install_button.clicked.connect(start)
    dialog.finished.connect(finished)
    dialog.setAttribute(Qt.WA_DeleteOnClose, True)
    # 从设置窗口（模态）里点“检查更新”时，非模态的更新窗口会被压在设置窗口下面且无法操作；
    # 此时改为应用模态，Qt 会把它放到最上层并接收输入，关闭后回到设置窗口。
    from PyQt5.QtWidgets import QApplication
    if QApplication.activeModalWidget() is not None:
        dialog.setWindowModality(Qt.ApplicationModal)
    dialog.show()
    dialog.raise_()
    dialog.activateWindow()
    return dialog


class UpdateCheckWorker(QThread):
    completed = pyqtSignal(object)  # dict：成功含 tag/version/url，失败含 error；均含 manual

    def __init__(self, manual):
        super().__init__()
        self.manual = bool(manual)

    def run(self):
        try:
            result = _fetch_latest_release()
        except Exception as error:
            result = {'error': _update_error_text(error)}
        result['manual'] = self.manual
        self.completed.emit(result)
