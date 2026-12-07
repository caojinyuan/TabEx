"""Run a Windows recycle operation outside the application's UI process."""

import json
import os
from pathlib import Path


def recycle(path):
    import pythoncom
    from send2trash.win.IFileOperationProgressSink import FileOperationProgressSink
    from win32com.shell import shell, shellcon

    if not isinstance(path, str) or not path or not os.path.isabs(path):
        raise ValueError('Recycle operation requires an absolute filesystem path')

    class RecycleSink(FileOperationProgressSink):
        def __init__(self):
            super().__init__()
            self.errors = []

        def PostDeleteItem(self, flags, item, hr_delete, newly_created):
            if hr_delete & 0x80000000:
                self.errors.append(hr_delete & 0xffffffff)

    pythoncom.CoInitialize()
    try:
        operation = pythoncom.CoCreateInstance(
            shell.CLSID_FileOperation, None, pythoncom.CLSCTX_ALL, shell.IID_IFileOperation)
        flags = shellcon.FOFX_EARLYFAILURE | 0x20000000 | 0x00080000
        operation.SetOperationFlags(flags)
        item = shell.SHCreateItemFromParsingName(path, None, shell.IID_IShellItem)
        sink = RecycleSink()
        operation.DeleteItem(item, pythoncom.WrapObject(sink, shell.IID_IFileOperationProgressSink))
        try:
            result = operation.PerformOperations()
        except pythoncom.com_error as error:
            if (error.hresult & 0xffffffff) in (0x800704c7, 0x80270000):
                return 'cancelled'
            raise
        aborted = operation.GetAnyOperationsAborted()
        errors = [code for code in sink.errors if not (aborted and code in (0x800704c7, 0x80270000))]
        if errors:
            raise OSError('; '.join(f'Windows recycle operation failed: 0x{code:08X}' for code in errors))
        if aborted:
            return 'cancelled'
        if result:
            raise OSError(f'Windows recycle operation failed: {result}')
        return 'completed'
    finally:
        pythoncom.CoUninitialize()


def main(request_file, result_file):
    try:
        request = json.loads(Path(request_file).read_text(encoding='utf-8'))
        status = recycle(request['path'])
        result = {'status': status}
    except (OSError, ValueError, KeyError, TypeError) as error:
        result = {'status': 'failed', 'error': str(error)}
    except Exception as error:
        result = {'status': 'failed', 'error': f'{type(error).__name__}: {error}'}
    Path(result_file).write_text(json.dumps(result, ensure_ascii=True), encoding='utf-8')
    return 0 if result['status'] != 'failed' else 1
