"""Initialize ONNX before PyInstaller's Qt hook in frozen OCR child processes."""

import sys

from tabexplorer.optional_components import activate_optional_component_paths, component_installed

activate_optional_component_paths()

if '--multiprocessing-fork' in sys.argv and component_installed('ocr'):
    # Qt5 ships an older C++ runtime; ONNX must initialize before QtCore loads.
    import onnxruntime
