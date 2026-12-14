"""Permite importar Generador_COA en entornos sin Tk/Pillow (CI, servidores) usando stubs."""
import os
import sys
import types

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))


class _Dummy:
    def __init__(self, *a, **k):
        pass

    def __getattr__(self, name):
        return _Dummy()

    def __call__(self, *a, **k):
        return _Dummy()


def _stub(name):
    mod = types.ModuleType(name)
    mod.__getattr__ = lambda attr: _Dummy
    return mod


for _name, _deps in (("tkinter", ("ttk", "filedialog", "messagebox")), ("PIL", ("Image", "ImageTk"))):
    try:
        __import__(_name)
    except ImportError:
        root = _stub(_name)
        sys.modules[_name] = root
        for dep in _deps:
            sub = _stub(f"{_name}.{dep}")
            setattr(root, dep, sub)
            sys.modules[f"{_name}.{dep}"] = sub
