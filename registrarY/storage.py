import ctypes
import sys
from json import dump, dumps
from pathlib import Path

_ENGINE_DIR = Path(__file__).resolve().parent / "engine"
if sys.platform.startswith("win"):
    _LIB_NAMES = ("engine.dll",)
elif sys.platform == "darwin":
    _LIB_NAMES = ("engine.dylib", "engine.so")
else:
    _LIB_NAMES = ("engine.so", "engine.dll")


def _load_engine():
    for lib_name in _LIB_NAMES:
        lib_path = _ENGINE_DIR / lib_name
        if lib_path.is_file():
            try:
                lib = ctypes.CDLL(str(lib_path))
                lib.dump_database.argtypes = [ctypes.c_char_p, ctypes.c_char_p]
                lib.dump_database.restype = ctypes.c_int
                return lib
            except OSError:
                continue
    return None


engine = _load_engine()


def dump_database(database, database_name):
    if engine is not None:
        data = dumps(database).encode("utf-8")
        name = database_name.encode("utf-8")
        return engine.dump_database(name, data)
    try:
        with open(f"{database_name}.eL", "w", encoding="utf-8") as file:
            dump(database, file)
        return 0
    except OSError:
        return 1
