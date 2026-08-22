import py_compile
import traceback

try:
    py_compile.compile('app.py', doraise=True)
    print('OK')
except Exception:
    traceback.print_exc()
