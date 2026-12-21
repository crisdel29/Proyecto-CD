import os, glob, sys, importlib.util, datetime as dt
C = os.path.dirname(os.path.abspath(__file__))
py = [p for p in glob.glob(os.path.join(C, "actualizar_pendientes_omni*.py"))]
print("script:", py)
spec = importlib.util.spec_from_file_location("omni", py[0])
omni = importlib.util.module_from_spec(spec)
spec.loader.exec_module(omni)
print("tns_dir:", omni.buscar_tns_dir())
print("jar    :", omni.buscar_ojdbc())
print("jvm    :", omni.buscar_jvm())
import jpype
try:
    omni.consultar_jdbc(dt.date(2026, 11, 24), dt.date(2026, 11, 25))
    print("CONSULTA OK")
except BaseException as e:
    print("ERROR:", type(e), e)
    t = e
    while getattr(t, "getCause", None) and t.getCause() is not None:
        t = t.getCause()
    print("CAUSA REAL:", t)
    try:
        print(t.stacktrace())
    except Exception:
        import traceback; traceback.print_exc()
