import os, glob, sys, jpype
C = os.path.dirname(os.path.abspath(__file__))
jars = glob.glob(os.path.join(C, "ojdbc*.jar"))
jvms = glob.glob(os.path.join(C, "*", "bin", "server", "jvm.dll"))
print("python:", sys.version.split()[0], "| 64bit:", sys.maxsize > 2**32)
print("jar  :", jars)
print("jvm  :", jvms)
if jvms:
    print("modules existe:", os.path.exists(os.path.join(os.path.dirname(jvms[0]), "..", "..", "lib", "modules")))
jpype.startJVM(jvms[0], "--enable-native-access=ALL-UNNAMED", classpath=[jars[0]])
System = jpype.JClass("java.lang.System")
print("java.version:", System.getProperty("java.version"), "| home:", System.getProperty("java.home"))
try:
    jpype.JClass("oracle.jdbc.OracleDriver")
    print("DRIVER OK")
except Exception as e:
    t = e
    while getattr(t, "getCause", None) and t.getCause() is not None:
        t = t.getCause()
    print("CAUSA REAL:", t)
    try:
        print(t.stacktrace())
    except Exception:
        pass
