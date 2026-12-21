# -*- coding: utf-8 -*-
"""
CONTROL VENTA URBANO SFS - CAPACIDAD POR FECHA DE DESPACHO
-----------------------------------------------------------
0) Al iniciar pide el rango de FECHA DE DESPACHO y se queda corriendo: se actualiza solo
1) Cada INTERVALO_MIN minutos cuenta los CUD únicos de cada fecha de despacho (Oracle TDAX3P)
2) Alerta 1 (CERCA): una fecha llega a UMBRAL_AVISO % del tope   -> 3 pitidos
3) Alerta 2 (TOPE):  una fecha llega o PASA el tope              -> sirena de DURACION_ALERTA_SEG segundos
4) Nunca se detiene: para exportar a la plantilla 'VENTA_URBANO_SFS*.xlsx' (carpeta PLANTILLAS)
   presiona la tecla E en cualquier momento; la actualización automática continúa
5) Tecla T = cambiar el tope; se vuelve a evaluar de inmediato con el nuevo valor
6) Tecla A = actualizar ahora, sin esperar el intervalo

Requisitos: Excel instalado + (py -m pip install jaydebeapi JPype1 pywin32)
Junto al script: ojdbc*.jar, tnsnames.ora y Java si no están instalados.
"""
import os
import sys
import glob
import time
import datetime as dt

# ======================= CONFIGURACIÓN =======================
DB_USER = "odbms_adm"
DB_PASS = "odbms_paso"
DB_DSN = "TDAX3P"
TNS_ADMIN_DIR = None                   # carpeta con tnsnames.ora (si no la detecta sola)

LIMITE_CUDS = 500                      # TOPE (capacidad) de CUDs por fecha de despacho (se confirma al iniciar)
DURACION_ALERTA_SEG = 5                # cuánto suena la alerta de TOPE
UMBRAL_AVISO = 90                      # % del tope desde el cual suena la alerta "CERCA"
INTERVALO_MIN = 10                     # cada cuántos minutos se ejecuta la consulta
FECHA_INI = None                       # rango de FECHA DE DESPACHO: se pide al iniciar (dd/mm/aaaa)
FECHA_FIN = None

CARPETA = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
RAIZ = os.path.dirname(CARPETA)
PLANTILLAS = os.path.join(RAIZ, "PLANTILLAS")
DESCARGAS = os.path.join(RAIZ, "DESCARGAS")
os.makedirs(DESCARGAS, exist_ok=True)
PATRON_PLANTILLA = "VENTA_URBANO_SFS*.xlsx"
HOJA_DATOS = "BD"
N_COLS = 12                            # A:L
COL_FIN = "L"
COLS_NUMERICAS = (3, 9, 10)            # DNI, CODIGO_VTA, SUCURSAL_DESP
COLS_FECHA = (1, 8)                    # FECHA_VENTA, FECHA_DESP: solo fecha, sin hora
COL_HORA = 2                           # HORA_INGRESO: fecha y hora
AJUSTE_HORA_INGRESO = -5               # horas a sumar a HORA_INGRESO para dejarla en hora Perú; 0 = sin ajuste

DONDE = """
WHERE A.FECHA_DESP >= TO_DATE('__F_INI__', 'DD/MM/YYYY')
  AND A.FECHA_DESP <  TO_DATE('__F_FIN__', 'DD/MM/YYYY')
  AND A.JORNADA_DESP = 'DT'
  AND A.SUCURSAL_DESP IN ('4047','4048','4041','4044','4045','4046','4042','4043')
"""

# CUDs únicos por fecha de despacho (para el conteo no hace falta el join con reservas)
SQL_CONTEO = ("SELECT TO_CHAR(TRUNC(A.FECHA_DESP), 'DD/MM/YYYY'), COUNT(DISTINCT A.CUD) "
              "FROM BIGT_DESPACHOS A " + DONDE + "GROUP BY TRUNC(A.FECHA_DESP)")

SQL_DATOS = """
SELECT
    A.CUD,
    A.FECHA_VTA AS FECHA_VENTA,
    B.HORA_INGRESO AS HORA_INGRESO,
    A.RUT_DESP AS DNI,
    A.NOMBRE_DESP AS CLIENTE,
case
when A.Estado_Despacho = '0' then 'RECIEN INGRESADO'
when A.Estado_Despacho = '2' then 'EN TRANSITO'
when A.Estado_Despacho = 'P' then 'PENDIENTE NC'
when A.Estado_Despacho = 'A' then 'ASIGNA GUIA DESPACHO'
when A.Estado_Despacho = 'J' then 'LISTO PARA RETIRAR'
when A.Estado_Despacho = '3' then 'ENTREGADO CONFORME'
when A.Estado_Despacho = '1' then 'PENDIENTE DE CARGA'
else 'NOTA DE CRÉDITO'
end as ESTADO_DESPACHO,
A.Cod_motivo,
    A.JORNADA_DESP,
    A.FECHA_DESP,
    A.CODIGO_VTA,
A.SUCURSAL_DESP,
case
when A.SUCURSAL_DESP = 4047 then 'Urbano SFS Miraflores'
when A.SUCURSAL_DESP = 4048 then 'Urbano SFS Jockey P.'
when A.SUCURSAL_DESP = 4041 then 'Urbano SFS L.O'
when A.SUCURSAL_DESP = 4044 then 'Urbano SFS Comas'
when A.SUCURSAL_DESP = 4045 then 'Urbano SFS S.J.L'
when A.SUCURSAL_DESP = 4046 then 'Urbano SFS Chorrillos'
when A.SUCURSAL_DESP = 4042 then 'Urbano SFS S.M'
when A.SUCURSAL_DESP = 4043 then 'Urbano SFS S.I'
else ''
end as Sucursal_Despacho
FROM BIGT_DESPACHOS A
LEFT OUTER JOIN bigt_reservas B
ON A.CUD = B.CUD
""" + DONDE


# ======================= UTILIDADES =======================
def a_numero(v):
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip()
        return int(s) if s.isdigit() else v
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v

def _nativo(v):
    """Convierte objetos Java (JString, BigDecimal...) a tipos Python que Excel sí entiende."""
    if v is None or isinstance(v, (bool, int, float, dt.datetime, dt.date)):
        return v
    s = str(v)
    if hasattr(v, "doubleValue"):
        x = float(s)
        return int(x) if x.is_integer() else x
    return s if s != "" else None

def _a_fecha(v):
    if isinstance(v, str) and len(v) >= 10 and v[4] == "-" and v[7] == "-":
        try:
            return dt.datetime.strptime(v[:19], "%Y-%m-%d %H:%M:%S") if len(v) >= 19 \
                else dt.datetime.strptime(v[:10], "%Y-%m-%d")
        except ValueError:
            return v
    return v

def buscar_tns_dir():
    if TNS_ADMIN_DIR and os.path.exists(os.path.join(TNS_ADMIN_DIR, "tnsnames.ora")):
        return TNS_ADMIN_DIR
    cands = [CARPETA]
    if os.environ.get("TNS_ADMIN"):
        cands.append(os.environ["TNS_ADMIN"])
    if os.environ.get("ORACLE_HOME"):
        cands.append(os.path.join(os.environ["ORACLE_HOME"], "network", "admin"))
    pats = [
        r"C:\app\*\product\*\*\network\admin",
        r"C:\app\*\product\*\network\admin",
        r"C:\oracle\*\network\admin",
        r"C:\oracle\*\*\network\admin",
        r"C:\oracle\*\*\*\network\admin",
        r"C:\instantclient*\network\admin",
        r"C:\Program Files*\Oracle*\**\network\admin",
        r"C:\Program Files*\PLSQL Developer*\**\tnsnames.ora",
        r"C:\Program Files*\**\tnsnames.ora",
    ]
    for p in pats:
        for m in glob.glob(p, recursive=True):
            cands.append(m if os.path.isdir(m) else os.path.dirname(m))
    for c in cands:
        if os.path.exists(os.path.join(c, "tnsnames.ora")):
            return c
    return None

def buscar_ojdbc():
    home = os.path.expanduser("~")
    pats = [
        os.path.join(CARPETA, "ojdbc*.jar"),
        os.path.join(home, ".vscode", "extensions", "oracle.sql-developer*", "**", "ojdbc*.jar"),
        os.path.join(home, ".vscode-insiders", "extensions", "oracle.sql-developer*", "**", "ojdbc*.jar"),
        os.path.join(home, ".vscode", "extensions", "**", "ojdbc*.jar"),
        r"C:\Program Files\**\sqldeveloper\**\ojdbc*.jar",
    ]
    found = []
    for p in pats:
        found += glob.glob(p, recursive=True)
    found = [j for j in found if "ojdbc8" in j.lower() or "ojdbc11" in j.lower() or "ojdbc10" in j.lower()] or found
    return sorted(found, reverse=True)[0] if found else None

def buscar_jvm():
    home = os.path.expanduser("~")
    pats = [CARPETA + r"\jre*\bin\server\jvm.dll", CARPETA + r"\*\bin\server\jvm.dll", CARPETA + r"\*\*\bin\server\jvm.dll"]
    jh = os.environ.get("JAVA_HOME")
    if jh:
        pats += [os.path.join(jh, "bin", "server", "jvm.dll"), os.path.join(jh, "jre", "bin", "server", "jvm.dll")]
    pf = r"C:\Program Files"
    pats += [
        pf + r"\Java\*\bin\server\jvm.dll",
        pf + r"\Java\*\jre\bin\server\jvm.dll",
        pf + r"\*\*\bin\server\jvm.dll",
        pf + r"\*\*\jre\bin\server\jvm.dll",
        pf + r"\JetBrains\*\jbr\bin\server\jvm.dll",
        pf + r"\Android\*\jbr\bin\server\jvm.dll",
        home + r"\.jdks\*\bin\server\jvm.dll",
        home + r"\.vscode\extensions\**\jvm.dll",
    ]
    found = []
    for p in pats:
        found += glob.glob(p, recursive=True)
    found = sorted(set(found), reverse=True)
    local = [p for p in found if p.lower().startswith(CARPETA.lower())]
    found = local + [p for p in found if p not in local]
    return found[0] if found else None


# ======================= ORACLE =======================
def _sql(plantilla):
    return plantilla.replace("__F_INI__", FECHA_INI).replace("__F_FIN__", FECHA_FIN)

def ejecutar(sql):
    """Abre conexión JDBC, ejecuta la query (sin ';' final) y devuelve todas las filas."""
    try:
        import jpype
        import jaydebeapi
    except ImportError:
        raise RuntimeError("faltan módulos. Ejecuta: py -m pip install jaydebeapi JPype1 pywin32")
    jar = buscar_ojdbc()
    if not jar:
        raise RuntimeError("no encontré ningún ojdbc*.jar. Copia ojdbc11-xxx.jar junto al script.")
    tns = buscar_tns_dir()
    if not jpype.isJVMStarted():
        args = [f"-Doracle.net.tns_admin={tns}"] if tns else []
        jvm = buscar_jvm()
        if not jvm:
            try:
                jvm = jpype.getDefaultJVMPath()
            except Exception:
                raise RuntimeError("no encontré Java (jvm.dll). Instala un JDK 17 de 64 bits.")
        try:
            jpype.startJVM(jvm, *args, "--enable-native-access=ALL-UNNAMED", "-Duser.language=es",
                           "-Duser.timezone=America/Lima", classpath=[jar])
        except Exception:
            jpype.startJVM(jvm, *args, "-Duser.language=es", "-Duser.timezone=America/Lima", classpath=[jar])
    url = f"jdbc:oracle:thin:@{DB_DSN}" if "/" not in DB_DSN else f"jdbc:oracle:thin:@//{DB_DSN}"
    conn = jaydebeapi.connect(
        "oracle.jdbc.OracleDriver", url,
        {"user": DB_USER, "password": DB_PASS, "defaultRowPrefetch": "5000"}, jar)
    try:
        cur = conn.cursor()
        cur.execute(sql)
        filas = cur.fetchall()
        cur.close()
        return filas
    finally:
        conn.close()

def contar_por_despacho():
    """{fecha_despacho (date): CUDs únicos}"""
    out = {}
    for f in ejecutar(_sql(SQL_CONTEO)):
        if f[0] is None:                      # sin fecha de despacho
            continue
        out[dt.datetime.strptime(str(f[0]), "%d/%m/%Y").date()] = int(float(str(f[1])))
    return out

def traer_datos():
    filas = []
    for f in ejecutar(_sql(SQL_DATOS)):
        f = [_a_fecha(_nativo(v)) for v in f]
        for i in COLS_NUMERICAS:
            f[i] = a_numero(f[i])
        if AJUSTE_HORA_INGRESO and isinstance(f[COL_HORA], dt.datetime):
            f[COL_HORA] = f[COL_HORA] + dt.timedelta(hours=AJUSTE_HORA_INGRESO)
        for i in COLS_FECHA:
            if isinstance(f[i], (dt.datetime, dt.date)):
                d = f[i].date() if isinstance(f[i], dt.datetime) else f[i]
                f[i] = (d - dt.date(1899, 12, 30)).days                   # número de serie de Excel: fecha pura, sin hora
        filas.append(tuple(f))
    # CUD único: deja la primera fila de cada CUD
    vistos, unicas = set(), []
    for f in filas:
        k = str(f[0]).strip()
        if k not in vistos:
            vistos.add(k)
            unicas.append(f)
    print(f"   Filas: {len(filas)}  |  Duplicados eliminados: {len(filas) - len(unicas)}  ->  finales: {len(unicas)}")
    return unicas


def pedir_fecha(texto, default=None):
    while True:
        v = input(texto).strip()
        if not v and default is not None:
            return default
        try:
            return dt.datetime.strptime(v, "%d/%m/%Y")
        except ValueError:
            print("   Formato inválido. Usa dd/mm/aaaa (ej: 01/12/2026)")


# ======================= ALERTAS =======================
def alerta_cerca(detalle):
    """Alerta 1: cerca del tope (3 pitidos)."""
    print("\n" + "-" * 60)
    print(f"  ⚠ CERCA DEL TOPE (desde {UMBRAL_AVISO}% de {LIMITE_CUDS}):")
    for l in detalle:
        print("   " + l)
    print("-" * 60)
    try:
        import winsound
    except ImportError:
        print("\a\a\a", end="", flush=True)
        return
    for _ in range(3):
        winsound.Beep(800, 400)
        time.sleep(0.2)

def alerta_tope(detalle):
    """Alerta 2: tope alcanzado o superado. Suena DURACION_ALERTA_SEG segundos y sigue el monitoreo."""
    print("\n" + "!" * 60)
    print(f"  ‼ ¡¡ TOPE ALCANZADO O SUPERADO !!  (tope = {LIMITE_CUDS})")
    for l in detalle:
        print("   " + l)
    print("  Presiona E para exportar, T para cambiar el tope, A para actualizar ya (el monitoreo sigue solo)")
    print("!" * 60)
    fin = time.time() + DURACION_ALERTA_SEG
    try:
        import winsound
    except ImportError:                      # fuera de Windows: campana de consola
        while time.time() < fin:
            print("\a", end="", flush=True)
            time.sleep(0.7)
        return
    while time.time() < fin:
        for f in (1000, 1600, 1000, 1600):
            winsound.Beep(f, 250)


# ======================= EXCEL =======================
def buscar_plantilla():
    cands = [p for p in glob.glob(os.path.join(PLANTILLAS, PATRON_PLANTILLA))
             if not os.path.basename(p).startswith("~$")]
    if not cands:
        raise RuntimeError(f"No encuentro la plantilla ({PATRON_PLANTILLA}) en:\n  {PLANTILLAS}")
    return max(cands, key=os.path.getmtime)

def exportar(filas):
    import win32com.client as win32
    plantilla = buscar_plantilla()
    salida = os.path.join(DESCARGAS, f"VENTA_URBANO_SFS {dt.datetime.now():%d.%m_%H%M}.xlsx")
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    try:
        wb = xl.Workbooks.Open(plantilla)
        ws = wb.Worksheets(HOJA_DATOS)

        ultima_old = ws.Cells(ws.Rows.Count, 1).End(-4162).Row
        ultima_new = max(len(filas) + 1, 2)
        hasta = max(ultima_old, ultima_new)

        tenia_filtro = bool(ws.AutoFilterMode)
        if tenia_filtro:
            ws.AutoFilterMode = False

        # la plantilla antigua no trae HORA_INGRESO (col. C): se inserta una vez
        if str(ws.Range("C1").Value or "").strip().upper() != "HORA_INGRESO":
            ws.Columns("C").Insert()
            ws.Range("C1").Value = "HORA_INGRESO"
            print("   Se insertó la columna HORA_INGRESO en la plantilla.")

        ws.Range(f"A2:{COL_FIN}{hasta}").ClearContents()

        if ultima_new > ultima_old:
            ws.Range(f"A2:{COL_FIN}2").Copy()
            ws.Range(f"A{ultima_old + 1}:{COL_FIN}{ultima_new}").PasteSpecial(-4122)
            xl.CutCopyMode = False

        ws.Range(f"A2:A{ultima_new}").NumberFormat = "@"       # CUD como texto (22 dígitos)
        for col in ("B", "I"):                                   # FECHA_VENTA, FECHA_DESP: solo fecha
            ws.Range(f"{col}2:{col}{ultima_new}").NumberFormat = "dd/mm/yyyy"
        ws.Range(f"C2:C{ultima_new}").NumberFormat = "dd/mm/yyyy hh:mm:ss"      # HORA_INGRESO

        paso = 5000
        for ini in range(0, len(filas), paso):
            bloque = filas[ini:ini + paso]
            r1 = 2 + ini
            r2 = r1 + len(bloque) - 1
            ws.Range(f"A{r1}:{COL_FIN}{r2}").Value = tuple(bloque)

        if tenia_filtro:
            ws.Range(f"A1:{COL_FIN}{ultima_new}").AutoFilter()

        origen = f"'{HOJA_DATOS}'!R1C1:R{ultima_new}C{N_COLS}"
        try:
            for pc in wb.PivotCaches():
                pc.MissingItemsLimit = 0
                pc.SourceData = origen
                pc.Refresh()
            print("   Tabla dinámica actualizada.")
        except Exception as e:
            print(f"   ⚠ No se pudo actualizar la dinámica: {e}")
            print(f"     Hazlo a mano: Analizar > Cambiar origen de datos > {HOJA_DATOS}!A1:{COL_FIN}{ultima_new}")

        wb.SaveAs(salida, 51)
        wb.Close(False)
    finally:
        xl.Quit()
    return salida


# ======================= CONTROL =======================
ESTADO = {}        # fecha -> (nivel alertado, CUDs al alertar)   nivel: 0 normal, 1 cerca, 2 tope

def cambiar_tope():
    """Tecla T: pide el nuevo tope (Enter = mantener) y re-arma las alertas."""
    global LIMITE_CUDS
    v = input(f"\n   Nuevo tope (Enter = mantener {LIMITE_CUDS}): ").strip()
    if v.isdigit() and int(v) > 0:
        LIMITE_CUDS = int(v)
        ESTADO.clear()
        print(f"   Nuevo tope: {LIMITE_CUDS}\n")
        return True
    print("   Tope sin cambios.\n")
    return False

def exportar_ahora():
    try:
        print("\n   Exportando: trayendo datos...")
        filas = traer_datos()
        print("   Pegando en Excel...")
        print(f"✔ Listo: {exportar(filas)}\n")
    except Exception as e:
        print(f"✖ Error al exportar: {e}\n")

def esperar(minutos):
    """Cuenta regresiva hasta la próxima consulta. A = actualizar ya, E = exportar, T = nuevo tope (sin detener el monitoreo)."""
    try:
        import msvcrt
    except ImportError:
        msvcrt = None
    fin = time.time() + minutos * 60
    while True:
        resto = int(fin - time.time())
        if resto <= 0:
            break
        print(f"\r   Próxima consulta en {resto // 60:02d}:{resto % 60:02d}   |   [A] actualizar   [E] exportar   [T] nuevo tope   ", end="", flush=True)
        if msvcrt and msvcrt.kbhit():
            tecla = msvcrt.getwch().lower()
            if tecla == "a":
                break                          # consulta ya
            elif tecla == "e":
                print()
                exportar_ahora()
            elif tecla == "t":
                if cambiar_tope():
                    break                      # consulta ya, con el nuevo tope
        time.sleep(0.5)
    print("\r" + " " * 70 + "\r", end="")

def main():
    global LIMITE_CUDS, FECHA_INI, FECHA_FIN
    print("=" * 60)
    print(" CONTROL VENTA URBANO SFS - CAPACIDAD POR FECHA DE DESPACHO")
    print("=" * 60)
    hoy = dt.datetime.combine(dt.date.today(), dt.time())
    f_ini = pedir_fecha("Fecha de DESPACHO DESDE (dd/mm/aaaa, Enter = hoy): ", default=hoy)
    f_fin = pedir_fecha("Fecha de DESPACHO HASTA (dd/mm/aaaa, Enter = hoy + 1 día): ",
                        default=hoy + dt.timedelta(days=1))
    if f_fin < f_ini:
        sys.exit("La fecha HASTA no puede ser menor que DESDE.")
    FECHA_INI = f_ini.strftime("%d/%m/%Y")
    FECHA_FIN = (f_fin + dt.timedelta(days=1)).strftime("%d/%m/%Y")      # HASTA inclusive
    d_ini, d_fin = f_ini.date(), f_fin.date()
    t = input(f"Tope de CUDs por fecha de despacho (Enter = {LIMITE_CUDS}): ").strip()
    if t.isdigit():
        LIMITE_CUDS = int(t)
    print(f"\n Despacho: {f_ini:%d/%m/%Y} al {f_fin:%d/%m/%Y}  |  Tope: {LIMITE_CUDS} por fecha de despacho  |  Aviso al {UMBRAL_AVISO}%")
    print(f" Se actualiza solo cada {INTERVALO_MIN} min. Déjalo abierto.  [A] = actualizar ya  |  [E] = exportar  |  [T] = nuevo tope  |  Ctrl+C = salir\n")

    estado = ESTADO
    previo = None
    while True:
        ahora = dt.datetime.now().strftime("%H:%M:%S")
        try:
            conteo = contar_por_despacho()
        except Exception as e:
            print(f"[{ahora}] ✖ Error al consultar: {str(e)[:300]}")
            esperar(INTERVALO_MIN)
            continue

        print(f"[{ahora}] CUDs por fecha de despacho:")
        cerca, tope = [], []
        for d in (d_ini + dt.timedelta(days=k) for k in range((d_fin - d_ini).days + 1)):
            n = conteo.get(d, 0)
            pct = n * 100 / LIMITE_CUDS if LIMITE_CUDS else 0
            nivel = 2 if n >= LIMITE_CUDS else (1 if pct >= UMBRAL_AVISO else 0)
            if nivel == 2:
                tag = "‼ TOPE" + (f" (+{n - LIMITE_CUDS} sobre el tope)" if n > LIMITE_CUDS else "")
            elif nivel == 1:
                tag = "⚠ CERCA"
            else:
                tag = "OK"
            delta = "" if previo is None else (f"  +{n - previo.get(d, 0)} nuevos" if n > previo.get(d, 0) else "")
            linea = f"{d:%d/%m/%Y}   {n:>5} / {LIMITE_CUDS}  {pct:>5.0f}%  {tag}{delta}"
            print("   " + linea)

            ult_nivel, ult_n = estado.get(d, (0, 0))
            if nivel == 2 and (ult_nivel < 2 or n > ult_n):      # llegó al tope o sigue pasándose
                tope.append(linea)
                estado[d] = (2, n)
            elif nivel == 1 and ult_nivel < 1:                   # recién se acerca
                cerca.append(linea)
                estado[d] = (1, n)
            elif nivel < ult_nivel:                              # bajó de nivel: se vuelve a armar
                estado[d] = (nivel, n)
        previo = conteo

        if tope:
            alerta_tope(tope)
        elif cerca:
            alerta_cerca(cerca)

        esperar(INTERVALO_MIN)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nMonitoreo detenido.")
    except Exception as e:
        print(f"\n✖ Error: {e}")
        sys.exit(1)
