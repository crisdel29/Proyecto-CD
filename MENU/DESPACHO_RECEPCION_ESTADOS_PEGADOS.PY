import os
import sys
import glob
import datetime as dt

# ======================= CONFIGURACIÓN =======================
# Se prueban en orden; si una falla (conexión o tablas no encontradas) pasa a la siguiente
# ======================= CONFIGURACIÓN =======================
DB_USER = "odbms_adm"
DB_PASS = "odbms_paso"
DB_DSN = "TDAX3P"
TNS_ADMIN_DIR = None                   # carpeta con tnsnames.ora (si no la detecta sola)


CARPETA = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
RAIZ = os.path.dirname(CARPETA)
PLANTILLAS = os.path.join(RAIZ, "PLANTILLAS")
DESCARGAS = os.path.join(RAIZ, "DESCARGAS")
os.makedirs(DESCARGAS, exist_ok=True)

COLUMNAS = ["ORIGEN", "DESTINO", "FECHA_DESPACHO", "FECHA_RECEPCION", "PLACA", "MANIFIESTO", "CARTON",
            "PREFIJO", "FLUJO", "CUD", "ESTADO_DESPACHO", "COD_MOTIVO", "DEPARTAMENTO", "ESTADO",
            "CANT_DES", "CANT_REC"]
COLS_TEXTO = ("PLACA", "CARTON", "PREFIJO", "FLUJO", "CUD", "ESTADO_DESPACHO", "COD_MOTIVO")
COLS_FECHA = ("FECHA_DESPACHO", "FECHA_RECEPCION")

SQL = """
WITH
-------------------- 1) Cartones del rango (se calcula UNA sola vez)
BASE AS (
    SELECT /*+ MATERIALIZE */
        MAN.SUCURSAL_ID_ORIGEN      ORIGEN,
        MAN.SUCURSAL_ID_DESTINO     DESTINO,
        MTR.TS_SALIDA_ORIGEN,
        MTR.TS_INICIO_DESCARGA,
        TRA.PATENTE                 PLACA,
        MAN.MANIFIESTO_ID           MANIFIESTO,
        BUL.RTBTO_COC_BLT           CARTON,
        BUL.SEQ_BULTO,
        BUL.PRD_LVL_NUMBER          DEPARTAMENTO,
        BUL.ESTADO                  ESTADO_COD,
        CASE
            WHEN BUL.RTBTO_COC_BLT LIKE 'STO%'    THEN 'STO'
            WHEN BUL.RTBTO_COC_BLT LIKE '950000%' THEN 'CXDR'
            WHEN BUL.RTBTO_COC_BLT LIKE '00099%'  THEN 'RT (FASE 02 - CD)'
            WHEN BUL.RTBTO_COC_BLT LIKE 'NTO0%'   THEN 'RT (FASE 02 - CD)'
            WHEN BUL.RTBTO_COC_BLT LIKE '0019%'   THEN 'RT (FASE 02 - CD)'
            WHEN BUL.RTBTO_COC_BLT LIKE 'HJO0%'   THEN 'RT (FASE 02 - CD)'
            ELSE 'OTRO FLUJO'
        END                         FLUJO,
        CASE
            WHEN BUL.RTBTO_COC_BLT LIKE 'STO%'    THEN 'STO'
            WHEN BUL.RTBTO_COC_BLT LIKE '950000%' THEN '950000'
            WHEN BUL.RTBTO_COC_BLT LIKE '00099%'  THEN '00099'
            WHEN BUL.RTBTO_COC_BLT LIKE 'NTO0%'   THEN 'NTO0'
            WHEN BUL.RTBTO_COC_BLT LIKE '0019%'   THEN '0019'
            WHEN BUL.RTBTO_COC_BLT LIKE 'HJO0%'   THEN 'HJO0'
            ELSE 'OTRO'
        END                         PREFIJO
    FROM RLYTRF_MANIFIESTO_TRANSP MTR
    JOIN RLYTRF_BULTO BUL
          ON  BUL.TRANSP_ID     = MTR.TRANSP_ID
          AND BUL.MANIFIESTO_ID = MTR.MANIFIESTO_ID
    JOIN RLYTRF_MANIFIESTO MAN
          ON  MAN.MANIFIESTO_ID = MTR.MANIFIESTO_ID
    LEFT JOIN RLYTRF_TRANSPORTE TRA
          ON  TRA.TRANSP_ID     = BUL.TRANSP_ID
    -------- CAMBIA LAS FECHAS SOLO AQUI (la segunda fecha = dia siguiente al ultimo que quieres ver)
    WHERE MTR.TS_INICIO_DESCARGA >= TO_DATE('__F_INI__','DD/MM/YYYY')
      AND MTR.TS_INICIO_DESCARGA <  TO_DATE('__F_FIN__','DD/MM/YYYY')
),
-------------------- 2) Flujo RT: primero se sacan los PKT_CTRL_NBR en local
RT_PKT AS (
    SELECT /*+ MATERIALIZE */ DISTINCT TBC.CARTON_NBR CARTON, TBC.PKT_CTRL_NBR
    FROM BASE B
    JOIN CARTON_DTL TBC
          ON TBC.CARTON_NBR = B.CARTON
    WHERE B.FLUJO = 'RT (FASE 02 - CD)'
),
-------------------- 3) Pares CARTON - CUD de los 3 flujos
CUDS AS (
    SELECT /*+ MATERIALIZE */ CARTON, CUD
    FROM (
        -- STO
        SELECT TBB.CARTON_NBR CARTON, TBA.CUD
        FROM BASE B
        JOIN CARTON_DTL TBB
              ON TBB.CARTON_NBR = B.CARTON
        JOIN BIGT_DESPACHOS TBA
              ON TBA.BTDES_COC_REC_DBO = TBB.BATCH_NBR
        WHERE B.FLUJO = 'STO'
        UNION
        -- CXDR
        SELECT D.BTDES_COC_UNI_DBO CARTON, D.CUD
        FROM BASE B
        JOIN BIGT_DESPACHOS D
              ON D.BTDES_COC_UNI_DBO = B.CARTON
        WHERE B.FLUJO = 'CXDR'
        UNION
        -- RT (FASE 02 - CD): la busqueda se ejecuta en la base remota
        SELECT /*+ DRIVING_SITE(H) */ R.CARTON, H.MARK_FOR CUD
        FROM RT_PKT R
        JOIN PKT_HDR@DBL_MHTPERU H
              ON H.PKT_CTRL_NBR = R.PKT_CTRL_NBR
    )
),
-------------------- 4) Estado y motivo por CUD (solo los CUD encontrados)
EST AS (
    SELECT /*+ MATERIALIZE */ DISTINCT D.CUD, D.ESTADO_DESPACHO, D.COD_MOTIVO
    FROM BIGT_DESPACHOS D
    WHERE D.CUD IN (SELECT CUD FROM CUDS)
),
-------------------- 5) Agrupado por carton
CUD_AGG AS (
    SELECT CARTON,
           RTRIM(XMLAGG(XMLELEMENT(E, CUD || ' / ') ORDER BY CUD)
                 .EXTRACT('//text()').getStringVal(), ' / ') CUD
    FROM CUDS
    GROUP BY CARTON
),
DESP_AGG AS (
    SELECT C.CARTON,
           RTRIM(XMLAGG(XMLELEMENT(E, E.ESTADO_DESPACHO || ' / ')
                        ORDER BY C.CUD, E.ESTADO_DESPACHO, E.COD_MOTIVO)
                 .EXTRACT('//text()').getStringVal(), ' / ') ESTADO_DESPACHO,
           RTRIM(XMLAGG(XMLELEMENT(E, E.COD_MOTIVO || ' / ')
                        ORDER BY C.CUD, E.ESTADO_DESPACHO, E.COD_MOTIVO)
                 .EXTRACT('//text()').getStringVal(), ' / ') COD_MOTIVO
    FROM CUDS C
    JOIN EST E
          ON E.CUD = C.CUD
    GROUP BY C.CARTON
)
-------------------- 6) Resultado final (las funciones se ejecutan una sola vez por carton)
SELECT
    B.ORIGEN,
    B.DESTINO,
    TO_CHAR(B.TS_SALIDA_ORIGEN,   'DD/MM/YYYY HH24:MI:SS') FECHA_DESPACHO,
    TO_CHAR(B.TS_INICIO_DESCARGA, 'DD/MM/YYYY HH24:MI:SS') FECHA_RECEPCION,
    B.PLACA,
    B.MANIFIESTO,
    B.CARTON,
    B.PREFIJO,
    B.FLUJO,
    CASE
        WHEN B.FLUJO = 'OTRO FLUJO' THEN 'CUD NO ENCONTRADO- OTRO FLUJO'
        ELSE NVL(CA.CUD, 'CUD NO ENCONTRADO')
    END                                                    CUD,
    DA.ESTADO_DESPACHO,
    DA.COD_MOTIVO,
    B.DEPARTAMENTO,
    DECODE(B.ESTADO_COD,
           'D', 'D-Despachado',
           'R', 'R-Recibido',
           'O', 'O-Abierto',
           'A', 'A-Auditado',
           'N', 'N-No Recibido',
           B.ESTADO_COD)                                   ESTADO,
    NVL(RLYTRF_FCANDESPACHADA(B.SEQ_BULTO), 0)             CANT_DES,
    RLYTRF_FCANRECIBIDA(B.SEQ_BULTO)                       CANT_REC
FROM BASE B
LEFT JOIN CUD_AGG  CA ON CA.CARTON = B.CARTON
LEFT JOIN DESP_AGG DA ON DA.CARTON = B.CARTON
ORDER BY B.FLUJO, B.DESTINO, B.CARTON
"""


# ======================= UTILIDADES =======================
def pedir_fecha(texto, default=None):
    while True:
        v = input(texto).strip()
        if not v and default is not None:
            return default
        try:
            return dt.datetime.strptime(v, "%d/%m/%Y")
        except ValueError:
            print("   Formato inválido. Usa dd/mm/aaaa (ej: 04/11/2026)")


def _fecha_txt(v):
    """'04/11/2026 10:15:30' (texto de la query) -> datetime; si no calza, se deja igual."""
    if isinstance(v, str):
        for fmt in ("%d/%m/%Y %H:%M:%S", "%d/%m/%Y"):
            try:
                return dt.datetime.strptime(v.strip(), fmt).replace(tzinfo=dt.timezone.utc)
            except ValueError:
                pass
    return v

def buscar_ojdbc():
    """Busca un ojdbc*.jar (el que trae la extensión Oracle SQL Developer de VS Code, o uno junto al script)."""
    import glob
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

def buscar_tns_dir():
    """Busca la carpeta con tnsnames.ora: config, TNS_ADMIN, ORACLE_HOME y rutas típicas."""
    import glob
    if TNS_ADMIN_DIR and os.path.exists(os.path.join(TNS_ADMIN_DIR, "tnsnames.ora")):
        return TNS_ADMIN_DIR
    cands = [CARPETA]                      # tnsnames.ora junto al script tiene prioridad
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

def buscar_jvm():
    """Busca jvm.dll (JDK/JRE de 64 bits): JAVA_HOME, Program Files, IntelliJ, ~/.jdks y extensiones de VS Code."""
    import glob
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

def conectar_y_consultar(sql):
    try:
        import jpype
        import jaydebeapi
    except ImportError:
        raise RuntimeError(
            "Faltan módulos. Ejecuta: py -m pip install jaydebeapi JPype1 pywin32"
        )

    jar = buscar_ojdbc()
    if not jar:
        raise RuntimeError(
            "No encontré ningún ojdbc*.jar. Copia ojdbc11-xxx.jar junto al script."
        )

    tns = buscar_tns_dir()

    if not jpype.isJVMStarted():
        args = [f"-Doracle.net.tns_admin={tns}"] if tns else []
        jvm = buscar_jvm()

        if not jvm:
            try:
                jvm = jpype.getDefaultJVMPath()
            except Exception:
                raise RuntimeError(
                    "No encontré Java (jvm.dll). Instala un JDK 17 de 64 bits."
                )

        try:
            jpype.startJVM(
                jvm, *args,
                "--enable-native-access=ALL-UNNAMED",
                "-Duser.language=es",
                classpath=[jar]
            )
        except Exception:
            jpype.startJVM(
                jvm, *args,
                "-Duser.language=es",
                classpath=[jar]
            )

    ultimo = None

    # Utilizamos las variables de conexión actuales
    conexiones = [(DB_USER, DB_PASS, DB_DSN)]

    for user, pwd, dsn in conexiones:

        url = (
            f"jdbc:oracle:thin:@{dsn}"
            if "/" not in dsn
            else f"jdbc:oracle:thin:@//{dsn}"
        )

        try:
            print(f"Conectando a {dsn} como {user}...")
            conn = jaydebeapi.connect(
                "oracle.jdbc.OracleDriver",
                url,
                {"user": user, "password": pwd, "defaultRowPrefetch": "5000"},
                jar
            )

        except Exception as e:
            ultimo = e
            print(f"   No conectó: {str(e)[:140]}")
            continue

        try:
            cur = conn.cursor()

            print("Ejecutando query (puede tardar unos minutos)...")

            t = dt.datetime.now()
            cur.execute(sql)
            print(f"   Query ejecutada en {dt.datetime.now() - t}. Descargando filas...")

            filas = cur.fetchall()
            print(f"   Descarga terminada. Tiempo total: {dt.datetime.now() - t}")

            cur.close()
            conn.close()

            return filas

        except Exception as e:
            ultimo = e
            print(f"   Falló la query en {dsn}: {str(e)[:300]}")

            try:
                conn.close()
            except Exception:
                pass

    raise RuntimeError(
        f"No se pudo ejecutar la query. Último error: {ultimo}"
    )

def _nativo(v):
    """Convierte objetos Java (JString, BigDecimal...) a tipos Python que Excel sí entiende."""
    if v is None or isinstance(v, (bool, int, float, dt.datetime, dt.date)):
        return v
    s = str(v)
    if hasattr(v, "doubleValue"):            # número Java (BigDecimal, Long...)
        x = float(s)
        return int(x) if x.is_integer() else x
    return s if s != "" else None

def a_numero(v):
    if v is None:
        return None
    if isinstance(v, str):
        s = v.strip()
        return int(s) if s.isdigit() else v
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v

def limpiar(crudas):
    filas = []
    for r in crudas:
        r = [_nativo(v) for v in r]
        r = dict(zip(COLUMNAS, r))
        for c in COLS_FECHA:
            r[c] = _fecha_txt(r[c])
        for c in ("ORIGEN", "DESTINO", "MANIFIESTO", "CANT_DES", "CANT_REC"):
            r[c] = a_numero(r[c])
        filas.append(tuple(r[c] for c in COLUMNAS))
    return filas


def quitar_duplicados(filas):
    """Quita filas 100% idénticas (deja la primera, respeta el orden de la query)."""
    vistos, unicas = set(), []
    for f in filas:
        if f not in vistos:
            vistos.add(f)
            unicas.append(f)
    return unicas


def exportar_excel(filas, salida):
    import win32com.client as win32
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    try:
        wb = xl.Workbooks.Add()
        ws = wb.Worksheets(1)
        ws.Name = "DATA"
        n = len(filas)
        ncol = len(COLUMNAS)
        ult = n + 1

        def letra(i):          # 1 -> A
            s = ""
            while i:
                i, r = divmod(i - 1, 26)
                s = chr(65 + r) + s
            return s

        # formatos antes de pegar (texto para códigos largos, fecha-hora para las fechas)
        for j, c in enumerate(COLUMNAS, start=1):
            rng = ws.Range(f"{letra(j)}2:{letra(j)}{max(ult, 2)}")
            if c in COLS_TEXTO:
                rng.NumberFormat = "@"
            elif c in COLS_FECHA:
                rng.NumberFormat = "dd/mm/yyyy hh:mm:ss"

        ws.Range(f"A1:{letra(ncol)}1").Value = tuple(COLUMNAS)
        paso = 5000
        for ini in range(0, n, paso):
            bloque = filas[ini:ini + paso]
            r1 = 2 + ini
            r2 = r1 + len(bloque) - 1
            ws.Range(f"A{r1}:{letra(ncol)}{r2}").Value = tuple(bloque)

        enc = ws.Range(f"A1:{letra(ncol)}1")
        enc.Font.Bold = True
        enc.Interior.Color = 0xEBD9C6        # celeste suave
        ws.Range(f"A1:{letra(ncol)}{ult}").AutoFilter()
        ws.Columns.AutoFit()
        for j, c in enumerate(COLUMNAS, start=1):       # CUD / estados pueden ser muy largos
            if ws.Columns(j).ColumnWidth > 50:
                ws.Columns(j).ColumnWidth = 50
        ws.Activate()
        xl.ActiveWindow.FreezePanes = False
        ws.Range("A2").Select()
        xl.ActiveWindow.FreezePanes = True

        if os.path.exists(salida):
            os.remove(salida)
        wb.SaveAs(salida, 51)
        wb.Close(False)
    finally:
        xl.Quit()


def main():
    print("=" * 60)
    print(" DESPACHO / RECEPCIÓN - ESTADOS PEGADOS")
    print("=" * 60)
    hoy = dt.datetime.combine(dt.date.today(), dt.time())
    f_ini = pedir_fecha("Fecha de RECEPCIÓN DESDE (dd/mm/aaaa, Enter = hoy): ", default=hoy)
    f_fin = pedir_fecha("Fecha de RECEPCIÓN HASTA (dd/mm/aaaa, Enter = hoy): ", default=f_ini)
    if f_fin < f_ini:
        sys.exit("La fecha HASTA no puede ser menor que DESDE.")

    sql = (SQL.replace("__F_INI__", f_ini.strftime("%d/%m/%Y"))
              .replace("__F_FIN__", (f_fin + dt.timedelta(days=1)).strftime("%d/%m/%Y")))   # HASTA inclusive
    crudas = conectar_y_consultar(sql)
    filas = limpiar(crudas)
    print(f"Filas obtenidas: {len(filas)}")
    if not filas:
        sys.exit("La query no devolvió filas para ese rango. No se generó archivo.")

    unicas = quitar_duplicados(filas)
    print(f"Duplicados eliminados: {len(filas) - len(unicas)}  ->  filas finales: {len(unicas)}")
    i_carton = COLUMNAS.index("CARTON")
    repetidos = len(unicas) - len({f[i_carton] for f in unicas})
    if repetidos:
        print(f"(Aviso: {repetidos} filas repiten CARTON con datos distintos, p. ej. otro manifiesto; no se tocaron.)")

    carpeta_salida = DESCARGAS
    os.makedirs(carpeta_salida, exist_ok=True)
    salida = os.path.join(carpeta_salida, f"DESPACHO_RECEPCION_ESTADOS_PEGADOS {dt.datetime.now():%d.%m}.xlsx")
    print("Exportando a Excel...")
    exportar_excel(unicas, salida)
    print(f"\n✔ Listo: {salida}")

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"\n✖ Error: {e}")
        sys.exit(1)