# -*- coding: utf-8 -*-
"""
PEDIDOS EN TIENDA - ACTUALIZAR BD
---------------------------------
Sin preguntas: al ejecutarlo
1) Consulta Oracle (BIGT_*) con los estados pendientes:
     ESTADO 0 (RECIEN INGRESADO) con motivo vacío o motivo distinto de 21, 30 y 27
     ESTADO 1 (PENDIENTE DE CARGA) | C (TRANSFERENCIA) | A (ASIGNA GUIA DESPACHO) | E (RECHAZADO EN BODEGA)
2) Borra los datos de la pestaña 'BD' de la plantilla (deja el formato) y pega los nuevos desde la fila 2
3) Cambia el origen de la tabla dinámica (pestaña 'TD') y la actualiza
4) Guarda 'PEDIDOS EN TIENDA - dd.mm.xlsx' en la MISMA carpeta de este script

Requisitos: Excel instalado + (py -m pip install jaydebeapi JPype1 pywin32)
Junto al script: la plantilla .xlsx, ojdbc*.jar, tnsnames.ora y Java (carpeta jre) si no están instalados.
"""
import os
import sys
import glob
import datetime as dt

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
PATRON_PLANTILLA = "PEDIDOS*TIENDA*.xlsx"   # toma la más reciente de la carpeta
HOJA_DATOS = "BD"
N_COLS = 21                                  # A:U
COL_FIN = "U"

SQL = """
SELECT
    A.CUD,
    CASE
        WHEN A.ESTADO_DESPACHO = '0' THEN 'RECIEN INGRESADO'
        WHEN A.ESTADO_DESPACHO = '1' THEN 'PENDIENTE DE CARGA'
        WHEN A.ESTADO_DESPACHO = 'C' THEN 'TRANSFERENCIA'
        WHEN A.ESTADO_DESPACHO = 'A' THEN 'ASIGNA GUIA DESPACHO'
        WHEN A.ESTADO_DESPACHO = 'E' THEN 'RECHAZADO EN BODEGA'
        ELSE ''
    END AS ESTADO,
    A.COD_MOTIVO,
    (SELECT MAX(H.FECHA_CAMBIO_ESTADO)
       FROM BIGT_HISTORIAL H
      WHERE H.CUD = A.CUD) AS FECHA_CAMBIO_ESTADO,
    B.HORA_INGRESO AS FECHA_VTA,
    A.FECHA_DESP,
    A.RUT_CLIENTE AS DNI,
    A.NOMBRE_DESP AS CLIENTE,
    A.SUCURSAL_DESP AS DESTINO,
    B.NRO_LOC_BOD AS SUC_RESERVA,
    A.CODIGO_VTA AS SKU,
    TBX.DESCRIPCION AS DESCRIPCION,
    A.CANTIDAD AS UNIDADES,
    TBX.COD_DEPTO || ' - ' || CA.DESC_DEPTO AS DEPARTAMENTO,
    TBX.COD_LINEA || ' - ' || CB.DESC_LINEA AS LINEA,
    TBX.COD_SUBLINEA || ' - ' || CC.DESC_SUBLINEA AS SUBLINEA,
    TBY.COD_DIVISION || ' - ' || TBY.DESC_DIVISION AS DIVISION
FROM BIGT_DESPACHOS A
LEFT JOIN BIGT_RESERVAS B
    ON A.CUD = B.CUD
LEFT JOIN BIGT_PRODUCTOS TBX
    ON A.CODIGO_VTA = TBX.CODIGO_VTA
LEFT JOIN BIGT_SUBLINEA CC
    ON TBX.COD_SUBLINEA = CC.COD_SUBLINEA
   AND TBX.COD_LINEA = CC.COD_LINEA
LEFT JOIN BIGT_LINEAS CB
    ON CC.COD_LINEA = CB.COD_LINEA
LEFT JOIN BIGT_DEPTOS CA
    ON CB.COD_DEPTO = CA.COD_DEPTO
LEFT JOIN BIGT_DIVISION TBY
    ON CA.COD_DIVISION = TBY.COD_DIVISION
WHERE A.SUCURSAL_DESP IN ('20025','20027','20028','20074','20073','20023','20048','20030','20024','20079',
                          '20021','20066','20058','20095','20043','20089','20057','20062','20088','20080',
                          '20077','20040','20072','20049','20078','20041','20069','20047','20086','20056')
  AND (
        -- ESTADO 0: motivo vacío, o cualquier motivo menos 21, 30 y 27
        (A.ESTADO_DESPACHO = '0'
         AND (A.COD_MOTIVO IS NULL OR A.COD_MOTIVO NOT IN ('21','30','27')))
        -- ESTADO 1, C, A y E: todos
        OR A.ESTADO_DESPACHO IN ('1','C','A','E')
      )
"""

# Nombres de sucursal (código -> nombre), tal como están en la plantilla
NOMBRES = {
    2001: "Rosen Stock TF",
    2007: "Paraiso Camas/Dor TF",
    2015: "Sole TF",
    6001: "Selec Mercado",
    20021: "Chorrillos",
    20023: "Primavera",
    20024: "Los Olivos",
    20025: "Jockey Plaza",
    20026: "CD Villa El Salvador",
    20027: "San Isidro",
    20028: "San Miguel",
    20030: "Miraflores",
    20040: "Trujillo",
    20041: "Chiclayo",
    20043: "Ripley Callao",
    20047: "Juliaca",
    20048: "Breña",
    20049: "Cayma",
    20056: "Iquitos",
    20057: "San Juan Lurigancho",
    20058: "Atocongo",
    20062: "Arequipa",
    20066: "Plaza Lima Norte",
    20069: "Chimbote",
    20072: "Huancayo",
    20073: "Santa Anita",
    20074: "San Borja",
    20077: "Piura II",
    20078: "Cajamarca",
    20079: "Salaverry",
    20080: "Ica",
    20086: "Pucallpa",
    20088: "Chiclayo II",
    20089: "Comas",
    20095: "Puruchuco",
    20096: "CD Aldea 6",
}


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

def _nativo(v):
    """Convierte objetos Java (JString, BigDecimal...) a tipos Python que Excel sí entiende."""
    if v is None or isinstance(v, (bool, int, float, dt.datetime, dt.date)):
        return v
    s = str(v)
    if hasattr(v, "doubleValue"):            # número Java (BigDecimal, Long...)
        x = float(s)
        return int(x) if x.is_integer() else x
    return s if s != "" else None

def _a_fecha(v):
    if isinstance(v, str) and len(v) >= 10 and v[4] == "-" and v[7] == "-":
        try:
            return dt.datetime.strptime(v[:19].ljust(19, "0").replace(" 00:00:0", " 00:00:0"), "%Y-%m-%d %H:%M:%S") \
                if len(v) >= 19 else dt.datetime.strptime(v[:10], "%Y-%m-%d")
        except ValueError:
            return v
    return v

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


def flujo(destino, reserva):
    """Misma lógica que la columna FLUJO de la plantilla (validada contra 34.340 filas: 100% de aciertos)."""
    if reserva == destino:
        return "FASE 01"
    if reserva == 20026:
        return "FASE 02 PQT"
    if reserva == 6001:
        return "CXDR"
    if reserva in (20096, 2001, 2007, 2015, 2013, 2029):
        return "FASE 02 BT"
    return "S2S"


def consultar():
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
                raise RuntimeError("no encontré Java (jvm.dll). Instala un JDK 17 de 64 bits o copia una carpeta jre junto al script.")
        try:
            jpype.startJVM(jvm, *args, "--enable-native-access=ALL-UNNAMED", "-Duser.language=es", classpath=[jar])
        except Exception:
            jpype.startJVM(jvm, *args, "-Duser.language=es", classpath=[jar])
    url = f"jdbc:oracle:thin:@{DB_DSN}" if "/" not in DB_DSN else f"jdbc:oracle:thin:@//{DB_DSN}"
    print(f"Conectando a {DB_DSN} como {DB_USER}...")
    conn = jaydebeapi.connect("oracle.jdbc.OracleDriver", url, [DB_USER, DB_PASS], jar)
    try:
        cur = conn.cursor()
        print("Ejecutando query...")
        cur.execute(SQL)
        crudas = cur.fetchall()
    finally:
        conn.close()

    filas = []
    for r in crudas:
        # Convertir los valores de Oracle a tipos compatibles con Python y Excel
        r = [_a_fecha(_nativo(v)) for v in r]

        # Restar 5 horas a las columnas que contienen fecha y hora
        r = [
            v - dt.timedelta(hours=5) if isinstance(v, dt.datetime) else v
            for v in r
        ]

        (cud, estado, motivo, ult_cambio, f_vta, f_desp, dni, cliente,
         destino, reserva, sku, desc, unid, dep, lin, sub, div) = r

        destino, reserva, sku, dni, unid = (
            a_numero(x) for x in (destino, reserva, sku, dni, unid)
        )

        # Obtener únicamente la fecha del último cambio de estado
        dia = (
            dt.datetime(ult_cambio.year, ult_cambio.month, ult_cambio.day)
            if isinstance(ult_cambio, dt.datetime)
            else ult_cambio
        )

        filas.append((
            cud, estado, motivo, ult_cambio, dia, f_vta, f_desp, dni, cliente,
            destino, NOMBRES.get(destino, str(destino) if destino is not None else None),
            reserva, NOMBRES.get(reserva, str(reserva) if reserva is not None else None),
            flujo(destino, reserva), sku, desc, unid, dep, lin, sub, div
        ))

    return filas

def quitar_duplicados(filas):
    """CUD único: deja la primera fila de cada CUD, respeta el orden de la query."""
    vistos, unicas = set(), []
    for f in filas:
        clave = str(f[0]).strip()      # f[0] = CUD
        if clave not in vistos:
            vistos.add(clave)
            unicas.append(f)
    return unicas


def buscar_plantilla():
    cands = [p for p in glob.glob(os.path.join(PLANTILLAS, PATRON_PLANTILLA)) if not os.path.basename(p).startswith("~$")]
    if not cands:
        sys.exit(f"No encuentro la plantilla ({PATRON_PLANTILLA}) en:\n  {PLANTILLAS}")
    return max(cands, key=os.path.getmtime)


def actualizar_excel(plantilla, filas, salida):
    import win32com.client as win32
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    try:
        wb = xl.Workbooks.Open(plantilla)
        ws = wb.Worksheets(HOJA_DATOS)

        ultima_old = ws.Cells(ws.Rows.Count, 1).End(-4162).Row      # xlUp
        ultima_new = len(filas) + 1
        hasta = max(ultima_old, ultima_new)

        tenia_filtro = bool(ws.AutoFilterMode)
        if tenia_filtro:
            ws.AutoFilterMode = False

        # 1) borrar solo contenido (el formato se queda)
        ws.Range(f"A2:{COL_FIN}{hasta}").ClearContents()

        # 2) si hay más filas que antes, copiar el formato de la fila 2 hacia abajo
        if ultima_new > ultima_old:
            ws.Range(f"A2:{COL_FIN}2").Copy()
            ws.Range(f"A{ultima_old + 1}:{COL_FIN}{ultima_new}").PasteSpecial(-4122)    # solo formatos
            xl.CutCopyMode = False

        # 3) pegar datos (por bloques)
        paso = 5000
        for ini in range(0, len(filas), paso):
            bloque = filas[ini:ini + paso]
            r1 = 2 + ini
            r2 = r1 + len(bloque) - 1
            ws.Range(f"A{r1}:{COL_FIN}{r2}").Value = tuple(bloque)

        if tenia_filtro:
            ws.Range(f"A1:{COL_FIN}{ultima_new}").AutoFilter()

        # 4) tabla dinámica: nuevo origen + actualizar
        origen = f"'{HOJA_DATOS}'!R1C1:R{ultima_new}C{N_COLS}"
        try:
            for pc in wb.PivotCaches():
                pc.MissingItemsLimit = 0          # descarta tiendas/ítems viejos
                pc.SourceData = origen
                pc.Refresh()
            print("Tabla dinámica actualizada.")
        except Exception as e:
            print(f"⚠ No se pudo actualizar la dinámica: {e}")
            print(f"  Hazlo a mano: Analizar > Cambiar origen de datos > {HOJA_DATOS}!A1:{COL_FIN}{ultima_new}  y Actualizar.")

        wb.SaveAs(salida, 51)
        wb.Close(False)
    finally:
        xl.Quit()


def main():
    print("=" * 60)
    print(" PEDIDOS EN TIENDA - ACTUALIZAR BD")
    print("=" * 60)
    plantilla = buscar_plantilla()
    print(f"Plantilla: {os.path.basename(plantilla)}")

    filas = consultar()
    print(f"Filas obtenidas: {len(filas)}")
    unicas = quitar_duplicados(filas)
    print(f"Duplicados eliminados: {len(filas) - len(unicas)}  ->  filas finales: {len(unicas)}")
    filas = unicas
    if not filas:
        sys.exit("La query no devolvió filas. No se generó archivo.")

    salida = os.path.join(DESCARGAS, f"PEDIDOS EN TIENDA - {dt.datetime.now():%d.%m}.xlsx")
    if os.path.abspath(salida) == os.path.abspath(plantilla):
        salida = os.path.join(DESCARGAS, f"PEDIDOS PENDIENTE DE LLEGADA A TIENDA - {dt.datetime.now():%d.%m_%H%M}.xlsx")
    print("Pegando datos en el Excel...")
    actualizar_excel(plantilla, filas, salida)
    print(f"\n✔ Listo: {salida}")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"\n✖ Error: {e}")
        sys.exit(1)
