# -*- coding: utf-8 -*-
"""
REPORTE FINAL DE TURNO
1) Deja REPORTE_FINAL_TURNO_*.xlsx en ADJUNTOS (todo en DATA RT: PLACA, OPL, CUD)
   Reparto: SUC DESPACHO de 5 dígitos queda en DATA RT, de 4 dígitos pasa a DATA DD
2) Consulta Oracle y completa de CARTON a DETALLE FINAL; se actualiza cada INTERVALO_MIN minutos
3) [E] exporta a DESCARGAS sin detenerse   [R] consulta ahora   [C] consulta un CUD en pantalla
   [S] exporta solo un STATUS (o uno por cada status) con el status en el nombre del archivo   Ctrl+C salir
La columna WMS queda fija con lo primero que se encontró (se guarda en wms_inicial.json).
El original nunca se modifica. Requiere Excel + jaydebeapi JPype1 pywin32 openpyxl
"""
import os, sys, glob, time, json, shutil, tempfile
import warnings
warnings.filterwarnings("ignore")   # oculta avisos de JPype/jaydebeapi (no afectan)
import datetime as dt
from collections import Counter

# ======================= CONFIGURACIÓN =======================
CRED_DESPACHO = ("smps_adm", "tdax3p", "TDAX3P")
CRED_ALMACEN = ("BIGT_ADM", "BIGT_ADM", "EXRTL2PE")
CRED_WMS = ("odbms_adm", "odbms_paso", "TDAX3P")
TNS_ADMIN_DIR = None
INTERVALO_MIN = 10
HOJAS = ["DATA RT", "DATA DD"]
PATRON_ARCHIVO = "REPORTE_FINAL_TURNO*.xlsx"
LOTE_IN = 900

CARPETA = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.dirname(CARPETA)
ADJUNTOS = os.path.join(RAIZ, "ADJUNTOS")
DESCARGAS = os.path.join(RAIZ, "DESCARGAS")
ESTADO_WMS = os.path.join(CARPETA, "wms_inicial.json")
os.makedirs(DESCARGAS, exist_ok=True)

SQL_DESPACHO = """
SELECT BT.CUD, BT.BTDES_COC_UNI_DBO, B.NOMBRE_LOC_BOD, BE.DESCRIPCION_ESTADO, MT.DESCRIPCION_MOTIVO,
       BT.SUCURSAL_DESP, ND.NOMBRE_LOC_BOD,
       CASE WHEN UPPER(TRIM(BR.DESCRIPCION_REGION)) IN ('LIMA','CALLAO') THEN 'LIMA'
            WHEN BR.DESCRIPCION_REGION IS NULL THEN 'SIN CLASIFICAR'
            ELSE 'PROVINCIA' END,
       BT.FECHA_DESP
FROM BIGT_DESPACHOS BT
LEFT JOIN BIGT_LOCAL_BODEGA B ON B.NRO_LOC_BOD = BT.NRO_LOC_BOD
LEFT JOIN BIGT_ESTADO_DESPACHO BE ON BE.ESTADO_DESPACHO = BT.ESTADO_DESPACHO
LEFT JOIN BIGT_MOTIVO MT ON MT.ESTADO_DESPACHO = BT.ESTADO_DESPACHO AND MT.COD_MOTIVO = BT.COD_MOTIVO
LEFT JOIN BIGT_LOCAL_BODEGA ND ON ND.NRO_LOC_BOD = BT.SUCURSAL_DESP
LEFT JOIN BIGT_REGION BR ON BR.COD_REGION = BT.COD_REGION
LEFT JOIN BIGT_COMUNA BC ON BC.COD_REGION = BT.COD_REGION AND BC.COD_COMUNA = BT.COD_COMUNA
WHERE BT.CUD IN ({lista})
ORDER BY BT.FECHA_DESP NULLS FIRST
"""
SQL_ALMACEN = ("SELECT d.cud, d.btdes_cod_suc_dtn, d.btdes_coc_uni_dbo "
               "FROM Lgbtck_Tbl_Tmp_Dbo d WHERE d.cud IN ({lista})")
SQL_WMS = "SELECT case_nbr, stat_code FROM case_hdr@DBL_MHTPERU WHERE case_nbr IN ({lista})"
SQL_ANCLA = ("SELECT cntr_nbr, MAX(create_date_time) FROM prod_trkg_tran@DBL_MHTPERU "
             "WHERE menu_optn_name LIKE 'Anclar%' AND cntr_nbr IN ({lista}) GROUP BY cntr_nbr")


# ======================= UTILIDADES =======================
def _nativo(v):
    """Convierte objetos Java (JString, BigDecimal...) a tipos Python."""
    if v is None or isinstance(v, (bool, int, float, dt.datetime, dt.date)):
        return v
    s = str(v)
    if hasattr(v, "doubleValue"):
        x = float(s)
        return int(x) if x.is_integer() else x
    return s if s != "" else None

def _a_datetime(v):
    v = _nativo(v)
    if isinstance(v, dt.datetime):
        return v
    if isinstance(v, dt.date):
        return dt.datetime.combine(v, dt.time())
    if isinstance(v, str):
        s = v.strip()[:19]
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d"):
            try:
                return dt.datetime.strptime(s, fmt)
            except ValueError:
                pass
    return None

def _serie_excel(d):
    """datetime -> número de serie de Excel (fecha + hora)."""
    return (d - dt.datetime(1899, 12, 30)).total_seconds() / 86400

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
def _conectar(cred):
    user, clave, dsn = cred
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
    url = f"jdbc:oracle:thin:@{dsn}" if "/" not in dsn else f"jdbc:oracle:thin:@//{dsn}"
    return jaydebeapi.connect(
        "oracle.jdbc.OracleDriver", url,
        {"user": user, "password": clave, "defaultRowPrefetch": "5000"}, jar)

def _consulta_por_lotes(cur, plantilla, cajas):
    """Ejecuta la query en lotes de LOTE_IN cartones y junta todas las filas."""
    filas = []
    for i in range(0, len(cajas), LOTE_IN):
        lote = cajas[i:i + LOTE_IN]
        lista = ",".join("'" + c.replace("'", "''") + "'" for c in lote)
        cur.execute(plantilla.format(lista=lista))
        filas += cur.fetchall()
    return filas


# ======================= CONSULTAS =======================
def _txt(v):
    v = _nativo(v)
    return "" if v is None else str(v).strip()

def _lotes(cred, sql, valores):
    if not valores:
        return []
    conn = _conectar(cred)
    try:
        cur = conn.cursor()
        filas = []
        for i in range(0, len(valores), LOTE_IN):
            lista = ",".join("'" + v.replace("'", "''") + "'" for v in valores[i:i + LOTE_IN])
            cur.execute(sql.format(lista=lista))
            filas += cur.fetchall()
        cur.close()
        return filas
    finally:
        conn.close()

def consultar(cuds):
    desp = {_txt(f[0]): f for f in _lotes(CRED_DESPACHO, SQL_DESPACHO, cuds)}   # queda el más reciente
    cartones = sorted({_txt(f[1]) for f in desp.values()} - {""})
    alm = {}
    for f in _lotes(CRED_ALMACEN, SQL_ALMACEN, cuds):
        alm[(_txt(f[0]), _txt(f[2]))] = _nativo(f[1])
        alm.setdefault(_txt(f[0]), _nativo(f[1]))
    wms = {_txt(f[0]): _nativo(f[1]) for f in _lotes(CRED_WMS, SQL_WMS, cartones)}
    ancla = {_txt(f[0]): _a_datetime(f[1]) for f in _lotes(CRED_WMS, SQL_ANCLA, cartones)}
    return desp, alm, wms, ancla

# ======================= REGLAS =======================
def _num(v):
    s = _txt(v)
    return int(s) if s.isdigit() else s

def detalle_final(wms):
    if wms in ("", None):
        return "Sin agendar"
    if wms in ("-", "N/D"):
        return "Estado Errado - No existe en WMS"
    if wms == 1:
        return "Estado OK - Verificado en 0 en WMS"
    return "Estado OK - OK en WMS"

def armar_fila(cud, n, datos, inicial, wms_previo):
    """Valores/fórmulas de las columnas D..S para la fila n."""
    desp, alm, wms, ancla = datos
    d = desp.get(cud)
    carton = _txt(d[1]) if d else ""
    actual = (_num(wms[carton]) if carton in wms else "N/D") if carton else ""
    if wms_previo not in (None, ""):
        k = _num(wms_previo)
    elif carton:
        k = inicial.setdefault(carton, actual)
    else:
        k = ""
    fecha = _a_datetime(d[8]) if d else None
    f_ancla = ancla.get(carton)
    motivo = _txt(d[4]) if d else ""
    estado = _txt(d[3]) if d else ""
    return [
        carton, _txt(d[2]) if d else "", estado, motivo,
        alm.get((cud, carton), alm.get(cud, "")),
        _num(d[5]) if d else "", _txt(d[6]) if d else "",
        k, actual,
        f'=IF(D{n}="","SIN AGENDAR",IF(L{n}="N/D","SIN INFORMACION",IF(L{n}=0,"EN TRANSITO",IF(L{n}=10,"RECIBIDO",IF(L{n}=95,"CONSUMIDO",IF(L{n}=1,"VERIFICADO EN CERO","OTRO"))))))',
        _serie_excel(fecha) if fecha else "",
        _txt(d[7]) if d else "",
        _serie_excel(f_ancla) if f_ancla else ("=NA()" if carton else ""),
        f'=IF(ISNUMBER(P{n}),"ANCLADO",IF(AND(L{n}=95,OR(I{n}=1100,I{n}=1007)),"PUERTA",IF(AND(L{n}=95,I{n}=1405),"GRAN VOLUMEN","PENDIENTE")))',
        f"=CONCATENATE(F{n},G{n},K{n})",
        detalle_final(k),
    ]

# ======================= EXCEL =======================
def buscar_archivo():
    c = [p for p in glob.glob(os.path.join(ADJUNTOS, PATRON_ARCHIVO))
         if not os.path.basename(p).startswith("~$") and "CONTROL" not in p.upper()]
    if not c:
        raise RuntimeError(f"No encuentro {PATRON_ARCHIVO} en {ADJUNTOS}")
    return max(c, key=os.path.getmtime)

def leer(origen):
    """[(placa, opl, cud, wms_existente, anclaje_manual)] desde DATA RT."""
    import openpyxl
    tmp = os.path.join(tempfile.gettempdir(), "reporte_turno_tmp.xlsx")
    shutil.copy2(origen, tmp)
    wb = openpyxl.load_workbook(tmp, read_only=True)
    res = []
    try:
        for f in wb[HOJAS[0]].iter_rows(min_row=2, max_col=19, values_only=True):
            f = list(f) + [None] * (19 - len(f))
            if f[2]:
                q = f[16]
                manual = q if isinstance(q, str) and q.strip().upper() in ("DUPLICADO", "DUPLICADOS", "VALIDAR ENVIO", "ISKAY") else None
                res.append((f[0], f[1], str(f[2]).strip(), f[10], manual))
    finally:
        wb.close()
    return res

def hoja_destino(cud, desp):
    d = desp.get(cud)
    suc = _txt(d[5]) if d else ""
    return HOJAS[1] if len(suc) == 4 else HOJAS[0]     # sin dato se queda en RT

NOMBRES_WMS = {0: "EN TRANSITO", 1: "VERIFICADO EN CERO", 10: "RECIBIDO", 95: "CONSUMIDO"}

def status_de(cud, datos):
    desp, _, wms, _ = datos
    d = desp.get(cud)
    carton = _txt(d[1]) if d else ""
    if not carton:
        return "SIN AGENDAR"
    if carton not in wms:
        return "SIN INFORMACION"
    return NOMBRES_WMS.get(_num(wms[carton]), "OTRO")

def cargar(origen):
    filas = leer(origen)
    return filas, consultar(sorted({x[2] for x in filas}))

def armar(origen, filas, datos, filtro=None):
    """Reparte en RT/DD. filtro = STATUS a conservar (None = todos)."""
    try:
        with open(ESTADO_WMS, encoding="utf-8") as fh:
            todo = json.load(fh)
    except FileNotFoundError:
        todo = {}
    inicial = todo.setdefault(os.path.basename(origen), {})
    res = {h: {} for h in HOJAS}
    for placa, opl, cud, k, manual in filas:
        if filtro and status_de(cud, datos) != filtro:
            continue
        h = hoja_destino(cud, datos[0])
        n = len(res[h]) + 2
        fila = [placa or "", opl or "", cud] + armar_fila(cud, n, datos, inicial, k)
        if manual:
            fila[16] = manual
        res[h][n] = fila
    with open(ESTADO_WMS, "w", encoding="utf-8") as fh:
        json.dump(todo, fh)
    return res

def procesar(origen):
    filas, datos = cargar(origen)
    return armar(origen, filas, datos), datos

def mostrar(res, datos):
    desp, _, wms, ancla = datos
    nombres = {0: "EN TRANSITO", 1: "VERIFICADO EN CERO", 10: "RECIBIDO", 95: "CONSUMIDO"}
    def bloque(titulo, cart):
        anc = sum(1 for c in cart if ancla.get(c))
        st = Counter("SIN AGENDAR" if not c else nombres.get(_num(wms[c]), "OTRO") if c in wms else "SIN INFORMACION" for c in cart)
        print(f"\n   {titulo}: total {len(cart)} | con anclaje {anc} | sin anclaje {len(cart) - anc}")
        for k, v in st.most_common():
            print(f"      {k:<20}{v:>6}")
    print(f"[{dt.datetime.now():%H:%M:%S}]")
    cart = {h: [f[3] for f in filas.values()] for h, filas in res.items()}
    bloque("TOTAL (RT + DD)", [c for v in cart.values() for c in v])
    for h, v in cart.items():
        bloque(h, v)

def consulta_cud(texto):
    """Muestra en pantalla el detallado de uno o varios CUD, igual que las columnas del Excel."""
    cuds = [c.strip() for c in texto.replace(",", " ").split() if c.strip()]
    if not cuds:
        return
    print("   Consultando...")
    desp, alm, wms, ancla = consultar(cuds)
    placas, wms_ini, hoja_ref = {}, {}, {}
    try:
        origen = buscar_archivo()
        for placa, opl, cud, _, _ in leer(origen):
            placas[cud] = (placa, opl)
        with open(ESTADO_WMS, encoding="utf-8") as fh:
            wms_ini = json.load(fh).get(os.path.basename(origen), {})
    except Exception:
        pass
    nombres = {0: "EN TRANSITO", 1: "VERIFICADO EN CERO", 10: "RECIBIDO", 95: "CONSUMIDO"}
    for cud in cuds:
        d = desp.get(cud)
        carton = _txt(d[1]) if d else ""
        actual = (_num(wms[carton]) if carton in wms else "N/D") if carton else ""
        k = wms_ini.get(carton, actual) if carton else ""
        suc = _num(d[5]) if d else ""
        f_ancla = ancla.get(carton)
        if not carton:
            status = "SIN AGENDAR"
        elif actual == "N/D":
            status = "SIN INFORMACION"
        else:
            status = nombres.get(actual, "OTRO")
        if f_ancla:
            st_anc = "ANCLADO"
        elif actual == 95 and suc in (1100, 1007):
            st_anc = "PUERTA"
        elif actual == 95 and suc == 1405:
            st_anc = "GRAN VOLUMEN"
        else:
            st_anc = "PENDIENTE"
        fecha = _a_datetime(d[8]) if d else None
        estado, motivo = (_txt(d[3]), _txt(d[4])) if d else ("", "")
        pl = placas.get(cud)
        filas = [
            ("PLACA", pl[0] if pl else "(no está en el archivo)"), ("OPL", pl[1] if pl else ""),
            ("CUD", cud), ("CARTON", carton), ("SUC STOCK", _txt(d[2]) if d else ""),
            ("ESTADO", estado), ("MOTIVO", motivo),
            ("ALMACEN", alm.get((cud, carton), alm.get(cud, ""))),
            ("SUC DESPACHO", suc), ("DESC SUC DESP", _txt(d[6]) if d else ""),
            ("WMS (inicial)", k), ("WMS ACTUAL", actual), ("STATUS", status),
            ("FECHA_PROMETIDA", f"{fecha:%d/%m/%Y}" if fecha else ""),
            ("LIMA_PROVINCIA", _txt(d[7]) if d else ""),
            ("CREATE_DATE_TIME", f"{f_ancla:%d/%m/%Y %H:%M:%S}" if f_ancla else "#N/A"),
            ("STATUS ANCLAJE", st_anc), ("DETALLE DE ESTADO", f"{estado}{motivo}{k}"),
            ("DETALLE FINAL", detalle_final(k)),
        ]
        if d:
            filas.insert(3, ("HOJA", hoja_destino(cud, desp)))
        print("\n   " + "-" * 46)
        for etiqueta, valor in filas:
            print(f"   {etiqueta:<20}{valor}")
    print("   " + "-" * 46)

def exportar(origen, res, etiqueta=""):
    import win32com.client as win32
    salida = os.path.join(DESCARGAS, f"{os.path.splitext(os.path.basename(origen))[0]} CONTROL{' ' + etiqueta if etiqueta else ''} {dt.datetime.now():%d.%m_%H%M}.xlsx")
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    try:
        wb = xl.Workbooks.Open(origen, ReadOnly=True)
        for h, filas in res.items():
            ws = wb.Worksheets(h)
            if ws.FilterMode:
                ws.ShowAllData()
            ultima = max(ws.Cells(ws.Rows.Count, 3).End(-4162).Row, ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1)
            ult = len(filas) + 1
            if filas:
                ws.Range("A2:S2").Copy()
                ws.Range(f"A2:S{ult}").PasteSpecial(-4122)      # mismo formato en todas las filas
                xl.CutCopyMode = False
                ws.Range(f"D2:D{ult}").NumberFormat = "@"       # el cartón no se redondea
                ws.Range(f"A2:S{ult}").Formula = tuple(tuple(filas[n]) for n in range(2, ult + 1))
                ws.Range(f"N2:N{ult}").NumberFormat = "dd/mm/yyyy"
                ws.Range(f"P2:P{ult}").NumberFormat = "dd/mm/yyyy hh:mm:ss"
            if ultima > ult:                                    # borra las filas sobrantes (no solo el contenido)
                ws.Rows(f"{ult + 1}:{ultima}").Delete()
            ws.AutoFilterMode = False                           # el filtro cubre solo la data real
            ws.Range(f"A1:S{max(ult, 2)}").AutoFilter()
        xl.CalculateFull()
        for hoja in wb.Worksheets:                              # dinámicas al rango real
            for pt in hoja.PivotTables():
                try:
                    fuente = str(pt.SourceData)
                    for h, filas in res.items():
                        if h in fuente and filas:
                            pc = wb.PivotCaches().Create(1, f"'{h}'!R1C1:R{max(filas)}C19", pt.PivotCache().Version)
                            pt.ChangePivotCache(pc)
                    pt.RefreshTable()
                except Exception as e:
                    print(f"   ⚠ No se actualizó {pt.Name}: {e}")
        wb.SaveAs(salida, 51)
        wb.Close(False)
    finally:
        xl.Quit()
    return salida

def exportar_status():
    """Exporta la misma plantilla solo con las filas de un STATUS; el nombre del archivo lleva el status."""
    origen = buscar_archivo()
    print(f"\n   Archivo: {os.path.basename(origen)} | Consultando Oracle...")
    filas, datos = cargar(origen)
    cont = Counter(status_de(x[2], datos) for x in filas)
    lista = [k for k, _ in cont.most_common()]
    print(f"   Total: {len(filas)}")
    for i, k in enumerate(lista, 1):
        print(f"   {i}. {k:<20}{cont[k]:>6}")
    t = input("   Número(s) a exportar separados por espacio, T = uno por cada status, Enter = cancelar: ").strip().lower()
    if not t:
        print("   Cancelado.")
        return
    elegidos = lista if t == "t" else [lista[int(x) - 1] for x in t.replace(",", " ").split() if x.isdigit() and 0 < int(x) <= len(lista)]
    for st in elegidos:
        print(f"   Armando {st}...")
        print(f"✔ Listo: {exportar(origen, armar(origen, filas, datos, st), st)}")

# ======================= CONTROL =======================
def ciclo(exporta=False):
    try:
        origen = buscar_archivo()
        print(f"\nArchivo: {os.path.basename(origen)} | Consultando Oracle...")
        res, datos = procesar(origen)
        mostrar(res, datos)
        if exporta:
            print("   Armando Excel...")
            print(f"✔ Listo: {exportar(origen, res)}")
    except Exception as e:
        print(f"✖ Error: {str(e)[:300]}")

def main():
    import msvcrt
    print("REPORTE FINAL DE TURNO   [E] exportar  [S] exportar por status  [R] consultar ahora  [C] consultar un CUD  Ctrl+C salir")
    while True:
        ciclo()
        fin = time.time() + INTERVALO_MIN * 60
        while time.time() < fin:
            r = int(fin - time.time())
            print(f"\r   Próxima actualización en {r // 60:02d}:{r % 60:02d}   [E] exportar  [S] por status  [R] ahora  [C] CUD ", end="", flush=True)
            if msvcrt.kbhit():
                t = msvcrt.getwch().lower()
                if t == "e":
                    ciclo(exporta=True)
                elif t == "r":
                    break
                elif t == "s":
                    try:
                        exportar_status()
                    except Exception as e:
                        print(f"✖ Error: {str(e)[:300]}")
                elif t == "c":
                    print()
                    try:
                        consulta_cud(input("   CUD a consultar (varios separados por espacio): "))
                    except Exception as e:
                        print(f"✖ Error: {str(e)[:300]}")
            time.sleep(0.5)

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nDetenido.")