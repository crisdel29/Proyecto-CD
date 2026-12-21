# -*- coding: utf-8 -*-
"""
INGRESOS S2S - STATUS / PALETIZADO / ANCLADO
--------------------------------------------
1) El Excel INGRESOS_S2S*.xlsx se deja en la carpeta ADJUNTOS (toma el más reciente solo)
2) Se queda corriendo: cada INTERVALO_MIN minutos consulta Oracle (@DBL_MHTPERU) con el STO de la columna CAJA:
     STATUS     -> case_hdr.stat_code
     PALETIZADO -> prod_trkg_tran 'Paletiza_CTN_a_Tda_DS'  (fecha/hora)
     ANCLADO    -> prod_trkg_tran 'Anclar%'                (fecha/hora)
3) Muestra del total cuánto falta por paletizar, por anclar y cuántos hay por STATUS
   Por tienda: usa el código de la columna Suc (tabla TIENDAS) y agrega la columna TIENDA al costado de Suc
4) Nunca se detiene: para exportar presiona la tecla E en cualquier momento. Genera en DESCARGAS
   'INGRESOS_S2S_CONTROL dd.mm_hhmm.xlsx' con las 3 columnas insertadas al costado de CAJA
   (hoja DATA) y la hoja RESUMEN; la actualización automática continúa
5) El original de ADJUNTOS nunca se modifica

Teclas: [E] exportar   [R] consultar ahora   Ctrl+C salir
Requisitos: Excel instalado + (py -m pip install jaydebeapi JPype1 pywin32 openpyxl)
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

INTERVALO_MIN = 10                     # cada cuántos minutos se actualiza
HOJA_DATOS = "DATA"
HOJA_RESUMEN = "RESUMEN"
COL_CAJA = "Caja"                      # encabezado de la columna de cartones (STO)
NUEVAS_COLS = ["STATUS", "PALETIZADO", "ANCLADO"]
COL_SUC = "Suc"                        # código de tienda; se agrega TIENDA a su costado
COL_TIENDA = "TIENDA"
TIENDAS = {                            # COD. TIENDA -> nombre
    "20025": "Jockey Plaza",
    "20027": "San Isidro",
    "20057": "SJL",
    "20030": "Miraflores",
    "20024": "Los Olivos",
    "20028": "San Miguel",
    "20021": "Chorrillos",
}
PATRON_ARCHIVO = "INGRESOS_S2S*.xlsx"
LOTE_IN = 900                          # máx. de valores por IN (Oracle permite 1000)

CARPETA = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
RAIZ = os.path.dirname(CARPETA)
ADJUNTOS = os.path.join(RAIZ, "ADJUNTOS")      # aquí se deja el Excel de ingresos
DESCARGAS = os.path.join(RAIZ, "DESCARGAS")    # aquí se exporta
os.makedirs(DESCARGAS, exist_ok=True)

STATUS_NOMBRE = {
    "N/D": "SIN INFORMACIÓN",
    "0": "TRÁNSITO",
    "1": "VERIFICADO EN CERO",
    "10": "RECIBIDO",
    "95": "CONSUMIDO",
}

ORDEN_STATUS = ["0", "1", "10", "95", "N/D"]

SQL_STATUS = "SELECT case_nbr, stat_code FROM case_hdr@DBL_MHTPERU WHERE case_nbr IN ({lista})"

SQL_PALETIZADO = ("SELECT cntr_nbr, MAX(create_date_time) FROM prod_trkg_tran@DBL_MHTPERU "
                  "WHERE menu_optn_name LIKE 'Paletiza_CTN_a_Tda_DS' AND cntr_nbr IN ({lista}) "
                  "GROUP BY cntr_nbr")

SQL_ANCLADO = ("SELECT cntr_nbr, MAX(create_date_time) FROM prod_trkg_tran@DBL_MHTPERU "
               "WHERE menu_optn_name LIKE 'Anclar%' AND cntr_nbr IN ({lista}) "
               "GROUP BY cntr_nbr")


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

def _norm_suc(v):
    v = _nativo(v)
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()

def nombre_tienda(suc):
    return TIENDAS.get(suc, suc or "SIN TIENDA")

def _orden_tiendas(nombres):
    base = [n for n in TIENDAS.values() if n in nombres]
    return base + sorted(n for n in nombres if n not in base)

def _codigo_status(v):
    v = _nativo(v)
    if v is None:
        return "N/D"
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    s = str(v).strip()
    return s if s != "" else "N/D"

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
def _conectar():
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
    return jaydebeapi.connect(
        "oracle.jdbc.OracleDriver", url,
        {"user": DB_USER, "password": DB_PASS, "defaultRowPrefetch": "5000"}, jar)

def _consulta_por_lotes(cur, plantilla, cajas):
    """Ejecuta la query en lotes de LOTE_IN cartones y junta todas las filas."""
    filas = []
    for i in range(0, len(cajas), LOTE_IN):
        lote = cajas[i:i + LOTE_IN]
        lista = ",".join("'" + c.replace("'", "''") + "'" for c in lote)
        cur.execute(plantilla.format(lista=lista))
        filas += cur.fetchall()
    return filas

def consultar(cajas):
    """Devuelve (status, paletizado, anclado): dicts {STO: valor}."""
    conn = _conectar()
    try:
        cur = conn.cursor()
        status = {str(_nativo(f[0])).strip(): _codigo_status(f[1])
                  for f in _consulta_por_lotes(cur, SQL_STATUS, cajas)}
        pal = {str(_nativo(f[0])).strip(): _a_datetime(f[1])
               for f in _consulta_por_lotes(cur, SQL_PALETIZADO, cajas)}
        anc = {str(_nativo(f[0])).strip(): _a_datetime(f[1])
               for f in _consulta_por_lotes(cur, SQL_ANCLADO, cajas)}
        cur.close()
        return status, pal, anc
    finally:
        conn.close()


# ======================= EXCEL =======================
def buscar_archivo():
    """Excel de ingresos más reciente dentro de ADJUNTOS."""
    cands = [p for p in glob.glob(os.path.join(ADJUNTOS, PATRON_ARCHIVO))
             if not os.path.basename(p).startswith("~$")]
    if not cands:
        raise RuntimeError(f"No encuentro {PATRON_ARCHIVO} en:\n  {ADJUNTOS}")
    return max(cands, key=os.path.getmtime)

def leer_cajas(origen):
    """Lee CAJA y Suc (hoja DATA) sin abrir Excel. Trabaja sobre una copia temporal
    para no chocar si el archivo está abierto."""
    try:
        import openpyxl
    except ImportError:
        raise RuntimeError("falta openpyxl. Ejecuta: py -m pip install openpyxl")
    import shutil
    import tempfile
    tmp = os.path.join(tempfile.gettempdir(), "ingresos_s2s_tmp.xlsx")
    shutil.copy2(origen, tmp)
    wb = openpyxl.load_workbook(tmp, read_only=True, data_only=True)
    try:
        ws = wb[HOJA_DATOS]
        filas = ws.iter_rows(values_only=True)
        enc = next(filas)
        idx = idx_suc = None
        for i, v in enumerate(enc):
            n = str(v or "").strip().upper()
            if n == COL_CAJA.upper() and idx is None:
                idx = i
            elif n == COL_SUC.upper() and idx_suc is None:
                idx_suc = i
        if idx is None:
            raise RuntimeError(f"No encuentro la columna '{COL_CAJA}' en la hoja {HOJA_DATOS}.")
        cajas = {}                                   # {STO: código de tienda}
        for f in filas:
            if idx < len(f) and f[idx] not in (None, ""):
                c = str(f[idx]).strip()
                if c not in cajas:
                    cajas[c] = _norm_suc(f[idx_suc]) if idx_suc is not None and idx_suc < len(f) else ""
    finally:
        wb.close()
    return cajas

def calcular(cajas_filas, status, pal, anc):
    cajas = sorted(set(cajas_filas))
    total = len(cajas)
    n_pal = sum(1 for c in cajas if pal.get(c))
    n_anc = sum(1 for c in cajas if anc.get(c))
    por_status = {}
    for c in cajas:
        k = status.get(c, "N/D")
        por_status[k] = por_status.get(k, 0) + 1
    tiendas = {}
    for c in cajas:
        suc = cajas_filas.get(c, "") if isinstance(cajas_filas, dict) else ""
        t = tiendas.setdefault(nombre_tienda(suc), {"total": 0, "pal": 0, "anc": 0, "status": {}})
        t["total"] += 1
        t["pal"] += 1 if pal.get(c) else 0
        t["anc"] += 1 if anc.get(c) else 0
        k = status.get(c, "N/D")
        t["status"][k] = t["status"].get(k, 0) + 1
    return {"total": total, "pal": n_pal, "falta_pal": total - n_pal,
            "anc": n_anc, "falta_anc": total - n_anc, "status": por_status, "tiendas": tiendas}

def _col_por_encabezado(ws, nombre):
    ultima = ws.Cells(1, ws.Columns.Count).End(-4159).Column      # xlToLeft
    for c in range(1, ultima + 1):
        if str(ws.Cells(1, c).Value or "").strip().upper() == nombre.upper():
            return c
    return None

def exportar(origen, status, pal, anc, resumen):
    """Abre el original (solo lectura), inserta/llena las 3 columnas y guarda en DESCARGAS."""
    import win32com.client as win32
    salida = os.path.join(DESCARGAS, f"INGRESOS_S2S_CONTROL {dt.datetime.now():%d.%m_%H%M}.xlsx")
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    try:
        wb = xl.Workbooks.Open(origen, ReadOnly=True)
        ws = wb.Worksheets(HOJA_DATOS)
        c_suc = _col_por_encabezado(ws, COL_SUC)
        if c_suc and str(ws.Cells(1, c_suc + 1).Value or "").strip().upper() != COL_TIENDA:
            ws.Columns(c_suc + 1).Insert(-4161)                                       # xlShiftToRight
            ws.Cells(1, c_suc).Copy()
            ws.Cells(1, c_suc + 1).PasteSpecial(-4122)
            xl.CutCopyMode = False
            ws.Cells(1, c_suc + 1).Value = COL_TIENDA
            ws.Columns(c_suc + 1).ColumnWidth = 16

        c_caja = _col_por_encabezado(ws, COL_CAJA)
        if not c_caja:
            raise RuntimeError(f"No encuentro la columna '{COL_CAJA}' en la hoja {HOJA_DATOS}.")

        ya = [str(ws.Cells(1, c_caja + 1 + i).Value or "").strip().upper() for i in range(3)]
        if ya != NUEVAS_COLS:
            ws.Range(ws.Columns(c_caja + 1), ws.Columns(c_caja + 3)).Insert(-4161)   # xlShiftToRight
            for i, n in enumerate(NUEVAS_COLS):
                ws.Cells(1, c_caja).Copy()
                ws.Cells(1, c_caja + 1 + i).PasteSpecial(-4122)                      # formato del encabezado
                ws.Cells(1, c_caja + 1 + i).Value = n
            xl.CutCopyMode = False

        ultima = ws.Cells(ws.Rows.Count, c_caja).End(-4162).Row                       # xlUp
        cajas_col = [str(v[0]).strip() if v[0] is not None else ""
                     for v in ws.Range(ws.Cells(2, c_caja), ws.Cells(ultima, c_caja)).Value]
        if c_suc:
            ws.Range(ws.Cells(2, c_suc + 1), ws.Cells(ultima, c_suc + 1)).Value = tuple(
                (nombre_tienda(_norm_suc(v[0])) if v[0] is not None else None,)
                for v in ws.Range(ws.Cells(2, c_suc), ws.Cells(ultima, c_suc)).Value)
        filas = []
        for c in cajas_col:
            if not c:
                filas.append((None, None, None))
                continue
            p, a = pal.get(c), anc.get(c)
            filas.append((status.get(c, "N/D"),
                          _serie_excel(p) if p else None,
                          _serie_excel(a) if a else None))
        ws.Range(ws.Cells(2, c_caja + 1), ws.Cells(ultima, c_caja + 3)).Value = tuple(filas)
        ws.Range(ws.Cells(2, c_caja + 1), ws.Cells(ultima, c_caja + 1)).HorizontalAlignment = -4108
        ws.Range(ws.Cells(2, c_caja + 2), ws.Cells(ultima, c_caja + 3)).NumberFormat = "dd/mm/yyyy hh:mm:ss"
        ws.Range(ws.Columns(c_caja + 1), ws.Columns(c_caja + 3)).ColumnWidth = 20

        _hoja_resumen(wb, resumen)

        try:
            for pc in wb.PivotCaches():
                pc.MissingItemsLimit = 0
                pc.Refresh()
        except Exception as e:
            print(f"   ⚠ No se pudo actualizar la dinámica: {e}")

        wb.SaveAs(salida, 51)
        wb.Close(False)
    finally:
        xl.Quit()
    return salida

def _orden_status(k):
    return (0, int(k)) if k.isdigit() else (1, 0)

def _hoja_resumen(wb, r):
    try:
        wb.Worksheets(HOJA_RESUMEN).Delete()
    except Exception:
        pass
    hs = wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
    hs.Name = HOJA_RESUMEN
    t = r["total"]
    pct = lambda n: (n / t) if t else 0
    filas = [
        ("RESUMEN", "Cantidad", "%"),
        ("TOTAL CARTONES", t, None),
        ("PALETIZADOS", r["pal"], pct(r["pal"])),
        ("FALTA PALETIZAR", r["falta_pal"], pct(r["falta_pal"])),
        ("ANCLADOS", r["anc"], pct(r["anc"])),
        ("FALTA ANCLAR", r["falta_anc"], pct(r["falta_anc"])),
        (None, None, None),
        ("STATUS", "Cantidad", "%"),
    ]
    for k in sorted(set(STATUS_NOMBRE) | set(r["status"]), key=_orden_status):
        n = r["status"].get(k, 0)
        filas.append((f"{k} - {STATUS_NOMBRE.get(k, 'OTRO')}", n, pct(n)))
    filas.append(("ACTUALIZADO", dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S"), None))
    for i, f in enumerate(filas, start=1):
        for j, v in enumerate(f, start=1):
            if v is not None:
                hs.Cells(i, j).Value = v
        if f[2] is not None and not isinstance(f[2], str):
            hs.Cells(i, 3).NumberFormat = "0.0%"
    for i in (1, 8):
        hs.Range(f"A{i}:C{i}").Font.Bold = True
    # ---- por tienda
    r0 = len(filas) + 2
    enc = ["TIENDA", "TOTAL", "PALETIZADOS", "FALTA PALETIZAR", "ANCLADOS", "FALTA ANCLAR"] + \
          [f"{k} - {STATUS_NOMBRE[k]}" for k in ORDEN_STATUS]
    for j, h in enumerate(enc, start=1):
        hs.Cells(r0, j).Value = h
    hs.Range(hs.Cells(r0, 1), hs.Cells(r0, len(enc))).Font.Bold = True
    for i, nom in enumerate(_orden_tiendas(r["tiendas"]), start=r0 + 1):
        t = r["tiendas"][nom]
        vals = [nom, t["total"], t["pal"], t["total"] - t["pal"], t["anc"], t["total"] - t["anc"]] + \
               [t["status"].get(k, 0) for k in ORDEN_STATUS]
        for j, v in enumerate(vals, start=1):
            hs.Cells(i, j).Value = v
    for j in range(4, len(enc) + 1):
        hs.Columns(j).ColumnWidth = 18
    hs.Columns("A").ColumnWidth = 30
    hs.Columns("B").ColumnWidth = 20
    hs.Columns("C").ColumnWidth = 10


# ======================= CONTROL =======================
def mostrar(r, previo):
    t = r["total"]
    ahora = dt.datetime.now().strftime("%H:%M:%S")
    d = lambda k: "" if previo is None or r[k] == previo[k] else f"  ({r[k] - previo[k]:+d})"
    print(f"[{ahora}] TOTAL CARTONES: {t}")
    print(f"   PALETIZADOS : {r['pal']:>5}   |  FALTA PALETIZAR: {r['falta_pal']:>5}{d('pal')}")
    print(f"   ANCLADOS    : {r['anc']:>5}   |  FALTA ANCLAR   : {r['falta_anc']:>5}{d('anc')}")
    print("   STATUS:")
    for k in sorted(set(STATUS_NOMBRE) | set(r["status"]), key=_orden_status):
        print(f"      {k:>3} - {STATUS_NOMBRE.get(k, 'OTRO'):<20} {r['status'].get(k, 0):>5}")
    print("   POR TIENDA:")
    print(f"      {'TIENDA':<14}{'TOTAL':>6}{'PALET':>7}{'F.PAL':>7}{'ANCL':>6}{'F.ANC':>7}   STATUS 0/1/10/95/N/D")
    for nom in _orden_tiendas(r["tiendas"]):
        t = r["tiendas"][nom]
        st = "/".join(str(t["status"].get(k, 0)) for k in ORDEN_STATUS)
        print(f"      {nom:<14}{t['total']:>6}{t['pal']:>7}{t['total'] - t['pal']:>7}"
              f"{t['anc']:>6}{t['total'] - t['anc']:>7}   {st}")

def exportar_ahora():
    """Tecla E: consulta fresca + archivo en DESCARGAS. El monitoreo sigue después."""
    try:
        origen = buscar_archivo()
        print("\n   Exportando: trayendo datos...")
        cajas = leer_cajas(origen)
        status, pal, anc = consultar(sorted(set(cajas)))
        resumen = calcular(cajas, status, pal, anc)
        print("   Armando Excel...")
        print(f"✔ Listo: {exportar(origen, status, pal, anc, resumen)}\n")
    except Exception as e:
        print(f"✖ Error al exportar: {str(e)[:300]}\n")

def esperar(minutos):
    """Cuenta regresiva. E = exportar (sin detener), R = consultar ahora."""
    try:
        import msvcrt
    except ImportError:
        msvcrt = None
    fin = time.time() + minutos * 60
    while True:
        resto = int(fin - time.time())
        if resto <= 0:
            break
        print(f"\r   Próxima actualización en {resto // 60:02d}:{resto % 60:02d}   |   [E] exportar   [R] consultar ahora   ", end="", flush=True)
        if msvcrt and msvcrt.kbhit():
            tecla = msvcrt.getwch().lower()
            if tecla == "e":
                print()
                exportar_ahora()
            elif tecla == "r":
                break
        time.sleep(0.5)
    print("\r" + " " * 90 + "\r", end="")

def main():
    print("=" * 60)
    print(" INGRESOS S2S - STATUS / PALETIZADO / ANCLADO")
    print("=" * 60)
    print(f" Origen  : {ADJUNTOS}")
    print(f" Exporta : {DESCARGAS}")
    print(f" Se actualiza solo cada {INTERVALO_MIN} min. Déjalo abierto.  [E] = exportar  |  [R] = ahora  |  Ctrl+C = salir\n")

    previo = None
    while True:
        ahora = dt.datetime.now().strftime("%H:%M:%S")
        try:
            origen = buscar_archivo()
            print(f"[{ahora}] Archivo: {os.path.basename(origen)}  |  Consultando Oracle...")
            cajas = leer_cajas(origen)
            status, pal, anc = consultar(sorted(set(cajas)))
            r = calcular(cajas, status, pal, anc)
            mostrar(r, previo)
            previo = r
        except Exception as e:
            print(f"[{ahora}] ✖ Error: {str(e)[:300]}")
        esperar(INTERVALO_MIN)


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\nMonitoreo detenido.")
    except Exception as e:
        print(f"\n✖ Error: {e}")
        sys.exit(1)