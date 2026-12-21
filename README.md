# Automatizar el reporte de flujos pendientes

El programa ejecuta en secuencia las consultas S2S, SFS y FASE 01, y combina
sus resultados en la hoja `BD ` de la plantilla. Conserva el encabezado,
rellena desde la fila 2 en las columnas A:X, replica el formato y las fórmulas
de la plantilla, y actualiza las tablas dinámicas. Cada ejecución crea un
archivo nuevo en `salidas`; no modifica la plantilla original.

## Requisitos

- Windows con Microsoft Excel de escritorio instalado.
- Acceso de red a Oracle y un alias TNS configurado, o el host, puerto y nombre
  del servicio Oracle.
- Python 3.10 o posterior.

## Instalación y uso

Desde PowerShell, en la carpeta del proyecto:

```powershell
py -m pip install -r requirements.txt
py pendientes.py
```

El programa solicita el valor de `Database` que usas en PL/SQL Developer
(normalmente un alias TNS, por ejemplo `TDAX3P`), el usuario y la contraseña de
Oracle. No necesitas indicar un puerto cuando el alias ya está configurado en
el cliente Oracle. El programa intenta detectar `tnsnames.ora` en las carpetas
habituales del cliente Oracle. Si no lo detecta, proporciona la carpeta que
contiene ese archivo:

```powershell
py pendientes.py --config-dir "C:\ruta\al\cliente\network\admin"
```

En este equipo, la carpeta detectada es
`C:\app\Administrador\product\11.2.0\client_1\network\admin`. Por tanto, si
la autodetección no funciona, ejecuta:

```powershell
py pendientes.py --config-dir "C:\app\Administrador\product\11.2.0\client_1\network\admin"
```

También se puede configurar la variable `TNS_ADMIN`. La contraseña se
introduce de forma oculta y no se guarda en el código ni en el Excel. Si se
prefiere, el DSN y el usuario pueden definirse en `ORACLE_DSN` y `ORACLE_USER`.

La plantilla por defecto es `plantilla.xlsx`, junto al programa. Para usar otra:

```powershell
py pendientes.py --template "C:\ruta\plantilla.xlsx"
```

Las SQL están en `sql`. Se ejecutan una por una en una sola conexión Oracle y
se recuperan en lotes. La plantilla exige 24 columnas por consulta, que se
escriben en A:X; las columnas Y:AC se calculan con las fórmulas existentes.
Si el volumen supera el rango actual de la tabla dinámica, se insertan filas
para ampliarlo antes de actualizarla.

Si aparece `DPY-4027: no configuration directory specified`, falta indicar la
carpeta de configuración Oracle. Usa `--config-dir` con la ruta que contiene
`tnsnames.ora`; el alias del campo `Database` se mantiene igual.

## Alcance del ajuste SQL

Las consultas se conservaron tal como fueron entregadas para no cambiar sus
resultados. El programa reduce trabajo manual y transferencias pequeñas entre
Oracle, Python y Excel; no afirma mejorar el plan de ejecución de Oracle. Para
ajustar el rendimiento interno de cada SQL con seguridad hace falta contrastar
los planes de ejecución y las estadísticas de las tablas e índices en la base
de datos.
