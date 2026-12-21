# -*- coding: utf-8 -*-
"""
ACTUALIZAR PENDIENTES FLUJOS OMNI
---------------------------------
1) Pide fecha de venta DESDE / HASTA
2) Ejecuta la query unificada (S2S + SFS + FASE 01) en Oracle
3) Pega el resultado en la pestaña 'BD ' de la plantilla (sin tocar formato)
   y extiende las fórmulas Y:AC (las tablas dinámicas se actualizan a mano)
4) Guarda un Excel nuevo en la MISMA carpeta de este script

Requisitos (una sola vez, en cmd):
    pip install oracledb pywin32
Y tener Excel instalado en el PC.
Coloca la plantilla .xlsx en la misma carpeta que este .py
"""
import os
import sys
import datetime as dt

# ======================= CONFIGURACIÓN =======================
DB_USER = "odbms_adm"
DB_PASS = "odbms_paso"
DB_DSN = "TDAX3P"
TNS_ADMIN_DIR = None                   # carpeta con tnsnames.ora (si no la detecta sola)
ORACLE_CLIENT_DIR = None
DSN_ALTERNATIVOS = []

# Carpeta base: junto al .py, o junto al .exe si se empaquetó con crear_portable.py
CARPETA = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
RAIZ = os.path.dirname(CARPETA)
PLANTILLAS = os.path.join(RAIZ, "PLANTILLAS")
DESCARGAS = os.path.join(RAIZ, "DESCARGAS")
os.makedirs(DESCARGAS, exist_ok=True)
PLANTILLA = os.path.join(PLANTILLAS, "PENDIENTES_FLUJOS_OMNI_POR_F__PLANIF_.xlsx")
HOJA_DATOS = "BD "                     # ojo: el nombre tiene un espacio al final
COL_DATOS_FIN = "X"                    # columnas A:X = resultado de la query
COL_FORM_INI, COL_FORM_FIN = "Y", "AC" # columnas con fórmulas (CONCATENAR ... TIPO)
N_COLS_TOTAL = 29                      # A:AC (origen de las dinámicas)
COLS_NUMERICAS = (10, 12, 14, 16)      # K, M, O, Q (SUC_* y SKU) deben ir como número
AJUSTE_HORA_FECHA_VTA = -5              # horas a sumar a HORA_FECHA_VTA (col. D) para dejarla en hora Perú; 0 = sin ajuste

SQL = """
SELECT *
FROM (

select distinct
A.cud AS cud,
C.cod_motivo,
A.FECHA_VTA as FECHA_VENTA,
C.HORA_INGRESO as HORA_FECHA_VTA,
tbp.btmpt_fch_pla_sug,
CASE
    WHEN tbp.btmpt_fch_pla_sug IS NULL THEN ''
    WHEN TRUNC(tbp.btmpt_fch_pla_sug) <  TRUNC(SYSDATE) THEN 'ANTIGÜEDAD'
    WHEN TRUNC(tbp.btmpt_fch_pla_sug) =  TRUNC(SYSDATE) THEN 'HOY'
    ELSE 'FUTURO'
END AS ATG,
A.fecha_desp as Fecha_despacho,
case
when A.Estado_Despacho = '0' then 'RECIEN INGRESADO'
when A.Estado_Despacho = '2' then 'EN TRANSITO'
when A.Estado_Despacho = 'P' then 'PENDIENTE NC'
when A.Estado_Despacho = '3' then 'ENTREGADO CONFORME'
when A.Estado_Despacho = '1' then 'PENDIENTE DE CARGA'
when A.Estado_Despacho = '9' then 'NOTA DE CRÉDITO'
when A.Estado_Despacho = '4' then 'DEVUELTOS'
when A.Estado_Despacho = 'D' then 'RECEP. EN BODEGA'
when A.Estado_Despacho = 'A' then 'ASIGNA GUIA DESPACHO'
when A.Estado_Despacho = 'E' then 'RECHAZADO EN BODEGA'
when A.Estado_Despacho = 'C' then 'TRANSFERENCIA'
else ''
end as ESTADO,
A.COD_MOTIVO as MOTIVO,
case
when A.COD_MOTIVO = '21' then 'Transferencia'
when A.COD_MOTIVO = '25' then 'RFTDA'
when A.COD_MOTIVO = '27' then 'CIERRE DE CARGA TIENDA'
when A.COD_MOTIVO = '26' then 'CIERRE DE CARGA CD'
else ''
end as DESC_MOTIVO,
A.NRO_LOC_BOD as SUC_STOCK_ACTUAL,
case
when A.NRO_LOC_BOD = '20095' then 'Puruchuco'
when A.NRO_LOC_BOD = '20043' then 'Ripley Callao'
when A.NRO_LOC_BOD = '20048' then 'Breña'
when A.NRO_LOC_BOD = '20078' then 'Cajamarca'
when A.NRO_LOC_BOD = '20049' then 'Cayma'
when A.NRO_LOC_BOD = '20071' then 'Jiron Union'
when A.NRO_LOC_BOD = '20041' then 'Chiclayo'
when A.NRO_LOC_BOD = '20088' then 'Chiclayo II'
when A.NRO_LOC_BOD = '20069' then 'Chimbote'
when A.NRO_LOC_BOD = '20021' then 'Chorrillos'
when A.NRO_LOC_BOD = '20089' then 'Comas'
when A.NRO_LOC_BOD = '20072' then 'Huancayo'
when A.NRO_LOC_BOD = '20080' then 'Ica'
when A.NRO_LOC_BOD = '20056' then 'Iquitos'
when A.NRO_LOC_BOD = '20079' then 'Salaverry'
when A.NRO_LOC_BOD = '20047' then 'Juliaca'
when A.NRO_LOC_BOD = '20066' then 'Plaza Lima Norte'
when A.NRO_LOC_BOD = '20024' then 'Los Olivos'
when A.NRO_LOC_BOD = '20030' then 'Miraflores'
when A.NRO_LOC_BOD = '20062' then 'Arequipa'
when A.NRO_LOC_BOD = '20077' then 'Piura II'
when A.NRO_LOC_BOD = '20064' then 'Piura'
when A.NRO_LOC_BOD = '20086' then 'Pucallpa'
when A.NRO_LOC_BOD = '20023' then 'Primavera'
when A.NRO_LOC_BOD = '20074' then 'San Borja'
when A.NRO_LOC_BOD = '20027' then 'San Isidro'
when A.NRO_LOC_BOD = '20057' then 'San Juan de Lurigancho'
when A.NRO_LOC_BOD = '20058' then 'Atocongo'
when A.NRO_LOC_BOD = '20028' then 'San Miguel'
when A.NRO_LOC_BOD = '20073' then 'Santa Anita'
when A.NRO_LOC_BOD = '20025' then 'Jockey Plaza'
when A.NRO_LOC_BOD = '20040' then 'Trujillo'
when A.NRO_LOC_BOD = '20026' then 'CD Villa el Salvador'
else ''
end as DESC_SUC_STOCK_ACTUAL,
C.nro_loc_bod as SUC_RESERVA,
case
when C.nro_loc_bod = '20021' then 'Chorrillos'
when C.nro_loc_bod = '20024' then 'Los Olivos'
when C.nro_loc_bod = '20030' then 'Miraflores'
when C.nro_loc_bod = '20027' then 'San Isidro'
when C.nro_loc_bod = '20028' then 'San Miguel'
when C.nro_loc_bod = '20025' then 'Jockey Plaza'
when C.nro_loc_bod = '20057' then 'San Juan de Lurigancho'
when C.nro_loc_bod = '20089' then 'Comas'
else ''
end as DESC_SUC_RESERVA,
A.sucursal_desp as SUC_DESPACHO,
case
when A.sucursal_desp = '20095' then 'Puruchuco'
when A.sucursal_desp = '20043' then 'Ripley Callao'
when A.sucursal_desp = '20048' then 'Breña'
when A.sucursal_desp = '20078' then 'Cajamarca'
when A.sucursal_desp = '20049' then 'Cayma'
when A.sucursal_desp = '20071' then 'Jiron Union'
when A.sucursal_desp = '20041' then 'Chiclayo'
when A.sucursal_desp = '20088' then 'Chiclayo II'
when A.sucursal_desp = '20069' then 'Chimbote'
when A.sucursal_desp = '20021' then 'Chorrillos'
when A.sucursal_desp = '20089' then 'Comas'
when A.sucursal_desp = '20072' then 'Huancayo'
when A.sucursal_desp = '20080' then 'Ica'
when A.sucursal_desp = '20056' then 'Iquitos'
when A.sucursal_desp = '20079' then 'Salaverry'
when A.sucursal_desp = '20047' then 'Juliaca'
when A.sucursal_desp = '20066' then 'Plaza Lima Norte'
when A.sucursal_desp = '20024' then 'Los Olivos'
when A.sucursal_desp = '20030' then 'Miraflores'
when A.sucursal_desp = '20062' then 'Arequipa'
when A.sucursal_desp = '20077' then 'Piura II'
when A.sucursal_desp = '20064' then 'Piura'
when A.sucursal_desp = '20086' then 'Pucallpa'
when A.sucursal_desp = '20023' then 'Primavera'
when A.sucursal_desp = '20074' then 'San Borja'
when A.sucursal_desp = '20027' then 'San Isidro'
when A.sucursal_desp = '20057' then 'San Juan de Lurigancho'
when A.sucursal_desp = '20058' then 'Atocongo'
when A.sucursal_desp = '20028' then 'San Miguel'
when A.sucursal_desp = '20073' then 'Santa Anita'
when A.sucursal_desp = '20025' then 'Jockey Plaza'
when A.sucursal_desp = '20040' then 'Trujillo'
when A.sucursal_desp = '20026' then 'CD Villa el Salvador'
else ''
end as DESC_SUC_DESPACHO,
A.codigo_vta as SKU,
tbx.descripcion as Descripcion,
A.cantidad as Unidades,
tbx.cod_depto ||' - '||cA.DESC_DEPTO as Departamento,
tbx.cod_linea ||' - '||cB.DESC_linea as Linea,
tbx.cod_sublinea ||' - '||cC.DESC_sublinea as Sublinea,
tby.cod_DIVISION ||' - '||tby.DESC_DIVISION as Division,
'S2S' AS FLUJO
from bigt_despachos A
left outer join bigt_reservas C
on C.cud = A.cud
left outer join bigt_productos tbx
on A.codigo_vta = tbx.codigo_vta
left outer join bigt_sublinea cC
on tbx.cod_sublinea = cC.cod_sublinea
and tbx.cod_linea = cC.cod_linea
left outer join bigt_lineas cB
on cC.cod_linea = cB.cod_linea
left outer join bigt_deptos cA
on cB.cod_depto = cA.cod_depto
left outer join bigt_division tby
on cA.cod_division = tby.cod_division
left outer join bigt_motivo tbm
on A.estado_despacho = tbm.estado_despacho
and A.cod_motivo = tbm.cod_motivo
left outer join Lgbtck_Mov_Pla_Trf tbp
on A.cud = tbp.Btmpt_Coc_Uni_Dbo_k
left outer join Bigt_Historial tbh
on A.cud = tbh.cud
left outer join Bigt_Estado_Despacho tbe
on A.Estado_Despacho = tbe.Estado_Despacho
where C.Tipo_Trx = 1
And tbh.Fecha_Cambio_Estado = (Select min(Fecha_Cambio_Estado) from Bigt_Historial Where cud = A.Cud)
And tbp.Btmpt_Nro_Suc_Ori = tbh.Nro_Loc_Bod
and A.Estado_Despacho = tbe.Estado_Despacho
and tbp.btmpt_coc_est_trf = 'PE'
and A.jornada_desp in ('RT')
and C.nro_loc_bod in ('20030', '20027', '20025', '20028', '20024','20021','20057','20074','20079')
and C.nro_loc_bod <> A.sucursal_desp
AND (
        (A.Estado_Despacho = '0'
         AND (A.cod_motivo = '42' OR A.cod_motivo IS NULL))
        OR (A.Estado_Despacho = '1'
            AND A.cod_motivo IS NULL)
        OR (A.Estado_Despacho = 'A'
            AND A.cod_motivo = '47')
    )

UNION ALL

select distinct
A.cud AS cud,
C.cod_motivo,
A.FECHA_VTA as FECHA_VENTA,
C.HORA_INGRESO as HORA_FECHA_VTA,
tbp.btmpt_fch_pla_sug,
CASE
    WHEN tbp.btmpt_fch_pla_sug IS NULL THEN ''
    WHEN TRUNC(tbp.btmpt_fch_pla_sug) <  TRUNC(SYSDATE) THEN 'ANTIGÜEDAD'
    WHEN TRUNC(tbp.btmpt_fch_pla_sug) =  TRUNC(SYSDATE) THEN 'HOY'
    ELSE 'FUTURO'
END AS ATG,
A.fecha_desp as Fecha_despacho,
case
when A.Estado_Despacho = '0' then 'RECIEN INGRESADO'
when A.Estado_Despacho = '2' then 'EN TRANSITO'
when A.Estado_Despacho = 'P' then 'PENDIENTE NC'
when A.Estado_Despacho = '3' then 'ENTREGADO CONFORME'
when A.Estado_Despacho = '1' then 'PENDIENTE DE CARGA'
when A.Estado_Despacho = '9' then 'NOTA DE CRÉDITO'
when A.Estado_Despacho = '4' then 'DEVUELTOS'
when A.Estado_Despacho = 'D' then 'RECEP. EN BODEGA'
when A.Estado_Despacho = 'A' then 'ASIGNA GUIA DESPACHO'
when A.Estado_Despacho = 'E' then 'RECHAZADO EN BODEGA'
when A.Estado_Despacho = 'C' then 'TRANSFERENCIA'
else ''
end as ESTADO,
A.COD_MOTIVO as MOTIVO,
case
when A.COD_MOTIVO = '21' then 'Transferencia'
when A.COD_MOTIVO = '25' then 'RFTDA'
when A.COD_MOTIVO = '27' then 'CIERRE DE CARGA TIENDA'
when A.COD_MOTIVO = '26' then 'CIERRE DE CARGA CD'
else ''
end as DESC_MOTIVO,
A.NRO_LOC_BOD as SUC_STOCK_ACTUAL,
case
when A.NRO_LOC_BOD = '20095' then 'Puruchuco'
when A.NRO_LOC_BOD = '20043' then 'Ripley Callao'
when A.NRO_LOC_BOD = '20048' then 'Breña'
when A.NRO_LOC_BOD = '20078' then 'Cajamarca'
when A.NRO_LOC_BOD = '20049' then 'Cayma'
when A.NRO_LOC_BOD = '20071' then 'Jiron Union'
when A.NRO_LOC_BOD = '20041' then 'Chiclayo'
when A.NRO_LOC_BOD = '20088' then 'Chiclayo II'
when A.NRO_LOC_BOD = '20069' then 'Chimbote'
when A.NRO_LOC_BOD = '20021' then 'Chorrillos'
when A.NRO_LOC_BOD = '20089' then 'Comas'
when A.NRO_LOC_BOD = '20072' then 'Huancayo'
when A.NRO_LOC_BOD = '20080' then 'Ica'
when A.NRO_LOC_BOD = '20056' then 'Iquitos'
when A.NRO_LOC_BOD = '20079' then 'Salaverry'
when A.NRO_LOC_BOD = '20047' then 'Juliaca'
when A.NRO_LOC_BOD = '20066' then 'Plaza Lima Norte'
when A.NRO_LOC_BOD = '20024' then 'Los Olivos'
when A.NRO_LOC_BOD = '20030' then 'Miraflores'
when A.NRO_LOC_BOD = '20062' then 'Arequipa'
when A.NRO_LOC_BOD = '20077' then 'Piura II'
when A.NRO_LOC_BOD = '20064' then 'Piura'
when A.NRO_LOC_BOD = '20086' then 'Pucallpa'
when A.NRO_LOC_BOD = '20023' then 'Primavera'
when A.NRO_LOC_BOD = '20074' then 'San Borja'
when A.NRO_LOC_BOD = '20027' then 'San Isidro'
when A.NRO_LOC_BOD = '20057' then 'San Juan de Lurigancho'
when A.NRO_LOC_BOD = '20058' then 'Atocongo'
when A.NRO_LOC_BOD = '20028' then 'San Miguel'
when A.NRO_LOC_BOD = '20073' then 'Santa Anita'
when A.NRO_LOC_BOD = '20025' then 'Jockey Plaza'
when A.NRO_LOC_BOD = '20040' then 'Trujillo'
when A.NRO_LOC_BOD = '20026' then 'CD Villa el Salvador'
else ''
end as DESC_SUC_STOCK_ACTUAL,
C.nro_loc_bod as SUC_RESERVA,
case
when C.nro_loc_bod = '20021' then 'Chorrillos'
when C.nro_loc_bod = '20024' then 'Los Olivos'
when C.nro_loc_bod = '20030' then 'Miraflores'
when C.nro_loc_bod = '20027' then 'San Isidro'
when C.nro_loc_bod = '20028' then 'San Miguel'
when C.nro_loc_bod = '20025' then 'Jockey Plaza'
when C.nro_loc_bod = '20057' then 'San Juan de Lurigancho'
when C.nro_loc_bod = '20089' then 'Comas'
when C.nro_loc_bod = '20040' then 'Trujillo'
when C.nro_loc_bod = '20072' then 'Huancayo'
when C.nro_loc_bod = '20069' then 'Chimbote'
when C.nro_loc_bod = '20088' then 'Chiclayo II'
when C.nro_loc_bod = '20062' then 'Arequipa'
when C.nro_loc_bod = '20077' then 'Piura II'
when C.nro_loc_bod = '20080' then 'Ica'
else ''
end as DESC_SUC_RESERVA,
A.sucursal_desp as SUC_DESPACHO,
case
when A.sucursal_desp = '1140' then 'SFS Trujillo'
when A.sucursal_desp = '4041' then 'Urbano SFS L.O'
when A.sucursal_desp = '1125' then 'SFS Jockey Plaza II'
when A.sucursal_desp = '1017' then 'SFS San Isidro'
when A.sucursal_desp = '1128' then 'SFS San Miguel II'
when A.sucursal_desp = '1024' then 'SFS Los Olivos'
when A.sucursal_desp = '4045' then 'Urbano SFS S.J.L'
when A.sucursal_desp = '1189' then 'SFS Comas'
when A.sucursal_desp = '1121' then 'SFS Chorrillos'
when A.sucursal_desp = '1157' then 'SFS San Juan de Luri'
when A.sucursal_desp = '1177' then 'SFS Piura II'
when A.sucursal_desp = '1030' then 'SFS Miraflores'
when A.sucursal_desp = '4046' then 'Urbano SFS Chorrillo'
when A.sucursal_desp = '4048' then 'Urbano SFS Jockey P.'
when A.sucursal_desp = '1180' then 'SFS Ica'
when A.sucursal_desp = '1188' then 'SFS Chiclayo II'
when A.sucursal_desp = '4047' then 'Urbano SFS Miraflore'
when A.sucursal_desp = '1162' then 'SFS Arequipa'
when A.sucursal_desp = '4043' then 'Urbano SFS S.I'
when A.sucursal_desp = '1172' then 'SFS Huancayo'
when A.sucursal_desp = '4044' then 'Urbano SFS Comas'
when A.sucursal_desp = '1169' then 'SFS Chimbote'
else ''
end as DESC_SUC_DESPACHO,
A.codigo_vta as SKU,
tbx.descripcion as Descripcion,
A.cantidad as Unidades,
tbx.cod_depto ||' - '||cA.DESC_DEPTO as Departamento,
tbx.cod_linea ||' - '||cB.DESC_linea as Linea,
tbx.cod_sublinea ||' - '||cC.DESC_sublinea as Sublinea,
tby.cod_DIVISION ||' - '||tby.DESC_DIVISION as Division,
'SFS' AS FLUJO
from bigt_despachos A
left outer join bigt_reservas C
on C.cud = A.cud
left outer join bigt_productos tbx
on A.codigo_vta = tbx.codigo_vta
left outer join bigt_sublinea cC
on tbx.cod_sublinea = cC.cod_sublinea
and tbx.cod_linea = cC.cod_linea
left outer join bigt_lineas cB
on cC.cod_linea = cB.cod_linea
left outer join bigt_deptos cA
on cB.cod_depto = cA.cod_depto
left outer join bigt_division tby
on cA.cod_division = tby.cod_division
left outer join bigt_motivo tbm
on A.estado_despacho = tbm.estado_despacho
and A.cod_motivo = tbm.cod_motivo
left outer join Lgbtck_Mov_Pla_Trf tbp
on A.cud = tbp.Btmpt_Coc_Uni_Dbo_k
left outer join Bigt_Historial tbh
on A.cud = tbh.cud
left outer join Bigt_Estado_Despacho tbe
on A.Estado_Despacho = tbe.Estado_Despacho
where C.Tipo_Trx = 1
And tbh.Fecha_Cambio_Estado = (Select min(Fecha_Cambio_Estado) from Bigt_Historial Where cud = A.Cud)
And tbp.Btmpt_Nro_Suc_Ori = tbh.Nro_Loc_Bod
and A.Estado_Despacho = tbe.Estado_Despacho
and tbp.btmpt_coc_est_trf = 'PE'
and A.sucursal_desp in ('1140','1177','1157','1030','1128','1017','1027','1125','1162','1189','1121','1188','1024','1085','1086','1172','1180','1169','1050','1051','1947','1964','1972','1978','4041','4042','4043','4044','4045','4046','4047','4048')
and A.estado_despacho <> 'P'
and A.estado_despacho <> '9'
and A.estado_despacho <> 'J'
and A.estado_despacho <> '3'
and A.estado_despacho <> '2'

UNION ALL

select distinct
C.cud AS cud,
C.cod_motivo,
TRUNC(C.HORA_INGRESO) AS Fecha_Venta,
C.HORA_INGRESO as HORA_FECHA_VTA,
tbp.btmpt_fch_pla_sug,
CASE
    WHEN tbp.btmpt_fch_pla_sug IS NULL THEN ''
    WHEN TRUNC(tbp.btmpt_fch_pla_sug) <  TRUNC(SYSDATE) THEN 'ANTIGÜEDAD'
    WHEN TRUNC(tbp.btmpt_fch_pla_sug) =  TRUNC(SYSDATE) THEN 'HOY'
    ELSE 'FUTURO'
END AS ATG,
C.fecha_desp as Fecha_despacho,
A.Estado_Despacho as ESTADO,
A.COD_MOTIVO as MOTIVO,
'' as DESC_MOTIVO,
C.NRO_LOC_BOD as SUC_STOCK_ACTUAL,
case
when C.NRO_LOC_BOD = '20095' then 'Puruchuco'
when C.NRO_LOC_BOD = '20043' then 'Ripley Callao'
when C.NRO_LOC_BOD = '20048' then 'Breña'
when C.NRO_LOC_BOD = '20078' then 'Cajamarca'
when C.NRO_LOC_BOD = '20049' then 'Cayma'
when C.NRO_LOC_BOD = '20071' then 'Jiron Union'
when C.NRO_LOC_BOD = '20041' then 'Chiclayo'
when C.NRO_LOC_BOD = '20088' then 'Chiclayo II'
when C.NRO_LOC_BOD = '20069' then 'Chimbote'
when C.NRO_LOC_BOD = '20021' then 'Chorrillos'
when C.NRO_LOC_BOD = '20089' then 'Comas'
when C.NRO_LOC_BOD = '20072' then 'Huancayo'
when C.NRO_LOC_BOD = '20080' then 'Ica'
when C.NRO_LOC_BOD = '20056' then 'Iquitos'
when C.NRO_LOC_BOD = '20079' then 'Salaverry'
when C.NRO_LOC_BOD = '20047' then 'Juliaca'
when C.NRO_LOC_BOD = '20066' then 'Plaza Lima Norte'
when C.NRO_LOC_BOD = '20024' then 'Los Olivos'
when C.NRO_LOC_BOD = '20030' then 'Miraflores'
when C.NRO_LOC_BOD = '20062' then 'Arequipa'
when C.NRO_LOC_BOD = '20077' then 'Piura II'
when C.NRO_LOC_BOD = '20064' then 'Piura'
when C.NRO_LOC_BOD = '20086' then 'Pucallpa'
when C.NRO_LOC_BOD = '20023' then 'Primavera'
when C.NRO_LOC_BOD = '20074' then 'San Borja'
when C.NRO_LOC_BOD = '20027' then 'San Isidro'
when C.NRO_LOC_BOD = '20057' then 'San Juan de Lurigancho'
when C.NRO_LOC_BOD = '20058' then 'Atocongo'
when C.NRO_LOC_BOD = '20028' then 'San Miguel'
when C.NRO_LOC_BOD = '20073' then 'Santa Anita'
when C.NRO_LOC_BOD = '20025' then 'Jockey Plaza'
when C.NRO_LOC_BOD = '20040' then 'Trujillo'
when C.NRO_LOC_BOD = '20026' then 'CD Villa el Salvador'
else ''
end as DESC_SUC_STOCK_ACTUAL,
C.nro_loc_bod as SUC_RESERVA,
case
when C.NRO_LOC_BOD = '20095' then 'Puruchuco'
when C.NRO_LOC_BOD = '20043' then 'Ripley Callao'
when C.NRO_LOC_BOD = '20048' then 'Breña'
when C.NRO_LOC_BOD = '20078' then 'Cajamarca'
when C.NRO_LOC_BOD = '20049' then 'Cayma'
when C.NRO_LOC_BOD = '20071' then 'Jiron Union'
when C.NRO_LOC_BOD = '20041' then 'Chiclayo'
when C.NRO_LOC_BOD = '20088' then 'Chiclayo II'
when C.NRO_LOC_BOD = '20069' then 'Chimbote'
when C.NRO_LOC_BOD = '20021' then 'Chorrillos'
when C.NRO_LOC_BOD = '20089' then 'Comas'
when C.NRO_LOC_BOD = '20072' then 'Huancayo'
when C.NRO_LOC_BOD = '20080' then 'Ica'
when C.NRO_LOC_BOD = '20056' then 'Iquitos'
when C.NRO_LOC_BOD = '20079' then 'Salaverry'
when C.NRO_LOC_BOD = '20047' then 'Juliaca'
when C.NRO_LOC_BOD = '20066' then 'Plaza Lima Norte'
when C.NRO_LOC_BOD = '20024' then 'Los Olivos'
when C.NRO_LOC_BOD = '20030' then 'Miraflores'
when C.NRO_LOC_BOD = '20062' then 'Arequipa'
when C.NRO_LOC_BOD = '20077' then 'Piura II'
when C.NRO_LOC_BOD = '20064' then 'Piura'
when C.NRO_LOC_BOD = '20086' then 'Pucallpa'
when C.NRO_LOC_BOD = '20023' then 'Primavera'
when C.NRO_LOC_BOD = '20074' then 'San Borja'
when C.NRO_LOC_BOD = '20027' then 'San Isidro'
when C.NRO_LOC_BOD = '20057' then 'San Juan de Lurigancho'
when C.NRO_LOC_BOD = '20058' then 'Atocongo'
when C.NRO_LOC_BOD = '20028' then 'San Miguel'
when C.NRO_LOC_BOD = '20073' then 'Santa Anita'
when C.NRO_LOC_BOD = '20025' then 'Jockey Plaza'
when C.NRO_LOC_BOD = '20040' then 'Trujillo'
when C.NRO_LOC_BOD = '20026' then 'CD Villa el Salvador'
else ''
end as DESC_SUC_RESERVA,
C.sucursal_desp as SUC_DESPACHO,
case
when C.sucursal_desp = '20095' then 'Puruchuco'
when C.sucursal_desp = '20043' then 'Ripley Callao'
when C.sucursal_desp = '20048' then 'Breña'
when C.sucursal_desp = '20078' then 'Cajamarca'
when C.sucursal_desp = '20049' then 'Cayma'
when C.sucursal_desp = '20071' then 'Jiron Union'
when C.sucursal_desp = '20041' then 'Chiclayo'
when C.sucursal_desp = '20088' then 'Chiclayo II'
when C.sucursal_desp = '20069' then 'Chimbote'
when C.sucursal_desp = '20021' then 'Chorrillos'
when C.sucursal_desp = '20089' then 'Comas'
when C.sucursal_desp = '20072' then 'Huancayo'
when C.sucursal_desp = '20080' then 'Ica'
when C.sucursal_desp = '20056' then 'Iquitos'
when C.sucursal_desp = '20079' then 'Salaverry'
when C.sucursal_desp = '20047' then 'Juliaca'
when C.sucursal_desp = '20066' then 'Plaza Lima Norte'
when C.sucursal_desp = '20024' then 'Los Olivos'
when C.sucursal_desp = '20030' then 'Miraflores'
when C.sucursal_desp = '20062' then 'Arequipa'
when C.sucursal_desp = '20077' then 'Piura II'
when C.sucursal_desp = '20064' then 'Piura'
when C.sucursal_desp = '20086' then 'Pucallpa'
when C.sucursal_desp = '20023' then 'Primavera'
when C.sucursal_desp = '20074' then 'San Borja'
when C.sucursal_desp = '20027' then 'San Isidro'
when C.sucursal_desp = '20057' then 'San Juan de Lurigancho'
when C.sucursal_desp = '20058' then 'Atocongo'
when C.sucursal_desp = '20028' then 'San Miguel'
when C.sucursal_desp = '20073' then 'Santa Anita'
when C.sucursal_desp = '20025' then 'Jockey Plaza'
when C.sucursal_desp = '20040' then 'Trujillo'
when C.sucursal_desp = '20026' then 'CD Villa el Salvador'
else ''
end as DESC_SUC_DESPACHO,
C.codigo_vta as SKU,
tbpp.descripcion as Descripcion,
C.cantidad as Unidades,
tbpp.cod_depto ||' - '||cA.DESC_DEPTO as Departamento,
tbpp.cod_linea ||' - '||cB.DESC_linea as Linea,
tbpp.cod_sublinea ||' - '||cC.DESC_sublinea as Sublinea,
tbpp.cod_DIVISION ||' - '||tby.DESC_DIVISION as Division,
'FASE 01' AS FLUJO
from bigt_reservas C
left outer join bigt_despachos A
on A.cud = C.cud
left outer join bigt_productos tbpp
on C.codigo_vta = tbpp.codigo_vta
left outer join bigt_sublinea cC
on tbpp.cod_sublinea = cC.cod_sublinea
and tbpp.cod_linea = cC.cod_linea
left outer join bigt_lineas cB
on cC.cod_linea = cB.cod_linea
left outer join bigt_deptos cA
on cB.cod_depto = cA.cod_depto
left outer join bigt_division tby
on cA.cod_division = tby.cod_division
left outer join bigt_motivo tbx
on A.estado_despacho = tbx.estado_despacho
and A.cod_motivo = tbx.cod_motivo
left outer join Bigt_Historial tbh
on A.cud = tbh.cud
left outer join Bigt_Estado_Despacho tbe
on A.Estado_Despacho = tbe.Estado_Despacho
left outer join Lgbtck_Mov_Pla_Trf tbp
on C.cud = tbp.Btmpt_Coc_Uni_Dbo_k
where C.TIPO_VTA = '3'
and C.jornada_desp in ('RT')
and C.nro_loc_bod = C.sucursal_desp
and C.COD_MOTIVO = 'R1'
and tbp.btmpt_coc_est_trf = 'PE'

)
WHERE FECHA_VENTA BETWEEN :f_ini AND :f_fin
"""


# ======================= UTILIDADES =======================
def pedir_fecha(texto, default=None):
    while True:
        v = input(texto).strip()
        if not v and default:
            return default
        try:
            return dt.datetime.strptime(v, "%d/%m/%Y")
        except ValueError:
            print("   Formato inválido. Usa dd/mm/aaaa (ej: 01/11/2026)")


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


def consultar(f_ini, f_fin):
    import oracledb
    tns = buscar_tns_dir()
    # 1) modo thick: necesita un Oracle Client de 64 bits (Instant Client 19.x).
    #    Se busca en: ORACLE_CLIENT_DIR, carpetas instantclient* junto al script, C:\oracle, C:\, Descargas, y el cliente instalado.
    import glob
    cands = []
    if ORACLE_CLIENT_DIR:
        cands.append(ORACLE_CLIENT_DIR)
    for base in (CARPETA, r"C:\oracle", "C:\\", r"C:\Program Files", os.path.join(os.path.expanduser("~"), "Downloads")):
        cands += glob.glob(os.path.join(base, "instantclient*"))
        cands += glob.glob(os.path.join(base, "*", "instantclient*"))
    if tns:
        cands.append(os.path.normpath(os.path.join(tns, "..", "..", "bin")))
    ok_thick = False
    for lib in cands:
        if not os.path.exists(os.path.join(lib, "oci.dll")):
            continue
        try:
            oracledb.init_oracle_client(lib_dir=lib, config_dir=tns)
            ok_thick = True
            print(f"Cliente Oracle: {lib}")
            break
        except Exception as e:
            print(f"(No sirve {lib}: {str(e)[:110]})")
    if not ok_thick:
        print("(Sin cliente Oracle de 64 bits -> modo thin; esta base es 11g y thin NO la soporta. "
              "Instala Instant Client 19 de 64 bits y descomprímelo junto a este script.)")
    modo = "thin" if oracledb.is_thin_mode() else "thick"
    print(f"Conectando a {DB_DSN} como {DB_USER} (modo {modo})...")
    intentos = [DB_DSN] + [d for d in DSN_ALTERNATIVOS if d != DB_DSN]
    conn, ultimo_error = None, None
    for dsn in intentos:
        kw = {}
        if modo == "thin" and "/" not in dsn:   # alias TNS en thin: necesita la carpeta de tnsnames.ora
            if not tns:
                continue
            kw["config_dir"] = tns
        try:
            print(f"Probando {dsn} ...")
            conn = oracledb.connect(user=DB_USER, password=DB_PASS, dsn=dsn, **kw)
            print("Conectado.")
            break
        except Exception as e:
            ultimo_error = e
            print(f"   falló: {str(e)[:150]}")
    if conn is None:
        raise RuntimeError(f"No pude conectar a la base. Último error: {ultimo_error}")
    with conn:
        cur = conn.cursor()
        cur.arraysize = 5000
        print("Ejecutando query (S2S + SFS + FASE 01)...")
        cur.execute(SQL, f_ini=f_ini, f_fin=f_fin)
        filas = cur.fetchall()
    out = []
    for f in filas:
        f = list(f)
        for i in COLS_NUMERICAS:
            f[i] = a_numero(f[i])
        out.append(tuple(f))
    return out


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


def consultar_jdbc(f_ini, f_fin):
    """Conexión vía JDBC thin (Java): funciona con Oracle 11g sin instalar cliente Oracle."""
    try:
        import jpype
        import jaydebeapi
    except ImportError:
        raise RuntimeError("faltan módulos. Ejecuta: py -m pip install jaydebeapi JPype1 pywin32 oracledb")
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
            jpype.startJVM(jvm, *args, "--enable-native-access=ALL-UNNAMED", "-Duser.language=es", "-Duser.timezone=America/Lima", classpath=[jar])
        except Exception:
            jpype.startJVM(jvm, *args, "-Duser.language=es", "-Duser.timezone=America/Lima", classpath=[jar])
    url = f"jdbc:oracle:thin:@{DB_DSN}" if "/" not in DB_DSN else f"jdbc:oracle:thin:@//{DB_DSN}"
    print(f"Conectando por JDBC a {DB_DSN} como {DB_USER}...")
    conn = jaydebeapi.connect(
        "oracle.jdbc.OracleDriver",
        url,
        {"user": DB_USER, "password": DB_PASS, "defaultRowPrefetch": "5000"},
        jar
    )
    try:
        sql = SQL.replace(
            ":f_ini AND :f_fin",
            f"TO_DATE('{f_ini:%d/%m/%Y}','DD/MM/YYYY') AND TO_DATE('{f_fin:%d/%m/%Y}','DD/MM/YYYY')"
        )
        cur = conn.cursor()
        print("Ejecutando query (S2S + SFS + FASE 01)...")
        cur.execute(sql)
        filas = cur.fetchall()
    finally:
        conn.close()
    out = []
    for f in filas:
        f = [_a_fecha(_nativo(v)) for v in f]
        if AJUSTE_HORA_FECHA_VTA and isinstance(f[3], dt.datetime):
            f[3] = f[3] + dt.timedelta(hours=AJUSTE_HORA_FECHA_VTA)
        for i in COLS_NUMERICAS:
            v = f[i]
            if v is not None and not isinstance(v, (int, float, str)):
                v = float(v)                      # Decimal / BigDecimal
            f[i] = a_numero(v)
        out.append(tuple(f))
    return out


def leer_export(ruta):
    """Lee un .xlsx exportado desde PL/SQL Developer (usando Excel, sin librerías extra)."""
    import win32com.client as win32
    ruta = os.path.abspath(ruta.strip().strip('"'))
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    try:
        wb = xl.Workbooks.Open(ruta, ReadOnly=True)
        vals = wb.Worksheets(1).UsedRange.Value
        wb.Close(False)
    finally:
        xl.Quit()
    filas = []
    for r in vals[1:]:                      # salta encabezado
        r = list(r)[:24]
        if all(v is None for v in r):
            continue
        for i in COLS_NUMERICAS:
            r[i] = a_numero(r[i])
        filas.append(tuple(r))
    return filas


def actualizar_excel(filas, salida):
    import win32com.client as win32
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    try:
        wb = xl.Workbooks.Open(PLANTILLA)
        ws = wb.Worksheets(HOJA_DATOS)

        ultima_old = ws.Cells(ws.Rows.Count, 1).End(-4162).Row   # xlUp
        ultima_new = len(filas) + 1
        hasta = max(ultima_old, ultima_new)

        tenia_filtro = bool(ws.AutoFilterMode)
        if tenia_filtro:
            ws.AutoFilterMode = False

        # 1) limpiar solo contenido (el formato se queda)
        ws.Range(f"A2:{COL_DATOS_FIN}{hasta}").ClearContents()
        if hasta > ultima_new:
            ws.Range(f"{COL_FORM_INI}{ultima_new + 1}:{COL_FORM_FIN}{hasta}").ClearContents()

        # 2) si hay más filas que antes, copiar formato de la fila 2
        if ultima_new > ultima_old:
            ws.Range(f"A2:{COL_FORM_FIN}2").Copy()
            ws.Range(f"A{ultima_old + 1}:{COL_FORM_FIN}{ultima_new}").PasteSpecial(-4122)  # solo formatos
            xl.CutCopyMode = False

        # 3) pegar datos
        ws.Range(f"A2:{COL_DATOS_FIN}{ultima_new}").Value = tuple(filas)

        # 4) extender fórmulas Y:AC
        if ultima_new > 2:
            ws.Range(f"{COL_FORM_INI}2:{COL_FORM_FIN}2").AutoFill(
                ws.Range(f"{COL_FORM_INI}2:{COL_FORM_FIN}{ultima_new}"), 0)
        xl.Calculation = -4105  # automático
        xl.CalculateFull()

        if tenia_filtro:
            ws.Range(f"A1:{COL_FORM_FIN}{ultima_new}").AutoFilter()

        # 5) diagnóstico de fórmulas con error (#N/A) en Y:AC
        from collections import Counter
        vals = ws.Range(f"{COL_FORM_INI}2:{COL_FORM_FIN}{ultima_new}").Value
        nombres = ["Y CONCATENAR", "Z STATUS", "AA SUC STOCK ACTUAL", "AB ZONA", "AC TIPO"]
        claves = ws.Range(f"K2:K{ultima_new}").Value
        es_err = lambda v: isinstance(v, int) and v < -2146826000
        for j, nom in enumerate(nombres):
            malos = [i for i, fila in enumerate(vals) if es_err(fila[j])]
            if not malos:
                continue
            print(f"⚠ {nom}: {len(malos)} filas con #N/A")
            if j == 1:      # STATUS busca la clave de la columna Y
                top = Counter(vals[i][0] for i in malos).most_common(8)
                print("   claves (col Y) que no están en la hoja STATUS:")
            else:           # sucursales: busca K
                top = Counter(claves[i][0] for i in malos).most_common(8)
                print("   valores de col K que no están en la hoja de sucursales:")
            for k, c in top:
                print(f"     {k!r}  x{c}")

        # 6) las dinámicas NO se tocan: se actualizan a mano en Excel
        print(f"\nDatos pegados en '{HOJA_DATOS.strip()}': filas 2 a {ultima_new}.")
        print(f"Para las dinámicas: Analizar > Cambiar origen de datos > '{HOJA_DATOS}'!A1:AC{ultima_new}  y luego Actualizar todo.")

        wb.SaveAs(salida, 51)  # xlsx
        wb.Close(False)
    finally:
        xl.Quit()


def main():
    print("=" * 60)
    print(" ACTUALIZAR PENDIENTES FLUJOS OMNI")
    print("=" * 60)
    if not os.path.exists(PLANTILLA):
        sys.exit(f"No encuentro la plantilla:\n  {PLANTILLA}\nPonla en la carpeta PLANTILLAS.")

    hoy = dt.datetime.combine(dt.date.today(), dt.time())
    f_ini = pedir_fecha("Fecha de venta DESDE (dd/mm/aaaa): ")
    f_fin = pedir_fecha("Fecha de venta HASTA (dd/mm/aaaa, Enter = hoy): ", default=hoy)
    if f_fin < f_ini:
        sys.exit("La fecha HASTA no puede ser menor que DESDE.")

    try:
        filas = consultar_jdbc(f_ini, f_fin)
    except Exception as e1:
        print(f"\nJDBC no funcionó: {e1}\nProbando conexión directa Oracle...")
        try:
            filas = consultar(f_ini, f_fin)
        except Exception as e2:
            print(f"\nConexión directa tampoco: {str(e2)[:200]}")
            print("\nPlan B: ejecuta la query en PL/SQL Developer / VS Code y exporta el resultado a Excel (.xlsx).")
            ruta = input("Ruta del .xlsx exportado (arrástralo aquí y Enter): ").strip().strip('"')
            if not ruta.lower().endswith(".xlsx") or not os.path.isfile(ruta):
                sys.exit("No se indicó un archivo .xlsx válido. No se generó nada.")
            filas = leer_export(ruta)
    print(f"Filas obtenidas: {len(filas)}")

    # Quitar duplicados por CUD (igual que tu método manual: ordenar A-Z y borrar los repetidos, dejando el primero)
    filas.sort(key=lambda r: str(r[0] or ""))          # orden estable por CUD (col A)
    unicas, anterior = [], None
    for r in filas:
        if r[0] != anterior:
            unicas.append(r)
        anterior = r[0]
    print(f"Duplicados eliminados: {len(filas) - len(unicas)}  ->  filas finales: {len(unicas)}")
    filas = unicas
    if not filas:
        sys.exit("La query no devolvió filas para ese rango. No se generó archivo.")

    salida = os.path.join(DESCARGAS, f"PENDIENTES_FLUJOS_OMNI_{dt.datetime.now():%d%m%Y_%H%M}.xlsx")
    print("Pegando datos en el Excel...")
    actualizar_excel(filas, salida)
    print(f"\n✔ Listo: {salida}")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"\n✖ Error: {e}")
        sys.exit(1)
