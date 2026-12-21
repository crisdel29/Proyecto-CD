import os
import re
import sys
import glob
import datetime as dt

# ======================= CONFIGURACIÓN =======================
DB_USER = "odbms_adm"
DB_PASS = "odbms_paso"
DB_DSN = "TDAX3P"
TNS_ADMIN_DIR = None                   # carpeta con tnsnames.ora (si no la detecta sola)

CARPETA = os.path.dirname(os.path.abspath(__file__))
RAIZ = os.path.dirname(CARPETA)
DESCARGAS = os.path.join(RAIZ, "DESCARGAS")

# ======================= CONSULTAS =======================
SQL_S2S = r"""
select distinct
A.cud AS CUD,
tbb.carton_nbr as CARTON,
A.FECHA_VTA as FECHA_VENTA,
C.HORA_INGRESO as HORA_FECHA_VTA,
TO_CHAR(A.FECHA_DESP, 'FMMon', 'NLS_DATE_LANGUAGE=SPANISH') AS MES_DESPACHO,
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
when A.COD_MOTIVO = '30' then 'Ubicado'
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
case
when A.sucursal_desp = '20095' then 'LIMA'
when A.sucursal_desp = '20028' then 'LIMA'
when A.sucursal_desp = '20073' then 'LIMA'
when A.sucursal_desp = '20030' then 'LIMA'
when A.sucursal_desp = '20048' then 'LIMA'
when A.sucursal_desp = '20027' then 'LIMA'
when A.sucursal_desp = '20023' then 'LIMA'
when A.sucursal_desp = '20074' then 'LIMA'
when A.sucursal_desp = '20057' then 'LIMA'
when A.sucursal_desp = '20024' then 'LIMA'
when A.sucursal_desp = '20066' then 'LIMA'
when A.sucursal_desp = '20058' then 'LIMA'
when A.sucursal_desp = '20079' then 'LIMA'
when A.sucursal_desp = '20025' then 'LIMA'
when A.sucursal_desp = '20021' then 'LIMA'
when A.sucursal_desp = '20089' then 'LIMA'
when A.sucursal_desp = '20043' then 'LIMA'
when A.sucursal_desp = '20057' then 'LIMA'
when A.sucursal_desp = '20056' then 'PROVINCIA'
when A.sucursal_desp = '20049' then 'PROVINCIA'
when A.sucursal_desp = '20040' then 'PROVINCIA'
when A.sucursal_desp = '20072' then 'PROVINCIA'
when A.sucursal_desp = '20080' then 'PROVINCIA'
when A.sucursal_desp = '20088' then 'PROVINCIA'
when A.sucursal_desp = '20041' then 'PROVINCIA'
when A.sucursal_desp = '20062' then 'PROVINCIA'
when A.sucursal_desp = '20077' then 'PROVINCIA'
when A.sucursal_desp = '20086' then 'PROVINCIA'
when A.sucursal_desp = '20069' then 'PROVINCIA'
when A.sucursal_desp = '20047' then 'PROVINCIA'
when A.sucursal_desp = '20078' then 'PROVINCIA'
Else ''
END AS ZONA,
C.nro_dcto AS OC,
A.codigo_vta as SKU,
tbx.descripcion as Descripcion,
A.cantidad as Unidades,
tbx.cod_depto ||' - '||cA.DESC_DEPTO as Departamento,
tbx.cod_linea ||' - '||cB.DESC_linea as Linea,
tbx.cod_sublinea ||' - '||cC.DESC_sublinea as Sublinea,
tby.cod_DIVISION ||' - '||tby.DESC_DIVISION as Division,
 (SELECT MAX(H.FECHA_CAMBIO_ESTADO)
     FROM BIGT_HISTORIAL H
     WHERE H.CUD = A.CUD
    ) AS FECHA_ULTIMA_MODIFICACION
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
left outer join carton_dtl tbb
ON A.BTDES_COC_REC_DBO = TBB.BATCH_NBR
LEFT OUTER JOIN BIGT_HISTORIAL H
    ON A.CUD = H.CUD
where A.fecha_desp >= TO_DATE('__F_INI__','DD/MM/YYYY') AND A.fecha_desp < TO_DATE('__F_FIN__','DD/MM/YYYY')
and A.jornada_desp in ('RT')
and C.nro_loc_bod in ('20030', '20027', '20025', '20028', '20024','20021','20057','20074','20079')
and C.nro_loc_bod <> A.sucursal_desp
and A.Estado_Despacho NOT IN ('3', '9', 'P')
"""

SQL_SFS = r"""
select distinct
A.cud AS cud,
C.nro_dcto AS OC,
A.FECHA_VTA as FECHA_VENTA,
C.HORA_INGRESO as HORA_FECHA_VTA,
TO_CHAR(A.FECHA_DESP, 'FMMon', 'NLS_DATE_LANGUAGE=SPANISH') AS MES_DESPACHO,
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
A.cod_motivo||' - '||tbx.Descripcion_Motivo as MOTIVO,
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
when A.sucursal_desp = '1140' then 'TRUJILLO'
when A.sucursal_desp = '1085' then 'TRUJILLO'
when A.sucursal_desp = '1086' then 'TRUJILLO'
when A.sucursal_desp = '1177' then 'PIURA'
when A.sucursal_desp = '1162' then 'AREQUIPA'
when A.sucursal_desp = '1188' then 'CHICLAYO'
when A.sucursal_desp = '1180' then 'ICA'
when A.sucursal_desp = '1169' then 'CHIMBOTE'
when A.sucursal_desp = '1172' then 'HUANCAYO'
when A.sucursal_desp = '1128' then 'SAN MIGUEL'
when A.sucursal_desp = '4042' then 'SAN MIGUEL'
when A.sucursal_desp = '1027' then 'SAN ISIDRO'
when A.sucursal_desp = '1050' then 'SAN ISIDRO'
when A.sucursal_desp = '1051' then 'SAN ISIDRO'
when A.sucursal_desp = '4043' then 'SAN ISIDRO'
when A.sucursal_desp = '1189' then 'COMAS'
when A.sucursal_desp = '4044' then 'COMAS'
when A.sucursal_desp = '1121' then 'CHORRILLOS'
when A.sucursal_desp = '4046' then 'CHORRILLOS'
when A.sucursal_desp = '1030' then 'MIRAFLORES'
when A.sucursal_desp = '4047' then 'MIRAFLORES'
when A.sucursal_desp = '1017' then 'SAN ISIDRO'
when A.sucursal_desp = '1125' then 'JOCKEY PLAZA'
when A.sucursal_desp = '4048' then 'JOCKEY PLAZA'
when A.sucursal_desp = '1024' then 'LOS OLIVOS'
when A.sucursal_desp = '4041' then 'LOS OLIVOS'
when A.sucursal_desp = '1157' then 'SAN JUAN DE LURIGANCHO'
when A.sucursal_desp = '4045' then 'SAN JUAN DE LURIGANCHO'
when A.sucursal_desp = '1130' then 'MIRAFLORES'
Else ''
END AS SUC_RESERVA,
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
case
when A.sucursal_desp = '1140' then 'PROVINCIA'
when A.sucursal_desp = '1085' then 'PROVINCIA'
when A.sucursal_desp = '1086' then 'PROVINCIA'
when A.sucursal_desp = '1177' then 'PROVINCIA'
when A.sucursal_desp = '1162' then 'PROVINCIA'
when A.sucursal_desp = '1188' then 'PROVINCIA'
when A.sucursal_desp = '1180' then 'PROVINCIA'
when A.sucursal_desp = '1169' then 'PROVINCIA'
when A.sucursal_desp = '1172' then 'PROVINCIA'
when A.sucursal_desp = '4041' then 'PROVINCIA'
when A.sucursal_desp = '4042' then 'PROVINCIA'
when A.sucursal_desp = '4043' then 'PROVINCIA'
when A.sucursal_desp = '1128' then 'LIMA'
when A.sucursal_desp = '1027' then 'LIMA'
when A.sucursal_desp = '1050' then 'LIMA'
when A.sucursal_desp = '1051' then 'LIMA'
when A.sucursal_desp = '1189' then 'LIMA'
when A.sucursal_desp = '1121' then 'LIMA'
when A.sucursal_desp = '1030' then 'LIMA'
when A.sucursal_desp = '1017' then 'LIMA'
when A.sucursal_desp = '1125' then 'LIMA'
when A.sucursal_desp = '1024' then 'LIMA'
when A.sucursal_desp = '1157' then 'LIMA'
when A.sucursal_desp = '1130' then 'LIMA'
when A.sucursal_desp = '4044' then 'PROVINCIA'
when A.sucursal_desp = '4045' then 'PROVINCIA'
when A.sucursal_desp = '4046' then 'PROVINCIA'
when A.sucursal_desp = '4047' then 'PROVINCIA'
when A.sucursal_desp = '4048' then 'PROVINCIA'
Else ''
END AS ZONA,
A.codigo_vta as SKU,
tbx.descripcion as Descripcion,
A.cantidad as Unidades,
tbx.cod_depto ||' - '||cA.DESC_DEPTO as Departamento,
tbx.cod_linea ||' - '||cB.DESC_linea as Linea,
tbx.cod_sublinea ||' - '||cC.DESC_sublinea as Sublinea,
tby.cod_DIVISION ||' - '||tby.DESC_DIVISION as Division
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
left outer join bigt_motivo tbx
on A.estado_despacho = tbx.estado_despacho
and A.cod_motivo = tbx.cod_motivo
where A.fecha_desp >= TO_DATE('__F_INI__','DD/MM/YYYY') AND A.fecha_desp < TO_DATE('__F_FIN__','DD/MM/YYYY')
and A.Estado_Despacho NOT IN ('3', '9', 'P')
and A.sucursal_desp in ('1140','1130','1177','1157','1030','1128','1017','1027','1125',
'1162','1189','1121','1188','1024','1085','1086','1172','1180','1169','1050','1051',
'1947','1964','1972','1978','4041','4042','4043','4044','4045','4046','4047','4048')
"""

SQL_RC = r"""
select distinct
EXTRACT(YEAR FROM TDC.FECHA_DESP) AS ANIO_DESPACHO,
 TO_CHAR(TDC.FECHA_DESP, 'FMMon', 'NLS_DATE_LANGUAGE=SPANISH') AS MES_DESPACHO,
tba.cud AS CUD,
'' AS Motivo,
'' AS Detalle,
'' AS Responsable,
case 
when tdc.nro_loc_bod = '20025' then 'Jockey Plaza'
when tdc.nro_loc_bod = '20024' then 'Los Olivos'
when tdc.nro_loc_bod = '20027' then 'San Isidro'
when tdc.nro_loc_bod = '20028' then 'San Miguel'
when tdc.nro_loc_bod = '20026' then 'CD Villa El Salvador'
else ''
end as Sucursal_Stock,
case
when tba.Estado_Despacho = '0' then 'RECIEN INGRESADO'
when tba.Estado_Despacho = '2' then 'EN TRANSITO'
when tba.Estado_Despacho = 'P' then 'PENDIENTE NC'
when tba.Estado_Despacho = 'J' then 'LISTO PARA RETIRAR'
when tba.Estado_Despacho = '3' then 'ENTREGADO CONFORME'
when tba.Estado_Despacho = '1' then 'PENDIENTE DE CARGA'
when tba.Estado_Despacho = 'L' then 'NO RETIRADO'
else 'NOTA DE CRÉDITO'
end as Estado,
tba.nro_boleta as TICKET,
'Tienda Virtual' AS SUC_VENTA,
tdc.fecha_desp as Fecha_despacho,
tba.codigo_vta as SKU,
tbd.descripcion as Descripcion,
tba.cantidad as Unidades,
tba.RUT_DESP as DNI,'' AS CUENTA_CLIENTE,
tba.NOMBRE_DESP as CLIENTE,
bC.Descripcion_Comuna AS DISTRITO,
tba.DIRECCION_DESP AS DIRECCION,
tba.TELEFONO,
tba.fecha_vta as FECHA_VENTA,
bB.Descripcion_Ciudad AS CIUDAD,
tba.NRO_GUIA,
tba.FECHA_GUIA,
--jornada RC o FFC-
CASE
WHEN tbb.cod_depto = 'D506' then 'FFC'
ELSE ''
END AS JORNADA_DESP,
-----
tba.BTDES_COC_REC_DBO as BATCH_NUMBER,
tbc.PKT_CTRL_NBR as Pick_Ticket,
sda.Patente as Placa,
(SELECT MAX(B1.RAZON_SOCIAL_T)
 FROM BIGT_CAMION A1,
      BIGT_TRANSPORTISTA B1,
      BIGT_GUIAS SDA
 WHERE A1.RUT_TRANSPORTISTA = B1.RUT_TRANSPORTISTA
   AND SDA.PATENTE = A1.PATENTE
   AND TBA.NRO_GUIA = SDA.NRO_GUIA
) AS TRANSPORTISTA,
tba.SUCURSAL_DESP,
(SELECT B.nombre_loc_bod
FROM bigt_local_bodega B
WHERE B.nro_loc_bod = tba.SUCURSAL_DESP
    ) AS nombre_sucursal,
'' AS OPERADOR,
'' AS OPL,
'' AS ZONA,

tba.patente_cv as PUERTA,
tba.COD_MOTIVO,
--fecha listo para retirar--
 (SELECT MAX(H.FECHA_CAMBIO_ESTADO)
     FROM BIGT_HISTORIAL H
     WHERE H.CUD = TBA.CUD
       AND H.ESTADO_DESPACHO = 'J'
    ) AS FECHA_LPR,
tba.precio,
--ultima fecha modigficacion--
    (SELECT MAX(H.FECHA_CAMBIO_ESTADO)
     FROM BIGT_HISTORIAL H
     WHERE H.CUD = TBA.CUD
    ) AS FECHA_ULTIMO_MOVIMIENTO,
tdc.nro_dcto as ORDEN_COMPRA,
tbd.carton_nbr as CARTON,
tdc.NRO_LOC_BOD,
case 
when tdc.nro_loc_bod = '20025' then 'Jockey Plaza'
when tdc.nro_loc_bod = '20024' then 'Los Olivos'
when tdc.nro_loc_bod = '20027' then 'San Isidro'
when tdc.nro_loc_bod = '20028' then 'San Miguel'
when tdc.nro_loc_bod = '20026' then 'CD Villa El Salvador'
else ''
end as DESC_SUC_RESERVA,
  ROW_NUMBER() OVER (
            PARTITION BY tba.CUD
            ORDER BY tdc.fecha_desp DESC
        ) AS RN
from bigt_despachos tba
left outer join bigt_reservas tdc
    on tdc.cud = tba.cud
left outer join bigt_productos tbb
    on tba.codigo_vta = tbb.codigo_vta
left outer join bigt_deptos tbc
    on tbb.cod_depto = tbc.cod_depto
left outer join bigt_productos tbd
    on tba.codigo_vta = tbd.codigo_vta
left outer join bigt_comuna bC
    on bC.Cod_Comuna = tba.Cod_Comuna
    and bC.Cod_Region = tba.Cod_Region
left outer join bigt_ciudad bB
    on bC.COD_CIUDAD = bB.COD_CIUDAD
left outer join PKT_HDR@DBL_MHTPERU tbc
    on tba.cud = tbc.mark_for
left outer join CARTON_HDR@DBL_MHTPERU tbd
    on tbc.PKT_CTRL_NBR = tbd.PKT_CTRL_NBR 
left outer join bigt_guias sda
    on tba.nro_guia = sda.nro_guia
LEFT OUTER JOIN BIGT_HISTORIAL H
    ON tba.CUD = H.CUD
LEFT JOIN BIGT_CAMION A1
    ON A1.PATENTE = SDA.PATENTE
LEFT JOIN BIGT_TRANSPORTISTA B1
    ON B1.RUT_TRANSPORTISTA = A1.RUT_TRANSPORTISTA
    
WHERE tdc.fecha_desp >= TO_DATE('__F_INI__','DD/MM/YYYY') AND tdc.fecha_desp < TO_DATE('__F_FIN__','DD/MM/YYYY')
  AND tba.jornada_desp IN ('RC')
  and tba.Estado_Despacho NOT IN ('3', '9', 'P')
"""

SQL_CXDR = r"""
select
tba.fecha_vta as FECHA_VENTA,
tba.cud AS CUD,
tba.btdes_coc_uni_dbo AS LPN,
case
when tba.Estado_Despacho = '0' then 'RECIEN INGRESADO'
when tba.Estado_Despacho = '2' then 'EN TRANSITO'
when tba.Estado_Despacho = 'P' then 'PENDIENTE NC'
when tba.Estado_Despacho = 'J' then 'LISTO PARA RETIRAR'
when tba.Estado_Despacho = '3' then 'ENTREGADO CONFORME'
when tba.Estado_Despacho = 'A' then 'ASIGNA GUIA DESPACHO'
when tba.Estado_Despacho = '1' then 'PENDIENTE DE CARGA'
when tba.Estado_Despacho = 'C' then 'TRANSFERENCIA'
else ''
end as Estado,
tba.cod_motivo||' - '||tbx.Descripcion_Motivo as MOTIVO,
tba.fecha_desp as Fecha_despacho,
 TO_CHAR(Tba.FECHA_DESP, 'FMMon', 'NLS_DATE_LANGUAGE=SPANISH') AS MES_DESPACHO,
CASE
WHEN tba.Fecha_desp = TRUNC(SYSDATE) THEN 'HOY'
ELSE 'HOY+' || TO_CHAR(tba.Fecha_desp - TRUNC(SYSDATE))
END AS ATG,
tba.SUCURSAL_DESP,
(SELECT B.nombre_loc_bod
FROM bigt_local_bodega B
WHERE B.nro_loc_bod = tba.SUCURSAL_DESP
    ) AS Sucursal_Despacho,
tba.codigo_vta as SKU,
tbd.descripcion as Descripcion,
tba.cantidad as Unidades,
tbb.cod_depto as DEPTO,
tbc.desc_depto as DESCRIPCION_DPTO,
case 
when tdc.nro_loc_bod = '20025' then 'Jockey Plaza'
when tdc.nro_loc_bod = '20024' then 'Los Olivos'
when tdc.nro_loc_bod = '20027' then 'San Isidro'
when tdc.nro_loc_bod = '20028' then 'San Miguel'
when tdc.nro_loc_bod = '6001' then 'MKP'
else ''
end as Sucursal_Reserva,
case
when tba.nro_loc_bod = '20095' then 'LIMA'
when tba.nro_loc_bod = '20028' then 'LIMA'
when tba.nro_loc_bod = '20073' then 'LIMA'
when tba.nro_loc_bod = '20030' then 'LIMA'
when tba.nro_loc_bod = '20048' then 'LIMA'
when tba.nro_loc_bod = '20027' then 'LIMA'
when tba.nro_loc_bod = '20023' then 'LIMA'
when tba.nro_loc_bod = '20074' then 'LIMA'
when tba.nro_loc_bod = '20057' then 'LIMA'
when tba.nro_loc_bod = '20024' then 'LIMA'
when tba.nro_loc_bod = '20066' then 'LIMA'
when tba.nro_loc_bod = '20058' then 'LIMA'
when tba.nro_loc_bod = '20079' then 'LIMA'
when tba.nro_loc_bod = '20025' then 'LIMA'
when tba.nro_loc_bod = '20021' then 'LIMA'
when tba.nro_loc_bod = '20089' then 'LIMA'
when tba.nro_loc_bod = '20043' then 'LIMA'
when tba.nro_loc_bod = '20057' then 'LIMA'
when tba.nro_loc_bod = '20056' then 'PROVINCIA'
when tba.nro_loc_bod = '20049' then 'PROVINCIA'
when tba.nro_loc_bod = '20040' then 'PROVINCIA'
when tba.nro_loc_bod = '20072' then 'PROVINCIA'
when tba.nro_loc_bod = '20080' then 'PROVINCIA'
when tba.nro_loc_bod = '20088' then 'PROVINCIA'
when tba.nro_loc_bod = '20041' then 'PROVINCIA'
when tba.nro_loc_bod = '20062' then 'PROVINCIA'
when tba.nro_loc_bod = '20077' then 'PROVINCIA'
when tba.nro_loc_bod = '20086' then 'PROVINCIA'
when tba.nro_loc_bod = '20069' then 'PROVINCIA'
when tba.nro_loc_bod = '20047' then 'PROVINCIA'
when tba.nro_loc_bod = '20078' then 'PROVINCIA'
Else ' '
end as ZONA_SUC_RESERVA,
tba.NOMBRE_DESP as CLIENTE
from bigt_despachos tba
left outer join bigt_productos tbb
on tba.codigo_vta = tbb.codigo_vta
left outer join bigt_deptos tbc
on tbb.cod_depto = tbc.cod_depto
left outer join bigt_reservas tdc
on tdc.cud = tba.cud
left outer join bigt_productos tbd
on tba.codigo_vta = tbd.codigo_vta
left outer join bigt_motivo tbx
on tba.estado_despacho = tbx.estado_despacho
and tba.cod_motivo = tbx.cod_motivo
where tba.fecha_desp >= TO_DATE('__F_INI__','DD/MM/YYYY') AND tba.fecha_desp < TO_DATE('__F_FIN__','DD/MM/YYYY')
and tba.jornada_desp in ('MS')
and tba.estado_despacho <> 'P'
and tba.estado_despacho <> '9'
and tba.estado_despacho <> '3'
"""

CONSULTAS = {"S2S": SQL_S2S, "SFS": SQL_SFS, "RC": SQL_RC, "CXDR": SQL_CXDR}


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

def conectar_y_consultar(consultas):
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
            resultados = {}

            for hoja, sql in consultas.items():
                print(f"Consultando {hoja} (puede tardar unos minutos)...")
                t = dt.datetime.now()
                cur.execute(sql)
                columnas = [str(d[0]) for d in cur.description]
                filas = [[_nativo(v) for v in f] for f in cur.fetchall()]
                resultados[hoja] = (columnas, filas)
                print(f"   {len(filas)} filas en {dt.datetime.now() - t}")

            cur.close()
            conn.close()

            return resultados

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


def sin_duplicados(columnas, filas):
    """Deja una sola fila por CUD."""
    nombres = [c.upper() for c in columnas]
    i_cud = nombres.index("CUD")
    # RC trae RN: la fila con RN = 1 es la de fecha de despacho más reciente
    if "RN" in nombres:
        i_rn = nombres.index("RN")
        filas = sorted(filas, key=lambda f: f[i_rn])
    unicas = {}
    for fila in filas:
        unicas.setdefault(fila[i_cud], fila)
    filas = list(unicas.values())
    if "RN" in nombres:
        columnas = columnas[:i_rn] + columnas[i_rn + 1:]
        filas = [f[:i_rn] + f[i_rn + 1:] for f in filas]
    return columnas, filas


def a_celda(v):
    """Las fechas llegan como texto desde JDBC: se convierten para que Excel las reconozca."""
    if isinstance(v, str) and re.fullmatch(r"\d{4}-\d\d-\d\d( \d\d:\d\d:\d\d(\.\d+)?)?", v):
        return dt.datetime.fromisoformat(v[:19]).replace(tzinfo=dt.timezone.utc)
    return v


def exportar_excel(hojas, salida):
    import win32com.client as win32
    xl = win32.DispatchEx("Excel.Application")
    xl.Visible = False
    xl.DisplayAlerts = False
    xl.ScreenUpdating = False
    try:
        wb = xl.Workbooks.Add()
        while wb.Worksheets.Count < len(hojas):
            wb.Worksheets.Add(After=wb.Worksheets(wb.Worksheets.Count))
        while wb.Worksheets.Count > len(hojas):
            wb.Worksheets(wb.Worksheets.Count).Delete()

        for i, (nombre, (columnas, filas)) in enumerate(hojas.items(), start=1):
            ws = wb.Worksheets(i)
            ws.Name = nombre
            ncol = len(columnas)
            ult = len(filas) + 1

            # formatos antes de pegar (texto para códigos largos, fecha para las fechas)
            for j in range(ncol):
                muestra = next((f[j] for f in filas if f[j] is not None), None)
                rango = ws.Range(ws.Cells(2, j + 1), ws.Cells(max(ult, 2), j + 1))
                if isinstance(muestra, str):
                    rango.NumberFormat = "@"
                elif isinstance(muestra, dt.datetime):
                    rango.NumberFormat = "dd/mm/yyyy"
                    if any(f[j] and (f[j].hour or f[j].minute) for f in filas):
                        rango.NumberFormat = "dd/mm/yyyy hh:mm:ss"

            enc = ws.Range(ws.Cells(1, 1), ws.Cells(1, ncol))
            enc.Value = tuple(columnas)
            enc.Font.Bold = True
            enc.Interior.Color = 0xEBD9C6
            for ini in range(0, len(filas), 5000):
                bloque = filas[ini:ini + 5000]
                ws.Range(ws.Cells(ini + 2, 1),
                         ws.Cells(ini + len(bloque) + 1, ncol)).Value = tuple(tuple(f) for f in bloque)
            ws.Range(ws.Cells(1, 1), ws.Cells(ult, ncol)).AutoFilter()
            ws.Columns.AutoFit()

        wb.Worksheets(1).Activate()
        wb.SaveAs(salida, 51)
        wb.Close(False)
    finally:
        xl.Quit()


def main():
    print("=" * 60)
    print(" ESTADOS ABIERTOS OMNICANAL")
    print("=" * 60)
    hoy = dt.datetime.combine(dt.date.today(), dt.time())
    f_ini = pedir_fecha("Fecha de DESPACHO DESDE (dd/mm/aaaa): ")
    f_fin = pedir_fecha("Fecha de DESPACHO HASTA (dd/mm/aaaa, Enter = hoy): ", default=hoy)
    if f_fin < f_ini:
        sys.exit("La fecha HASTA no puede ser menor que DESDE.")

    ini = f_ini.strftime("%d/%m/%Y")
    fin = (f_fin + dt.timedelta(days=1)).strftime("%d/%m/%Y")   # HASTA inclusive
    consultas = {h: s.replace("__F_INI__", ini).replace("__F_FIN__", fin) for h, s in CONSULTAS.items()}

    hojas = {}
    for hoja, (columnas, filas) in conectar_y_consultar(consultas).items():
        columnas, filas = sin_duplicados(columnas, filas)
        hojas[hoja] = (columnas, [[a_celda(v) for v in f] for f in filas])
        print(f"{hoja}: {len(filas)} CUDs")

    os.makedirs(DESCARGAS, exist_ok=True)
    salida = os.path.join(DESCARGAS, f"ESTADOS_ABIERTOS_OMNICANAL {dt.datetime.now():%d.%m %H.%M}.xlsx")
    print("Exportando a Excel...")
    exportar_excel(hojas, salida)
    print(f"\n✔ Listo: {salida}")


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print(f"\n✖ Error: {e}")
        sys.exit(1)
