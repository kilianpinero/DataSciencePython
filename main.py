import os
import sys
import time
import traceback
import pandas as pd
from datetime import date
import calendar
from openpyxl import load_workbook
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.styles import Font, Alignment

def main():
    # Constantes de nombres de columnas
    C_NHC = 'NHC'
    C_NHC_DERIV = 'Nhc'
    C_ESPERA_ESTR = 'Espera Estr.'
    C_SERVICIO = 'CodSrv'
    C_SERVICIO_DERIV = 'Servicio'
    C_F_PROGRAM = 'F. Program.'
    C_HOSP_DERIV = 'HospDeriv'
    C_TIPO_ESPERA = 'TipoEspera'
    C_SITUACION = 'Situación'
    C_ESPERA_ESTRUCTURAL_DERIV = 'Espera_estructural'
    C_DESC_PROC = 'DescProc'
    C_APLAZADO_DERIV = 'Aplazado'
    C_MOTIVO_RECHAZO_DERIV = 'Motivo_rechazo'
    C_FECHA_FIN_APLAZ_DERIV = 'Fecha_fin_aplazamiento'
    C_F_180_DIAS = 'F.180 días'
    C_PROC_PRAL = 'Proc_pral'
    C_F_DERIV = 'F. Deriv.'

    print("\n" + "=" * 50)
    print("\t🏥 CÁLCULO DEL REGISTRO DIARO INICIADO 🏥")
    print("=" * 50)

    # Función auxiliar para cargar con validación
    def cargar_archivo(ruta, **kwargs):
        if not os.path.exists(ruta):
            raise FileNotFoundError(f"❌ Archivo no encontrado: {ruta}")
        try:
            return pd.read_excel(ruta, **kwargs) if ruta.endswith('.xlsx') else pd.read_csv(ruta, **kwargs)
        except Exception as e:
            raise Exception(f"❌ Error cargando {ruta}: {str(e)}")

    # Carga principal con control de errores
    try:
        totales = cargar_archivo('excels_datos/totales.xlsx', header=1)
        print(f"✅ Dataset POBLACION DIANA cargado: {len(totales)} filas")
    except Exception as e:
        print(e)
        sys.exit(1)

    try:
        tnps = cargar_archivo('excels_datos/tnps.xlsx', header=1)
        print(f"✅ Dataset TNPs cargado: {len(tnps)} filas")
    except Exception as e:
        print(e)
        sys.exit(1)

    try:
        derivados = cargar_archivo('excels_datos/derivados.csv', sep=';', encoding='latin-1', engine='python', on_bad_lines='warn')
        # derivados = cargar_archivo('excels_datos/derivados.csv', sep=';', encoding='latin-1', engine='python', on_bad_lines='warn')
        if len(derivados.columns.tolist()) <= 1:
            derivados = cargar_archivo('excels_datos/derivados.csv', sep=',', encoding='latin-1', engine='python', on_bad_lines='warn')

        print(f"✅ Dataset DERIVADOS cargado: {len(derivados)} filas")
    except Exception as e:
        print(e)
        sys.exit(1)

    print("✅ --------- Todos los datasets cargados correctamente... ---------")

    # ----------- FUNCIONES

    def current_month_days_left():
        hoy = date.today()
        ultimo_dia_mes_actual = calendar.monthrange(hoy.year, hoy.month)[1]
        return ultimo_dia_mes_actual - hoy.day + 1

    def next_month_days():
        hoy = date.today()
        next_month = hoy.month + 1
        next_year = hoy.year

        if next_month > 12:
            next_month = 1
            next_year += 1

        return calendar.monthrange(next_year, next_month)[1]

    num_dias_resto_mes = current_month_days_left()
    num_dias_resto_mes_siguiente = next_month_days()
    this_month = date.today().month
    this_year = date.today().year

    # -------------------------------------------------------------------- TOTALES SIN FECHA DERIVACION ----------------------------------------------------------------------------------

    # =======================  TOTALES - Múltiples filtros:
    filtro_totales_sin_fecha = totales.loc[
        (totales[C_SITUACION].isin(['En espera programable.', 'Derivado.']))
        & (totales[C_TIPO_ESPERA] == 'En espera estructural')
        & (totales[C_F_DERIV].isna())
        & (totales[C_F_PROGRAM].isna())
        ]

    oft_filtered = filtro_totales_sin_fecha.loc[filtro_totales_sin_fecha[C_SERVICIO] == 'OFT']
    tra_filtered = filtro_totales_sin_fecha.loc[filtro_totales_sin_fecha[C_SERVICIO] == 'TRA']
    uro_filtered = filtro_totales_sin_fecha.loc[filtro_totales_sin_fecha[C_SERVICIO] == 'URO']
    gin_filtered = filtro_totales_sin_fecha.loc[filtro_totales_sin_fecha[C_SERVICIO] == 'GIN']
    cmf_filtered = filtro_totales_sin_fecha.loc[filtro_totales_sin_fecha[C_SERVICIO] == 'CMF']
    cgd_filtered = filtro_totales_sin_fecha.loc[filtro_totales_sin_fecha[C_SERVICIO] == 'CGD']
    orl_filtered = filtro_totales_sin_fecha.loc[filtro_totales_sin_fecha[C_SERVICIO] == 'ORL']
    acv_filtered = filtro_totales_sin_fecha.loc[filtro_totales_sin_fecha[C_SERVICIO] == 'ACV']
    der_filtered = filtro_totales_sin_fecha.loc[filtro_totales_sin_fecha[C_SERVICIO] == 'DER']

    # =======================  TOTALES - Cálculo 1 - 180 días
    dias_180 = 180 - num_dias_resto_mes

    oft_dias_180 = (oft_filtered[C_ESPERA_ESTR] >= dias_180).sum()
    tra_dias_180 = (tra_filtered[C_ESPERA_ESTR] >= dias_180).sum()
    uro_dias_180 = (uro_filtered[C_ESPERA_ESTR] >= dias_180).sum()
    gin_dias_180 = (gin_filtered[C_ESPERA_ESTR] >= dias_180).sum()
    cmf_dias_180 = (cmf_filtered[C_ESPERA_ESTR] >= dias_180).sum()
    cgd_dias_180 = (cgd_filtered[C_ESPERA_ESTR] >= dias_180).sum()
    orl_dias_180 = (orl_filtered[C_ESPERA_ESTR] >= dias_180).sum()
    acv_dias_180 = (acv_filtered[C_ESPERA_ESTR] >= dias_180).sum()
    der_dias_180 = (der_filtered[C_ESPERA_ESTR] >= dias_180).sum()

    print(f"✅ Cálculo POBLACIÓN DIANA 180 días -> realizado.")

    # =======================  TOTALES - Cálculo 2 - 365 días
    dias_365 = 365 - num_dias_resto_mes

    oft_dias_365 = (oft_filtered[C_ESPERA_ESTR] >= dias_365).sum()
    tra_dias_365 = (tra_filtered[C_ESPERA_ESTR] >= dias_365).sum()
    uro_dias_365 = (uro_filtered[C_ESPERA_ESTR] >= dias_365).sum()
    gin_dias_365 = (gin_filtered[C_ESPERA_ESTR] >= dias_365).sum()
    cmf_dias_365 = (cmf_filtered[C_ESPERA_ESTR] >= dias_365).sum()
    cgd_dias_365 = (cgd_filtered[C_ESPERA_ESTR] >= dias_365).sum()
    orl_dias_365 = (orl_filtered[C_ESPERA_ESTR] >= dias_365).sum()
    acv_dias_365 = (acv_filtered[C_ESPERA_ESTR] >= dias_365).sum()
    der_dias_365 = (der_filtered[C_ESPERA_ESTR] >= dias_365).sum()

    print(f"✅ Cálculo POBLACIÓN DIANA 365 días -> realizado.")

    # =======================  TOTALES - Cálculo 3 - Listados numeros historia clínica
    dias_365_mes_siguiente = 365 - num_dias_resto_mes - num_dias_resto_mes_siguiente

    oft_dias_365_siguiente = (oft_filtered[C_ESPERA_ESTR] >= dias_365_mes_siguiente).sum()
    tra_dias_365_siguiente = (tra_filtered[C_ESPERA_ESTR] >= dias_365_mes_siguiente).sum()
    uro_dias_365_siguiente = (uro_filtered[C_ESPERA_ESTR] >= dias_365_mes_siguiente).sum()
    gin_dias_365_siguiente = (gin_filtered[C_ESPERA_ESTR] >= dias_365_mes_siguiente).sum()
    cmf_dias_365_siguiente = (cmf_filtered[C_ESPERA_ESTR] >= dias_365_mes_siguiente).sum()
    cgd_dias_365_siguiente = (cgd_filtered[C_ESPERA_ESTR] >= dias_365_mes_siguiente).sum()
    orl_dias_365_siguiente = (orl_filtered[C_ESPERA_ESTR] >= dias_365_mes_siguiente).sum()
    acv_dias_365_siguiente = (acv_filtered[C_ESPERA_ESTR] >= dias_365_mes_siguiente).sum()
    der_dias_365_siguiente = (der_filtered[C_ESPERA_ESTR] >= dias_365_mes_siguiente).sum()

    print(f"✅ Cálculo POBLACIÓN DIANA 365 días Mes siguiente -> realizado.")

    # =======================  TOTALES - PROGRAMADOS
    # totales_copy = totales.copy()
    # totales_copy[C_F_PROGRAM] = pd.to_datetime(totales_copy[C_F_PROGRAM],
    #                                         format='%d/%m/%Y',
    #                                         errors='coerce',
    #                                         dayfirst=True)
    #
    #
    # totales_programados = totales_copy.loc[(totales[C_SITUACION] == 'Programado en parte quirúrgico.')
    #                                        & (totales_copy[C_TIPO_ESPERA] == 'En espera estructural')
    #                                        & (totales_copy[C_HOSP_DERIV] == 'NO DERIVADO')
    #                                        & (totales_copy[C_ESPERA_ESTR] > dias_180)
    #                                        & (totales_copy[C_F_PROGRAM].notna())
    #                                        & (totales_copy[C_F_PROGRAM].dt.month == this_month)
    #                                        & (totales_copy[C_F_PROGRAM].dt.year == this_year)]
    #
    # oft_filtered_programados = (totales_programados[C_SERVICIO] == 'OFT').sum()
    # tra_filtered_programados = (totales_programados[C_SERVICIO] == 'TRA').sum()
    # uro_filtered_programados = (totales_programados[C_SERVICIO] == 'URO').sum()
    # gin_filtered_programados = (totales_programados[C_SERVICIO] == 'GIN').sum()
    # cmf_filtered_programados = (totales_programados[C_SERVICIO] == 'CMF').sum()
    # cgd_filtered_programados = (totales_programados[C_SERVICIO] == 'CGD').sum()
    # orl_filtered_programados = (totales_programados[C_SERVICIO] == 'ORL').sum()
    # acv_filtered_programados = (totales_programados[C_SERVICIO] == 'ACV').sum()
    # der_filtered_programados = (totales_programados[C_SERVICIO] == 'DER').sum()

    # print(totales_programados.head())

    # ============================ POBLACION DIANA TNP's

    # TNP - Múltiples filtros:
    tnps_copy = tnps.copy()
    tnps_copy[C_F_180_DIAS] = pd.to_datetime(tnps_copy[C_F_180_DIAS],
                                             format='%d/%m/%Y',
                                             errors='coerce',
                                             dayfirst=True)

    filtro_tnps = tnps_copy.loc[(tnps_copy[C_SITUACION] == 'Transitoriamente no programable.')
                                & (tnps_copy[C_TIPO_ESPERA] == 'En espera no estructural')
                                & (tnps_copy[C_HOSP_DERIV] == 'NO DERIVADO')
                                & (tnps_copy[C_F_PROGRAM].isna())
                                & (tnps_copy[C_F_180_DIAS].notna())
                                & (tnps_copy[C_F_180_DIAS].dt.month == this_month)
                                & (tnps_copy[C_F_180_DIAS].dt.year == this_year)
                                ]

    oft_filtered_tnp = (filtro_tnps[C_SERVICIO] == 'OFT').sum()
    tra_filtered_tnp = (filtro_tnps[C_SERVICIO] == 'TRA').sum()
    uro_filtered_tnp = (filtro_tnps[C_SERVICIO] == 'URO').sum()
    gin_filtered_tnp = (filtro_tnps[C_SERVICIO] == 'GIN').sum()
    cmf_filtered_tnp = (filtro_tnps[C_SERVICIO] == 'CMF').sum()
    cgd_filtered_tnp = (filtro_tnps[C_SERVICIO] == 'CGD').sum()
    orl_filtered_tnp = (filtro_tnps[C_SERVICIO] == 'ORL').sum()
    acv_filtered_tnp = (filtro_tnps[C_SERVICIO] == 'ACV').sum()
    der_filtered_tnp = (filtro_tnps[C_SERVICIO] == 'DER').sum()

    print(f"✅ Cálculo POBLACIÓN DIANA TNP's -> realizado.")

    # print(tra_filtered_tnp.shape)

    # =======================  DUPLICADOS SÓLO EN TOTALES
    totales_duplicados = totales[
        totales.duplicated(subset=[C_NHC, C_SERVICIO], keep=False)
    ].sort_values([C_NHC, C_SERVICIO])
    totales_duplicados_list = totales_duplicados[[C_NHC, C_SERVICIO, C_DESC_PROC]]
    totales_duplicados_list.to_excel(f'excels_datos/duplicados_poblacionDiana_{date.today()}.xlsx', index=False)
    # print(len(totales_duplicados_list))
    # print(totales_duplicados_list.shape)
    # print(totales_duplicados_list)

    print(f"✅ Excel de duplicados de POBLACIÓN DIANA -> creado.")


    # -------------------------------------------------------------------- DERIVADOS ----------------------------------------------------------------------------------

    derivados_filtrado = derivados.loc[(derivados[C_MOTIVO_RECHAZO_DERIV].isna())
                                       & (derivados[C_APLAZADO_DERIV] == 'NO')]

    oft_filtered_deriv = derivados_filtrado.loc[derivados_filtrado[C_SERVICIO_DERIV] == 'OFT']
    tra_filtered_deriv = derivados_filtrado.loc[derivados_filtrado[C_SERVICIO_DERIV] == 'TRA']
    uro_filtered_deriv = derivados_filtrado.loc[derivados_filtrado[C_SERVICIO_DERIV] == 'URO']
    gin_filtered_deriv = derivados_filtrado.loc[derivados_filtrado[C_SERVICIO_DERIV] == 'GIN']
    cmf_filtered_deriv = derivados_filtrado.loc[derivados_filtrado[C_SERVICIO_DERIV] == 'CMF']
    cgd_filtered_deriv = derivados_filtrado.loc[derivados_filtrado[C_SERVICIO_DERIV] == 'CGD']
    orl_filtered_deriv = derivados_filtrado.loc[derivados_filtrado[C_SERVICIO_DERIV] == 'ORL']
    acv_filtered_deriv = derivados_filtrado.loc[derivados_filtrado[C_SERVICIO_DERIV] == 'ACV']
    der_filtered_deriv = derivados_filtrado.loc[derivados_filtrado[C_SERVICIO_DERIV] == 'DER']
    cpl_filtered_deriv = derivados_filtrado.loc[derivados_filtrado[C_SERVICIO_DERIV] == 'CPL']

    # DERIVADOS - Cálculo 1 - 180 días

    oft_dias_180_deriv = (oft_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_180).sum()
    tra_dias_180_deriv = (tra_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_180).sum()
    uro_dias_180_deriv = (uro_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_180).sum()
    gin_dias_180_deriv = (gin_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_180).sum()
    cmf_dias_180_deriv = (cmf_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_180).sum()
    cgd_dias_180_deriv = (cgd_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_180).sum()
    orl_dias_180_deriv = (orl_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_180).sum()
    acv_dias_180_deriv = (acv_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_180).sum()
    der_dias_180_deriv = (der_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_180).sum()
    cpl_dias_180_deriv = (cpl_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_180).sum()

    print(f"✅ Cálculo DERIVADOS 180 días -> realizado.")

    # DERIVADOS - Cálculo 2 - 365 días

    oft_dias_365_deriv = (oft_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365).sum()
    tra_dias_365_deriv = (tra_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365).sum()
    uro_dias_365_deriv = (uro_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365).sum()
    gin_dias_365_deriv = (gin_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365).sum()
    cmf_dias_365_deriv = (cmf_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365).sum()
    cgd_dias_365_deriv = (cgd_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365).sum()
    orl_dias_365_deriv = (orl_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365).sum()
    acv_dias_365_deriv = (acv_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365).sum()
    der_dias_365_deriv = (der_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365).sum()
    cpl_dias_365_deriv = (cpl_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365).sum()

    print(f"✅ Cálculo DERIVADOS 365 días -> realizado.")

    # DERIVADOS - Cálculo 3 - 365 días Mes siguiente

    oft_dias_365_siguiente_deriv = (oft_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365_mes_siguiente).sum()
    tra_dias_365_siguiente_deriv = (tra_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365_mes_siguiente).sum()
    uro_dias_365_siguiente_deriv = (uro_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365_mes_siguiente).sum()
    gin_dias_365_siguiente_deriv = (gin_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365_mes_siguiente).sum()
    cmf_dias_365_siguiente_deriv = (cmf_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365_mes_siguiente).sum()
    cgd_dias_365_siguiente_deriv = (cgd_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365_mes_siguiente).sum()
    orl_dias_365_siguiente_deriv = (orl_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365_mes_siguiente).sum()
    acv_dias_365_siguiente_deriv = (acv_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365_mes_siguiente).sum()
    der_dias_365_siguiente_deriv = (der_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365_mes_siguiente).sum()
    cpl_dias_365_siguiente_deriv = (cpl_filtered_deriv[C_ESPERA_ESTRUCTURAL_DERIV] >= dias_365_mes_siguiente).sum()

    print(f"✅ Cálculo DERIVADOS 365 días Mes siguiente -> realizado.")

    # DERIVADOS -TNP's

    derivados_copy = derivados.copy()
    derivados_copy[C_FECHA_FIN_APLAZ_DERIV] = pd.to_datetime(derivados_copy[C_FECHA_FIN_APLAZ_DERIV],
                                                             format='%d/%m/%Y',
                                                             errors='coerce',
                                                             dayfirst=True)

    derivados_filtrado_tnps = derivados_copy.loc[(derivados_copy[C_MOTIVO_RECHAZO_DERIV].isna())
                                                 & (derivados_copy[C_APLAZADO_DERIV] == 'SI - MOTIVOS MÉDICOS')
                                                 & (derivados_copy[C_FECHA_FIN_APLAZ_DERIV].notna())
                                                 & (derivados_copy[C_FECHA_FIN_APLAZ_DERIV].dt.month == this_month)
                                                 & (derivados_copy[C_FECHA_FIN_APLAZ_DERIV].dt.year == this_year)
                                                 ]

    oft_filtered_tnp_deriv = (derivados_filtrado_tnps[C_SERVICIO_DERIV] == 'OFT').sum()
    tra_filtered_tnp_deriv = (derivados_filtrado_tnps[C_SERVICIO_DERIV] == 'TRA').sum()
    uro_filtered_tnp_deriv = (derivados_filtrado_tnps[C_SERVICIO_DERIV] == 'URO').sum()
    gin_filtered_tnp_deriv = (derivados_filtrado_tnps[C_SERVICIO_DERIV] == 'GIN').sum()
    cmf_filtered_tnp_deriv = (derivados_filtrado_tnps[C_SERVICIO_DERIV] == 'CMF').sum()
    cgd_filtered_tnp_deriv = (derivados_filtrado_tnps[C_SERVICIO_DERIV] == 'CGD').sum()
    orl_filtered_tnp_deriv = (derivados_filtrado_tnps[C_SERVICIO_DERIV] == 'ORL').sum()
    acv_filtered_tnp_deriv = (derivados_filtrado_tnps[C_SERVICIO_DERIV] == 'ACV').sum()
    der_filtered_tnp_deriv = (derivados_filtrado_tnps[C_SERVICIO_DERIV] == 'DER').sum()
    cpl_filtered_tnp_deriv = (derivados_filtrado_tnps[C_SERVICIO_DERIV] == 'DER').sum()

    print(f"✅ Cálculo DERIVADOS TNP's -> realizado.")


    # =======================  DUPLICADOS EN DERIVADOS
    derivados_duplicados = derivados[
        derivados.duplicated(subset=[C_NHC_DERIV, C_SERVICIO_DERIV], keep=False)
    ].sort_values([C_NHC_DERIV, C_SERVICIO_DERIV])
    derivados_duplicados_list = derivados_duplicados[[C_NHC_DERIV, C_SERVICIO_DERIV, C_PROC_PRAL]]
    derivados_duplicados_list.to_excel(f'excels_datos/duplicados_derivados_{date.today()}.xlsx', index=False)
    # print(len(totales_duplicados_list))
    # print(totales_duplicados_list.shape)
    # print(totales_duplicados_list)

    print(f"✅ Excel de duplicados de DERIVADOS -> creado.")

    # -------------------------------------------------------------------- EDIT_REGISTRO_DIARIO ----------------------------------------------------------------------------------
    # Diccionario meses español capitalizados
    MESES_ESP = {
        1: 'ENERO', 2: 'FEBRERO', 3: 'MARZO', 4: 'ABRIL',
        5: 'MAYO', 6: 'JUNIO', 7: 'JULIO', 8: 'AGOSTO',
        9: 'SEPTIEMBRE', 10: 'OCTUBRE', 11: 'NOVIEMBRE', 12: 'DICIEMBRE'
    }

    wb_path = 'Registro_diario.xlsm'
    wb = load_workbook(wb_path, keep_vba=True)

    # Fecha actual para nombre y link
    fecha_hoy_guion = date.today().strftime('%d-%m-%Y')
    fecha_hoy_slash = date.today().strftime('%d/%m/%Y')
    nombre_nueva_sheet = f"{fecha_hoy_guion}"

    plantilla = wb['PLANTILLA']
    nueva_hoja = wb.copy_worksheet(plantilla)
    nueva_hoja.title = nombre_nueva_sheet
    # Añadir fecha en B1 de la NUEVA sheet
    nueva_hoja['B1'].value = fecha_hoy_slash

    # //////// AÑADIR INFO EN TABLA ////////

    #           POBLACION_DIANA 180 DÍAS
    nueva_hoja['B5'].value = acv_dias_180
    nueva_hoja['B6'].value = cgd_dias_180
    nueva_hoja['B7'].value = cmf_dias_180
    nueva_hoja['B8'].value = der_dias_180
    nueva_hoja['B9'].value = gin_dias_180
    nueva_hoja['B10'].value = oft_dias_180
    nueva_hoja['B11'].value = orl_dias_180
    nueva_hoja['B12'].value = tra_dias_180
    nueva_hoja['B13'].value = uro_dias_180

    #           POBLACION_DIANA 365 DÍAS
    nueva_hoja['C5'].value = acv_dias_365
    nueva_hoja['C6'].value = cgd_dias_365
    nueva_hoja['C7'].value = cmf_dias_365
    nueva_hoja['C8'].value = der_dias_365
    nueva_hoja['C9'].value = gin_dias_365
    nueva_hoja['C10'].value = oft_dias_365
    nueva_hoja['C11'].value = orl_dias_365
    nueva_hoja['C12'].value = tra_dias_365
    nueva_hoja['C13'].value = uro_dias_365

    #           POBLACION_DIANA TNP's
    nueva_hoja['D5'].value = acv_filtered_tnp
    nueva_hoja['D6'].value = cgd_filtered_tnp
    nueva_hoja['D7'].value = cmf_filtered_tnp
    nueva_hoja['D8'].value = der_filtered_tnp
    nueva_hoja['D9'].value = gin_filtered_tnp
    nueva_hoja['D10'].value = oft_filtered_tnp
    nueva_hoja['D11'].value = orl_filtered_tnp
    nueva_hoja['D12'].value = tra_filtered_tnp
    nueva_hoja['D13'].value = uro_filtered_tnp

    #           POBLACION_DIANA PROGRAMADOS
    # nueva_hoja['E5'].value = acv_filtered_programados
    # nueva_hoja['E6'].value = cgd_filtered_programados
    # nueva_hoja['E7'].value = cmf_filtered_programados
    # nueva_hoja['E8'].value = der_filtered_programados
    # nueva_hoja['E9'].value = gin_filtered_programados
    # nueva_hoja['E10'].value = oft_filtered_programados
    # nueva_hoja['E11'].value = orl_filtered_programados
    # nueva_hoja['E12'].value = tra_filtered_programados
    # nueva_hoja['E13'].value = uro_filtered_programados

    #           POBLACION_DIANA +365 Mes siguiente
    nueva_hoja['G5'].value = oft_dias_365_siguiente
    nueva_hoja['G6'].value = cgd_dias_365_siguiente
    nueva_hoja['G7'].value = cmf_dias_365_siguiente
    nueva_hoja['G8'].value = der_dias_365_siguiente
    nueva_hoja['G9'].value = gin_dias_365_siguiente
    nueva_hoja['G10'].value = oft_dias_365_siguiente
    nueva_hoja['G11'].value = orl_dias_365_siguiente
    nueva_hoja['G12'].value = tra_dias_365_siguiente
    nueva_hoja['G13'].value = uro_dias_365_siguiente

    #           DERIVADOS 180 DÍAS
    nueva_hoja['B20'].value = acv_dias_180_deriv
    nueva_hoja['B21'].value = cgd_dias_180_deriv
    nueva_hoja['B22'].value = cmf_dias_180_deriv
    nueva_hoja['B23'].value = der_dias_180_deriv
    nueva_hoja['B24'].value = gin_dias_180_deriv
    nueva_hoja['B25'].value = oft_dias_180_deriv
    nueva_hoja['B26'].value = orl_dias_180_deriv
    nueva_hoja['B27'].value = tra_dias_180_deriv
    nueva_hoja['B28'].value = uro_dias_180_deriv
    nueva_hoja['B29'].value = cpl_dias_180_deriv

    #           DERIVADOS 365 DÍAS
    nueva_hoja['C20'].value = acv_dias_365_deriv
    nueva_hoja['C21'].value = cgd_dias_365_deriv
    nueva_hoja['C22'].value = cmf_dias_365_deriv
    nueva_hoja['C23'].value = der_dias_365_deriv
    nueva_hoja['C24'].value = gin_dias_365_deriv
    nueva_hoja['C25'].value = oft_dias_365_deriv
    nueva_hoja['C26'].value = orl_dias_365_deriv
    nueva_hoja['C27'].value = tra_dias_365_deriv
    nueva_hoja['C28'].value = uro_dias_365_deriv
    nueva_hoja['C29'].value = cpl_dias_365_deriv

    #           DERIVADOS TNP's
    nueva_hoja['D20'].value = acv_filtered_tnp_deriv
    nueva_hoja['D21'].value = cgd_filtered_tnp_deriv
    nueva_hoja['D22'].value = cmf_filtered_tnp_deriv
    nueva_hoja['D23'].value = der_filtered_tnp_deriv
    nueva_hoja['D24'].value = gin_filtered_tnp_deriv
    nueva_hoja['D25'].value = oft_filtered_tnp_deriv
    nueva_hoja['D26'].value = orl_filtered_tnp_deriv
    nueva_hoja['D27'].value = tra_filtered_tnp_deriv
    nueva_hoja['D28'].value = uro_filtered_tnp_deriv
    nueva_hoja['D29'].value = cpl_filtered_tnp_deriv

    #           DERIVADOS 365 DÍAS
    nueva_hoja['G20'].value = acv_dias_365_siguiente_deriv
    nueva_hoja['G21'].value = cgd_dias_365_siguiente_deriv
    nueva_hoja['G22'].value = cmf_dias_365_siguiente_deriv
    nueva_hoja['G23'].value = der_dias_365_siguiente_deriv
    nueva_hoja['G24'].value = gin_dias_365_siguiente_deriv
    nueva_hoja['G25'].value = oft_dias_365_siguiente_deriv
    nueva_hoja['G26'].value = orl_dias_365_siguiente_deriv
    nueva_hoja['G27'].value = tra_dias_365_siguiente_deriv
    nueva_hoja['G28'].value = uro_dias_365_siguiente_deriv
    nueva_hoja['G29'].value = cpl_dias_365_siguiente_deriv

    # 4. ENCONTRAR columna del mes actual en fila 3
    mes_actual = MESES_ESP[date.today().month]
    indice = wb['ÍNDICE']

    columna_mes = None
    for col in range(1, indice.max_column + 1):
        celda_mes = indice.cell(row=3, column=col).value
        if celda_mes == mes_actual:
            columna_mes = col
            break

    if columna_mes:
        # 5. BUSCAR primera fila LIBRE debajo (fila 4 en adelante)
        fila_libre = 4
        while indice.cell(row=fila_libre, column=columna_mes).value is not None:
            fila_libre += 1

        # 6. AÑADIR hipervínculo en celda encontrada
        celda_link = indice.cell(row=fila_libre, column=columna_mes)
        celda_link.value = f"{fecha_hoy_slash}"
        celda_link.hyperlink = Hyperlink(ref=f"'{nombre_nueva_sheet}'!A1", location=f"'{nombre_nueva_sheet}'!A1")
        celda_link.style = "Hyperlink"
        celda_link.alignment = Alignment(horizontal="right")
        celda_link.font = Font(color="0000FF", underline="single", bold=True)
        print(f"📅 Fecha de hoy: '{celda_link.value}'")

        print(f"✅ Link añadido en INDICE")
    else:
        print(f"❌ Mes '{mes_actual}' no encontrado en fila 3")

    print(f"✅ Creada hoja con nombre '{nombre_nueva_sheet}' en Registro diario")

    wb.save(f'Registro_diario.xlsm')
    # wb.save(f'plantilla_{fecha_hoy_guion}.xlsm')
    wb.close()

    pass

if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        print("\n" + "="*50)
        print("❌ SE HA PRODUCIDO UN ERROR NO CONTROLADO")
        print("="*50)
        print(f"Tipo: {type(e).__name__}")
        print(f"Mensaje: {e}")
        print("\nTraceback completo:")
        traceback.print_exc()
    finally:
        print("\n" + "="*50)
        print("👍\t EJECUCIÓN FINALIZADA (CON O SIN ERRORES)")
        print("="*50)
        try:
            input("Presiona Enter para cerrar la ventana...")
        except EOFError:
            time.sleep(10)