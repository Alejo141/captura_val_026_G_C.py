import streamlit as st
import pandas as pd
from io import BytesIO

st.title("📊 Captura de variables 026")

# Entrada de parámetros
mes = st.number_input("Mes (1-12):", min_value=1, max_value=12, value=12)
año = st.number_input("Año:", min_value=2000, max_value=2100, value=2024)

ipp_base = 147.65

# Subida de archivos
st.write("### Cargar archivos Excel")
archivos = st.file_uploader("Selecciona los archivos (.xlsx)", type=["xlsx"], accept_multiple_files=True)

if archivos and st.button("Generar Archivo Consolidado"):
    datos_consolidados = []

    for archivo in archivos:
        df = pd.read_excel(archivo, sheet_name=0)

        # Extrae valores de celdas específicas
        depto = df.iloc[5, 1]  
        mpio = df.iloc[5, 2]  
        dane = df.iloc[5, 3]  
        radiacion = df.iloc[5, 4]  
        tipo_sist = df.iloc[8, 2]  
        almacena = df.iloc[9, 2]  
        whd = df.iloc[10, 2]  
        ippm_1 = df.iloc[12, 2] 
        Mp_0 = df.iloc[57, 2]
        Mc_0 = df.iloc[58, 2]
        Gc_0 = df.iloc[59, 2]
        AMGCnu_m = df.iloc[110, 3]  
        AMGCvi_m = df.iloc[111, 3]  
        AMGCau_m = df.iloc[112, 3]  
        AMGCnf_m = df.iloc[113, 3]  
        AMGCro_m = df.iloc[114, 3]  
        Inversion = df.iloc[122, 2]  
        AMGCm = df.iloc[123, 2]  
        Facturacion_mes = df.iloc[125, 2]  
        Subsidio_mes = df.iloc[127, 2]  
        Tarifa_mes = df.iloc[129, 2]  

        fact_actua = ippm_1 / ipp_base
        
        Mp_m = Mp_0 * fact_actua
        Mc_m = Mc_0 * fact_actua
        Gc_m = Gc_0 * fact_actua

        datos_consolidados.append({
            'Archivo': archivo.name,
            'Departamento': depto,
            'Municipio': mpio,
            'Divipola': dane,
            'Radiacion': radiacion,
            'Tipo de Sistema': tipo_sist,
            'Almacenamiento': almacena,
            'Whd': whd,
            'IPP_base': ipp_base,
            'IPPm_1': ippm_1,
            'Factor_Actua': fact_actua,
            'AMGCnu_m': AMGCnu_m,
            'AMGCvi_m': AMGCvi_m,
            'Mp_m': Mp_m,
            'Mc_m': Mc_m,
            'Gc_m': Gc_m,
            'AMGCau_m': AMGCau_m,
            'AMGCnf_m': AMGCnf_m,
            'AMGCro_m': AMGCro_m,
            'Inversion': Inversion,
            'AMGCm': AMGCm,
            'Facturacion_mes': Facturacion_mes,
            'Subsidio_mes': Subsidio_mes,
            'Tarifa_mes': Tarifa_mes,
            'Año': año,
            'Mes': mes
        })

    if datos_consolidados:
        df_consolidado = pd.DataFrame(datos_consolidados)

        # Mostrar tabla en la app
        st.dataframe(df_consolidado)

        # Descargar Excel
        output = BytesIO()
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df_consolidado.to_excel(writer, index=False, sheet_name="Consolidado")
        output.seek(0)

        st.download_button(
            label="📥 Descargar Excel",
            data=output,
            file_name="consolidado.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )
    else:
        st.warning("⚠️ No se encontraron datos válidos para consolidar.")
