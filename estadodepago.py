import streamlit as st
import pandas as pd
import io

st.set_page_config(page_title="Cuadratura de Estados de Pago", layout="wide")
st.title("📊 Generador de Estados de Pago")

st.write("Sube los reportes para cruzar la información y generar el estado de pago del nuevo período.")

col1, col2 = st.columns(2)
with col1:
    file_prev = st.file_uploader("1️⃣ Sube el Reporte Anterior (Febrero)", type=['csv', 'xlsx'])
with col2:
    file_new = st.file_uploader("2️⃣ Sube el Reporte Nuevo (Acumulado a hoy)", type=['csv', 'xlsx'])

st.write("---")
st.subheader("💰 Datos para la Cuadratura")
col3, col4 = st.columns(2)
with col3:
    saldo_billetera = st.number_input("Saldo actual en Billetera ($)", value=14088.0, step=100.0)
with col4:
    linea_credito = st.number_input("Línea de Crédito Total ($)", value=1999999.0, step=100.0)

if file_prev and file_new:
    if st.button("🚀 Procesar Estado de Pago", type="primary"):
        try:
            # 1. Leer los archivos
            df_prev = pd.read_csv(file_prev) if file_prev.name.endswith('.csv') else pd.read_excel(file_prev)
            df_new = pd.read_csv(file_new) if file_new.name.endswith('.csv') else pd.read_excel(file_new)
            
            df_prev.columns = df_prev.columns.str.strip()
            df_new.columns = df_new.columns.str.strip()

            # 2. Llave Única: PNR + RUT + Monto
            df_prev['Llave_Unica'] = df_prev['Número PNR'].astype(str) + "_" + df_prev['No. Tarjeta de Identificación'].astype(str) + "_" + df_prev['Monto neto'].astype(str)
            df_new['Llave_Unica'] = df_new['Número PNR'].astype(str) + "_" + df_new['No. Tarjeta de Identificación'].astype(str) + "_" + df_new['Monto neto'].astype(str)

            # 3. Filtrar
            llaves_ya_cobradas = df_prev['Llave_Unica'].unique()
            df_resultado = df_new[~df_new['Llave_Unica'].isin(llaves_ya_cobradas)].copy()
            df_resultado = df_resultado.drop(columns=['Llave_Unica'])

            # 4. Calcular la cuadratura
            consumo_total = df_resultado['Monto neto'].sum()
            cuadratura = consumo_total + saldo_billetera

            # 5. Mostrar Resultados
            st.write("---")
            st.subheader("📋 Resultados de la Cuadratura")
            st.metric(label="Total Consumo Nuevo Período", value=f"${consumo_total:,.0f}")
            
            if round(cuadratura, 2) == round(linea_credito, 2):
                st.success(f"✅ ¡CUADRATURA EXACTA! El Consumo (${consumo_total:,.0f}) + Saldo en Billetera (${saldo_billetera:,.0f}) = Línea de Crédito (${linea_credito:,.0f}).")
            else:
                diferencia = linea_credito - cuadratura
                st.error(f"⚠️ ATENCIÓN: La suma da ${cuadratura:,.0f}, pero tu línea es ${linea_credito:,.0f}. Hay una diferencia de ${diferencia:,.0f}.")

            # 6. Preparar Excel
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                df_resultado.to_excel(writer, index=False, sheet_name='Nuevo_Estado_Pago')
            
            st.write("Vista previa de las transacciones:")
            st.dataframe(df_resultado)

            st.download_button(
                label="📥 Descargar Excel Listo",
                data=output.getvalue(),
                file_name="Nuevo_Estado_Pago.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
            
        except Exception as e:
            st.error(f"❌ Ocurrió un error: {e}")