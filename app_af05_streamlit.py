
import streamlit as st
import pandas as pd
import numpy as np
import io
import matplotlib.pyplot as plt

st.set_page_config(page_title='AF.05 – CAATs Salud Total', layout='wide')

st.title('AF.05 – CAATs: Conciliación ERP–Bancos & Benford')
st.caption('App demo para evidencias reproducibles (auditoría forense).')

st.sidebar.header('Entrada de datos')
uploaded = st.sidebar.file_uploader('Cargar Excel base (Anexos_Completos_SaludTotal_Cobranzas.xlsx)', type=['xlsx'])

def load_default():
    try:
        return pd.ExcelFile('Anexos_Completos_SaludTotal_Cobranzas.xlsx')
    except:
        return None

xl = None
if uploaded is not None:
    xl = pd.ExcelFile(uploaded)
else:
    xl = load_default()
    if xl is None:
        st.info('Carga el archivo Excel base para continuar.')
        st.stop()

# Leer hojas base
try:
    erp = pd.read_excel(xl, 'ERP_Report')
    bank = pd.read_excel(xl, 'Bank_Extract')
except Exception as e:
    st.error(f'No se pudieron leer las hojas ERP_Report / Bank_Extract: {e}')
    st.stop()

st.subheader('1) Datos base')
c1, c2 = st.columns(2)
with c1:
    st.markdown('**ERP_Report**')
    st.dataframe(erp, use_container_width=True)
with c2:
    st.markdown('**Bank_Extract**')
    st.dataframe(bank, use_container_width=True)

st.divider()

st.subheader('2) Conciliación ERP–Banco')
# Conciliación simple por "Cliente" (en un caso real, usar ID de recibo/transacción)
conc = erp.merge(bank[['Cliente','Monto Banco (USD)']], on='Cliente', how='left')
conc['Diferencia (USD)'] = conc['Monto ERP (USD)'] - conc['Monto Banco (USD)']

total_erp = conc['Monto ERP (USD)'].sum()
total_bank = conc['Monto Banco (USD)'].sum()
total_diff = conc['Diferencia (USD)'].sum()

m_val = st.sidebar.number_input('Materialidad (M)', value=40000, step=1000)
pm_val = st.sidebar.number_input('Performance Materiality (PM)', value=28000, step=1000)

c3, c4, c5 = st.columns(3)
c3.metric('Σ Monto ERP (USD)', f'{total_erp:,.2f}')
c4.metric('Σ Monto Banco (USD)', f'{total_bank:,.2f}')
c5.metric('Σ Diferencia (USD)', f'{total_diff:,.2f}')

# Señalización contra M/PM
alerta = '⚠️'
if total_diff >= m_val:
    st.warning(f'{alerta} La diferencia acumulada ({total_diff:,.2f}) **supera la Materialidad (M = {m_val:,.2f})**.')
elif total_diff >= pm_val:
    st.info(f'ℹ️ La diferencia acumulada ({total_diff:,.2f}) **supera la Performance Materiality (PM = {pm_val:,.2f})**.')
else:
    st.success('La diferencia acumulada está por debajo de PM y M.')

st.dataframe(conc, use_container_width=True)

# Descargas
def to_excel_bytes(df, sheet='Conciliacion'):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, sheet_name=sheet, index=False)
        ws = writer.sheets[sheet]
        last_row = len(df) + 1
        ws.write(last_row, 1, 'TOTAL')
        ws.write_formula(last_row, 2, f'=SUM(C2:C{last_row})')
        ws.write_formula(last_row, 3, f'=SUM(D2:D{last_row})')
        ws.write_formula(last_row, 4, f'=SUM(E2:E{last_row})')
    return output.getvalue()

st.download_button('Descargar conciliación (Excel)', data=to_excel_bytes(conc), file_name='AF05_conciliacion_resultados.xlsx')
st.download_button('Descargar conciliación (CSV)', data=conc.to_csv(index=False).encode('utf-8-sig'), file_name='AF05_conciliacion_resultados.csv')

st.divider()

st.subheader('3) Benford (1er dígito) sobre montos ERP')

def first_digit_series(values: pd.Series) -> pd.Series:
    def first_digit(x):
        try:
            x = abs(float(x))
        except:
            return np.nan
        if x == 0:
            return np.nan
        while x < 1:
            x *= 10
        return int(str(int(x))[0])
    return values.apply(first_digit)

def benford_expected(n: int) -> pd.Series:
    digs = np.arange(1, 10)
    probs = np.log10(1 + 1/digs)
    exp_counts = probs * n
    return pd.Series(exp_counts, index=np.arange(1,10))

s = first_digit_series(erp['Monto ERP (USD)']).dropna().astype(int)
obs = s.value_counts().sort_index()
for d in range(1,10):
    if d not in obs.index:
        obs.loc[d] = 0
obs = obs.sort_index()
exp = benford_expected(int(obs.sum()))

benford_df = pd.DataFrame({
    'Digito': list(range(1,10)),
    'Observado': [int(obs.get(d,0)) for d in range(1,10)],
    'Esperado (Benford)': [int(round(exp.get(d,0))) for d in range(1,10)]
})

c6, c7 = st.columns([1,1])
with c6:
    st.dataframe(benford_df, use_container_width=True)
with c7:
    fig, ax = plt.subplots()
    ax.bar(benford_df['Digito'] - 0.15, benford_df['Observado'], width=0.3, label='Observado')
    ax.bar(benford_df['Digito'] + 0.15, benford_df['Esperado (Benford)'], width=0.3, label='Esperado (Benford)')
    ax.set_xlabel('Primer dígito')
    ax.set_ylabel('Frecuencia')
    ax.set_title('AF.05 – Benford (1er dígito)')
    ax.legend()
    st.pyplot(fig)

# Descargar tabla Benford
def to_excel_bytes_df(df, sheet='Benford'):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        df.to_excel(writer, sheet_name=sheet, index=False)
    return output.getvalue()

st.download_button('Descargar tabla Benford (Excel)', data=to_excel_bytes_df(benford_df), file_name='AF05_benford_1er_digito.xlsx')

st.success('Listo. Esta app deja evidencia reproducible y cumple con el requerimiento de CAATs.')
