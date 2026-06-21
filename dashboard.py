import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
from datetime import datetime
from PIL import Image

# ----------------- FUNCIÓN DE FORMATEO COP -----------------
def formato_cop(valor):
    """Formatea un número en formato COP (Colombiano)"""
    if pd.isna(valor):
        return "$0"
    try:
        return f"${valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    except:
        return f"${valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

# ----------------- CONFIGURACIÓN -----------------
st.set_page_config(
    page_title="Dashboard Pacientes", 
    layout="wide",
    initial_sidebar_state="expanded"
)

# CSS para pantalla de 14"
st.markdown("""
    <style>
        .block-container {
            padding-top: 1.5rem;
            padding-bottom: 1rem;
            padding-left: 1.5rem;
            padding-right: 1.5rem;
        }
        div[data-testid="metric-container"] {
            padding: 1rem !important;
            margin: 0.3rem !important;
            background-color: #f8f9fa;
            border-radius: 10px;
            box-shadow: 0 1px 3px rgba(0,0,0,0.1);
        }
        div[data-testid="metric-container"] label {
            font-size: 1rem !important;
            font-weight: 600 !important;
        }
        div[data-testid="metric-container"] div {
            font-size: 2rem !important;
            font-weight: 700 !important;
        }
        h1 {
            font-size: 2.2rem !important;
            font-weight: 700 !important;
        }
        h2 {
            font-size: 1.6rem !important;
            font-weight: 600 !important;
        }
        h3 {
            font-size: 1.3rem !important;
            font-weight: 600 !important;
        }
        section[data-testid="stSidebar"] {
            width: 320px !important;
        }
        section[data-testid="stSidebar"] * {
            font-size: 0.95rem !important;
        }
        .stSelectbox div[data-baseweb="select"] {
            font-size: 1rem !important;
        }
        .stDataFrame {
            font-size: 14px !important;
        }
        .stButton button {
            padding: 0.4rem 1.2rem !important;
            font-size: 1rem !important;
        }
        .stTabs [data-baseweb="tab-list"] {
            gap: 1.5rem !important;
        }
        .stTabs [data-baseweb="tab"] {
            font-size: 1.1rem !important;
            padding: 0.5rem 1rem !important;
        }
        hr {
            margin: 1.5rem 0 !important;
        }
        .stCaption {
            font-size: 0.9rem !important;
        }
        .stButton button {
            width: 100% !important;
            background-color: #e74c3c !important;
            color: white !important;
            font-weight: 600 !important;
        }
        .stButton button:hover {
            background-color: #c0392b !important;
            color: white !important;
        }
        .logo-container {
            text-align: center;
            padding: 10px 0 20px 0;
        }
        .company-name {
            color: #2E86C1;
            font-size: 2rem;
            font-weight: 700;
            margin: 0;
            letter-spacing: 2px;
        }
        .company-subname {
            color: #1A5276;
            font-size: 1.2rem;
            font-weight: 500;
            margin: 0;
            letter-spacing: 4px;
        }
        .company-divider {
            margin: 10px 0;
            border: 1px solid #2E86C1;
        }
    </style>
""", unsafe_allow_html=True)

# ----------------- MOSTRAR LOGO EN SIDEBAR -----------------
try:
    logo = None
    for ext in ['.webp', '.png', '.jpg', '.jpeg']:
        try:
            logo = Image.open(f"logo{ext}")
            break
        except:
            continue
    if logo:
        st.sidebar.image(logo, use_container_width=True)
    else:
        raise Exception("No se encontró el logo")
except:
    st.sidebar.markdown("""
    <div class="logo-container">
        <h1 class="company-name">MEDICAL</h1>
        <h2 class="company-subname">SOLUTIONS</h2>
        <hr class="company-divider">
    </div>
    """, unsafe_allow_html=True)

st.sidebar.divider()

st.title("📊 Dashboard de Gestión de Pacientes")

# ----------------- CARGA DE DATOS -----------------
@st.cache_data
def cargar_datos():
    # Cargar datos principales
    df = pd.read_excel("muestra.xlsx", sheet_name="Hoja1")
    
    # Cargar diccionario CIE-10 (si existe el archivo)
    try:
        df_cie10 = pd.read_excel(
            "Descripcion_CIE10_tres_y_cuatro_caracteres_actualizado_26_08_15.xls",
            sheet_name="Hoja1"
        )
        df_cie10['COD_4'] = df_cie10['COD_4'].astype(str).str.strip()
        df_cie10['DESCRIPCION'] = df_cie10['DESCRIPCION CODIGOS DE CUATRO CARACTERES'].fillna('SIN DESCRIPCION')
        cie10_map = dict(zip(df_cie10['COD_4'], df_cie10['DESCRIPCION']))
        print("✅ Diccionario CIE-10 cargado exitosamente")
    except FileNotFoundError:
        # Si no existe el archivo, usar un mapeo básico
        print("⚠️ Archivo CIE-10 no encontrado, usando mapeo básico")
        cie10_map = {}
    
    # Limpiar nombres
    df.columns = df.columns.str.strip()
    
    # Convertir fecha
    df['Fecha Entrega'] = pd.to_datetime(df['Fecha Entrega'], errors='coerce')
    
    # Mapeo de meses
    meses_map = {
        1: 'Enero', 2: 'Febrero', 3: 'Marzo', 4: 'Abril',
        5: 'Mayo', 6: 'Junio', 7: 'Julio', 8: 'Agosto',
        9: 'Septiembre', 10: 'Octubre', 11: 'Noviembre', 12: 'Diciembre'
    }
    
    df['AÑO'] = df['Fecha Entrega'].dt.year
    df['MES'] = df['Fecha Entrega'].dt.month
    df['MES_NOMBRE'] = df['MES'].map(meses_map)
    
    # Limpiar diagnósticos
    df['DiagPrincipal'] = df['DiagPrincipal'].fillna('SIN DIAGNOSTICO')
    df['DiagRel1'] = df['DiagRel1'].fillna('SIN DIAGNOSTICO RELACIONADO')
    
    # Aplicar mapeo CIE-10
    df['DiagPrincipal_NOMBRE'] = df['DiagPrincipal'].map(cie10_map)
    df['DiagPrincipal_NOMBRE'] = df['DiagPrincipal_NOMBRE'].fillna(df['DiagPrincipal'])
    
    df['DiagRel1_NOMBRE'] = df['DiagRel1'].map(cie10_map)
    df['DiagRel1_NOMBRE'] = df['DiagRel1_NOMBRE'].fillna(df['DiagRel1'])
    
    # Calcular valor facturado (ValorVenta * Cant_Ent)
    df['VALOR_FACTURADO'] = df['ValorVenta'] * df['Cant_Ent']
    
    return df

df = cargar_datos()
df = df.dropna(subset=['Fecha Entrega'])

# ----------------- INICIALIZAR SESSION STATE -----------------
if 'filtros' not in st.session_state:
    st.session_state.filtros = {
        'año': 'TODOS',
        'mes_inicio': 'TODOS',
        'mes_fin': 'TODOS',
        'ips': 'TODAS',
        'medico': 'TODOS',
        'diagnostico': 'TODOS',
        'genero': 'TODOS',
        'medicamento': 'TODOS',
        'municipio': 'TODOS'
    }

# ----------------- FILTROS GLOBALES (BARRA LATERAL) -----------------
st.sidebar.header("🔎 Filtros Globales")

# ---- Botón de reinicio de filtros ----
if st.sidebar.button("🔄 Reiniciar todos los filtros", use_container_width=True):
    st.cache_data.clear()
    st.rerun()

st.sidebar.divider()

# 1. Filtro de Año
años_disponibles = ['TODOS'] + sorted(df['AÑO'].dropna().unique().astype(int).tolist())
año_seleccionado = st.sidebar.selectbox("📅 Año", años_disponibles)

# 2. Filtro de Rango de Meses
st.sidebar.subheader("📆 Rango de Meses")
meses = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 
         'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']
col_mes1, col_mes2 = st.sidebar.columns(2)
with col_mes1:
    mes_inicio = st.selectbox("Desde", ['TODOS'] + meses, index=0, key='mes_ini')
with col_mes2:
    mes_fin = st.selectbox("Hasta", ['TODOS'] + meses, index=0, key='mes_fin')

# 3. Filtro de IPS
ips_list = ['TODAS'] + sorted(df['Ips'].dropna().unique().tolist())
ips_seleccionada = st.sidebar.selectbox("🏥 IPS", ips_list)

# 4. Filtro de Médico
medicos_list = ['TODOS'] + sorted(df['Medico2'].dropna().unique().tolist())
medico_seleccionado = st.sidebar.selectbox("👨‍⚕️ Médico", medicos_list)

# 5. Filtro de Diagnóstico (Nombres completos)
diagnosticos_list = ['TODOS'] + sorted(df['DiagPrincipal_NOMBRE'].dropna().unique().tolist())
diagnostico_seleccionado = st.sidebar.selectbox("🩺 Diagnóstico Principal", diagnosticos_list)

# 6. Filtro de Género
generos_list = ['TODOS', 'Femenino (F)', 'Masculino (M)']
genero_seleccionado = st.sidebar.selectbox("🚻 Género", generos_list)

# 7. Filtro de Medicamento
st.sidebar.subheader("💊 Medicamento")
medicamentos_list = ['TODOS'] + sorted(df['Descripcion medicamento2'].dropna().unique().tolist())
medicamento_seleccionado = st.sidebar.selectbox("Seleccionar Medicamento", medicamentos_list)

# 8. Filtro de Municipio
municipios_list = ['TODOS'] + sorted(df['Municipio'].dropna().unique().tolist())
municipio_seleccionado = st.sidebar.selectbox("🏙️ Municipio", municipios_list)

# ----------------- APLICAR FILTROS -----------------
df_filtrado = df.copy()

if año_seleccionado != 'TODOS':
    df_filtrado = df_filtrado[df_filtrado['AÑO'] == int(año_seleccionado)]

if mes_inicio != 'TODOS' and mes_fin != 'TODOS':
    mes_inicio_num = meses.index(mes_inicio) + 1
    mes_fin_num = meses.index(mes_fin) + 1
    df_filtrado = df_filtrado[(df_filtrado['MES'] >= mes_inicio_num) & 
                               (df_filtrado['MES'] <= mes_fin_num)]
elif mes_inicio != 'TODOS':
    mes_inicio_num = meses.index(mes_inicio) + 1
    df_filtrado = df_filtrado[df_filtrado['MES'] >= mes_inicio_num]
elif mes_fin != 'TODOS':
    mes_fin_num = meses.index(mes_fin) + 1
    df_filtrado = df_filtrado[df_filtrado['MES'] <= mes_fin_num]

if ips_seleccionada != 'TODAS':
    df_filtrado = df_filtrado[df_filtrado['Ips'] == ips_seleccionada]

if medico_seleccionado != 'TODOS':
    df_filtrado = df_filtrado[df_filtrado['Medico2'] == medico_seleccionado]

if diagnostico_seleccionado != 'TODOS':
    df_filtrado = df_filtrado[df_filtrado['DiagPrincipal_NOMBRE'] == diagnostico_seleccionado]

if genero_seleccionado == 'Femenino (F)':
    df_filtrado = df_filtrado[df_filtrado['Genero'] == 'F']
elif genero_seleccionado == 'Masculino (M)':
    df_filtrado = df_filtrado[df_filtrado['Genero'] == 'M']

if medicamento_seleccionado != 'TODOS':
    df_filtrado = df_filtrado[df_filtrado['Descripcion medicamento2'] == medicamento_seleccionado]

if municipio_seleccionado != 'TODOS':
    df_filtrado = df_filtrado[df_filtrado['Municipio'] == municipio_seleccionado]

# ----------------- MOSTRAR FILTROS ACTIVOS -----------------
st.sidebar.divider()
st.sidebar.caption("🔹 Filtros activos:")
filtros_activos = []
if año_seleccionado != 'TODOS':
    filtros_activos.append(f"Año: {año_seleccionado}")
if ips_seleccionada != 'TODAS':
    filtros_activos.append(f"IPS: {ips_seleccionada}")
if medico_seleccionado != 'TODOS':
    filtros_activos.append(f"Médico: {medico_seleccionado}")
if diagnostico_seleccionado != 'TODOS':
    filtros_activos.append(f"Diagnóstico: {diagnostico_seleccionado[:50]}..." if len(diagnostico_seleccionado) > 50 else f"Diagnóstico: {diagnostico_seleccionado}")
if genero_seleccionado != 'TODOS':
    filtros_activos.append(f"Género: {genero_seleccionado}")
if medicamento_seleccionado != 'TODOS':
    medicamento_corto = medicamento_seleccionado[:40] + "..." if len(medicamento_seleccionado) > 40 else medicamento_seleccionado
    filtros_activos.append(f"Medicamento: {medicamento_corto}")
if municipio_seleccionado != 'TODOS':
    filtros_activos.append(f"Municipio: {municipio_seleccionado}")

if filtros_activos:
    for f in filtros_activos:
        st.sidebar.write(f"• {f}")
else:
    st.sidebar.write("• Ninguno (todos los datos)")

# ----------------- MÉTRICAS GLOBALES -----------------
st.subheader("📈 Resumen General")

col1, col2, col3, col4 = st.columns(4)

with col1:
    total_pacientes = df_filtrado['Identificacion'].nunique()
    st.metric("👥 Pacientes Únicos", f"{total_pacientes:,}")
    total_entregas = df_filtrado.shape[0]
    st.metric("📦 Total Entregas", f"{total_entregas:,}")

with col2:
    total_ips = df_filtrado['Ips'].nunique()
    st.metric("🏥 IPS", f"{total_ips:,}")
    total_medicos = df_filtrado['Medico2'].nunique()
    st.metric("👨‍⚕️ Médicos", f"{total_medicos:,}")

with col3:
    total_suspendidos = df_filtrado[df_filtrado['Suspendido'] == -1]['Identificacion'].nunique()
    st.metric("⛔ Suspendidos", f"{total_suspendidos:,}")
    total_actas = df_filtrado['Acta'].nunique()
    st.metric("📋 Actas", f"{total_actas:,}")

with col4:
    total_facturado = df_filtrado['VALOR_FACTURADO'].sum()
    st.metric("💰 Valor Facturado", formato_cop(total_facturado))
    promedio_entregas = total_entregas / total_pacientes if total_pacientes > 0 else 0
    st.metric("📊 Prom. Entregas/Pac", f"{promedio_entregas:.1f}")

st.divider()

# ----------------- PESTAÑAS -----------------
tab1, tab2, tab3, tab4, tab5 = st.tabs([
    "📊 Resumen General", 
    "👥 Pacientes", 
    "🩺 Diagnósticos", 
    "📦 Entregas", 
    "⛔ Suspensión"
])

# ==================== TAB 1: RESUMEN GENERAL ====================
with tab1:
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("📈 Pacientes Mensuales")
        mensual = df_filtrado.groupby('MES').agg({
            'Identificacion': 'nunique',
            'MES_NOMBRE': 'first'
        }).reset_index()
        mensual = mensual.sort_values('MES')
        mensual['MES'] = mensual['MES_NOMBRE']
        
        if not mensual.empty:
            fig1 = px.line(mensual, x='MES', y='Identificacion', markers=True, 
                           title='Pacientes únicos por mes',
                           color_discrete_sequence=['#2E86C1'])
            fig1.update_layout(
                height=350,
                margin=dict(l=40, r=30, t=50, b=40),
                font=dict(size=12)
            )
            st.plotly_chart(fig1, use_container_width=True)
        else:
            st.info("No hay datos para mostrar")
    
    with col2:
        st.subheader("📦 Entregas Mensuales")
        entregas_mes = df_filtrado.groupby('MES').agg({
            'Fecha Entrega': 'count',
            'MES_NOMBRE': 'first'
        }).reset_index()
        entregas_mes.columns = ['MES_NUM', 'ENTREGAS', 'MES']
        entregas_mes = entregas_mes.sort_values('MES_NUM')
        
        if not entregas_mes.empty:
            fig2 = px.bar(entregas_mes, x='MES', y='ENTREGAS', 
                          title='Volumen de entregas por mes',
                          color_discrete_sequence=['#2980B9'])
            fig2.update_layout(
                height=350,
                margin=dict(l=40, r=30, t=50, b=40),
                font=dict(size=12)
            )
            st.plotly_chart(fig2, use_container_width=True)
        else:
            st.info("No hay datos para mostrar")
    
    # Comparativa
    if not mensual.empty and not entregas_mes.empty:
        st.subheader("📊 Comparativa Pacientes vs Entregas")
        meses_orden = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 
                       'Julio', 'Agosto', 'Septiembre', 'Octubre', 'Noviembre', 'Diciembre']
        
        comparativa = pd.DataFrame({'MES': meses_orden})
        comparativa['PACIENTES'] = 0
        comparativa['ENTREGAS'] = 0
        
        for idx, row in mensual.iterrows():
            if row['MES_NOMBRE'] in comparativa['MES'].values:
                comparativa.loc[comparativa['MES'] == row['MES_NOMBRE'], 'PACIENTES'] = row['Identificacion']
        
        for idx, row in entregas_mes.iterrows():
            if row['MES'] in comparativa['MES'].values:
                comparativa.loc[comparativa['MES'] == row['MES'], 'ENTREGAS'] = row['ENTREGAS']
        
        fig3 = go.Figure()
        fig3.add_trace(go.Bar(x=comparativa['MES'], y=comparativa['ENTREGAS'], 
                              name='Entregas', marker_color='#3498DB'))
        fig3.add_trace(go.Scatter(x=comparativa['MES'], y=comparativa['PACIENTES'], 
                                  name='Pacientes Únicos', mode='lines+markers',
                                  line=dict(color='#E74C3C', width=3)))
        fig3.update_layout(
            title='Entregas vs Pacientes Únicos por mes',
            height=300,
            margin=dict(l=40, r=30, t=50, b=40),
            font=dict(size=12),
            legend=dict(orientation='h', yanchor='bottom', y=1.02, xanchor='center', x=0.5)
        )
        st.plotly_chart(fig3, use_container_width=True)
    
    # Valor Facturado Mensual
    st.subheader("💰 Evolución del Valor Facturado")
    facturado_mes = df_filtrado.groupby('MES').agg({
        'VALOR_FACTURADO': 'sum',
        'MES_NOMBRE': 'first'
    }).reset_index()
    facturado_mes = facturado_mes.sort_values('MES')
    facturado_mes['MES'] = facturado_mes['MES_NOMBRE']
    
    if not facturado_mes.empty:
        fig_fact = px.bar(facturado_mes, x='MES', y='VALOR_FACTURADO',
                          title='Valor facturado por mes',
                          color_discrete_sequence=['#27AE60'])
        fig_fact.update_layout(
            height=300,
            margin=dict(l=40, r=30, t=50, b=40),
            font=dict(size=12),
            yaxis=dict(tickprefix='$', tickformat=',.0f')
        )
        st.plotly_chart(fig_fact, use_container_width=True)
        
        with st.expander("📋 Detalle de facturación mensual", expanded=False):
            fact_detalle = facturado_mes[['MES', 'VALOR_FACTURADO']].copy()
            fact_detalle['VALOR_FACTURADO'] = fact_detalle['VALOR_FACTURADO'].apply(formato_cop)
            fact_detalle.columns = ['Mes', 'Valor Facturado']
            st.dataframe(fact_detalle, use_container_width=True)
    else:
        st.info("No hay datos para mostrar")

# ==================== TAB 2: PACIENTES ====================
with tab2:
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("🏥 Pacientes por IPS")
        ips = df_filtrado.groupby('Ips').agg({
            'Identificacion': 'nunique',
            'VALOR_FACTURADO': 'sum'
        }).reset_index()
        ips.columns = ['IPS', 'PACIENTES', 'FACTURADO']
        ips = ips.sort_values('PACIENTES', ascending=False).head(10)
        
        if not ips.empty:
            fig4 = px.bar(ips, x='IPS', y='PACIENTES', color='IPS',
                          title='Top 10 IPS con más pacientes')
            fig4.update_layout(
                height=380,
                margin=dict(l=40, r=30, t=50, b=40),
                font=dict(size=12),
                showlegend=False
            )
            st.plotly_chart(fig4, use_container_width=True)
            
            with st.expander("💰 Facturación por IPS", expanded=False):
                ips_fact = ips[['IPS', 'PACIENTES', 'FACTURADO']].copy()
                ips_fact['FACTURADO'] = ips_fact['FACTURADO'].apply(formato_cop)
                st.dataframe(ips_fact, use_container_width=True)
        else:
            st.info("No hay datos para mostrar")
    
    with col2:
        st.subheader("👨‍⚕️ Pacientes por Médico")
        medicos = df_filtrado.groupby('Medico2').agg({
            'Identificacion': 'nunique',
            'VALOR_FACTURADO': 'sum'
        }).reset_index()
        medicos.columns = ['MEDICO', 'PACIENTES', 'FACTURADO']
        medicos = medicos.sort_values('PACIENTES', ascending=False).head(10)
        
        if not medicos.empty:
            fig5 = px.bar(medicos, x='MEDICO', y='PACIENTES', color='MEDICO',
                          title='Top 10 Médicos con más pacientes')
            fig5.update_layout(
                height=380,
                margin=dict(l=40, r=30, t=50, b=40),
                font=dict(size=12),
                showlegend=False
            )
            st.plotly_chart(fig5, use_container_width=True)
            
            with st.expander("💰 Facturación por Médico", expanded=False):
                med_fact = medicos[['MEDICO', 'PACIENTES', 'FACTURADO']].copy()
                med_fact['FACTURADO'] = med_fact['FACTURADO'].apply(formato_cop)
                st.dataframe(med_fact, use_container_width=True)
        else:
            st.info("No hay datos para mostrar")
    
    # Género
    st.subheader("🚻 Distribución por Género")
    genero = df_filtrado['Genero'].value_counts().reset_index()
    genero.columns = ['Género', 'Cantidad']
    genero['Género'] = genero['Género'].map({'F': 'Femenino', 'M': 'Masculino'}).fillna('Otro')
    
    if not genero.empty:
        col1, col2, col3 = st.columns([1, 2, 1])
        with col2:
            fig6 = px.pie(genero, values='Cantidad', names='Género', 
                          title='Distribución de pacientes por género',
                          color_discrete_sequence=['#E74C3C', '#3498DB', '#95A5A6'],
                          hole=0.3)
            fig6.update_traces(textposition='inside', textinfo='percent+label', textfont_size=14)
            fig6.update_layout(height=350, margin=dict(l=20, r=20, t=50, b=20))
            st.plotly_chart(fig6, use_container_width=True)
    else:
        st.info("No hay datos para mostrar")

# ==================== TAB 3: DIAGNÓSTICOS ====================
with tab3:
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("🩺 Diagnósticos Principales")
        diag = df_filtrado['DiagPrincipal_NOMBRE'].value_counts().reset_index()
        diag.columns = ['Diagnóstico', 'Cantidad']
        diag = diag.head(12)
        
        if not diag.empty:
            fig7 = px.pie(diag, values='Cantidad', names='Diagnóstico', 
                          title='Top 12 diagnósticos principales',
                          hole=0.3)
            fig7.update_traces(textposition='inside', textinfo='percent+label', textfont_size=10)
            fig7.update_layout(height=380, margin=dict(l=20, r=20, t=50, b=20))
            st.plotly_chart(fig7, use_container_width=True)
        else:
            st.info("No hay datos para mostrar")
    
    with col2:
        st.subheader("🔗 Diagnósticos Relacionados")
        rel = df_filtrado['DiagRel1_NOMBRE'].value_counts().reset_index()
        rel.columns = ['Diagnóstico Relacionado', 'Cantidad']
        rel = rel.head(10)
        
        if not rel.empty:
            fig8 = px.bar(rel, x='Diagnóstico Relacionado', y='Cantidad', 
                          title='Top 10 diagnósticos relacionados',
                          color_discrete_sequence=['#27AE60'])
            fig8.update_layout(
                xaxis_tickangle=45,
                height=380,
                margin=dict(l=40, r=30, t=50, b=40),
                font=dict(size=11),
                showlegend=False
            )
            st.plotly_chart(fig8, use_container_width=True)
        else:
            st.info("No hay datos para mostrar")
    
    # Tabla de diagnósticos
    st.subheader("📋 Detalle de diagnósticos")
    with st.expander("Ver todos los diagnósticos", expanded=False):
        diagnostico_detalle = df_filtrado.groupby('DiagPrincipal_NOMBRE').agg({
            'Identificacion': 'nunique',
            'Fecha Entrega': 'count',
            'VALOR_FACTURADO': 'sum'
        }).reset_index()
        diagnostico_detalle.columns = ['Diagnóstico', 'Pacientes Únicos', 'Entregas', 'Facturado']
        diagnostico_detalle = diagnostico_detalle.sort_values('Pacientes Únicos', ascending=False)
        diagnostico_detalle['Facturado'] = diagnostico_detalle['Facturado'].apply(formato_cop)
        st.dataframe(diagnostico_detalle, use_container_width=True, height=400)

# ==================== TAB 4: ENTREGAS ====================
with tab4:
    st.subheader("📊 Análisis de Entregas")
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("💊 Medicamentos más usados")
        medicamentos_top = df_filtrado['Descripcion medicamento2'].value_counts().reset_index()
        medicamentos_top.columns = ['Medicamento', 'Cantidad']
        medicamentos_top = medicamentos_top.head(8)
        
        if not medicamentos_top.empty:
            medicamentos_top['Medicamento'] = medicamentos_top['Medicamento'].apply(
                lambda x: x[:40] + '...' if len(x) > 40 else x
            )
            fig9 = px.bar(medicamentos_top, x='Medicamento', y='Cantidad',
                          title='Top 8 medicamentos más entregados',
                          color='Medicamento',
                          color_discrete_sequence=px.colors.qualitative.Set2)
            fig9.update_layout(
                height=340,
                xaxis_tickangle=45,
                margin=dict(l=40, r=30, t=50, b=40),
                font=dict(size=11),
                showlegend=False
            )
            st.plotly_chart(fig9, use_container_width=True)
        else:
            st.info("No hay datos para mostrar")
    
    with col2:
        st.subheader("🧪 Frascos por Paciente")
        frascos_por_paciente = df_filtrado.groupby('Identificacion')['Cant_Ent'].sum().reset_index()
        frascos_por_paciente.columns = ['Paciente', 'Frascos']
        
        if not frascos_por_paciente.empty:
            fig10 = px.histogram(frascos_por_paciente, x='Frascos', nbins=20,
                                 title='Distribución de frascos entregados',
                                 color_discrete_sequence=['#8E44AD'])
            fig10.update_layout(
                xaxis_title="Cantidad de frascos",
                yaxis_title="Número de pacientes",
                height=340,
                margin=dict(l=40, r=30, t=50, b=40),
                font=dict(size=12),
                showlegend=False
            )
            st.plotly_chart(fig10, use_container_width=True)
        else:
            st.info("No hay datos para mostrar")
    
    # Top facturación por medicamento
    st.subheader("💰 Top Medicamentos por Facturación")
    facturacion_medicamentos = df_filtrado.groupby('Descripcion medicamento2').agg({
        'VALOR_FACTURADO': 'sum',
        'Cant_Ent': 'sum'
    }).reset_index()
    facturacion_medicamentos.columns = ['Medicamento', 'Facturado', 'Frascos']
    facturacion_medicamentos = facturacion_medicamentos.sort_values('Facturado', ascending=False).head(10)
    
    facturacion_medicamentos['Medicamento'] = facturacion_medicamentos['Medicamento'].apply(
        lambda x: x[:45] + '...' if len(x) > 45 else x
    )
    
    if not facturacion_medicamentos.empty:
        fig_fact_med = px.bar(facturacion_medicamentos, x='Medicamento', y='Facturado',
                              title='Top 10 medicamentos por facturación',
                              color='Frascos',
                              color_continuous_scale='Blues')
        fig_fact_med.update_layout(
            height=350,
            xaxis_tickangle=45,
            margin=dict(l=40, r=30, t=50, b=40),
            font=dict(size=11),
            yaxis=dict(tickprefix='$', tickformat=',.0f')
        )
        st.plotly_chart(fig_fact_med, use_container_width=True)
        
        with st.expander("📋 Detalle de facturación por medicamento", expanded=False):
            fact_med_detalle = facturacion_medicamentos.copy()
            fact_med_detalle['Facturado'] = fact_med_detalle['Facturado'].apply(formato_cop)
            st.dataframe(fact_med_detalle, use_container_width=True)
    else:
        st.info("No hay datos para mostrar")
    
    # Estadísticas de frascos
    if not frascos_por_paciente.empty:
        st.subheader("📊 Estadísticas de Frascos")
        col1, col2, col3, col4 = st.columns(4)
        with col1:
            st.metric("📊 Promedio", f"{frascos_por_paciente['Frascos'].mean():.1f}")
        with col2:
            st.metric("📈 Máximo", f"{frascos_por_paciente['Frascos'].max():.0f}")
        with col3:
            st.metric("📉 Mínimo", f"{frascos_por_paciente['Frascos'].min():.0f}")
        with col4:
            st.metric("📊 Mediana", f"{frascos_por_paciente['Frascos'].median():.1f}")

# ==================== TAB 5: SUSPENSIÓN ====================
with tab5:
    suspendidos_df = df_filtrado[df_filtrado['Suspendido'] == -1]
    
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("⛔ Suspendidos Mensuales")
        mensual_sus = suspendidos_df.groupby('MES').agg({
            'Identificacion': 'nunique',
            'MES_NOMBRE': 'first'
        }).reset_index()
        mensual_sus = mensual_sus.sort_values('MES')
        mensual_sus['MES'] = mensual_sus['MES_NOMBRE']
        
        if not mensual_sus.empty:
            fig11 = px.bar(mensual_sus, x='MES', y='Identificacion', 
                           title='Pacientes suspendidos por mes',
                           color_discrete_sequence=['#E74C3C'])
            fig11.update_layout(
                height=350,
                margin=dict(l=40, r=30, t=50, b=40),
                font=dict(size=12),
                showlegend=False
            )
            st.plotly_chart(fig11, use_container_width=True)
        else:
            st.info("✅ No hay pacientes suspendidos en este período")
    
    with col2:
        st.subheader("📊 Comparativa Activos vs Suspendidos")
        total_pacientes_tab = df_filtrado['Identificacion'].nunique()
        total_suspendidos_tab = suspendidos_df['Identificacion'].nunique()
        total_activos = total_pacientes_tab - total_suspendidos_tab
        
        comparativa_sus = pd.DataFrame({
            'Estado': ['Activos', 'Suspendidos'],
            'Cantidad': [total_activos, total_suspendidos_tab]
        })
        
        if comparativa_sus['Cantidad'].sum() > 0:
            fig12 = px.pie(comparativa_sus, values='Cantidad', names='Estado',
                           title='Proporción de pacientes activos vs suspendidos',
                           color_discrete_sequence=['#27AE60', '#E74C3C'],
                           hole=0.3)
            fig12.update_traces(textposition='inside', textinfo='percent+label', textfont_size=16)
            fig12.update_layout(height=350, margin=dict(l=20, r=20, t=50, b=20))
            st.plotly_chart(fig12, use_container_width=True)
        else:
            st.info("No hay datos para mostrar")
    
    if not suspendidos_df.empty:
        st.subheader("📋 Detalle de pacientes suspendidos")
        with st.expander("Ver lista de pacientes suspendidos", expanded=False):
            detalle_sus = suspendidos_df.groupby(['Identificacion', 'Paciente', 'Medico2', 'DiagPrincipal_NOMBRE']).agg({
                'Fecha Entrega': 'count'
            }).reset_index()
            detalle_sus.columns = ['Identificación', 'Paciente', 'Médico', 'Diagnóstico', 'Entregas']
            detalle_sus = detalle_sus.sort_values('Entregas', ascending=False)
            st.dataframe(detalle_sus, use_container_width=True, height=300)

# ----------------- FOOTER -----------------
st.divider()
st.caption(f"📅 Datos filtrados: {df_filtrado.shape[0]:,} registros | {df_filtrado['Identificacion'].nunique():,} pacientes únicos | {df_filtrado['Acta'].nunique():,} actas | {formato_cop(df_filtrado['VALOR_FACTURADO'].sum())} facturado | Dashboard con Streamlit")

# Botón de descarga
csv = df_filtrado.to_csv(index=False).encode('utf-8')
st.sidebar.download_button(
    label="📥 Descargar datos filtrados (CSV)",
    data=csv,
    file_name=f'datos_filtrados_{año_seleccionado if año_seleccionado != "TODOS" else "todos"}.csv',
    mime='text/csv',
)

st.sidebar.divider()
st.sidebar.caption(f"📊 Registros: {df_filtrado.shape[0]:,}")
st.sidebar.caption(f"👥 Pacientes: {df_filtrado['Identificacion'].nunique():,}")
st.sidebar.caption(f"📋 Actas: {df_filtrado['Acta'].nunique():,}")
st.sidebar.caption(f"💰 Facturado: {formato_cop(df_filtrado['VALOR_FACTURADO'].sum())}")