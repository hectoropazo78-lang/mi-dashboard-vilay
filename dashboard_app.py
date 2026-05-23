import streamlit as st
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import os

# --- Page Config ---
st.set_page_config(page_title="Action Board - VILAY", page_icon="🚨", layout="wide", initial_sidebar_state="expanded")

# --- Dark Mode Styling ---
st.markdown("""
<style>
    /* Global Background and Text */
    .stApp {
        background-color: #0E1117;
        color: #FAFAFA;
    }
    
    /* KPI Cards */
    .kpi-card {
        background-color: #1E2127;
        padding: 15px 10px;
        border-radius: 8px;
        border-left: 4px solid #00F0FF; /* Neon blue accent */
        box-shadow: 0 4px 6px rgba(0,0,0,0.3);
        margin-bottom: 20px;
        text-align: center;
        display: flex;
        flex-direction: column;
        justify-content: center;
        align-items: center;
    }
    .kpi-title {
        font-size: 13px;
        color: #A0AAB5;
        text-transform: uppercase;
        letter-spacing: 1px;
        text-align: center;
        width: 100%;
    }
    .kpi-value {
        font-size: 26px;
        font-weight: 700;
        margin: 8px 0;
        color: #FFFFFF;
        text-align: center;
        white-space: nowrap;
        overflow: hidden;
        text-overflow: ellipsis;
        width: 100%;
    }
    .kpi-variance {
        font-size: 13px;
        font-weight: bold;
        text-align: center;
        width: 100%;
    }
    .positive { color: #00FF85; } /* Neon Green */
    .negative { color: #FF003C; } /* Neon Red */
    
    /* Headers */
    h1, h2, h3, h4, h5 {
        color: #FFFFFF !important;
    }
    
    /* Section Dividers */
    hr {
        border-color: #333 !important;
    }
</style>
""", unsafe_allow_html=True)

import os
import shutil

promo_original = "Ac Promo.xlsx"
promo_mtime = os.path.getmtime(promo_original) if os.path.exists(promo_original) else 0

# --- Load Data ---
@st.cache_data
def load_data(p_mtime):
    base_dir = "."
    parquet_path = os.path.join(base_dir, "ventas_consolidadas.parquet")
    if not os.path.exists(parquet_path):
        st.error(f"No se encontró el archivo de datos: {parquet_path}. Por favor espera a que termine el script de preparación.")
        st.stop()
    df = pd.read_parquet(parquet_path)
    df['Year'] = df['Fecha'].dt.year
    df['Month'] = df['Fecha'].dt.month
    df['En Promo'] = False
    
    # Remove any category containing 'carne' (case insensitive)
    if '(I) CATEGORÍA' in df.columns:
        df = df[~df['(I) CATEGORÍA'].str.lower().str.contains('carne', na=False)]
        
    # Abbreviate Gestor names to save space
    def abreviar_nombre(nombre):
        if pd.isna(nombre) or not isinstance(nombre, str):
            return str(nombre)
        partes = nombre.strip().split()
        if len(partes) > 1:
            return f"{partes[0]} {partes[1][0]}."
        return nombre
        
    if '(T2) Gestor' in df.columns:
        df['(T2) Gestor'] = df['(T2) Gestor'].apply(abreviar_nombre)

    # --- TAG PROMO UNITS ---
    original_path = os.path.join(base_dir, "Ac Promo.xlsx")
    temp_path = os.path.join(base_dir, "~Ac_Promo_cache.xlsx")
    
    if os.path.exists(original_path):
        try:
            shutil.copyfile(original_path, temp_path)
            df_promo = pd.read_excel(temp_path, skiprows=7)
            
            promo_mapping = {
                'CREMA ALTERNATIVE CLASICA': '80200 CREMA VILAY CLASICA 200ML',
                'VILAY ARROZ ORIGINAL 1LT': '70 BEB ARROZ VILAY ORIGINAL 1L',
                'VILAY ALMENDRA VAINILLA 1': '74 BEB ALMENDRA VILAY VAINI 1L',
                'VILAY ALMENDRAS SIN AZUCA': '75 BEB ALMENDRA VILAY ORIGINAL S/AZ 1L',
                'VILAY ALMENDRA CHOCOLATE': '76 BEB ALMENDRA VILAY CHOCOLATE 1L',
                'VILAY ALMENDRAS ORIGINAL': '73 BEB ALMENDRA VILAY ORIGINAL 1L',
                'VILAY WILK TE CHAI': '64330 BEBIDA VEGETAL VILAY WILK TE CHAI 330ML',
                'DULCE SIN LECHE 400G': '94401 DULCE SIN LACTOSA ALTERNATIVE 400GRS',
                'VILAY WILK CHOCOLATE 1LT': '61 BEBIDA VEGETAL VILAY WILK CHOCOLATE 1LT',
                'VILAY WILK CAPUCCINO VAIN': '62330 BEBIDA VEGETAL VILAY WILK CAPUCCINO VAINILLA FRANCESA 330ML',
                'VILAY WILK ORIGINAL SIN A': '60 BEBIDA VEGETAL VILAY WILK ORIGINAL SIN AZUCAR 1LT',
                'VILAY COCO ORIGINAL 1LT': '78 BEB COCO VILAY ORIGINAL 1L',
                'VILAY COCO SIN AZUCAR 1LT': '77 BEB COCO VILAY ORIGINAL S/AZ 1L',
                'VILAY WILK CARAMEL CAPUCC': '63330 BEBIDA VEGETAL VILAY WILK CARAMEL CAPUCCINO 330ML',
                'VILAY COCO CHOCOLATE 1LT': '79 BEB COCO VILAY CHOCOLATE 1L'
            }
            
            formato_mapping = {
                'LIDER': ['Hiper Lider', 'LIDER'],
                'EXPRESS': ['Express de Lider', 'Express400', 'EXPRESS'],
                'BOD ACUENTA': ['aCuenta', 'BOD ACUENTA']
            }
            wm_cadenas = ['Hiper Lider', 'Express de Lider', 'Express400', 'aCuenta', 'LIDER', 'EXPRESS', 'BOD ACUENTA']
            
            if 'Formato' not in df_promo.columns:
                df_promo['Formato'] = 'WALMART TOTAL'
                
            unique_promos = df_promo[['AC', 'Desc', 'Fecha Inicio', 'Fecha Final', 'Formato']].drop_duplicates()
            
            for _, row in unique_promos.iterrows():
                if pd.isna(row['Fecha Inicio']) or pd.isna(row['Fecha Final']): continue
                desc = row['Desc']
                if desc not in promo_mapping: continue
                
                prod_name = promo_mapping[desc]
                start = row['Fecha Inicio']
                end = row['Fecha Final']
                formato = str(row['Formato']).strip().upper()
                
                target_cadenas = formato_mapping.get(formato, wm_cadenas)
                
                mask = (df['(I) Producto Interno'] == prod_name) & \
                       (df['(L) Cadena'].isin(target_cadenas)) & \
                       (df['Fecha'] >= start) & (df['Fecha'] <= end)
                       
                df.loc[mask, 'En Promo'] = True
        except Exception as e:
            pass
            
    return df

df = load_data(promo_mtime)

# LIMPIEZA DE "Sin Información" Y "Sin I." (Dado que tienen Venta $0, se excluyen para no ensuciar los gráficos)
cols_to_clean = ['(T2) Gestor', '(I) CATEGORÍA', '(I) Producto Interno', '(L) Local']
for c in cols_to_clean:
    if c in df.columns:
        df = df[~df[c].isin(['Sin Información', 'Sin I.'])]

# --- Sidebar Filters ---
st.sidebar.markdown("### ⚙️ Centro de Control")

if st.sidebar.button("🔄 Refrescar Caché", help="Presiona aquí si actualizaste un archivo y no ves los cambios."):
    st.cache_data.clear()
    st.rerun()

st.sidebar.markdown("---")

retailers = ['Todos'] + sorted(df['(L) Retailer'].dropna().unique().tolist())
selected_retailer = st.sidebar.selectbox("Filtrar por Retailer", retailers)

# Generate dynamic chains based on selected retailer
if selected_retailer != 'Todos':
    df_ret = df[df['(L) Retailer'] == selected_retailer]
else:
    df_ret = df

cadenas = ['Todas'] + sorted(df_ret['(L) Cadena'].dropna().unique().tolist())
selected_cadena = st.sidebar.selectbox("Filtrar por Cadena", cadenas)

categorias = ['Todas'] + sorted(df['(I) CATEGORÍA'].dropna().unique().tolist())
selected_category = st.sidebar.selectbox("Filtrar por Categoría", categorias)

gestores = ['Todos'] + sorted(df['(T2) Gestor'].dropna().unique().tolist())
selected_gestor = st.sidebar.selectbox("Filtrar por Gestor", gestores)

years = sorted(df['Year'].unique().tolist(), reverse=True)
selected_year = st.sidebar.selectbox("Año Base (Para comparación)", years)

# Nombres de meses para mejor visualización
month_names = {1:'Enero', 2:'Febrero', 3:'Marzo', 4:'Abril', 5:'Mayo', 6:'Junio', 
               7:'Julio', 8:'Agosto', 9:'Septiembre', 10:'Octubre', 11:'Noviembre', 12:'Diciembre'}
months_available = sorted(df['Month'].unique().tolist())
month_options = ['Todos'] + [month_names.get(m, str(m)) for m in months_available]
selected_month_name = st.sidebar.selectbox("Filtrar por Mes", month_options)

st.sidebar.markdown("---")
st.sidebar.markdown("<p style='font-size:14px; font-weight:bold; margin-bottom:5px;'>📅 Fecha de Venta Máxima</p>", unsafe_allow_html=True)

# Calculate max date per retailer using the global df
max_dates_df = df.groupby('(L) Retailer')['Fecha'].max().dropna()
table_html = "<table style='width:100%; font-size:12px; margin-bottom:15px; border-collapse: collapse;'>"
for ret, mdate in max_dates_df.items():
    table_html += f"<tr style='border-bottom: 1px solid #333;'><td style='color:#A0AAB5; padding: 4px 0;'>{ret}</td><td style='text-align:right; padding: 4px 0;'>{mdate.strftime('%Y-%m-%d')}</td></tr>"
table_html += "</table>"
st.sidebar.markdown(table_html, unsafe_allow_html=True)

# Calculate last update time
import os, datetime
parquet_path = r"c:\Users\Hector\OneDrive - INVERSIONES NULAN SPA\Escritorio\Gran Base\Ventas\ventas_consolidadas.parquet"
if os.path.exists(parquet_path):
    mtime = os.path.getmtime(parquet_path)
    dt_mtime = datetime.datetime.fromtimestamp(mtime)
    now = datetime.datetime.now()
    diff = now - dt_mtime
    
    if diff.total_seconds() < 3600:
        mins = int(diff.total_seconds() / 60)
        time_str = f"{mins} min"
    elif diff.total_seconds() < 86400:
        hrs = int(diff.total_seconds() / 3600)
        time_str = f"{hrs} h"
    else:
        days = int(diff.total_seconds() / 86400)
        time_str = f"{days} d"
        
    st.sidebar.markdown(f"""
    <div style='background-color:#262E3B; border: 1px solid #3A4252; padding:8px; border-radius:5px; text-align:center; font-size:12px; display: flex; justify-content: space-between; align-items: center;'>
        <span style='color:#A0AAB5;'>Última actualización:</span> 
        <span style='color:#FFFFFF; font-weight:bold;'>Hace {time_str}</span>
    </div>
    """, unsafe_allow_html=True)

st.sidebar.markdown("---")
# Apply base filters (Retailer, Cadena, Category and Month)
df_filtered = df.copy()

if selected_retailer != 'Todos':
    df_filtered = df_filtered[df_filtered['(L) Retailer'] == selected_retailer]

if selected_cadena != 'Todas':
    df_filtered = df_filtered[df_filtered['(L) Cadena'] == selected_cadena]

if selected_category != 'Todas':
    df_filtered = df_filtered[df_filtered['(I) CATEGORÍA'] == selected_category]

if selected_gestor != 'Todos':
    df_filtered = df_filtered[df_filtered['(T2) Gestor'] == selected_gestor]

if selected_month_name != 'Todos':
    # Convert name back to number
    selected_month_num = list(month_names.keys())[list(month_names.values()).index(selected_month_name)]
    df_filtered = df_filtered[df_filtered['Month'] == selected_month_num]

# --- Calculate Base Metrics ---
current_year = selected_year
last_year = current_year - 1

df_ty = df_filtered[df_filtered['Year'] == current_year]

# YTD Calculation: Only compare up to the same max date available in the current year
if not df_ty.empty:
    max_date_ty = df_ty['Fecha'].max()
    try:
        max_date_ly = max_date_ty.replace(year=max_date_ty.year - 1)
    except ValueError:
        # Handle leap year Feb 29
        max_date_ly = max_date_ty.replace(year=max_date_ty.year - 1, day=28)
    
    df_ly = df_filtered[(df_filtered['Year'] == last_year) & (df_filtered['Fecha'] <= max_date_ly)]
    ytd_label = f" (YTD {max_date_ty.strftime('%d-%b')})"
else:
    df_ly = df_filtered[df_filtered['Year'] == last_year]
def truncate_name(name):
    return name if len(name) <= 35 else name[:32] + '...'

@st.cache_data
def load_promo_data(file_mtime, _global_df):
    import os
    import shutil
    from datetime import timedelta
    
    base_dir = "."
    original_path = os.path.join(base_dir, "Ac Promo.xlsx")
    temp_path = os.path.join(base_dir, "~Ac_Promo_cache.xlsx")
    
    if not os.path.exists(original_path):
        return pd.DataFrame()
        
    try:
        # Copy the file dynamically to bypass Excel's PermissionError lock
        shutil.copyfile(original_path, temp_path)
        df_promo = pd.read_excel(temp_path, skiprows=7)
    except Exception as e:
        return pd.DataFrame()
        
    if df_promo.empty: return pd.DataFrame()
    
    promo_mapping = {
        'CREMA ALTERNATIVE CLASICA': '80200 CREMA VILAY CLASICA 200ML',
        'VILAY ARROZ ORIGINAL 1LT': '70 BEB ARROZ VILAY ORIGINAL 1L',
        'VILAY ARROZ CHOCOLATE 1LT': '72 BEB ARROZ VILAY CHOCO 1L',
        'VILAY ALMENDRA VAINILLA 1': '74 BEB ALMENDRA VILAY VAINI 1L',
        'VILAY ALMENDRAS SIN AZUCA': '75 BEB ALMENDRA VILAY ORIGINAL S/AZ 1L',
        'VILAY ALMENDRA CHOCOLATE': '76 BEB ALMENDRA VILAY CHOCOLATE 1L',
        'VILAY ALMENDRAS ORIGINAL': '73 BEB ALMENDRA VILAY ORIGINAL 1L',
        'VILAY WILK TE CHAI': '64330 BEBIDA VEGETAL VILAY WILK TE CHAI 330ML',
        'DULCE SIN LECHE 400G': '94401 DULCE SIN LACTOSA ALTERNATIVE 400GRS',
        'VILAY WILK CHOCOLATE 1LT': '61 BEBIDA VEGETAL VILAY WILK CHOCOLATE 1LT',
        'VILAY WILK CAPUCCINO VAIN': '62330 BEBIDA VEGETAL VILAY WILK CAPUCCINO VAINILLA FRANCESA 330ML',
        'VILAY WILK ORIGINAL SIN A': '60 BEBIDA VEGETAL VILAY WILK ORIGINAL SIN AZUCAR 1LT',
        'VILAY COCO ORIGINAL 1LT': '78 BEB COCO VILAY ORIGINAL 1L',
        'VILAY COCO SIN AZUCAR 1LT': '77 BEB COCO VILAY ORIGINAL S/AZ 1L',
        'VILAY WILK CARAMEL CAPUCC': '63330 BEBIDA VEGETAL VILAY WILK CARAMEL CAPUCCINO 330ML',
        'VILAY COCO CHOCOLATE 1LT': '79 BEB COCO VILAY CHOCOLATE 1L'
    }
    
    # We must use the global 'df' (unfiltered by year) to get historical baseline sales properly
    wm_cadenas = ['Hiper Lider', 'Express de Lider', 'Express400', 'aCuenta', 'LIDER', 'EXPRESS', 'BOD ACUENTA']
    df_wm = _global_df[_global_df['(L) Cadena'].isin(wm_cadenas) | _global_df['(L) Retailer'].str.contains('WALMART', case=False, na=False)].copy()
    
    results = []
    
    # Check if 'Formato' column exists, if not use a dummy
    if 'Formato' not in df_promo.columns:
        df_promo['Formato'] = 'WALMART TOTAL'
        
    unique_promos = df_promo[['AC', 'Desc', 'Fecha Inicio', 'Fecha Final', 'Formato']].drop_duplicates()
    
    # Mapping Promo Formato to our Database Cadenas
    formato_mapping = {
        'LIDER': ['Hiper Lider'],
        'EXPRESS': ['Express de Lider', 'Express400'],
        'BOD ACUENTA': ['aCuenta']
    }
    
    for _, row in unique_promos.iterrows():
        ac = str(row['AC'])
        desc = row['Desc']
        start = row['Fecha Inicio']
        end = row['Fecha Final']
        formato = str(row['Formato']).strip().upper()
        
        if pd.isna(start) or pd.isna(end) or desc not in promo_mapping:
            continue
            
        sales_desc = promo_mapping[desc]
        promo_days = (end - start).days
        if promo_days <= 0: continue
            
        base_start = start - timedelta(days=promo_days)
        base_end = start - timedelta(days=1)
        
        # Filter by chain specific to the promotion
        target_cadenas = formato_mapping.get(formato, wm_cadenas) # Fallback to all WM if unknown
        df_prod_chain = df_wm[(df_wm['(I) Producto Interno'] == sales_desc) & (df_wm['(L) Cadena'].isin(target_cadenas))]
        
        # Target chain data to find active days (excluding general holidays)
        df_target_chain = df_wm[df_wm['(L) Cadena'].isin(target_cadenas)]
        
        base_active_days = df_target_chain[(df_target_chain['Fecha'] >= base_start) & (df_target_chain['Fecha'] <= base_end)]['Fecha'].nunique()
        promo_active_days = df_target_chain[(df_target_chain['Fecha'] >= start) & (df_target_chain['Fecha'] <= end)]['Fecha'].nunique()

        base_sales = df_prod_chain[(df_prod_chain['Fecha'] >= base_start) & (df_prod_chain['Fecha'] <= base_end)]
        base_units = base_sales['Unidades vendidas'].sum()
        base_revenue = base_sales['Venta neta'].sum()
        
        promo_sales = df_prod_chain[(df_prod_chain['Fecha'] >= start) & (df_prod_chain['Fecha'] <= end)]
        promo_units = promo_sales['Unidades vendidas'].sum()
        promo_revenue = promo_sales['Venta neta'].sum()
        
        # Anti-feriado correction
        if base_active_days > 0 and promo_active_days > 0:
            avg_daily_base = base_units / base_active_days
            avg_daily_promo = promo_units / promo_active_days
            lift_pct = ((avg_daily_promo - avg_daily_base) / avg_daily_base * 100) if avg_daily_base > 0 else 0
        else:
            lift_pct = ((promo_units - base_units) / base_units * 100) if base_units > 0 else 0

        avg_base_price = base_revenue / base_units if base_units > 0 else 0
        avg_promo_price = promo_revenue / promo_units if promo_units > 0 else 0
        
        results.append({
            'Campaña (AC)': ac.split('-')[0].strip() if '-' in ac else ac,
            'Cadena': formato,
            'Producto': sales_desc,
            'Inicio': start,
            'Fin': end,
            'Días': promo_days,
            'Unidades (Base)': base_units,
            'Unidades (Promo)': promo_units,
            'Lift (%)': lift_pct,
            'Precio Base': avg_base_price,
            'Precio Promo': avg_promo_price
        })
        
    res_df = pd.DataFrame(results)
    if not res_df.empty:
        # Group by AC, Cadena and Product in case there are duplicates
        res_df = res_df.groupby(['Campaña (AC)', 'Cadena', 'Producto', 'Inicio', 'Fin', 'Días']).mean().reset_index()
        res_df = res_df.sort_values(by=['Campaña (AC)', 'Lift (%)'], ascending=[True, False])
    return res_df

df_promo_res = load_promo_data(promo_mtime, df)

sales_ty = df_ty['Venta neta'].sum()
sales_ly = df_ly['Venta neta'].sum()
variance_abs = sales_ty - sales_ly
variance_pct = (variance_abs / sales_ly * 100) if sales_ly > 0 else 0

units_ty = df_ty['Unidades vendidas'].sum()
units_ly = df_ly['Unidades vendidas'].sum()
units_var_abs = units_ty - units_ly







# --- View Selector ---
st.markdown("---")
view_mode = st.radio("Modo de Vista:", ["📊 Dashboard Interactivo", "📱 Reporte Ejecutivo (WhatsApp)"], horizontal=True)

if view_mode == "📱 Reporte Ejecutivo (WhatsApp)":
    # ---------------------------------------------------------
    # WHATSAPP GESTOR REPORT VIEW - YTD & MTD
    # ---------------------------------------------------------
    
    st.markdown("### 🔍 Seleccionar Gestor para el Reporte")
    gestores_reporte = sorted(df['(T2) Gestor'].dropna().unique().tolist())
    
    default_idx = 0
    if 'selected_gestor' in locals() and selected_gestor in gestores_reporte:
        default_idx = gestores_reporte.index(selected_gestor)
        
    gestor_elegido = st.selectbox("Gestor a evaluar:", gestores_reporte, index=default_idx)
    
    # WE MUST REBUILD THE FILTER SO WE HAVE ALL MONTHS FOR YTD
    df_w = df.copy()
    if selected_retailer != 'Todos':
        df_w = df_w[df_w['(L) Retailer'] == selected_retailer]
    if selected_cadena != 'Todas':
        df_w = df_w[df_w['(L) Cadena'] == selected_cadena]
    if selected_category != 'Todas':
        df_w = df_w[df_w['(I) CATEGORÍA'] == selected_category]
    if gestor_elegido != 'Todos':
        df_w = df_w[df_w['(T2) Gestor'] == gestor_elegido]
        
    # GET CURRENT AND LAST YEAR DATA
    df_w_ty = df_w[df_w['Year'] == current_year]
    
    # Determine the target month for MTD (YTM)
    if selected_month_name != 'Todos':
        target_month_num = list(month_names.keys())[list(month_names.values()).index(selected_month_name)]
        # For YTD, we take all months up to target_month_num
        df_w_ty_ytd = df_w_ty[df_w_ty['Month'] <= target_month_num]
    else:
        # If 'Todos', target month is the max month available
        target_month_num = df_w_ty['Month'].max() if not df_w_ty.empty else 1
        df_w_ty_ytd = df_w_ty
        
    # MTD is just the target month
    df_w_ty_mtd = df_w_ty[df_w_ty['Month'] == target_month_num]
    
    # Last Year Data
    df_w_ly = df_w[df_w['Year'] == last_year]
    df_w_ly_ytd = df_w_ly[df_w_ly['Month'] <= target_month_num]
    df_w_ly_mtd = df_w_ly[df_w_ly['Month'] == target_month_num]
    
    # Helper to calculate metrics
    def calc_metrics(df_ty_y, df_ly_y, df_ty_m, df_ly_m, keywords):
        regex = '|'.join(keywords)
        # YTD
        t_ytd = df_ty_y[df_ty_y['(I) Producto Interno'].str.contains(regex, na=False, case=False)]['Unidades vendidas'].sum()
        l_ytd = df_ly_y[df_ly_y['(I) Producto Interno'].str.contains(regex, na=False, case=False)]['Unidades vendidas'].sum()
        var_abs_ytd = t_ytd - l_ytd
        var_pct_ytd = (var_abs_ytd / l_ytd * 100) if l_ytd > 0 else 0
        
        # MTD
        t_mtd = df_ty_m[df_ty_m['(I) Producto Interno'].str.contains(regex, na=False, case=False)]['Unidades vendidas'].sum()
        l_mtd = df_ly_m[df_ly_m['(I) Producto Interno'].str.contains(regex, na=False, case=False)]['Unidades vendidas'].sum()
        var_abs_mtd = t_mtd - l_mtd
        var_pct_mtd = (var_abs_mtd / l_mtd * 100) if l_mtd > 0 else 0
        
        return t_ytd, var_abs_ytd, var_pct_ytd, t_mtd, var_abs_mtd, var_pct_mtd
    
    st.markdown(f'''
    <div style="background-color: #1A1E24; padding: 10px; border-radius: 5px; text-align: center; margin-bottom: 20px; border-left: 5px solid #00b4d8;">
        <h3 style="color: #FFF; margin: 0;">👤 REPORTE FOCOS: {gestor_elegido.upper()}</h3>
    </div>
    ''', unsafe_allow_html=True)
    
    def render_foco_section(title, color_theme, keywords):
        # Calculate YTD and MTD metrics
        t_ytd, v_ytd, p_ytd, t_mtd, v_mtd, p_mtd = calc_metrics(df_w_ty_ytd, df_w_ly_ytd, df_w_ty_mtd, df_w_ly_mtd, keywords)
        
        c_ytd = "#00FF85" if v_ytd >= 0 else "#FF003C"
        s_ytd = "+" if v_ytd >= 0 else ""
        
        c_mtd = "#00FF85" if v_mtd >= 0 else "#FF003C"
        s_mtd = "+" if v_mtd >= 0 else ""
        
        st.markdown(f"#### {title}")
        
        # 1. KPIs (YTD and YTM/MTD side by side)
        target_month_name = month_names.get(target_month_num, "")
        
        st.markdown(f'''
        <div style="display: flex; justify-content: space-between; gap: 10px; margin-bottom: 15px;">
            <div style="flex: 1; background-color: #262E3B; border-radius: 8px; padding: 15px; border: 1px solid {color_theme}; text-align: center;">
                <p style="color: #A0AAB5; font-size: 12px; margin: 0; font-weight: bold;">YTD (Acumulado)</p>
                <p style="color: #FFF; font-size: 26px; margin: 5px 0; font-weight: 900;">{t_ytd:,.0f}</p>
                <p style="color: {c_ytd}; font-size: 13px; margin: 0; font-weight: bold;">{s_ytd}{v_ytd:,.0f} ({s_ytd}{p_ytd:.1f}%)</p>
            </div>
            <div style="flex: 1; background-color: #262E3B; border-radius: 8px; padding: 15px; border: 1px solid {color_theme}; text-align: center;">
                <p style="color: #A0AAB5; font-size: 12px; margin: 0; font-weight: bold;">YTM ({target_month_name})</p>
                <p style="color: #FFF; font-size: 26px; margin: 5px 0; font-weight: 900;">{t_mtd:,.0f}</p>
                <p style="color: {c_mtd}; font-size: 13px; margin: 0; font-weight: bold;">{s_mtd}{v_mtd:,.0f} ({s_mtd}{p_mtd:.1f}%)</p>
            </div>
        </div>
        ''', unsafe_allow_html=True)
        
        # Base dataframe for charts (YTD)
        regex = '|'.join(keywords)
        df_t_filt = df_w_ty_ytd[df_w_ty_ytd['(I) Producto Interno'].str.contains(regex, na=False, case=False)]
        df_l_filt = df_w_ly_ytd[df_w_ly_ytd['(I) Producto Interno'].str.contains(regex, na=False, case=False)]
        
        # 2. Venta por Mes con Variación vs LY
        monthly_ty = df_t_filt.groupby('Month')['Unidades vendidas'].sum().reset_index()
        monthly_ly = df_l_filt.groupby('Month')['Unidades vendidas'].sum().reset_index()
        monthly = pd.merge(monthly_ty, monthly_ly, on='Month', how='outer', suffixes=('_TY', '_LY')).fillna(0)
        monthly = monthly.sort_values(by='Month')
        monthly['Mes'] = monthly['Month'].map(month_names)
        
        monthly['Var'] = monthly['Unidades vendidas_TY'] - monthly['Unidades vendidas_LY']
        monthly['Var_Pct'] = monthly.apply(lambda r: (r['Var'] / r['Unidades vendidas_LY'] * 100) if r['Unidades vendidas_LY'] > 0 else 0, axis=1)
        
        def format_bar_text(r):
            u_val = f"{r['Unidades vendidas_TY']/1000:.1f}k" if r['Unidades vendidas_TY'] >= 1000 else f"{r['Unidades vendidas_TY']:,.0f}"
            sign = "+" if r['Var_Pct'] >= 0 else ""
            return f"{u_val}<br>({sign}{r['Var_Pct']:.1f}%)"
            
        monthly['Text'] = monthly.apply(format_bar_text, axis=1)
        
        if not monthly.empty:
            st.markdown(f"<p style='color: #A0AAB5; font-size: 14px; font-weight: bold; margin-top: 10px;'>📅 Evolución Mensual vs Año Anterior</p>", unsafe_allow_html=True)
            fig_month = px.bar(monthly, x='Mes', y='Unidades vendidas_TY', text='Text', color_discrete_sequence=[color_theme])
            fig_month.update_traces(textfont_size=11, textangle=0, textposition="inside", cliponaxis=False)
            fig_month.update_layout(
                plot_bgcolor='rgba(0,0,0,0)', paper_bgcolor='rgba(0,0,0,0)', font=dict(color='#FAFAFA'),
                xaxis=dict(showgrid=False, title=""), yaxis=dict(showgrid=True, gridcolor='#333', title=""),
                height=260, margin=dict(t=20, b=10, l=0, r=0)
            )
            st.plotly_chart(fig_month, use_container_width=True)
        
        # 3. Productos (Mix - HTML Bar Chart con Fotos)
        import os
        import base64
        
        st.markdown(f"<p style='color: #A0AAB5; font-weight: bold; font-size: 14px; margin-top: 15px;'>📦 Mix de Ventas (YTD)</p>", unsafe_allow_html=True)
        prod_ty = df_t_filt.groupby('(I) Producto Interno')['Unidades vendidas'].sum().reset_index()
        
        total_unidades = prod_ty['Unidades vendidas'].sum()
        if total_unidades > 0:
            prod_ty['Mix'] = prod_ty['Unidades vendidas'] / total_unidades * 100
        else:
            prod_ty['Mix'] = 0
            
        prod_ty = prod_ty.sort_values(by='Unidades vendidas', ascending=False)
        
        img_map = {
            "BVARSA": "Fotos/ARROZ-SA-1_crop.png",
            "BVAVSA": "Fotos/AVENA-SA-1_crop.png",
            "BRALSA": "Fotos/Barista almendra 1 Lt_crop.png",
            "BRAVSA": "Fotos/Barista avena 1Lt_crop.png",
            "BRCOSA": "Fotos/Barista coco 1 Lt_crop.png"
        }
        
        def get_b64(path):
            if os.path.exists(path):
                with open(path, "rb") as f:
                    return base64.b64encode(f.read()).decode()
            return ""
            
        bars_html = "<div style='background-color: #262E3B; border-radius: 8px; padding: 15px; border: 1px solid #3A4252; margin-bottom: 20px;'>"
        
        max_mix = prod_ty['Mix'].max() if not prod_ty.empty else 100
        if max_mix == 0: max_mix = 100
        
        for _, row in prod_ty.iterrows():
            prod_name = row['(I) Producto Interno']
            img_path = next((path for k, path in img_map.items() if k in prod_name), "")
            b64_img = get_b64(img_path)
            img_src = f"data:image/jpeg;base64,{b64_img}" if b64_img else ""
            img_tag = f"<img src='{img_src}' style='height: 45px; width: 45px; object-fit: contain; margin-right: 12px; border-radius: 4px; background-color: #1A1E24; padding: 2px;' />" if img_src else "<div style='height:45px; width:45px; display:flex; align-items:center; justify-content:center; color:#555; background-color: #1A1E24; margin-right: 12px; border-radius: 4px; font-size:10px;'>Sin Foto</div>"
            
            u_val = f"{row['Unidades vendidas']/1000:.1f}k" if row['Unidades vendidas'] >= 1000 else f"{row['Unidades vendidas']:,.0f}"
            mix_val = row['Mix']
            
            # Relative width for the bar to make the biggest one fill the space nicely
            bar_width = (mix_val / max_mix) * 100
            
            short_name = prod_name.split('BEBIDA DE ')[-1] if 'BEBIDA DE ' in prod_name else prod_name[:20]
            
            bars_html += f"""<div style="display: flex; align-items: center; margin-bottom: 12px;">
{img_tag}
<div style="flex-grow: 1; margin-right: 15px;">
<p style="margin: 0 0 5px 0; color: #FFF; font-size: 13px; font-weight: bold; text-align: left;">{short_name}</p>
<div style="width: 100%; background-color: #1A1E24; height: 12px; border-radius: 6px; overflow: hidden;">
<div style="width: {bar_width}%; background-color: {color_theme}; height: 100%; border-radius: 6px;"></div>
</div>
</div>
<div style="text-align: right; min-width: 65px; display: flex; flex-direction: column; justify-content: center;">
<p style="margin: 0; color: {color_theme}; font-weight: bold; font-size: 15px; line-height: 1;">{mix_val:.1f}%</p>
<p style="margin: 0; color: #A0AAB5; font-size: 11px; margin-top: 2px;">{u_val} unid.</p>
</div>
</div>"""
            
        bars_html += "</div>"
        st.markdown(bars_html, unsafe_allow_html=True)
        
        # 4. Locales
        loc_ty = df_t_filt.groupby('(L) Local')['Unidades vendidas'].sum().reset_index()
        loc_ly = df_l_filt.groupby('(L) Local')['Unidades vendidas'].sum().reset_index()
        loc_var = pd.merge(loc_ty, loc_ly, on='(L) Local', how='outer', suffixes=('_TY', '_LY')).fillna(0)
        loc_var['Variacion'] = loc_var['Unidades vendidas_TY'] - loc_var['Unidades vendidas_LY']
        
        worst_locs = loc_var[loc_var['Variacion'] < 0].sort_values(by='Variacion', ascending=True).head(5)
        
        st.markdown(f"<p style='color: #FF003C; font-weight: bold; font-size: 14px;'>🚨 Top Locales Críticos (YTD)</p>", unsafe_allow_html=True)
        
        if worst_locs.empty:
            st.success("¡Sin pérdidas en locales!")
        else:
            worst_locs['(L) Local'] = worst_locs['(L) Local'].apply(lambda x: x[:35]+"..." if len(x)>35 else x)
            worst_locs['Pérdida'] = worst_locs['Variacion'].apply(lambda x: f"{x:,.0f} unid.")
            
            table_html = "<table style='width:100%; border-collapse: collapse; font-size: 13px; background-color: #1A1E24; margin-bottom: 20px;'>"
            for _, row in worst_locs.iterrows():
                table_html += f"<tr><td style='padding: 8px; border-bottom: 1px solid #333;'>{row['(L) Local']}</td><td style='padding: 8px; text-align: right; border-bottom: 1px solid #333; color: #FF003C; font-weight: bold;'>{row['Pérdida']}</td></tr>"
            table_html += "</table>"
            st.markdown(table_html, unsafe_allow_html=True)
            
        st.markdown("---")
        
    # RENDER SECTIONS
    render_foco_section("💧 SIN AZÚCAR", "#00b4d8", ["BVARSA", "BVAVSA"])
    render_foco_section("☕ BARISTA", "#FFB703", ["BRALSA", "BRAVSA", "BRCOSA"])
    
    st.stop()

# --- Top Row: Alert KPIs ---
# --- Top Row: Alert KPIs ---
# --- Top Row: Alert KPIs ---
# --- Top Row: Alert KPIs ---
# --- Top Row: Alert KPIs ---
# --- Top Row: Alert KPIs ---

title_period = f" - {selected_month_name}" if selected_month_name != "Todos" else " (YTD)"
st.markdown(f"### 🚨 Resumen de Rendimiento{title_period} ({current_year} vs {last_year})")

units_var_pct = (units_ty - units_ly) / units_ly * 100 if units_ly > 0 else 0

st.markdown("##### 💰 Resumen en Dinero (Venta Neta)")
col1, col2, col3, col4 = st.columns(4)

with col1:
    st.markdown(f"""
    <div class="kpi-card" style="border-left-color: #A0AAB5;">
        <div class="kpi-title">Venta Total ({current_year})</div>
        <div class="kpi-value">${sales_ty:,.0f}</div>
    </div>
    """, unsafe_allow_html=True)

with col2:
    st.markdown(f"""
    <div class="kpi-card" style="border-left-color: #A0AAB5;">
        <div class="kpi-title">Venta Año Ant. ({last_year})</div>
        <div class="kpi-value">${sales_ly:,.0f}</div>
    </div>
    """, unsafe_allow_html=True)

with col3:
    var_class = "positive" if variance_pct >= 0 else "negative"
    var_sign = "+" if variance_pct >= 0 else ""
    st.markdown(f"""
    <div class="kpi-card" style="border-left-color: {'#00FF85' if variance_pct >= 0 else '#FF003C'};">
        <div class="kpi-title">Variación (%)</div>
        <div class="kpi-value {var_class}">{var_sign}{variance_pct:.2f}%</div>
    </div>
    """, unsafe_allow_html=True)

with col4:
    var_class = "positive" if variance_abs >= 0 else "negative"
    var_sign = "+" if variance_abs >= 0 else ""
    st.markdown(f"""
    <div class="kpi-card" style="border-left-color: {'#00FF85' if variance_abs >= 0 else '#FF003C'};">
        <div class="kpi-title">Impacto en Dinero ($)</div>
        <div class="kpi-value {var_class}">{var_sign}${variance_abs:,.0f}</div>
    </div>
    """, unsafe_allow_html=True)

st.markdown("<br>", unsafe_allow_html=True)
st.markdown("##### 📦 Resumen en Volumen (Unidades)")
c1, c2, c3, c4 = st.columns(4)

with c1:
    st.markdown(f"""
    <div class="kpi-card" style="border-left-color: #A0AAB5;">
        <div class="kpi-title">Unidades Totales ({current_year})</div>
        <div class="kpi-value">{units_ty:,.0f}</div>
    </div>
    """, unsafe_allow_html=True)

with c2:
    st.markdown(f"""
    <div class="kpi-card" style="border-left-color: #A0AAB5;">
        <div class="kpi-title">Unidades Año Ant. ({last_year})</div>
        <div class="kpi-value">{units_ly:,.0f}</div>
    </div>
    """, unsafe_allow_html=True)

with c3:
    var_class = "positive" if units_var_pct >= 0 else "negative"
    var_sign = "+" if units_var_pct >= 0 else ""
    st.markdown(f"""
    <div class="kpi-card" style="border-left-color: {'#00FF85' if units_var_pct >= 0 else '#FF003C'};">
        <div class="kpi-title">Variación (%)</div>
        <div class="kpi-value {var_class}">{var_sign}{units_var_pct:.2f}%</div>
    </div>
    """, unsafe_allow_html=True)

with c4:
    var_class = "positive" if units_var_abs >= 0 else "negative"
    var_sign = "+" if units_var_abs >= 0 else ""
    st.markdown(f"""
    <div class="kpi-card" style="border-left-color: {'#00FF85' if units_var_abs >= 0 else '#FF003C'};">
        <div class="kpi-title">Impacto en Unidades</div>
        <div class="kpi-value {var_class}">{var_sign}{units_var_abs:,.0f}</div>
    </div>
    """, unsafe_allow_html=True)

st.markdown("---")

# --- Waterfall Chart: Variance Explanation ---
st.markdown("### 🌉 Análisis de Variación (Efecto Cascada)")
st.caption("Entiende exactamente qué categorías sumaron o restaron dinero/unidades para llegar al resultado actual.")

tab_val, tab_uni = st.tabs(["💰 Por Valor ($)", "📦 Por Volumen (Unidades)"])

with tab_val:
    # Calculate variance by category
    cat_ty = df_ty.groupby('(I) CATEGORÍA')['Venta neta'].sum().reset_index()
    cat_ly = df_ly.groupby('(I) CATEGORÍA')['Venta neta'].sum().reset_index()
    cat_var = pd.merge(cat_ty, cat_ly, on='(I) CATEGORÍA', how='outer', suffixes=('_TY', '_LY')).fillna(0)
    cat_var['Variacion'] = cat_var['Venta neta_TY'] - cat_var['Venta neta_LY']
    
    # Sort categories by variance to make it look cleaner (biggest losses first, then gains)
    cat_var = cat_var.sort_values(by='Variacion')
    
    # Prepare data for Waterfall
    measure = ["absolute"] + ["relative"] * len(cat_var) + ["total"]
    x_labels = [f"Año Ant. {last_year}"] + cat_var['(I) CATEGORÍA'].tolist() + [f"Total {current_year}"]
    text_labels = [f"${sales_ly:,.0f}"] + cat_var['Variacion'].apply(lambda v: f"{'+' if v>0 else ''}${v:,.0f}").tolist() + [f"${sales_ty:,.0f}"]
    y_values = [sales_ly] + cat_var['Variacion'].tolist() + [0] # Plotly calculates the final total automatically
    
    fig_waterfall = go.Figure(go.Waterfall(
        name = "Variación ($)", orientation = "v",
        measure = measure,
        x = x_labels,
        textposition = "outside",
        text = text_labels,
        y = y_values,
        connector = {"line":{"color":"#555"}},
        decreasing = {"marker":{"color":"#FF003C"}}, # Red for drops
        increasing = {"marker":{"color":"#00FF85"}}, # Green for growth
        totals = {"marker":{"color":"#00b4d8"}}      # Blue for totals
    ))
    
    fig_waterfall.update_layout(
        plot_bgcolor='rgba(0,0,0,0)',
        paper_bgcolor='rgba(0,0,0,0)',
        font=dict(color='#FAFAFA'),
        xaxis=dict(showgrid=False),
        yaxis=dict(showgrid=True, gridcolor='#333', title="Ventas ($)"),
        height=450,
        margin=dict(t=20, b=20, l=0, r=0)
    )
    st.plotly_chart(fig_waterfall, use_container_width=True)

with tab_uni:
    # Calculate variance by category for UNITS
    cat_ty_u = df_ty.groupby('(I) CATEGORÍA')['Unidades vendidas'].sum().reset_index()
    cat_ly_u = df_ly.groupby('(I) CATEGORÍA')['Unidades vendidas'].sum().reset_index()
    cat_var_u = pd.merge(cat_ty_u, cat_ly_u, on='(I) CATEGORÍA', how='outer', suffixes=('_TY', '_LY')).fillna(0)
    cat_var_u['Variacion'] = cat_var_u['Unidades vendidas_TY'] - cat_var_u['Unidades vendidas_LY']
    
    # Sort categories by variance to make it look cleaner
    cat_var_u = cat_var_u.sort_values(by='Variacion')
    
    # Prepare data for Waterfall
    measure_u = ["absolute"] + ["relative"] * len(cat_var_u) + ["total"]
    x_labels_u = [f"Año Ant. {last_year}"] + cat_var_u['(I) CATEGORÍA'].tolist() + [f"Total {current_year}"]
    text_labels_u = [f"{units_ly:,.0f}"] + cat_var_u['Variacion'].apply(lambda v: f"{'+' if v>0 else ''}{v:,.0f}").tolist() + [f"{units_ty:,.0f}"]
    y_values_u = [units_ly] + cat_var_u['Variacion'].tolist() + [0]
    
    fig_waterfall_u = go.Figure(go.Waterfall(
        name = "Variación (Unds)", orientation = "v",
        measure = measure_u,
        x = x_labels_u,
        textposition = "outside",
        text = text_labels_u,
        y = y_values_u,
        connector = {"line":{"color":"#555"}},
        decreasing = {"marker":{"color":"#FF003C"}},
        increasing = {"marker":{"color":"#00FF85"}},
        totals = {"marker":{"color":"#00b4d8"}}
    ))
    
    fig_waterfall_u.update_layout(
        plot_bgcolor='rgba(0,0,0,0)',
        paper_bgcolor='rgba(0,0,0,0)',
        font=dict(color='#FAFAFA'),
        xaxis=dict(showgrid=False),
        yaxis=dict(showgrid=True, gridcolor='#333', title="Unidades"),
        height=450,
        margin=dict(t=20, b=20, l=0, r=0)
    )
    st.plotly_chart(fig_waterfall_u, use_container_width=True)

st.markdown("---")

# --- Performance by Gestor & Top Losers ---
tab_gestor_val, tab_gestor_uni = st.tabs(["💰 Por Valor ($)", "📦 Por Volumen (Unidades)"])

with tab_gestor_val:
    col_left_v, col_right_v = st.columns([1.2, 1])
    with col_left_v:
        st.markdown("#### 👥 Variación de Ventas por Gestor ($)")
        st.caption("¿Quién está creciendo y quién está cayendo?")
        
        gestor_ty_v = df_ty.groupby('(T2) Gestor')['Venta neta'].sum().reset_index()
        gestor_ly_v = df_ly.groupby('(T2) Gestor')['Venta neta'].sum().reset_index()
        
        gestor_var_v = pd.merge(gestor_ty_v, gestor_ly_v, on='(T2) Gestor', how='outer', suffixes=('_TY', '_LY')).fillna(0)
        gestor_var_v['Variacion_Abs'] = gestor_var_v['Venta neta_TY'] - gestor_var_v['Venta neta_LY']
        gestor_var_v = gestor_var_v.sort_values(by='Variacion_Abs', ascending=True)
        
        gestor_var_v['Color'] = gestor_var_v['Variacion_Abs'].apply(lambda x: '#FF003C' if x < 0 else '#00FF85')
        
        def format_money_short(x):
            sign = "-" if x < 0 else "+"
            val = abs(x)
            if val >= 1000000:
                return f"{sign}${val/1000000:.1f}M"
            elif val >= 1000:
                return f"{sign}${val/1000:.0f}K"
            else:
                return f"{sign}${val:,.0f}"
                
        fig_gestor_v = go.Figure(go.Bar(
            x=gestor_var_v['Variacion_Abs'],
            y=gestor_var_v['(T2) Gestor'],
            orientation='h',
            marker_color=gestor_var_v['Color'],
            text=gestor_var_v['Variacion_Abs'].apply(format_money_short),
            textposition='inside',
            insidetextanchor='end',
            textfont=dict(color='white', size=12)
        ))
        fig_gestor_v.update_layout(
            plot_bgcolor='rgba(0,0,0,0)',
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(color='#FAFAFA'),
            xaxis=dict(showgrid=True, gridcolor='#333', title="Variación en Dinero ($)"),
            yaxis=dict(showgrid=False),
            margin=dict(l=0, r=20, t=10, b=0), 
            height=350
        )
        st.plotly_chart(fig_gestor_v, use_container_width=True)

    with col_right_v:
        st.markdown("#### 🚨 Alerta: Top 10 Locales con Mayor Caída ($)")
        st.caption("Tiendas que requieren intervención inmediata")
        
        local_ty_v = df_ty.groupby(['(L) Local', '(T2) Gestor'])['Venta neta'].sum().reset_index()
        local_ly_v = df_ly.groupby(['(L) Local', '(T2) Gestor'])['Venta neta'].sum().reset_index()
        
        local_var_v = pd.merge(local_ty_v, local_ly_v, on=['(L) Local', '(T2) Gestor'], how='outer', suffixes=('_TY', '_LY')).fillna(0)
        local_var_v['Pérdida ($)'] = local_var_v['Venta neta_TY'] - local_var_v['Venta neta_LY']
        
        top_losers_v = local_var_v[local_var_v['Pérdida ($)'] < 0].sort_values(by='Pérdida ($)', ascending=True).head(10)
        
        display_df_v = top_losers_v[['(L) Local', '(T2) Gestor', 'Pérdida ($)']].copy()
        display_df_v['Pérdida ($)'] = display_df_v['Pérdida ($)'].apply(lambda x: f"${x:,.0f}")
        
        st.dataframe(
            display_df_v,
            column_config={
                "(L) Local": st.column_config.TextColumn("Local"),
                "(T2) Gestor": st.column_config.TextColumn("Gestor"),
                "Pérdida ($)": st.column_config.TextColumn("Pérdida ($) ↓")
            },
            hide_index=True,
            use_container_width=True,
            height=350
        )

with tab_gestor_uni:
    col_left_u, col_right_u = st.columns([1.2, 1])
    with col_left_u:
        st.markdown("#### 👥 Variación de Ventas por Gestor (Unidades)")
        st.caption("¿Quién está creciendo y quién está cayendo?")
        
        gestor_ty_u = df_ty.groupby('(T2) Gestor')['Unidades vendidas'].sum().reset_index()
        gestor_ly_u = df_ly.groupby('(T2) Gestor')['Unidades vendidas'].sum().reset_index()
        
        gestor_var_u = pd.merge(gestor_ty_u, gestor_ly_u, on='(T2) Gestor', how='outer', suffixes=('_TY', '_LY')).fillna(0)
        gestor_var_u['Variacion_Abs'] = gestor_var_u['Unidades vendidas_TY'] - gestor_var_u['Unidades vendidas_LY']
        gestor_var_u = gestor_var_u.sort_values(by='Variacion_Abs', ascending=True)
        
        gestor_var_u['Color'] = gestor_var_u['Variacion_Abs'].apply(lambda x: '#FF003C' if x < 0 else '#00FF85')
        
        def format_units_short(x):
            sign = "-" if x < 0 else "+"
            val = abs(x)
            if val >= 1000000:
                return f"{sign}{val/1000000:.1f}M"
            elif val >= 1000:
                return f"{sign}{val/1000:.0f}K"
            else:
                return f"{sign}{val:,.0f}"
                
        fig_gestor_u = go.Figure(go.Bar(
            x=gestor_var_u['Variacion_Abs'],
            y=gestor_var_u['(T2) Gestor'],
            orientation='h',
            marker_color=gestor_var_u['Color'],
            text=gestor_var_u['Variacion_Abs'].apply(format_units_short),
            textposition='inside',
            insidetextanchor='end',
            textfont=dict(color='white', size=12)
        ))
        fig_gestor_u.update_layout(
            plot_bgcolor='rgba(0,0,0,0)',
            paper_bgcolor='rgba(0,0,0,0)',
            font=dict(color='#FAFAFA'),
            xaxis=dict(showgrid=True, gridcolor='#333', title="Variación en Unidades"),
            yaxis=dict(showgrid=False),
            margin=dict(l=0, r=20, t=10, b=0), 
            height=350
        )
        st.plotly_chart(fig_gestor_u, use_container_width=True)

    with col_right_u:
        st.markdown("#### 🚨 Alerta: Top 10 Locales con Mayor Caída (Unidades)")
        st.caption("Tiendas que requieren intervención inmediata")
        
        local_ty_u = df_ty.groupby(['(L) Local', '(T2) Gestor'])['Unidades vendidas'].sum().reset_index()
        local_ly_u = df_ly.groupby(['(L) Local', '(T2) Gestor'])['Unidades vendidas'].sum().reset_index()
        
        local_var_u = pd.merge(local_ty_u, local_ly_u, on=['(L) Local', '(T2) Gestor'], how='outer', suffixes=('_TY', '_LY')).fillna(0)
        local_var_u['Pérdida (Unds)'] = local_var_u['Unidades vendidas_TY'] - local_var_u['Unidades vendidas_LY']
        
        top_losers_u = local_var_u[local_var_u['Pérdida (Unds)'] < 0].sort_values(by='Pérdida (Unds)', ascending=True).head(10)
        
        display_df_u = top_losers_u[['(L) Local', '(T2) Gestor', 'Pérdida (Unds)']].copy()
        display_df_u['Pérdida (Unds)'] = display_df_u['Pérdida (Unds)'].apply(lambda x: f"{x:,.0f}")
        
        st.dataframe(
            display_df_u,
            column_config={
                "(L) Local": st.column_config.TextColumn("Local"),
                "(T2) Gestor": st.column_config.TextColumn("Gestor"),
                "Pérdida (Unds)": st.column_config.TextColumn("Pérdida (Unds) ↓")
            },
            hide_index=True,
            use_container_width=True,
            height=350
        )

st.markdown("---")

# --- Products and Ranking ---
tab_prod_val, tab_prod_uni = st.tabs(["💰 Por Valor ($)", "📦 Por Volumen (Unidades)"])

def generate_trend_label(row, name_col):
    r_ly = int(row['Rank_LY']) if pd.notna(row['Rank_LY']) and row['Rank_LY']>0 else 9999
    r_ty = int(row['Rank_TY']) if pd.notna(row['Rank_TY']) and row['Rank_TY']>0 else 9999
    
    str_ly = "-" if r_ly == 9999 else f"#{r_ly}"
    str_ty = "-" if r_ty == 9999 else f"#{r_ty}"
    
    if r_ty < r_ly: icon = "▲"
    elif r_ty > r_ly: icon = "▼"
    else: icon = "➖"
    
    return f"[{str_ly} ➔ {str_ty}] {icon} {row[name_col]}"

with tab_prod_val:
    col_prod_left_v, col_prod_right_v = st.columns(2)
    
    with col_prod_left_v:
        st.markdown("#### 🏆 Top Productos (Comparativa Anual)")
        st.caption(f"Comparación de ventas ({last_year} vs {current_year}). Etiquetas: [Rank {last_year} ➔ Rank {current_year}]")

        prod_sales_ty_v = df_ty.groupby('(I) Producto Interno')['Venta neta'].sum().reset_index()
        prod_sales_ly_v = df_ly.groupby('(I) Producto Interno')['Venta neta'].sum().reset_index()
        
        prod_sales_ty_v['Rank_TY'] = prod_sales_ty_v['Venta neta'].rank(ascending=False, method='min')
        prod_sales_ly_v['Rank_LY'] = prod_sales_ly_v['Venta neta'].rank(ascending=False, method='min')
        
        prod_sales_v = pd.merge(prod_sales_ly_v, prod_sales_ty_v, on='(I) Producto Interno', how='outer', suffixes=('_LY', '_TY')).fillna(0)
        
        top_prods_v = prod_sales_v.sort_values(by='Venta neta_LY', ascending=False).head(15)
        
        if not top_prods_v.empty:
            top_prods_v = top_prods_v.sort_values(by='Venta neta_LY', ascending=True)
            top_prods_v['Prod_Corto'] = top_prods_v['(I) Producto Interno'].apply(truncate_name)
            top_prods_v['Prod_Label'] = top_prods_v.apply(lambda x: generate_trend_label(x, 'Prod_Corto'), axis=1)
            
            fig_top_prod_v = go.Figure()
            fig_top_prod_v.add_trace(go.Bar(
                y=top_prods_v['Prod_Label'], x=top_prods_v['Venta neta_LY'], name=f"Base ({last_year})",
                orientation='h', marker_color='#3A4252',
                text=top_prods_v['Venta neta_LY'].apply(lambda x: f"${x/1000000:.1f}M" if x>=1000000 else f"${x/1000:.0f}K"),
                textposition='inside', textfont=dict(color='#A0AAB5', size=10)
            ))
            fig_top_prod_v.add_trace(go.Bar(
                y=top_prods_v['Prod_Label'], x=top_prods_v['Venta neta_TY'], name=f"Actual ({current_year})",
                orientation='h', marker_color='#00FF85',
                text=top_prods_v['Venta neta_TY'].apply(lambda x: f"${x/1000000:.1f}M" if x>=1000000 else f"${x/1000:.0f}K"),
                textposition='inside', textfont=dict(color='white', size=10)
            ))
            fig_top_prod_v.update_layout(
                barmode='group', plot_bgcolor='rgba(0,0,0,0)', paper_bgcolor='rgba(0,0,0,0)',
                font=dict(color='#FAFAFA'), xaxis=dict(showgrid=True, gridcolor='#333', title="Ventas ($)"),
                yaxis=dict(showgrid=False), legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(color="#FAFAFA")),
                margin=dict(l=0, r=20, t=40, b=0), height=450
            )
            st.plotly_chart(fig_top_prod_v, use_container_width=True)
        else:
            st.info("No hay datos de productos.")

    with col_prod_right_v:
        st.markdown("#### 🏆 Top Locales (Comparativa Anual)")
        st.caption(f"Comparación de ventas ({last_year} vs {current_year}). Etiquetas: [Rank {last_year} ➔ Rank {current_year}]")
        
        loc_sales_ty_v = df_ty.groupby('(L) Local')['Venta neta'].sum().reset_index()
        loc_sales_ly_v = df_ly.groupby('(L) Local')['Venta neta'].sum().reset_index()
        
        loc_sales_ty_v['Rank_TY'] = loc_sales_ty_v['Venta neta'].rank(ascending=False, method='min')
        loc_sales_ly_v['Rank_LY'] = loc_sales_ly_v['Venta neta'].rank(ascending=False, method='min')
        
        loc_sales_v = pd.merge(loc_sales_ly_v, loc_sales_ty_v, on='(L) Local', how='outer', suffixes=('_LY', '_TY')).fillna(0)
        top_locales_v = loc_sales_v.sort_values(by='Venta neta_LY', ascending=False).head(15)
        
        if not top_locales_v.empty:
            top_locales_v = top_locales_v.sort_values(by='Venta neta_LY', ascending=True)
            top_locales_v['Local_Corto'] = top_locales_v['(L) Local'].apply(truncate_name)
            top_locales_v['Local_Label'] = top_locales_v.apply(lambda x: generate_trend_label(x, 'Local_Corto'), axis=1)
            
            fig_top_loc_v = go.Figure()
            fig_top_loc_v.add_trace(go.Bar(
                y=top_locales_v['Local_Label'], x=top_locales_v['Venta neta_LY'], name=f"Base ({last_year})",
                orientation='h', marker_color='#3A4252',
                text=top_locales_v['Venta neta_LY'].apply(lambda x: f"${x/1000000:.1f}M" if x>=1000000 else f"${x/1000:.0f}K"),
                textposition='inside', textfont=dict(color='#A0AAB5', size=10)
            ))
            fig_top_loc_v.add_trace(go.Bar(
                y=top_locales_v['Local_Label'], x=top_locales_v['Venta neta_TY'], name=f"Actual ({current_year})",
                orientation='h', marker_color='#00b4d8',
                text=top_locales_v['Venta neta_TY'].apply(lambda x: f"${x/1000000:.1f}M" if x>=1000000 else f"${x/1000:.0f}K"),
                textposition='inside', textfont=dict(color='white', size=10)
            ))
            fig_top_loc_v.update_layout(
                barmode='group', plot_bgcolor='rgba(0,0,0,0)', paper_bgcolor='rgba(0,0,0,0)', font=dict(color='#FAFAFA'),
                xaxis=dict(showgrid=True, gridcolor='#333', title="Ventas ($)"), yaxis=dict(showgrid=False), 
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(color="#FAFAFA")),
                margin=dict(l=0, r=20, t=40, b=0), height=450
            )
            st.plotly_chart(fig_top_loc_v, use_container_width=True)
        else:
            st.info("No hay datos de ventas.")

with tab_prod_uni:
    col_prod_left_u, col_prod_right_u = st.columns(2)
    
    with col_prod_left_u:
        st.markdown("#### 🏆 Top Productos (Comparativa Anual)")
        st.caption(f"Comparación en unidades ({last_year} vs {current_year}). Etiquetas: [Rank {last_year} ➔ Rank {current_year}]")

        prod_sales_ty_u = df_ty.groupby('(I) Producto Interno')['Unidades vendidas'].sum().reset_index()
        prod_sales_ly_u = df_ly.groupby('(I) Producto Interno')['Unidades vendidas'].sum().reset_index()
        
        prod_sales_ty_u['Rank_TY'] = prod_sales_ty_u['Unidades vendidas'].rank(ascending=False, method='min')
        prod_sales_ly_u['Rank_LY'] = prod_sales_ly_u['Unidades vendidas'].rank(ascending=False, method='min')
        
        prod_sales_u = pd.merge(prod_sales_ly_u, prod_sales_ty_u, on='(I) Producto Interno', how='outer', suffixes=('_LY', '_TY')).fillna(0)
        top_prods_u = prod_sales_u.sort_values(by='Unidades vendidas_LY', ascending=False).head(15)
        
        if not top_prods_u.empty:
            top_prods_u = top_prods_u.sort_values(by='Unidades vendidas_LY', ascending=True)
            top_prods_u['Prod_Corto'] = top_prods_u['(I) Producto Interno'].apply(truncate_name)
            top_prods_u['Prod_Label'] = top_prods_u.apply(lambda x: generate_trend_label(x, 'Prod_Corto'), axis=1)
            
            fig_top_prod_u = go.Figure()
            fig_top_prod_u.add_trace(go.Bar(
                y=top_prods_u['Prod_Label'], x=top_prods_u['Unidades vendidas_LY'], name=f"Base ({last_year})",
                orientation='h', marker_color='#3A4252',
                text=top_prods_u['Unidades vendidas_LY'].apply(lambda x: f"{x/1000000:.1f}M" if x>=1000000 else (f"{x/1000:.1f}K" if x>=1000 else f"{x:,.0f}")),
                textposition='inside', textfont=dict(color='#A0AAB5', size=10)
            ))
            fig_top_prod_u.add_trace(go.Bar(
                y=top_prods_u['Prod_Label'], x=top_prods_u['Unidades vendidas_TY'], name=f"Actual ({current_year})",
                orientation='h', marker_color='#00FF85',
                text=top_prods_u['Unidades vendidas_TY'].apply(lambda x: f"{x/1000000:.1f}M" if x>=1000000 else (f"{x/1000:.1f}K" if x>=1000 else f"{x:,.0f}")),
                textposition='inside', textfont=dict(color='white', size=10)
            ))
            fig_top_prod_u.update_layout(
                barmode='group', plot_bgcolor='rgba(0,0,0,0)', paper_bgcolor='rgba(0,0,0,0)', font=dict(color='#FAFAFA'),
                xaxis=dict(showgrid=True, gridcolor='#333', title="Unidades"), yaxis=dict(showgrid=False), 
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(color="#FAFAFA")),
                margin=dict(l=0, r=20, t=40, b=0), height=450
            )
            st.plotly_chart(fig_top_prod_u, use_container_width=True)
        else:
            st.info("No hay datos de productos.")

    with col_prod_right_u:
        st.markdown("#### 🏆 Top Locales (Comparativa Anual)")
        st.caption(f"Comparación en unidades ({last_year} vs {current_year}). Etiquetas: [Rank {last_year} ➔ Rank {current_year}]")
        
        loc_sales_ty_u = df_ty.groupby('(L) Local')['Unidades vendidas'].sum().reset_index()
        loc_sales_ly_u = df_ly.groupby('(L) Local')['Unidades vendidas'].sum().reset_index()
        
        loc_sales_ty_u['Rank_TY'] = loc_sales_ty_u['Unidades vendidas'].rank(ascending=False, method='min')
        loc_sales_ly_u['Rank_LY'] = loc_sales_ly_u['Unidades vendidas'].rank(ascending=False, method='min')
        
        loc_sales_u = pd.merge(loc_sales_ly_u, loc_sales_ty_u, on='(L) Local', how='outer', suffixes=('_LY', '_TY')).fillna(0)
        top_locales_u = loc_sales_u.sort_values(by='Unidades vendidas_LY', ascending=False).head(15)
        
        if not top_locales_u.empty:
            top_locales_u = top_locales_u.sort_values(by='Unidades vendidas_LY', ascending=True)
            top_locales_u['Local_Corto'] = top_locales_u['(L) Local'].apply(truncate_name)
            top_locales_u['Local_Label'] = top_locales_u.apply(lambda x: generate_trend_label(x, 'Local_Corto'), axis=1)
            
            fig_top_loc_u = go.Figure()
            fig_top_loc_u.add_trace(go.Bar(
                y=top_locales_u['Local_Label'], x=top_locales_u['Unidades vendidas_LY'], name=f"Base ({last_year})",
                orientation='h', marker_color='#3A4252',
                text=top_locales_u['Unidades vendidas_LY'].apply(lambda x: f"{x/1000000:.1f}M" if x>=1000000 else (f"{x/1000:.1f}K" if x>=1000 else f"{x:,.0f}")),
                textposition='inside', textfont=dict(color='#A0AAB5', size=10)
            ))
            fig_top_loc_u.add_trace(go.Bar(
                y=top_locales_u['Local_Label'], x=top_locales_u['Unidades vendidas_TY'], name=f"Actual ({current_year})",
                orientation='h', marker_color='#00b4d8',
                text=top_locales_u['Unidades vendidas_TY'].apply(lambda x: f"{x/1000000:.1f}M" if x>=1000000 else (f"{x/1000:.1f}K" if x>=1000 else f"{x:,.0f}")),
                textposition='inside', textfont=dict(color='white', size=10)
            ))
            fig_top_loc_u.update_layout(
                barmode='group', plot_bgcolor='rgba(0,0,0,0)', paper_bgcolor='rgba(0,0,0,0)', font=dict(color='#FAFAFA'),
                xaxis=dict(showgrid=True, gridcolor='#333', title="Unidades"), yaxis=dict(showgrid=False), 
                legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, font=dict(color="#FAFAFA")),
                margin=dict(l=0, r=20, t=40, b=0), height=450
            )
            st.plotly_chart(fig_top_loc_u, use_container_width=True)
        else:
            st.info("No hay datos de ventas.")


# --- Out of Stock / Critical Combinations ---
st.markdown("---")
st.markdown("#### 🕵️‍♂️ Diagnóstico de Quiebres: Local + Producto Crítico")
st.caption("Descubre exactamente en qué Local está cayendo tu Producto, e identifica si es un problema de rotación o un Quiebre de Stock basado en la fecha de su última venta.")

loc_prod_ty = df_ty.groupby(['(L) Local', '(T2) Gestor', '(I) Producto Interno']).agg(
    Venta_neta_TY=('Venta neta', 'sum'),
    Unidades_TY=('Unidades vendidas', 'sum'),
    Fecha_Max=('Fecha', 'max')
).reset_index()

loc_prod_ly = df_ly.groupby(['(L) Local', '(T2) Gestor', '(I) Producto Interno']).agg(
    Venta_neta_LY=('Venta neta', 'sum'),
    Unidades_LY=('Unidades vendidas', 'sum')
).reset_index()

loc_prod_var = pd.merge(loc_prod_ty, loc_prod_ly, on=['(L) Local', '(T2) Gestor', '(I) Producto Interno'], how='outer')
loc_prod_var['Venta_neta_TY'] = loc_prod_var['Venta_neta_TY'].fillna(0)
loc_prod_var['Venta_neta_LY'] = loc_prod_var['Venta_neta_LY'].fillna(0)
loc_prod_var['Unidades_TY'] = loc_prod_var['Unidades_TY'].fillna(0)
loc_prod_var['Unidades_LY'] = loc_prod_var['Unidades_LY'].fillna(0)

loc_prod_var['Pérdida ($)'] = loc_prod_var['Venta_neta_TY'] - loc_prod_var['Venta_neta_LY']
loc_prod_var['Pérdida (Unds)'] = loc_prod_var['Unidades_TY'] - loc_prod_var['Unidades_LY']

# Get top 20 worst store+product combinations
top_critical = loc_prod_var[loc_prod_var['Pérdida ($)'] < 0].sort_values(by='Pérdida ($)', ascending=True).head(20).copy()

if not top_critical.empty and not df_ty.empty:
    max_date_overall = df_ty['Fecha'].max()
    
    def calculate_status(row):
        if pd.isna(row['Fecha_Max']):
            return "❌ Sin venta este año"
        else:
            days = (max_date_overall - row['Fecha_Max']).days
            if days <= 2:
                return "✅ Venta Activa (Rotación lenta)"
            elif days <= 7:
                return f"⚠️ Quiebre Leve: {days} días sin venta"
            else:
                return f"🚨 QUIEBRE CRÍTICO: {days} días sin venta"
                
    top_critical['Última Venta'] = top_critical['Fecha_Max'].dt.strftime('%d-%m-%Y').fillna("N/A")
    top_critical['Estado (Posible Quiebre)'] = top_critical.apply(calculate_status, axis=1)
    top_critical['Pérdida ($)'] = top_critical['Pérdida ($)'].apply(lambda x: f"${x:,.0f}")
    top_critical['Pérdida (Unds)'] = top_critical['Pérdida (Unds)'].apply(lambda x: f"{x:,.0f}")
    
    display_cols = ['(L) Local', '(I) Producto Interno', '(T2) Gestor', 'Pérdida ($)', 'Pérdida (Unds)', 'Última Venta', 'Estado (Posible Quiebre)']
    
    st.dataframe(
        top_critical[display_cols],
        column_config={
            "(L) Local": st.column_config.TextColumn("Local Crítico", width="medium"),
            "(I) Producto Interno": st.column_config.TextColumn("Producto Crítico", width="large"),
            "(T2) Gestor": st.column_config.TextColumn("Gestor", width="small"),
            "Pérdida ($)": st.column_config.TextColumn("Caída ($) ↓", width="small"),
            "Pérdida (Unds)": st.column_config.TextColumn("Caída (Unds) ↓", width="small"),
            "Última Venta": st.column_config.TextColumn("Última Venta", width="small"),
            "Estado (Posible Quiebre)": st.column_config.TextColumn("Alerta de Quiebre", width="medium")
        },
        hide_index=True,
        use_container_width=True,
        height=600
    )
else:
    st.info("No hay combinaciones críticas para mostrar en este filtro.")

# --- ANALISIS PROMOCIONAL ---
st.markdown("---")
st.markdown("### 🛒 Análisis de Efectividad Promocional (Promo ROI)")
st.caption("Cruce automatizado entre el Calendario de Acuerdos Comerciales (AC) y la venta real en Cadenas Walmart (Lider, Express, aCuenta). Mide el 'Lift' o levantamiento en unidades.")

with st.expander("ℹ️ ¿Cómo se calcula la Efectividad de la Promoción?"):
    st.markdown("""
    Para medir la efectividad real de cada promoción, utilizamos la siguiente metodología de comparación:
    
    1. **Venta en Promoción:** Se agrupan todas las ventas del producto durante los días exactos de vigencia del Acuerdo Comercial.
    2. **Venta Base (Periodo Anterior):** Se toma un periodo espejo, es decir, la misma cantidad de días inmediatamente anteriores al inicio de la promoción, para establecer cuál era el ritmo de venta habitual.
    3. **Ajuste por días cerrados:** Para asegurar una comparación justa frente a feriados irrenunciables o cierres de local, el cálculo se hace en base a la **Venta Promedio Diaria** (considerando únicamente los días en que las tiendas estuvieron efectivamente abiertas).
    4. **Impacto Neto (Lift %):** Finalmente, cruzamos ambos promedios diarios. Por ejemplo, si un producto vendía en promedio 10 unidades diarias antes del AC, y durante el AC subió a 15 unidades diarias, obtenemos un crecimiento real (Lift) del **+50%**.
    """)

df_promo_res = load_promo_data(promo_mtime)

if not df_promo_res.empty:
    display_promo = df_promo_res.copy()
    
    def format_lift(val):
        if val > 0: return f"🚀 +{val:.1f}%"
        elif val < 0: return f"🔻 {val:.1f}%"
        return "0%"
        
    display_promo['Inicio'] = display_promo['Inicio'].dt.strftime('%d-%b-%y')
    display_promo['Fin'] = display_promo['Fin'].dt.strftime('%d-%b-%y')
    display_promo['Lift (%)'] = display_promo['Lift (%)'].apply(format_lift)
    display_promo['Unidades (Base)'] = display_promo['Unidades (Base)'].apply(lambda x: f"{x:,.0f}")
    display_promo['Unidades (Promo)'] = display_promo['Unidades (Promo)'].apply(lambda x: f"{x:,.0f}")
    display_promo['Precio Base'] = display_promo['Precio Base'].apply(lambda x: f"${x:,.0f}")
    display_promo['Precio Promo'] = display_promo['Precio Promo'].apply(lambda x: f"${x:,.0f}")
    
    st.dataframe(
        display_promo,
        column_order=["Campaña (AC)", "Cadena", "Producto", "Inicio", "Fin", "Días", "Unidades (Base)", "Unidades (Promo)", "Lift (%)", "Precio Base", "Precio Promo"],
        column_config={
            "Cadena": st.column_config.TextColumn("Formato", width="small"),
            "Lift (%)": st.column_config.TextColumn("Impacto (Lift %)", help="Incremento en unidades vendidas durante la promoción versus el mismo periodo justo antes de la promoción.")
        },
        hide_index=True,
        use_container_width=True
    )
else:
    st.info("Procesando datos de promociones o no hay archivo válido disponible...")

# --- Trend Chart: Hueco Promocional (Line Area Overlay) ---
st.markdown("---")

# Bypass the global Month filter for the chart, but keep Retailer/Cadena/Category
df_trend_base = df.copy()
if selected_retailer != 'Todos':
    df_trend_base = df_trend_base[df_trend_base['(L) Retailer'] == selected_retailer]
if selected_cadena != 'Todas':
    df_trend_base = df_trend_base[df_trend_base['(L) Cadena'] == selected_cadena]
if selected_category != 'Todas':
    df_trend_base = df_trend_base[df_trend_base['(I) CATEGORÍA'] == selected_category]

# Force April onwards (Month >= 4)
df_trend_base = df_trend_base[df_trend_base['Month'] >= 4]

df_ty_trend = df_trend_base[df_trend_base['Year'] == current_year]
if not df_ty_trend.empty:
    max_date_ty = df_ty_trend['Fecha'].max()
    try:
        max_date_ly = max_date_ty.replace(year=max_date_ty.year - 1)
    except ValueError:
        max_date_ly = max_date_ty.replace(year=max_date_ty.year - 1, day=28)
    df_ly_trend = df_trend_base[(df_trend_base['Year'] == last_year) & (df_trend_base['Fecha'] <= max_date_ly)]
else:
    df_ly_trend = df_trend_base[df_trend_base['Year'] == last_year]

df_ytd = pd.concat([df_ty_trend, df_ly_trend])
st.markdown("### 📉 Análisis del Vacío Promocional (YTD Walmart)")

wm_cadenas_trend = ['Hiper Lider', 'Express de Lider', 'Express400', 'aCuenta', 'LIDER', 'EXPRESS', 'BOD ACUENTA']
df_ytd_wm = df_ytd[df_ytd['(L) Cadena'].isin(wm_cadenas_trend) | df_ytd['(L) Retailer'].str.contains('WALMART', case=False, na=False)].copy()

col_t1, col_t2, col_t3 = st.columns(3)
with col_t1:
    if 'df_promo_res' in locals() and not df_promo_res.empty:
        valid_db_cadenas = set()
        for c in df_promo_res['Cadena'].dropna().unique():
            c_upper = str(c).upper()
            if 'LIDER' in c_upper: valid_db_cadenas.add('Hiper Lider')
            elif 'EXPRESS' in c_upper: valid_db_cadenas.update(['Express de Lider', 'Express400'])
            elif 'BOD' in c_upper or 'ACUENTA' in c_upper: valid_db_cadenas.add('aCuenta')
            elif 'WALMART' in c_upper: valid_db_cadenas.update(['Hiper Lider', 'Express de Lider', 'Express400', 'aCuenta'])
        avail_cadenas = [c for c in df_ytd_wm['(L) Cadena'].dropna().unique() if c in valid_db_cadenas]
        trend_cadenas = ['Todas las Cadenas'] + sorted(avail_cadenas)
    else:
        trend_cadenas = ['Todas las Cadenas'] + sorted(df_ytd_wm['(L) Cadena'].dropna().unique().tolist())
    trend_cad = st.selectbox("Filtro de Cadena (Gráfico)", trend_cadenas)

with col_t2:
    if 'df_promo_res' in locals() and not df_promo_res.empty:
        trend_acs = ['Todas las Campañas'] + sorted(df_promo_res['Campaña (AC)'].dropna().unique().tolist())
    else:
        trend_acs = ['Todas las Campañas']
    trend_ac = st.selectbox("Filtro de Campaña (Gráfico)", trend_acs)

with col_t3:
    if 'df_promo_res' in locals() and not df_promo_res.empty:
        if trend_ac != 'Todas las Campañas':
            ac_products = df_promo_res[df_promo_res['Campaña (AC)'] == trend_ac]['Producto'].unique().tolist()
        else:
            ac_products = df_promo_res['Producto'].unique().tolist()
        avail_prods = [p for p in df_ytd_wm['(I) Producto Interno'].dropna().unique() if p in ac_products]
        trend_productos = ['Todos los Productos'] + sorted(avail_prods)
    else:
        trend_productos = ['Todos los Productos'] + sorted(df_ytd_wm['(I) Producto Interno'].dropna().unique().tolist())
    trend_prod = st.selectbox("Filtro de Producto (Gráfico)", trend_productos)

if trend_cad != 'Todas las Cadenas':
    df_ytd_wm = df_ytd_wm[df_ytd_wm['(L) Cadena'] == trend_cad]

if trend_ac != 'Todas las Campañas':
    ac_info = df_promo_res[df_promo_res['Campaña (AC)'] == trend_ac]
    ac_products = ac_info['Producto'].unique().tolist()
    
    if trend_prod == 'Todos los Productos':
        df_ytd_wm = df_ytd_wm[df_ytd_wm['(I) Producto Interno'].isin(ac_products)]
    else:
        df_ytd_wm = df_ytd_wm[df_ytd_wm['(I) Producto Interno'] == trend_prod]
        
    # Aísla matemáticamente esta campaña: apaga las promociones en fechas donde esta campaña no estaba activa.
    ac_start = ac_info['Inicio'].min()
    ac_end = ac_info['Fin'].max()
    out_of_bounds = (df_ytd_wm['Fecha'] < ac_start) | (df_ytd_wm['Fecha'] > ac_end)
    df_ytd_wm.loc[out_of_bounds, 'En Promo'] = False

elif trend_prod != 'Todos los Productos':
    df_ytd_wm = df_ytd_wm[df_ytd_wm['(I) Producto Interno'] == trend_prod]

st.caption(f"Comparación semana a semana ({current_year} vs {last_year}). El **área sombreada roja** expone el 'hueco' exacto dejado por la falta de promociones este año. Fíjate cómo la línea verde actual persigue exactamente a la Venta Regular del año pasado.")

# Assign week numbers for perfectly overlapping X-axis
df_ytd_wm['Week_Num'] = df_ytd_wm['Fecha'].dt.isocalendar().week

# Aggregate LY (Last Year)
df_ly_wm = df_ytd_wm[df_ytd_wm['Year'] == last_year]
ly_reg = df_ly_wm[df_ly_wm['En Promo'] == False].groupby('Week_Num')['Unidades vendidas'].sum()
ly_pro = df_ly_wm[df_ly_wm['En Promo'] == True].groupby('Week_Num')['Unidades vendidas'].sum()

# Reindex so all active weeks are aligned
all_weeks = sorted(df_ytd_wm['Week_Num'].unique())
ly_reg = ly_reg.reindex(all_weeks, fill_value=0)
ly_pro = ly_pro.reindex(all_weeks, fill_value=0)
ly_tot = ly_reg + ly_pro

import numpy as np

# Create a realistic baseline 
baseline_ly = ly_reg.copy()

# Treat weeks with any promotional volume as 'contaminated' for the baseline.
promo_weeks = ly_pro > 0
clean_weeks = ~promo_weeks

# Try to use actual mathematical Lift from the promo table if a specific product or AC is selected
applied_lift = False
if (trend_prod != 'Todos los Productos' or trend_ac != 'Todas las Campañas') and 'df_promo_res' in locals() and not df_promo_res.empty:
    prod_promos = df_promo_res.copy()
    
    if trend_ac != 'Todas las Campañas':
        prod_promos = prod_promos[prod_promos['Campaña (AC)'] == trend_ac]
    
    if trend_prod != 'Todos los Productos':
        prod_promos = prod_promos[prod_promos['Producto'] == trend_prod]
        
    if trend_cad != 'Todas las Cadenas':
        # Map DB chain name back to Excel format name to match the promo table
        mapped_cad = trend_cad
        if trend_cad in ['Hiper Lider', 'LIDER']: mapped_cad = 'LIDER'
        elif trend_cad in ['Express de Lider', 'Express400', 'EXPRESS']: mapped_cad = 'EXPRESS'
        elif trend_cad in ['aCuenta', 'BOD ACUENTA']: mapped_cad = 'BOD ACUENTA'
        
        prod_promos = prod_promos[prod_promos['Cadena'].str.contains(mapped_cad, case=False, na=False)]
    
    if not prod_promos.empty and prod_promos['Lift (%)'].mean() > 0:
        avg_lift = prod_promos['Lift (%)'].mean() # This is a percentage, e.g., 53.0
        # Venta Total = Venta Base * (1 + (Lift / 100)) => Venta Base = Venta Total / (1 + (Lift / 100))
        baseline_ly[promo_weeks] = ly_tot[promo_weeks] / (1 + (avg_lift / 100.0))
        applied_lift = True

# Fallback to linear interpolation if no exact Lift % is found, or if looking at macro level
if not applied_lift:
    if clean_weeks.any() and not clean_weeks.all():
        baseline_ly[promo_weeks] = np.nan
        baseline_ly = baseline_ly.interpolate(method='linear').bfill().ffill()

# Safety check: baseline cannot be higher than total sales
baseline_ly = np.minimum(baseline_ly.fillna(0), ly_tot)

# Recalculate true incremental promo volume (Lift) based on this baseline
ly_lift = ly_tot - baseline_ly

# Aggregate TY (This Year)
df_ty_wm = df_ytd_wm[df_ytd_wm['Year'] == current_year]
ty_tot = df_ty_wm.groupby('Week_Num')['Unidades vendidas'].sum().reindex(all_weeks, fill_value=0)

fig_trend = go.Figure()

# 1. LY Baseline (Floor)
fig_trend.add_trace(go.Scatter(
    x=all_weeks,
    y=baseline_ly,
    name=f"Venta Base Estimada ({last_year})",
    line=dict(color='#888888', width=2, dash='dash'),
    mode='lines',
    hovertemplate="Venta Base: %{y:,.0f}<extra></extra>"
))

# 2. LY Total (Ceiling) -> Fill down to LY Regular
# This red area perfectly captures the "Lost Promo Volume"
fig_trend.add_trace(go.Scatter(
    x=all_weeks,
    y=ly_tot,
    name=f"Volumen Promo Perdido ({last_year})",
    line=dict(color='#FFFFFF', width=2),
    mode='lines',
    fill='tonexty',
    fillcolor='rgba(255, 50, 100, 0.5)',
    customdata=ly_lift,
    hovertemplate="Venta Total (LY): %{y:,.0f}<br><b>Volumen Promo (Área Roja): %{customdata:,.0f}</b><extra></extra>"
))

# 3. TY Total (Actual current performance)
fig_trend.add_trace(go.Scatter(
    x=all_weeks,
    y=ty_tot,
    name=f"Venta Real Actual ({current_year})",
    line=dict(color='#00FF85', width=4), # Neon Green
    mode='lines+markers',
    marker=dict(size=6),
    hovertemplate="Venta Real Actual: %{y}<extra></extra>"
))

fig_trend.update_layout(
    plot_bgcolor='rgba(0,0,0,0)',
    paper_bgcolor='rgba(0,0,0,0)',
    font=dict(color='#FAFAFA'),
    xaxis=dict(showgrid=False, title="Semana del Año (1 al 52)", tickmode='linear'),
    yaxis=dict(showgrid=True, gridcolor='#333', title="Unidades Vendidas"),
    margin=dict(l=40, r=20, t=60, b=10),
    height=480,
    hovermode="x unified",
    legend=dict(
        orientation="h", 
        yanchor="bottom", 
        y=1.05, 
        xanchor="center", 
        x=0.5,
        font=dict(color="white", size=13),
        bgcolor="rgba(0,0,0,0.6)",
        bordercolor="rgba(255,255,255,0.2)",
        borderwidth=1
    )
)
st.plotly_chart(fig_trend, use_container_width=True)

st.markdown('---')
if selected_retailer in ['Todos', 'WALMART'] and 'df_promo_res' in locals() and not df_promo_res.empty:
    with st.expander("🔬 Análisis Base vs Base (Aislar Efecto Promociones YTD)", expanded=False):
        st.caption("Al descontar matemáticamente el 'Efecto Promocional' del año pasado, puedes ver la variación real de tu venta regular (peras con peras).")
        
        incremental_units_ly = 0
        incremental_value_ly = 0
        incremental_by_cat = {}
        
        df_ly_wm = df_ly[df_ly['(L) Retailer'].str.contains('WALMART', case=False, na=False)].copy()
        if not df_ly_wm.empty:
            wm_cadenas_map = {
                'LIDER': ['Hiper Lider', 'LIDER'],
                'EXPRESS': ['Express de Lider', 'Express400', 'EXPRESS'],
                'BOD ACUENTA': ['aCuenta', 'BOD ACUENTA']
            }
            
            prod_to_cat = dict(zip(df_ly_wm['(I) Producto Interno'], df_ly_wm['(I) CATEGORÍA']))
            
            for _, row in df_promo_res.iterrows():
                start_p = pd.to_datetime(row['Inicio'])
                end_p = pd.to_datetime(row['Fin'])
                prod_p = row['Producto']
                cad_p = row['Cadena']
                lift_p = row['Lift (%)']
                
                if lift_p <= 0: continue
                
                c_upper = str(cad_p).upper()
                if 'LIDER' in c_upper: target_cads = ['Hiper Lider', 'LIDER']
                elif 'EXPRESS' in c_upper: target_cads = ['Express de Lider', 'Express400', 'EXPRESS']
                elif 'BOD' in c_upper or 'ACUENTA' in c_upper: target_cads = ['aCuenta', 'BOD ACUENTA']
                else: target_cads = []
                
                mask = (df_ly_wm['(I) Producto Interno'] == prod_p) & \
                       (df_ly_wm['(L) Cadena'].isin(target_cads)) & \
                       (df_ly_wm['Fecha'] >= start_p) & \
                       (df_ly_wm['Fecha'] <= end_p)
                
                promo_sales = df_ly_wm[mask]
                if promo_sales.empty: continue
                
                u_promo = promo_sales['Unidades vendidas'].sum()
                v_promo = promo_sales['Venta neta'].sum()
                
                b_u = u_promo / (1 + (lift_p / 100.0))
                inc_u = u_promo - b_u
                avg_price = v_promo / u_promo if u_promo > 0 else 0
                inc_v = inc_u * avg_price
                
                incremental_units_ly += inc_u
                incremental_value_ly += inc_v
                
                cat = prod_to_cat.get(prod_p, 'Desconocida')
                if cat not in incremental_by_cat:
                    incremental_by_cat[cat] = {'inc_u': 0, 'inc_v': 0}
                incremental_by_cat[cat]['inc_u'] += inc_u
                incremental_by_cat[cat]['inc_v'] += inc_v

        if True:
            base_sales_ly = sales_ly - incremental_value_ly
            base_units_ly = units_ly - incremental_units_ly
            
            var_base_val = (sales_ty - base_sales_ly) / base_sales_ly * 100 if base_sales_ly > 0 else 0
            var_base_uni = (units_ty - base_units_ly) / base_units_ly * 100 if base_units_ly > 0 else 0
            
            impact_base_val = sales_ty - base_sales_ly
            impact_base_uni = units_ty - base_units_ly
            
            st.markdown("##### 💰 Análisis Base en Dinero (Venta Neta)")
            c1, c2, c3, c4 = st.columns(4)
            with c1:
                st.markdown(f'<div class="kpi-card" style="border-left-color: #A0AAB5;"><div class="kpi-title">Venta Actual ({current_year})</div><div class="kpi-value">${sales_ty:,.0f}</div></div>', unsafe_allow_html=True)
            with c2:
                st.markdown(f'<div class="kpi-card" style="border-left-color: #A0AAB5;"><div class="kpi-title">Venta Base ({last_year})</div><div class="kpi-value">${base_sales_ly:,.0f}</div><div class="kpi-variance" style="color: #A0AAB5;">-${incremental_value_ly:,.0f} (Efecto Promo)</div></div>', unsafe_allow_html=True)
            with c3:
                var_c = "positive" if var_base_val >= 0 else "negative"
                var_s = "+" if var_base_val > 0 else ""
                st.markdown(f'<div class="kpi-card" style="border-left-color: {"#00FF85" if var_base_val >= 0 else "#FF003C"};"><div class="kpi-title">Variación Real (%)</div><div class="kpi-value {var_c}">{var_s}{var_base_val:.1f}%</div><div class="kpi-variance" style="color: #A0AAB5;">Aislado de Promos</div></div>', unsafe_allow_html=True)
            with c4:
                var_c = "positive" if impact_base_val >= 0 else "negative"
                var_s = "+" if impact_base_val > 0 else ""
                st.markdown(f'<div class="kpi-card" style="border-left-color: {"#00FF85" if impact_base_val >= 0 else "#FF003C"};"><div class="kpi-title">Impacto en Dinero ($)</div><div class="kpi-value {var_c}">{var_s}${impact_base_val:,.0f}</div><div class="kpi-variance" style="color: #A0AAB5;">TY vs Base LY</div></div>', unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)
            st.markdown("##### 📦 Análisis Base en Volumen (Unidades)")
            c1, c2, c3, c4 = st.columns(4)
            with c1:
                st.markdown(f'<div class="kpi-card" style="border-left-color: #A0AAB5;"><div class="kpi-title">Unidades Actuales ({current_year})</div><div class="kpi-value">{units_ty:,.0f}</div></div>', unsafe_allow_html=True)
            with c2:
                st.markdown(f'<div class="kpi-card" style="border-left-color: #A0AAB5;"><div class="kpi-title">Unidades Base ({last_year})</div><div class="kpi-value">{base_units_ly:,.0f}</div><div class="kpi-variance" style="color: #A0AAB5;">-{incremental_units_ly:,.0f} (Efecto Promo)</div></div>', unsafe_allow_html=True)
            with c3:
                var_c = "positive" if var_base_uni >= 0 else "negative"
                var_s = "+" if var_base_uni > 0 else ""
                st.markdown(f'<div class="kpi-card" style="border-left-color: {"#00FF85" if var_base_uni >= 0 else "#FF003C"};"><div class="kpi-title">Variación Real (%)</div><div class="kpi-value {var_c}">{var_s}{var_base_uni:.1f}%</div><div class="kpi-variance" style="color: #A0AAB5;">Aislado de Promos</div></div>', unsafe_allow_html=True)
            with c4:
                var_c = "positive" if impact_base_uni >= 0 else "negative"
                var_s = "+" if impact_base_uni > 0 else ""
                st.markdown(f'<div class="kpi-card" style="border-left-color: {"#00FF85" if impact_base_uni >= 0 else "#FF003C"};"><div class="kpi-title">Impacto en Unidades</div><div class="kpi-value {var_c}">{var_s}{impact_base_uni:,.0f}</div><div class="kpi-variance" style="color: #A0AAB5;">TY vs Base LY</div></div>', unsafe_allow_html=True)

            # Table breakdown by category
            cat_data_val = []
            cat_data_uni = []
            for cat, data in incremental_by_cat.items():
                cat_ly_tot_v = df_ly[df_ly['(I) CATEGORÍA'] == cat]['Venta neta'].sum()
                cat_ty_tot_v = df_ty[df_ty['(I) CATEGORÍA'] == cat]['Venta neta'].sum()
                cat_inc_v = data['inc_v']
                cat_base_ly_v = cat_ly_tot_v - cat_inc_v
                var_oficial_v = (cat_ty_tot_v - cat_ly_tot_v) / cat_ly_tot_v if cat_ly_tot_v > 0 else 0
                var_base_v = (cat_ty_tot_v - cat_base_ly_v) / cat_base_ly_v if cat_base_ly_v > 0 else 0
                
                cat_data_val.append({
                    'Categoría': cat,
                    'Venta LY Oficial': cat_ly_tot_v,
                    'Efecto Promo LY': cat_inc_v,
                    'Venta LY Base': cat_base_ly_v,
                    'Venta TY Actual': cat_ty_tot_v,
                    'Var. Oficial': var_oficial_v,
                    'Var. Base (Sin Promo)': var_base_v
                })
                
                cat_ly_tot_u = df_ly[df_ly['(I) CATEGORÍA'] == cat]['Unidades vendidas'].sum()
                cat_ty_tot_u = df_ty[df_ty['(I) CATEGORÍA'] == cat]['Unidades vendidas'].sum()
                cat_inc_u = data['inc_u']
                cat_base_ly_u = cat_ly_tot_u - cat_inc_u
                var_oficial_u = (cat_ty_tot_u - cat_ly_tot_u) / cat_ly_tot_u if cat_ly_tot_u > 0 else 0
                var_base_u = (cat_ty_tot_u - cat_base_ly_u) / cat_base_ly_u if cat_base_ly_u > 0 else 0
                
                cat_data_uni.append({
                    'Categoría': cat,
                    'Unids LY Oficial': cat_ly_tot_u,
                    'Efecto Promo LY': cat_inc_u,
                    'Unids LY Base': cat_base_ly_u,
                    'Unids TY Actual': cat_ty_tot_u,
                    'Var. Oficial': var_oficial_u,
                    'Var. Base (Sin Promo)': var_base_u
                })
                
            if cat_data_val:
                st.markdown("<br>", unsafe_allow_html=True)
                df_cat_impact_v = pd.DataFrame(cat_data_val).sort_values('Efecto Promo LY', ascending=False)
                st.markdown("**Desglose del Impacto Promocional por Categoría (Valor $)**")
                st.dataframe(df_cat_impact_v.style.format({
                    'Venta LY Oficial': '${:,.0f}',
                    'Efecto Promo LY': '${:,.0f}',
                    'Venta LY Base': '${:,.0f}',
                    'Venta TY Actual': '${:,.0f}',
                    'Var. Oficial': '{:+.1%}',
                    'Var. Base (Sin Promo)': '{:+.1%}'
                }), use_container_width=True)
                
                st.markdown("<br>", unsafe_allow_html=True)
                df_cat_impact_u = pd.DataFrame(cat_data_uni).sort_values('Efecto Promo LY', ascending=False)
                st.markdown("**Desglose del Impacto Promocional por Categoría (Unidades)**")
                st.dataframe(df_cat_impact_u.style.format({
                    'Unids LY Oficial': '{:,.0f}',
                    'Efecto Promo LY': '{:,.0f}',
                    'Unids LY Base': '{:,.0f}',
                    'Unids TY Actual': '{:,.0f}',
                    'Var. Oficial': '{:+.1%}',
                    'Var. Base (Sin Promo)': '{:+.1%}'
                }), use_container_width=True)
            else:
                st.info("No se registraron promociones con efecto incremental en el periodo base para los filtros seleccionados, por lo que la Venta Base es igual a la Oficial.")
