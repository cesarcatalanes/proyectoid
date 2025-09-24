import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
from difflib import get_close_matches

# -----------------------------
# Streamlit App: Formula Builder
# -----------------------------

st.set_page_config(page_title="Constructor de Fórmulas", layout="wide")

# Helpers
LB_TO_G = 453.59237

@st.cache_data
def load_ingredients_df(uploaded_file):
    """Carga archivo con lista de ingredientes disponibles, intentando mapear columnas comunes."""
    if uploaded_file is None:
        return pd.DataFrame(columns=["ingredient", "code", "category", "uom"])

    try:
        if uploaded_file.name.lower().endswith('.csv'):
            df = pd.read_csv(uploaded_file)
        else:
            df = pd.read_excel(uploaded_file)
    except Exception as e:
        st.error(f"Error al leer el archivo: {e}")
        return pd.DataFrame(columns=["ingredient", "code", "category", "uom"])

    # Normalizar nombres de columnas
    rename_map = {}
    for col in df.columns:
        c = col.strip().lower()
        if 'ingred' in c:
            rename_map[col] = 'ingredient'
        elif 'codigo' in c or 'code' in c:
            rename_map[col] = 'code'
        elif 'categ' in c:
            rename_map[col] = 'category'
        elif 'uom' in c or 'unidad' in c or 'medida' in c:
            rename_map[col] = 'uom'
    df = df.rename(columns=rename_map)

    # Asegurar columnas mínimas
    for col in ["ingredient", "code", "category", "uom"]:
        if col not in df.columns:
            df[col] = ""

    df['ingredient'] = df['ingredient'].astype(str).str.strip()
    df['uom'] = df['uom'].astype(str).str.strip().str.upper()
    return df[["ingredient","code","category","uom"]]


def suggest_match(query, choices, n=8, cutoff=0.1):
    if not query:
        return []
    q = query.lower()
    substr = [c for c in choices if q in c.lower()]
    if substr:
        return substr[:n]
    return get_close_matches(query, choices, n=n, cutoff=0.1)


def grams(value, uom):
    """Convierte un valor a gramos según la unidad de medida original (uom)."""
    if pd.isna(value) or value == "":
        return 0.0
    try:
        v = float(value)
    except:
        return 0.0
    u = str(uom).strip().upper()
    if u in ["LB", "LIBRA", "LIBRAS"]:
        return v * LB_TO_G
    elif u in ["G", "GRAMO", "GRAMOS"]:
        return v
    elif u in ["KG", "KILO", "KILOS"]:
        return v * 1000
    else:
        # Si no sabemos la UOM, asumimos que ya está en gramos
        return v


def compute_percentages(df_batch, baker_mode=False, baker_base_index=None, baker_base_custom=None):
    total = df_batch['amount_g'].sum()
    if total == 0:
        df_batch['percent_total'] = 0.0
    else:
        df_batch['percent_total'] = df_batch['amount_g'] / total * 100

    if baker_mode:
        if baker_base_index is not None and 0 <= baker_base_index < len(df_batch):
            base_w = df_batch.loc[baker_base_index, 'amount_g']
            if base_w == 0:
                df_batch['percent_baker'] = np.nan
            else:
                df_batch['percent_baker'] = df_batch['amount_g'] / base_w * 100
        elif baker_base_custom is not None and baker_base_custom > 0:
            df_batch['percent_baker'] = df_batch['amount_g'] / baker_base_custom * 100
        else:
            df_batch['percent_baker'] = np.nan
    else:
        df_batch['percent_baker'] = np.nan

    return df_batch


def df_to_excel_bytes(dfs: dict):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        for sheet_name, df in dfs.items():
            df.to_excel(writer, sheet_name=sheet_name[:31], index=False)
        writer.save()
    return output.getvalue()

# -----------------------------
# Estado inicial
# -----------------------------
if 'phase' not in st.session_state:
    st.session_state.phase = 1
if 'batches' not in st.session_state:
    st.session_state.batches = []
if 'ingredients_df' not in st.session_state:
    st.session_state.ingredients_df = pd.DataFrame(columns=['ingredient','code','category','uom'])

st.title('Constructor de Fórmulas - Fases para Chefs')

# Sidebar: catálogo
with st.sidebar:
    st.header('Catálogo de ingredientes')
    uploaded = st.file_uploader('Sube CSV/XLSX con columnas (Ingrediente, Código, Categoría, UOM)', type=['csv','xlsx','xls'])
    if uploaded is not None:
        st.session_state.ingredients_df = load_ingredients_df(uploaded)
        st.success(f"Cargados {len(st.session_state.ingredients_df)} ingredientes")
    st.markdown('---')
    st.write(f"Fase actual: {st.session_state.phase}")
    st.write(f"Fases agregadas: {len(st.session_state.batches)}")

# -----------------------------
# Función común para añadir ingredientes (usada en todas las fases)
# -----------------------------
def ingredient_phase(title, phase_type, next_phase, ask_unit_weight=True, ask_pack=False):
    st.header(title)

    query = st.text_input('Buscar ingrediente')
    choices = st.session_state.ingredients_df['ingredient'].tolist()
    matches = suggest_match(query, choices, n=10) if query else []
    selected = st.selectbox('Coincidencias', options=[""]+matches)

    if 'current_phase_items' not in st.session_state:
        st.session_state.current_phase_items = []

    if selected:
        row = st.session_state.ingredients_df[st.session_state.ingredients_df['ingredient']==selected].iloc[0]
        uom_default = row['uom'] if row['uom'] else "g"
        st.write(f"Unidad del catálogo: **{uom_default}**")
        amount = st.number_input(f'Cantidad en {uom_default}', min_value=0.0, format="%f")

        if st.button('Agregar ingrediente'):
            st.session_state.current_phase_items.append({
                'ingredient': row['ingredient'],
                'code': row['code'],
                'category': row['category'],
                'uom_original': uom_default,
                'amount_input': amount,
                'amount_g': grams(amount, uom_default)
            })
            st.experimental_rerun()

    if st.session_state.current_phase_items:
        df_items = pd.DataFrame(st.session_state.current_phase_items)
        st.subheader('Ingredientes agregados')
        st.dataframe(df_items)

        # Selección de porcentaje
        pct_mode = st.radio('Elija cálculo de porcentajes', ['Porcentaje panadero','Porcentaje sobre total'])
        baker_mode = (pct_mode=='Porcentaje panadero')

        baker_base_choice = None
        baker_base_custom = None
        if baker_mode:
            base_options = [f"{i} - {it['ingredient']}" for i,it in enumerate(st.session_state.current_phase_items)]
            if base_options:
                base_sel = st.selectbox('Ingrediente base', ['Ninguno']+base_options)
                if base_sel != 'Ninguno':
                    baker_base_choice = int(base_sel.split(' - ')[0])
            baker_base_custom = st.number_input('Valor base personalizado (g)', min_value=0.0, format="%f")

        df_calc = compute_percentages(pd.DataFrame(st.session_state.current_phase_items), baker_mode, baker_base_choice, baker_base_custom if baker_base_custom>0 else None)
        st.dataframe(df_calc)

        weight_per_unit = None
        pack_units = None

        if ask_unit_weight:
            weight_per_unit = st.number_input('Peso por unidad (g)', min_value=0.0, format="%f")
            if st.button('Calcular unidades totales'):
                total_g = df_calc['amount_g'].sum()
                if weight_per_unit>0:
                    st.success(f"Unidades: {total_g/weight_per_unit:.2f}")

        if ask_pack:
            pack_units = st.number_input('Unidades por empaque', min_value=1, step=1)

        if st.button('Guardar fase y continuar'):
            st.session_state.batches.append({
                'type': phase_type,
                'items': df_calc.to_dict(orient='records'),
                'weight_per_unit_g': float(weight_per_unit) if weight_per_unit else None,
                'pack_units': int(pack_units) if pack_units else None
            })
            st.session_state.current_phase_items=[]
            st.session_state.phase=next_phase
            st.experimental_rerun()

# -----------------------------
# FASES
# -----------------------------
if st.session_state.phase == 1:
    ingredient_phase("Fase 1 — Ingredientes base", "base", 2, ask_unit_weight=True)

elif st.session_state.phase == 2:
    st.header("Fase 2 — ¿Deseas añadir algo más?")
    choice = st.radio("Selecciona una opción", ["Topping/Decoración","Empaque","Finalizar"])
    if choice=="Topping/Decoración":
        ingredient_phase("Fase 2 — Topping/Decoración", "topping", 2, ask_unit_weight=True)
    elif choice=="Empaque":
        ingredient_phase("Fase 2 — Empaque", "empaque", 2, ask_unit_weight=False, ask_pack=True)
    elif choice=="Finalizar":
        st.session_state.phase = 3
        st.experimental_rerun()

elif st.session_state.phase == 3:
    st.header("Fase 3 — Fórmula final")
    product_name = st.text_input("Nombre del producto")
    product_code = st.text_input("Código del producto")

    all_rows = []
    for b in st.session_state.batches:
        for r in b['items']:
            r_copy = r.copy()
            r_copy['fase'] = b['type']
            r_copy['peso_unitario_g'] = b.get('weight_per_unit_g',None)
            r_copy['unidades_por_empaque'] = b.get('pack_units',None)
            all_rows.append(r_copy)

    df_final = pd.DataFrame(all_rows)
    st.dataframe(df_final)

    if st.button("Exportar fórmula a Excel"):
        dfs = {"Formula": df_final}
        bytes_file = df_to_excel_bytes(dfs)
        st.download_button("Descargar Excel", data=bytes_file, file_name=f"formula_{product_code or 'producto'}.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


