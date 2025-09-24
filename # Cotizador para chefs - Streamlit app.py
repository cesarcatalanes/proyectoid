# Cotizador para chefs - Streamlit app
# Español: flujo por fases para crear fórmulas, porcentajes (panadero y normales), toppings/packaging y exportar a XLSX
# Requisitos: streamlit, pandas, openpyxl (para exportar). Ejecutar: streamlit run cotizador_streamlit.py

import streamlit as st
import pandas as pd
import io
import base64
from difflib import get_close_matches
from typing import List

# --- Helpers ---
GRAMS_PER_POUND = 453.59237

def load_ingredients_file(uploaded_file):
    try:
        df = pd.read_csv(uploaded_file)
    except Exception:
        uploaded_file.seek(0)
        df = pd.read_excel(uploaded_file)
    # Normalize columns: require at least 'name' column
    df.columns = [c.strip() for c in df.columns]
    if 'name' not in [c.lower() for c in df.columns]:
        st.error("El archivo debe contener una columna llamada 'name' con el nombre de los ingredientes.")
        return None
    # Make lowercase name mapping
    df.rename(columns={c: c.lower() for c in df.columns}, inplace=True)
    if 'name' not in df.columns:
        # try to find similar
        matches = [c for c in df.columns if c.lower()=='name']
        if matches:
            df.rename(columns={matches[0]:'name'}, inplace=True)
    return df


def fuzzy_matches(q: str, choices: List[str], n=5):
    if not q:
        return []
    # use difflib get_close_matches
    return get_close_matches(q, choices, n=n, cutoff=0.3)


def grams_from_input(qty: float, unit: str):
    """Convert input quantity to grams. unit can be 'g','kg','lb'"""
    if unit == 'g':
        return qty
    if unit == 'kg':
        return qty * 1000
    if unit == 'lb' or unit == 'lbs' or unit == 'libra' or unit == 'libras':
        return qty * GRAMS_PER_POUND
    # default assume grams
    return qty


def to_excel_bytes(df: pd.DataFrame):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Formula')
        writer.save()
    return buffer.getvalue()


# --- Session State initialization ---
if 'step' not in st.session_state:
    st.session_state.step = 1
if 'base_ingredients' not in st.session_state:
    st.session_state.base_ingredients = []  # list of dicts
if 'phases' not in st.session_state:
    st.session_state.phases = []  # list of phases each containing ingredients
if 'ingredients_df' not in st.session_state:
    st.session_state.ingredients_df = None
if 'product_name' not in st.session_state:
    st.session_state.product_name = ''
if 'product_code' not in st.session_state:
    st.session_state.product_code = ''
if 'current_phase_type' not in st.session_state:
    st.session_state.current_phase_type = 'Base'

# --- UI ---
st.title("Cotizador de Fórmulas - Chefs (Streamlit)")
st.write("Crea fórmulas en fases, calcula porcentajes (panadero/normal), unidades y exporta a xlsx.")

# Upload ingredient master file (optional)
st.sidebar.header("Archivo de ingredientes (opcional)")
uploaded = st.sidebar.file_uploader("Sube CSV o Excel con la lista de ingredientes (columna 'name' obligatoria)", type=['csv','xlsx','xls'])
if uploaded:
    df_ing = load_ingredients_file(uploaded)
    if df_ing is not None:
        # keep df in session
        st.session_state.ingredients_df = df_ing
        st.sidebar.success(f"Cargado {len(df_ing)} ingredientes.")
else:
    st.sidebar.info("Si no subes archivo, podrás ingresar ingredientes manualmente.")

# Product meta
with st.expander("Información del producto (opcional)"):
    st.session_state.product_name = st.text_input("Nombre del producto", st.session_state.product_name)
    st.session_state.product_code = st.text_input("Código del producto", st.session_state.product_code)

# Step navigation
col1, col2, col3 = st.columns([1,1,1])
with col1:
    if st.button("Fase 1 - Ingredientes base"):
        st.session_state.step = 1
with col2:
    if st.button("Fase 2 - Toppings/Decoración/Empaque"):
        st.session_state.step = 2
with col3:
    if st.button("Fase 3 - Revisar y exportar"):
        st.session_state.step = 3

st.markdown("---")

# ---------- Fase 1: Ingredientes base ----------
if st.session_state.step == 1:
    st.header("Fase 1: Ingreso de ingredientes (base)")
    st.write("Agrega ingredientes uno por uno. Se mostrará el porcentaje de cada ingrediente al finalizar la lista.")

    col_a, col_b = st.columns([2,1])
    with col_a:
        search = st.text_input("Buscar ingrediente (escribe para ver sugerencias)")
        chosen_from_list = None
        if st.session_state.ingredients_df is not None:
            choices = st.session_state.ingredients_df['name'].astype(str).tolist()
            suggestions = fuzzy_matches(search, choices, n=6)
            if suggestions:
                chosen_from_list = st.selectbox("Sugerencias (elige la que corresponda)", options=['(ninguna)'] + suggestions)
            else:
                st.write("No se encontraron sugerencias.")
    with col_b:
        qty = st.number_input("Cantidad (valor)", min_value=0.0, format="%.4f")
        unit = st.selectbox("Unidad", options=['g','kg','lb'])
        price_input = st.number_input("Precio por unidad (opcional)", min_value=0.0, format="%.4f", help="Precio en la unidad que selecciones en el archivo maestro o en la unidad ingresada aquí.")

    add_col, reset_col = st.columns([1,1])
    with add_col:
        if st.button("Agregar ingrediente"):
            # Resolve ingredient details
            if chosen_from_list and chosen_from_list!='(ninguna)':
                name = chosen_from_list
                # try to get extra metadata from df
                row = st.session_state.ingredients_df[st.session_state.ingredients_df['name']==name]
                code = row['code'].iloc[0] if 'code' in row.columns else ''
                uom_master = row['uom'].iloc[0] if 'uom' in row.columns else unit
                price_master = row['price'].iloc[0] if 'price' in row.columns else (price_input if price_input>0 else 0.0)
            else:
                name = search if search else st.text_input("Nombre manual (vacío)")
                code = ''
                uom_master = unit
                price_master = price_input
            grams = grams_from_input(qty, unit)
            if grams <= 0:
                st.error("La cantidad debe ser mayor a 0")
            else:
                ing = {
                    'phase': 'Base',
                    'name': name,
                    'code': code,
                    'qty_input': qty,
                    'unit_input': unit,
                    'grams': grams,
                    'price_per_input_unit': price_master,
                    'uom_master': uom_master,
                    'multiplier': 1.0
                }
                st.session_state.base_ingredients.append(ing)
                st.success(f"Agregado: {name} - {qty} {unit} ({grams:.2f} g)")
    with reset_col:
        if st.button("Limpiar ingredientes base"):
            st.session_state.base_ingredients = []
            st.success("Lista base reiniciada.")

    # Show current base ingredient table
    if st.session_state.base_ingredients:
        st.subheader("Ingredientes ingresados (Base)")
        df_show = pd.DataFrame(st.session_state.base_ingredients)
        df_show_display = df_show[['name','qty_input','unit_input','grams','price_per_input_unit']].rename(
            columns={'qty_input':'Cantidad','unit_input':'Unidad','grams':'Gramos','price_per_input_unit':'Precio'} )
        st.dataframe(df_show_display)

        # Option to proceed to percentage calculations
        if st.button("Calcular porcentajes y definir peso por unidad"):
            # Move these ingredients into a new phase object
            phase = {
                'type':'Base',
                'ingredients': st.session_state.base_ingredients.copy()
            }
            st.session_state.phases.append(phase)
            # reset base list for future phases
            st.session_state.base_ingredients = []
            st.session_state.current_phase_type = 'Base'
            st.session_state.step = 1  # stay but show percentage modal
            st.session_state.show_percentage_modal = True

    # Percentage modal emulation
    if 'show_percentage_modal' in st.session_state and st.session_state.show_percentage_modal:
        # We'll compute percentages for the last phase
        if st.session_state.phases:
            last_phase = st.session_state.phases[-1]
            ing_df = pd.DataFrame(last_phase['ingredients'])
            total_grams = ing_df['grams'].sum()
            st.markdown("---")
            st.subheader("Opciones de porcentaje para la fase Base")
            pct_choice = st.radio("Elige tipo de porcentaje", options=['Porcentaje panadero (bakers %)','Porcentaje normal (sobre 100%)'])

            if pct_choice.startswith('Porcentaje panadero'):
                # Let user pick which ingredient(s) are considered 'harina' base
                names = ing_df['name'].tolist()
                flour_selection = st.multiselect("Selecciona el/los ingrediente(s) que consideras harina (base 100%)", options=names, default=[names[0]] if names else [])
                base_value = st.number_input("Valor base para harina (por defecto 100)", value=100.0)
                if st.button('Aplicar porcentaje panadero'):
                    flour_sum = ing_df[ing_df['name'].isin(flour_selection)]['grams'].sum() if flour_selection else 0
                    if flour_sum <=0:
                        st.error('La suma de harina es 0. Selecciona al menos un ingrediente con cantidad mayor a 0.')
                    else:
                        # compute bakers%
                        ing_df['bakers_percent'] = (ing_df['grams'] / flour_sum) * base_value
                        ing_df['normal_percent'] = (ing_df['grams'] / total_grams) * 100
                        # save into phase
                        st.session_state.phases[-1]['ingredients'] = ing_df.to_dict(orient='records')
                        st.session_state.phases[-1]['total_grams'] = total_grams
                        st.success('Porcentajes aplicados (panadero).')
                        st.session_state.show_percentage_modal = False
                        # go to ask weight per unit
                        st.session_state.step = 1
                        st.session_state.ask_weight_modal = True

            else:
                # normal percent
                apply_var = st.checkbox('Permitir ajustar porcentajes manualmente (variar)')
                if st.button('Aplicar porcentaje normal'):
                    ing_df['normal_percent'] = (ing_df['grams'] / total_grams) * 100
                    # bakers percent default empty
                    ing_df['bakers_percent'] = None
                    st.session_state.phases[-1]['ingredients'] = ing_df.to_dict(orient='records')
                    st.session_state.phases[-1]['total_grams'] = total_grams
                    st.success('Porcentajes normales aplicados.')
                    st.session_state.show_percentage_modal = False
                    st.session_state.ask_weight_modal = True

    # Ask weight per unit modal
    if 'ask_weight_modal' in st.session_state and st.session_state.ask_weight_modal:
        st.markdown('---')
        st.subheader('Peso por unidad y cálculo de unidades')
        weight_per_unit = st.number_input('¿Cuál es el peso de cada unidad (en gramos)?', min_value=1.0, value=100.0)
        if st.button('Calcular unidades producidas con este batch'):
            # update last phase totals
            last_phase = st.session_state.phases[-1]
            total_grams = last_phase.get('total_grams', sum([i['grams'] for i in last_phase['ingredients']]))
            total_units = total_grams / weight_per_unit
            st.session_state.phases[-1]['weight_per_unit_g'] = weight_per_unit
            st.session_state.phases[-1]['units_produced'] = total_units
            st.success(f'Unidades estimadas: {total_units:.2f}')
            st.session_state.ask_weight_modal = False
            # move to decision to continue (phase 2)
            st.session_state.step = 2


# ---------- Fase 2: toppings/decoration/packaging ----------
if st.session_state.step == 2:
    st.header('Fase 2: ¿Deseas añadir topping, decoración, empaque o terminar?')
    choice = st.radio('Elige una opción', options=['Añadir topping/decoración','Añadir empaque','Terminar y pasar a revisión'])

    if choice == 'Terminar y pasar a revisión':
        st.session_state.step = 3
        st.success('Avanzando a Fase 3')
    else:
        st.subheader('Añadir elementos a la fase')
        st.write('El proceso es similar a la Fase 1. Agrega elementos uno a uno.')
        # reuse inputs but track as current second phase list
        if 'current_phase_items' not in st.session_state:
            st.session_state.current_phase_items = []
        col_a, col_b = st.columns([2,1])
        with col_a:
            search2 = st.text_input('Buscar ingrediente (topping/packaging)')
            chosen2 = None
            if st.session_state.ingredients_df is not None:
                choices2 = st.session_state.ingredients_df['name'].astype(str).tolist()
                suggestions2 = fuzzy_matches(search2, choices2, n=6)
                if suggestions2:
                    chosen2 = st.selectbox('Sugerencias', options=['(ninguna)'] + suggestions2, key='sug2')
        with col_b:
            qty2 = st.number_input('Cantidad', min_value=0.0, format='%.4f', key='qty2')
            unit2 = st.selectbox('Unidad', options=['g','kg','lb'], key='unit2')
            price2 = st.number_input('Precio por unidad (opcional)', min_value=0.0, format='%.4f', key='price2')

        add_col, finish_col = st.columns([1,1])
        with add_col:
            if st.button('Agregar elemento a esta fase'):
                name = chosen2 if chosen2 and chosen2!='(ninguna)' else (search2 if search2 else '')
                grams = grams_from_input(qty2, unit2)
                if grams <= 0:
                    st.error('Cantidad debe ser > 0')
                else:
                    ing = {'phase': choice, 'name': name, 'qty_input': qty2, 'unit_input': unit2, 'grams': grams, 'price_per_input_unit': price2}
                    st.session_state.current_phase_items.append(ing)
                    st.success(f'Agregado: {name} - {qty2} {unit2} ({grams:.2f} g)')
        with finish_col:
            if st.button('Finalizar esta fase y volver'):
                # Save current phase details
                if st.session_state.current_phase_items:
                    phase = {
                        'type': choice,
                        'ingredients': st.session_state.current_phase_items.copy()
                    }
                    # compute totals and default percentages relative to this sub-phase
                    dfp = pd.DataFrame(phase['ingredients'])
                    phase['total_grams'] = dfp['grams'].sum()
                    # Add placeholders
                    for ing in phase['ingredients']:
                        ing['normal_percent'] = (ing['grams']/phase['total_grams'])*100 if phase['total_grams']>0 else 0
                        ing['bakers_percent'] = None
                    st.session_state.phases.append(phase)
                    st.session_state.current_phase_items = []
                    st.success('Fase guardada. Puedes agregar otra o ir a revisión.')
                    st.session_state.step = 2
                else:
                    st.info('No hay elementos en la fase para guardar.')

# ---------- Fase 3: Revisar y exportar ----------
if st.session_state.step == 3:
    st.header('Fase 3: Revisión final y exportar')
    st.write('Verifica la fórmula completa y descarga el archivo xlsx.')

    if not st.session_state.phases:
        st.info('No hay fases aún. Vuelve a la Fase 1 o 2 para agregar ingredientes.')
    else:
        # Build a combined dataframe for export
        rows = []
        for i, ph in enumerate(st.session_state.phases, start=1):
            for ing in ph.get('ingredients',[]):
                row = {
                    'Fase': f"{i} - {ph.get('type','')}",
                    'Nombre': ing.get('name',''),
                    'Código': ing.get('code',''),
                    'Cantidad_input': ing.get('qty_input',0),
                    'Unidad_input': ing.get('unit_input',''),
                    'Gramos': ing.get('grams',0),
                    'Porcentaje_normal': ing.get('normal_percent',None),
                    'Porcentaje_panadero': ing.get('bakers_percent',None),
                    'Precio_por_unidad_input': ing.get('price_per_input_unit',None)
                }
                rows.append(row)
        df_export = pd.DataFrame(rows)

        st.subheader('Tabla completa de la fórmula')
        st.dataframe(df_export)

        # Summary: total grams and units if exist
        total_grams_all = df_export['Gramos'].sum()
        st.write(f"Total de gramos usados en todas las fases: {total_grams_all:.2f} g ({total_grams_all/1000:.3f} kg / {total_grams_all/GRAMS_PER_POUND:.3f} lb)")

        # If base phase has units_produced, show
        base_phase = next((p for p in st.session_state.phases if p.get('type')=='Base'), None)
        if base_phase:
            units = base_phase.get('units_produced', None)
            if units:
                st.write(f"Unidades estimadas del batch (según Fase Base): {units:.2f}")

        # Allow user to adjust percentages manually (simple)
        if st.checkbox('Permitir ajustar manualmente porcentajes normales (editar tabla antes de exportar)'):
            edited = st.experimental_data_editor(df_export, num_rows="dynamic")
            df_export = edited

        # Add product info to file
        meta = {'Nombre producto': st.session_state.product_name, 'Código producto': st.session_state.product_code}

        # Export button
        excel_bytes = to_excel_bytes(df_export.assign(**meta))
        st.download_button('Descargar fórmula en XLSX', data=excel_bytes, file_name=f"formula_{st.session_state.product_code or 'sin_codigo'}.xlsx", mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

        # Option to reset everything
        if st.button('Reiniciar todo'):
            for key in ['step','base_ingredients','phases','ingredients_df','product_name','product_code','current_phase_items']:
                if key in st.session_state:
                    del st.session_state[key]
            st.experimental_rerun()


# --- Footer ayuda ---
st.markdown('---')
st.info('Notas: 1) Si subes un archivo maestro de ingredientes con columnas "name","code","price","uom" se auto-completarán datos. 2) El flujo es por fases: Base -> Toppings/Empaque -> Revisión. 3) Si deseas ajustes (por ejemplo, soporte para múltiplos formatos de precio, conversión de unidades distinta o gráficos de fitnes), dime y lo adapto.')
