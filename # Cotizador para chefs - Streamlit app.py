import streamlit as st
import pandas as pd

# ======================
# Función para cargar archivo
# ======================
@st.cache_data
def load_ingredients_file(uploaded_file):
    try:
        return pd.read_excel(uploaded_file, engine="openpyxl")
    except Exception as e:
        st.error(f"Error leyendo archivo: {e}")
        return None


# ======================
# App
# ======================
st.title("Cotizador de fórmulas para Chefs 🍰")

# Guardamos las fases en session_state
if "fase" not in st.session_state:
    st.session_state.fase = 0  # fase 0: espera de archivo
if "formula" not in st.session_state:
    st.session_state.formula = pd.DataFrame(columns=["Ingrediente", "Cantidad (g)", "%"])
if "producto" not in st.session_state:
    st.session_state.producto = {"nombre": "", "codigo": "", "peso_unitario": 0, "unidades": 0}


# ======================
# FASE 0 - Subir archivo de ingredientes
# ======================
if st.session_state.fase == 0:
    uploaded_file = st.file_uploader("📂 Sube el archivo de ingredientes (.xlsx)", type=["xlsx"])
    if uploaded_file:
        df_ing = load_ingredients_file(uploaded_file)
        if df_ing is not None:
            st.session_state.df_ing = df_ing
            st.session_state.ingredientes_lista = df_ing["Nombre"].dropna().unique().tolist()
            st.session_state.fase = 1
            st.rerun()


# ======================
# FASE 1 - Selección de ingredientes
# ======================
elif st.session_state.fase == 1:
    st.header("Fase 1: Ingredientes base")

    ingredientes_seleccionados = st.multiselect(
        "Escribe y selecciona los ingredientes:",
        options=st.session_state.ingredientes_lista,
        placeholder="Busca por nombre..."
    )

    cantidades = {}
    if ingredientes_seleccionados:
        st.subheader("Cantidades usadas")
        for ing in ingredientes_seleccionados:
            cantidades[ing] = st.number_input(
                f"Cantidad de {ing} (en gramos):",
                min_value=0.0,
                step=1.0,
                key=f"cant_{ing}"
            )

    if st.button("Calcular porcentajes y continuar ➡️"):
        df_temp = pd.DataFrame(list(cantidades.items()), columns=["Ingrediente", "Cantidad (g)"])
        if not df_temp.empty:
            total = df_temp["Cantidad (g)"].sum()

            opcion = st.radio("Tipo de porcentaje:", ["Porcentaje normal", "Porcentaje panadero"])
            if opcion == "Porcentaje normal":
                df_temp["%"] = (df_temp["Cantidad (g)"] / total * 100).round(2)
            else:
                harina_ref = st.selectbox("Selecciona la harina de referencia:", df_temp["Ingrediente"].tolist())
                base = df_temp.loc[df_temp["Ingrediente"] == harina_ref, "Cantidad (g)"].values[0]
                df_temp["%"] = (df_temp["Cantidad (g)"] / base * 100).round(2)

            st.session_state.formula = pd.concat([st.session_state.formula, df_temp], ignore_index=True)

            peso_unitario = st.number_input("Peso de cada unidad producida (g):", min_value=1.0, step=1.0)
            if peso_unitario > 0:
                total_lote = total
                unidades = int(total_lote / peso_unitario)
                st.session_state.producto["peso_unitario"] = peso_unitario
                st.session_state.producto["unidades"] = unidades
                st.success(f"Se producirán {unidades} unidades.")

            st.session_state.fase = 2
            st.rerun()


# ======================
# FASE 2 - Toppings, decoración o empaque
# ======================
elif st.session_state.fase == 2:
    st.header("Fase 2: Toppings, decoración o empaque")

    opcion = st.radio("¿Deseas añadir algo más?", ["No, terminar", "Topping/Decoración", "Empaque"])

    if opcion == "No, terminar":
        st.session_state.fase = 3
        st.rerun()

    elif opcion in ["Topping/Decoración", "Empaque"]:
        ingredientes_extra = st.multiselect(
            f"Selecciona {opcion.lower()}:",
            options=st.session_state.ingredientes_lista,
            placeholder="Busca por nombre..."
        )

        cantidades_extra = {}
        if ingredientes_extra:
            for ing in ingredientes_extra:
                if opcion == "Empaque":
                    cantidades_extra[ing] = st.number_input(
                        f"Cantidad de {ing} (unidades por empaque):",
                        min_value=1,
                        step=1,
                        key=f"cant_{ing}"
                    )
                else:
                    cantidades_extra[ing] = st.number_input(
                        f"Cantidad de {ing} (en gramos):",
                        min_value=0.0,
                        step=1.0,
                        key=f"cant_{ing}"
                    )

        if st.button("Añadir y continuar ➡️"):
            df_temp = pd.DataFrame(list(cantidades_extra.items()), columns=["Ingrediente", "Cantidad (g)"])
            if not df_temp.empty:
                total = df_temp["Cantidad (g)"].sum()
                df_temp["%"] = (df_temp["Cantidad (g)"] / total * 100).round(2)
                st.session_state.formula = pd.concat([st.session_state.formula, df_temp], ignore_index=True)

            st.session_state.fase = 2  # seguir en la misma fase para permitir más añadidos
            st.rerun()


# ======================
# FASE 3 - Resumen y exportación
# ======================
elif st.session_state.fase == 3:
    st.header("Fase 3: Fórmula completa")

    st.session_state.producto["nombre"] = st.text_input("Nombre del producto:", value=st.session_state.producto.get("nombre", ""))
    st.session_state.producto["codigo"] = st.text_input("Código del producto:", value=st.session_state.producto.get("codigo", ""))

    st.subheader("📊 Fórmula final")
    st.dataframe(st.session_state.formula)

    if st.button("📥 Exportar a Excel"):
        file_name = f"formula_{st.session_state.producto['codigo']}.xlsx"
        st.session_state.formula.to_excel(file_name, index=False)
        st.success(f"Archivo generado: {file_name}")

