import streamlit as st
import pandas as pd
import numpy as np

# ==========================
# FUNCIONES DE APOYO
# ==========================
def load_ingredients_df(uploaded_file):
    df = pd.read_excel(uploaded_file, sheet_name="bd proyecto id 2")
    # Crear columna auxiliar para mostrar en la nube
    df["display"] = df["Nombre"] + " (" + df["code"].astype(str) + ")"
    return df

def convert_to_grams(amount, uom):
    """Convierte a gramos según la unidad declarada en catálogo"""
    uom = str(uom).lower()
    if "g" in uom:
        return amount
    elif "lb" in uom or "libra" in uom:
        return amount * 453.592
    elif "kg" in uom:
        return amount * 1000
    elif "mg" in uom:
        return amount / 1000
    else:
        return amount  # fallback

def calculate_percentages(df_phase, tipo="normal", ref_code=None):
    """Calcula porcentaje normal o panadero"""
    if df_phase.empty:
        return df_phase

    df = df_phase.copy()
    if tipo == "normal":
        total = df["grams"].sum()
        df["%"] = df["grams"] / total * 100
    elif tipo == "panadero":
        if ref_code is None:
            return df
        base = df.loc[df["code"] == ref_code, "grams"].values[0]
        df["%"] = df["grams"] / base * 100
    return df

def export_to_excel(df_final, product_name, product_code):
    out_file = f"formula_{product_code}.xlsx"
    with pd.ExcelWriter(out_file, engine="openpyxl") as writer:
        df_final.to_excel(writer, sheet_name="Fórmula", index=False)
        meta = pd.DataFrame({
            "Producto": [product_name],
            "Código": [product_code]
        })
        meta.to_excel(writer, sheet_name="Meta", index=False)
    return out_file


# ==========================
# STREAMLIT APP
# ==========================
st.set_page_config(page_title="Generador de Fórmulas", layout="wide")
st.title("📊 Generador de Fórmulas - Innovación & Desarrollo")

# Upload del catálogo
st.sidebar.header("Catálogo de Ingredientes")
uploaded_file = st.sidebar.file_uploader("Sube la BD de ingredientes (xlsx)", type=["xlsx"])

if uploaded_file:
    df_catalog = load_ingredients_df(uploaded_file)

    if "fases" not in st.session_state:
        st.session_state.fases = []  # lista de dataframes por fase
        st.session_state.actual = 0

    fase = st.session_state.actual
    st.subheader(f"Fase {fase+1}")

    # ==========================
    # Selección de ingredientes
    # ==========================
    seleccionados = st.multiselect(
        "Elige ingredientes (busca por nombre o código):",
        options=df_catalog["display"].tolist()
    )

    fase_rows = []
    for sel in seleccionados:
        row = df_catalog[df_catalog["display"] == sel].iloc[0]
        cantidad = st.number_input(
            f"Ingrese cantidad de {row['Nombre']} ({row['uom']})",
            min_value=0.0, step=0.1, key=f"cant_{row['code']}_{fase}"
        )
        gramos = convert_to_grams(cantidad, row["uom"])
        fase_rows.append({
            "Nombre": row["Nombre"],
            "code": row["code"],
            "uom": row["uom"],
            "cantidad_original": cantidad,
            "grams": gramos,
            "price": row["price"]
        })

    df_fase = pd.DataFrame(fase_rows)

    if not df_fase.empty:
        # Tipo de porcentaje
        tipo = st.radio("Selecciona tipo de porcentaje:", ["normal", "panadero"], horizontal=True, key=f"pct_{fase}")

        if tipo == "panadero":
            ref = st.selectbox("Selecciona ingrediente base (harina)", df_fase["display"] if "display" in df_fase else df_fase["Nombre"], key=f"ref_{fase}")
            ref_code = df_fase[df_fase["Nombre"] == ref]["code"].values[0] if "Nombre" in df_fase.columns else None
        else:
            ref_code = None

        df_fase = calculate_percentages(df_fase, tipo=tipo, ref_code=ref_code)
        st.dataframe(df_fase)

        # Peso y unidades
        peso_unitario = st.number_input("Peso de cada unidad producida (g):", min_value=1.0, step=1.0, key=f"peso_{fase}")
        total_gramos = df_fase["grams"].sum()
        unidades = int(total_gramos / peso_unitario)
        st.write(f"🔢 Total gramos batch: {total_gramos:.2f} g → Unidades: {unidades}")

        # Guardar fase
        if st.button("Guardar fase y continuar ➡️", key=f"next_{fase}"):
            st.session_state.fases.append(df_fase)
            st.session_state.actual += 1

    # ==========================
    # Finalizar receta
    # ==========================
    if st.session_state.fases:
        if st.button("Finalizar receta y exportar 📤"):
            df_final = pd.concat(st.session_state.fases, ignore_index=True)
            prod_name = st.text_input("Nombre del producto:", "Nuevo Producto")
            prod_code = st.text_input("Código del producto:", "P001")

            if st.button("Generar Excel"):
                out_file = export_to_excel(df_final, prod_name, prod_code)
                st.success(f"Archivo exportado: {out_file}")
else:
    st.info("📂 Sube primero el catálogo de ingredientes para comenzar.")
