import streamlit as st
import pandas as pd

@st.cache_data
def load_ingredients_file(uploaded_file):
    try:
        return pd.read_excel(uploaded_file, engine="openpyxl")
    except Exception as e:
        st.error(f"Error leyendo archivo: {e}")
        return None

st.title("Cotizador de fórmulas para Chefs 🍰")

# ======================
# SUBIR ARCHIVO DE REFERENCIA
# ======================
uploaded_file = st.file_uploader("📂 Sube el archivo de ingredientes (.xlsx)", type=["xlsx"])
if uploaded_file:
    df_ing = load_ingredients_file(uploaded_file)
    if df_ing is not None:
        ingredientes_lista = df_ing["Nombre"].dropna().unique().tolist()
        
        # 🔹 aquí ya sigue tu FASE 1 con multiselect
        st.subheader("Fase 1: Selección de ingredientes")
        ingredientes_seleccionados = st.multiselect(
            "Escribe y selecciona los ingredientes:",
            options=ingredientes_lista,
            placeholder="Busca por nombre..."
        )
