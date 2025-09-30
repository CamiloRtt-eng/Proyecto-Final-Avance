import streamlit as st
import pandas as pd
import os
from datetime import datetime
import re

# --- CONFIGURACIÓN INICIAL Y CACHE ---

# Configuración de página (debe ir primero)
st.set_page_config(page_title="Receptor de Denuncias", layout="wide")

# Cargar datasets con cache
@st.cache_data
def load_equivalencias_xlsx(path="equivalencias_tabla.xlsx"):
    return pd.read_excel(path)

@st.cache_data
def load_legal_xlsx(path="DELITOS Y PENAS CLASIFICADAS.xlsx"):
    return pd.read_excel(path)

@st.cache_data
def load_fiscalia_csv(path="BASE_DATOS_FISCALIA.csv"):
    return pd.read_csv(path, encoding="latin1", on_bad_lines='skip')

# Cargar datos una sola vez
equivalencias_df = load_equivalencias_xlsx()
legal_df = load_legal_xlsx()
fiscalia_df = load_fiscalia_csv()

# Preprocesar datos para mejor performance
equivalencias_df['Términos Equivalentes'] = equivalencias_df['Términos Equivalentes'].astype(str).str.lower()
legal_df['Articulo'] = legal_df['Articulo'].astype(str)

# --- ESTILOS CSS ---
STYLES = """
<style>
.stButton button {
    background-color: #003366 !important;
    color: #fff !important;
    border-radius: 8px !important;
    border: 1px solid #003366 !important;
    font-weight: 600 !important;
    box-shadow: 0 2px 8px #00336622;
    padding: 8px 24px;
    transition: background 0.2s;
}
.stButton button:hover {
    background-color: #0055a5 !important;
    border: 1px solid #0055a5 !important;
}
.stTextInput>div>div>input, .stTextArea>div>textarea, .stDateInput>div>div>input {
    border: 2px solid #003366 !important;
    border-radius: 8px !important;
    box-shadow: none !important;
}
.stTextArea textarea {
    border: 3px solid #0055a5 !important;
    background: #f5f7fa !important;
}
.stDateInput input {
    border: 3px solid #0055a5 !important;
    background: #f5f7fa !important;
}
.small-button .stButton button {
    padding: 4px 10px !important;
    font-size: 12px !important;
}
</style>
"""

st.markdown(STYLES, unsafe_allow_html=True)

# --- FUNCIONES OPTIMIZADAS ---

def gemini_identifica_delitos(texto: str) -> list:
    """Identifica delitos en el texto usando términos equivalentes."""
    texto_lower = texto.lower()
    delitos_detectados = []
    
    # Usar set para evitar duplicados
    terminos_vistos = set()
    
    for termino in equivalencias_df['Términos Equivalentes']:
        if termino in terminos_vistos:
            continue
            
        terminos_vistos.add(termino)
        
        if ' ' in termino:
            # Para frases múltiples
            if termino in texto_lower:
                delitos_detectados.append(termino)
        else:
            # Para palabras individuales con regex optimizado
            if re.search(rf'\b{re.escape(termino)}\w*\b', texto_lower):
                delitos_detectados.append(termino)
    
    return delitos_detectados

def clasifica_delitos(delitos: list) -> list:
    """Clasifica delitos encontrados en categorías legales."""
    if not delitos:
        return []
        
    resultados = []
    
    for frase in delitos:
        # Buscar en equivalencias
        fila_equiv = equivalencias_df[
            equivalencias_df['Términos Equivalentes'] == frase.lower()
        ]
        
        if fila_equiv.empty:
            resultados.append({
                "Frase Detectada": frase,
                "Articulo": "No encontrado",
                "Pena Prision": "No Aplica",
                "Multa": "No Aplica"
            })
            continue
            
        articulo = str(fila_equiv.iloc[0]['Artículo Legal']).lower()
        
        # Buscar en legislación
        match = legal_df[legal_df['Articulo'].str.lower() == articulo]
        
        if match.empty:
            resultados.append({
                "Frase Detectada": frase,
                "Articulo": articulo,
                "Pena Prision": "No Aplica",
                "Multa": "No Aplica"
            })
        else:
            resultado = {
                "Frase Detectada": frase,
                "Articulo": match.iloc[0]["Articulo"],
                "Pena Prision": match.iloc[0].get("Pena Prision", "No Aplica"),
                "Multa": match.iloc[0].get("Multa", "No Aplica")
            }
            # Manejar valores NaN
            for key in ["Pena Prision", "Multa"]:
                if pd.isna(resultado[key]):
                    resultado[key] = "No Aplica"
                    
            resultados.append(resultado)
    
    return resultados

def guardar_denuncia(registro: dict) -> bool:
    """Guarda la denuncia en archivo Excel."""
    try:
        data_dir = "data"
        os.makedirs(data_dir, exist_ok=True)
        file_path = os.path.join(data_dir, "denuncias_registradas.xlsx")
        
        # Columnas en orden correcto
        columnas_orden = [
            "Fecha", "Departamento", "Ciudad", "Localidad", "Tipo de arma", 
            "Contenido", "Nombre del Indiciado", "Documento de Identidad", 
            "Correo del Indiciado", "Rol", "Nombre de la Víctima", 
            "Documento de Identidad de la Víctima", "Correo de la Víctima", 
            "Frases Detectadas", "Articulo", "Pena Prision", "Multa", "Clasificacion"
        ]
        
        if os.path.exists(file_path):
            df = pd.read_excel(file_path)
            df = pd.concat([df, pd.DataFrame([registro])], ignore_index=True)
        else:
            df = pd.DataFrame([registro])
        
        df = df[columnas_orden]
        df.to_excel(file_path, index=False)
        return True
    except Exception as e:
        st.error(f"Error al guardar denuncia: {e}")
        return False

# --- INTERFAZ DE USUARIO ---

# Header
header_logo, header_title = st.columns([1, 5])
with header_logo:
    st.image("data/Logo_Fiscalia.png", width=100)
with header_title:
    st.markdown(
        "<h1 style='color: #003366; display: flex; align-items: center; height: 100px; margin: 0;'>Receptor de Denuncias Fiscalía General de la Nación</h1>", 
        unsafe_allow_html=True
    )

st.markdown(
    "<p style='font-size:18px; color:#333; margin-bottom:24px;'>Bienvenido al sistema de denuncias. Por favor, diligencie el formulario con información clara y precisa. Sus datos serán tratados con confidencialidad.</p>", 
    unsafe_allow_html=True
)

# Formulario principal
with st.form("denuncia_form"):
    st.markdown("""
        <div style='background: #fff; border-radius: 16px; box-shadow: 0 2px 8px #00336622; padding: 24px 16px; margin-bottom: 16px;'>
            <h4 style='color:#0055a5; margin-top:0; margin-bottom:18px;'>No se quede callado, ¡Denuncie!</h4>
    """, unsafe_allow_html=True)
    
    col1, col2, col3 = st.columns(3)
    
    with col1:
        contenido = st.text_area("✍️ Contenido de la Denuncia", max_chars=2000, 
                               help="Describa los hechos de la denuncia")
        fecha = st.date_input("📅 Fecha de los Hechos", value=datetime.today())
        departamento = st.text_input("🏢 Departamento")
        ciudad = st.text_input("🏙️ Ciudad")
        localidad = st.text_input("🌆 Localidad")
    
    with col2:
        indiciado_nombre = st.text_input("👤 Nombre del Indiciado")
        indiciado_doc = st.text_input("🆔 Documento de Identidad del Indiciado")
        indiciado_email = st.text_input("✉️ Correo Electrónico del Indiciado")
        tipo_arma = st.selectbox("🔫 Tipo de arma", 
                               ["Ninguna", "Fuego", "Blanca", "Explosiva", "Otra"],
                               help="Seleccione el tipo de arma involucrada, si aplica")
    
    with col3:
        victima_nombre = st.text_input("👤 Nombre de la Víctima")
        victima_doc = st.text_input("🆔 Documento de Identidad de la Víctima")
        victima_email = st.text_input("✉️ Correo Electrónico de la Víctima")
    
    rol = st.radio("Rol del Usuario", ["Víctima", "Denunciante"], 
                  help="Seleccione su rol en la denuncia", key="rol_usuario")
    
    submitted = st.form_submit_button("✅ Registrar Denuncia")
    st.markdown("</div>", unsafe_allow_html=True)

# --- PROCESAMIENTO DEL FORMULARIO ---
if submitted and contenido:
    with st.spinner("Analizando denuncia..."):
        # Análisis de contenido
        frases_detectadas = gemini_identifica_delitos(contenido)
        
        if frases_detectadas:
            st.success(f"Frases clave detectadas: {', '.join(frases_detectadas)}")
            clasificacion = clasifica_delitos(frases_detectadas)
        else:
            st.warning("No se detectaron frases clave ni delitos en la denuncia.")
            clasificacion = []
    
    # Mostrar resultados
    st.write("### Clasificación Legal")
    if clasificacion:
        st.dataframe(pd.DataFrame(clasificacion))
    else:
        st.info("No se pudo clasificar legalmente la denuncia. Revise el texto o las equivalencias.")
    
    # Preparar y guardar registro
    articulos = [c.get("Articulo", "") for c in clasificacion]
    frases = [c.get("Frase Detectada", "") for c in clasificacion]
    penas = [c.get("Pena Prision", "No Aplica") for c in clasificacion]
    multas = [c.get("Multa", "No Aplica") for c in clasificacion]
    
    registro = {
        "Fecha": fecha,
        "Departamento": departamento,
        "Ciudad": ciudad,
        "Localidad": localidad,
        "Tipo de arma": tipo_arma,
        "Contenido": contenido,
        "Nombre del Indiciado": indiciado_nombre,
        "Documento de Identidad": indiciado_doc,
        "Correo del Indiciado": indiciado_email,
        "Rol": rol,
        "Nombre de la Víctima": victima_nombre,
        "Documento de Identidad de la Víctima": victima_doc,
        "Correo de la Víctima": victima_email,
        "Frases Detectadas": ", ".join(frases),
        "Articulo": ", ".join(articulos),
        "Pena Prision": ", ".join(penas),
        "Multa": ", ".join(multas),
        "Clasificacion": str(clasificacion)
    }
    
    if guardar_denuncia(registro):
        st.success("Denuncia registrada y almacenada correctamente.")

# --- SECCIÓN DE CONSULTAS ---
st.markdown("---")
st.markdown("<h3 style='color:#003366;'>Consultas</h3>", unsafe_allow_html=True)

# Botones de consulta
col_consultar, col_eliminar = st.columns([4, 1])
with col_consultar:
    consultar = st.button("🔍 Consultar denuncias", help="Ver todas las denuncias registradas")

with col_eliminar:
    st.markdown('<div class="small-button">', unsafe_allow_html=True)
    eliminar = st.button("🗑️", help="Eliminar todas las denuncias registradas")
    st.markdown('</div>', unsafe_allow_html=True)

# Procesar consultas
file_path = os.path.join("data", "denuncias_registradas.xlsx")

if consultar:
    if os.path.exists(file_path):
        df = pd.read_excel(file_path)
        st.write("### Denuncias Registradas")
        st.dataframe(df)
    else:
        st.warning("No hay denuncias registradas aún.")

if eliminar:
    if os.path.exists(file_path):
        os.remove(file_path)
        st.success("Todas las denuncias han sido borradas.")
    else:
        st.info("No hay denuncias para borrar.")