import streamlit as st
import pandas as pd
import datetime
import io
import zipfile
import os
import json

# --- IMPORTACIONES PARA EL DISEÑO DEL EXCEL ---
from openpyxl.drawing.image import Image as OpenpyxlImage
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

# CONFIGURACIÓN DE LA PÁGINA
st.set_page_config(page_title="Programador Maestrías ESAP", layout="wide")

# --- ENCABEZADO INSTITUCIONAL ---
col_logo, col_titulo = st.columns([1, 4])

with col_logo:
    if os.path.exists("esap.png"):
        st.image("esap.png", width=160)
    else:
        st.warning("⚠️ Guarda la imagen como 'esap.png'")

with col_titulo:
    st.write("")
    st.title("PROGRAMACIÓN TERRITORIAL ATLÁNTICO")
    st.subheader("Sistema de Planificación Académica - CETAP")
    st.caption("Planificación asistida con control parametrizable de Turnos Académicos y Liquidación de Cátedra")

st.markdown("---")

# =========================================================================
# ⚙️ PERSISTENCIA Y CONFIGURACIÓN DE TURNOS Y VALOR HORA / PUNTOS
# =========================================================================
ARCHIVO_CONFIG_TURNOS = "config_turnos.json"

def guardar_config_turnos(t1_ini, t1_fin, t2_ini, t2_fin):
    data = {
        "turno1_inicio": t1_ini.strftime("%Y-%m-%d"),
        "turno1_fin": t1_fin.strftime("%Y-%m-%d"),
        "turno2_inicio": t2_ini.strftime("%Y-%m-%d"),
        "turno2_fin": t2_fin.strftime("%Y-%m-%d")
    }
    try:
        with open(ARCHIVO_CONFIG_TURNOS, "w") as f:
            json.dump(data, f)
    except Exception as e:
        st.sidebar.error(f"Error guardando fechas: {e}")

def cargar_config_turnos():
    def_data = {
        "turno1_inicio": datetime.date(2026, 8, 14),
        "turno1_fin": datetime.date(2026, 10, 3),
        "turno2_inicio": datetime.date(2026, 10, 5),
        "turno2_fin": datetime.date(2026, 11, 28)
    }
    if os.path.exists(ARCHIVO_CONFIG_TURNOS):
        try:
            with open(ARCHIVO_CONFIG_TURNOS, "r") as f:
                data = json.load(f)
                return {
                    "turno1_inicio": datetime.datetime.strptime(data["turno1_inicio"], "%Y-%m-%d").date(),
                    "turno1_fin": datetime.datetime.strptime(data["turno1_fin"], "%Y-%m-%d").date(),
                    "turno2_inicio": datetime.datetime.strptime(data["turno2_inicio"], "%Y-%m-%d").date(),
                    "turno2_fin": datetime.datetime.strptime(data["turno2_fin"], "%Y-%m-%d").date()
                }
        except Exception:
            return def_data
    return def_data

st.sidebar.header("⚙️ Configuración del Semestre")

config_cargada = cargar_config_turnos()

if "turno1_inicio" not in st.session_state:
    st.session_state["turno1_inicio"] = config_cargada["turno1_inicio"]
if "turno1_fin" not in st.session_state:
    st.session_state["turno1_fin"] = config_cargada["turno1_fin"]
if "turno2_inicio" not in st.session_state:
    st.session_state["turno2_inicio"] = config_cargada["turno2_inicio"]
if "turno2_fin" not in st.session_state:
    st.session_state["turno2_fin"] = config_cargada["turno2_fin"]

st.sidebar.write("Ajusta los rangos de fechas para los Turnos Académicos:")

st.sidebar.subheader("📅 Turno 1")
t1_ini = st.sidebar.date_input("Inicio Turno 1:", st.session_state["turno1_inicio"], key="input_t1_ini")
t1_fin = st.sidebar.date_input("Fin Turno 1:", st.session_state["turno1_fin"], key="input_t1_fin")

st.sidebar.subheader("📅 Turno 2")
t2_ini = st.sidebar.date_input("Inicio Turno 2:", st.session_state["turno2_inicio"], key="input_t2_ini")
t2_fin = st.sidebar.date_input("Fin Turno 2:", st.session_state["turno2_fin"], key="input_t2_fin")

# Si alguna fecha cambió, la guardamos inmediatamente en disco y sesión
if (t1_ini != st.session_state["turno1_inicio"] or 
    t1_fin != st.session_state["turno1_fin"] or 
    t2_ini != st.session_state["turno2_inicio"] or 
    t2_fin != st.session_state["turno2_fin"]):
    
    st.session_state["turno1_inicio"] = t1_ini
    st.session_state["turno1_fin"] = t1_fin
    st.session_state["turno2_inicio"] = t2_ini
    st.session_state["turno2_fin"] = t2_fin
    guardar_config_turnos(t1_ini, t1_fin, t2_ini, t2_fin)

RANGOS_TURNOS = {
    "Turno 1": {
        "inicio": st.session_state["turno1_inicio"],
        "fin": st.session_state["turno1_fin"],
        "desc": f"Turno 1 ({st.session_state['turno1_inicio'].strftime('%d/%m/%Y')} - {st.session_state['turno1_fin'].strftime('%d/%m/%Y')})"
    },
    "Turno 2": {
        "inicio": st.session_state["turno2_inicio"],
        "fin": st.session_state["turno2_fin"],
        "desc": f"Turno 2 ({st.session_state['turno2_inicio'].strftime('%d/%m/%Y')} - {st.session_state['turno2_fin'].strftime('%d/%m/%Y')})"
    }
}

st.sidebar.markdown("---")
st.sidebar.subheader("💰 Parámetros Valor Hora Docente")

valor_hora_base = st.sidebar.number_input("VALOR HORA BASE $:", value=22358.00, step=100.0, format="%.2f")

PUNTOS_FIJOS = {
    "TITULAR": 4.0,
    "ASOCIADO": 3.5,
    "ASISTENTE": 3.25,
    "AUXILIAR": 2.5
}

if "df_valores_categoria" not in st.session_state:
    st.session_state["df_valores_categoria"] = pd.DataFrame([
        {"CATEGORIA": cat, "PUNTOS": pt, "VALOR_HORA": round(valor_hora_base * pt, 2)}
        for cat, pt in PUNTOS_FIJOS.items()
    ])

if st.sidebar.button("🔄 Recalcular Valores por Fórmula", help="Aplica: Valor Base x Puntos Fijos"):
    st.session_state["df_valores_categoria"] = pd.DataFrame([
        {"CATEGORIA": cat, "PUNTOS": pt, "VALOR_HORA": round(valor_hora_base * pt, 2)}
        for cat, pt in PUNTOS_FIJOS.items()
    ])
    st.rerun()

with st.sidebar.expander("📊 Editar Tabla de Valores por Categoría", expanded=False):
    st.caption("Puntos fijos. Puedes modificar directamente 'VALOR_HORA':")
    edited_valores = st.data_editor(
        st.session_state["df_valores_categoria"],
        column_config={
            "CATEGORIA": st.column_config.TextColumn("CATEGORIA", disabled=True),
            "PUNTOS": st.column_config.NumberColumn("PUNTOS", disabled=True, format="%.2f"),
            "VALOR_HORA": st.column_config.NumberColumn("VALOR HORA $", format="$%.2f")
        },
        num_rows="fixed",
        key="editor_valores_categoria",
        use_container_width=True,
        hide_index=True
    )
    st.session_state["df_valores_categoria"] = edited_valores

VALORES_CATEGORIA = {}
for _, row in st.session_state["df_valores_categoria"].iterrows():
    cat_nom = str(row["CATEGORIA"]).strip().upper()
    try:
        val_h = float(row["VALOR_HORA"])
    except ValueError:
        val_h = 0.0
    VALORES_CATEGORIA[cat_nom] = val_h

# =========================================================================
# 🏫 CETAPs Y SEMESTRES DE LA TERRITORIAL ATLÁNTICO
# =========================================================================
ARCHIVO_SEMESTRES_CETAP = "SEMESTRES_CETAP.xlsx"

def obtener_semestres_cetap_defecto():
    datos_iniciales = {
        "CETAP": (
            ["BARRANQUILLA"] * 4 + ["SANTA MARTA"] * 4 + ["VALLEDUPAR"] * 4 + 
            ["MALAMBO"] * 4 + ["SUAN"] * 4 + ["BOSCONIA"] * 4 + 
            ["LA JAGUA DE IBIRICO"] * 4 + ["VILLANUEVA"] * 4 + ["URIBIA"] * 4
        ),
        "Semestre": ["Semestre I", "Semestre II", "Semestre III", "Semestre IV"] * 9
    }
    return pd.DataFrame(datos_iniciales)

if "df_semestres_cetap" not in st.session_state:
    if os.path.exists(ARCHIVO_SEMESTRES_CETAP):
        try:
            st.session_state["df_semestres_cetap"] = pd.read_excel(ARCHIVO_SEMESTRES_CETAP)
        except Exception:
            st.session_state["df_semestres_cetap"] = obtener_semestres_cetap_defecto()
    else:
        st.session_state["df_semestres_cetap"] = obtener_semestres_cetap_defecto()
        try:
            st.session_state["df_semestres_cetap"].to_excel(ARCHIVO_SEMESTRES_CETAP, index=False)
        except Exception:
            pass

with st.sidebar.expander("📚 Editar Semestres por CETAP", expanded=False):
    edited_semestres_cetap = st.data_editor(
        st.session_state["df_semestres_cetap"],
        num_rows="dynamic",
        key="semestres_cetap_editor",
        use_container_width=True
    )
    if not edited_semestres_cetap.equals(st.session_state["df_semestres_cetap"]):
        st.session_state["df_semestres_cetap"] = edited_semestres_cetap
        try:
            edited_semestres_cetap.to_excel(ARCHIVO_SEMESTRES_CETAP, index=False)
        except Exception as e:
            st.error(f"Error al guardar semestres: {e}")

cetaps_configurados = sorted(st.session_state["df_semestres_cetap"]["CETAP"].dropna().unique().tolist())

# =========================================================================
# 🗃️ CARGA Y EDICIÓN DE CRÉDITOS / ASIGNATURAS
# =========================================================================
@st.cache_data
def obtener_creditos_por_defecto():
    try:
        df = pd.read_excel('CREDITOS.xlsx', sheet_name=0)
        df = df.iloc[:, [1, 2]].dropna()
        df.columns = ['Asignatura', 'Creditos']
        df = df[df['Asignatura'] != 'ASIGNATURAS']
        df['Asignatura'] = df['Asignatura'].astype(str).str.replace('_', ' ').str.title().str.strip()
        df['Creditos'] = pd.to_numeric(df['Creditos'], errors='coerce').fillna(2).astype(int)
        return df.reset_index(drop=True)
    except Exception:
        return pd.DataFrame({
            "Asignatura": ["Finanzas Públicas", "Proyectos De Desarrollo", "Derecho Constitucional"],
            "Creditos": [4, 4, 3]
        })

if "df_creditos" not in st.session_state:
    st.session_state["df_creditos"] = obtener_creditos_por_defecto()

with st.sidebar.expander("📚 Editar Base de Créditos", expanded=False):
    edited_creditos = st.data_editor(
        st.session_state["df_creditos"], 
        num_rows="dynamic",
        key="creditos_editor",
        use_container_width=True
    )
    st.session_state["df_creditos"] = edited_creditos

dict_creditos = st.session_state["df_creditos"].set_index('Asignatura')['Creditos'].to_dict()

# =========================================================================
# 💾 PERSISTENCIA EN DISCO
# =========================================================================
ARCHIVO_RESPALDO = "programacion_guardada.xlsx"

def guardar_datos_en_disco(df):
    try:
        df_save = df.copy()
        for col in df_save.columns:
            df_save[col] = df_save[col].astype(str)
        df_save.to_excel(ARCHIVO_RESPALDO, index=False)
    except Exception as e:
        st.error(f"⚠️ No se pudo autoguardar el archivo: {e}")

def cargar_datos_desde_disco():
    if os.path.exists(ARCHIVO_RESPALDO):
        try:
            df = pd.read_excel(ARCHIVO_RESPALDO)
            for col in df.columns:
                df[col] = df[col].astype(str).str.replace(r'\.0$', '', regex=True)
            return df
        except Exception:
            pass
            
    return pd.DataFrame(columns=[
        "Fecha", "Día", "Hora", "Lugar (CETAP)", "Docente", "Documento",
        "Asignatura", "Semestre", "Turno", "Modalidad", "Vinculacion", "Categoria", "Pensionado"
    ])

if "df_horarios" not in st.session_state:
    st.session_state["df_horarios"] = cargar_datos_desde_disco()

if "lote_fechas_seleccionadas" not in st.session_state:
    st.session_state["lote_fechas_seleccionadas"] = []

if "lote_fechas_edicion" not in st.session_state:
    st.session_state["lote_fechas_edicion"] = []

if "evaluaciones_docentes" not in st.session_state:
    st.session_state["evaluaciones_docentes"] = {}

@st.cache_data
def cargar_datos_totales():
    dict_docentes = {}
    lista_docentes = []
    
    archivo_prog = 'PROGRAMACIÓN 2026-2.xlsx'
    archivo_doc = 'DOCENTES.xlsx'
    
    if os.path.exists(archivo_prog):
        try:
            xls_p = pd.ExcelFile(archivo_prog)
            nombre_hoja = "LD" if "LD" in xls_p.sheet_names else xls_p.sheet_names[0]
            df_ld = pd.read_excel(archivo_prog, sheet_name=nombre_hoja)
            
            df_ld.columns = [str(c).strip().upper() for c in df_ld.iloc[1]]
            df_ld_clean = df_ld.iloc[2:].reset_index(drop=True)
            
            col_doc = [c for c in df_ld_clean.columns if "DOCENTE" in c]
            if col_doc:
                col_name = col_doc[0]
                df_ld_clean = df_ld_clean.dropna(subset=[col_name]).drop_duplicates(subset=[col_name])
                df_ld_clean['DOCENTE_CLEAN'] = df_ld_clean[col_name].astype(str).str.strip()
                lista_docentes = df_ld_clean['DOCENTE_CLEAN'].tolist()
                
                for _, r in df_ld_clean.iterrows():
                    d_name = r['DOCENTE_CLEAN']
                    vinc = r.get("VINCULACIÓN", r.get("VINCULACION", "HORA CATEDRA"))
                    cat = r.get("CATEGORIA", r.get("CATEGORÍA", "ASISTENTE"))
                    doc_num = r.get("DOCUMENTO", r.get("CEDULA", ""))
                    pen = r.get("PENSIONADO / NO PENSIONADO", r.get("PENSIONADO", "NO PENSIONADO"))
                    
                    vinc_clean = "CÁTEDRA" if "CATEDRA" in str(vinc).upper() else str(vinc).upper().strip()
                    cat_clean = str(cat).upper().strip()
                    doc_num_clean = str(int(doc_num)) if pd.notna(doc_num) and str(doc_num).isdigit() else str(doc_num).strip()
                    pen_clean = str(pen).upper().strip()
                    
                    dict_docentes[d_name] = {
                        "DOCUMENTO": doc_num_clean,
                        "VINCULACION": vinc_clean,
                        "CATEGORIA": cat_clean,
                        "PENSIONADO": pen_clean
                    }
        except Exception:
            pass

    if not dict_docentes and os.path.exists(archivo_doc):
        try:
            xls_doc = pd.ExcelFile(archivo_doc)
            df_doc = xls_doc.parse(xls_doc.sheet_names[0])
            df_doc.columns = [str(c).strip().upper() for c in df_doc.iloc[1]]
            df_docentes = df_doc.iloc[2:].reset_index(drop=True)
            col_doc_nombre = [c for c in df_docentes.columns if "DOCENTE" in c or "NOMBRE" in c]
            
            if col_doc_nombre:
                nombre_col = col_doc_nombre[0]
                df_docentes = df_docentes.dropna(subset=[nombre_col]).drop_duplicates(subset=[nombre_col])
                df_docentes['DOCENTE_CLEAN'] = df_docentes[nombre_col].astype(str).str.strip()
                lista_docentes = df_docentes['DOCENTE_CLEAN'].tolist()
                
                for _, r in df_docentes.iterrows():
                    doc_key = r['DOCENTE_CLEAN']
                    doc_num = r.get("DOCUMENTO", "")
                    vinc = r.get("VINCULACIÓN", "CÁTEDRA")
                    cat = r.get("CATEGORÍA", "TITULAR")
                    pen = r.get("PENSIONADO", "NO PENSIONADO")
                    
                    dict_docentes[doc_key] = {
                        "DOCUMENTO": str(doc_num) if pd.notna(doc_num) else "",
                        "VINCULACION": str(vinc).upper().strip() if pd.notna(vinc) else "CÁTEDRA",
                        "CATEGORIA": str(cat).upper().strip() if pd.notna(cat) else "TITULAR",
                        "PENSIONADO": str(pen).upper().strip() if pd.notna(pen) else "NO PENSIONADO"
                    }
        except Exception:
            pass

    if not lista_docentes:
        lista_docentes = [f"Docente {i}" for i in range(1, 10)]

    try:
        df_asig_doc = pd.read_excel('ASIGNATURAS Y DOCENTES.xlsx', header=None)
        datos_fila = df_asig_doc[1].dropna().tolist()
        mapa_docentes_por_materia = {}
        asignatura_actual = None
        for elem in datos_fila:
            elem_str = str(elem).strip()
            if "_" in elem_str:
                asignatura_actual = elem_str.replace('_', ' ').title().strip()
                if asignatura_actual not in mapa_docentes_por_materia:
                    mapa_docentes_por_materia[asignatura_actual] = []
            else:
                if asignatura_actual is not None:
                    if elem_str not in mapa_docentes_por_materia[asignatura_actual]:
                        mapa_docentes_por_materia[asignatura_actual].append(elem_str)
    except Exception:
        mapa_docentes_por_materia = {}

    try:
        xls_sem = pd.ExcelFile('SEMESTRES Y ASIGNATURAS.xlsx')
        df_sem_raw = xls_sem.parse(xls_sem.sheet_names[0])
        df_clean = df_sem_raw.dropna(how='all').dropna(how='all', axis=1)
        df_clean.columns = df_clean.iloc[0]
        df_semestres = df_clean.iloc[1:].reset_index(drop=True)
        mapa_semestres = {}
        for col in df_semestres.columns:
            subjects = df_semestres[col].dropna().tolist()
            subjects_cleaned = [subj.replace('_', ' ').title().strip() for subj in subjects]
            nombre_bonito = col.replace('_', ' ').title().strip()
            mapa_semestres[nombre_bonito] = subjects_cleaned
    except Exception:
        mapa_semestres = {f"Semestre {i}": ["Asignatura 1", "Asignatura 2"] for i in range(1, 5)}
    
    horarios_comunes = [
        "8:00 AM - 12:00M",
        "2:00 PM - 6:00PM",
        "6:00PM - 10:00PM"
    ]
    
    return lista_docentes, dict_docentes, mapa_semestres, horarios_comunes, mapa_docentes_por_materia

lista_docentes, dict_docentes, mapa_semestres, horarios_comunes, mapa_docentes_por_materia = cargar_datos_totales()

dias_es = {"Monday": "Lunes", "Tuesday": "Martes", "Wednesday": "Miércoles", "Thursday": "Jueves", "Friday": "Viernes", "Saturday": "Sábado", "Sunday": "Domingo"}

OPCIONES_EVALUACION = [
    "EXCELENTE",
    "BUENO",
    "SATISFACTORIO",
    "INSATISFACTORIO",
    "NUEVA CONVOCATORIA"
]

# --- FUNCIONES DE VALIDACIÓN Y CÁLCULOS ---
def calcular_jornada_automatica(texto_horario):
    if "8:00 AM" in texto_horario:
        return "Mañana"
    elif "2:00 PM" in texto_horario:
        return "Tarde"
    return "Noche"

def identificar_turno_semestre(fecha_obj):
    if isinstance(fecha_obj, str):
        try:
            fecha_obj = datetime.datetime.strptime(fecha_obj, "%Y-%m-%d").date()
        except ValueError:
            return "Turno 1"
            
    t1_ini = st.session_state["turno1_inicio"]
    t1_fin = st.session_state["turno1_fin"]
    t2_ini = st.session_state["turno2_inicio"]
    t2_fin = st.session_state["turno2_fin"]
    
    if t1_ini <= fecha_obj <= t1_fin:
        return "Turno 1"
    elif t2_ini <= fecha_obj <= t2_fin:
        return "Turno 2"
    return "Fuera de Rango"

def son_sedes_compatibles(sede1, sede2, dia_semana):
    if str(sede1).upper() == str(sede2).upper():
        return True
    if str(dia_semana).lower() in ["sábado", "sabado", "saturday"]:
        permitidas = {"BARRANQUILLA", "MALAMBO"}
        if str(sede1).upper() in permitidas and str(sede2).upper() in permitidas:
            return True
    return False

def verificar_disponibilidad_docente(docente, fecha, hora, cetap_destino, ignorar_indice=None):
    df_actual = st.session_state["df_horarios"].copy()
    if ignorar_indice is not None and ignorar_indice in df_actual.index:
        df_actual = df_actual.drop(ignorar_indice)
    if df_actual.empty:
        return True, "✅ Disponible"
    
    fecha_str = fecha if isinstance(fecha, str) else fecha.strftime("%Y-%m-%d")
    nombre_dia = fecha.strftime("%A") if isinstance(fecha, datetime.date) else ""
    dia_es = dias_es.get(nombre_dia, nombre_dia)
    
    clases_hoy = df_actual[(df_actual["Docente"] == docente) & (df_actual["Fecha"] == fecha_str)]
    
    if not clases_hoy.empty:
        for _, class_item in clases_hoy.iterrows():
            hora_existente = class_item["Hora"]
            if hora in hora_existente or hora_existente in hora:
                return False, f"❌ CONFLICTO DE HORARIO: El docente ya imparte clase en la jornada '{hora_existente}' hoy."
            
            if not son_sedes_compatibles(class_item["Lugar (CETAP)"], cetap_destino, dia_es):
                return False, f"⚠️ RESTRICCIÓN DE SEDE: El docente no puede dictar en '{cetap_destino}' y '{class_item['Lugar (CETAP)']}' el mismo día."
        
    return True, "✅ Disponible"

def buscar_docente_asignado_materia(cetap, asignatura, fecha):
    df_actual = st.session_state["df_horarios"]
    if df_actual.empty:
        return None
    
    fecha_str = fecha if isinstance(fecha, str) else fecha.strftime("%Y-%m-%d")
    coincidencia = df_actual[(df_actual["Lugar (CETAP)"] == cetap) & 
                            (df_actual["Asignatura"] == asignatura) & 
                            (df_actual["Fecha"] == fecha_str)]
    
    if not coincidencia.empty:
        return coincidencia["Docente"].iloc[0]
    return None

# --- GENERADORES DE EXCEL ---
def generar_excel_cuadro_valores(df_cuadro):
    if df_cuadro.empty:
        return io.BytesIO().getvalue()
        
    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
        df_cuadro.to_excel(writer, index=False, sheet_name="Cuadro de Valores", startrow=5)
        worksheet = writer.sheets["Cuadro de Valores"]
        
        if os.path.exists("esap.png"):
            try:
                img = OpenpyxlImage("esap.png")
                img.width = 110
                img.height = 75
                worksheet.add_image(img, "A1")
            except Exception:
                pass
                
        worksheet["C2"] = "ESCUELA SUPERIOR DE ADMINISTRACIÓN PÚBLICA - ESAP"
        worksheet["C2"].font = Font(name="Calibri", size=16, bold=True, color="0F2027")
        worksheet["C3"] = "CUADRO DE VALORES Y LIQUIDACIÓN - DOCENTES DE CÁTEDRA"
        worksheet["C3"].font = Font(name="Calibri", size=12, italic=True, color="203A43")
        
        fill_azul = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        font_cabecera = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        
        for col_num in range(1, len(df_cuadro.columns) + 1):
            cell = worksheet.cell(row=6, column=col_num)
            cell.fill = fill_azul
            cell.font = font_cabecera
            
        for col in worksheet.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = col[0].column_letter
            worksheet.column_dimensions[col_letter].width = max(max_len + 3, 12)
            
    return excel_buffer.getvalue()

def generar_excel_docente_individual(docente_nombre, df_docente):
    if df_docente.empty:
        return io.BytesIO().getvalue()
        
    doc_num = df_docente["Documento"].iloc[0] if "Documento" in df_docente.columns and pd.notna(df_docente["Documento"].iloc[0]) else "N/A"
    
    df_export = pd.DataFrame()
    df_export["ASIGNATURA"] = df_docente["Asignatura"]
    df_export["CREDITOS"] = df_docente["Asignatura"].map(lambda x: dict_creditos.get(x, 3))
    df_export["SEMESTRE"] = df_docente["Semestre"]
    df_export["CETAP"] = df_docente["Lugar (CETAP)"]
    df_export["FECHA"] = df_docente["Fecha"]
    df_export["DÍA"] = df_docente["Día"]
    df_export["JORNADA"] = df_docente.get("Turno", "Mañana")
    df_export["CATEGORIA"] = df_docente.get("Categoria", "TITULAR")
    df_export["TURNO"] = df_docente["Fecha"].map(identificar_turno_semestre)
    df_export["HORAS"] = 4

    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
        df_export.to_excel(writer, index=False, sheet_name="Horario Docente", startrow=6)
        worksheet = writer.sheets["Horario Docente"]
        
        if os.path.exists("esap.png"):
            try:
                img = OpenpyxlImage("esap.png")
                img.width = 110
                img.height = 75
                worksheet.add_image(img, "A1")
            except Exception:
                pass
                
        worksheet["C2"] = "ESCUELA SUPERIOR DE ADMINISTRACIÓN PÚBLICA - ESAP"
        worksheet["C2"].font = Font(name="Calibri", size=14, bold=True, color="0F2027")
        worksheet["C3"] = f"PROGRAMACIÓN ACADÉMICA DOCENTE: {docente_nombre.upper()}"
        worksheet["C3"].font = Font(name="Calibri", size=12, bold=True, color="1F4E79")
        worksheet["C4"] = f"DOCUMENTO DE IDENTIDAD: {doc_num}"
        worksheet["C4"].font = Font(name="Calibri", size=10, italic=True, color="555555")

        fill_azul = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        font_cabecera = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        
        for col_num in range(1, len(df_export.columns) + 1):
            cell = worksheet.cell(row=7, column=col_num)
            cell.fill = fill_azul
            cell.font = font_cabecera
            
        for col in worksheet.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = col[0].column_letter
            worksheet.column_dimensions[col_letter].width = max(max_len + 3, 12)
            
    return excel_buffer.getvalue()

def generar_excel_completo(df_programacion):
    if df_programacion.empty:
        return io.BytesIO().getvalue()
    
    registros_completos = []
    for _, fila in df_programacion.iterrows():
        fecha_registro = fila["Fecha"]
        
        registros_completos.append({
            "CETAP": fila["Lugar (CETAP)"],
            "FECHA": fecha_registro,
            "DIA": fila["Día"],
            "JORNADA": fila.get("Turno", "Mañana"),             
            "HORARIO": fila["Hora"],
            "SEMESTRE": fila["Semestre"],
            "ASIGNATURA": fila["Asignatura"],
            "DOCENTE": fila["Docente"],
            "HORAS": 4,                           
            "VINCULACIÓN": fila.get("Vinculacion", "CÁTEDRA"),
            "CATEGORIA": fila.get("Categoria", "TITULAR"),
            "TURNO": identificar_turno_semestre(fecha_registro),             
            "PENSIONADO / NO PENSIONADO": fila.get("Pensionado", "NO PENSIONADO")
        })
        
    df_consolidado = pd.DataFrame(registros_completos)
    
    excel_buffer = io.BytesIO()
    with pd.ExcelWriter(excel_buffer, engine='openpyxl') as writer:
        df_consolidado.to_excel(writer, index=False, sheet_name="Programación General", startrow=5)
        
        worksheet = writer.sheets["Programación General"]
        if os.path.exists("esap.png"):
            try:
                img = OpenpyxlImage("esap.png")
                img.width = 110
                img.height = 75
                worksheet.add_image(img, "A1")
            except Exception:
                pass
                
        worksheet["C2"] = "ESCUELA SUPERIOR DE ADMINISTRACIÓN PÚBLICA - ESAP"
        worksheet["C2"].font = Font(name="Calibri", size=16, bold=True, color="0F2027")
        worksheet["C3"] = "PROGRAMACIÓN GENERAL MAESTRÍAS - TERRITORIAL ATLÁNTICO"
        worksheet["C3"].font = Font(name="Calibri", size=12, italic=True, color="203A43")
        
        fill_azul = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
        font_cabecera = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        
        for col_num in range(1, len(df_consolidado.columns) + 1):
            cell = worksheet.cell(row=6, column=col_num)
            cell.fill = fill_azul
            cell.font = font_cabecera
            
        for col in worksheet.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = col[0].column_letter
            worksheet.column_dimensions[col_letter].width = max(max_len + 3, 12)
            
    return excel_buffer.getvalue()

def generar_zip_todos_los_docentes(df_actual):
    buffer_zip = io.BytesIO()
    with zipfile.ZipFile(buffer_zip, "w", zipfile.ZIP_DEFLATED) as zip_file:
        docentes_unicos = sorted([str(d) for d in df_actual["Docente"].dropna().unique()])
        for doc in docentes_unicos:
            df_doc = df_actual[df_actual["Docente"] == doc].copy()
            excel_bytes = generar_excel_docente_individual(doc, df_doc)
            nombre_limpio = "".join([c if c.isalnum() or c in (" ", "_", "-") else "" for c in doc]).strip()
            zip_file.writestr(f"Programacion_{nombre_limpio}.xlsx", excel_bytes)
    return buffer_zip.getvalue()

# ==========================================
# DECLARACIÓN DE LAS PESTAÑAS PRINCIPALES
# ==========================================
tab_programacion, tab_individual, tab_valores, tab_editar = st.tabs([
    "1. Programación General", 
    "2. Programación Individual Docente", 
    "3. Cuadro de Valores",
    "✏️ Editar / Eliminar Clases"
])

# ==================== PESTAÑA 1: PROGRAMACIÓN GENERAL ====================
with tab_programacion:
    st.header("📌 Registrar Nueva Clase / Lote de Clases")

    col_c1, col_c2, col_c3 = st.columns(3)
    with col_c1:
        cetap_in = st.selectbox("1. CETAP (Lugar de Clase):", cetaps_configurados, key="reg_cetap")
    with col_c2:
        df_sem_temp = st.session_state["df_semestres_cetap"]
        semestres_disponibles = sorted(df_sem_temp[df_sem_temp["CETAP"] == cetap_in]["Semestre"].dropna().unique().tolist())
        semestre_in = st.selectbox("2. SEMESTRE:", semestres_disponibles if semestres_disponibles else ["Semestre I", "Semestre II", "Semestre III", "Semestre IV"], key="reg_semestre")
    with col_c3:
        nombre_sem_limpio = semestre_in.replace("A", "").replace("B", "").strip()
        materia_in = st.selectbox("3. ASIGNATURA:", mapa_semestres.get(nombre_sem_limpio, ["Asignatura Base"]), key="reg_materia")

    col_d1, col_d2 = st.columns(2)
    with col_d1:
        docentes_aptos = mapa_docentes_por_materia.get(materia_in, [])
        docentes_lista_final = sorted(docentes_aptos) if docentes_aptos else sorted(lista_docentes)
        docente_in = st.selectbox("4. DOCENTE:", docentes_lista_final, key="reg_docente")

    with col_d2:
        turno_in = st.selectbox("5. TURNO ACADÉMICO:", ["Turno 1", "Turno 2"], key="reg_turno_sem")

    info_doc_sel = dict_docentes.get(docente_in, {})
    documento_in = info_doc_sel.get("DOCUMENTO", "N/A")
    vinculacion_in = info_doc_sel.get("VINCULACION", "CÁTEDRA")
    categoria_in = info_doc_sel.get("CATEGORIA", "ASISTENTE")
    pensionado_in = info_doc_sel.get("PENSIONADO", "NO PENSIONADO")

    st.info(f"📋 **Datos del Docente cargados desde hoja 'LD':** Documento: `{documento_in}` | Vinculación: `{vinculacion_in}` | Categoría: `{categoria_in}` | Pensión: `{pensionado_in}`")

    st.subheader("📅 Selección de Horario y Fechas")
    col_f1, col_f2, col_f3 = st.columns([2, 2, 1])
    with col_f1:
        lim_ini = RANGOS_TURNOS[turno_in]["inicio"]
        lim_fin = RANGOS_TURNOS[turno_in]["fin"]
        fecha_sel = st.date_input("FECHA:", value=lim_ini, min_value=lim_ini, max_value=lim_fin, key="selector_fecha_ind")
    with col_f2:
        hora_in = st.selectbox("HORARIO:", horarios_comunes, key="reg_hora")
    with col_f3:
        st.write(""); st.write("")
        if st.button("➕ Agregar Fecha", use_container_width=True):
            if fecha_sel not in st.session_state["lote_fechas_seleccionadas"]:
                st.session_state["lote_fechas_seleccionadas"].append(fecha_sel)
                st.session_state["lote_fechas_seleccionadas"].sort()
                st.rerun()

    fechas_actuales = st.session_state["lote_fechas_seleccionadas"]
    if fechas_actuales:
        st.write("#### 📆 Fechas en Lote:")
        
        datos_lote = []
        con_conflictos = False
        conflictos_materia = []
        
        for f_item in fechas_actuales:
            dia_eng = f_item.strftime("%A")
            dia_es = dias_es.get(dia_eng, dia_eng)
            viable, msg = verificar_disponibilidad_docente(docente_in, f_item, hora_in, cetap_in)
            
            docente_actual = buscar_docente_asignado_materia(cetap_in, materia_in, f_item)
            if docente_actual and docente_actual != docente_in:
                conflictos_materia.append({"fecha": f_item, "docente_existente": docente_actual})

            if not viable: con_conflictos = True
            datos_lote.append({"Fecha": str(f_item), "Día": dia_es, "Estado": msg, "Viable": viable})
            
        st.dataframe(pd.DataFrame(datos_lote), use_container_width=True)
        
        if conflictos_materia:
            for conf in conflictos_materia:
                st.warning(f"⚠️ Ya hay un docente programado (**{conf['docente_existente']}**) para la asignatura **{materia_in}** en la fecha **{conf['fecha']}** en **{cetap_in}**.")
            
            st.write("¿Deseas reemplazar al docente anterior por **" + docente_in + "**?")
            col_conf1, col_conf2 = st.columns(2)
            
            with col_conf1:
                if st.button("🔄 Reemplazar Docente(s) y Guardar", type="primary"):
                    for conf in conflictos_materia:
                        f_str = conf['fecha'] if isinstance(conf['fecha'], str) else conf['fecha'].strftime("%Y-%m-%d")
                        st.session_state["df_horarios"] = st.session_state["df_horarios"][
                            ~((st.session_state["df_horarios"]["Lugar (CETAP)"] == cetap_in) & 
                              (st.session_state["df_horarios"]["Asignatura"] == materia_in) & 
                              (st.session_state["df_horarios"]["Fecha"] == f_str))
                        ].reset_index(drop=True)
                    
                    for fila in datos_lote:
                        jornada_auto = calcular_jornada_automatica(hora_in)
                        nueva_clase = {
                            "Fecha": str(fila["Fecha"]), "Día": str(fila["Día"]), "Hora": str(hora_in),
                            "Lugar (CETAP)": str(cetap_in), "Docente": str(docente_in), "Documento": str(documento_in),
                            "Asignatura": str(materia_in), "Semestre": str(semestre_in), "Turno": str(jornada_auto),
                            "Modalidad": "Presencial", "Vinculacion": str(vinculacion_in), 
                            "Categoria": str(categoria_in), "Pensionado": str(pensionado_in)
                        }
                        st.session_state["df_horarios"] = pd.concat([st.session_state["df_horarios"], pd.DataFrame([nueva_clase])], ignore_index=True)
                    
                    guardar_datos_en_disco(st.session_state["df_horarios"])
                    st.session_state["lote_fechas_seleccionadas"] = []
                    st.success("¡Programación actualizada reemplazando docente anterior!")
                    st.rerun()

            with col_conf2:
                if st.button("❌ Cancelar / Cerrar"):
                    st.session_state["lote_fechas_seleccionadas"] = []
                    st.rerun()

        elif con_conflictos:
            st.error("⚠️ Resuelve los conflictos señalados para poder guardar.")
        else:
            if st.button("💾 Guardar Clases en Programación General", type="primary"):
                for fila in datos_lote:
                    jornada_auto = calcular_jornada_automatica(hora_in)
                    nueva_clase = {
                        "Fecha": str(fila["Fecha"]), "Día": str(fila["Día"]), "Hora": str(hora_in),
                        "Lugar (CETAP)": str(cetap_in), "Docente": str(docente_in), "Documento": str(documento_in),
                        "Asignatura": str(materia_in), "Semestre": str(semestre_in), "Turno": str(jornada_auto),
                        "Modalidad": "Presencial", "Vinculacion": str(vinculacion_in), 
                        "Categoria": str(categoria_in), "Pensionado": str(pensionado_in)
                    }
                    st.session_state["df_horarios"] = pd.concat([st.session_state["df_horarios"], pd.DataFrame([nueva_clase])], ignore_index=True)
                
                guardar_datos_en_disco(st.session_state["df_horarios"])
                st.session_state["lote_fechas_seleccionadas"] = []
                st.success("¡Programación guardada exitosamente!")
                st.rerun()

    st.divider()
    st.subheader("📋 Consolidado de Programación General")
    df_actual = st.session_state["df_horarios"]
    
    if not df_actual.empty:
        df_display_general = pd.DataFrame()
        df_display_general["CETAP"] = df_actual["Lugar (CETAP)"]
        df_display_general["FECHA"] = df_actual["Fecha"]
        df_display_general["DIA"] = df_actual["Día"]
        df_display_general["JORNADA"] = df_actual.get("Turno", "Mañana")
        df_display_general["HORARIO"] = df_actual["Hora"]
        df_display_general["SEMESTRE"] = df_actual["Semestre"]
        df_display_general["ASIGNATURA"] = df_actual["Asignatura"]
        df_display_general["DOCENTE"] = df_actual["Docente"]
        df_display_general["HORAS"] = 4
        df_display_general["VINCULACIÓN"] = df_actual.get("Vinculacion", "CÁTEDRA")
        df_display_general["CATEGORIA"] = df_actual.get("Categoria", "TITULAR")
        df_display_general["TURNO"] = df_actual["Fecha"].map(identificar_turno_semestre)
        df_display_general["PENSIONADO / NO PENSIONADO"] = df_actual.get("Pensionado", "NO PENSIONADO")

        st.dataframe(df_display_general, use_container_width=True)
        
        excel_general = generar_excel_completo(df_actual)
        st.download_button(
            label="📥 Descargar Programación General (Excel Consolidado)", 
            data=excel_general, 
            file_name="Programacion_General_ESAP_Atlantico.xlsx", 
            use_container_width=True, 
            type="primary"
        )
    else:
        st.info("No hay clases registradas en la programación general.")

# ==================== PESTAÑA 2: PROGRAMACIÓN INDIVIDUAL ====================
with tab_individual:
    st.header("👤 Programación Individual por Docente")
    df_actual = st.session_state["df_horarios"]
    
    if df_actual.empty:
        st.info("No hay datos cargados en la programación general.")
    else:
        docentes_programados = sorted([str(d) for d in df_actual["Docente"].dropna().unique()])
        docente_sel = st.selectbox("Seleccione el Docente:", docentes_programados)
        
        if docente_sel:
            df_doc = df_actual[df_actual["Docente"] == docente_sel].copy()
            doc_num = df_doc["Documento"].iloc[0] if "Documento" in df_doc.columns and pd.notna(df_doc["Documento"].iloc[0]) else "N/A"
            
            st.info(f"📌 **Docente:** {docente_sel} | 📄 **Número de Documento:** {doc_num}")
            
            df_doc["ASIGNATURA"] = df_doc["Asignatura"]
            df_doc["CREDITOS"] = df_doc["Asignatura"].map(lambda x: dict_creditos.get(x, 3))
            df_doc["SEMESTRE"] = df_doc["Semestre"]
            df_doc["CETAP"] = df_doc["Lugar (CETAP)"]
            df_doc["FECHA"] = df_doc["Fecha"]
            df_doc["DÍA"] = df_doc["Día"]
            df_doc["JORNADA"] = df_doc["Turno"]
            df_doc["CATEGORIA"] = df_doc.get("Categoria", "TITULAR")
            df_doc["TURNO"] = df_doc["Fecha"].map(identificar_turno_semestre)
            df_doc["HORAS"] = 4

            columnas_requeridas = [
                "ASIGNATURA", "CREDITOS", "SEMESTRE", "CETAP", 
                "FECHA", "DÍA", "JORNADA", "CATEGORIA", "TURNO", "HORAS"
            ]
            
            df_mostrar = df_doc[columnas_requeridas].copy()
            st.dataframe(df_mostrar, use_container_width=True)
            
            total_horas = pd.to_numeric(df_mostrar["HORAS"], errors="coerce").sum()
            st.metric(label="Sumatoria Total de Horas", value=f"{total_horas} Horas")
            
            st.divider()
            st.subheader("📥 Opciones de Descarga")
            
            col_down1, col_down2 = st.columns(2)
            
            with col_down1:
                excel_individual = generar_excel_docente_individual(docente_sel, df_doc)
                nombre_archivo = f"Programacion_{docente_sel.replace(' ', '_')}.xlsx"
                st.download_button(
                    label=f"📄 Descargar Excel de {docente_sel}",
                    data=excel_individual,
                    file_name=nombre_archivo,
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    use_container_width=True,
                    type="primary"
                )
                
            with col_down2:
                zip_bytes = generar_zip_todos_los_docentes(df_actual)
                st.download_button(
                    label="📦 Descargar TODAS las Programaciones (.ZIP)",
                    data=zip_bytes,
                    file_name="Programaciones_Individuales_Docentes.zip",
                    mime="application/zip",
                    use_container_width=True
                )

# ==================== PESTAÑA 3: CUADRO DE VALORES ====================
with tab_valores:
    st.header("💰 Cuadro de Valores (Liquidación Docentes de CÁTEDRA)")
    df_actual = st.session_state["df_horarios"]
    
    if df_actual.empty or "Vinculacion" not in df_actual.columns:
        st.info("No hay asignaciones para calcular el Cuadro de Valores.")
    else:
        df_catedra = df_actual[df_actual["Vinculacion"].astype(str).str.upper() == "CÁTEDRA"].copy()
        
        if df_catedra.empty:
            st.warning("No hay registros asignados a docentes con vinculación de 'CÁTEDRA'.")
        else:
            cuadro_valores = []
            grupos = df_catedra.groupby(["Lugar (CETAP)", "Docente", "Asignatura"])
            
            for idx, ((cetap, docente, asignatura), group) in enumerate(grupos):
                documento = group["Documento"].iloc[0] if "Documento" in group.columns else ""
                semestre = group["Semestre"].iloc[0] if "Semestre" in group.columns else ""
                categoria = str(group["Categoria"].iloc[0]).upper() if "Categoria" in group.columns else "AUXILIAR"
                creditos = dict_creditos.get(asignatura, 3)
                
                total_horas = len(group) * 4
                val_hora = VALORES_CATEGORIA.get(categoria, valor_hora_base * 2.5)
                remuneracion = total_horas * val_hora
                
                f_inicio = group["Fecha"].min()
                f_fin = group["Fecha"].max()
                
                key_eval = f"{docente}_{asignatura}_{cetap}"
                eval_actual = st.session_state["evaluaciones_docentes"].get(key_eval, "EXCELENTE")
                
                cuadro_valores.append({
                    "KEY_ID": key_eval,
                    "CETAP": cetap,
                    "DOCENTE": docente,
                    "DOCUMENTO": documento,
                    "SEMESTRE": semestre,
                    "ASIGNATURA": asignatura,
                    "CREDITOS": creditos,
                    "TIPO DE DOCENTE": "CÁTEDRA",
                    "CATEGORIA DOCENTE": categoria,
                    "VALOR HORA $": val_hora,
                    "HORAS": total_horas,
                    "REMUNERACIÓN $": remuneracion,
                    "FECHA INICIO VINCULACIÓN": f_inicio,
                    "FECHA FINAL VINCULACIÓN": f_fin,
                    "EVALUACIÓN": eval_actual
                })
                
            df_cuadro_val = pd.DataFrame(cuadro_valores)
            
            st.write("### 📝 Ajustar Evaluación y Consultar Liquidación")
            
            edited_cuadro = st.data_editor(
                df_cuadro_val.drop(columns=["KEY_ID"]),
                column_config={
                    "EVALUACIÓN": st.column_config.SelectboxColumn(
                        "EVALUACIÓN",
                        help="Seleccione la evaluación del docente",
                        width="medium",
                        options=OPCIONES_EVALUACION,
                        required=True,
                    ),
                    "VALOR HORA $": st.column_config.NumberColumn(format="$%.2f"),
                    "REMUNERACIÓN $": st.column_config.NumberColumn(format="$%.2f"),
                },
                disabled=["CETAP", "DOCENTE", "DOCUMENTO", "SEMESTRE", "ASIGNATURA", "CREDITOS", "TIPO DE DOCENTE", "CATEGORIA DOCENTE", "VALOR HORA $", "HORAS", "REMUNERACIÓN $", "FECHA INICIO VINCULACIÓN", "FECHA FINAL VINCULACIÓN"],
                use_container_width=True,
                hide_index=True,
                key="editor_cuadro_valores"
            )

            for idx, row in edited_cuadro.iterrows():
                key_id = df_cuadro_val.loc[idx, "KEY_ID"]
                st.session_state["evaluaciones_docentes"][key_id] = row["EVALUACIÓN"]

            st.divider()
            
            df_excel_descarga = edited_cuadro.copy()
            df_excel_descarga["VALOR HORA $"] = df_excel_descarga["VALOR HORA $"].map(lambda x: f"${x:,.2f}")
            df_excel_descarga["REMUNERACIÓN $"] = df_excel_descarga["REMUNERACIÓN $"].map(lambda x: f"${x:,.2f}")
            
            excel_val_bytes = generar_excel_cuadro_valores(df_excel_descarga)
            st.download_button(
                label="📥 Descargar Cuadro de Valores (Excel)",
                data=excel_val_bytes,
                file_name="Cuadro_de_Valores_Catedra_ESAP.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                use_container_width=True
            )

# ==================== PESTAÑA 4: EDITAR / ELIMINAR ====================
with tab_editar:
    st.header("✏️ Edición y Modificación de Clases")
    df_actual = st.session_state["df_horarios"]
    
    if df_actual.empty:
        st.info("No hay clases registradas para editar o eliminar.")
    else:
        opcion_modo = st.radio("Modo de edición:", ["📝 Editar Clase / Lote de Fechas", "📊 Editar en Tabla Interactiva"], horizontal=True)
        
        if opcion_modo == "📝 Editar Clase / Lote de Fechas":
            opciones_ed = [f"[{idx}] {f['Fecha']} | {f['Lugar (CETAP)']} | {f['Docente']} | {f['Asignatura']} ({f.get('Turno', 'Mañana')})" for idx, f in df_actual.iterrows()]
            sel_str = st.selectbox("Selecciona la clase base a modificar:", opciones_ed, key="sel_clase_mod")
            idx_ed = int(sel_str.split("]")[0].replace("[", ""))
            
            row_sel = df_actual.loc[idx_ed]
            
            st.subheader(f"Modificar Asignación Base #{idx_ed}")
            
            col_e1, col_e2, col_e3 = st.columns(3)
            with col_e1:
                e_cetap = st.selectbox("CETAP:", cetaps_configurados, index=cetaps_configurados.index(row_sel["Lugar (CETAP)"]) if row_sel["Lugar (CETAP)"] in cetaps_configurados else 0, key="ed_cetap")
                e_semestre = st.text_input("Semestre:", value=str(row_sel["Semestre"]), key="ed_semestre")
            
            with col_e2:
                e_asignatura = st.text_input("Asignatura:", value=str(row_sel["Asignatura"]), key="ed_asignatura")
                opciones_jornada = ["Mañana", "Tarde", "Noche"]
                jornada_actual = str(row_sel.get("Turno", "Mañana"))
                idx_jornada = opciones_jornada.index(jornada_actual) if jornada_actual in opciones_jornada else 0
                e_jornada = st.selectbox("Jornada:", opciones_jornada, index=idx_jornada, key="ed_jornada")

            with col_e3:
                e_horario = st.selectbox("Horario:", horarios_comunes, index=horarios_comunes.index(row_sel["Hora"]) if row_sel["Hora"] in horarios_comunes else 0, key="ed_horario")
                e_docente = st.selectbox("Docente:", sorted(lista_docentes), index=sorted(lista_docentes).index(row_sel["Docente"]) if row_sel["Docente"] in sorted(lista_docentes) else 0, key="ed_docente")

            info_d = dict_docentes.get(e_docente, {})
            e_documento = info_d.get("DOCUMENTO", row_sel.get("Documento", ""))
            e_vinculacion = info_d.get("VINCULACION", row_sel.get("Vinculacion", "CÁTEDRA"))
            e_categoria = info_d.get("CATEGORIA", row_sel.get("Categoria", "TITULAR"))
            e_pensionado = info_d.get("PENSIONADO", row_sel.get("Pensionado", "NO PENSIONADO"))
            
            st.info(f"📋 **Docente:** {e_docente} | Documento: `{e_documento}` | Vinculación: `{e_vinculacion}` | Categoría: `{e_categoria}`")

            st.markdown("---")
            st.subheader("📅 Asignación y Edición de Fechas (Individual o Lote)")
            
            col_f_ed1, col_f_ed2, col_f_ed3 = st.columns([2, 2, 1])
            with col_f_ed1:
                e_fecha_def = datetime.datetime.strptime(str(row_sel["Fecha"]), "%Y-%m-%d").date() if "-" in str(row_sel["Fecha"]) else datetime.date.today()
                nueva_f_ed = st.date_input("Agregar Fecha a la Edición:", value=e_fecha_def, key="input_fecha_ed_lote")
            with col_f_ed2:
                st.caption("Añade múltiples fechas para reemplazar o expandir la programación de este docente.")
            with col_f_ed3:
                st.write("")
                if st.button("➕ Añadir Fecha", key="btn_add_f_ed", use_container_width=True):
                    if nueva_f_ed not in st.session_state["lote_fechas_edicion"]:
                        st.session_state["lote_fechas_edicion"].append(nueva_f_ed)
                        st.session_state["lote_fechas_edicion"].sort()
                        st.rerun()

            if not st.session_state["lote_fechas_edicion"]:
                st.session_state["lote_fechas_edicion"] = [e_fecha_def]

            fechas_ed_actuales = st.session_state["lote_fechas_edicion"]
            st.write("#### 📆 Fechas seleccionadas para aplicar:")
            st.write(", ".join([str(f) for f in fechas_ed_actuales]))

            col_b1, col_b2, col_b3 = st.columns(3)
            
            with col_b1:
                if st.button("💾 Guardar Cambios (Solo Fecha Inicial)", type="primary", use_container_width=True):
                    f_unica = fechas_ed_actuales[0]
                    dia_eng = f_unica.strftime("%A")
                    dia_es_val = dias_es.get(dia_eng, dia_eng)
                    
                    for col in st.session_state["df_horarios"].columns:
                        st.session_state["df_horarios"][col] = st.session_state["df_horarios"][col].astype(str)

                    st.session_state["df_horarios"].loc[idx_ed, "Lugar (CETAP)"] = str(e_cetap)
                    st.session_state["df_horarios"].loc[idx_ed, "Fecha"] = str(f_unica)
                    st.session_state["df_horarios"].loc[idx_ed, "Día"] = str(dia_es_val)
                    st.session_state["df_horarios"].loc[idx_ed, "Semestre"] = str(e_semestre)
                    st.session_state["df_horarios"].loc[idx_ed, "Turno"] = str(e_jornada)
                    st.session_state["df_horarios"].loc[idx_ed, "Asignatura"] = str(e_asignatura)
                    st.session_state["df_horarios"].loc[idx_ed, "Hora"] = str(e_horario)
                    st.session_state["df_horarios"].loc[idx_ed, "Docente"] = str(e_docente)
                    st.session_state["df_horarios"].loc[idx_ed, "Documento"] = str(e_documento)
                    st.session_state["df_horarios"].loc[idx_ed, "Vinculacion"] = str(e_vinculacion)
                    st.session_state["df_horarios"].loc[idx_ed, "Categoria"] = str(e_categoria)
                    st.session_state["df_horarios"].loc[idx_ed, "Pensionado"] = str(e_pensionado)

                    guardar_datos_en_disco(st.session_state["df_horarios"])
                    st.session_state["lote_fechas_edicion"] = []
                    st.success("¡Registro modificado exitosamente!")
                    st.rerun()

            with col_b2:
                if st.button("🚀 Guardar y Generar Lote Completo de Fechas", type="secondary", use_container_width=True):
                    st.session_state["df_horarios"] = st.session_state["df_horarios"].drop(idx_ed).reset_index(drop=True)
                    
                    nuevas_filas = []
                    for f_elem in fechas_ed_actuales:
                        dia_eng = f_elem.strftime("%A")
                        dia_es_val = dias_es.get(dia_eng, dia_eng)
                        
                        nuevas_filas.append({
                            "Fecha": str(f_elem), "Día": str(dia_es_val), "Hora": str(e_horario),
                            "Lugar (CETAP)": str(e_cetap), "Docente": str(e_docente), "Documento": str(e_documento),
                            "Asignatura": str(e_asignatura), "Semestre": str(e_semestre), "Turno": str(e_jornada),
                            "Modalidad": "Presencial", "Vinculacion": str(e_vinculacion),
                            "Categoria": str(e_categoria), "Pensionado": str(e_pensionado)
                        })
                    
                    st.session_state["df_horarios"] = pd.concat([st.session_state["df_horarios"], pd.DataFrame(nuevas_filas)], ignore_index=True)
                    guardar_datos_en_disco(st.session_state["df_horarios"])
                    st.session_state["lote_fechas_edicion"] = []
                    st.success(f"¡Se han guardado exitosamente {len(nuevas_filas)} clases en lote!")
                    st.rerun()

            with col_b3:
                if st.button("🗑️ Eliminar esta Clase", use_container_width=True):
                    st.session_state["df_horarios"] = st.session_state["df_horarios"].drop(idx_ed).reset_index(drop=True)
                    guardar_datos_en_disco(st.session_state["df_horarios"])
                    st.session_state["lote_fechas_edicion"] = []
                    st.success("Clase eliminada.")
                    st.rerun()

        else:
            st.write("Edita directamente las celdas en la tabla y presiona el botón de guardar debajo:")
            
            df_edit_table = st.session_state["df_horarios"].copy()
            df_actualizado = st.data_editor(df_edit_table, use_container_width=True, num_rows="dynamic")

            if st.button("💾 Guardar Cambios Realizados en la Tabla", type="primary"):
                st.session_state["df_horarios"] = df_actualizado
                guardar_datos_en_disco(st.session_state["df_horarios"])
                st.success("¡Tabla de horarios actualizada!")
                st.rerun()