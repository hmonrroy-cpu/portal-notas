import streamlit as st
import pandas as pd
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build
import io
import time

# Configuración básica de la página
st.set_page_config(
    page_title="Portal de Calificaciones",
    page_icon="🎓",
    layout="centered",
    initial_sidebar_state="collapsed"
)

# Estilos CSS: Oculta la barra superior de desarrollo y menús
st.markdown("""
    <style>
    header {visibility: hidden; height: 0%;}
    [data-testid="stToolbar"] {visibility: hidden; display: none !important;}
    #MainMenu {visibility: hidden; display: none !important;}
    footer {visibility: hidden; display: none !important;}
    .stDeployButton {display: none !important;}
    
    .block-container { padding-top: 1.5rem; max-width: 650px; }
    div[data-testid="stMetricValue"] { font-size: 1.5rem; }
    </style>
""", unsafe_allow_html=True)

def normalizar_rut(texto):
    if not texto:
        return ""
    return ''.join(c for c in str(texto).upper() if c.isalnum())

def obtener_pin_defecto(rut_normalizado):
    if len(rut_normalizado) >= 5:
        return rut_normalizado[-5:-1]
    return rut_normalizado

def leer_valores_con_reintento(sheets_service, file_id, reintentos=3):
    for intento in range(reintentos):
        try:
            res = sheets_service.spreadsheets().values().get(
                spreadsheetId=file_id,
                range="A1:AZ250"
            ).execute()
            return res.get('values', [])
        except Exception as e:
            if intento < reintentos - 1:
                time.sleep(1.5 * (intento + 1))
            else:
                raise e

@st.cache_data(ttl=900)  # Mantiene las evaluaciones en memoria RAM por 15 minutos
def cargar_datos_desde_drive():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets.readonly",
        "https://www.googleapis.com/auth/drive.readonly"
    ]
    creds = Credentials.from_service_account_info(dict(st.secrets["gcp_service_account"]), scopes=scopes)
    drive_service = build('drive', 'v3', credentials=creds)
    sheets_service = build('sheets', 'v4', credentials=creds)

    folder_id = st.secrets["FOLDER_ID"]
    
    # 1. Explorar recursivamente las subcarpetas conservando su nombre de origen
    def listar_archivos(f_id, carpeta_origen=""):
        archivos = []
        q_files = f"'{f_id}' in parents and trashed=false"
        res_files = drive_service.files().list(
            q=q_files,
            pageSize=100,
            fields="files(id, name, mimeType)"
        ).execute()
        
        for f in res_files.get('files', []):
            if f.get('mimeType') == 'application/vnd.google-apps.folder':
                archivos.extend(listar_archivos(f['id'], f['name']))
            else:
                f['carpeta_origen'] = carpeta_origen
                archivos.append(f)
        return archivos

    todos_los_archivos = listar_archivos(folder_id)

    # 2. Cargar contraseñas desde contraseñas_app
    mapa_claves = {}
    archivos_evaluaciones = []

    for arch in todos_los_archivos:
        nombre = arch['name'].lower()
        if "contrase" in nombre or "clave" in nombre or "password" in nombre:
            try:
                if arch.get('mimeType') == 'application/vnd.google-apps.spreadsheet':
                    filas = leer_valores_con_reintento(sheets_service, arch['id'])
                    if len(filas) >= 2:
                        header = [str(h).strip().lower() for h in filas[0]]
                        idx_c = next((i for i, h in enumerate(header) if "correo" in h or "email" in h or "mail" in h), 0)
                        idx_p = next((i for i, h in enumerate(header) if "contrase" in h or "clave" in h or "pin" in h or "pass" in h), 1)
                        for f in filas[1:]:
                            if len(f) > max(idx_c, idx_p):
                                c = str(f[idx_c]).strip().lower()
                                p = str(f[idx_p]).strip()
                                if c and p:
                                    mapa_claves[c] = p
                elif "spreadsheetml" in arch.get('mimeType', '') or nombre.endswith('.xlsx'):
                    request = drive_service.files().get_media(fileId=arch['id'])
                    fh = io.BytesIO(request.execute())
                    df_p = pd.read_excel(fh)
                    col_correo = next((c for c in df_p.columns if "correo" in str(c).lower() or "email" in str(c).lower()), None)
                    col_pass = next((c for c in df_p.columns if "contrase" in str(c).lower() or "clave" in str(c).lower() or "pass" in str(c).lower()), None)
                    if col_correo and col_pass:
                        for _, row in df_p.iterrows():
                            c = str(row[col_correo]).strip().lower()
                            p = str(row[col_pass]).strip()
                            if c and p and p != 'nan':
                                mapa_claves[c] = p
            except Exception:
                pass
        else:
            if "CONSOLIDADO" not in arch['name'].upper() and arch.get('mimeType') == 'application/vnd.google-apps.spreadsheet':
                archivos_evaluaciones.append(arch)

    # 3. Leer todas las planillas secuencialmente con la API directa
    cols_base = ["n°", "rut", "apellido paterno", "apellido materno", "nombres", "correo", "email"]
    alumnos = {}
    hojas_con_error = []

    for arch in archivos_evaluaciones:
        nombre_hoja = arch['name']
        carpeta_origen = arch.get('carpeta_origen', '')
        
        es_practico = any(
            palabra in texto.upper()
            for palabra in ("PRACTICO", "PRÁCTICO")
            for texto in (carpeta_origen, nombre_hoja)
        )
        categoria = "Práctico" if es_practico else "Teórico"
        
        nombre_limpio = (
            nombre_hoja.replace("2026_C2_NOTAS PARA DOCENTES_", "")
                       .replace("TEORICO_", "")
                       .replace("TEÓRICO_", "")
                       .replace("PRACTICO_", "")
                       .replace("PRÁCTICO_", "")
                       .strip()
        )

        try:
            filas = leer_valores_con_reintento(sheets_service, arch['id'])
            if len(filas) < 2:
                continue

            headers = filas[0]
            idx_rut = -1
            idx_correo = -1
            idx_nom = -1
            idx_ap_pat = -1
            cols_eval = []

            for col_idx, h in enumerate(headers):
                hl = str(h).strip().lower()
                if "rut" in hl and idx_rut == -1: idx_rut = col_idx
                elif ("correo" in hl or "email" in hl) and idx_correo == -1: idx_correo = col_idx
                elif "nombres" in hl and idx_nom == -1: idx_nom = col_idx
                elif "apellido paterno" in hl and idx_ap_pat == -1: idx_ap_pat = col_idx
                elif hl not in cols_base and hl != "":
                    cols_eval.append((col_idx, str(h).strip()))

            for fila in filas[1:]:
                if idx_rut == -1 or len(fila) <= idx_rut:
                    continue
                
                rut_raw = fila[idx_rut]
                rut_norm = normalizar_rut(rut_raw)
                if not rut_norm:
                    continue

                if rut_norm not in alumnos:
                    nombre_completo = ""
                    if idx_nom != -1 and idx_ap_pat != -1 and len(fila) > max(idx_nom, idx_ap_pat):
                        nombre_completo = f"{fila[idx_nom].strip()} {fila[idx_ap_pat].strip()}"
                    
                    email_alumno = fila[idx_correo].strip().lower() if idx_correo != -1 and len(fila) > idx_correo else ""
                    pin_final = mapa_claves.get(email_alumno, obtener_pin_defecto(rut_norm))

                    alumnos[rut_norm] = {
                        "rut_completo": rut_raw,
                        "nombre": nombre_completo,
                        "correo": email_alumno,
                        "pin": pin_final,
                        "notas": []
                    }

                detalles_materia = []
                for c_idx, c_name in cols_eval:
                    if c_idx < len(fila):
                        val = str(fila[c_idx]).strip().replace(",", ".")
                        if val.upper() == "P":
                            detalles_materia.append({"item": c_name, "nota": "Pendiente (P)"})
                        elif val not in ["", "0", "0.0"]:
                            detalles_materia.append({"item": c_name, "nota": val})

                if detalles_materia:
                    alumnos[rut_norm]["notas"].append({
                        "materia": nombre_limpio,
                        "tipo": categoria,
                        "detalles": detalles_materia
                    })

        except Exception:
            hojas_con_error.append(nombre_limpio)

    return alumnos, hojas_con_error

# ==========================================
# INTERFAZ Y SESIÓN DE USUARIO
# ==========================================
if "user_rut" not in st.session_state:
    st.session_state.user_rut = None

if not st.session_state.user_rut:
    st.markdown("<h2 style='text-align: center; margin-bottom: 0.2rem;'>Portal de Calificaciones</h2>", unsafe_allow_html=True)
    st.markdown("<p style='text-align: center; color: #64748b; font-size: 0.95rem;'>Consulta tu registro académico</p>", unsafe_allow_html=True)
    
    with st.form("form_login"):
        user_input = st.text_input("RUT o Correo UC", placeholder="Ej: 20428599-3 o alumno@uc.cl")
        pin_input = st.text_input("PIN / Clave asignada", type="password", placeholder="••••••")
        btn_login = st.form_submit_button("Consultar notas", use_container_width=True)

        if btn_login:
            if not user_input or not pin_input:
                st.warning("Por favor completa ambos campos.")
            else:
                with st.spinner("Sincronizando todas las planillas con Drive..."):
                    db_alumnos, errores = cargar_datos_desde_drive()
                
                ingreso_norm = normalizar_rut(user_input)
                ingreso_correo = user_input.strip().lower()
                
                rut_encontrado = None
                for rut_k, datos in db_alumnos.items():
                    if rut_k == ingreso_norm or datos["correo"] == ingreso_correo:
                        rut_encontrado = rut_k
                        break

                if rut_encontrado:
                    if db_alumnos[rut_encontrado]["pin"] == pin_input.strip():
                        st.session_state.user_rut = rut_encontrado
                        st.rerun()
                    else:
                        st.error("PIN o clave incorrecta.")
                else:
                    st.error("No se encontró ningún estudiante con ese identificador.")

else:
    db_alumnos, errores = cargar_datos_desde_drive()
    u = db_alumnos.get(st.session_state.user_rut)

    if not u:
        st.session_state.user_rut = None
        st.rerun()

    if errores:
        st.warning(f"No se pudieron cargar temporalmente las siguientes hojas: {', '.join(errores)}. Pulsa 'Recargar' en unos segundos.")

    c_izq, c_der = st.columns([3, 1])
    with c_izq:
        st.subheader(f"👋 {u['nombre']}")
        st.caption(f"RUT: {u['rut_completo']} | {u['correo']}")
    with c_der:
        if st.button("Cerrar sesión", use_container_width=True):
            st.session_state.user_rut = None
            st.rerun()
        if st.button("🔄 Recargar", use_container_width=True, help="Forzar lectura nueva desde Drive"):
            st.cache_data.clear()
            st.rerun()

    st.markdown("---")

    if not u["notas"]:
        st.info("No hay calificaciones registradas para tu usuario en este momento.")
    else:
        tab_teorico, tab_practico = st.tabs(["📚 Módulos Teóricos", "🏥 Rotaciones Prácticas"])

        def mostrar_bloque(lista):
            if not lista:
                st.write("Sin registros disponibles en esta categoría.")
                return
            for m in sorted(lista, key=lambda x: x['materia']):
                with st.expander(f"**{m['materia']}**", expanded=True):
                    for d in m["detalles"]:
                        col1, col2 = st.columns([3, 1])
                        col1.write(f"• {d['item']}")
                        try:
                            val_num = float(d['nota'])
                            color = "green" if val_num >= 4.0 else "red"
                            col2.markdown(f":{color}[**{d['nota']}**]")
                        except:
                            col2.markdown(f"**{d['nota']}**")

        with tab_teorico:
            mostrar_bloque([n for n in u["notas"] if n["tipo"] == "Teórico"])

        with tab_practico:
            mostrar_bloque([n for n in u["notas"] if n["tipo"] == "Práctico"])
