"""Panel Streamlit para ETL de Asientos Contables. Ejecutar: python -m streamlit run app_etl.py"""
import html
import os
import re
import subprocess
import sys
import tempfile
import time
from datetime import date, datetime, timedelta
from pathlib import Path

import streamlit as st

st.set_page_config(page_title="Control ETL | Asientos Contables", page_icon="📊", layout="wide", initial_sidebar_state="expanded")
st.markdown("""<style>
[data-testid="stHeader"] {
    display: none !important;
}

/* Ocultar botón Deploy y menú de opciones */
[data-testid="stToolbar"] {
    display: none !important;
}

/* Eliminar espacio superior */
.block-container {
    padding-top: 0.5rem !important;
}

.etl-spinner {
    display: inline-block;
    width: 13px;
    height: 13px;
    border: 2px solid #D6E8FF;
    border-top-color: #0058CB;
    border-radius: 50%;
    animation: etl-spin 0.8s linear infinite;
    vertical-align: middle;
    margin-right: 6px;
}

@keyframes etl-spin {
    to {
        transform: rotate(360deg);
    }
}

.stApp{background:#f4f7fb}.block-container{padding:0.8rem 1.5rem 1rem;max-width:1800px}
[data-testid="stSidebar"]{background:#14234b}[data-testid="stSidebar"] *{color:#f1f5ff!important}
h1{font-size:1.38rem!important;margin:0!important;padding:0!important}h3{font-size:1rem!important}
[data-testid="stMetric"]{background:white;border:1px solid #e2e8f2;border-radius:11px;padding:10px 13px}
[data-testid="stMetricLabel"]{font-size:.78rem}[data-testid="stMetricValue"]{font-size:1.4rem}
.hero{background:linear-gradient(105deg,#003e9c,#0058CB 55%,#438be9);border-radius:12px;padding:26px 25px;color:white;margin-bottom:14px;min-height:108px}
.hero strong{font-size:1.55rem}.hero small{font-size:1.08rem;font-weight:600;color:#e8f1ff}
.step{background:white;border:1px solid #e1e8f2;border-radius:9px;padding:8px 12px;margin:5px 0}
.step-top{display:flex;justify-content:space-between;align-items:center;gap:10px;font-size:.84rem}
.tag{padding:2px 8px;border-radius:30px;font-size:.7rem;background:#e9eef6;color:#64748b}
.tag.ok{background:#dcfce7;color:#166534}.tag.run{background:#dbeafe;color:#1d4ed8}.tag.bad{background:#fee2e2;color:#b91c1c}
.track{height:5px;background:#e8edf6;border-radius:9px;margin-top:7px;overflow:hidden}


.fill {
    height: 100%;
    background: #0058CB;
    border-radius: 9px;
    transition: width 0.4s ease-in-out;
}

.log{background:#101b32;color:#dce8ff;padding:12px;border-radius:10px;min-height:280px;max-height:360px;overflow:auto;white-space:pre-wrap;overflow-wrap:anywhere;font:12px/1.45 Consolas,monospace}
[data-testid="stVerticalBlock"]{gap:.45rem}
.stButton button[kind="primary"],.stFormSubmitButton button[kind="primary"]{background:#0058CB!important;border-color:#0058CB!important;color:#fff!important;border-radius:9px!important}
.stButton button[kind="primary"]:hover,.stFormSubmitButton button[kind="primary"]:hover{background:#0047a8!important}
[data-testid="stSidebar"] [data-testid="stRadio"] label{padding:10px 9px!important;margin:6px 0!important;border-radius:8px}
[data-testid="stSidebar"] [data-testid="stRadio"] label:hover{background:#2b4779}
[data-testid="stSidebar"] input[type="radio"]{accent-color:#0058CB!important}
[data-testid="stSidebar"] [data-baseweb="radio"]>div:first-child{border-color:#76b0ff!important}

</style>""", unsafe_allow_html=True)

STAGES = ["Localización de archivos", "Validación de archivos BDD y BPR", "Lectura de archivos Excel", "Consolidación y exportación XLSX", "Validación del resultado"]
DEFAULT_SCRIPT = Path(__file__).resolve().parent / "ETL_Asientos_Contables.py"

with st.sidebar:
    st.markdown("## ◈ FINOPS")
    st.caption("CENTRO DE OPERACIONES ETL")
    st.markdown("<div style='height:16px'></div>", unsafe_allow_html=True)
    page = st.radio("Navegación", ["Panel de ejecución", "Configuración"], label_visibility="collapsed")
    st.divider()
    st.caption("Asientos contables · BDD / BPR")

if "script" not in st.session_state:
    st.session_state.script = str(DEFAULT_SCRIPT)
if "origin" not in st.session_state:
    st.session_state.origin = r"\\172.23.6.81\Listados2021"
if "output" not in st.session_state:
    st.session_state.output = r"C:\Users\HN39280\Desktop\Cartera\CP"
if "mode" not in st.session_state:
    st.session_state.mode = "Mes actual (hasta ayer)"
if "fixed" not in st.session_state:
    st.session_state.fixed = date(2026, 11, 30)


def config_script(source: str, origin: str, output: str, ref: date) -> str:
    """Crea una copia temporal con parámetros configurados; nunca cambia el original."""
    replacements = [
        (r"(?m)^RUTA_ORIGEN\s*=\s*[^\n]+$", f"RUTA_ORIGEN = {origin!r}"),
        (r"(?m)^RUTA_SALIDA\s*=\s*[^\n]+$", f"RUTA_SALIDA = {output!r}"),
        (r"(?m)^\s*ref\s*=\s*(?:datetime\([^\n]*\)\.date\(\)|\(datetime\.now\(\)\s*-\s*timedelta\(days=1\)\)\.date\(\))[^\n]*$",
         f"    ref = datetime({ref.year}, {ref.month}, {ref.day}).date()"),
    ]
    for pattern, replacement in replacements:
        source, count = re.subn(pattern, lambda _: replacement, source, count=1)
        if count != 1:
            raise ValueError(f"No se encontró una configuración esperada en el script: {pattern}")
    return source


def step_markup(index, active, completed, error=False, read_percent=0):

    if index < completed:
        label, klass, pct = "✓ Completado", "ok", 100

    elif error and index == active:
        label, klass, pct = "✕ Error", "bad", 0

    elif index == active:
        label = '<span class="etl-spinner"></span> Ejecutando'
        klass = "run"
        pct = read_percent if index == 2 else 8

    else:
        label, klass, pct = "Pendiente", "", 0

    color = (
        "#16a34a" if index < completed
        else "#dc2626" if error and index == active
        else "#0058CB"
    )

    return (
        f'<div class="step">'
        f'<div class="step-top">'
        f'<b>{index+1:02d} · {STAGES[index]}</b>'
        f'<span class="tag {klass}">{label}</span>'
        f'</div>'
        f'<div class="track">'
        f'<div class="fill" style="width:{pct}%;background:{color}"></div>'
        f'</div>'
        f'</div>'
    )

st.markdown('<div class="hero"><strong>Consolidación de Asientos Contables</strong><br><small>Centro de control</small></div>', unsafe_allow_html=True)

if page == "Configuración":
    st.subheader("Configuración del proceso")
    st.caption("Los cambios se aplican a la próxima ejecución. El archivo Python original no se modifica.")
    spacer_left, form_col, spacer_right = st.columns([1, 3, 1], gap="large")
    with form_col:
        with st.form("config_form"):
            st.text_input("Ruta del código Python", key="script")
            st.text_input("Ruta de origen (carpetas BDD/BPR)", key="origin")
            st.text_input("Ruta de salida (consolidado y log)", key="output")
            st.radio("Fecha de referencia", ["Mes actual (hasta ayer)", "Fecha específica / mes anterior"], key="mode", horizontal=True)
            st.date_input("Fecha específica (solo para esa modalidad)", key="fixed", format="DD/MM/YYYY")
            _, btn_col, __ = st.columns([1, 1.4, 1])
            with btn_col:
                saved = st.form_submit_button("Guardar configuración", type="primary", use_container_width=True)
    if saved:
        st.success("Configuración guardada para la próxima ejecución.")
    ref = date.today() - timedelta(days=1) if st.session_state.mode == "Mes actual (hasta ayer)" else st.session_state.fixed
    with form_col:
        st.info(f"Fecha que utilizará el ETL: **{ref:%d/%m/%Y}**. Para procesar un mes anterior, selecciona su fecha de corte.")
    st.stop()

ref = date.today() - timedelta(days=1) if st.session_state.mode == "Mes actual (hasta ayer)" else st.session_state.fixed
st.caption(f"**Fecha de referencia:** {ref:%d/%m/%Y}") #· **Salida:** {st.session_state.output}")
metrics = st.columns(4, gap="small")
metric_boxes = [c.empty() for c in metrics]

espacio_izq, centro, espacio_der = st.columns([1, 2, 1])

with centro:

    # Botón centrado
    col_izq, col_boton, col_der = st.columns([1, 2, 1])

   # Variable para controlar la ejecución
if "proceso_ejecutando" not in st.session_state:
    st.session_state.proceso_ejecutando = False

with col_boton:
    run = st.button(
        "⏳ Procesando..." if st.session_state.proceso_ejecutando else "▶ Iniciar proceso",
        type="primary",
        use_container_width=True,
        disabled=st.session_state.proceso_ejecutando
    )

    # Mensaje de estado
    status = st.empty()

    # Barra de progreso global
    progress_box = st.empty()

left, right = st.columns([1, 1.15], gap="medium")
with left:
    st.markdown("**Control de avance**")
    step_boxes = [st.empty() for _ in STAGES]
with right:
    st.markdown("**Registro de actividad**")
    log_box = st.empty()
    result_box = st.empty()


def paint_metrics(state="—", files="—", records="—", seconds=0):
    for box, label, value in zip(metric_boxes,
                                  ["Estado", "Archivos procesados", "Registros consolidados", "Tiempo transcurrido"],
                                  [state, files, records, f"{int(seconds//60):02d}:{int(seconds%60):02d}"]):
        box.metric(label, value)


def paint_steps(active=-1, completed=0, error=False, read_percent=0):
    for i, box in enumerate(step_boxes):
        box.markdown(step_markup(i, active, completed, error, read_percent), unsafe_allow_html=True)


def paint_log(lines):
    log_box.markdown('<div class="log">' + html.escape("\n".join(lines[-35:])) + '</div>', unsafe_allow_html=True)

paint_metrics()
paint_steps()
paint_log(["Esperando inicio del proceso..."])
#progress_box.progress(0, text="Progreso global · 0%")

progress_box.markdown(
    """
    <div style="text-align:center; font-size:14px;">
        Progreso global · 0%
    </div>
    """,
    unsafe_allow_html=True
)

status.markdown(
    """
    <div style="
        text-align: center;
        color: #0058CB;
        font-size: 14px;
        padding: 10px 0;
    ">
        Listo para ejecutar.
    </div>
    """,
    unsafe_allow_html=True
)

if run:
    st.session_state.proceso_ejecutando = True
    script = Path(st.session_state.script).expanduser()
    if not script.is_file():
        status.error(f"No existe el archivo: {script}")
        st.stop()
    if script.resolve() == Path(__file__).resolve():
        status.error("Selecciona el ETL original, no la interfaz.")
        st.stop()
    try:
        # utf-8-sig admite scripts guardados con BOM desde Windows.
        content = script.read_text(encoding="utf-8-sig")
        patched = config_script(content, st.session_state.origin, st.session_state.output, ref)
    except (OSError, UnicodeError, ValueError) as exc:
        status.error(f"No se pudo preparar el ETL: {exc}")
        st.stop()
    start = time.monotonic()
    active, completed, read_percent = -1, 0, 0
    files, records, output = "—", "—", ""
    lines = []
    #status.info("Ejecutando. Mantén abierta esta pestaña.")
    status.markdown(
        """
        <div style="
        text-align: center;
        color: #0058CB;
        font-size: 14px;
        padding: 10px 0;
        ">
        Ejecutando. Mantén abierta esta pestaña.
        </div>
        """,
        unsafe_allow_html=True
    )
    
    try:
        with tempfile.TemporaryDirectory(prefix="etl_asientos_") as folder:
            temp_script = Path(folder) / script.name
            temp_script.write_text(patched, encoding="utf-8")
            env = os.environ.copy()
            env["PYTHONIOENCODING"] = "utf-8"
            env["PYTHONUTF8"] = "1"
            proc = subprocess.Popen([sys.executable, "-u", str(temp_script)], cwd=str(script.parent), env=env,
                                    stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                    text=True, encoding="utf-8", errors="replace", bufsize=1)
            for raw in proc.stdout:
                line = raw.rstrip()
                lines.append(line)
                m = re.search(r"\[(\d)/5\]", line)
                if m:
                    active = int(m.group(1)) - 1
                    completed = active
                    read_percent = 0
                m = re.search(r"\((\d+)/(\d+)\) Leyendo", line)
                if m and int(m.group(2)):
                    read_percent = round(100 * int(m.group(1)) / int(m.group(2)))
                m = re.search(r"Archivos procesados\s*:\s*(\d+)", line)
                if m:
                    files = m.group(1)
                m = re.search(r"Total registros en \.xlsx\s*:\s*([\d,]+)", line)
                if m:
                    records = m.group(1)
                m = re.search(r"XLS generado:\s*(.+\.xlsx)", line, re.I)
                if m:
                    output = m.group(1).strip()
                pct = min(99, max(0, int((completed + (read_percent / 100 if active == 2 else 0.1 if active >= 0 else 0)) / 5 * 100)))
                progress_box.progress(pct, text=f"Progreso global · {pct}%")
                paint_metrics("Procesando", files, records, time.monotonic() - start)
                paint_steps(active, completed, read_percent=read_percent)
                paint_log(lines)
            code = proc.wait()
        elapsed = time.monotonic() - start
        if code == 0:
            paint_metrics("Completado", files, records, elapsed)
            paint_steps(4, 5)
            progress_box.progress(100, text="Progreso global · 100%")


            mensaje_archivo = (
            f" | Archivo generado: {output}"
            if output else ""
            ) 

            status.markdown(
                f"""
                <div style="
                    text-align: center;
                    color: #166534;
                    font-size: 14px;
                    padding: 10px 0;
                    overflow-wrap: anywhere;
                ">
                     ✓ Proceso finalizado correctamente.{mensaje_archivo}
                </div>
                """,
                unsafe_allow_html=True
            ) 
           
        #if output:
        #        result_box.success(f"Archivo generado: {output}")
       
        else:
            paint_metrics("Error", files, records, elapsed)
            paint_steps(max(active, 0), completed, error=True, read_percent=read_percent)
            status.error(f"Proceso terminado con error (código {code}). Revisa el registro.")

    except OSError as exc:
        status.error(f"No fue posible iniciar el ETL: {exc}")
