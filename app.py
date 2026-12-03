from flask import Flask, render_template, request, jsonify
import os
import glob
import shutil
import zipfile
import threading
from werkzeug.utils import secure_filename
from scripts.motor_correccion_csv import (
    procesar_multiples_archivos,
    generar_consolidado_log_errores,
    obtener_hallazgos_validacion,
    DIR_FUENTE,
    DIR_CORREGIDO,
    DIR_LOGS
)

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = DIR_FUENTE
app.config['MAX_CONTENT_LENGTH'] = 200 * 1024 * 1024  # 200MB max

# Asegurar que existan los directorios
os.makedirs(DIR_FUENTE, exist_ok=True)
os.makedirs(DIR_CORREGIDO, exist_ok=True)
os.makedirs(DIR_LOGS, exist_ok=True)

def limpiar_fuente():
    """Elimina los archivos actuales en la carpeta fuente para evitar mezclar procesos"""
    archivos = glob.glob(os.path.join(DIR_FUENTE, '*'))
    for f in archivos:
        try:
            os.remove(f)
        except:
            pass

def extraer_facturas_zip(flujo):
    """
    Extrae a la carpeta fuente los .csv y .json de un .zip (incluidos los que
    vengan en subcarpetas) y devuelve sus nombres. Ignora cualquier otro tipo
    de archivo. Cada nombre se reduce a su nombre base saneado, así que una
    entrada del zip nunca puede escribir fuera de la carpeta fuente.
    """
    extraidos = []
    with zipfile.ZipFile(flujo) as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            nombre = secure_filename(os.path.basename(info.filename))
            if not nombre.lower().endswith(('.csv', '.json')):
                continue
            with zf.open(info) as origen, open(os.path.join(app.config['UPLOAD_FOLDER'], nombre), 'wb') as destino:
                shutil.copyfileobj(origen, destino)
            extraidos.append(nombre)
    return extraidos


@app.route('/')
def index():
    return render_template('index.html')

PROGRESS = {'current': 0, 'total': 0, 'message': 'Esperando...'}

# ---------------------------------------------------------------------------
# Consolidado de auditoría en segundo plano
# ---------------------------------------------------------------------------
# Armar el consolidado es lo más lento de cada lote (relee y reescribe los
# logs del mes). En vez de dejar la petición esperándolo, se encola y un hilo
# lo genera mientras la app sigue atendiendo. Si llega otro lote mientras se
# genera, sus periodos se agregan a la cola y se reconstruyen al terminar, así
# que un log que se estuviera escribiendo a mitad de lectura nunca queda fuera.
CONSOLIDADO = {'estado': 'inactivo', 'periodos': [], 'error': None}
_consolidado_lock = threading.Lock()
_consolidado_pendientes = set()
_consolidado_activo = False


def solicitar_consolidado(periodos):
    global _consolidado_activo
    if not periodos:
        return
    with _consolidado_lock:
        _consolidado_pendientes.update(periodos)
        CONSOLIDADO.update(estado='generando', error=None, periodos=sorted(_consolidado_pendientes))
        if _consolidado_activo:
            return
        _consolidado_activo = True
    threading.Thread(target=_trabajador_consolidado, daemon=True, name='consolidado').start()


def _trabajador_consolidado():
    global _consolidado_activo
    hechos, error = set(), None
    while True:
        with _consolidado_lock:
            if not _consolidado_pendientes:
                _consolidado_activo = False
                CONSOLIDADO.update(estado='error' if error else 'listo', periodos=sorted(hechos), error=error)
                return
            lote = set(_consolidado_pendientes)
            _consolidado_pendientes.clear()
            CONSOLIDADO.update(estado='generando', periodos=sorted(lote | hechos))
        try:
            generar_consolidado_log_errores(periodos=lote)
            hechos |= lote
        except Exception as e:  # el reporte es secundario: nunca debe tumbar el servidor
            error = str(e)
            print(f"[!] No se pudo generar el consolidado de auditoría: {e}")


@app.route('/api/consolidado', methods=['GET'])
def get_consolidado():
    return jsonify(CONSOLIDADO)


@app.route('/api/progress', methods=['GET'])
def get_progress():
    return jsonify(PROGRESS)

@app.route('/api/procesar', methods=['POST'])
def procesar():
    if 'files[]' not in request.files:
        return jsonify({'error': 'No se encontraron archivos'}), 400

    archivos = request.files.getlist('files[]')
    if not archivos or all(file.filename == '' for file in archivos):
        return jsonify({'error': 'No se seleccionaron archivos'}), 400

    corregir_fechas = request.form.get('corregir_fechas', 'true') == 'true'
    autodetectar = request.form.get('autodetectar') == 'true'
    mes = request.form.get('mes')
    anio = request.form.get('anio')

    # Si la corrección de fechas está deshabilitada, mes y año son irrelevantes
    if not corregir_fechas:
        mes = None
        anio = None
    # Validar que si no es autodetectar, vengan mes y año
    elif not autodetectar:
        if not mes or not anio:
            return jsonify({'error': 'Si desactiva la autodetección, debe proveer mes y año'}), 400
        try:
            mes = int(mes)
            anio = int(anio)
        except ValueError:
            return jsonify({'error': 'Mes o Año inválidos'}), 400
    else:
        mes = None
        anio = None

    # Limpiar carpeta fuente
    limpiar_fuente()

    nombres_archivos = []
    # Guardar los nuevos archivos (los .zip se descomprimen aquí mismo)
    for file in archivos:
        if file and file.filename:
            if file.filename.lower().endswith('.zip'):
                try:
                    nombres_archivos.extend(extraer_facturas_zip(file.stream))
                except zipfile.BadZipFile:
                    return jsonify({'error': f'{file.filename} no es un .zip válido o está dañado.'}), 400
                continue
            filename = secure_filename(file.filename)
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            file.save(file_path)
            nombres_archivos.append(filename)

    if not nombres_archivos:
        return jsonify({'error': 'Los archivos cargados no contienen ningún CSV o JSON para procesar.'}), 400

    # Estado global de progreso
    global PROGRESS
    PROGRESS = {'current': 0, 'total': 0, 'message': 'Iniciando procesamiento...'}

    def update_progress(current, total, message):
        PROGRESS['current'] = current
        PROGRESS['total'] = total
        PROGRESS['message'] = f"Procesando {message}..." if current < total else message

    # Llamar al motor de procesamiento
    try:
        periodos = procesar_multiples_archivos(
            carpeta_fuente=DIR_FUENTE,
            anio_objetivo=anio,
            mes_objetivo=mes,
            buscar_en_descargas=False,
            progress_callback=update_progress,
            corregir_fechas=corregir_fechas,
            generar_consolidado=False
        )
        solicitar_consolidado(periodos)
        return jsonify({
            'success': True,
            'message': f'Se procesaron {len(nombres_archivos)} archivo(s) correctamente.',
            'archivos': nombres_archivos,
            'validaciones': obtener_hallazgos_validacion(),
            'consolidado': dict(CONSOLIDADO),
            'rutas': {
                'corregidos': DIR_CORREGIDO,
                'logs': DIR_LOGS
            }
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    # use_reloader=False: el recargador vigila todos los módulos importados
    # (incluida la librería estándar) y reiniciaba el servidor a mitad de un
    # procesamiento largo, matando la petición en curso.
    app.run(debug=True, port=5000, use_reloader=False)
