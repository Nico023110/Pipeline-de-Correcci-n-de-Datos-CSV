from flask import Flask, render_template, request, jsonify
import os
import glob
from werkzeug.utils import secure_filename
from scripts.motor_correccion_csv import procesar_multiples_archivos, DIR_FUENTE, DIR_CORREGIDO, DIR_LOGS

app = Flask(__name__)
app.config['UPLOAD_FOLDER'] = DIR_FUENTE
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max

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

@app.route('/')
def index():
    return render_template('index.html')

PROGRESS = {'current': 0, 'total': 0, 'message': 'Esperando...'}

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

    autodetectar = request.form.get('autodetectar') == 'true'
    mes = request.form.get('mes')
    anio = request.form.get('anio')

    # Validar que si no es autodetectar, vengan mes y año
    if not autodetectar:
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
    # Guardar los nuevos archivos
    for file in archivos:
        if file and file.filename:
            filename = secure_filename(file.filename)
            file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
            file.save(file_path)
            nombres_archivos.append(filename)
    
    # Estado global de progreso
    global PROGRESS
    PROGRESS = {'current': 0, 'total': 0, 'message': 'Iniciando procesamiento...'}

    def update_progress(current, total, message):
        PROGRESS['current'] = current
        PROGRESS['total'] = total
        PROGRESS['message'] = f"Procesando {message}..." if current < total else message

    # Llamar al motor de procesamiento
    try:
        procesar_multiples_archivos(
            carpeta_fuente=DIR_FUENTE,
            anio_objetivo=anio,
            mes_objetivo=mes,
            buscar_en_descargas=False,
            progress_callback=update_progress
        )
        return jsonify({
            'success': True,
            'message': f'Se procesaron {len(nombres_archivos)} archivo(s) correctamente.',
            'archivos': nombres_archivos,
            'rutas': {
                'corregidos': DIR_CORREGIDO,
                'logs': DIR_LOGS
            }
        })
    except Exception as e:
        return jsonify({'error': str(e)}), 500

if __name__ == '__main__':
    app.run(debug=True, port=5000)
