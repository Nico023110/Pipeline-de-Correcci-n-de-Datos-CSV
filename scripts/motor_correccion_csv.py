# -*- coding: utf-8 -*-
"""
Motor de Corrección Múltiple de RIPS / Facturación (CSV y JSON)
Adaptado para procesamiento en lote con rutas dinámicas y CLI.

@author: analisisdedatos
"""

import os
import re
import json
import copy
import shutil
import calendar
import argparse
import pandas as pd
import numpy as np
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import xlsxwriter
from xlsxwriter.exceptions import FileCreateError

# ------------------------------------------------------------------------
# RUTAS BASE DEL PROYECTO
# ------------------------------------------------------------------------
DIR_SCRIPTS = os.path.dirname(os.path.abspath(__file__))
DIR_PROYECTO = os.path.dirname(DIR_SCRIPTS)
DIR_FUENTE = os.path.join(DIR_PROYECTO, 'fuente')
DIR_DATA = os.path.join(DIR_PROYECTO, 'data')
DIR_CORREGIDO = os.path.join(DIR_PROYECTO, 'factura_corregida')
DIR_LOGS = os.path.join(DIR_PROYECTO, 'log_errores')
DIR_DESCARGAS = os.path.join(os.path.expanduser('~'), 'Downloads')

# ------------------------------------------------------------------------
# LOG DE CORRECCIONES
# ------------------------------------------------------------------------
log_correcciones = []

# Hallazgos de validación: casos que el motor NO puede corregir solo y que
# deben revisarse a mano antes de radicar la factura.
hallazgos_validacion = []


def obtener_hallazgos_validacion():
    """Devuelve una copia de los hallazgos de validación acumulados."""
    return list(hallazgos_validacion)


def limpiar_hallazgos_validacion():
    hallazgos_validacion.clear()


# Periodos cuyo log se escribió en la corrida actual: solo esos consolidados
# se regeneran al final del lote, en vez de reconstruir todos los meses.
periodos_actualizados = set()

MAPEO_DESCRIPCION_ERRORES = {
    'corregir_causa_motivo_40': 'Corrección a causa motivo 40 por finalidad 11 y causa 38',
    'corregir_codtecnologia_sin_ceros': 'Eliminación de ceros a la izquierda en código de tecnología',
    'corregir_ium_por_cum': 'Homologación de código IUM a CUM',
    'reubicar_fechas_mes_objetivo': 'Ajuste de fecha por fuera de periodo',
    'eliminar_registros_fuera_de_anio': 'Registro eliminado por pertenecer a un año distinto al objetivo',
    'corregir_finalidad_por_concepto_recaudo': 'Finalidad cambiada a 15 por concepto de recaudo 02 (finalidad 11 o 23)',
    'corregir_finalidades_por_diagnostico': 'Corrección de finalidad 11 basada en diagnóstico',
    'finalidad25_causa42': 'Corrección a causa 42 por finalidad 25',
    'corregir_sexo_finalidad_23': 'Corrección de sexo a Femenino por finalidad 23',
    'corregir_sexo_dx_z124': 'Corrección de sexo a Femenino por diagnóstico Z124',
    'corregir_pais_origen': 'Asignación de país de origen por defecto (Colombia): origen y residencia vacíos',
    'corregir_pais_origen_residencia': 'País de origen vacío: se toma el país de residencia',
    'corregir_condicion_destino_egreso': 'Asignación de condición de destino a egreso por defecto (01)',
    'corregir_diagnosticos_duplicados': 'Eliminación de diagnósticos relacionados duplicados',
    'corregir_num_consultas_prenatal': 'Conversión a formato numérico de consultas prenatales',
    'corregir_codcompilacion': 'Asignación de null a codCompilacion cuando no hay datos',
    'corregir_numautorizacion_vacio': 'Asignación de null a numAutorizacion siempre (traiga o no un valor)',
    'corregir_formafarmaceutica_vacia': 'Asignación de null a formaFarmaceutica cuando viene vacío',
    'corregir_codcomplicacion_vacio': 'Asignación de null a codComplicacion cuando viene vacío',
    'corregir_campos_cie11_vacios': 'Asignación de null a campos CIE11 cuando no hay datos',
    'corregir_finalidad_menor_10': 'Corrección de finalidad menor a 10 (11 para consultas, 15 para procedimientos)',
    'corregir_coddiagnosticocausamuerte': 'Asignación de null a codDiagnosticoCausaMuerte cuando no hay datos',
    'corregir_comas_medicamento': 'Reemplazo de comas por puntos en nombre o descripción de medicamento/tecnología',
    'validar_documentos_cn_sin_numero': 'VALIDACIÓN: tipo de documento CN con número de documento vacío',
    'validar_documentos_tipo_vacio': 'VALIDACIÓN: atención de recién nacido sin tipo de documento',
    'validar_documentos_as_formato': 'VALIDACIÓN: documento tipo AS que no empieza por 76 + 3 dígitos + letra'
}

def obtener_descripcion_error(funcion_str):
    if not isinstance(funcion_str, str):
        return funcion_str
    if funcion_str.startswith('CUPS_'):
        return f"Corrección de finalidad basada en CUPS"
    return MAPEO_DESCRIPCION_ERRORES.get(funcion_str, funcion_str)



def registrar_correccion(
    df,
    idx,
    funcion,
    columna,
    valor_anterior,
    valor_nuevo
):
    log_correcciones.append({
        'descripcion_error': obtener_descripcion_error(funcion),
        'tipoDocumentoIdentificacion': (
            df.at[idx, 'tipoDocumentoIdentificacion']
            if 'tipoDocumentoIdentificacion' in df.columns
            else ''
        ),
        'numDocumentoIdentificacion': (
            df.at[idx, 'numDocumentoIdentificacion']
            if 'numDocumentoIdentificacion' in df.columns
            else ''
        ),
        'tipoRegistro': (
            df.at[idx, 'tipoRegistro']
            if 'tipoRegistro' in df.columns
            else ''
        ),
        'fechaInicioAtencion': (
            df.at[idx, 'fechaInicioAtencion']
            if 'fechaInicioAtencion' in df.columns
            else ''
        ),
        'fechaSuministroTecnologia': (
            df.at[idx, 'fechaSuministroTecnologia']
            if 'fechaSuministroTecnologia' in df.columns
            else ''
        ),
        'fechaDispensAdmon': (
            df.at[idx, 'fechaDispensAdmon']
            if 'fechaDispensAdmon' in df.columns
            else ''
        ),
        'columna': columna,
        'valor_anterior': valor_anterior,
        'valor_nuevo': valor_nuevo
    })


_CAMPOS_CONTEXTO_LOG = (
    'tipoDocumentoIdentificacion',
    'numDocumentoIdentificacion',
    'tipoRegistro',
    'fechaInicioAtencion',
    'fechaSuministroTecnologia',
    'fechaDispensAdmon',
)


PREFIJO_ASIGNACION_NULL = 'Asignación de null a'
_MARCADORES_VACIO = {'', '.null.', 'nan', 'none', '(vacío)'}
COLUMNAS_LOG = [
    'descripcion_error', 'tipoDocumentoIdentificacion', 'numDocumentoIdentificacion', 'tipoRegistro',
    'fechaInicioAtencion', 'fechaSuministroTecnologia', 'fechaDispensAdmon',
    'columna', 'valor_anterior', 'valor_nuevo', 'cantidad',
]


def _valor_vacio(serie):
    """True donde el valor está vacío, nulo o es un marcador de nulo."""
    return serie.isna() | serie.astype(str).str.strip().str.lower().isin(_MARCADORES_VACIO)


def _fila_resumen(descripcion, tipo_registro, columna, valor_nuevo, cantidad):
    """Fila de log que representa `cantidad` celdas vacías pasadas a null."""
    return {
        'descripcion_error': descripcion,
        'tipoRegistro': tipo_registro,
        'columna': columna,
        'valor_anterior': '(vacío)',
        'valor_nuevo': valor_nuevo,
        'cantidad': cantidad,
    }


def compactar_log(df_log):
    """
    Deja el log en su forma compacta: las filas "Asignación de null a <campo>"
    cuyo valor anterior estaba vacío se reducen a una fila resumen con la
    cantidad (por tipo de registro y campo); todo lo demás queda fila por fila
    con cantidad = 1. Es idempotente, así que sirve igual para logs nuevos,
    ya compactados, y para logs viejos con una fila por celda.
    """
    df_log = df_log.copy()
    if 'cantidad' not in df_log.columns:
        df_log['cantidad'] = 1
    df_log['cantidad'] = df_log['cantidad'].fillna(1).astype(int)

    if df_log.empty or 'valor_anterior' not in df_log.columns:
        return df_log.reindex(columns=[c for c in COLUMNAS_LOG if c in df_log.columns]
                              + [c for c in df_log.columns if c not in COLUMNAS_LOG])

    es_masiva = (df_log['descripcion_error'].astype(str).str.startswith(PREFIJO_ASIGNACION_NULL)
                 & _valor_vacio(df_log['valor_anterior']))
    if es_masiva.any():
        resumen = (df_log[es_masiva]
                   .assign(valor_anterior='(vacío)', tipoRegistro=lambda d: d['tipoRegistro'].fillna(''))
                   .groupby(['descripcion_error', 'tipoRegistro', 'columna', 'valor_anterior', 'valor_nuevo'],
                            dropna=False, sort=False)['cantidad'].sum().reset_index())
        df_log = pd.concat([df_log[~es_masiva], resumen], ignore_index=True)

    orden = [c for c in COLUMNAS_LOG if c in df_log.columns] + [c for c in df_log.columns if c not in COLUMNAS_LOG]
    return df_log[orden]


def registrar_correcciones(df, indices, funcion, columna, valores_anteriores, valor_nuevo):
    """
    Versión en bloque de registrar_correccion: produce exactamente las mismas
    filas de log, pero leyendo el contexto de una sola vez en vez de hacer
    seis búsquedas df.at por cada fila corregida (en reglas que corrigen
    decenas de miles de celdas, esa diferencia es de minutos).
    """
    indices = list(indices)
    if not indices:
        return

    descripcion = obtener_descripcion_error(funcion)

    # Las reglas "vacío -> null" no cambian ningún dato: una fila por celda solo
    # repetiría "estaba vacío, quedó null" millones de veces (el 98 % del log y
    # lo que hacía pesar tanto los consolidados). Esas se registran como una
    # fila resumen con la cantidad, por tipo de registro; lo que sí traía un
    # valor (se pierde un dato) sigue registrándose fila por fila.
    if descripcion.startswith(PREFIJO_ASIGNACION_NULL):
        anteriores = pd.Series(list(valores_anteriores), index=indices)
        vacias = _valor_vacio(anteriores)
        if vacias.any():
            tipos = (df.loc[vacias[vacias].index, 'tipoRegistro'] if 'tipoRegistro' in df.columns
                     else pd.Series([''] * int(vacias.sum())))
            for tipo, cantidad in tipos.value_counts(dropna=False).items():
                log_correcciones.append(_fila_resumen(descripcion, tipo, columna, valor_nuevo, int(cantidad)))
            indices = list(vacias[~vacias].index)
            valores_anteriores = anteriores[~vacias].tolist()
            if not indices:
                return

    contexto = {
        campo: (df.loc[indices, campo].tolist() if campo in df.columns else [''] * len(indices))
        for campo in _CAMPOS_CONTEXTO_LOG
    }
    anteriores = list(valores_anteriores)

    for i in range(len(indices)):
        log_correcciones.append({
            'descripcion_error': descripcion,
            'tipoDocumentoIdentificacion': contexto['tipoDocumentoIdentificacion'][i],
            'numDocumentoIdentificacion': contexto['numDocumentoIdentificacion'][i],
            'tipoRegistro': contexto['tipoRegistro'][i],
            'fechaInicioAtencion': contexto['fechaInicioAtencion'][i],
            'fechaSuministroTecnologia': contexto['fechaSuministroTecnologia'][i],
            'fechaDispensAdmon': contexto['fechaDispensAdmon'][i],
            'columna': columna,
            'valor_anterior': anteriores[i],
            'valor_nuevo': valor_nuevo
        })


def _mascara_vacio_a_null(serie):
    """Celdas vacías o con marcador de nulo ('.null.', 'nan', 'none') que deben pasar a 'null'."""
    # fillna antes de astype(str): en pandas 3 los nulos siguen siendo NaN tras
    # astype(str) y no coincidirían con '' (la versión celda por celda los veía
    # como 'None'/'nan' y sí los corregía).
    texto = serie.fillna('').astype(str).str.strip()
    return (texto == '') | texto.str.lower().isin(['.null.', 'nan', 'none'])


# ------------------------------------------------------------------------
# FUNCIONES DE CARGA Y DESESTRUCTURACIÓN (CSV / JSON)
# ------------------------------------------------------------------------

def detectar_separador(linea_encabezado):
    """Devuelve el delimitador real de un CSV RIPS a partir de su encabezado.

    Las EAPB entregan el mismo formato con ';', tabulacion o ',' segun el
    exportador que usen, por eso no se puede asumir punto y coma.
    """
    candidatos = [';', '	', ',']
    sep = max(candidatos, key=linea_encabezado.count)
    return sep if linea_encabezado.count(sep) > 0 else ';'


def cargar_archivo_csv(ruta):
    """Carga y parsea un archivo RIPS CSV detectando su delimitador."""
    if not os.path.exists(ruta):
        raise FileNotFoundError(f"No se encontró el archivo en la ruta: {ruta}")

    with open(ruta, encoding='utf-8', errors='ignore') as f:
        lineas = f.read().splitlines()

    if not lineas:
        raise ValueError(f"El archivo está vacío: {ruta}")

    separador = detectar_separador(lineas[0])

    df_raw = pd.DataFrame(lineas)
    df = df_raw[0].str.split(separador, expand=True)

    # Tomar la primera fila como nombres de columnas
    df.columns = df.iloc[0].astype(str).str.replace('"', '', regex=False)

    # Eliminar la fila de encabezados
    df = df.iloc[1:].reset_index(drop=True)

    # Quitar comillas de los datos
    df = df.replace(r'^"(.*)"$', r'\1', regex=True)

    return df


def cargar_json_rips(ruta):
    """
    Convierte un JSON RIPS en un DataFrame plano sin perder la
    estructura original para permitir la posterior reconstrucción.
    """
    with open(ruta, "r", encoding="utf-8-sig") as f:
        json_original = json.load(f)

    registros = []

    for i_usuario, usuario in enumerate(json_original.get("usuarios", [])):
        datos_usuario = usuario.copy()
        servicios = datos_usuario.pop("servicios", {})

        for tipo_servicio, lista_registros in servicios.items():
            if not isinstance(lista_registros, list):
                continue

            for i_registro, registro in enumerate(lista_registros):
                fila = {}

                # Datos generales factura
                fila["numDocumentoIdObligado"] = json_original.get("numDocumentoIdObligado")
                fila["numFactura"] = json_original.get("numFactura")
                fila["tipoNota"] = json_original.get("tipoNota")
                fila["numNota"] = json_original.get("numNota")

                # Datos usuario
                fila.update(datos_usuario)

                # Datos servicio
                fila.update(registro)

                # El registro de servicio trae su propio tipo/numero de documento
                # (el del profesional) y sobrescribe el del paciente, asi que el
                # documento del usuario se conserva aparte, igual que en el CSV.
                if "tipoDocumentoIdentificacion" in datos_usuario:
                    fila["Usuario_tipoDocumentoIdentificacion"] = datos_usuario["tipoDocumentoIdentificacion"]
                if "numDocumentoIdentificacion" in datos_usuario:
                    fila["Usuario_numDocumentoIdentificacion"] = datos_usuario["numDocumentoIdentificacion"]

                # Información para reconstrucción
                fila["_usuario"] = i_usuario
                fila["_tipoServicio"] = tipo_servicio
                fila["_registro"] = i_registro

                # Homologación con CSV para que las reglas funcionen correctamente
                if "tipoRegistro" not in fila:
                    fila["tipoRegistro"] = tipo_servicio

                registros.append(fila)

    df = pd.DataFrame(registros)
    return json_original, df


def reconstruir_json_rips(json_original, df, reindexar=False):
    """Reconstruye el JSON RIPS original aplicando los datos modificados del DataFrame."""
    nuevo_json = copy.deepcopy(json_original)

    for _, fila in df.iterrows():
        usuario = int(fila["_usuario"])
        tipo = fila["_tipoServicio"]
        registro = int(fila["_registro"])

        destino = nuevo_json["usuarios"][usuario]["servicios"][tipo][registro]

        for columna in df.columns:
            if columna.startswith("_"):
                continue

            if columna in [
                "numDocumentoIdObligado",
                "numFactura",
                "tipoNota",
                "numNota"
            ]:
                continue

            if columna in destino:
                valor_nuevo = fila[columna]
                valor_original = destino[columna]

                if pd.isna(valor_nuevo):
                    continue
                    
                if str(valor_nuevo).strip().lower() in ['.null.', 'null', 'nan', 'none']:
                    destino[columna] = None
                    continue

                # Solo para diagnósticos relacionados: si el valor es un string vacío, forzar a null
                if str(valor_nuevo).strip() == '' and 'codDiagnosticoRelacionado' in columna:
                    destino[columna] = None
                    continue

                if valor_original is not None:
                    try:
                        if isinstance(valor_original, int):
                            valor_nuevo = int(float(valor_nuevo))
                        elif isinstance(valor_original, float):
                            valor_nuevo = float(valor_nuevo)
                        elif isinstance(valor_original, str):
                            if isinstance(valor_nuevo, float) and valor_nuevo.is_integer():
                                valor_nuevo = str(int(valor_nuevo))
                            else:
                                valor_nuevo = str(valor_nuevo)
                    except (ValueError, TypeError):
                        pass
                else:
                    if isinstance(valor_nuevo, float) and valor_nuevo.is_integer():
                        valor_nuevo = int(valor_nuevo)
                        
                destino[columna] = valor_nuevo

    _escribir_campos_usuario(nuevo_json, df)

    return _filtrar_y_reindexar_usuarios(nuevo_json, df, reindexar=reindexar)


# Campos que pertenecen al paciente (nivel "usuarios" del JSON) y que las reglas
# pueden modificar. El bucle de reconstruir_json_rips solo escribe en el registro
# de servicio, así que estos se devuelven aparte al nodo del usuario.
CAMPOS_USUARIO_CORREGIBLES = ['codPaisOrigen']


def _escribir_campos_usuario(json_rips, df):
    """Devuelve al nodo del usuario los campos de paciente corregidos en el DataFrame."""
    if '_usuario' not in df.columns:
        return

    usuarios = json_rips.get('usuarios', [])
    for columna in CAMPOS_USUARIO_CORREGIBLES:
        if columna not in df.columns:
            continue

        con_dato = df.loc[~df[columna].map(_esta_vacio), ['_usuario', columna]]
        for i_usuario, valor in con_dato.groupby('_usuario')[columna].first().items():
            i_usuario = int(i_usuario)
            if 0 <= i_usuario < len(usuarios):
                usuarios[i_usuario][columna] = str(valor).strip()


def _filtrar_y_reindexar_usuarios(json_rips, df, reindexar=False):
    """
    Deja en el JSON únicamente los registros que siguen presentes en el DataFrame
    (los eliminados desaparecen), descarta a los pacientes que se quedaron sin
    servicios y, si se solicita, renumera los consecutivos de usuario y de servicio.
    """
    if 'usuarios' not in json_rips:
        return json_rips

    if not {'_usuario', '_tipoServicio', '_registro'}.issubset(df.columns):
        return json_rips

    conservados = {}
    for _, fila in df.iterrows():
        clave = (int(fila['_usuario']), str(fila['_tipoServicio']))
        conservados.setdefault(clave, set()).add(int(fila['_registro']))

    usuarios_finales = []
    registros_eliminados = 0

    for i_usuario, usuario in enumerate(json_rips['usuarios']):
        servicios = usuario.get('servicios', {}) or {}
        servicios_finales = {}

        for tipo, lista in servicios.items():
            if not isinstance(lista, list):
                servicios_finales[tipo] = lista
                continue

            indices = conservados.get((i_usuario, tipo), set())
            registros = [reg for i_reg, reg in enumerate(lista) if i_reg in indices]
            registros_eliminados += len(lista) - len(registros)

            if not registros:
                continue

            if reindexar:
                for consecutivo, registro in enumerate(registros, start=1):
                    if isinstance(registro, dict) and 'consecutivo' in registro:
                        registro['consecutivo'] = consecutivo

            servicios_finales[tipo] = registros

        if not servicios_finales:
            continue

        usuario['servicios'] = servicios_finales

        if reindexar and 'consecutivo' in usuario:
            usuario['consecutivo'] = len(usuarios_finales) + 1

        usuarios_finales.append(usuario)

    usuarios_eliminados = len(json_rips['usuarios']) - len(usuarios_finales)
    json_rips['usuarios'] = usuarios_finales

    if registros_eliminados or usuarios_eliminados:
        print(f'JSON reconstruido: {registros_eliminados} registro(s) y '
              f'{usuarios_eliminados} paciente(s) eliminados del archivo final.')

    return json_rips


# ------------------------------------------------------------------------
# REGLAS DE CORRECCIÓN
# ------------------------------------------------------------------------

def corregir_causa_motivo_40(df):
    """Cambia a causaMotivoAtencion 40 las atenciones de finalidad 11 y causa 38."""
    columnas_requeridas = [
        'tipoRegistro',
        'finalidadTecnologiaSalud',
        'causaMotivoAtencion'
    ]

    if not all(col in df.columns for col in columnas_requeridas):
        print('No existen todas las columnas requeridas para corregir_causa_motivo_40.')
        return df

    mascara = (
        (df['tipoRegistro'] == 'consultas') &
        (df['finalidadTecnologiaSalud'] == '11') &
        (df['causaMotivoAtencion'] == '38')
    )

    cantidad = mascara.sum()

    for idx in df.index[mascara]:
        registrar_correccion(
            df,
            idx,
            'corregir_causa_motivo_40',
            'causaMotivoAtencion',
            df.at[idx, 'causaMotivoAtencion'],
            '40'
        )
        df.at[idx, 'causaMotivoAtencion'] = '40'

    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_causa_motivo_40')
    print('-' * 70)
    print(f'Registros encontrados: {cantidad}')

    return df


def corregir_codtecnologia_sin_ceros(df):
    """Normaliza codTecnologiaSalud eliminando ceros no significativos a la izquierda."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_codtecnologia_sin_ceros')
    print('-' * 70)

    if 'codTecnologiaSalud' not in df.columns:
        print('No existe la columna codTecnologiaSalud')
        return df

    def limpiar_codigo(valor):
        if pd.isna(valor):
            return valor

        valor = str(valor)

        # Separar parte antes y después del guion si existe
        if '-' in valor:
            parte1, parte2 = valor.split('-', 1)
            parte1 = str(int(parte1)) if parte1.isdigit() else parte1
            parte2 = str(int(parte2)) if parte2.isdigit() else parte2
            return f"{parte1}-{parte2}"
        else:
            if valor.isdigit():
                return str(int(valor))

        return valor

    mascara = df['codTecnologiaSalud'].notna() & (df['codTecnologiaSalud'] != '')
    antes = df.loc[mascara, 'codTecnologiaSalud'].copy()

    df.loc[mascara, 'codTecnologiaSalud'] = df.loc[mascara, 'codTecnologiaSalud'].apply(limpiar_codigo)
    despues = df.loc[mascara, 'codTecnologiaSalud']

    for idx in despues.index:
        if antes.loc[idx] != despues.loc[idx]:
            registrar_correccion(
                df,
                idx,
                'corregir_codtecnologia_sin_ceros',
                'codTecnologiaSalud',
                antes.loc[idx],
                despues.loc[idx]
            )

    total_modificados = (antes != despues).sum()
    print(f'Registros corregidos: {total_modificados}')
    print('FINALIZADO: corregir_codtecnologia_sin_ceros')
    print('-' * 70)

    return df


def corregir_ium_por_cum(df, ruta_equivalencias=None):
    """Reemplaza IUM por CUM utilizando un Excel con columnas IUM y CUM."""
    columnas_requeridas = ['codTecnologiaSalud']
    if not all(col in df.columns for col in columnas_requeridas):
        print('No existen todas las columnas requeridas para corregir_ium_por_cum.')
        return df

    if ruta_equivalencias is None:
        ruta_equivalencias = os.path.join(DIR_DATA, 'equivalencias_ium_cum.xlsx')

    if not os.path.exists(ruta_equivalencias):
        print(f'No se encontró el archivo: {ruta_equivalencias}')
        return df

    equivalencias = pd.read_excel(ruta_equivalencias, dtype=str)
    columnas_excel = ['IUM', 'CUM']

    if not all(col in equivalencias.columns for col in columnas_excel):
        print('El Excel debe contener las columnas IUM y CUM.')
        return df

    equivalencias_ium_cum = dict(zip(equivalencias['IUM'], equivalencias['CUM']))
    mascara = df['codTecnologiaSalud'].isin(equivalencias_ium_cum.keys())
    cantidad = mascara.sum()

    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_ium_por_cum')
    print('-' * 70)
    print(f'Registros encontrados: {cantidad}')

    for idx in df.index[mascara]:
        valor_anterior = df.at[idx, 'codTecnologiaSalud']
        valor_nuevo = equivalencias_ium_cum.get(valor_anterior, valor_anterior)

        registrar_correccion(
            df,
            idx,
            'corregir_ium_por_cum',
            'codTecnologiaSalud',
            valor_anterior,
            valor_nuevo
        )

        df.at[idx, 'codTecnologiaSalud'] = valor_nuevo

    print(f'Registros modificados: {cantidad}')
    return df


_RE_FECHA_AAAA = r'^\s*\d{4}[-/]\d{1,2}[-/]\d{1,2}'


def parsear_fechas(serie):
    """
    Convierte una columna de fechas a datetime sin invertir día y mes.

    pd.to_datetime(col) deduce UN formato a partir del primer valor y se lo
    aplica a toda la columna: con fechas DD/MM/AAAA (el formato local) leía
    '04/10/2026' como 10 de abril en lugar de 4 de octubre, y los valores en
    otro formato quedaban como fecha vacía. Aquí cada valor se lee por
    separado: lo que empieza por el año es AAAA-MM-DD sin ambigüedad y lo
    demás se interpreta como DD/MM/AAAA (día primero). Conserva la hora.
    """
    texto = serie.astype('string').str.strip()
    resultado = pd.Series(pd.NaT, index=serie.index, dtype='datetime64[ns]')

    con_anio_primero = texto.str.match(_RE_FECHA_AAAA).fillna(False).astype(bool)
    if con_anio_primero.any():
        resultado[con_anio_primero] = pd.to_datetime(
            texto[con_anio_primero], errors='coerce', format='mixed', dayfirst=False)

    otras = ~con_anio_primero & texto.notna() & (texto != '')
    if otras.any():
        resultado[otras] = pd.to_datetime(texto[otras], errors='coerce', format='mixed', dayfirst=True)

    return resultado


# Fechas que definen el periodo de un registro de servicio.
# fechaNacimiento queda excluida a propósito (el año de nacimiento no define el periodo)
# y fechaEgreso también, porque reubicar_fechas_mes_objetivo la ajusta a partir del ingreso.
COLUMNAS_FECHA_PERIODO = [
    'fechaInicioAtencion',
    'fechaDispensAdmon',
    'fechaSuministroTecnologia'
]


def _serie_clave_usuario(df):
    """Devuelve una Serie que identifica al usuario (paciente) dueño de cada fila."""
    if '_usuario' in df.columns:
        return df['_usuario'].astype(str)

    if 'consecutivo_usuario' in df.columns:
        return df['consecutivo_usuario'].astype(str)

    columnas_doc = [
        col for col in (
            'Usuario_tipoDocumentoIdentificacion',
            'Usuario_numDocumentoIdentificacion',
            'tipoDocumentoIdentificacion',
            'numDocumentoIdentificacion'
        )
        if col in df.columns
    ]
    if columnas_doc:
        return df[columnas_doc].astype(str).agg('|'.join, axis=1)

    return pd.Series(df.index.astype(str), index=df.index)


# Una hoja de Excel admite 1.048.576 filas incluida la de encabezados.
LIMITE_FILAS_EXCEL = 1048575

# Documento tipo AS válido: '76' + 3 dígitos + 1 letra + resto (p. ej. 76109D000013).
PATRON_DOCUMENTO_AS = re.compile(r'^76\d{3}[A-Za-z]')

VALORES_VACIOS = {'', 'nan', 'none', 'null', '.null.', 'na', '<na>', 'nat'}


def _esta_vacio(valor):
    """Indica si un campo viene sin dato (vacío, nulo o con un marcador de nulo)."""
    if valor is None:
        return True
    try:
        if pd.isna(valor):
            return True
    except (TypeError, ValueError):
        pass
    return str(valor).strip().lower() in VALORES_VACIOS


# Pares de columnas de documento que pueden traer un CN (Certificado de Nacido Vivo).
# El CSV los separa por prefijo; en el JSON aplanado el par sin prefijo es el del
# propio registro de servicio (el recién nacido en recienNacidos, el profesional
# en los demás), por eso se etiqueta con el tipo de registro.
PREFIJOS_DOCUMENTO = [
    ('Usuario_', 'Paciente'),
    ('RecienNacido_', 'Recién nacido'),
    ('Profesional_', 'Profesional'),
    ('', None)
]


def validar_documentos_identificacion(df, nombre_archivo=''):
    """
    Valida (no corrige) documentos de identificación que no se pueden radicar:

    1. Tipo CN (Certificado de Nacido Vivo) con número vacío, venga en el
       paciente, en el recién nacido o en el propio registro de servicio.
    2. Atenciones de recién nacido sin tipo de documento.
    3. AS con formato inválido y MS con longitud distinta de 10 a 12 caracteres.

    Son casos que el motor no puede resolver solo -- el dato no se puede
    inventar -- así que se reportan textualmente para revisarlos a mano.
    """
    print('\n' + '-' * 70)
    print('VALIDACIÓN: documentos de identificación')
    print('-' * 70)

    if df.empty:
        print('No hay registros que validar.')
        return []

    claves = _serie_clave_usuario(df)
    columna_consecutivo = 'consecutivo_usuario' if 'consecutivo_usuario' in df.columns else None

    columna_tipo_registro = None
    for candidata in ('tipoRegistro', '_tipoServicio'):
        if candidata in df.columns:
            columna_tipo_registro = candidata
            break

    def consecutivo_usuario(idx):
        if columna_consecutivo:
            return str(df.at[idx, columna_consecutivo])
        if '_usuario' in df.columns:
            return str(int(df.at[idx, '_usuario']) + 1)
        return ''

    def construir_hallazgo(idx, prefijo, etiqueta, col_tipo, col_num, motivo, funcion_log):
        tipo_registro = str(df.at[idx, columna_tipo_registro]) if columna_tipo_registro else ''
        ubicacion = etiqueta or (f'Registro {tipo_registro}' if tipo_registro else 'Registro de servicio')

        def valor(col):
            bruto = df.at[idx, col]
            return '(vacío)' if _esta_vacio(bruto) else str(bruto).strip()

        hallazgo = {
            'archivo': nombre_archivo,
            'motivo': motivo,
            'ubicacion': ubicacion,
            'consecutivo_usuario': consecutivo_usuario(idx),
            'consecutivo_registro': (
                str(df.at[idx, 'consecutivo'])
                if 'consecutivo' in df.columns and prefijo == '' else ''
            ),
            'tipoRegistro': tipo_registro,
            'tipoDocumentoIdentificacion': valor(col_tipo),
            'numDocumentoIdentificacion': valor(col_num),
            'fechaNacimiento': (
                str(df.at[idx, f'{prefijo}fechaNacimiento'])
                if f'{prefijo}fechaNacimiento' in df.columns
                else (str(df.at[idx, 'fechaNacimiento']) if 'fechaNacimiento' in df.columns else '')
            ),
            'registros_afectados': (
                int((claves == claves.at[idx]).sum()) if prefijo == 'Usuario_' else 1
            )
        }

        registrar_correccion(
            df,
            idx,
            funcion_log,
            col_tipo if 'tipo de documento' in motivo else col_num,
            hallazgo['numDocumentoIdentificacion'],
            'PENDIENTE: REVISAR DOCUMENTO DE IDENTIFICACIÓN'
        )
        log_correcciones[-1]['tipoDocumentoIdentificacion'] = hallazgo['tipoDocumentoIdentificacion']
        log_correcciones[-1]['numDocumentoIdentificacion'] = hallazgo['numDocumentoIdentificacion']
        log_correcciones[-1]['consecutivo_usuario'] = hallazgo['consecutivo_usuario']
        log_correcciones[-1]['ubicacion_documento'] = hallazgo['ubicacion']

        return hallazgo

    hallazgos = []
    total_cn = 0
    total_as = 0
    vistos_paciente = set()
    vistos_paciente_as = set()

    # --- 1. Documentos CN sin número, en cualquiera de sus ubicaciones
    for prefijo, etiqueta in PREFIJOS_DOCUMENTO:
        col_tipo = f'{prefijo}tipoDocumentoIdentificacion'
        col_num = f'{prefijo}numDocumentoIdentificacion'

        if col_tipo not in df.columns or col_num not in df.columns:
            continue

        es_cn = df[col_tipo].astype(str).str.strip().str.upper() == 'CN'
        total_cn += int(es_cn.sum())

        for idx in df.index[es_cn & df[col_num].map(_esta_vacio)]:
            # El documento del paciente se repite en todas sus filas: un solo hallazgo
            if prefijo == 'Usuario_':
                clave = claves.at[idx]
                if clave in vistos_paciente:
                    continue
                vistos_paciente.add(clave)

            hallazgos.append(construir_hallazgo(
                idx,
                prefijo,
                etiqueta,
                col_tipo,
                col_num,
                'CN sin número de documento',
                'validar_documentos_cn_sin_numero'
            ))

    # --- 1b. Documentos tipo AS (adulto sin identificar) con formato inválido
    for prefijo, etiqueta in PREFIJOS_DOCUMENTO:
        col_tipo = f'{prefijo}tipoDocumentoIdentificacion'
        col_num = f'{prefijo}numDocumentoIdentificacion'

        if col_tipo not in df.columns or col_num not in df.columns:
            continue

        es_as = df[col_tipo].astype(str).str.strip().str.upper() == 'AS'
        total_as += int(es_as.sum())
        formato_ok = df[col_num].astype(str).str.strip().str.match(PATRON_DOCUMENTO_AS)

        for idx in df.index[es_as & ~formato_ok]:
            if prefijo == 'Usuario_':
                clave = claves.at[idx]
                if clave in vistos_paciente_as:
                    continue
                vistos_paciente_as.add(clave)

            hallazgos.append(construir_hallazgo(
                idx,
                prefijo,
                etiqueta,
                col_tipo,
                col_num,
                'AS con formato inválido (debe ser 76 + 3 dígitos + letra)',
                'validar_documentos_as_formato'
            ))

    # --- 1c. Documentos tipo MS (menor sin identificar): la BDUA exige 10 a 12 caracteres
    vistos_paciente_ms = set()
    for prefijo, etiqueta in PREFIJOS_DOCUMENTO:
        col_tipo = f'{prefijo}tipoDocumentoIdentificacion'
        col_num = f'{prefijo}numDocumentoIdentificacion'

        if col_tipo not in df.columns or col_num not in df.columns:
            continue

        es_ms = df[col_tipo].astype(str).str.strip().str.upper() == 'MS'
        largo = df[col_num].fillna('').astype(str).str.strip().str.len()
        largo_ok = (largo >= 10) & (largo <= 12)

        for idx in df.index[es_ms & ~largo_ok]:
            if prefijo == 'Usuario_':
                clave = claves.at[idx]
                if clave in vistos_paciente_ms:
                    continue
                vistos_paciente_ms.add(clave)

            hallazgos.append(construir_hallazgo(
                idx,
                prefijo,
                etiqueta,
                col_tipo,
                col_num,
                'MS con longitud inválida (debe tener entre 10 y 12 caracteres; si es extranjero suele ser PT)',
                'validar_documentos_ms_longitud'
            ))

    # --- 2. Atenciones de recién nacido sin tipo de documento
    total_rn = 0
    if columna_tipo_registro is not None:
        es_recien_nacido = df[columna_tipo_registro].astype(str).str.strip() == 'recienNacidos'
        total_rn = int(es_recien_nacido.sum())

        if 'RecienNacido_tipoDocumentoIdentificacion' in df.columns:
            prefijo_rn, etiqueta_rn = 'RecienNacido_', 'Recién nacido'
        elif 'tipoDocumentoIdentificacion' in df.columns:
            prefijo_rn, etiqueta_rn = '', 'Recién nacido'
        else:
            prefijo_rn = None

        if prefijo_rn is not None and total_rn:
            col_tipo = f'{prefijo_rn}tipoDocumentoIdentificacion'
            col_num = f'{prefijo_rn}numDocumentoIdentificacion'

            for idx in df.index[es_recien_nacido & df[col_tipo].map(_esta_vacio)]:
                hallazgos.append(construir_hallazgo(
                    idx,
                    prefijo_rn,
                    etiqueta_rn,
                    col_tipo,
                    col_num,
                    'Recién nacido sin tipo de documento',
                    'validar_documentos_tipo_vacio'
                ))
    else:
        print('[!] No se encontró la columna de tipo de registro: '
              'no se pudo revisar el tipo de documento de los recién nacidos.')

    if not hallazgos:
        print(f'Sin hallazgos: {total_cn} documento(s) CN con número, {total_as} documento(s) AS con formato '
              f'válido y {total_rn} atención(es) de recién nacido con tipo de documento.')
        return []

    hallazgos_validacion.extend(hallazgos)

    print(f'[!] {len(hallazgos)} documento(s) con problema:')
    for hallazgo in hallazgos:
        print(f"    - Usuario #{hallazgo['consecutivo_usuario']} | {hallazgo['ubicacion']}"
              + (f" #{hallazgo['consecutivo_registro']}" if hallazgo['consecutivo_registro'] else '')
              + f" | {hallazgo['motivo']}"
              f" | tipo: {hallazgo['tipoDocumentoIdentificacion']}"
              f" | número: {hallazgo['numDocumentoIdentificacion']}"
              f" | nacimiento: {hallazgo['fechaNacimiento']}")
    print('    Estos casos NO se corrigen automáticamente: requieren revisión manual.')

    return hallazgos


def eliminar_registros_fuera_de_anio(df, anio_objetivo):
    """
    Elimina los registros de servicio cuya fecha de periodo pertenece a un año
    distinto al objetivo. El paciente conserva sus servicios válidos y solo
    desaparece del archivo si se queda sin ningún registro.

    Devuelve (df_filtrado, cantidad_eliminada).
    """
    print('\n' + '-' * 70)
    print('FUNCIÓN: eliminar_registros_fuera_de_anio')
    print('-' * 70)

    columnas = [col for col in COLUMNAS_FECHA_PERIODO if col in df.columns]
    if not columnas or df.empty:
        print('No hay columnas de fecha de periodo para evaluar. No se elimina nada.')
        return df, 0

    fuera_de_anio = pd.Series(False, index=df.index)
    con_fecha = pd.Series(False, index=df.index)
    columna_motivo = {}

    for col in columnas:
        fechas = parsear_fechas(df[col])
        mascara = fechas.notna() & (fechas.dt.year != anio_objetivo)

        for idx in df.index[mascara & ~fuera_de_anio]:
            columna_motivo[idx] = col

        con_fecha = con_fecha | fechas.notna()
        fuera_de_anio = fuera_de_anio | mascara

    indices_eliminar = list(df.index[fuera_de_anio])

    if not indices_eliminar:
        print(f'Registros fuera del año {anio_objetivo}: 0 (no se eliminó nada)')
        return df, 0

    # Salvaguarda: si no sobreviviría ningún registro con fecha, el año objetivo está mal
    # (por ejemplo un mes/año escrito a mano que no corresponde a la factura).
    if len(indices_eliminar) == int(con_fecha.sum()):
        print(f'[!] ADVERTENCIA: los {len(indices_eliminar)} registros con fecha del archivo son de un año '
              f'distinto a {anio_objetivo}. No se elimina nada para no dejar la factura vacía; '
              'revisa el año objetivo.')
        return df, 0

    claves_antes = set(_serie_clave_usuario(df))

    for idx in indices_eliminar:
        col = columna_motivo[idx]
        registrar_correccion(
            df,
            idx,
            'eliminar_registros_fuera_de_anio',
            col,
            df.at[idx, col],
            'REGISTRO ELIMINADO'
        )

    df_filtrado = df.drop(index=indices_eliminar).reset_index(drop=True)
    claves_despues = set(_serie_clave_usuario(df_filtrado))
    usuarios_eliminados = len(claves_antes - claves_despues)

    print(f'Registros eliminados por año distinto a {anio_objetivo}: {len(indices_eliminar)}')
    print(f'Pacientes que quedaron sin servicios y se eliminan: {usuarios_eliminados}')
    print(f'Registros conservados: {len(df_filtrado)}')

    return df_filtrado, len(indices_eliminar)


def reindexar_consecutivos(df):
    """
    Renumera los consecutivos para que queden continuos después de eliminar registros:
    el consecutivo de usuario pasa a ser 1..N en orden de aparición y el consecutivo de
    cada servicio (consultas, procedimientos, medicamentos, etc.) vuelve a 1..n dentro
    de cada paciente.
    """
    print('\n' + '-' * 70)
    print('FUNCIÓN: reindexar_consecutivos')
    print('-' * 70)

    if df.empty:
        print('DataFrame vacío: no hay consecutivos que reindexar.')
        return df

    claves = _serie_clave_usuario(df)
    orden_usuarios = {clave: i + 1 for i, clave in enumerate(dict.fromkeys(claves))}

    if 'consecutivo_usuario' in df.columns:
        nuevos_usuarios = claves.map(orden_usuarios)
        if not pd.api.types.is_numeric_dtype(df['consecutivo_usuario']):
            nuevos_usuarios = nuevos_usuarios.astype(str)
        df['consecutivo_usuario'] = nuevos_usuarios
        print(f'Consecutivos de usuario reindexados: {len(orden_usuarios)} pacientes (1..{len(orden_usuarios)})')
    else:
        print(f'Pacientes detectados: {len(orden_usuarios)} '
              '(el consecutivo de usuario se reindexa al reconstruir el JSON)')

    columna_tipo = None
    for candidata in ('tipoRegistro', '_tipoServicio'):
        if candidata in df.columns:
            columna_tipo = candidata
            break

    if columna_tipo is None:
        print('No se encontró la columna de tipo de servicio: no se reindexan los consecutivos de servicio.')
        return df

    resumen = {}
    asignaciones = {}

    for (_, tipo), grupo in df.groupby([claves, df[columna_tipo]], sort=False):
        columna_consecutivo = f'consecutivo_{tipo}'
        if columna_consecutivo not in df.columns:
            if '_tipoServicio' in df.columns and 'consecutivo' in df.columns:
                columna_consecutivo = 'consecutivo'
            else:
                continue

        valores = asignaciones.setdefault(columna_consecutivo, {})
        for numero, idx in enumerate(grupo.index, start=1):
            valores[idx] = numero

        resumen[tipo] = resumen.get(tipo, 0) + len(grupo)

    # Se asigna columna por columna para respetar el tipo original (texto en CSV, entero en JSON)
    for columna_consecutivo, valores in asignaciones.items():
        serie = pd.Series(valores)
        if not pd.api.types.is_numeric_dtype(df[columna_consecutivo]):
            serie = serie.astype(str)
        df.loc[serie.index, columna_consecutivo] = serie.values

    for tipo, cantidad in resumen.items():
        print(f'Consecutivos reindexados en {tipo}: {cantidad} registros')

    return df


def reubicar_fechas_mes_objetivo(df, anio_objetivo, mes_objetivo):
    """Normaliza y reubica las fechas del archivo al año y mes objetivo especificado."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: reubicar_fechas_mes_objetivo')
    print('-' * 70)

    total_inicio_egreso = 0
    total_suministro = 0
    total_dispensacion = 0

    ultimo_dia_mes = calendar.monthrange(anio_objetivo, mes_objetivo)[1]

    if 'fechaInicioAtencion' in df.columns:
        inicio_original = parsear_fechas(df['fechaInicioAtencion'])
    else:
        inicio_original = pd.Series(pd.NaT, index=df.index)

    if 'fechaEgreso' in df.columns:
        egreso_original = parsear_fechas(df['fechaEgreso'])
    else:
        egreso_original = pd.Series(pd.NaT, index=df.index)

    mascara_hospitalizacion = inicio_original.notna() & egreso_original.notna()

    for idx in df.index[mascara_hospitalizacion]:
        fecha_inicio = inicio_original.loc[idx]
        fecha_egreso = egreso_original.loc[idx]

        diferencia_horas = (fecha_egreso - fecha_inicio).total_seconds() / 3600

        ya_en_mes_objetivo = (
            fecha_inicio.year == anio_objetivo and
            fecha_inicio.month == mes_objetivo and
            fecha_egreso.year == anio_objetivo and
            fecha_egreso.month == mes_objetivo
        )

        if ya_en_mes_objetivo and diferencia_horas < 8:
            nueva_fecha_egreso = fecha_inicio + pd.Timedelta(hours=8)

            registrar_correccion(
                df,
                idx,
                'reubicar_fechas_mes_objetivo',
                'fechaEgreso',
                df.at[idx, 'fechaEgreso'],
                nueva_fecha_egreso.strftime('%Y-%m-%d %H:%M')
            )

            df.at[idx, 'fechaEgreso'] = nueva_fecha_egreso.strftime('%Y-%m-%d %H:%M')
            total_inicio_egreso += 1
            continue

        if ya_en_mes_objetivo:
            continue

        duracion_dias = (fecha_egreso.date() - fecha_inicio.date()).days

        nueva_fecha_inicio = pd.Timestamp(
            year=anio_objetivo,
            month=mes_objetivo,
            day=1,
            hour=fecha_inicio.hour,
            minute=fecha_inicio.minute,
            second=fecha_inicio.second
        )

        if diferencia_horas < 8:
            nueva_fecha_egreso = nueva_fecha_inicio + pd.Timedelta(hours=8)
        else:
            dia_egreso = min(1 + max(duracion_dias, 0), ultimo_dia_mes)
            nueva_fecha_egreso = pd.Timestamp(
                year=anio_objetivo,
                month=mes_objetivo,
                day=dia_egreso,
                hour=fecha_egreso.hour,
                minute=fecha_egreso.minute,
                second=fecha_egreso.second
            )

        registrar_correccion(
            df,
            idx,
            'reubicar_fechas_mes_objetivo',
            'fechaInicioAtencion',
            df.at[idx, 'fechaInicioAtencion'],
            nueva_fecha_inicio.strftime('%Y-%m-%d %H:%M')
        )
        df.at[idx, 'fechaInicioAtencion'] = nueva_fecha_inicio.strftime('%Y-%m-%d %H:%M')

        registrar_correccion(
            df,
            idx,
            'reubicar_fechas_mes_objetivo',
            'fechaEgreso',
            df.at[idx, 'fechaEgreso'],
            nueva_fecha_egreso.strftime('%Y-%m-%d %H:%M')
        )
        df.at[idx, 'fechaEgreso'] = nueva_fecha_egreso.strftime('%Y-%m-%d %H:%M')
        total_inicio_egreso += 1

    print(f'Inicio/Egreso corregidos: {total_inicio_egreso}')

    # Fechas de atención sin egreso
    mascara_solo_inicio = inicio_original.notna() & egreso_original.isna()
    total_solo_inicio = 0

    for idx in df.index[mascara_solo_inicio]:
        fecha_inicio = inicio_original.loc[idx]
        ya_en_mes_objetivo = (
            fecha_inicio.year == anio_objetivo and
            fecha_inicio.month == mes_objetivo
        )

        if ya_en_mes_objetivo:
            continue

        nueva_fecha_inicio = pd.Timestamp(
            year=anio_objetivo,
            month=mes_objetivo,
            day=1,
            hour=fecha_inicio.hour,
            minute=fecha_inicio.minute,
            second=fecha_inicio.second
        )

        registrar_correccion(
            df,
            idx,
            'reubicar_fechas_mes_objetivo',
            'fechaInicioAtencion',
            df.at[idx, 'fechaInicioAtencion'],
            nueva_fecha_inicio.strftime('%Y-%m-%d %H:%M')
        )

        df.at[idx, 'fechaInicioAtencion'] = nueva_fecha_inicio.strftime('%Y-%m-%d %H:%M')
        total_solo_inicio += 1

    print(f'Solo fechaInicioAtencion corregidas: {total_solo_inicio}')

    # Fecha suministro tecnología
    if 'fechaSuministroTecnologia' in df.columns:
        fechas = parsear_fechas(df['fechaSuministroTecnologia'])
        mascara = fechas.notna()

        for idx in df.index[mascara]:
            fecha = fechas.loc[idx]
            if fecha.year == anio_objetivo and fecha.month == mes_objetivo:
                continue

            nueva_fecha = pd.Timestamp(
                year=anio_objetivo,
                month=mes_objetivo,
                day=1,
                hour=fecha.hour,
                minute=fecha.minute,
                second=fecha.second
            )

            registrar_correccion(
                df,
                idx,
                'reubicar_fechas_mes_objetivo',
                'fechaSuministroTecnologia',
                df.at[idx, 'fechaSuministroTecnologia'],
                nueva_fecha.strftime('%Y-%m-%d %H:%M')
            )
            df.at[idx, 'fechaSuministroTecnologia'] = nueva_fecha.strftime('%Y-%m-%d %H:%M')
            total_suministro += 1

    print(f'fechaSuministroTecnologia corregidas: {total_suministro}')

    # Fecha dispensación / administración
    if 'fechaDispensAdmon' in df.columns:
        fechas = parsear_fechas(df['fechaDispensAdmon'])
        mascara = fechas.notna()

        for idx in df.index[mascara]:
            fecha = fechas.loc[idx]
            if fecha.year == anio_objetivo and fecha.month == mes_objetivo:
                continue

            nueva_fecha = pd.Timestamp(
                year=anio_objetivo,
                month=mes_objetivo,
                day=1,
                hour=fecha.hour,
                minute=fecha.minute,
                second=fecha.second
            )

            registrar_correccion(
                df,
                idx,
                'reubicar_fechas_mes_objetivo',
                'fechaDispensAdmon',
                df.at[idx, 'fechaDispensAdmon'],
                nueva_fecha.strftime('%Y-%m-%d %H:%M')
            )
            df.at[idx, 'fechaDispensAdmon'] = nueva_fecha.strftime('%Y-%m-%d %H:%M')
            total_dispensacion += 1

    print(f'fechaDispensAdmon corregidas: {total_dispensacion}')
    print('-' * 70)

    return df


def corregir_finalidad_por_concepto_recaudo(df):
    """
    Si el concepto de recaudo es '02' y la finalidad es '11' o '23', la finalidad pasa a '15'.

    Se aplica sobre la finalidad tal como viene reportada, ANTES de las reglas por
    diagnóstico y de la regla de sexo por finalidad 23 (que, con la finalidad ya en 15,
    dejan de aplicar a estas atenciones).
    """
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_finalidad_por_concepto_recaudo')
    print('-' * 70)

    if not all(col in df.columns for col in ('conceptoRecaudo', 'finalidadTecnologiaSalud')):
        print('No existen las columnas conceptoRecaudo y finalidadTecnologiaSalud')
        return df

    concepto = df['conceptoRecaudo'].astype(str).str.strip()
    finalidad = df['finalidadTecnologiaSalud'].astype(str).str.strip()
    mascara = (concepto == '02') & finalidad.isin(['11', '23'])

    indices = df.index[mascara]
    registrar_correcciones(df, indices, 'corregir_finalidad_por_concepto_recaudo', 'finalidadTecnologiaSalud',
                           df.loc[indices, 'finalidadTecnologiaSalud'], '15')
    df.loc[mascara, 'finalidadTecnologiaSalud'] = '15'

    print(f'Concepto de recaudo 02 con finalidad 11 -> 15: {int((mascara & (finalidad == "11")).sum())}')
    print(f'Concepto de recaudo 02 con finalidad 23 -> 15: {int((mascara & (finalidad == "23")).sum())}')
    print('-' * 70)
    return df


def corregir_finalidades_por_diagnostico(df, ruta_equivalencias_cups=None):
    """Corrige finalidades para procedimientos con finalidad 11 según el diagnóstico principal (CIE10) y lista de equivalencias CUPS."""
    columnas_requeridas = [
        'tipoRegistro',
        'finalidadTecnologiaSalud',
        'codDiagnosticoPrincipal',
        'codProcedimiento'
    ]

    if not all(col in df.columns for col in columnas_requeridas):
        print('No existen todas las columnas requeridas para corregir_finalidades_por_diagnostico.')
        return df

    total_modificados = 0
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_finalidades_por_diagnostico')
    print('-' * 70)
    
    codDiagnosticoPrincipal_upper = df['codDiagnosticoPrincipal'].fillna('').astype(str).str.upper()

    # Z300 - Z309 -> Finalidad 19
    diagnosticos_z30 = [f'Z30{i}' for i in range(10)]
    mascara_z30 = (
        (df['tipoRegistro'] == 'procedimientos') &
        (df['finalidadTecnologiaSalud'] == '11') &
        (codDiagnosticoPrincipal_upper.isin(diagnosticos_z30))
    )
    cantidad_z30 = mascara_z30.sum()

    for idx in df.index[mascara_z30]:
        registrar_correccion(
            df,
            idx,
            'corregir_finalidades_por_diagnostico',
            'finalidadTecnologiaSalud',
            df.at[idx, 'finalidadTecnologiaSalud'],
            '19'
        )
    df.loc[mascara_z30, 'finalidadTecnologiaSalud'] = '19'
    total_modificados += cantidad_z30
    print(f'Z300-Z309 -> Finalidad 19: {cantidad_z30}')

    # Z310 - Z319 -> Finalidad 22
    diagnosticos_z31 = [f'Z31{i}' for i in range(10)]
    mascara_z31 = (
        (df['tipoRegistro'] == 'procedimientos') &
        (df['finalidadTecnologiaSalud'] == '11') &
        (codDiagnosticoPrincipal_upper.isin(diagnosticos_z31))
    )
    cantidad_z31 = mascara_z31.sum()

    for idx in df.index[mascara_z31]:
        registrar_correccion(
            df,
            idx,
            'corregir_finalidades_por_diagnostico',
            'finalidadTecnologiaSalud',
            df.at[idx, 'finalidadTecnologiaSalud'],
            '22'
        )
    df.loc[mascara_z31, 'finalidadTecnologiaSalud'] = '22'
    total_modificados += cantidad_z31
    print(f'Z310-Z319 -> Finalidad 22: {cantidad_z31}')

    # Z320 - Z369 -> Finalidad 23
    diagnosticos_z32_z36 = [f'Z{i}' for i in range(320, 370)]
    mascara_z32_z36 = (
        (df['tipoRegistro'] == 'procedimientos') &
        (df['finalidadTecnologiaSalud'] == '11') &
        (codDiagnosticoPrincipal_upper.isin(diagnosticos_z32_z36))
    )
    cantidad_z32_z36 = mascara_z32_z36.sum()

    for idx in df.index[mascara_z32_z36]:
        registrar_correccion(
            df,
            idx,
            'corregir_finalidades_por_diagnostico',
            'finalidadTecnologiaSalud',
            df.at[idx, 'finalidadTecnologiaSalud'],
            '23'
        )
    df.loc[mascara_z32_z36, 'finalidadTecnologiaSalud'] = '23'
    total_modificados += cantidad_z32_z36
    print(f'Z320-Z369 -> Finalidad 23: {cantidad_z32_z36}')

    # Procedimiento inicia en 990... -> Finalidad 40
    mascara_proc990 = (
        (df['tipoRegistro'] == 'procedimientos') &
        (df['finalidadTecnologiaSalud'] == '11') &
        (df['codProcedimiento'].fillna('').str.startswith('990'))
    )
    cantidad_proc990 = mascara_proc990.sum()

    for idx in df.index[mascara_proc990]:
        registrar_correccion(
            df,
            idx,
            'corregir_finalidades_por_diagnostico',
            'finalidadTecnologiaSalud',
            df.at[idx, 'finalidadTecnologiaSalud'],
            '40'
        )
    df.loc[mascara_proc990, 'finalidadTecnologiaSalud'] = '40'
    total_modificados += cantidad_proc990
    print(f'Procedimiento 990* -> Finalidad 40: {cantidad_proc990}')

    # Procedimiento inicia en 992... o 997... -> Finalidad 14
    mascara_proc992_997 = (
        (df['tipoRegistro'] == 'procedimientos') &
        (df['finalidadTecnologiaSalud'] == '11') &
        (df['codProcedimiento'].fillna('').str.startswith(('992', '997')))
    )
    cantidad_proc992_997 = mascara_proc992_997.sum()

    for idx in df.index[mascara_proc992_997]:
        registrar_correccion(
            df,
            idx,
            'corregir_finalidades_por_diagnostico',
            'finalidadTecnologiaSalud',
            df.at[idx, 'finalidadTecnologiaSalud'],
            '14'
        )
    df.loc[mascara_proc992_997, 'finalidadTecnologiaSalud'] = '14'
    total_modificados += cantidad_proc992_997
    print(f'Procedimiento 992* o 997* -> Finalidad 14: {cantidad_proc992_997}')

    # Procedimiento inicia en 90.... y diagnóstico inicia en Z... -> Finalidad 15
    mascara_proc90_z = (
        (df['tipoRegistro'] == 'procedimientos') &
        (df['finalidadTecnologiaSalud'] == '11') &
        (df['codProcedimiento'].fillna('').str.startswith('90')) &
        (codDiagnosticoPrincipal_upper.str.startswith('Z'))
    )
    cantidad_proc90_z = mascara_proc90_z.sum()

    for idx in df.index[mascara_proc90_z]:
        registrar_correccion(
            df,
            idx,
            'corregir_finalidades_por_diagnostico',
            'finalidadTecnologiaSalud',
            df.at[idx, 'finalidadTecnologiaSalud'],
            '15'
        )
    df.loc[mascara_proc90_z, 'finalidadTecnologiaSalud'] = '15'
    total_modificados += cantidad_proc90_z
    print(f'Procedimiento 90* + Diagnóstico Z* -> Finalidad 15: {cantidad_proc90_z}')

    # Procedimiento inicia en 90.... y diagnóstico NO inicia en Z -> Finalidad 12
    mascara_proc90_no_z = (
        (df['tipoRegistro'] == 'procedimientos') &
        (df['finalidadTecnologiaSalud'] == '11') &
        (df['codProcedimiento'].fillna('').str.startswith('90')) &
        (~codDiagnosticoPrincipal_upper.str.startswith('Z')) &
        (codDiagnosticoPrincipal_upper.ne(''))
    )
    cantidad_proc90_no_z = mascara_proc90_no_z.sum()

    for idx in df.index[mascara_proc90_no_z]:
        registrar_correccion(
            df,
            idx,
            'corregir_finalidades_por_diagnostico',
            'finalidadTecnologiaSalud',
            df.at[idx, 'finalidadTecnologiaSalud'],
            '12'
        )
    df.loc[mascara_proc90_no_z, 'finalidadTecnologiaSalud'] = '12'
    total_modificados += cantidad_proc90_no_z
    print(f'Procedimiento 90* + Diagnóstico NO Z* -> Finalidad 12: {cantidad_proc90_no_z}')

    # CUPS específicos -> Finalidades desde Excel
    if ruta_equivalencias_cups is None:
        ruta_equivalencias_cups = os.path.join(DIR_DATA, 'equivalencias_cups_finalidad.xlsx')

    if not os.path.exists(ruta_equivalencias_cups):
        print(f'No se encontró el archivo: {ruta_equivalencias_cups}')
    else:
        equivalencias = pd.read_excel(ruta_equivalencias_cups, dtype=str)
        columnas_excel = ['CUPS', 'FINALIDAD']

        if not all(col in equivalencias.columns for col in columnas_excel):
            print('El Excel debe contener las columnas CUPS y FINALIDAD.')
        else:
            equivalencias_cups = dict(
                zip(
                    equivalencias['CUPS'].astype(str).str.upper(),
                    equivalencias['FINALIDAD'].astype(str)
                )
            )
            codigos_proc = df['codProcedimiento'].fillna('').astype(str).str.upper()
            mascara_cups = (
                (df['tipoRegistro'] == 'procedimientos') &
                (df['finalidadTecnologiaSalud'] == '11') &
                (codigos_proc.isin(equivalencias_cups.keys()))
            )

            cantidad = mascara_cups.sum()
            print(f'CUPS encontrados: {cantidad}')

            for idx in df.index[mascara_cups]:
                cups = codigos_proc.loc[idx]
                finalidad = equivalencias_cups[cups]
                registrar_correccion(
                    df,
                    idx,
                    f'CUPS_{cups}',
                    'finalidadTecnologiaSalud',
                    df.at[idx, 'finalidadTecnologiaSalud'],
                    finalidad
                )
                df.at[idx, 'finalidadTecnologiaSalud'] = finalidad

            total_modificados += cantidad

    # Finalidad 25 -> Causa 42
    if 'causaMotivoAtencion' in df.columns:
        mascara_finalidad25 = (
            (df['finalidadTecnologiaSalud'] == '25') &
            (df['causaMotivoAtencion'] != '42')
        )
        cantidad_finalidad25 = mascara_finalidad25.sum()

        for idx in df.index[mascara_finalidad25]:
            registrar_correccion(
                df,
                idx,
                'finalidad25_causa42',
                'causaMotivoAtencion',
                df.at[idx, 'causaMotivoAtencion'],
                '42'
            )
        df.loc[mascara_finalidad25, 'causaMotivoAtencion'] = '42'
        total_modificados += cantidad_finalidad25
        print(f'Finalidad 25 -> Causa 42: {cantidad_finalidad25}')

    print('-' * 70)
    print(f'Total registros modificados: {total_modificados}')
    print('-' * 70)

    return df


def corregir_sexo_por_reglas(df):
    """Ajusta sexo a 'F' en finalidades 23 o diagnósticos específicos como Z124."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_sexo_por_reglas')
    print('-' * 70)

    columnas_requeridas = ['finalidadTecnologiaSalud', 'codSexo']
    if not all(col in df.columns for col in columnas_requeridas):
        print('No existen todas las columnas requeridas.')
        return df

    mascara = (
        (df['finalidadTecnologiaSalud'].fillna('') == '23') &
        (df['codSexo'].fillna('').astype(str).str.strip().str.upper() != 'F')
    )
    cantidad = mascara.sum()

    for idx in df.index[mascara]:
        registrar_correccion(
            df,
            idx,
            'corregir_sexo_finalidad_23',
            'codSexo',
            df.at[idx, 'codSexo'],
            'F'
        )
    df.loc[mascara, 'codSexo'] = 'F'
    print(f'Registros con finalidad 23 corregidos a sexo F: {cantidad}')

    # DX Z124 -> SEXO F
    if 'codDiagnosticoPrincipal' in df.columns:
        mascara_z124 = (
            (df['codDiagnosticoPrincipal'].fillna('').str.upper() == 'Z124') &
            (df['codSexo'].fillna('').astype(str).str.strip().str.upper() != 'F')
        )
        cantidad_z124 = mascara_z124.sum()

        for idx in df.index[mascara_z124]:
            registrar_correccion(
                df,
                idx,
                'corregir_sexo_dx_z124',
                'codSexo',
                df.at[idx, 'codSexo'],
                'F'
            )
        df.loc[mascara_z124, 'codSexo'] = 'F'
        print(f'DX Z124 corregidos a sexo F: {cantidad_z124}')

    print('-' * 70)
    return df


def corregir_pais_origen(df):
    """
    Completa codPaisOrigen cuando viene vacío:
      - con el mismo valor de codPaisResidencia, si este trae dato;
      - con '170' (Colombia), si los dos vienen vacíos.
    """
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_pais_origen')
    print('-' * 70)

    if 'codPaisOrigen' not in df.columns:
        df['codPaisOrigen'] = None

    origen_vacio = df['codPaisOrigen'].map(_esta_vacio)

    if 'codPaisResidencia' in df.columns:
        residencia = df['codPaisResidencia'].fillna('').astype(str).str.strip()
        residencia_con_dato = ~df['codPaisResidencia'].map(_esta_vacio)
    else:
        residencia = pd.Series('', index=df.index)
        residencia_con_dato = pd.Series(False, index=df.index)

    desde_residencia = origen_vacio & residencia_con_dato
    por_defecto = origen_vacio & ~residencia_con_dato

    for idx in df.index[desde_residencia]:
        registrar_correccion(df, idx, 'corregir_pais_origen_residencia', 'codPaisOrigen',
                             df.at[idx, 'codPaisOrigen'], residencia.at[idx])
    registrar_correcciones(df, df.index[por_defecto], 'corregir_pais_origen', 'codPaisOrigen',
                           df.loc[por_defecto, 'codPaisOrigen'].tolist(), '170')

    df['codPaisOrigen'] = df['codPaisOrigen'].astype(object)
    df.loc[desde_residencia, 'codPaisOrigen'] = residencia[desde_residencia]
    df.loc[por_defecto, 'codPaisOrigen'] = '170'

    print(f'Tomados del país de residencia: {int(desde_residencia.sum())}')
    print(f'Ambos vacíos -> 170 (Colombia): {int(por_defecto.sum())}')
    print('-' * 70)
    return df


def corregir_condicion_destino_egreso(df):
    """Establece condicionDestinoUsuarioEgreso a '01' si es diferente de '01' o no nula."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_condicion_destino_egreso')
    print('-' * 70)

    if 'condicionDestinoUsuarioEgreso' not in df.columns:
        print('No existe la columna condicionDestinoUsuarioEgreso')
        return df

    val = df['condicionDestinoUsuarioEgreso'].astype(str).str.strip()
    mascara = df['condicionDestinoUsuarioEgreso'].notna() & (val != '') & (val != '01')
    cantidad = mascara.sum()

    for idx in df.index[mascara]:
        registrar_correccion(
            df,
            idx,
            'corregir_condicion_destino_egreso',
            'condicionDestinoUsuarioEgreso',
            df.at[idx, 'condicionDestinoUsuarioEgreso'],
            '01'
        )

    df.loc[mascara, 'condicionDestinoUsuarioEgreso'] = '01'
    print(f'Registros corregidos: {cantidad}')
    print('-' * 70)
    return df


def corregir_diagnosticos_duplicados(df):
    """Reemplaza diagnósticos relacionados repetidos por .null."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_diagnosticos_duplicados')
    print('-' * 70)

    total_modificados = 0

    grupos_diagnosticos = [
        {
            'principal': 'codDiagnosticoPrincipal',
            'relacionadas': [col for col in df.columns if col.startswith('codDiagnosticoRelacionado') and 'E' not in col]
        },
        {
            'principal': 'codDiagnosticoPrincipalE',
            'relacionadas': [col for col in df.columns if col.startswith('codDiagnosticoRelacionadoE')]
        }
    ]

    for grupo in grupos_diagnosticos:
        col_principal = grupo['principal']
        cols_relacionadas = grupo['relacionadas']

        if col_principal not in df.columns or not cols_relacionadas:
            continue

        for idx in df.index:
            principal = str(df.at[idx, col_principal]).strip()
            if principal.lower() in ['', '.null.', 'nan', 'none', 'null']:
                continue

            diagnosticos_vistos = {principal}

            for columna in cols_relacionadas:
                valor = df.at[idx, columna]
                if pd.isna(valor):
                    continue

                valor = str(valor).strip()
                if valor.lower() in ['', '.null.', 'nan', 'none', 'null']:
                    continue

                if valor in diagnosticos_vistos:
                    registrar_correccion(
                        df,
                        idx,
                        'corregir_diagnosticos_duplicados',
                        columna,
                        valor,
                        'null'
                    )
                    df.at[idx, columna] = 'null'
                    total_modificados += 1
                else:
                    diagnosticos_vistos.add(valor)

    if total_modificados == 0:
        print('No se encontraron diagnósticos duplicados o no existen las columnas requeridas.')
    else:
        print(f'Diagnósticos relacionados corregidos: {total_modificados}')
        
    print('-' * 70)
    return df


def corregir_num_consultas_prenatal(df):
    """Convierte numConsultasCPrenatal a valor entero estándar."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_num_consultas_prenatal')
    print('-' * 70)

    if 'numConsultasCPrenatal' not in df.columns:
        print('No existe la columna numConsultasCPrenatal')
        return df

    total_modificados = 0

    for idx in df.index:
        valor_original = str(df.at[idx, 'numConsultasCPrenatal']).strip()
        if valor_original.lower() in ['', '.null.', 'nan', 'none', 'null']:
            continue

        try:
            valor_nuevo = str(int(float(valor_original)))
        except (ValueError, TypeError):
            continue

        if valor_original != valor_nuevo:
            registrar_correccion(
                df,
                idx,
                'corregir_num_consultas_prenatal',
                'numConsultasCPrenatal',
                valor_original,
                valor_nuevo
            )
            df.at[idx, 'numConsultasCPrenatal'] = valor_nuevo
            total_modificados += 1

    print(f'Registros corregidos: {total_modificados}')
    print('-' * 70)
    return df


def corregir_codcompilacion(df):
    """Establece codCompilacion a null cuando no hay datos."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_codcompilacion')
    print('-' * 70)

    if 'codCompilacion' not in df.columns:
        print('No existe la columna codCompilacion')
        return df

    mascara = _mascara_vacio_a_null(df['codCompilacion'])
    indices = df.index[mascara]
    registrar_correcciones(df, indices, 'corregir_codcompilacion', 'codCompilacion',
                           df.loc[indices, 'codCompilacion'], 'null')
    df.loc[mascara, 'codCompilacion'] = 'null'
    total_modificados = len(indices)

    print(f'Registros corregidos: {total_modificados}')
    print('-' * 70)
    return df


def corregir_numautorizacion_vacio(df):
    """
    Establece numAutorizacion a null en TODOS los registros, sin excepción
    -- traiga o no un valor, y sin importar cuál sea. La factura nunca debe
    llevar número de autorización en este campo.
    """
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_numautorizacion_vacio')
    print('-' * 70)

    if 'numAutorizacion' not in df.columns:
        print('No existe la columna numAutorizacion')
        return df

    valores = df['numAutorizacion'].astype(str).str.strip()

    # No se vuelve a tocar lo que ya quedó como 'null'. Ojo: al cargar, el
    # pipeline hace fillna(""), así que un null que venía del JSON llega aquí
    # como cadena vacía y se vuelve a registrar en el log al reprocesar un
    # archivo ya corregido (mismo comportamiento que corregir_codcompilacion).
    # El archivo de salida queda correcto en ambos casos.
    ya_null = df['numAutorizacion'].isna() | (valores.str.lower() == 'null')

    mascara = ~ya_null

    indices = df.index[mascara]
    registrar_correcciones(df, indices, 'corregir_numautorizacion_vacio', 'numAutorizacion', df.loc[indices, 'numAutorizacion'], 'null')

    df.loc[mascara, 'numAutorizacion'] = 'null'

    print(f'Registros corregidos: {int(mascara.sum())}')
    print('-' * 70)
    return df


def corregir_comas_medicamento(df):
    """Reemplaza comas por puntos en columnas relacionadas con nombre o descripción de medicamento o tecnología."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_comas_medicamento')
    print('-' * 70)

    columnas_med = [
        col for col in df.columns 
        if ('medicamento' in col.lower() or 'tecnologia' in col.lower()) 
        and ('nom' in col.lower() or 'desc' in col.lower())
    ]
    if not columnas_med:
        print('No existen columnas relacionadas con nombre/descripción de medicamento o tecnología')
        return df

    total_modificados = 0

    for col in columnas_med:
        mascara = df[col].astype(str).str.contains(',', na=False)
        
        for idx in df.index[mascara]:
            valor_original = str(df.at[idx, col])
            valor_nuevo = valor_original.replace(',', '.')
            
            registrar_correccion(
                df,
                idx,
                'corregir_comas_medicamento',
                col,
                valor_original,
                valor_nuevo
            )
            df.at[idx, col] = valor_nuevo
            total_modificados += 1

    print(f'Registros corregidos: {total_modificados}')
    print('-' * 70)
    return df


def corregir_formafarmaceutica_vacia(df):
    """Establece formaFarmaceutica a null cuando viene vacío.

    El campo solo existe en registros de medicamentos. Al aplanar el JSON
    completo (o en el CSV, que trae una sola tabla con todos los tipos de
    registro), esta columna aparece vacía también en filas de otros
    servicios (consultas, procedimientos, etc.) que nunca la tuvieron; la
    regla se restringe a 'medicamentos' para no marcarlas como corregidas.
    """
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_formafarmaceutica_vacia')
    print('-' * 70)

    if 'formaFarmaceutica' not in df.columns:
        print('No existe la columna formaFarmaceutica')
        return df

    columna_tipo_registro = None
    for candidata in ('tipoRegistro', '_tipoServicio'):
        if candidata in df.columns:
            columna_tipo_registro = candidata
            break

    if columna_tipo_registro is not None:
        es_medicamento = df[columna_tipo_registro].astype(str).str.strip() == 'medicamentos'
    else:
        es_medicamento = pd.Series(True, index=df.index)
        print('[!] No se encontró la columna de tipo de registro: '
              'se evalúa formaFarmaceutica en todas las filas.')

    ya_null = (
        df['formaFarmaceutica'].isna()
        | (df['formaFarmaceutica'].astype(str).str.strip().str.lower() == 'null')
    )
    mascara = es_medicamento & df['formaFarmaceutica'].map(_esta_vacio) & ~ya_null

    indices = df.index[mascara]
    registrar_correcciones(df, indices, 'corregir_formafarmaceutica_vacia', 'formaFarmaceutica', df.loc[indices, 'formaFarmaceutica'], 'null')

    df.loc[mascara, 'formaFarmaceutica'] = 'null'

    print(f'Registros corregidos: {int(mascara.sum())}')
    print('-' * 70)
    return df


def corregir_codcomplicacion_vacio(df):
    """Establece codComplicacion a null cuando viene vacío.

    El campo solo existe en registros de procedimientos y hospitalización.
    Igual que formaFarmaceutica, la columna aparece vacía también en filas
    de otros tipos de registro que nunca la tuvieron; la regla se restringe
    a esos dos tipos para no marcarlas como corregidas.
    """
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_codcomplicacion_vacio')
    print('-' * 70)

    if 'codComplicacion' not in df.columns:
        print('No existe la columna codComplicacion')
        return df

    columna_tipo_registro = None
    for candidata in ('tipoRegistro', '_tipoServicio'):
        if candidata in df.columns:
            columna_tipo_registro = candidata
            break

    if columna_tipo_registro is not None:
        aplica = df[columna_tipo_registro].astype(str).str.strip().isin(['procedimientos', 'hospitalizacion'])
    else:
        aplica = pd.Series(True, index=df.index)
        print('[!] No se encontró la columna de tipo de registro: '
              'se evalúa codComplicacion en todas las filas.')

    ya_null = (
        df['codComplicacion'].isna()
        | (df['codComplicacion'].astype(str).str.strip().str.lower() == 'null')
    )
    mascara = aplica & df['codComplicacion'].map(_esta_vacio) & ~ya_null

    indices = df.index[mascara]
    registrar_correcciones(df, indices, 'corregir_codcomplicacion_vacio', 'codComplicacion', df.loc[indices, 'codComplicacion'], 'null')

    df.loc[mascara, 'codComplicacion'] = 'null'

    print(f'Registros corregidos: {int(mascara.sum())}')
    print('-' * 70)
    return df


def corregir_coddiagnosticocausamuerte(df):
    """Establece codDiagnosticoCausaMuerte a null cuando no hay datos."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_coddiagnosticocausamuerte')
    print('-' * 70)

    if 'codDiagnosticoCausaMuerte' not in df.columns:
        print('No existe la columna codDiagnosticoCausaMuerte')
        return df

    mascara = _mascara_vacio_a_null(df['codDiagnosticoCausaMuerte'])
    indices = df.index[mascara]
    registrar_correcciones(df, indices, 'corregir_coddiagnosticocausamuerte', 'codDiagnosticoCausaMuerte',
                           df.loc[indices, 'codDiagnosticoCausaMuerte'], 'null')
    df.loc[mascara, 'codDiagnosticoCausaMuerte'] = 'null'
    total_modificados = len(indices)

    print(f'Registros corregidos: {total_modificados}')
    print('-' * 70)
    return df


def corregir_finalidad_menor_10(df):
    """Corrige finalidad menor a 10 a 11 para consultas y a 15 para procedimientos."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_finalidad_menor_10')
    print('-' * 70)

    columnas_requeridas = ['tipoRegistro', 'finalidadTecnologiaSalud']
    if not all(col in df.columns for col in columnas_requeridas):
        print('No existen todas las columnas requeridas para corregir_finalidad_menor_10.')
        return df

    finalidad_num = pd.to_numeric(df['finalidadTecnologiaSalud'], errors='coerce')
    mascara_menor_10 = (finalidad_num < 10) & finalidad_num.notna()

    mascara_consultas = mascara_menor_10 & (df['tipoRegistro'] == 'consultas')
    cantidad_consultas = mascara_consultas.sum()

    for idx in df.index[mascara_consultas]:
        registrar_correccion(
            df,
            idx,
            'corregir_finalidad_menor_10',
            'finalidadTecnologiaSalud',
            df.at[idx, 'finalidadTecnologiaSalud'],
            '11'
        )
    df.loc[mascara_consultas, 'finalidadTecnologiaSalud'] = '11'

    mascara_procedimientos = mascara_menor_10 & (df['tipoRegistro'] == 'procedimientos')
    cantidad_procedimientos = mascara_procedimientos.sum()

    for idx in df.index[mascara_procedimientos]:
        registrar_correccion(
            df,
            idx,
            'corregir_finalidad_menor_10',
            'finalidadTecnologiaSalud',
            df.at[idx, 'finalidadTecnologiaSalud'],
            '15'
        )
    df.loc[mascara_procedimientos, 'finalidadTecnologiaSalud'] = '15'

    print(f'Consultas corregidas a 11: {cantidad_consultas}')
    print(f'Procedimientos corregidos a 15: {cantidad_procedimientos}')
    print('-' * 70)
    return df


def corregir_campos_cie11_vacios(df):
    """Establece a null los campos que contienen CIE11 en su nombre cuando no tienen datos."""
    print('\n' + '-' * 70)
    print('FUNCIÓN: corregir_campos_cie11_vacios')
    print('-' * 70)

    columnas_cie11 = [col for col in df.columns if 'CIE11' in col]
    if not columnas_cie11:
        print('No existen columnas con CIE11 en el nombre')
        return df

    total_modificados = 0

    for col in columnas_cie11:
        mascara = _mascara_vacio_a_null(df[col])
        indices = df.index[mascara]
        registrar_correcciones(df, indices, 'corregir_campos_cie11_vacios', col, df.loc[indices, col], 'null')
        df.loc[mascara, col] = 'null'
        total_modificados += len(indices)

    print(f'Registros corregidos en campos CIE11: {total_modificados}')
    print('-' * 70)
    return df


# ------------------------------------------------------------------------
# EXPORTACIÓN DE RESULTADOS
# ------------------------------------------------------------------------

# ------------------------------------------------------------------------
# IDENTIDAD DE PERIODO Y DE FACTURA (para agrupar y no duplicar el consolidado)
# ------------------------------------------------------------------------

NOMBRES_MESES = [
    "Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
    "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"
]

# Nombre de log individual: LOG_ERRORES_<Periodo>__<factura_id>.xlsx (o .csv si es
# muy grande). El doble guion bajo separa el periodo (que ya trae uno propio,
# "Mes_Año") de la factura, y permite reconstruirlos al leer el directorio.
PATRON_LOG_PERIODO = re.compile(
    r'^log_errores_(?P<periodo>[^_]+_\d{4})__(?P<factura>.+)\.(xlsx|csv)$',
    re.IGNORECASE
)

_CARACTERES_INVALIDOS_ARCHIVO = re.compile(r'[\\/:*?"<>|]+')


def nombre_periodo(anio, mes):
    """Identificador de periodo usado en el nombre del log y del consolidado, p. ej. 'Febrero_2026'."""
    return f"{NOMBRES_MESES[mes - 1]}_{anio}"


def _sanear_para_nombre_archivo(texto):
    """Quita caracteres no válidos en un nombre de archivo de Windows."""
    texto = str(texto).strip()
    texto = _CARACTERES_INVALIDOS_ARCHIVO.sub('_', texto)
    return texto or 'SIN_ID'


def extraer_factura_id(df, ruta_entrada, json_original=None):
    """
    Identifica la factura por su numFactura, sin importar el nombre del
    archivo subido -- así reprocesarla bajo otro nombre (o el mismo) actualiza
    el mismo log en vez de crear uno nuevo y duplicar el consolidado.
    Si no hay numFactura disponible, recurre al nombre del archivo.
    """
    num_factura = None

    if json_original is not None:
        num_factura = json_original.get('numFactura')
    elif 'numFactura' in df.columns and not df.empty:
        valores = df['numFactura'].dropna().astype(str).str.strip()
        valores = valores[valores != '']
        if not valores.empty:
            num_factura = valores.iloc[0]

    if num_factura is None or not str(num_factura).strip():
        nombre_sin_extension = os.path.splitext(os.path.basename(ruta_entrada))[0]
        return _sanear_para_nombre_archivo(nombre_sin_extension)

    return _sanear_para_nombre_archivo(num_factura)


def guardar_archivo(df, ruta_entrada, json_original=None, dir_corregido=DIR_CORREGIDO, dir_logs=DIR_LOGS,
                     reindexar=False, anio_periodo=None, mes_periodo=None):
    """Exporta el archivo corregido (CSV o JSON) y su correspondiente log de auditoría."""
    os.makedirs(dir_corregido, exist_ok=True)
    os.makedirs(dir_logs, exist_ok=True)

    nombre = os.path.basename(ruta_entrada)
    nombre_sin_extension = os.path.splitext(nombre)[0]
    extension = os.path.splitext(nombre)[1].lower()

    if extension == ".csv":
        nombre_salida = f"{nombre_sin_extension}_CORREGIDO.CSV"
        ruta_salida = os.path.join(dir_corregido, nombre_salida)
        df.to_csv(ruta_salida, sep=";", index=False, encoding="utf-8")

    elif extension == ".json":
        nombre_salida = f"{nombre_sin_extension}_CORREGIDO.json"
        ruta_salida = os.path.join(dir_corregido, nombre_salida)
        if json_original is not None:
            json_corregido = reconstruir_json_rips(json_original, df, reindexar=reindexar)
            with open(ruta_salida, "w", encoding="utf-8") as f:
                json.dump(json_corregido, f, ensure_ascii=False, separators=(',', ':'))
        else:
            df.to_json(ruta_salida, orient="records", force_ascii=False)

    print(f"\nArchivo corregido exportado a:\n{ruta_salida}")

    if len(log_correcciones) > 0:
        # El log se identifica por periodo (mes/año objetivo) y por número de
        # factura -- no por el nombre del archivo subido. Al escribir siempre
        # con el mismo nombre, reprocesar la misma factura (con o sin cambiar
        # el nombre del archivo) SOBRESCRIBE su log anterior en vez de crear
        # uno paralelo: el consolidado del periodo nunca queda duplicado.
        periodo = nombre_periodo(anio_periodo, mes_periodo) if (anio_periodo and mes_periodo) else 'SIN_PERIODO'
        factura_id = extraer_factura_id(df, ruta_entrada, json_original=json_original)
        base_log = f"LOG_ERRORES_{periodo}__{factura_id}"
        periodos_actualizados.add(periodo)

        ruta_log = os.path.join(dir_logs, f"{base_log}.xlsx")
        df_log = compactar_log(pd.DataFrame(log_correcciones))
        # Una hoja de Excel admite 1.048.576 filas contando el encabezado. Las facturas
        # grandes superan ese tope y antes el log se perdia entero: se exporta a CSV.
        if len(df_log) > LIMITE_FILAS_EXCEL:
            ruta_log_csv = os.path.join(dir_logs, f"{base_log}.csv")
            df_log.to_csv(ruta_log_csv, index=False, sep=";", encoding="utf-8")
            print(f"[!] El log tiene {len(df_log):,} filas y excede el maximo de Excel "
                  f"({LIMITE_FILAS_EXCEL:,}). Exportado como CSV a: {ruta_log_csv}")
            return ruta_salida
        try:
            _escribir_libro_excel(ruta_log, {"Sheet1": df_log})
            print(f"Log de auditoría exportado a:\n{ruta_log}")
        except (PermissionError, FileCreateError):
            ruta_log_alt = os.path.join(dir_logs, f"{base_log}_NUEVO.xlsx")
            _escribir_libro_excel(ruta_log_alt, {"Sheet1": df_log})
            print(f"[!] Advertencia: {ruta_log} está abierto/bloqueado. Se exportó log a:\n{ruta_log_alt}")
        except Exception as e:
            print(f"[!] No se pudo exportar el log de auditoría {ruta_log}: {e}")
    else:
        print("No se registraron cambios en el log de auditoría.")

    return ruta_salida


# ------------------------------------------------------------------------
# ANÁLISIS DINÁMICO DE MES Y AÑO OBJETIVO POR DOCUMENTO
# ------------------------------------------------------------------------

def determinar_mes_y_anio_objetivo(df, anio_defecto=2026, mes_defecto=6):
    """
    Analiza las fechas del documento para determinar dinámicamente cuál es el mes
    y año que más se repite (la moda de las fechas del archivo).
    Ese mes detectado en el propio documento se utiliza como el mes_objetivo para la corrección.
    """
    columnas_fechas = [
        'fechaInicioAtencion',
        'fechaDispensAdmon',
        'fechaSuministroTecnologia',
        'fechaEgreso'
    ]

    todas_las_fechas = []
    for col in columnas_fechas:
        if col in df.columns:
            fechas_parsed = parsear_fechas(df[col]).dropna()
            if not fechas_parsed.empty:
                todas_las_fechas.append(fechas_parsed)

    if todas_las_fechas:
        fechas_concatenadas = pd.concat(todas_las_fechas, ignore_index=True)
        if not fechas_concatenadas.empty:
            mes_mas_repetido = int(fechas_concatenadas.dt.month.mode()[0])
            anio_mas_repetido = int(fechas_concatenadas.dt.year.mode()[0])
            nombre_mes = NOMBRES_MESES[mes_mas_repetido - 1]
            
            # El mes objetivo es EXACTAMENTE el mes predominante dentro de la factura
            mes_objetivo_calculado = mes_mas_repetido
            anio_objetivo_calculado = anio_mas_repetido

            return anio_objetivo_calculado, mes_objetivo_calculado, f"Detectado {nombre_mes} {anio_mas_repetido} -> Objetivo: {mes_objetivo_calculado}/{anio_objetivo_calculado}"

    return anio_defecto, mes_defecto, f"Por Defecto ({mes_defecto}/{anio_defecto})"


# ------------------------------------------------------------------------
# ORQUESTADOR / PIPELINE MULTIPLE
# ------------------------------------------------------------------------

def procesar_un_archivo(ruta_entrada, anio_objetivo=None, mes_objetivo=None, corregir_fechas=True):
    """Ejecuta el pipeline completo de corrección sobre cualquier archivo de factura (CSV o JSON)."""
    global log_correcciones
    log_correcciones.clear()

    nombre_archivo = os.path.basename(ruta_entrada)
    extension = os.path.splitext(ruta_entrada)[1].lower()
    json_original = None

    if extension == ".csv":
        df = cargar_archivo_csv(ruta_entrada)
    elif extension == ".json":
        json_original, df = cargar_json_rips(ruta_entrada)
    else:
        print(f"Formato no soportado: {extension} en {ruta_entrada}")
        return None

    df = df.fillna("")

    if mes_objetivo is None or anio_objetivo is None:
        anio_calc, mes_calc, desc_mes = determinar_mes_y_anio_objetivo(df)
        anio_final = anio_objetivo if anio_objetivo is not None else anio_calc
        mes_final = mes_objetivo if mes_objetivo is not None else mes_calc
    else:
        anio_final = anio_objetivo
        mes_final = mes_objetivo
        desc_mes = f"Manual ({mes_final}/{anio_final})"

    print(f"\n[+] Procesando: {nombre_archivo} | Mes Objetivo: {mes_final} (Año: {anio_final}) [{desc_mes}]")

    # Eliminación previa de registros de otro año (antes de corregir para no
    # auditar correcciones sobre filas que van a desaparecer)
    registros_eliminados = 0
    if corregir_fechas:
        df, registros_eliminados = eliminar_registros_fuera_de_anio(df, anio_final)

    # Pipeline de correcciones dinámico
    df = corregir_causa_motivo_40(df)
    df = corregir_codtecnologia_sin_ceros(df)
    df = corregir_ium_por_cum(df)
    if corregir_fechas:
        df = reubicar_fechas_mes_objetivo(df, anio_final, mes_final)
    else:
        print('    [!] Corrección de fechas DESHABILITADA: se conservan las fechas originales.')
    df = corregir_finalidad_por_concepto_recaudo(df)
    df = corregir_finalidades_por_diagnostico(df)
    df = corregir_sexo_por_reglas(df)
    df = corregir_pais_origen(df)
    df = corregir_condicion_destino_egreso(df)
    df = corregir_diagnosticos_duplicados(df)
    df = corregir_num_consultas_prenatal(df)
    df = corregir_codcompilacion(df)
    df = corregir_numautorizacion_vacio(df)
    df = corregir_formafarmaceutica_vacia(df)
    df = corregir_codcomplicacion_vacio(df)
    df = corregir_coddiagnosticocausamuerte(df)
    df = corregir_finalidad_menor_10(df)
    df = corregir_campos_cie11_vacios(df)
    df = corregir_comas_medicamento(df)

    # Los consecutivos solo se tocan si hubo eliminaciones, para no alterar
    # la numeración original de archivos que quedaron intactos
    if registros_eliminados:
        df = reindexar_consecutivos(df)

    # Validaciones sobre el archivo ya corregido (reportan, no corrigen)
    validar_documentos_identificacion(df, nombre_archivo)

    ruta_salida = guardar_archivo(
        df,
        ruta_entrada,
        json_original=json_original,
        reindexar=registros_eliminados > 0,
        anio_periodo=anio_final,
        mes_periodo=mes_final
    )
    return ruta_salida


def buscar_e_importar_facturas(carpetas_origen=None, carpeta_destino=DIR_FUENTE):
    """
    Busca recursivamente cualquier archivo CSV/JSON de factura en las carpetas de origen
    y los copia a la carpeta fuente.
    """
    if carpetas_origen is None:
        carpetas_origen = [DIR_DESCARGAS, DIR_FUENTE]

    os.makedirs(carpeta_destino, exist_ok=True)

    encontrados = 0
    copiados = 0

    print("=" * 80)
    print("BÚSQUEDA Y RECOLECCIÓN DE FACTURAS RIPS (GENERAL)")
    print("=" * 80)

    for ruta_base in carpetas_origen:
        if not os.path.exists(ruta_base):
            continue
        print(f"Escaneando directorio: {ruta_base} ...")
        for root, _, files in os.walk(ruta_base):
            for file in files:
                if file.lower().endswith(('.csv', '.json')):
                    src_path = os.path.join(root, file)
                    dest_path = os.path.join(carpeta_destino, file)
                    encontrados += 1
                    if os.path.abspath(src_path) != os.path.abspath(dest_path):
                        shutil.copy2(src_path, dest_path)
                        copiados += 1
                        print(f"  [+] Factura recolectada: {file} -> {carpeta_destino}")

    print(f"Recolectadas: {encontrados} facturas | Nuevas copiadas a fuente/: {copiados}\n")
    return copiados


def aplicar_estilos_excel(writer):
    """Aplica estilos visuales profesionales a todas las hojas de un ExcelWriter."""
    workbook = writer.book
    
    header_font = Font(name='Calibri', bold=True, color='FFFFFF')
    header_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid') # Azul oscuro
    align_center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    align_left = Alignment(horizontal='left', vertical='center')
    thin_border = Border(
        left=Side(style='thin', color='D9D9D9'),
        right=Side(style='thin', color='D9D9D9'),
        top=Side(style='thin', color='D9D9D9'),
        bottom=Side(style='thin', color='D9D9D9')
    )
    fill_even = PatternFill(start_color='F2F2F2', end_color='F2F2F2', fill_type='solid')

    for sheet_name in workbook.sheetnames:
        worksheet = workbook[sheet_name]
        worksheet.sheet_view.showGridLines = False

        for col in worksheet.columns:
            max_length = 0
            col_letter = col[0].column_letter
            
            for cell in col:
                if cell.row == 1:
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = align_center
                    cell.border = thin_border
                    if isinstance(cell.value, str):
                        cell.value = cell.value.replace('_', ' ').title()
                else:
                    cell.border = thin_border
                    if isinstance(cell.value, (int, float)):
                        cell.alignment = align_center
                    else:
                        cell.alignment = align_left
                        
                    if cell.row % 2 == 0:
                        cell.fill = fill_even

                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            
            adjusted_width = max_length + 2
            if adjusted_width > 50:
                adjusted_width = 50
            elif adjusted_width < 12:
                adjusted_width = 12
            worksheet.column_dimensions[col_letter].width = adjusted_width


def _leer_log_individual(ruta_file):
    """Lee un log individual, sea .xlsx (caso normal) o .csv (factura gigante)."""
    if ruta_file.lower().endswith('.csv'):
        return pd.read_csv(ruta_file, sep=';', encoding='utf-8')
    try:
        # calamine lee el mismo contenido ~5 veces más rápido que openpyxl
        return pd.read_excel(ruta_file, engine='calamine')
    except ImportError:
        return pd.read_excel(ruta_file)


def _escribir_libro_excel(ruta, hojas, con_estilos=False):
    """
    Escribe {nombre_hoja: DataFrame} con xlsxwriter fila a fila, ~3 veces más
    rápido que pandas.to_excel y mucho más que dar formato celda por celda con
    openpyxl (en un consolidado de 275 mil filas: minutos contra segundos).

    Con con_estilos=True replica el formato de aplicar_estilos_excel:
    encabezado azul en negrita con el nombre en formato título, bordes,
    filas pares sombreadas, ancho de columna ajustado (12 a 50) y sin
    cuadrícula. La alineación se fija por columna: centrada si es numérica.
    """
    libro = xlsxwriter.Workbook(ruta, {'constant_memory': True})
    try:
        borde = {'border': 1, 'border_color': '#D9D9D9'}
        if con_estilos:
            fmt_cabecera = libro.add_format({
                'font_name': 'Calibri', 'bold': True, 'font_color': '#FFFFFF', 'bg_color': '#1F4E78',
                'align': 'center', 'valign': 'vcenter', 'text_wrap': True, **borde
            })
            fmt_numero = libro.add_format({'align': 'center', 'valign': 'vcenter', **borde})
            fmt_texto = libro.add_format({'align': 'left', 'valign': 'vcenter', **borde})
            fmt_par = libro.add_format({'bg_color': '#F2F2F2'})
        else:
            # Mismo encabezado que pone pandas.to_excel por defecto
            fmt_cabecera = libro.add_format({'bold': True, 'border': 1, 'align': 'center', 'valign': 'top'})

        for nombre, df in hojas.items():
            hoja = libro.add_worksheet(nombre)
            datos = df.astype(object).where(df.notna(), None)
            columnas = [str(c) for c in df.columns]

            if con_estilos:
                hoja.hide_gridlines(2)
                columnas = [c.replace('_', ' ').title() for c in columnas]
                for j, col in enumerate(df.columns):
                    largo = len(columnas[j])
                    if len(datos):
                        largo = max(largo, int(datos[col].fillna('').astype(str).str.len().max()))
                    formato = fmt_numero if pd.api.types.is_numeric_dtype(df[col]) else fmt_texto
                    hoja.set_column(j, j, min(max(largo + 2, 12), 50), formato)

            hoja.write_row(0, 0, columnas, fmt_cabecera)
            for i, fila in enumerate(datos.itertuples(index=False, name=None), start=1):
                hoja.write_row(i, 0, fila)

            if con_estilos and len(datos) and columnas:
                hoja.conditional_format(1, 0, len(datos), len(columnas) - 1, {
                    'type': 'formula', 'criteria': '=MOD(ROW(),2)=0', 'format': fmt_par
                })
    finally:
        libro.close()


def _generar_consolidado_de_periodo(periodo, archivos_log, dir_logs):
    """
    Construye CONSOLIDADO_LOG_ERRORES_<periodo>.xlsx a partir únicamente de
    los logs individuales de ese periodo. Cada log individual ya representa
    el estado ACTUAL de su factura (se sobrescribe por completo cada vez que
    esa factura se reprocesa, la suba con el nombre que la suba), así que
    reconstruir el consolidado desde ellos nunca duplica registros entre
    corridas -- solo refleja las correcciones vigentes de cada factura.
    """
    nombre_salida = f'CONSOLIDADO_LOG_ERRORES_{periodo}.xlsx'
    print("\n" + "=" * 80)
    print(f"GENERANDO CONSOLIDADO · PERIODO {periodo} ({len(archivos_log)} FACTURA(S))")
    print("=" * 80)

    dfs = []
    for f in archivos_log:
        ruta_file = os.path.join(dir_logs, f)
        try:
            df_temp = compactar_log(_leer_log_individual(ruta_file))
            if not df_temp.empty:
                coincide = PATRON_LOG_PERIODO.match(f)
                factura_id = coincide.group('factura') if coincide else f
                df_temp.insert(0, "archivo_log", f)
                df_temp.insert(1, "factura_id", factura_id)
                dfs.append(df_temp)
        except Exception as e:
            print(f"  [!] Error leyendo log {f}: {e}")

    if not dfs:
        print(f"No se encontraron registros para el periodo {periodo}.")
        return None

    df_consolidado = pd.concat(dfs, ignore_index=True)

    # Retrocompatibilidad con logs antiguos que tengan 'funcion' en vez de 'descripcion_error'
    if 'funcion' in df_consolidado.columns:
        if 'descripcion_error' not in df_consolidado.columns:
            df_consolidado['descripcion_error'] = df_consolidado['funcion'].apply(obtener_descripcion_error)
        else:
            mask = df_consolidado['descripcion_error'].isna()
            if mask.any():
                df_consolidado.loc[mask, 'descripcion_error'] = df_consolidado.loc[mask, 'funcion'].apply(obtener_descripcion_error)
        df_consolidado = df_consolidado.drop(columns=['funcion'])

    # Sin drop_duplicates: cada fila lleva su archivo_log, así que nunca hay
    # duplicados entre facturas, y dentro de una misma factura dos filas
    # idénticas son correcciones distintas (p. ej. dos atenciones del mismo
    # paciente el mismo día) -- quitarlas subcontaba el consolidado.

    # Asegurar que descripcion_error esté en buena posición (después de factura_id)
    cols = df_consolidado.columns.tolist()
    if 'descripcion_error' in cols:
        cols.insert(0, cols.pop(cols.index('descripcion_error')))
        for col in ['factura_id', 'archivo_log']:
            if col in cols:
                cols.insert(0, cols.pop(cols.index(col)))
        df_consolidado = df_consolidado[cols]

    ruta_salida = os.path.join(dir_logs, nombre_salida)

    # Generar resumen financiero global (sobre el total, antes de truncar)
    df_resumen_global = (df_consolidado.groupby('descripcion_error')['cantidad'].sum()
                         .reset_index(name='cantidad_total'))
    df_resumen_global = df_resumen_global.sort_values('cantidad_total', ascending=False)

    # Una hoja de Excel no admite más de 1.048.576 filas: si el detalle se
    # pasa, se recorta y se avisa. Los resúmenes siguen cubriendo el total.
    total_registros = len(df_consolidado)
    df_detalle = df_consolidado
    if total_registros > LIMITE_FILAS_EXCEL:
        df_detalle = df_consolidado.head(LIMITE_FILAS_EXCEL)
        print(f"[!] El detalle del periodo {periodo} tiene {total_registros} filas y excede el límite "
              f"de Excel ({LIMITE_FILAS_EXCEL}). Se exportan las primeras {LIMITE_FILAS_EXCEL}; "
              "los resúmenes sí reflejan el total.")

    hojas = {'Detalle Errores': df_detalle, 'Resumen Global': df_resumen_global}
    if 'factura_id' in df_consolidado.columns:
        df_pivot = pd.pivot_table(df_consolidado, index='factura_id', columns='descripcion_error',
                                  values='cantidad', aggfunc='sum', fill_value=0)
        hojas['Resumen por Factura'] = df_pivot.reset_index()

    def _escribir(ruta):
        _escribir_libro_excel(ruta, hojas, con_estilos=True)

    try:
        _escribir(ruta_salida)
        print(f"CONSOLIDADO {periodo}: {len(df_consolidado)} registro(s) -> {ruta_salida}")
        return ruta_salida
    except (PermissionError, FileCreateError):
        ruta_salida_alt = os.path.join(dir_logs, f'CONSOLIDADO_LOG_ERRORES_{periodo}_NUEVO.xlsx')
        _escribir(ruta_salida_alt)
        print(f"[!] Advertencia: {ruta_salida} está bloqueado. Se guardó consolidado en:\n{ruta_salida_alt}")
        return ruta_salida_alt


def generar_consolidado_log_errores(dir_logs=DIR_LOGS, nombre_salida=None, periodos=None):
    """
    Reconstruye el consolidado de auditoría por periodo: cada mes/año objetivo
    presente en los logs individuales obtiene su propio archivo
    CONSOLIDADO_LOG_ERRORES_<Periodo>.xlsx (p. ej. CONSOLIDADO_LOG_ERRORES_Febrero_2026.xlsx),
    con solo las facturas de ese periodo.

    Cada log individual está identificado por periodo + número de factura
    (no por el nombre del archivo subido) y se sobrescribe entero en cada
    corrida, así que reprocesar la misma factura -- con el mismo nombre o
    con otro -- actualiza su log en vez de duplicarlo: el consolidado nunca
    acumula registros repetidos entre corridas, solo agrega lo que cambió.

    Devuelve la lista de rutas de los consolidados generados (uno por periodo).
    """
    if nombre_salida is not None:
        print("[!] El parámetro nombre_salida ya no aplica: ahora se genera un "
              "consolidado por periodo (mes/año objetivo) de forma automática.")

    if not os.path.exists(dir_logs):
        print(f"No existe el directorio de logs: {dir_logs}")
        return []

    archivos_por_periodo = {}
    sin_periodo = 0

    for f in os.listdir(dir_logs):
        nombre_lower = f.lower()
        if f.startswith('~$') or nombre_lower.startswith('consolidado_log_errores'):
            continue
        if not nombre_lower.startswith('log_errores_'):
            continue
        if not (nombre_lower.endswith('.xlsx') or nombre_lower.endswith('.csv')):
            continue

        coincide = PATRON_LOG_PERIODO.match(f)
        if not coincide:
            sin_periodo += 1
            continue

        # periodos=None reconstruye todos (uso manual); el lote pasa solo los
        # meses que tocó, para no reescribir consolidados que no cambiaron.
        if periodos is not None and coincide.group('periodo') not in periodos:
            continue

        archivos_por_periodo.setdefault(coincide.group('periodo'), []).append(f)

    if not archivos_por_periodo:
        print("No se encontraron logs individuales con periodo para consolidar.")
        if sin_periodo:
            print(f"({sin_periodo} archivo(s) de log con formato antiguo -- sin periodo en "
                  "el nombre -- se omitieron; no entran en ningún consolidado mensual)")
        return []

    if sin_periodo:
        print(f"[!] {sin_periodo} archivo(s) de log con formato antiguo (de antes de este cambio) "
              "se omitieron: no tienen el periodo en el nombre y no se incluyen en ningún "
              "consolidado mensual. Vuelve a procesar esas facturas para que entren.")

    rutas_generadas = []
    for periodo in sorted(archivos_por_periodo):
        ruta = _generar_consolidado_de_periodo(periodo, archivos_por_periodo[periodo], dir_logs)
        if ruta:
            rutas_generadas.append(ruta)

    return rutas_generadas


def procesar_multiples_archivos(carpeta_fuente=DIR_FUENTE, anio_objetivo=None, mes_objetivo=None, buscar_en_descargas=False, progress_callback=None, corregir_fechas=True,
                               generar_consolidado=True):
    """
    Procesa todos los archivos CSV y JSON presentes exclusivamente en la carpeta fuente.

    Con generar_consolidado=False no arma el consolidado de auditoría (es lo más lento del
    lote): devuelve el conjunto de periodos cuyo log cambió para que quien llama lo genere
    después, por ejemplo en segundo plano. Con True (CLI) lo arma al final como siempre.
    """
    if buscar_en_descargas:
        buscar_e_importar_facturas(carpeta_destino=carpeta_fuente)

    if not os.path.exists(carpeta_fuente):
        raise FileNotFoundError(f"No existe la carpeta fuente especificada: {carpeta_fuente}")

    archivos = [
        os.path.join(carpeta_fuente, f)
        for f in os.listdir(carpeta_fuente)
        if f.lower().endswith(('.csv', '.json'))
    ]

    if not archivos:
        print(f"No se encontraron archivos CSV o JSON en la carpeta fuente: {carpeta_fuente}")
        return

    print("=" * 80)
    print(f"INICIANDO PROCESAMIENTO MÚLTIPLE DE {len(archivos)} ARCHIVOS EN FUENTE")
    print(f"Carpeta Fuente: {carpeta_fuente}")
    if not corregir_fechas:
        print("Corrección de Fechas: DESHABILITADA (no se reubican fechas)")
    elif mes_objetivo is not None:
        print(f"Mes Objetivo Fijo: {mes_objetivo}")
    else:
        print("Mes Objetivo: Calculado dinámicamente según el mes predominante de cada documento")
    print("=" * 80)

    limpiar_hallazgos_validacion()
    periodos_actualizados.clear()

    procesados_exito = 0
    total_archivos = len(archivos)

    for i, ruta in enumerate(archivos):
        if progress_callback:
            progress_callback(i, total_archivos, os.path.basename(ruta))
            
        resultado = procesar_un_archivo(ruta, anio_objetivo=anio_objetivo, mes_objetivo=mes_objetivo, corregir_fechas=corregir_fechas)
        if resultado:
            procesados_exito += 1

    if progress_callback:
        progress_callback(total_archivos, total_archivos,
                          'Generando consolidado...' if generar_consolidado else 'Finalizando...')

    print("\n" + "=" * 80)
    print(f"PROCESO DE LOTE FINALIZADO CON ÉXITO: {procesados_exito}/{len(archivos)} archivos procesados.")

    if hallazgos_validacion:
        print("-" * 80)
        print(f"VALIDACIONES PENDIENTES DE REVISIÓN MANUAL: {len(hallazgos_validacion)}")
        for hallazgo in hallazgos_validacion:
            print(f"  [{hallazgo['archivo']}] Usuario #{hallazgo['consecutivo_usuario']}: "
                  f"{hallazgo['motivo']} (tipo {hallazgo['tipoDocumentoIdentificacion']}, "
                  f"número {hallazgo['numDocumentoIdentificacion']})")
    print("=" * 80)

    # Generar el consolidado maestro de logs de auditoría. Es un reporte
    # secundario: si falla, no puede descartar un procesamiento ya terminado.
    periodos = set(periodos_actualizados)
    if not generar_consolidado:
        return periodos

    try:
        generar_consolidado_log_errores(periodos=periodos)
    except Exception as e:
        print(f"[!] No se pudo generar el consolidado de auditoría: {e}")
        print("    Los archivos corregidos y los logs individuales SÍ se guardaron.")
    return periodos


# ------------------------------------------------------------------------
# PUNTO DE ENTRADA CLI / IDE
# ------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Motor de Corrección Múltiple de RIPS (CSV / JSON) con Análisis Dinámico de Fechas para Antigravity IDE"
    )
    parser.add_argument(
        '--fuente',
        type=str,
        default=DIR_FUENTE,
        help="Ruta al directorio de entrada con los archivos CSV/JSON (defecto: carpeta fuente/)"
    )
    parser.add_argument(
        '--anio',
        type=int,
        default=None,
        help="Año objetivo explícito para la reubicación de fechas (defecto: se analiza del documento)"
    )
    parser.add_argument(
        '--mes',
        type=int,
        default=None,
        help="Mes objetivo explícito (defecto: se calcula la moda de las fechas del propio documento)"
    )
    parser.add_argument(
        '--buscar_descargas',
        action='store_true',
        help="Si se especifica, busca e importa facturas adicionales desde la carpeta Descargas"
    )

    args = parser.parse_args()

    procesar_multiples_archivos(
        carpeta_fuente=args.fuente,
        anio_objetivo=args.anio,
        mes_objetivo=args.mes,
        buscar_en_descargas=args.buscar_descargas
    )


if __name__ == '__main__':
    main()


