"""
BY HARUO
Script unificado para generar tramas OCC.
Detecta automáticamente:
CASO 1: Archivo hasta columna Q.
CASO 2: Archivo hasta columna S, con VALID_FROM y CONTADOR.
"""


import oracledb
import pandas as pd
import numpy as np
import os
from datetime import datetime
import logging
from typing import Literal, Union, List, Dict, Optional, Any, Generator, Tuple
import keyring as kr
from tqdm import tqdm
import paramiko
from sshtunnel import SSHTunnelForwarder
from contextlib import contextmanager
import io
import csv
import time
import re
import unicodedata




print("\n=================== CARGA DE TRAMAS OCC ===================")




# ==============================================================================
# =============================== CONFIGURACIÓN =================================
# ==============================================================================


# El orquestador de Nintex entrega la ruta mediante ARCHIVO_EXCEL.
# El valor por defecto conserva la ejecución manual histórica.
ARCHIVO_EXCEL = os.environ.get(
    'ARCHIVO_EXCEL',
    'BASE DE AJUSTE OCC - 02.12 - 03.12.xlsx'
).strip()


# Ruta destino en servidor
SERV_229_INPUT_DIR = '/bscs_work/WORK/bee/jobInput/nkamx_occ_load'


# Credenciales servidor SSH
SSH_USERNAME = 'USRFACT'
SSH_PASSWORD = 'KvTRmp$Qa82!'
SSH_HOSTNAME = '10.96.128.229'
SSH_PORT = 22




# ==============================================================================
# =============================== FUNCIONES BASE ================================
# ==============================================================================


def split_list(lst: list, chunk_size: int) -> list[list]:
    return [lst[i:i + chunk_size] for i in range(0, len(lst), chunk_size)]




def get_oracle_instantclient():
    oracle_dir = r'C:\Oracle'
    lib_dir = ''


    try:
        for name in os.listdir(oracle_dir):
            path = os.path.join(oracle_dir, name)


            if 'instantclient' in name.lower() and os.path.isdir(path):
                lib_dir = path


    except:
        pass


    return lib_dir




def create_oracledb_connection_parameters(
        user: str,
        password: str,
        dsn: str,
    ):
    conn_params = oracledb.ConnectParams()
    conn_params.parse_connect_string(connect_string=dsn)
    conn_params.set(user=user)
    conn_params.set(password=password)


    conn = oracledb.connect(params=conn_params)
    conn.close()


    return conn_params




def select_query_to_dataframe(
        conn_params: oracledb.ConnectParams,
        query: str,
        bind_vars: Union[dict, list] = {},
        fetch_size: int = 1000,
        show_progress: bool = True
    ) -> pd.DataFrame:


    conn = None
    cursor = None


    try:
        conn = oracledb.connect(params=conn_params)
        cursor = conn.cursor()
        cursor.execute(query, bind_vars)


        columns_names = [desc[0] for desc in cursor.description]
        df_final = pd.DataFrame(columns=columns_names)


        if show_progress:
            pbar = tqdm(desc='Filas extraidas', position=1, leave=False)


        while True:
            rows = cursor.fetchmany(fetch_size)


            if not rows:
                break


            df_temp = pd.DataFrame(data=rows, columns=columns_names)


            df_final = pd.concat(
                [df for df in [df_final, df_temp] if len(df.index) > 0],
                ignore_index=True
            )


            if show_progress:
                pbar.update(len(rows))


        if show_progress:
            pbar.close()


        return df_final


    except:
        raise


    finally:
        if cursor:
            cursor.close()


        if conn:
            conn.close()




def insert_dataframe_into_oracle_table(
        df: pd.DataFrame,
        conn_params: oracledb.ConnectParams,
        table_name: str,
        mode: Literal['w', 'a'] = 'w',
        batch_size: int = 1000,
        show_progress: bool = True
    ) -> None:


    conn = None
    cursor = None


    try:
        conn = oracledb.connect(params=conn_params)
        cursor = conn.cursor()


        if mode == 'w':
            query_delete = f"DELETE FROM {table_name}"
            cursor.execute(query_delete)
            conn.commit()


        columns = df.columns.tolist()


        query_insert = f"""
        INSERT INTO
            {table_name}
            ({', '.join(columns)})
        VALUES
            ({', '.join([f':{i}' for i in range(1, len(columns) + 1)])})
        """


        df = df.replace({np.nan: None})


        rows = [tuple(x) for x in df.to_numpy()]
        rows_chunks = split_list(rows, batch_size)


        if show_progress:
            pbar = tqdm(total=len(rows), desc='Filas subidas', position=1, leave=False)


        for chunk in rows_chunks:
            cursor.executemany(query_insert, chunk)


            if show_progress:
                pbar.update(len(chunk))


        if show_progress:
            pbar.close()


        conn.commit()


    except Exception as ex:
        raise Exception(f"Error inserting DataFrame to database: {ex}")


    finally:
        if cursor:
            cursor.close()


        if conn:
            conn.close()




@contextmanager
def paramiko_connection(
    username: str,
    password: str,
    hostname: str,
    port: int = 22,
    tunnel_params: Optional[Dict[str, Any]] = None
) -> Generator[Tuple[paramiko.SSHClient, paramiko.SFTPClient], None, None]:


    ssh = None
    sftp = None
    tunnel = None


    try:
        if tunnel_params:
            tunnel = SSHTunnelForwarder(
                (tunnel_params['hostname'], tunnel_params['port']),
                ssh_username=tunnel_params['username'],
                ssh_password=tunnel_params['password'],
                remote_bind_address=(hostname, port)
            )


            tunnel.start()


            ssh_host = '127.0.0.1'
            ssh_port = tunnel.local_bind_port


        else:
            ssh_host = hostname
            ssh_port = port


        max_attempts = max(1, int(os.environ.get('SSH_CONNECT_ATTEMPTS', '3')))
        retry_delay = max(0.0, float(os.environ.get('SSH_RETRY_DELAY', '5')))
        connect_timeout = max(1.0, float(os.environ.get('SSH_CONNECT_TIMEOUT', '30')))


        for attempt in range(1, max_attempts + 1):
            ssh = paramiko.SSHClient()
            ssh.set_missing_host_key_policy(paramiko.AutoAddPolicy())


            try:
                ssh.connect(
                    username=username,
                    password=password,
                    hostname=ssh_host,
                    port=ssh_port,
                    timeout=connect_timeout,
                    banner_timeout=connect_timeout,
                    auth_timeout=connect_timeout,
                )
                break
            except Exception as exc:
                ssh.close()
                ssh = None
                if attempt >= max_attempts:
                    raise
                logging.getLogger('Carga de tramas OCC').warning(
                    'Conexión SSH fallida (%s). Reintento %s de %s en %.1f segundos...',
                    exc,
                    attempt + 1,
                    max_attempts,
                    retry_delay,
                )
                time.sleep(retry_delay)


        sftp = ssh.open_sftp()


        yield ssh, sftp


    finally:
        if sftp:
            sftp.close()


        if ssh:
            ssh.close()


        if tunnel:
            tunnel.stop()




def create_paramiko_connection_parameters(
    username: str,
    password: str,
    hostname: str,
    port: int = 22,
    tunnel_params: Optional[Dict[str, Any]] = None
) -> Dict[str, Any]:


    with paramiko_connection(username, password, hostname, port, tunnel_params):
        pass


    return {
        'username': username,
        'password': password,
        'hostname': hostname,
        'port': port,
        'tunnel_params': tunnel_params
    }




def upload_file_bytes_paramiko(
    conn_params: Dict[str, Any],
    file_data: bytes,
    remote_path: str,
    chunk_size: int = 1024 * 1024
) -> None:


    try:
        with paramiko_connection(
            conn_params['username'],
            conn_params['password'],
            conn_params['hostname'],
            conn_params.get('port', 22),
            conn_params.get('tunnel_params')
        ) as (_, sftp):


            file_size = len(file_data)


            with tqdm(
                total=file_size,
                unit='B',
                unit_scale=True,
                desc=f'Uploading {remote_path}',
                position=1,
                leave=False
            ) as pbar:


                with sftp.file(remote_path, 'wb') as remote_file:


                    for i in range(0, file_size, chunk_size):
                        chunk = file_data[i:i + chunk_size]
                        remote_file.write(chunk)
                        pbar.update(len(chunk))


    except Exception as ex:
        raise Exception(f"Error uploading file to SFTP: {ex}")




def start_logger(
        log_filename: str,
        logger_name: str = 'default_logger',
        extra_handlers: list = None
    ):


    logger = logging.getLogger(logger_name)
    logger.setLevel(logging.INFO)


    formatter = logging.Formatter(
        "%(asctime)s %(message)s",
        "\n[%Y-%m-%d %H:%M:%S]: |"
    )


    if logger.hasHandlers():
        logger.handlers.clear()


    file_handler = logging.FileHandler(log_filename, encoding='utf-8', mode='w')
    file_handler.setLevel(logging.INFO)
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)


    console_handler = logging.StreamHandler()
    console_handler.setLevel(logging.INFO)
    console_handler.setFormatter(formatter)
    logger.addHandler(console_handler)


    if extra_handlers:
        for handler in extra_handlers:
            handler.setLevel(logging.INFO)
            handler.setFormatter(formatter)
            logger.addHandler(handler)


    return logger




# ==============================================================================
# ======================== FUNCIONES DE LIMPIEZA Y FECHAS ========================
# ==============================================================================


def limpiar_texto(valor):
    if pd.isna(valor):
        return ''


    texto = str(valor).strip()


    if texto.lower() in ['nan', 'none', 'nat']:
        return ''


    if texto.endswith('.0'):
        texto = texto[:-2]


    return texto




def limpiar_numero(valor):
    texto = limpiar_texto(valor)
    texto = texto.replace(' ', '').replace('-', '')
    return texto




def limpiar_contador(valor):
    texto = limpiar_texto(valor)


    if texto == '':
        return ''


    try:
        fecha = pd.to_datetime(texto, errors='coerce', dayfirst=True)


        if pd.notna(fecha) and '-' in texto and ':' in texto:
            return fecha.strftime('%d/%m')


    except:
        pass


    return texto




def convertir_fecha(valor):
    if pd.isna(valor):
        return pd.NaT


    texto = str(valor).strip()


    if texto == '' or texto.lower() in ['nan', 'none', 'nat']:
        return pd.NaT


    try:
        numero = float(texto)


        if numero > 20000:
            return pd.to_datetime(numero, unit='D', origin='1899-12-30')


    except:
        pass


    return pd.to_datetime(
        texto,
        format='mixed',
        dayfirst=True,
        errors='coerce'
    )




def convertir_importe_a_numero(valor):
    if pd.isna(valor):
        return np.nan


    texto = str(valor).strip()
    texto = texto.replace('S/', '')
    texto = texto.replace(' ', '')


    if texto.count(',') == 1 and texto.count('.') == 0:
        texto = texto.replace(',', '.')
    else:
        texto = texto.replace(',', '')


    try:
        return float(texto)


    except:
        return np.nan




def formatear_importe_trama(valor):
    if pd.isna(valor):
        return ''


    numero = float(valor)


    if numero == 0:
        return '0'


    numero_trama = -abs(numero)


    texto = f'{numero_trama:.2f}'.rstrip('0').rstrip('.')


    return texto




def validar_no_vacios(df: pd.DataFrame, columnas: list, contexto: str):
    for col in columnas:
        if col not in df.columns:
            raise ValueError(f"No existe la columna requerida {col} en {contexto}")


        serie = df[col]


        condicion_vacio = serie.isna() | (serie.astype(str).str.strip() == '')


        if condicion_vacio.any():
            registros_error = df[condicion_vacio]
            raise ValueError(
                f"Existen registros vacíos en la columna {col} - {contexto}:\n{registros_error}"
            )




# ==============================================================================
# ========================= DETECCIÓN AUTOMÁTICA DEL CASO ========================
# ==============================================================================


def normalizar_nombre_columna(col):
    texto = unicodedata.normalize('NFKD', str(col).strip())
    texto = ''.join(c for c in texto if not unicodedata.combining(c))
    return re.sub(r'[^A-Z0-9]+', '_', texto.upper()).strip('_')




ESQUEMA_CASO_1 = [
    ('FEC INICIO', ('FEC_INICIO',)),
    ('TELEFONO', ('TELEFONO',)),
    ('RESULTADO', ('RESULTADO',)),
    ('DEPARTAMENTO', ('DEPARTAMENTO',)),
    ('PROVINCIA', ('PROVINCIA',)),
    ('DISTRITO', ('DISTRITO',)),
    ('USUARIO', ('USUARIO',)),
    ('NUMERO_INTERACCION', ('CASO_ID', 'NUMERO_INTERACCION')),
    ('TIPO DE LINEA', ('TIPO_DE_LINEA',)),
    ('CUSTOMER_ID', ('CUSTOMER_ID', 'CUSTOMER_ID_')),
    ('ESTADO', ('ESTADO',)),
    ('CICLO', ('CICLO',)),
    ('PLAN', ('PLAN',)),
    ('CARGO_FIJO', ('CARGO_FIJO',)),
    ('IMPORTE', ('IMPORTE_AJUSTE_CON_IGV', 'IMPORTE')),
    ('FECHA_CREACION_CASO_EXCEL', ('FECHA_DERIVACION_AJUSTE', 'FECHA_CREACION_CASO_EXCEL')),
    ('DERIVACION', ('DERIVACION', 'AREA_ENCARGADA')),
]


ESQUEMA_CASO_2 = ESQUEMA_CASO_1 + [
    ('VALID_FROM', ('VALID_FROM', 'VALIDFROM')),
    ('CONTADOR', ('CONTADOR',)),
]


def seleccionar_columnas_por_encabezado(
    df_raw: pd.DataFrame,
    esquema: list[tuple[str, tuple[str, ...]]]
) -> pd.DataFrame:
    disponibles = {}
    for columna in df_raw.columns:
        disponibles.setdefault(normalizar_nombre_columna(columna), columna)

    seleccionadas = []
    nombres_salida = []
    faltantes = []
    for nombre_salida, aliases in esquema:
        columna_origen = next(
            (disponibles[alias] for alias in aliases if alias in disponibles),
            None,
        )
        if columna_origen is None:
            faltantes.append(f'{nombre_salida} ({"/".join(aliases)})')
            continue
        seleccionadas.append(columna_origen)
        nombres_salida.append(nombre_salida)

    if faltantes:
        raise ValueError('Faltan columnas requeridas: ' + ', '.join(faltantes))

    resultado = df_raw.loc[:, seleccionadas].copy()
    resultado.columns = nombres_salida
    return resultado




def detectar_caso_archivo(archivo_excel: str, logger) -> tuple[str, pd.DataFrame]:


    if not os.path.exists(archivo_excel):
        raise FileNotFoundError(f"No se encontró el archivo: {archivo_excel}")


    df_raw = pd.read_excel(
        archivo_excel,
        dtype=str
    )


    df_raw = df_raw.dropna(how='all').reset_index(drop=True)


    cantidad_columnas = len(df_raw.columns)


    columnas_normalizadas = [normalizar_nombre_columna(c) for c in df_raw.columns]


    tiene_valid_from = any('VALID_FROM' in c or 'VALIDFROM' in c for c in columnas_normalizadas)
    tiene_contador = any('CONTADOR' in c for c in columnas_normalizadas)


    logger.info(f'Archivo leído: {archivo_excel}')
    logger.info(f'Cantidad de columnas detectadas: {cantidad_columnas}')
    logger.info(f'Columnas detectadas: {df_raw.columns.tolist()}')


    if tiene_valid_from and tiene_contador:
        try:
            df_caso_2 = seleccionar_columnas_por_encabezado(df_raw, ESQUEMA_CASO_2)
            logger.info('Caso detectado por nombre de columnas: CASO_2')
            return 'CASO_2', df_caso_2
        except ValueError as exc:
            if cantidad_columnas == 19:
                logger.warning(
                    'No se pudo mapear CASO_2 por encabezados (%s). '
                    'Se usará el formato posicional histórico de 19 columnas.',
                    exc,
                )
                return 'CASO_2', df_raw.iloc[:, :19].copy()
            raise


    try:
        df_caso_1 = seleccionar_columnas_por_encabezado(df_raw, ESQUEMA_CASO_1)
        logger.info('Caso detectado por encabezados requeridos: CASO_1')
        return 'CASO_1', df_caso_1
    except ValueError as exc:
        if cantidad_columnas == 17:
            logger.warning(
                'No se pudo mapear CASO_1 por encabezados (%s). '
                'Se usará el formato posicional histórico de 17 columnas.',
                exc,
            )
            return 'CASO_1', df_raw.iloc[:, :17].copy()


        raise ValueError(
            f'No se pudo detectar un formato compatible. El archivo tiene '
            f'{cantidad_columnas} columnas. {exc}'
        ) from exc


    raise ValueError(
        f"No se pudo detectar el caso. El archivo tiene {cantidad_columnas} columnas. "
        f"CASO_1 requiere los encabezados esperados y CASO_2 además requiere "
        f"VALID_FROM y CONTADOR."
    )




# ==============================================================================
# ================================ PREPARAR CASO 1 ===============================
# ==============================================================================


def preparar_caso_1(df_raw: pd.DataFrame, logger):


    logger.info('Preparando información para CASO_1...')


    df = df_raw.iloc[:, :17].copy()


    df.columns = [
        'FEC INICIO',
        'TELEFONO',
        'RESULTADO',
        'DEPARTAMENTO',
        'PROVINCIA',
        'DISTRITO',
        'USUARIO',
        'NUMERO_INTERACCION',
        'TIPO DE LINEA',
        'CUSTOMER_ID',
        'ESTADO',
        'CICLO',
        'PLAN',
        'CARGO_FIJO',
        'IMPORTE',
        'FECHA_CREACION_CASO_EXCEL',
        'DERIVACION'
    ]


    df['CUSTOMER_ID'] = df['CUSTOMER_ID'].apply(limpiar_numero)
    df['TELEFONO'] = df['TELEFONO'].apply(limpiar_numero)
    df['NUMERO_INTERACCION'] = df['NUMERO_INTERACCION'].apply(limpiar_numero)


    df['FEC_INICIO_TRAMA'] = df['FEC INICIO'].apply(convertir_fecha)


    df['CICLO'] = pd.to_numeric(
        df['CICLO'].astype(str).str.strip(),
        errors='coerce'
    )


    if df['CICLO'].isna().any():
        registros_error = df[df['CICLO'].isna()]
        raise ValueError(f"Existen registros con CICLO inválido o vacío:\n{registros_error}")


    if not df['CICLO'].between(1, 31).all():
        registros_error = df[~df['CICLO'].between(1, 31)]
        raise ValueError(f"Existen registros con CICLO fuera del rango 1-31:\n{registros_error}")


    if df['FEC_INICIO_TRAMA'].isna().any():
        registros_error = df[df['FEC_INICIO_TRAMA'].isna()]
        raise ValueError(f"Existen registros con FEC INICIO inválido:\n{registros_error}")


    fecha_referencia = pd.Timestamp.today().normalize()


    primer_dia_mes = pd.Timestamp(
        year=fecha_referencia.year,
        month=fecha_referencia.month,
        day=1
    )


    df['FECHA_CREACION_CASO'] = primer_dia_mes + pd.to_timedelta(
        df['CICLO'].astype(int) - 2,
        unit='D'
    )


    df['FECHA_BASE_YYYYMMDD'] = df['FECHA_CREACION_CASO'].dt.strftime('%Y%m%d')


    df['IMPORTE'] = df['IMPORTE'].apply(convertir_importe_a_numero)


    validar_no_vacios(
        df,
        [
            'CUSTOMER_ID',
            'TELEFONO',
            'NUMERO_INTERACCION',
            'FECHA_BASE_YYYYMMDD'
        ],
        'CASO_1'
    )


    if df['IMPORTE'].isna().any():
        registros_error = df[df['IMPORTE'].isna()]
        raise ValueError(f"Existen registros con IMPORTE inválido:\n{registros_error}")


    df_campos_excel = df[[
        'CUSTOMER_ID',
        'TELEFONO',
        'NUMERO_INTERACCION',
        'FECHA_BASE_YYYYMMDD',
        'FEC_INICIO_TRAMA'
    ]].copy()


    df_campos_excel['CUSTOMER_ID'] = pd.to_numeric(
        df_campos_excel['CUSTOMER_ID'],
        errors='coerce'
    ).astype('Int64')


    df_campos_excel['TELEFONO'] = df_campos_excel['TELEFONO'].astype(str).str.strip()
    df_campos_excel['NUMERO_INTERACCION'] = df_campos_excel['NUMERO_INTERACCION'].astype(str).str.strip()
    df_campos_excel['FECHA_BASE_YYYYMMDD'] = df_campos_excel['FECHA_BASE_YYYYMMDD'].astype(str).str.strip()


    df_campos_excel = df_campos_excel.drop_duplicates()


    df_base = df[[
        'CUSTOMER_ID',
        'TELEFONO',
        'PLAN',
        'FECHA_CREACION_CASO',
        'NUMERO_INTERACCION',
        'IMPORTE'
    ]].copy()


    df_base['CUSTOMER_ID'] = pd.to_numeric(df_base['CUSTOMER_ID'], errors='coerce').astype('Int64')
    df_base['TELEFONO'] = df_base['TELEFONO'].astype(str).str.strip()
    df_base['NUMERO_INTERACCION'] = df_base['NUMERO_INTERACCION'].astype(str).str.strip()
    df_base['FECHA_CREACION_CASO'] = pd.to_datetime(df_base['FECHA_CREACION_CASO'])
    df_base['IMPORTE'] = df_base['IMPORTE'].astype('float64')


    nombre_salida = f"TRAMAS_OCC_MASIVO_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"


    return df_base, df_campos_excel, nombre_salida




# ==============================================================================
# ================================ PREPARAR CASO 2 ===============================
# ==============================================================================


def preparar_caso_2(df_raw: pd.DataFrame, logger):


    logger.info('Preparando información para CASO_2...')


    df = df_raw.iloc[:, :19].copy()


    df.columns = [
        'FEC_INICIO',
        'TELEFONO',
        'RESULTADO',
        'DEPARTAMENTO',
        'PROVINCIA',
        'DISTRITO',
        'USUARIO',
        'NUMERO_INTERACCION',
        'TIPO_DE_LINEA',
        'CUSTOMER_ID',
        'ESTADO',
        'CICLO',
        'PLAN',
        'CARGO_FIJO',
        'IMPORTE',
        'FECHA_DERIVACION_AJUSTE',
        'DERIVACION',
        'VALID_FROM',
        'CONTADOR'
    ]


    df['CUSTOMER_ID'] = df['CUSTOMER_ID'].apply(limpiar_numero)
    df['TELEFONO'] = df['TELEFONO'].apply(limpiar_numero)
    df['NUMERO_INTERACCION'] = df['NUMERO_INTERACCION'].apply(limpiar_numero)
    df['CONTADOR'] = df['CONTADOR'].apply(limpiar_contador)


    df['FEC_INICIO_TRAMA'] = df['FEC_INICIO'].apply(convertir_fecha)
    df['VALID_FROM_TRAMA'] = df['VALID_FROM'].apply(convertir_fecha)
    # Convertir CICLO a número para construir la fecha posterior al teléfono
    df['CICLO_NUM'] = pd.to_numeric(
        df['CICLO'].astype(str).str.strip(),
        errors='coerce'
    )


    if df['CICLO_NUM'].isna().any():
        registros_error = df[df['CICLO_NUM'].isna()]
        raise ValueError(f"Existen registros con CICLO inválido o vacío:\n{registros_error}")


    if not df['CICLO_NUM'].between(1, 31).all():
        registros_error = df[~df['CICLO_NUM'].between(1, 31)]
        raise ValueError(f"Existen registros con CICLO fuera del rango 1-31:\n{registros_error}")


    # Fecha que irá después del teléfono:
    # CICLO + mes/año de VALID_FROM
    # Ejemplo: CICLO 03 + VALID_FROM 10/07/2026 = 03/07/2026
    df['FECHA_CICLO_VALID_FROM'] = (
        df['CICLO_NUM'].astype(int).astype(str).str.zfill(2)
        + '/'
        + df['VALID_FROM_TRAMA'].dt.strftime('%m/%Y')
    )




    if df['FEC_INICIO_TRAMA'].isna().any():
        registros_error = df[df['FEC_INICIO_TRAMA'].isna()]
        raise ValueError(f"Existen registros con FEC_INICIO inválido:\n{registros_error}")


    if df['VALID_FROM_TRAMA'].isna().any():
        registros_error = df[df['VALID_FROM_TRAMA'].isna()]
        raise ValueError(f"Existen registros con VALID_FROM inválido:\n{registros_error}")


    df['FECHA_CREACION_CASO'] = df['VALID_FROM_TRAMA']
    df['FECHA_BASE_YYYYMMDD'] = df['VALID_FROM_TRAMA'].dt.strftime('%Y%m%d')


    df['IMPORTE'] = df['IMPORTE'].apply(convertir_importe_a_numero)


    validar_no_vacios(
        df,
        [
            'CUSTOMER_ID',
            'TELEFONO',
            'NUMERO_INTERACCION',
            'FECHA_BASE_YYYYMMDD',
            'CONTADOR'
        ],
        'CASO_2'
    )


    if df['IMPORTE'].isna().any():
        registros_error = df[df['IMPORTE'].isna()]
        raise ValueError(f"Existen registros con IMPORTE inválido:\n{registros_error}")


    df_campos_excel = df[[
        'CUSTOMER_ID',
        'TELEFONO',
        'NUMERO_INTERACCION',
        'FECHA_BASE_YYYYMMDD',
        'FEC_INICIO_TRAMA',
        'CONTADOR',
        'FECHA_CICLO_VALID_FROM'
    ]].copy()



    df_campos_excel['CUSTOMER_ID'] = pd.to_numeric(
        df_campos_excel['CUSTOMER_ID'],
        errors='coerce'
    ).astype('Int64')


    df_campos_excel['TELEFONO'] = df_campos_excel['TELEFONO'].astype(str).str.strip()
    df_campos_excel['NUMERO_INTERACCION'] = df_campos_excel['NUMERO_INTERACCION'].astype(str).str.strip()
    df_campos_excel['FECHA_BASE_YYYYMMDD'] = df_campos_excel['FECHA_BASE_YYYYMMDD'].astype(str).str.strip()
    df_campos_excel['CONTADOR'] = df_campos_excel['CONTADOR'].astype(str).str.strip()

    df_campos_excel['FECHA_CICLO_VALID_FROM'] = df_campos_excel['FECHA_CICLO_VALID_FROM'].astype(str).str.strip()

    df_campos_excel = df_campos_excel.drop_duplicates()


    df_base = df[[
        'CUSTOMER_ID',
        'TELEFONO',
        'PLAN',
        'FECHA_CREACION_CASO',
        'NUMERO_INTERACCION',
        'IMPORTE'
    ]].copy()


    df_base['CUSTOMER_ID'] = pd.to_numeric(df_base['CUSTOMER_ID'], errors='coerce').astype('Int64')
    df_base['TELEFONO'] = df_base['TELEFONO'].astype(str).str.strip()
    df_base['NUMERO_INTERACCION'] = df_base['NUMERO_INTERACCION'].astype(str).str.strip()
    df_base['FECHA_CREACION_CASO'] = pd.to_datetime(df_base['FECHA_CREACION_CASO'])
    df_base['IMPORTE'] = df_base['IMPORTE'].astype('float64')


    nombre_salida = f"TRAMAS_OCC_RECLAMOS_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt"


    return df_base, df_campos_excel, nombre_salida




# ==============================================================================
# ============================ CONSULTA COMÚN DE ORACLE ==========================
# ==============================================================================


def consultar_info_tramas(conn_params_ODS, logger):


    logger.info('Consultando información para tramas...')


    query_select_tramas_OCC = """
    SELECT /*+ PARALLEL(4) */
        A.CUSTOMER_ID,
        A.TELEFONO,
        A.IMPORTE,
        A.NUMERO_INTERACCION,
        TO_CHAR(A.FECHA_CREACION_CASO, 'YYYYMMDD') FECHA_BASE_YYYYMMDD,
        B.CH_SEQNO,
        B.CO_ID
    FROM
        USRVALCBIO.TBL_BASE_RECLAMOS_CALIDAD A
        INNER JOIN (
            SELECT
                CA.CUSTOMER_ID,
                CA.CO_ID,
                USRVALCBIO.TFUN001_GET_DNNUM_FROM_COID(CA.CO_ID, TRUNC(SYSDATE)) LINEA,
                CO.CH_SEQNO,
                CO.CH_STATUS,
                CO.CH_REASON,
                RA.RS_DESC,
                CO.CH_VALIDFROM
            FROM
                ODSCLARO.CONTRACT_ALL CA,
                USRVALCBIO.CURR_CO_STATUS CO,
                ODSCLARO.REASONSTATUS_ALL RA
            WHERE 1=1
                AND CA.CO_ID = CO.CO_ID
                AND CO.CH_REASON = RA.RS_ID
                AND CA.CUSTOMER_ID IN (
                    SELECT
                        T.CUSTOMER_ID
                    FROM
                        USRVALCBIO.TBL_BASE_RECLAMOS_CALIDAD T
                )
                AND CO.CH_STATUS IN ('a', 's')
        ) B
            ON A.CUSTOMER_ID = B.CUSTOMER_ID
            AND '51' || A.TELEFONO = B.LINEA
    ORDER BY
        1
    """


    df_tramas = select_query_to_dataframe(
        conn_params_ODS,
        query_select_tramas_OCC,
        {},
        1000,
        True
    )


    return df_tramas




# ==============================================================================
# ================================ ARMAR TRAMAS ==================================
# ==============================================================================


def armar_tramas_finales(df_tramas, df_campos_excel, caso_detectado, logger):


    logger.info(f'Armando trama final para {caso_detectado}...')


    df_tramas['CUSTOMER_ID'] = pd.to_numeric(
        df_tramas['CUSTOMER_ID'],
        errors='coerce'
    ).astype('Int64')


    df_tramas['TELEFONO'] = df_tramas['TELEFONO'].apply(limpiar_numero)
    df_tramas['NUMERO_INTERACCION'] = df_tramas['NUMERO_INTERACCION'].apply(limpiar_numero)
    df_tramas['FECHA_BASE_YYYYMMDD'] = df_tramas['FECHA_BASE_YYYYMMDD'].astype(str).str.strip()


    df_tramas = df_tramas.merge(
        df_campos_excel,
        on=[
            'CUSTOMER_ID',
            'TELEFONO',
            'NUMERO_INTERACCION',
            'FECHA_BASE_YYYYMMDD'
        ],
        how='left'
    )


    if df_tramas['FEC_INICIO_TRAMA'].isna().any():
        registros_error = df_tramas[df_tramas['FEC_INICIO_TRAMA'].isna()]
        raise ValueError(
            f"Existen registros sin FEC INICIO después del cruce con el Excel:\n{registros_error}"
        )


    # Convertimos FEC_INICIO_TRAMA a datetime por seguridad
    df_tramas['FEC_INICIO_TRAMA'] = pd.to_datetime(
        df_tramas['FEC_INICIO_TRAMA'],
        errors='coerce',
        dayfirst=True
    )


    if df_tramas['FEC_INICIO_TRAMA'].isna().any():
        registros_error = df_tramas[df_tramas['FEC_INICIO_TRAMA'].isna()]
        raise ValueError(
            f"Existen registros con FEC_INICIO_TRAMA no convertible a fecha:\n{registros_error}"
        )


    df_tramas['IMPORTE_TRAMA'] = df_tramas['IMPORTE'].apply(formatear_importe_trama)
    df_tramas['CH_SEQNO'] = df_tramas['CH_SEQNO'].apply(limpiar_texto)
    df_tramas['CO_ID'] = df_tramas['CO_ID'].apply(limpiar_texto)


    if caso_detectado == 'CASO_1':


        df_tramas['TRAMA'] = (
            'I'
            + ',' + df_tramas['CUSTOMER_ID'].astype(str)
            + ',' + ''
            + ',' + df_tramas['IMPORTE_TRAMA'].astype(str)
            + ',' + '51' + df_tramas['TELEFONO'].astype(str)
            + ' ' + df_tramas['FEC_INICIO_TRAMA'].dt.strftime('%d/%m/%Y')
            + ' ' + df_tramas['NUMERO_INTERACCION'].astype(str)
            + ',' + ''
            + ',' + '1'
            + ',' + df_tramas['FECHA_BASE_YYYYMMDD'].astype(str)
            + ',' + df_tramas['CO_ID'].astype(str)
            + ',' + '33906'
        )


    elif caso_detectado == 'CASO_2':


        if 'CONTADOR' not in df_tramas.columns:
            raise ValueError("No existe la columna CONTADOR para CASO_2.")


        if 'FECHA_CICLO_VALID_FROM' not in df_tramas.columns:
            raise ValueError("No existe la columna FECHA_CICLO_VALID_FROM para CASO_2.")


        if df_tramas['CONTADOR'].isna().any():
            registros_error = df_tramas[df_tramas['CONTADOR'].isna()]
            raise ValueError(
                f"Existen registros sin CONTADOR después del cruce con el Excel:\n{registros_error}"
            )


        if df_tramas['FECHA_CICLO_VALID_FROM'].isna().any():
            registros_error = df_tramas[df_tramas['FECHA_CICLO_VALID_FROM'].isna()]
            raise ValueError(
                f"Existen registros sin FECHA_CICLO_VALID_FROM después del cruce con el Excel:\n{registros_error}"
            )


        df_tramas['CONTADOR'] = df_tramas['CONTADOR'].astype(str).str.strip()
        df_tramas['FECHA_CICLO_VALID_FROM'] = df_tramas['FECHA_CICLO_VALID_FROM'].astype(str).str.strip()


        # CASO 2:
        # Se mantiene CONTADOR antes del teléfono.
        # Después del teléfono va CICLO + mes/año de VALID_FROM.
        # Ejemplo:
        # CONTADOR = 04/12
        # TELEFONO = 941310715
        # CICLO = 03
        # VALID_FROM = 13/07/2026
        # Resultado = 04/12 51941310715 03/07/2026 NUMERO_INTERACCION


        df_tramas['TRAMA'] = (
            'I'
            + ',' + df_tramas['CUSTOMER_ID'].astype(str)
            + ',' + ''
            + ',' + df_tramas['IMPORTE_TRAMA'].astype(str)
            + ',' + df_tramas['CONTADOR'].astype(str)
            + ' ' + '51' + df_tramas['TELEFONO'].astype(str)
            + ' ' + df_tramas['FECHA_CICLO_VALID_FROM'].astype(str)
            + ' ' + df_tramas['NUMERO_INTERACCION'].astype(str)
            + ',' + ''
            + ',' + '1'
            + ',' + df_tramas['FECHA_BASE_YYYYMMDD'].astype(str)
            + ',' + df_tramas['CO_ID'].astype(str)
            + ',' + '31'
        )


    else:
        raise ValueError(f"Caso no reconocido: {caso_detectado}")


    df_final = df_tramas[['TRAMA']].copy()


    return df_final





# ==============================================================================
# ================================ PROCESO PRINCIPAL =============================
# ==============================================================================


logger = None
codigo_salida = 0


try:


    lib_dir = get_oracle_instantclient()


    if lib_dir:
        oracledb.init_oracle_client(lib_dir=lib_dir)


    cred = kr.get_credential('BD_ODSCBIO', '')


    conn_params_ODS = create_oracledb_connection_parameters(
        user=cred.username,
        password=cred.password,
        dsn='scan-odscbio:1521/ODSCBIO',
    )


    log_filename = f"carga_tramas_occ_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"


    os.makedirs('./logs', exist_ok=True)


    log_path = f'logs/{log_filename}'


    logger = start_logger(
        log_path,
        'Carga de tramas OCC'
    )


    logger.info("INICIO DE PROCESO")


    logger.info('Probando conexión al servidor destino...')


    conn_params_serv_229 = create_paramiko_connection_parameters(
        username=SSH_USERNAME,
        password=SSH_PASSWORD,
        hostname=SSH_HOSTNAME,
        port=SSH_PORT,
    )


    logger.info('Detectando caso del archivo...')
    logger.info(f'Archivo de entrada configurado: {os.path.abspath(ARCHIVO_EXCEL)}')


    caso_detectado, df_raw = detectar_caso_archivo(
        ARCHIVO_EXCEL,
        logger
    )


    logger.info(f'Caso detectado finalmente: {caso_detectado}')


    if caso_detectado == 'CASO_1':


        df_base, df_campos_excel, nombre_salida = preparar_caso_1(
            df_raw,
            logger
        )


    elif caso_detectado == 'CASO_2':


        df_base, df_campos_excel, nombre_salida = preparar_caso_2(
            df_raw,
            logger
        )


    else:
        raise ValueError(f"Caso no reconocido: {caso_detectado}")


    print('\n=================== BASE QUE SE SUBIRÁ A ORACLE ===================')
    print(df_base)


    logger.info('Subiendo registros a base de datos...')


    insert_dataframe_into_oracle_table(
        df_base,
        conn_params_ODS,
        'USRVALCBIO.TBL_BASE_RECLAMOS_CALIDAD',
        'w',
        1000
    )


    df_tramas_base = consultar_info_tramas(
        conn_params_ODS,
        logger
    )


    df_tramas_final = armar_tramas_finales(
        df_tramas_base,
        df_campos_excel,
        caso_detectado,
        logger
    )


    print('\n=================== TRAMAS GENERADAS ===================')
    print(df_tramas_final)


    logger.info('Exportando resultados...')


    buffer_text = io.StringIO()


    df_tramas_final.to_csv(
        buffer_text,
        header=False,
        index=False,
        sep='\t',
        quoting=csv.QUOTE_NONE,
        escapechar='\\'
    )


    buffer_file_data = buffer_text.getvalue().encode('utf-8')


    tramas_OCC_remote_file_path = f'{SERV_229_INPUT_DIR}/{nombre_salida}'


    upload_file_bytes_paramiko(
        conn_params_serv_229,
        buffer_file_data,
        tramas_OCC_remote_file_path
    )


    logger.info(
        f'Archivo generado y subido correctamente: {tramas_OCC_remote_file_path}'
    )


    print('\n=================== PROCESO FINALIZADO CORRECTAMENTE ===================')
    print(f'Caso detectado: {caso_detectado}')
    print(f'Archivo generado: {tramas_OCC_remote_file_path}')




except Exception as ex:


    codigo_salida = 1


    if logger:
        logger.error(f'ERROR:\n\n{ex}')
    else:
        print(f'ERROR:\n\n{ex}')




finally:


    if logger:
        logger.info("FIN DE PROCESO")
        logger.handlers.clear()


    logging.shutdown()


if codigo_salida != 0:
    raise SystemExit(codigo_salida)


