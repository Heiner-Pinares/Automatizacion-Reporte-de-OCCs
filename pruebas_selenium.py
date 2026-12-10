from selenium import webdriver
from selenium.webdriver.edge.service import Service
from selenium.webdriver.edge.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.common.action_chains import ActionChains
from selenium.webdriver.common.alert import Alert
from selenium.common.exceptions import UnexpectedAlertPresentException, NoSuchElementException, NoAlertPresentException
from selenium.webdriver.support.ui import WebDriverWait, Select
from selenium.webdriver.support import expected_conditions as EC
import time
from datetime import datetime, timedelta
import os
import pandas as pd
import oracledb
import keyring as kr
import numpy as np
import logging
import textwrap
import socket
from dateutil.relativedelta import relativedelta
import re
import smtplib
from email import encoders
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from typing import Literal, Union, List, Dict
from tqdm import tqdm
import io
import uuid

from PIL import ImageFont
from openpyxl import Workbook, load_workbook
from openpyxl.worksheet.worksheet import Worksheet
from openpyxl.styles import PatternFill, Font, Border, Side, Alignment, numbers, NamedStyle, Color, colors
from openpyxl.styles.colors import Color
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.formatting.rule import IconSet, FormatObject, Rule, IconSetRule, CellIsRule, ColorScaleRule
from openpyxl.utils import get_column_letter


# Dividir lista en chunks de tamaño n
def split_list(
        lst: list,
        chunk_size: int
    ) -> list[list]:
    return [lst[i:i + chunk_size] for i in range(0, len(lst), chunk_size)]



# Conexiones a bases de datos Oracle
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

# Función para transformar una consulta select a dataframe directamente
def select_query_to_dataframe(
        conn_params: oracledb.ConnectParams,
        query: str,
        bind_vars: Union[dict, list]={},
        fetch_size: int=1000,
        show_progress: bool=True
    ) -> pd.DataFrame:
    """
    Ejecuta una consulta SELECT y la transforma en un DataFrame de pandas.

    Args:
        conn_params (oracledb.ConnectParams): Parametros de conexión de la base de datos.
        query (str): Consulta SELECT a ejecutar.
        bind_vars (dict o list, opcional): Variables de enlace para la consulta. Por defecto es {}.
        fetch_size (int): Cantidad de filas a extraer por batch. Por defecto es 1000.
        show_progress (bool): Indica si se debe mostrar la barra de progreso. Por defecto es True.
    Returns:
        pd.DataFrame: DataFrame con los resultados de la consulta.
    """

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
            df_final_temp = pd.DataFrame(data=rows, columns=columns_names)
            df_final = pd.concat([df for df in [df_final, df_final_temp] if (len(df.index) > 0)], ignore_index=True)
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

# Función para ejecutar querys
def execute_modification_query(
        conn_params: oracledb.ConnectParams,
        query: str,
        bind_vars: Union[dict, list, List[dict], List[list]]={},
        use_executemany: bool=False
    ) -> None:
    """
    Ejecuta una consulta que modifica datos (UPDATE, DELETE, MERGE INTO) y realiza un commit.

    Args:
        conn_params (oracledb.ConnectParams): Parámetros de conexión de la base de datos.
        query (str): Consulta a ejecutar.
        bind_vars (dict, list, List[dict] o List[list], opcional): Variables de enlace para la consulta. Por defecto es {}.
        use_executemany (bool, opcional): Indica si se debe usar executemany en lugar de execute. Por defecto es False.
    """
    conn = None
    cursor = None
    try:
        conn = oracledb.connect(params=conn_params)
        cursor = conn.cursor()
        if use_executemany:
            cursor.executemany(query, bind_vars)
        else:
            cursor.execute(query, bind_vars)
        conn.commit()
    except Exception as ex:
        raise
    finally:
        if cursor:
            cursor.close()
        if conn:
            conn.close()

# Insertar un dataframe a una tabla de oracle
def insert_dataframe_into_oracle_table(
        df: pd.DataFrame,
        conn_params: oracledb.ConnectParams,
        table_name: str,
        mode: Literal['w', 'a'] = 'w',
        batch_size: int = 1000
    ) -> None:
    """
    Inserta datos de un DataFrame a una tabla de la base de datos.

    Args:
        df (pd.DataFrame): DataFrame con los datos a insertar.
        conn_params (oracledb.ConnectParams): Parámetros de conexión de la base de datos de destino.
        table_name (str): Nombre de la tabla de destino.
        mode (Literal['w', 'a'], opcional): Modo de inserción ('w' para sobrescribir, 'a' para añadir). Por defecto es 'w'.
        batch_size (int, opcional): Tamaño del lote de filas a insertar. Por defecto es 1000.
    """
    conn = None
    cursor = None

    try:
        # Conectando a la base de datos
        conn = oracledb.connect(params=conn_params)
        cursor = conn.cursor()

        # Si el modo es "w", se limpia la tabla
        if mode == 'w':
            query_delete_target_table = f"DELETE FROM {table_name}"
            cursor.execute(query_delete_target_table)
            conn.commit()

        # Preparando la consulta de inserción
        columns = df.columns.tolist()
        query_insert_into_target_table = f"""
        INSERT INTO
            {table_name}
            ({', '.join(columns)})
        VALUES
            ({', '.join([f':{i}' for i in range(1, len(columns) + 1)])})"""

        # Reemplazando nulos
        df = df.replace({np.nan: None})

        # Insertando datos en lotes
        rows = [tuple(x) for x in df.to_numpy()]
        rows_chunks = split_list(rows, batch_size)
        pbar = tqdm(total=len(rows), desc='Filas subidas', position=1, leave=False)
        for chunk in rows_chunks:
            cursor.executemany(query_insert_into_target_table, chunk)
            pbar.update(len(chunk))
        pbar.close()
        conn.commit()

    except Exception as ex:
        raise Exception(f"Error inserting DataFrame to database: {ex}")
    finally:
        # Cerrando cursor y conexión
        if cursor:
            cursor.close()
        if conn:
            conn.close()


# Handler para guardar el log en base de datos
class OracleDBHandler(logging.Handler):
    
    def __init__(self, conn_params, execution_id):
        super().__init__()
        self.conn_params = conn_params
        self.execution_id = execution_id
 
    def emit(self, record):
 
        log_entry = self.format(record)
        try:
            query_insert = """
            INSERT INTO
                USRVALCBIO.TBL_LOG_PROCESOS_FACTURACION
                (execution_id, process_name, log_date, log_level, message)
            VALUES
                (:1, :2, CURRENT_TIMESTAMP, :3, :4)
            """
            execute_modification_query(self.conn_params, query_insert, [self.execution_id, record.name, record.levelname, log_entry])
        except Exception:
            self.handleError(record)
 
    def close(self):
        super().close()

# Logger para guardar informacion de los procesos
def start_logger(
        log_path: str,
        logger_name: str = 'default_logger',
        extra_handlers: list=None
    ):
    
    logger = logging.getLogger(logger_name)
    logger.setLevel(logging.INFO)
    formatter = logging.Formatter("%(asctime)s %(message)s", "\n[%Y-%m-%d %H:%M:%S]: |")
 
    if logger.hasHandlers():
        logger.handlers.clear()
 
    file_handler = logging.FileHandler(log_path, encoding='utf-8', mode='w')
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


# Enviar mensaje de whatsapp
def send_whatsapp_message(
    group: str,
    message: str
    ) -> str:
    
    # Servidor donde está el reportador
    host = '172.22.153.140'
    port = 12345
    
    # Configurando socket
    client_socket = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    client_socket.connect((host, port))

    # Normalizando mensaje
    dict_replace = {
        'á': 'a',
        'é': 'e',
        'í': 'i',
        'ó': 'o',
        'ú': 'u',
        'ñ': 'ni',
        'Á': 'A',
        'É': 'E',
        'Í': 'I',
        'Ó': 'O',
        'Ú': 'U',
        'Ñ': 'NI',
    }
    for key, value in dict_replace.items():
        message = message.replace(key, value)
    
    # Envía el mensaje al servidor
    client_socket.send(f'{group}|{message}'.encode())
    
    # Recibe la respuesta del servidor
    respuesta = client_socket.recv(1024).decode()
    
    # Cierra la conexión
    client_socket.close()
    
    return respuesta

# Enviar correo electronico
def send_email(
        email_from: str,
        list_emails_to: list,
        subject: str,
        html_message: str,
        priority: Literal['1', '2', '3', '4', '5']='3',
        attached_files: Dict[str, bytes]={},
        max_send_tries: int = 10,
    ) -> str:
    """
    1 (Highest), 2 (High), 3 (Normal), 4 (Low), 5 (Lowest)
    """

    email = MIMEMultipart('alternative')
    email['From'] = email_from
    email['To'] = ', '.join(list_emails_to)
    email['X-Priority'] = priority
    email['Subject'] = subject
    email.attach(MIMEText(html_message, 'html'))

    if attached_files:
        for file_name, file_data in attached_files.items():
            part = MIMEBase('application', 'octet-stream')
            part.set_payload(file_data)
            encoders.encode_base64(part)
            part.add_header('Content-Disposition', f'attachment; filename={file_name}')
            email.attach(part)
    
    email_sent = False
    tries_count = 0
    while not email_sent:
        if tries_count == max_send_tries:
            raise Exception('Correo no enviado, muchos intentos fallidos.')
        try:
            with smtplib.SMTP('amp.claro.com.pe', port=587) as server:
                server.sendmail(email_from, list_emails_to, email.as_string())
                email_sent = True
        except Exception as ex:
            time.sleep(3)
            tries_count += 1

    return 'Correo enviado.'



# Funcion para ajustar automaticamente el ancho de columnas de una hoja de excel en base a la fuente
def auto_adjust_column_width(
    ws: Worksheet,
    font_name: Literal['Calibri']='Calibri',
    font_size: int=10,
    max_width: int = 50  # Ancho máximo en unidades de ancho de columna de Excel
    ) -> None:
    
    font_dict = {
        'Calibri': 'C:/Windows/Fonts/calibri.ttf',
    }
    
    # Cargar la fuente con Pillow
    font = ImageFont.truetype(font_dict[font_name], font_size)
    # Iterar sobre las columnas de la hoja
    for col in ws.columns:
        max_text_width = 0
        # Obteniendo la letra de la columna
        column = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                if isinstance(cell.value, datetime):
                    if pd.notna(cell.value):
                        if cell.value.hour != 0 or cell.value.hour != 0 or cell.value.hour != 0:
                            cell_text = cell.value.strftime('%d/%m/%Y %H:%M:%S')
                        else:
                            cell_text = cell.value.strftime('%d/%m/%Y')
                    else:
                        cell_text = ''
                elif isinstance(cell.value, float):
                    cell_text = f'{cell.value:,.2f}'
                elif (not str(cell.value).startswith('=')):
                    cell_text = str(cell.value)
                else:
                    cell_text = ''
                # Calcular el ancho del texto en píxeles
                left, top, right, bottom = font.getbbox(cell_text)
                text_width = right - left
                if text_width > max_text_width:
                    max_text_width = text_width
        # Ajustar el ancho de la columna (convertir de píxeles a la unidad de ancho de columna de Excel)
        adjusted_width = (max_text_width / 5) * 1.15  # Esta es una aproximación
        if adjusted_width > max_width:
            adjusted_width = max_width
        ws.column_dimensions[column].width = adjusted_width + 1

# Funcion para insertar dataframes en hojas de excel
def insert_dataframe_into_worksheet(
    ws: Worksheet,
    dataframe: pd.DataFrame,
    start_row: int = 1,
    start_col: int = 1,
    font_size: str = '10',
    index: bool = False,
    header: bool = True,
    ) -> None:
    
    date_columns_idx = [idx for idx, col in enumerate(dataframe.columns, 1) if col in dataframe.select_dtypes(include=np.datetime64).columns]
    str_columns_idx = [idx for idx, col in enumerate(dataframe.columns, 1) if col in dataframe.select_dtypes(include=['object']).columns]
    float_columns_idx = [idx for idx, col in enumerate(dataframe.columns, 1) if col in dataframe.select_dtypes(include=['float64']).columns]
    int_columns_idx = [idx for idx, col in enumerate(dataframe.columns, 1) if col in dataframe.select_dtypes(include=['int64']).columns]
    
    rows = dataframe_to_rows(dataframe, index=index, header=header)
    for row_idx, row in enumerate(rows, start_row):
        for col_idx, value in enumerate(row, start_col):
            cell = ws.cell(row=row_idx, column=col_idx)
            font_bold = False
            if row_idx == start_row and header:
                font_bold = True
                cell.alignment = Alignment(horizontal='center')
                cell.border = Border(left=Side(style='thin'),
                                        right=Side(style='thin'),
                                        top=Side(style='thin'),
                                        bottom=Side(style='thin'),)
            else:
                if col_idx in date_columns_idx:
                    cell.number_format = 'DD/MM/YYYY'
                    if isinstance(value, datetime):
                        if value.hour != 0 or value.hour != 0 or value.hour != 0:
                            cell.number_format = 'DD/MM/YYYY HH:MM:SS'
                elif col_idx in float_columns_idx:
                    cell.number_format = '#,##0.00'
            cell.font = Font(size=font_size, bold=font_bold)
            cell.value = value

cred = kr.get_credential('BD_ODSCBIO','')
conn_params_ODS = create_oracledb_connection_parameters(
    user=cred.username,
    password=cred.password,
    dsn='scan-odscbio:1521/ODSCBIO',
)

try:
    
    log_filename = f'pruebas_Selnium_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log'
    log_path = os.path.join('logs', log_filename)
    logger = start_logger(
        log_path=log_path,
        # logger_name='Reporte de incidencias y problemas',
        extra_handlers=[
            # OracleDBHandler(conn_params_ODS, str(uuid.uuid4())), # Handler para base de datos
        ]
    )
    
    logger.info('INICIO DEL PROCESO')

    # Se carga el driver
    # edge_service = Service(executable_path=r'D:\AUTOMATIZACIONES\msedgedriver.exe')
    edge_service = Service(executable_path=r'./msedgedriver.exe')

    # Configura las opciones de Chrome
    edge_options = Options()
    edge_options.add_argument("--start-maximized")
    edge_options.add_argument('--disable-notifications')
    edge_options.add_argument("--ignore-certificate-errors")
    # edge_options.add_argument('--headless')
    edge_options.add_argument("--allow-running-insecure-content")
    edge_options.add_argument("--disable-features=InsecureDownloadWarnings")
    edge_options.add_argument("--unsafely-treat-insecure-origin-as-secure=http://10.96.128.63, http://10.96.128.63:8080")
    prefs = {
        "download.prompt_for_download": False,
        "download.directory_upgrade": True,
        "safebrowsing.enabled": True,
    }
    edge_options.add_experimental_option("prefs", prefs)
    
    # Inicia el driver de Chrome con las opciones configuradas
    driver = webdriver.Edge(options=edge_options, service=edge_service)

    wait = WebDriverWait(driver, 15)
    
    logger.info('-> Navegando pagina de CBiO...')
    
    logger.info('-> Iniciando sesión...')

    driver.get('http://10.96.128.63:8080/admx_full/login')
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="j_username"]'))).send_keys('ADMX')
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="j_password"]'))).send_keys('ADMX')
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="login"]/table/tbody/tr[3]/td/input'))).click()

    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="AmxBillingNode"]/td[2]/a'))).click()
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="AmxBillingNode_sl"]/td[2]/table/tbody/tr/td[2]/a'))).click()

    Select(wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="JOB_TYPE_ID"]')))).select_by_visible_text('OCC Massive Load')
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="CreateBatchJobsTab_CreateSubmitButton"]'))).click()

    Select(wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="INSTANCE_TYPE"]')))).select_by_visible_text('Single job')
    time.sleep(3)
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="JobDetails_Workflow_formTag_SuOkButton"]'))).click()
    time.sleep(3)
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="confirmSave_formTag_SuOkButton"]'))).click()
    
    time.sleep(3)
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="BatchJobsTabContainer_tablist_BatchJobsTabContainer.monitorBatchJobsTabPane"]'))).click()
    
    Select(wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="INTERNAL_JOB_TYPE_ID"]')))).select_by_visible_text('OCC Massive Load')
    Select(wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="STATE"]')))).select_by_visible_text('Scheduled')
    time.sleep(3)
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="MonitorBatchJobsTab_Search_Button"]'))).click()
    
    time.sleep(5)
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="MonitorBatchJobsTab_StartButton_JOB_SEARCH_RESULT_TABLE_1"]'))).click()
    time.sleep(3)
    wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="JobDetails_Workflow_formTag_SuOkButton"]'))).click()

    time.sleep(100)


    # driver.get('http://172.17.51.6:8082/arsys/shared/login.jsp?/arsys/home')
    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="username-id"]'))).send_keys(cred_clave_unica.username)
    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="pwd-id"]'))).send_keys(cred_clave_unica.password)
    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="login"]'))).click()

    # # Verifica si la alerta del navegador está presente
    # logger.info('-> Verificando si salió alerta del navegador...')
    # try:
    #     time.sleep(3)
    #     alert = Alert(driver)
    #     alert_text = alert.text
    #     alert.accept()
    # except NoAlertPresentException:
    #     logger.info("-> No se encontró ninguna alerta del navegador.")
    
    # # Verifica si el pop-up aparece y haz clic en el botón
    # logger.info('-> Verificando si salió pop-up de la pagina...')
    # try:
    #     time.sleep(3)
    #     iframe = driver.find_element(By.XPATH, '/html/body/div[3]/table/tbody/tr[2]/td/iframe')
    #     driver.switch_to.frame(iframe)
    #     driver.find_element(By.XPATH, '/html/body/div[2]/a').click()
    #     logger.info("-> Pop-up aceptado.")
    #     driver.switch_to.default_content()
    # except NoSuchElementException:
    #     logger.info("-> No se encontró el pop-up, continuando con el proceso.")
    
    # # Ejecutando JavaScript para activar la función del botón
    # logger.info('-> Ejecutando javascript para abrir pagina de Smart Reporting...')
    # wait.until(EC.visibility_of_element_located((By.XPATH, '/html/body/div[1]/div[5]/div[2]/div/div/div[3]/fieldset/div/div/div/div/div[1]/fieldset/div/div[2]')))
    # script = "CallARGRemedySmartReporting_95EntryPointGuidevip_95ar_95serverEPFunc(false, document.querySelector('a.btn'));"
    # driver.execute_script(script)
    
    # # Cambia al contexto de la nueva pestaña
    # driver.switch_to.window(driver.window_handles[-1])
    
    # logger.info('-> Buscando reporte...')
    # wait.until(EC.visibility_of_element_located((By.XPATH, '/html/body/form/div[1]/div[3]/div/div/input'))).send_keys('Reportes Oficiales de Remedy - Listado de Requerimientos de DOC.v2')
    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="headerContainer"]/div[3]/div/div/div[2]/div[2]'))).click()
    
    # logger.info('-> Abriendo reporte...')
    # result_div = wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="browsePageBody"]/form/div[11]/div/div[3]/div/div/div/div[1]/div/div[1]')))
    # actions = ActionChains(driver)
    # actions.double_click(result_div).perform()

    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="380124"]/div/div[4]/div/div/div/div/img'))).click()
    # time.sleep(3)

    # wait.until(EC.visibility_of_element_located((By.XPATH, '/html/body/div[7]/div[2]/div[2]/div[1]/div[1]/input'))).clear()
    # wait.until(EC.visibility_of_element_located((By.XPATH, '/html/body/div[7]/div[2]/div[2]/div[1]/div[1]/input'))).send_keys(f'{(datetime.now() - relativedelta(months=6)).strftime('%d/%m/%Y')} 00:00:00')
    # time.sleep(3)

    # wait.until(EC.visibility_of_element_located((By.XPATH, '/html/body/div[7]/div[2]/div[2]/div[1]/div[2]/input'))).clear()
    # wait.until(EC.visibility_of_element_located((By.XPATH, '/html/body/div[7]/div[2]/div[2]/div[1]/div[2]/input'))).send_keys(f'{datetime.now().strftime('%d/%m/%Y')} 23:59:59')
    # time.sleep(3)

    # wait.until(EC.visibility_of_element_located((By.XPATH, '/html/body/div[7]/div[2]/div[2]/div[2]/div[2]'))).click()
    # time.sleep(3)

    # logger.info('-> Generando resultados...')
    # time.sleep(3)
    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="pagecontent"]/div[2]/div[3]/div[1]/div/div/div[3]/div[1]'))).click()

    # # Se espera a que aparezca los resultados
    # WebDriverWait(driver, 60).until(EC.visibility_of_element_located((By.XPATH, '//*[@id="pagecontent"]/div[2]/div[3]/div[3]/div[3]/div/div/div[2]/div/table/thead')))
    
    # logger.info('-> Abriendo form para exportar excel....')
    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="reportexport"]'))).click()
    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="rptDataOverlayPanelContent"]/div/div[1]/table/tbody/tr[3]/td[2]'))).click()
    # logger.info('-> Descargando excel...')
    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="xlsExportBtnContainer"]/button'))).click()
    
    # # Espera a que la descarga se complete
    # logger.info('-> Esperando a que se complete la descarga...')
    # while True:
    #     file_found = False
    #     for filename in os.listdir(DOWNLOAD_DIRECTORY):
    #         if 'Reportes Oficiales de Remedy - Listado de Requerimientos de DOC.v2' in filename and filename.endswith('.xlsx'):
    #             file_found = True
    #             REMEDY_EXCEL_FILE = filename
    #     if file_found:
    #         logger.info('-> Archivo descargado.')
    #         break
    #     else:
    #         time.sleep(3)
    
    # logger.info('-> Cerrando sesion de Smart Reporting...')
    # script = "on_submit('topNavLogoff');"
    # driver.execute_script(script)
    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="logonButton"]')))
    # driver.close()
    
    # logger.info('-> Cerrando sesion de Remedy ITSM...')
    # driver.switch_to.window(driver.window_handles[0])
    # wait.until(EC.visibility_of_element_located((By.XPATH, '//*[@id="WIN_0_300000044"]'))).click()

    driver.quit()


except Exception as ex:
    
    logger.error(f'ERROR:\n\n{ex}')

    time.sleep(100)

finally:
    
    logger.info('FIN DEL PROCESO')
    logger.handlers.clear()
    logging.shutdown()
