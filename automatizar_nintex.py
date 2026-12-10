"""Orquestador diario para atender solicitudes de Reporte de OCCs en Nintex.

Flujo:
1. Consulta la vista de SharePoint y filtra los registros "Enviado".
2. Abre cada formulario y descarga el Excel de "Adjuntar plantilla".
3. Ejecuta ``Atencion OCCs Postventa.py`` con la ruta descargada.
4. Solo si el proceso termina con código 0, marca APROBAR/APROBADO y envía.

La autenticación de SharePoint/Nintex es la autenticación integrada de Windows.
Por ello, la tarea programada debe ejecutarse con una cuenta autorizada y, de
forma predeterminada, con una sesión interactiva ("Ejecutar solo cuando el
usuario haya iniciado sesión").
"""

from __future__ import annotations

import argparse
import json
import logging
import os
import re
import subprocess
import sys
import time
import unicodedata
import xml.etree.ElementTree as ET
from collections import Counter
from contextlib import contextmanager
from dataclasses import asdict, dataclass
from datetime import datetime, timedelta
from pathlib import Path
from typing import Iterable
from urllib.parse import parse_qs, quote, urlencode, urljoin, urlsplit, urlunsplit


PROJECT_DIR = Path(__file__).resolve().parent
DEFAULT_NINTEX_URL = (
    "http://wfportalnintex/dir/operacionescomerciales/ServiciosFacturacion/"
    "ServiciosFacturacion/Forms/AllItems.aspx"
)
DEFAULT_AUTOMATION_SCRIPT = PROJECT_DIR / "Atencion OCCs Postventa.py"
LOG_DIR = PROJECT_DIR / "logs"
WORK_DIR = PROJECT_DIR / "trabajo_nintex"
INBOX_DIR = PROJECT_DIR / "entradas_nintex"
STATE_FILE = PROJECT_DIR / "estado_nintex.json"
LOCK_FILE = PROJECT_DIR / ".automatizar_nintex.lock"

EXCEL_EXTENSIONS = {".xlsx", ".xls", ".xlsm", ".xlsb"}
TEMP_DOWNLOAD_EXTENSIONS = {".crdownload", ".tmp", ".partial"}
NS_RS = "urn:schemas-microsoft-com:rowset"


@dataclass(frozen=True)
class NintexItem:
    nombre: str
    url: str
    estado: str
    servicio: str


def cargar_env_local(path: Path = PROJECT_DIR / ".env.nintex") -> None:
    """Carga KEY=VALUE sin sobrescribir variables definidas por Windows."""
    if not path.exists():
        return
    for raw_line in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key = key.strip()
        value = value.strip().strip('"').strip("'")
        if key and key not in os.environ:
            os.environ[key] = value


def env_bool(name: str, default: bool = False) -> bool:
    value = os.getenv(name)
    if value is None:
        return default
    return value.strip().lower() in {"1", "true", "si", "sí", "yes", "on"}


def env_int(name: str, default: int) -> int:
    value = os.getenv(name, "").strip()
    return int(value) if value else default


def env_list(name: str, default: str) -> list[str]:
    return [
        value.strip()
        for value in os.getenv(name, default).split(",")
        if value.strip()
    ]


def normalizar(value: object) -> str:
    text = "" if value is None else str(value)
    text = unicodedata.normalize("NFKD", text)
    text = "".join(char for char in text if not unicodedata.combining(char))
    return re.sub(r"\s+", " ", text).strip().casefold()


def nombre_seguro(value: str, fallback: str = "item") -> str:
    value = re.sub(r"[<>:\"/\\|?*\x00-\x1f]", "_", value).strip(" .")
    value = re.sub(r"\s+", " ", value)
    return value[:120] or fallback


def coincide_item(item: "NintexItem", identificador: str) -> bool:
    """Compara un caso por nombre (con o sin .xml) o por URL completa."""
    buscado = normalizar(identificador)
    if not buscado:
        return False
    nombre = normalizar(item.nombre)
    opciones = {
        nombre,
        normalizar(item.url),
        nombre[:-4] if nombre.endswith(".xml") else nombre,
    }
    if buscado in opciones:
        return True
    return normalizar(canonical_url(item.url)) == normalizar(canonical_url(identificador))


def fecha_desde_nombre(nombre: str) -> datetime | None:
    """Extrae la fecha de creación del nombre Nintex, p. ej. C19264-2026-12-07T14_27_11.xml."""
    match = re.search(r"(\d{4})-(\d{2})-(\d{2})T(\d{2})_(\d{2})_(\d{2})", nombre or "")
    if not match:
        return None
    try:
        return datetime(*(int(part) for part in match.groups()))
    except ValueError:
        return None


def es_reciente(nombre: str, max_dias: int, ahora: datetime | None = None) -> tuple[bool, datetime | None]:
    """True si el caso tiene como máximo `max_dias` de antigüedad. 0 desactiva el filtro."""
    fecha = fecha_desde_nombre(nombre)
    if max_dias <= 0:
        return True, fecha
    if fecha is None:
        return False, None
    ahora = ahora or datetime.now()
    return (ahora - fecha) <= timedelta(days=max_dias), fecha


def canonical_url(url: str) -> str:
    parts = urlsplit(url)
    return urlunsplit((parts.scheme.lower(), parts.netloc.lower(), parts.path.rstrip("/"), parts.query, ""))


def configurar_logger() -> tuple[logging.Logger, Path]:
    target_dir = LOG_DIR
    try:
        target_dir.mkdir(parents=True, exist_ok=True)
        probe = target_dir / ".write_test_nintex"
        probe.touch(exist_ok=True)
        probe.unlink(missing_ok=True)
    except OSError:
        target_dir = PROJECT_DIR / "logs_nintex"
        target_dir.mkdir(parents=True, exist_ok=True)
    log_path = target_dir / f"nintex_occ_{datetime.now():%Y%m%d_%H%M%S}.log"
    logger = logging.getLogger("nintex_occ")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()
    formatter = logging.Formatter("%(asctime)s | %(levelname)-8s | %(message)s")
    file_handler = logging.FileHandler(log_path, encoding="utf-8")
    file_handler.setFormatter(formatter)
    console_handler = logging.StreamHandler(sys.stdout)
    console_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)
    return logger, log_path


@contextmanager
def bloqueo_instancia(path: Path):
    """Evita que dos ejecuciones del Programador de tareas se superpongan."""
    path.parent.mkdir(parents=True, exist_ok=True)
    handle = path.open("a+")
    try:
        if os.name == "nt":
            import msvcrt

            handle.seek(0)
            try:
                msvcrt.locking(handle.fileno(), msvcrt.LK_NBLCK, 1)
            except OSError as exc:
                raise RuntimeError("Ya existe otra ejecución de la automatización.") from exc
        else:
            import fcntl

            try:
                fcntl.flock(handle.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
            except OSError as exc:
                raise RuntimeError("Ya existe otra ejecución de la automatización.") from exc
        yield
    finally:
        try:
            if os.name == "nt":
                import msvcrt

                handle.seek(0)
                msvcrt.locking(handle.fileno(), msvcrt.LK_UNLCK, 1)
            else:
                import fcntl

                fcntl.flock(handle.fileno(), fcntl.LOCK_UN)
        except OSError:
            pass
        handle.close()


def cargar_estado() -> dict:
    if not STATE_FILE.exists():
        return {}
    try:
        data = json.loads(STATE_FILE.read_text(encoding="utf-8"))
        return data if isinstance(data, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def guardar_estado(state: dict) -> None:
    temp = STATE_FILE.with_suffix(".json.tmp")
    temp.write_text(json.dumps(state, indent=2, ensure_ascii=False), encoding="utf-8")
    os.replace(temp, STATE_FILE)


def crear_driver(download_dir: Path, logger: logging.Logger):
    try:
        from selenium import webdriver
        from selenium.webdriver.edge.options import Options
        from selenium.webdriver.edge.service import Service
    except ImportError as exc:
        raise RuntimeError(
            "Falta Selenium. Instala las dependencias con: pip install -r requirements.txt"
        ) from exc

    download_dir.mkdir(parents=True, exist_ok=True)
    options = Options()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-notifications")
    options.add_argument("--ignore-certificate-errors")
    options.add_argument("--allow-running-insecure-content")
    options.add_argument("--disable-features=InsecureDownloadWarnings")
    options.add_argument("--auth-server-allowlist=wfportalnintex")
    options.add_argument("--auth-negotiate-delegate-allowlist=wfportalnintex")
    # SharePoint clásico puede dejar recursos pendientes indefinidamente.
    # La navegación no debe bloquear al WebDriver; esperar_pagina valida el DOM.
    options.page_load_strategy = "none"
    if env_bool("NINTEX_HEADLESS", False):
        options.add_argument("--headless=new")
        options.add_argument("--window-size=1920,1080")
    options.add_experimental_option(
        "prefs",
        {
            "download.default_directory": str(download_dir),
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
        },
    )

    driver_path = os.getenv("MSEDGEDRIVER_PATH", "").strip()
    driver_candidates = [
        PROJECT_DIR / "msedgedriver.exe",
        Path(r"D:\AUTOMATIZACIONES\msedgedriver.exe"),
    ]
    if not driver_path:
        for candidate in driver_candidates:
            if candidate.exists():
                driver_path = str(candidate)
                break

    try:
        if driver_path:
            logger.info("Usando EdgeDriver configurado: %s", driver_path)
            driver = webdriver.Edge(service=Service(executable_path=driver_path), options=options)
        else:
            logger.info("MSEDGEDRIVER_PATH no configurado; se usará Selenium Manager.")
            driver = webdriver.Edge(options=options)
    except Exception as exc:
        raise RuntimeError(
            "No se pudo iniciar Microsoft Edge. Configura MSEDGEDRIVER_PATH con un "
            "msedgedriver.exe compatible con la versión instalada de Edge."
        ) from exc

    driver.set_page_load_timeout(env_int("NINTEX_PAGE_TIMEOUT", 120))
    driver.set_script_timeout(env_int("NINTEX_SCRIPT_TIMEOUT", 120))
    return driver


def configurar_descargas(driver, download_dir: Path) -> None:
    download_dir.mkdir(parents=True, exist_ok=True)
    try:
        driver.execute_cdp_cmd(
            "Page.setDownloadBehavior",
            {"behavior": "allow", "downloadPath": str(download_dir)},
        )
    except Exception:
        # El directorio inicial configurado en Edge sigue siendo válido.
        pass


def esperar_pagina(driver, timeout: int = 120) -> None:
    from selenium.webdriver.common.by import By

    started = time.time()
    deadline = time.time() + timeout
    last_state = "desconocido"
    last_error = None
    while time.time() < deadline:
        try:
            last_state = driver.execute_script("return document.readyState")
            if last_state in {"interactive", "complete"}:
                return
            # SharePoint clásico puede mantener readyState en "loading" por
            # recursos internos aunque el DOM necesario ya esté disponible.
            if time.time() - started >= 10 and driver.find_elements(By.TAG_NAME, "body"):
                return
        except Exception as exc:
            last_error = exc
        time.sleep(0.5)
    details = f" Estado observado: {last_state}."
    if last_error:
        details += f" Último error: {last_error}"
    raise TimeoutError(
        "La página no terminó de cargar dentro del tiempo esperado." + details
    )


def esperar_descarga(download_dir: Path, existentes: set[Path], timeout: int) -> Path:
    deadline = time.time() + timeout
    ultimo: tuple[Path, int] | None = None
    estable = 0
    while time.time() < deadline:
        files = {
            path
            for path in download_dir.iterdir()
            if path.is_file() and path.suffix.lower() not in TEMP_DOWNLOAD_EXTENSIONS
        }
        nuevos = files - existentes
        if nuevos:
            candidate = max(nuevos, key=lambda path: path.stat().st_mtime)
            size = candidate.stat().st_size
            if ultimo == (candidate, size) and size > 0:
                estable += 1
                if estable >= 2:
                    return candidate
            else:
                ultimo = (candidate, size)
                estable = 0
        time.sleep(1)
    raise TimeoutError(f"No se detectó la descarga después de {timeout} segundos.")


def leer_url_iqy(path: Path) -> str:
    raw = path.read_bytes()
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")) or b"\x00" in raw[:20]:
        text = raw.decode("utf-16")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("latin-1")
    for line in text.splitlines():
        line = line.strip()
        if line.lower().startswith("http") and "owssvr.dll" in line.lower():
            return line
    raise ValueError(f"El archivo IQY no contiene la consulta de SharePoint: {path.name}")


def _consulta_desde_contexto(driver, list_url: str) -> str | None:
    context = driver.execute_script(
        """
        const candidates = [window.ctx, window.ctx1, window.g_ctxDict && Object.values(window.g_ctxDict)[0]];
        for (const c of candidates) {
            if (c && c.listName && (c.view || c.viewId)) {
                return {list: c.listName, view: c.view || c.viewId, root: c.listUrlDir || ''};
            }
        }
        return null;
        """
    )
    if not context:
        return None

    parts = urlsplit(list_url)
    path = parts.path
    marker = "/Forms/"
    if marker.lower() not in path.lower():
        return None
    marker_index = path.lower().index(marker.lower())
    library_root = path[:marker_index]
    site_root = library_root.rsplit("/", 1)[0]
    query = urlencode(
        {
            "XMLDATA": "1",
            "List": context["list"],
            "View": context["view"],
            "RowLimit": "0",
            "RootFolder": library_root,
        }
    )
    return urlunsplit((parts.scheme, parts.netloc, f"{site_root}/_vti_bin/owssvr.dll", query, ""))


def obtener_url_consulta(driver, list_url: str, download_dir: Path, logger: logging.Logger) -> str:
    configured = os.getenv("NINTEX_QUERY_URL", "").strip()
    if configured:
        logger.info("Usando NINTEX_QUERY_URL configurada.")
        return configured

    logger.info("Abriendo la biblioteca Nintex: %s", list_url)
    driver.get(list_url)
    esperar_pagina(driver)
    time.sleep(3)

    query_url = _consulta_desde_contexto(driver, list_url)
    if query_url:
        logger.info("Consulta SharePoint obtenida desde el contexto de la vista.")
        return query_url

    from selenium.webdriver.common.by import By

    # En SharePoint clásico el botón de exportación aparece después de activar Biblioteca.
    for xpath in (
        "//*[self::a or self::span][contains(translate(normalize-space(.), 'biblioteca', 'BIBLIOTECA'), 'BIBLIOTECA')]",
        "//*[self::a or self::span][contains(@id, 'Ribbon.Library')]",
    ):
        try:
            elements = [element for element in driver.find_elements(By.XPATH, xpath) if element.is_displayed()]
            if elements:
                driver.execute_script("arguments[0].click();", elements[0])
                time.sleep(2)
                break
        except Exception:
            continue

    export = None
    for xpath in (
        "//a[contains(translate(normalize-space(.), 'exportar a excel', 'EXPORTAR A EXCEL'), 'EXPORTAR A EXCEL')]",
        "//*[self::a or self::button][contains(translate(@title, 'exportar a excel', 'EXPORTAR A EXCEL'), 'EXPORTAR A EXCEL')]",
    ):
        elements = [element for element in driver.find_elements(By.XPATH, xpath) if element.is_displayed()]
        if elements:
            export = elements[0]
            break
    if export is None:
        raise RuntimeError(
            "No se encontró 'Exportar a Excel'. La cuenta puede no tener permisos o la vista no es clásica. "
            "Como alternativa, configura NINTEX_QUERY_URL en .env.nintex."
        )

    configurar_descargas(driver, download_dir)
    existentes = {path for path in download_dir.iterdir() if path.is_file()}
    driver.execute_script("arguments[0].click();", export)
    downloaded = esperar_descarga(download_dir, existentes, env_int("NINTEX_DOWNLOAD_TIMEOUT", 120))
    try:
        # Algunas instalaciones descargan el IQY sin extensión.
        query_url = leer_url_iqy(downloaded)
    except (OSError, UnicodeError, ValueError) as exc:
        raise RuntimeError(
            f"SharePoint descargó {downloaded.name}, pero no contiene una consulta IQY válida."
        ) from exc
    logger.info("Consulta SharePoint obtenida mediante Exportar a Excel.")
    return query_url


def fetch_con_sesion(driver, url: str) -> str:
    result = driver.execute_async_script(
        """
        const url = arguments[0];
        const done = arguments[arguments.length - 1];
        const requestUrl = new URL(url, window.location.href);
        requestUrl.searchParams.set('_nintex_ts', Date.now().toString());
        fetch(requestUrl.toString(), {
            credentials: 'include',
            cache: 'no-store',
            headers: {'Cache-Control': 'no-cache', 'Pragma': 'no-cache'}
        })
          .then(async response => done({status: response.status, text: await response.text()}))
          .catch(error => done({status: 0, text: String(error)}));
        """,
        url,
    )
    if not isinstance(result, dict) or result.get("status") != 200:
        status = result.get("status") if isinstance(result, dict) else "desconocido"
        detail = result.get("text", "")[:300] if isinstance(result, dict) else str(result)
        raise RuntimeError(f"SharePoint respondió HTTP {status}: {detail}")
    return result["text"]


def _local_name(name: str) -> str:
    return name.rsplit("}", 1)[-1]


def _attribute(element, name: str) -> str | None:
    for key, value in element.attrib.items():
        if _local_name(key) == name:
            return value
    return None


def convertir_valor_sharepoint(value: str | None) -> str:
    if value is None:
        return ""
    match = re.match(r"^(?:string|float|datetime|boolean|number|error);#(.*)$", value, re.DOTALL)
    if match:
        value = match.group(1)
    if ";#" in value:
        parts = value.split(";#")
        if parts and re.fullmatch(r"\d+", parts[0]):
            parts = [part for index, part in enumerate(parts) if index % 2 == 1]
        value = "; ".join(part for part in parts if part)
    return value.strip()


def _item_url(attrs: dict[str, str], query_url: str, nombre: str) -> str:
    absolute = attrs.get("ows_EncodedAbsUrl")
    if absolute:
        return absolute
    parts = urlsplit(query_url)
    origin = f"{parts.scheme}://{parts.netloc}"
    for key in ("ows_ServerUrl", "ows_FileRef"):
        value = attrs.get(key)
        if value:
            value = value.split(";#", 1)[-1]
            return origin + "/" + quote(value.lstrip("/"), safe="/%")
    root = parse_qs(parts.query).get("RootFolder", [""])[0]
    if root:
        return origin + quote(root.rstrip("/"), safe="/%") + "/" + quote(nombre, safe="")
    return ""


def parsear_items(xml_text: str, query_url: str) -> tuple[list[dict[str, str]], list[str]]:
    root = ET.fromstring(xml_text.encode("utf-8"))
    columns: list[tuple[str, str]] = []
    for element in root.iter():
        if _local_name(element.tag) != "AttributeType":
            continue
        if (_attribute(element, "hidden") or "").lower() == "true":
            continue
        internal = element.attrib.get("name", "")
        title = element.attrib.get(f"{{{NS_RS}}}name") or internal
        if internal:
            columns.append((internal, title))

    rows: list[dict[str, str]] = []
    for element in root.iter():
        if _local_name(element.tag) != "row":
            continue
        row = {
            title: convertir_valor_sharepoint(element.attrib.get(internal))
            for internal, title in columns
        }
        row["__url__"] = _item_url(element.attrib, query_url, row.get("Nombre", ""))
        rows.append(row)
    return rows, [title for _, title in columns]


def _find_column(columns: Iterable[str], exact_candidates: Iterable[str], contains: str) -> str:
    by_normalized = {normalizar(column): column for column in columns}
    for candidate in exact_candidates:
        if normalizar(candidate) in by_normalized:
            return by_normalized[normalizar(candidate)]
    matches = [column for column in columns if contains in normalizar(column)]
    if len(matches) == 1:
        return matches[0]
    raise ValueError(
        f"No se pudo identificar la columna '{contains}'. Columnas disponibles: {list(columns)}"
    )


def obtener_pendientes(
    driver,
    query_url: str,
    logger: logging.Logger,
    estados: Iterable[str] | None = None,
) -> list[NintexItem]:
    xml_text = fetch_con_sesion(driver, query_url)
    rows, columns = parsear_items(xml_text, query_url)
    if not rows:
        logger.info("La vista de SharePoint no contiene registros.")
        return []

    estado_col = _find_column(
        columns,
        ["VF Estado", "WF Estado", "Estado", "Estado del flujo", "Workflow Status"],
        "estado",
    )
    servicio_col = _find_column(
        columns,
        ["CS Servicio", "Tipo de servicio", "Servicio"],
        "servicio",
    )
    nombre_col = _find_column(columns, ["Nombre", "Name"], "nombre")
    valores_estado = (
        estados
        if estados is not None
        else os.getenv("NINTEX_PENDING_STATES", "Enviado").split(",")
    )
    estados_objetivo = {
        normalizar(value)
        for value in valores_estado
        if value.strip()
    }
    servicios_objetivo = {
        normalizar(value)
        for value in os.getenv("NINTEX_SERVICE_VALUES", "Falla en el servicio").split(",")
        if value.strip()
    }
    conteo_estados = Counter(
        (row.get(estado_col, "") or "<vacío>").strip()
        for row in rows
    )
    conteo_servicios = Counter(
        (row.get(servicio_col, "") or "<vacío>").strip()
        for row in rows
        if normalizar(row.get(estado_col, "")) in estados_objetivo
    )
    logger.info("Estados objetivo configurados: %s", sorted(estados_objetivo))
    logger.info(
        "Valores reales encontrados en %s: %s",
        estado_col,
        dict(conteo_estados.most_common()),
    )
    logger.info("Servicios objetivo configurados: %s", sorted(servicios_objetivo))
    logger.info(
        "Valores reales encontrados en %s para los estados objetivo: %s",
        servicio_col,
        dict(conteo_servicios.most_common()),
    )

    # El filtro de antigüedad aplica solo a la cola principal (estados pendientes),
    # no a la recuperación de cierres de casos ya procesados.
    max_dias = env_int("NINTEX_MAX_AGE_DAYS", 7) if estados is None else 0
    if estados is None:
        if max_dias > 0:
            logger.info("Antigüedad máxima permitida: %d días (según la fecha del nombre).", max_dias)
        else:
            logger.info("Filtro de antigüedad desactivado (NINTEX_MAX_AGE_DAYS=0).")
    omitidos_antiguos = 0

    items: list[NintexItem] = []
    seen: set[str] = set()
    for row in rows:
        estado = row.get(estado_col, "")
        if normalizar(estado) not in estados_objetivo:
            continue
        servicio = row.get(servicio_col, "")
        if normalizar(servicio) not in servicios_objetivo:
            continue
        nombre = row.get(nombre_col, "")
        url = row.get("__url__", "")
        if not nombre or not url:
            logger.warning("Registro pendiente sin Nombre o URL; se omite: %s", row)
            continue
        reciente, fecha = es_reciente(nombre, max_dias)
        if not reciente:
            omitidos_antiguos += 1
            if fecha is None:
                logger.warning(
                    "OMITIDO (sin fecha reconocible en el nombre) | %s | revisar manualmente",
                    nombre,
                )
            else:
                logger.warning(
                    "OMITIDO (antigüedad %d días > %d) | %s | creado %s | revisar manualmente",
                    (datetime.now() - fecha).days,
                    max_dias,
                    nombre,
                    fecha.strftime("%d/%m/%Y %H:%M"),
                )
            continue
        key = canonical_url(url)
        if key not in seen:
            seen.add(key)
            items.append(
                NintexItem(
                    nombre=nombre,
                    url=url,
                    estado=estado,
                    servicio=servicio,
                )
            )
    logger.info(
        "Vista consultada: %d registros totales, %d pendientes "
        "(estado: %s; servicio: %s).",
        len(rows),
        len(items),
        estado_col,
        servicio_col,
    )
    if omitidos_antiguos:
        logger.warning(
            "%d caso(s) omitido(s) por antigüedad o fecha no reconocible. "
            "No se procesan automáticamente.",
            omitidos_antiguos,
        )
    return items


def buscar_adjuntos_excel(driver) -> list[dict[str, object]]:
    return driver.execute_script(
        r"""
        const norm = value => (value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
            .replace(/\s+/g, ' ').trim().toLowerCase();
        const isExcel = value => /\.(xlsx|xlsm|xlsb|xls)(?:$|[?#])/i.test(value || '');
        const anchors = Array.from(document.querySelectorAll('a[href]'));
        const labels = Array.from(document.querySelectorAll('label, span, div, td'))
            .filter(element => {
                const text = norm(element.innerText);
                return text.includes('adjuntar plantilla') || text.includes('ajuntar plantilla');
            });
        return anchors
            .filter(anchor => isExcel(anchor.href) || isExcel(anchor.textContent))
            .map(anchor => {
                let near = false;
                for (const label of labels) {
                    let scope = label;
                    for (let i = 0; i < 7 && scope; i++, scope = scope.parentElement) {
                        if (scope.contains(anchor)) { near = true; break; }
                    }
                    if (near) break;
                }
                return {href: anchor.href, text: (anchor.textContent || '').trim(), near: near};
            });
        """
    ) or []


def buscar_control_excel_visual(driver) -> dict[str, object] | None:
    """Localiza controles Nintex que muestran el archivo sin un enlace href.

    Se elige el nombre de Excel visualmente más cercano a la etiqueta
    "Adjuntar plantilla", evitando la plantilla de ejemplo mostrada arriba.
    """
    return driver.execute_script(
        r"""
        const norm = value => (value || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '')
            .replace(/\s+/g, ' ').trim().toLowerCase();
        const isExcel = value => /\.(xlsx|xlsm|xlsb|xls)(?:$|\s|[?#])/i.test(value || '');
        const visible = element => {
            const style = window.getComputedStyle(element);
            const rect = element.getBoundingClientRect();
            return style.display !== 'none' && style.visibility !== 'hidden' &&
                rect.width > 0 && rect.height > 0;
        };
        const elements = Array.from(document.querySelectorAll('body *')).filter(visible);
        const labels = elements.filter(element => {
            const text = norm(element.innerText).replace(/:$/, '');
            return text === 'adjuntar plantilla' || text === 'ajuntar plantilla';
        });
        if (!labels.length) return null;
        labels.sort((a, b) => (a.innerText || '').length - (b.innerText || '').length);
        const label = labels[0];
        const candidates = elements.filter(element => {
            const text = (element.innerText || '').trim();
            if (!isExcel(text)) return false;
            return !Array.from(element.children).some(child => isExcel((child.innerText || '').trim()));
        });
        if (!candidates.length) {
            return {element: null, text: '', candidates: []};
        }
        const labelRect = label.getBoundingClientRect();
        const scored = candidates.map(element => {
            const rect = element.getBoundingClientRect();
            const vertical = Math.abs(rect.top - labelRect.top);
            const horizontal = Math.abs(rect.left - labelRect.right);
            return {element, score: vertical * 10 + horizontal, text: (element.innerText || '').trim()};
        }).sort((a, b) => a.score - b.score);
        const best = scored[0];
        const clickable = best.element.closest(
            'a, button, input, [onclick], [role="link"], [role="button"]'
        ) || best.element;
        return {
            element: clickable,
            text: best.text,
            candidates: scored.map(item => item.text),
            html: (clickable.outerHTML || '').slice(0, 2000)
        };
        """
    )


def seleccionar_adjunto(candidates: list[dict[str, object]]) -> dict[str, object]:
    unique: dict[str, dict[str, object]] = {}
    for candidate in candidates:
        href = str(candidate.get("href", ""))
        if href:
            unique[canonical_url(href)] = candidate
    candidates = list(unique.values())
    near = [candidate for candidate in candidates if candidate.get("near")]
    if len(near) == 1:
        return near[0]
    if len(candidates) == 1:
        return candidates[0]
    if not candidates:
        raise RuntimeError("No se encontró un Excel adjunto en 'Adjuntar plantilla'.")
    names = [str(candidate.get("text") or candidate.get("href")) for candidate in candidates]
    raise RuntimeError(f"Se encontraron varios Excel y no es seguro elegir uno: {names}")


def descargar_adjunto(
    driver,
    item: NintexItem,
    item_dir: Path,
    logger: logging.Logger,
) -> Path:
    from selenium.common.exceptions import TimeoutException
    from selenium.webdriver.common.action_chains import ActionChains
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support import expected_conditions as EC
    from selenium.webdriver.support.ui import WebDriverWait

    item_dir.mkdir(parents=True, exist_ok=True)
    configurar_descargas(driver, item_dir)
    driver.get(item.url)
    esperar_pagina(driver)
    time.sleep(3)

    existentes = {path for path in item_dir.iterdir() if path.is_file()}
    downloaded = None

    def aceptar_alerta_descarga(timeout: int) -> bool:
        try:
            alert = WebDriverWait(driver, timeout).until(EC.alert_is_present())
            logger.info("Alerta de seguridad de descarga detectada; aceptando con OK.")
            alert.accept()
            return True
        except TimeoutException:
            return False

    anchor_candidates = buscar_adjuntos_excel(driver)
    if anchor_candidates:
        candidate = seleccionar_adjunto(anchor_candidates)
        href = str(candidate["href"])
        logger.info("Adjunto seleccionado mediante enlace: %s", candidate.get("text") or href)
        clicked = False
        for anchor in driver.find_elements(By.CSS_SELECTOR, "a[href]"):
            anchor_href = driver.execute_script(
                "return arguments[0].href || arguments[0].getAttribute('href') || '';",
                anchor,
            )
            if canonical_url(anchor_href or "") == canonical_url(href):
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", anchor)
                driver.execute_script("arguments[0].click();", anchor)
                clicked = True
                break
        if not clicked:
            driver.execute_script("window.location.href = arguments[0];", href)
    else:
        visual = buscar_control_excel_visual(driver)
        if not visual or visual.get("element") is None:
            details = visual.get("candidates", []) if visual else []
            raise RuntimeError(
                "No se encontró el Excel del control 'Adjuntar plantilla'. "
                f"Candidatos visibles: {details}"
            )
        control = visual["element"]
        logger.info("Adjunto visual seleccionado: %s", visual.get("text"))
        logger.info("Elemento Nintex seleccionado: %s", visual.get("html"))
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", control)
        time.sleep(0.5)
        click_attempts = env_int("NINTEX_DOWNLOAD_CLICK_ATTEMPTS", 3)
        full_timeout = env_int("NINTEX_DOWNLOAD_TIMEOUT", 120)
        retry_wait = env_int("NINTEX_DOWNLOAD_RETRY_WAIT", 8)
        alert_wait = env_int("NINTEX_DOWNLOAD_ALERT_TIMEOUT", 5)
        last_error = None
        for attempt in range(1, click_attempts + 1):
            try:
                if attempt == 1:
                    ActionChains(driver).move_to_element(control).pause(0.5).double_click().perform()
                    logger.info("Doble clic físico realizado sobre el adjunto.")
                elif attempt == 2:
                    ActionChains(driver).move_to_element(control).click().pause(0.8).double_click().perform()
                    logger.info("Adjunto seleccionado y doble clic repetido (intento 2).")
                else:
                    driver.execute_script(
                        "arguments[0].dispatchEvent(new MouseEvent('dblclick', "
                        "{bubbles:true, cancelable:true, view:window}));",
                        control,
                    )
                    logger.info("Evento alternativo de doble clic enviado (intento %d).", attempt)
            except Exception as exc:
                last_error = exc
                logger.warning("Falló la interacción con el adjunto en intento %d: %s", attempt, exc)
                continue

            if not aceptar_alerta_descarga(alert_wait):
                logger.info("El intento %d no mostró alerta de descarga.", attempt)
            wait_for_file = full_timeout if attempt == click_attempts else retry_wait
            try:
                downloaded = esperar_descarga(item_dir, existentes, wait_for_file)
                break
            except TimeoutError as exc:
                last_error = exc
                if attempt < click_attempts:
                    logger.warning(
                        "No se detectó el archivo tras el intento %d; se reintentará el adjunto.",
                        attempt,
                    )

        if downloaded is None:
            raise TimeoutError(
                f"No se pudo descargar el adjunto después de {click_attempts} intentos."
            ) from last_error

    if downloaded is None:
        if not aceptar_alerta_descarga(env_int("NINTEX_DOWNLOAD_ALERT_TIMEOUT", 10)):
            logger.info("La descarga no mostró una alerta de confirmación.")
        downloaded = esperar_descarga(
            item_dir,
            existentes,
            env_int("NINTEX_DOWNLOAD_TIMEOUT", 120),
        )
    if downloaded.suffix.lower() not in EXCEL_EXTENSIONS:
        raise RuntimeError(f"El adjunto descargado no es un Excel válido: {downloaded.name}")
    logger.info("Excel descargado: %s", downloaded)
    return downloaded


def ejecutar_automatizacion(excel_path: Path, logger: logging.Logger) -> None:
    script = Path(os.getenv("OCC_AUTOMATION_SCRIPT", str(DEFAULT_AUTOMATION_SCRIPT))).resolve()
    if not script.exists():
        raise FileNotFoundError(f"No existe la automatización OCC: {script}")

    env = os.environ.copy()
    env["ARCHIVO_EXCEL"] = str(excel_path.resolve())
    numeric_threads = os.getenv("OCC_NUMERIC_THREADS", "1").strip() or "1"
    for variable in (
        "OPENBLAS_NUM_THREADS",
        "OMP_NUM_THREADS",
        "MKL_NUM_THREADS",
        "NUMEXPR_NUM_THREADS",
        "VECLIB_MAXIMUM_THREADS",
    ):
        env[variable] = numeric_threads
    timeout = env_int("OCC_PROCESS_TIMEOUT", 7200)
    logger.info(
        "Ejecutando automatización OCC para: %s (hilos numéricos: %s)",
        excel_path.name,
        numeric_threads,
    )
    process = subprocess.run(
        [sys.executable, "-u", str(script)],
        cwd=str(PROJECT_DIR),
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        errors="replace",
        timeout=timeout,
    )
    if process.stdout.strip():
        logger.info("Salida de la automatización:\n%s", process.stdout.strip())
    if process.stderr.strip():
        logger.warning("Salida de error de la automatización:\n%s", process.stderr.strip())
    if process.returncode != 0:
        raise RuntimeError(
            f"La automatización OCC terminó con código {process.returncode}. "
            "El formulario no será aprobado."
        )
    logger.info("Automatización OCC finalizada correctamente.")


def _texto_control(driver, element) -> str:
    return driver.execute_script(
        """
        const e = arguments[0];
        const id = e.id;
        const label = id ? Array.from(document.querySelectorAll('label'))
            .find(candidate => candidate.htmlFor === id) : null;
        const parent = e.closest('td, div, span, li');
        // Texto inmediatamente posterior al radio (InfoPath suele dibujar la
        // etiqueta como texto o span hermano, sin <label for>). Se detiene en
        // el siguiente input para no mezclar la etiqueta de otra opción.
        const siguiente = [];
        let start = e;
        if (e.parentElement && e.parentElement.children.length === 1) start = e.parentElement;
        let node = start.nextSibling;
        let steps = 0;
        while (node && steps < 6) {
            if (node.nodeType === 1 && (node.matches('input') || node.querySelector('input'))) break;
            const text = (node.textContent || '').trim();
            if (text) siguiente.push(text);
            node = node.nextSibling;
            steps += 1;
        }
        return [e.value, e.name, e.id, label && label.innerText, siguiente.join(' '),
                parent && parent.innerText]
            .filter(Boolean).join(' ');
        """,
        element,
    )


def seleccionar_aprobar(driver, logger: logging.Logger) -> None:
    from selenium.webdriver.common.action_chains import ActionChains
    from selenium.webdriver.common.by import By

    tokens = [
        normalizar(value)
        for value in os.getenv("NINTEX_APPROVE_VALUES", "APROBAR,APROBADO").split(",")
        if value.strip()
    ]
    radios = [
        radio
        for radio in driver.find_elements(By.CSS_SELECTOR, "input[type='radio']")
        if radio.is_displayed() and radio.is_enabled()
    ]
    matches = []
    descriptions: list[str] = []
    for radio in radios:
        description = _texto_control(driver, radio)
        descriptions.append(description)
        normalized = normalizar(description)
        if any(re.search(rf"\b{re.escape(token)}\b", normalized) for token in tokens):
            matches.append(radio)

    if len(matches) == 1:
        selected = matches[0]
    elif len(matches) > 1:
        raise RuntimeError("Se encontraron varios radios que parecen ser APROBAR/APROBADO.")
    else:
        response_radios = [
            radio
            for radio in radios
            if "respuesta" in normalizar(
                driver.execute_script(
                    "return arguments[0].name || arguments[0].getAttribute('name') || '';",
                    radio,
                )
            )
        ]
        if len(response_radios) >= 2:
            selected = response_radios[0]
            logger.warning(
                "No se encontró la etiqueta APROBAR; se usa el primer radio de Respuesta como compatibilidad."
            )
            logger.warning("Radios visibles encontrados (para diagnóstico): %s", descriptions)
        else:
            raise RuntimeError(
                f"No se pudo identificar el radio APROBAR. Radios visibles: {descriptions}"
            )

    selected_info = driver.execute_script(
        "return {id: arguments[0].id || '', name: arguments[0].name || '', "
        "value: arguments[0].value || '', html: (arguments[0].outerHTML || '').slice(0, 1000)};",
        selected,
    )
    logger.info("Control APROBAR seleccionado: %s", selected_info)
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", selected)
    try:
        ActionChains(driver).move_to_element(selected).pause(0.3).click().perform()
    except Exception as exc:
        logger.warning("Falló el clic físico en APROBAR (%s); se usará clic nativo.", exc)
        selected.click()
    driver.execute_script(
        "arguments[0].dispatchEvent(new Event('input', {bubbles:true}));"
        "arguments[0].dispatchEvent(new Event('change', {bubbles:true}));",
        selected,
    )
    if not selected.is_selected():
        raise RuntimeError("El radio APROBAR no quedó seleccionado.")
    logger.info("Opción APROBAR/APROBADO seleccionada.")


def enviar_formulario(driver, logger: logging.Logger, despues_de=None) -> None:
    from selenium.common.exceptions import NoAlertPresentException
    from selenium.webdriver.common.action_chains import ActionChains
    from selenium.webdriver.common.by import By

    tokens = {
        normalizar(value)
        for value in os.getenv("NINTEX_SEND_VALUES", "ENVIAR").split(",")
        if value.strip()
    }
    controls = []
    for element in driver.find_elements(By.CSS_SELECTOR, "input[type='button'], input[type='submit'], button"):
        if not element.is_displayed() or not element.is_enabled():
            continue
        text = driver.execute_script(
            "return arguments[0].value || arguments[0].innerText || '';",
            element,
        )
        if normalizar(text) in tokens:
            controls.append(element)
    if despues_de is not None and len(controls) > 1:
        posteriores = [
            element
            for element in controls
            if driver.execute_script(
                "return Boolean(arguments[0].compareDocumentPosition(arguments[1]) "
                "& Node.DOCUMENT_POSITION_FOLLOWING);",
                despues_de,
                element,
            )
        ]
        if posteriores:
            controls = posteriores[:1]
    if len(controls) != 1:
        raise RuntimeError(f"Se esperó un botón ENVIAR y se encontraron {len(controls)}.")

    button = controls[0]
    button_info = driver.execute_script(
        "return {id: arguments[0].id || '', name: arguments[0].name || '', "
        "value: arguments[0].value || '', html: (arguments[0].outerHTML || '').slice(0, 1000)};",
        button,
    )
    logger.info("Control ENVIAR seleccionado: %s", button_info)
    old_url = driver.current_url
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", button)
    try:
        ActionChains(driver).move_to_element(button).pause(0.3).click().perform()
    except Exception as exc:
        logger.warning("Falló el clic físico en ENVIAR (%s); se usará clic nativo.", exc)
        try:
            button.click()
        except Exception:
            driver.execute_script("arguments[0].click();", button)
    logger.info("Botón ENVIAR presionado.")

    deadline = time.time() + env_int("NINTEX_SUBMIT_TIMEOUT", 60)
    while time.time() < deadline:
        try:
            alert = driver.switch_to.alert
            logger.info("Alerta de Nintex: %s", alert.text)
            alert.accept()
            return
        except NoAlertPresentException:
            pass
        try:
            if driver.current_url != old_url or not button.is_displayed():
                return
        except Exception:
            return
        time.sleep(1)
    logger.warning("No hubo señal visual de navegación después de ENVIAR; se verificará la vista.")


def aprobar_item(driver, item: NintexItem, logger: logging.Logger) -> None:
    logger.info("Abriendo formulario para aprobación: %s", item.url)
    driver.get(item.url)
    esperar_pagina(driver)
    time.sleep(3)
    seleccionar_aprobar(driver, logger)
    enviar_formulario(driver, logger)


def _buscar_comentario_cierre(driver):
    return driver.execute_script(
        r"""
        const norm = value => (value || '').normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .replace(/\s+/g, ' ').trim().toLowerCase();
        const visible = element => {
            const style = window.getComputedStyle(element);
            const rect = element.getBoundingClientRect();
            return style.display !== 'none' && style.visibility !== 'hidden'
                && rect.width > 0 && rect.height > 0 && !element.disabled;
        };
        const ownText = element => norm(Array.from(element.childNodes)
            .filter(node => node.nodeType === Node.TEXT_NODE)
            .map(node => node.textContent).join(' '));
        const sections = Array.from(document.querySelectorAll('body *'))
            .filter(element => {
                const text = ownText(element) || norm(element.innerText);
                return text.includes('cierre de atencion') && text.length <= 100;
            });
        if (!sections.length) return null;
        sections.sort((a, b) => {
            const aText = (ownText(a) || norm(a.innerText)).length;
            const bText = (ownText(b) || norm(b.innerText)).length;
            return aText - bText;
        });
        const section = sections[0];
        const fields = Array.from(document.querySelectorAll(
            "textarea, input[type='text'], input:not([type])"
        )).filter(element => visible(element) && Boolean(
            section.compareDocumentPosition(element) & Node.DOCUMENT_POSITION_FOLLOWING
        ));
        if (!fields.length) return null;
        const scored = fields.map((element, index) => {
            const rowText = norm(element.closest('tr')?.innerText || '');
            const parentText = norm(element.parentElement?.innerText || '');
            let score = 0;
            if (rowText.includes('comentario')) score += 100;
            if (parentText.includes('comentario')) score += 50;
            if (element.tagName.toLowerCase() === 'textarea') score += 20;
            return {element, score, index};
        });
        scored.sort((a, b) => b.score - a.score || a.index - b.index);
        return scored[0].element;
        """
    )


def cerrar_atencion(driver, item: NintexItem, logger: logging.Logger) -> None:
    comentario = os.getenv("NINTEX_CLOSE_COMMENT", "finalizado").strip() or "finalizado"
    logger.info("Abriendo formulario para Cierre de atención: %s", item.url)
    driver.get(item.url)
    esperar_pagina(driver)
    time.sleep(3)
    field = _buscar_comentario_cierre(driver)
    if field is None:
        raise RuntimeError(
            "No se encontró el campo Comentarios posterior a 'Cierre de atención'."
        )
    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", field)
    field.click()
    field.clear()
    field.send_keys(comentario)
    driver.execute_script(
        "arguments[0].dispatchEvent(new Event('input', {bubbles:true}));"
        "arguments[0].dispatchEvent(new Event('change', {bubbles:true}));"
        "arguments[0].dispatchEvent(new Event('blur', {bubbles:true}));",
        field,
    )
    value = driver.execute_script("return arguments[0].value || '';", field)
    if value.strip() != comentario:
        raise RuntimeError(
            f"El comentario de cierre no quedó registrado. Valor observado: {value!r}"
        )
    logger.info("Comentario de Cierre de atención escrito: %s", comentario)
    enviar_formulario(driver, logger, despues_de=field)


def obtener_estado_item(driver, query_url: str, item: NintexItem) -> str | None:
    xml_text = fetch_con_sesion(driver, query_url)
    rows, columns = parsear_items(xml_text, query_url)
    if not rows:
        return None
    estado_col = _find_column(
        columns,
        ["VF Estado", "WF Estado", "Estado", "Estado del flujo", "Workflow Status"],
        "estado",
    )
    target = canonical_url(item.url)
    for row in rows:
        if canonical_url(row.get("__url__", "")) == target:
            return row.get(estado_col, "")
    return None


def confirmar_estado_item(
    driver,
    query_url: str,
    item: NintexItem,
    estados_esperados: Iterable[str],
    etapa: str,
    logger: logging.Logger,
) -> str | None:
    attempts = env_int("NINTEX_STATE_CONFIRM_ATTEMPTS", 12)
    wait_seconds = env_int("NINTEX_CONFIRM_INTERVAL", 5)
    expected = {normalizar(value) for value in estados_esperados if value.strip()}
    for attempt in range(1, attempts + 1):
        time.sleep(wait_seconds)
        current = obtener_estado_item(driver, query_url, item)
        if current is not None and normalizar(current) in expected:
            logger.info("%s confirmada. Estado actual: %s", etapa, current)
            return current
        logger.warning(
            "%s aún no confirmada. Estado actual: %s (verificación %d/%d).",
            etapa,
            current or "no encontrado",
            attempt,
            attempts,
        )
    return None


def _item_work_dir(item: NintexItem) -> Path:
    stem = Path(item.nombre).stem
    identifier = re.sub(r"[^A-Za-z0-9_-]", "_", stem)[:50]
    return INBOX_DIR / f"{datetime.now():%Y%m%d_%H%M%S}_{nombre_seguro(identifier)}"


def limpiar_estado_resuelto(state: dict, active: list[NintexItem], logger: logging.Logger) -> None:
    active_keys = {canonical_url(item.url) for item in active}
    resolved = [key for key in state if key not in active_keys]
    for key in resolved:
        logger.info("Eliminando estado local de un caso que ya no está activo: %s", key)
        state.pop(key, None)
    if resolved:
        guardar_estado(state)


def ejecutar(args: argparse.Namespace) -> int:
    cargar_env_local()
    logger, log_path = configurar_logger()
    logger.info("INICIO DE AUTOMATIZACIÓN NINTEX OCC")
    logger.info("Log: %s", log_path)
    logger.info("Directorio del proyecto: %s", PROJECT_DIR)

    WORK_DIR.mkdir(parents=True, exist_ok=True)
    INBOX_DIR.mkdir(parents=True, exist_ok=True)
    driver = None
    failures = 0
    processed = 0
    attempted_this_run: set[str] = set()
    try:
        with bloqueo_instancia(LOCK_FILE):
            driver = crear_driver(WORK_DIR, logger)
            list_url = os.getenv("NINTEX_URL", DEFAULT_NINTEX_URL).strip()
            query_url = obtener_url_consulta(driver, list_url, WORK_DIR, logger)
            state = cargar_estado()
            close_states = env_list("NINTEX_CLOSE_STATES", "Pendiente Cierre")
            final_states = env_list("NINTEX_FINAL_STATES", "Finalizado")

            if args.cerrar_item:
                closing = obtener_pendientes(
                    driver,
                    query_url,
                    logger,
                    estados=close_states,
                )
                identifier = normalizar(args.cerrar_item)
                matches = [
                    item
                    for item in closing
                    if identifier in {
                        normalizar(item.nombre),
                        normalizar(item.url),
                    }
                ]
                if len(matches) != 1:
                    raise RuntimeError(
                        f"Se esperaba un caso en Pendiente Cierre para {args.cerrar_item!r} "
                        f"y se encontraron {len(matches)}."
                    )
                item = matches[0]
                cerrar_atencion(driver, item, logger)
                if not confirmar_estado_item(
                    driver,
                    query_url,
                    item,
                    final_states,
                    "Cierre de atención",
                    logger,
                ):
                    raise RuntimeError(
                        "Se envió el Cierre de atención, pero no se confirmó el estado Finalizado."
                    )
                state.pop(canonical_url(item.url), None)
                guardar_estado(state)
                logger.info("CASO FINALIZADO | %s", item.nombre)
                return 0

            while True:
                pending = obtener_pendientes(driver, query_url, logger)
                closing = obtener_pendientes(
                    driver,
                    query_url,
                    logger,
                    estados=close_states,
                )
                limpiar_estado_resuelto(state, pending + closing, logger)
                closing_recovery = [
                    item
                    for item in closing
                    if state.get(canonical_url(item.url), {}).get("automation_success")
                ]
                ordered = closing_recovery + pending
                candidates = []
                candidate_keys: set[str] = set()
                for item in ordered:
                    key = canonical_url(item.url)
                    if key in attempted_this_run or key in candidate_keys:
                        continue
                    candidate_keys.add(key)
                    candidates.append(item)
                candidates = [
                    item
                    for item in candidates
                    if canonical_url(item.url) not in attempted_this_run
                ]
                if args.item:
                    candidates = [item for item in candidates if coincide_item(item, args.item)]
                    if not candidates and not attempted_this_run:
                        raise RuntimeError(
                            f"El caso {args.item!r} no está en la cola a atender "
                            "(VF Estado/CS Servicio configurados) ni como cierre recuperable. "
                            "Revisa el nombre con --solo-listar."
                        )
                if not candidates:
                    break

                if args.solo_listar:
                    if args.item:
                        logger.info("Filtro --item activo: %s", args.item)
                        pending = [item for item in pending if coincide_item(item, args.item)]
                        closing_recovery = [
                            item for item in closing_recovery if coincide_item(item, args.item)
                        ]
                    for item in pending:
                        logger.info(
                            "PENDIENTE | %s | Estado: %s | Servicio: %s | %s",
                            item.nombre,
                            item.estado,
                            item.servicio,
                            item.url,
                        )
                    for item in closing_recovery:
                        logger.info(
                            "CIERRE RECUPERABLE | %s | Estado: %s | Servicio: %s | %s",
                            item.nombre,
                            item.estado,
                            item.servicio,
                            item.url,
                        )
                    return 0

                if args.max_items and len(attempted_this_run) >= args.max_items:
                    logger.info("Se alcanzó el máximo solicitado de %d casos.", args.max_items)
                    break

                item = candidates[0]
                key = canonical_url(item.url)
                attempted_this_run.add(key)
                logger.info("=" * 72)
                logger.info(
                    "ATENDIENDO | %s | Estado: %s | Servicio: %s",
                    item.nombre,
                    item.estado,
                    item.servicio,
                )
                try:
                    previous = state.get(key, {})
                    in_closing = normalizar(item.estado) in {
                        normalizar(value) for value in close_states
                    }
                    if in_closing:
                        logger.info(
                            "El caso ya está en Pendiente Cierre; se reintentará "
                            "únicamente el Cierre de atención."
                        )
                        state[key] = {
                            **previous,
                            **asdict(item),
                            "automation_success": True,
                            "approval_success": True,
                        }
                        guardar_estado(state)
                    elif previous.get("automation_success"):
                        logger.info(
                            "La automatización OCC ya terminó en una ejecución anterior; "
                            "se reintentará únicamente la aprobación Nintex."
                        )
                    else:
                        item_dir = _item_work_dir(item)
                        excel_path = descargar_adjunto(driver, item, item_dir, logger)
                        ejecutar_automatizacion(excel_path, logger)
                        state[key] = {
                            **asdict(item),
                            "automation_success": True,
                            "excel_path": str(excel_path),
                            "processed_at": datetime.now().isoformat(timespec="seconds"),
                        }
                        guardar_estado(state)

                    if args.sin_aprobar and not in_closing:
                        logger.warning("Modo --sin-aprobar: el formulario no será modificado.")
                        processed += 1
                        continue

                    if not in_closing:
                        aprobar_item(driver, item, logger)
                        approval_state = confirmar_estado_item(
                            driver,
                            query_url,
                            item,
                            close_states,
                            "Aprobación",
                            logger,
                        )
                        if not approval_state:
                            raise RuntimeError(
                                "Se envió la aprobación, pero no se confirmó Pendiente Cierre. "
                                "El procesamiento queda guardado para reanudar sin repetir Oracle/SFTP."
                            )
                        state[key] = {
                            **state.get(key, {}),
                            "approval_success": True,
                            "approved_at": datetime.now().isoformat(timespec="seconds"),
                            "approval_state": approval_state,
                        }
                        guardar_estado(state)

                    cerrar_atencion(driver, item, logger)
                    if not confirmar_estado_item(
                        driver,
                        query_url,
                        item,
                        final_states,
                        "Cierre de atención",
                        logger,
                    ):
                        raise RuntimeError(
                            "Se envió el Cierre de atención, pero no se confirmó Finalizado. "
                            "El estado local permite reintentar solo el cierre."
                        )
                    state.pop(key, None)
                    guardar_estado(state)
                    processed += 1
                    logger.info("CASO FINALIZADO | %s", item.nombre)
                except Exception:
                    failures += 1
                    logger.exception("ERROR atendiendo %s. El caso no se marcará como completado.", item.nombre)
                    try:
                        screenshot = log_path.parent / f"error_nintex_{datetime.now():%Y%m%d_%H%M%S}.png"
                        driver.save_screenshot(str(screenshot))
                        logger.info("Captura del error: %s", screenshot)
                    except Exception:
                        logger.warning("No se pudo guardar una captura del navegador.")

            logger.info(
                "FIN DE COLA | %d casos completados | %d errores en esta ejecución",
                processed,
                failures,
            )
            return 1 if failures else 0
    except Exception:
        logger.exception("ERROR CRÍTICO EN LA AUTOMATIZACIÓN NINTEX OCC")
        return 2
    finally:
        if driver is not None:
            try:
                driver.quit()
            except Exception:
                pass
        logger.info("FIN DE AUTOMATIZACIÓN NINTEX OCC")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="Atiende automáticamente Reportes de OCCs en Nintex.")
    parser.add_argument(
        "--solo-listar",
        action="store_true",
        help="Consulta y muestra la cola sin descargar, ejecutar ni aprobar.",
    )
    parser.add_argument(
        "--sin-aprobar",
        action="store_true",
        help="Descarga y procesa, pero no modifica el formulario Nintex.",
    )
    parser.add_argument(
        "--max-items",
        type=int,
        default=0,
        help="Máximo de casos a atender; 0 procesa toda la cola.",
    )
    parser.add_argument(
        "--item",
        default="",
        metavar="NOMBRE_O_URL",
        help=(
            "Atiende únicamente este caso (nombre .xml, con o sin extensión, o su URL). "
            "Hace el flujo completo o reanuda desde la etapa guardada."
        ),
    )
    parser.add_argument(
        "--cerrar-item",
        default="",
        metavar="NOMBRE_O_URL",
        help=(
            "Completa únicamente Cierre de atención para un caso exacto que ya está "
            "en Pendiente Cierre; no ejecuta Oracle ni SFTP."
        ),
    )
    return parser


if __name__ == "__main__":
    raise SystemExit(ejecutar(build_parser().parse_args()))
