# Automatización diaria de Reporte de OCCs

`automatizar_nintex.py` atiende de forma secuencial los formularios que están
**Enviado** y cuyo campo **CS Servicio** es **Falla en el servicio** en la
biblioteca `ServiciosFacturacion`.

Por cada formulario:

1. Abre el enlace de la columna **Nombre**.
2. Descarga el Excel de **Adjuntar plantilla**.
3. Ejecuta `Atencion OCCs Postventa.py` entregándole la ruta en
   `ARCHIVO_EXCEL`.
4. Si el proceso Oracle/SFTP devuelve código 0, selecciona
   **APROBAR/APROBADO**, presiona **ENVIAR** y espera **Pendiente Cierre**.
5. Abre nuevamente el formulario, escribe **finalizado** en los comentarios de
   **Cierre de atención**, presiona **ENVIAR** y confirma **Finalizado**.
6. Si ocurre un error, conserva la etapa alcanzada para continuar sin repetir
   Oracle/SFTP ni la aprobación.

## Preparación del servidor

La ubicación esperada es:

`D:\AUTOMATIZACIONES\Ajustes Jhonatan ATC\Reporte de OCCs`

Desde una consola en esa carpeta:

```bat
python -m venv venv
venv\Scripts\python.exe -m pip install -r requirements.txt
copy .env.nintex.example .env.nintex
```

Instalar una versión de `msedgedriver.exe` compatible con Microsoft Edge y
ponerla junto a los scripts, o indicar su ruta mediante `MSEDGEDRIVER_PATH`.

La cuenta de Windows debe tener:

- acceso al portal `wfportalnintex`;
- permiso para leer la biblioteca y descargar adjuntos;
- permiso para aprobar los formularios;
- la credencial `BD_ODSCBIO` registrada en Windows Credential Manager;
- conectividad Oracle y SSH ya requerida por el proceso original.

## Validación progresiva

Primero consultar la cola sin hacer cambios:

```bat
Ejecutar_Reporte_OCCs.bat --solo-listar
```

Después descargar y ejecutar un solo caso, sin aprobarlo:

```bat
Ejecutar_Reporte_OCCs.bat --sin-aprobar --max-items 1
```

Finalmente probar un caso completo:

```bat
Ejecutar_Reporte_OCCs.bat --max-items 1
```

La ejecución normal procesa toda la cola:

```bat
Ejecutar_Reporte_OCCs.bat
```

## Task Scheduler

Crear una tarea diaria con estas opciones:

- **Programa/script:** ruta completa de `Ejecutar_Reporte_OCCs.bat`.
- **Iniciar en:** la carpeta `Reporte de OCCs`.
- **Usuario:** la cuenta corporativa que puede ingresar y aprobar en Nintex.
- **Ejecutar solo cuando el usuario haya iniciado sesión.**
- **No iniciar una nueva instancia** si la tarea anterior sigue ejecutándose.

El proceso también mantiene un bloqueo local para impedir ejecuciones
simultáneas.

## Recuperación ante errores

Los logs se escriben en `logs\nintex_occ_*.log`.

`estado_nintex.json` solo aparece si la carga Oracle/SFTP terminó correctamente
pero la aprobación o el cierre Nintex todavía no terminaron. En la siguiente
ejecución se reanuda únicamente la etapa pendiente, evitando duplicar el
procesamiento.

Para cerrar de forma segura un caso específico que ya estaba en
**Pendiente Cierre** antes de incorporar esta etapa:

```bat
Ejecutar_Reporte_OCCs.bat --cerrar-item C19264-2026-12-07T14_27_11.xml
```

Los Excel descargados se conservan en `entradas_nintex` para trazabilidad.


Para atender únicamente un caso específico (flujo completo, o reanudar desde la
etapa guardada si ya pasó por Oracle/SFTP):

```bat
Ejecutar_Reporte_OCCs.bat --item C19264-2026-07-13T14_35_31.xml
```

Se puede combinar con `--solo-listar` para comprobar primero que el caso está en
la cola, o con `--sin-aprobar` para procesarlo sin tocar el formulario.

## Antigüedad máxima de los casos

Por seguridad, la cola automática solo atiende casos creados en los últimos
`NINTEX_MAX_AGE_DAYS` días (por defecto 7), según la fecha del nombre del
formulario (por ejemplo `C19264-2026-12-07T14_27_11.xml` = 07/12/2026 14:27).
Los casos más antiguos o sin fecha reconocible aparecen en el log como
`OMITIDO` y deben revisarse manualmente. `NINTEX_MAX_AGE_DAYS=0` desactiva el
filtro (no recomendado para la ejecución diaria).

## Reprocesar un Excel sin tocar Nintex

Para volver a cargar Oracle y subir las tramas de un Excel ya descargado, sin
abrir ni modificar Nintex, ejecutar directamente la automatización original:

```powershell
$env:ARCHIVO_EXCEL = "RUTA\COMPLETA\DEL\ARCHIVO.xlsx"
$env:OPENBLAS_NUM_THREADS = "1"
.\venv\Scripts\python.exe -u ".\Atencion OCCs Postventa.py"
Remove-Item Env:ARCHIVO_EXCEL
```
