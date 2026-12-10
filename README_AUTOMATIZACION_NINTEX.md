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
   **APROBAR/APROBADO**, presiona **ENVIAR** y confirma que el formulario salió
   de la cola.
5. Si ocurre un error, no lo aprueba y continúa con el siguiente formulario.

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
pero la aprobación Nintex falló. En la siguiente ejecución se reintenta
únicamente la aprobación, evitando duplicar el procesamiento.

Los Excel descargados se conservan en `entradas_nintex` para trazabilidad.

