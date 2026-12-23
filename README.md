# Calendar Update (Bloomberg CDR)

Genera en **Descargas** la carpeta `Calendar Update <Mes>` y dentro el Word
`Calendar Update <Mes corto> <año>.docx`. Para cada uno de los 31 países busca
su código en CDR, copia la columna **Holidays/Events** (arrastra el mouse
sobre la lista y Bloomberg copia el texto; si no se copia nada, usa OCR), se queda con los
feriados del **mes siguiente**, toma captura de toda la pantalla y escribe:

```
Uruguay - Holiday code UY -

Dec 25 Christmas Day
[captura]
```

- Sin feriados: `Egypt - Holiday code EG - Nothing to update` + captura.
- Feriado en fin de semana: `Dec 26 Christmas Holiday - Saturday`.
- Si **todos** los feriados del mes caen en fin de semana, el encabezado dice
  `Nothing to update` y abajo se listan igual con Saturday/Sunday.

Si la lista no cabe en pantalla (ej. Indonesia), baja con la rueda del mouse
hasta pasar el mes siguiente y junta todo sin repetir fechas. En el Word va
la captura de la vista inicial y, si las fechas del mes siguiente aparecieron
solo después de bajar, también la captura en esa posición. Al terminar
regresa la lista arriba.

Al mismo tiempo genera `Calendar Update <Mes corto> <año>.csv` en la misma
carpeta, como el "CSV (MS-DOS)" de Excel: columnas `Entity` (vacía), `Code`
(código del Word), `Date` (mmddyy) y `Description` (nombre del feriado). Solo
van los feriados que caen entre lunes y viernes.

También guarda en `capturas/` cada captura y lo que leyó de la lista
(`XX_lista_N.txt` con el texto copiado, o `.png` si usó OCR), por si hay que
revisar algo.

## Instalación (una vez)

Windows 10/11 con Python 3.10+:

```
pip install -r requirements.txt
```

El OCR solo se usa de respaldo. Es el que trae Windows (no requiere instalar nada más).
Si Windows dice que falta el idioma, en PowerShell como admin:
`Add-WindowsCapability -Online -Name "Language.OCR~~~en-US~0.0.1.0"`.
Alternativa: instalar Tesseract y poner `"ocr": "tesseract"` en
`calendar_config.json`.

## Calibrar (una vez por PC)

1. Abre Bloomberg, escribe `CDR <GO>` en el panel y monitor que vas a usar.
2. Corre `python calibrate.py` y sigue las instrucciones: pones el mouse
   sobre el cuadro amarillo, el cuadro del año y las dos esquinas de la lista
   de feriados, y presionas Enter en la consola.
3. Al final prueba la lectura y guarda `prueba_lista.txt`: deben estar
   todas las fechas que se ven en pantalla.
4. Luego prueba el scroll: pon un país con lista larga (ej. `ID`) y presiona
   Enter. Te dice si la lista avanzó y si repitió al menos una fila (si se
   salta filas, baja `scroll_clicks`).

Repite la calibración si cambias resolución, escala de Windows o mueves el
panel de Bloomberg.

## Correr

Con CDR abierto en Bloomberg:

```
python calendar_update.py
```

Tienes 5 segundos para dejar Bloomberg al frente; no toques mouse ni teclado
mientras corre. Para abortar, mueve el mouse a una esquina de la pantalla.

Opciones:

- `--paises UR,CZ` solo esos países (sirve código Word o Bloomberg).
- `--fecha 2026-11-04` simula que hoy es otra fecha (cambia mes y nombres).
- `--probar-ocr imagen.png` solo prueba el OCR sobre una imagen guardada.
- `--espera 10` segundos antes de empezar.
- `--csv-excel` escribe la fecha del CSV como `="010127"` para que Excel no
  le quite el cero al abrirlo con doble clic (el archivo crudo lleva esa
  fórmula; no usarlo si el CSV se sube directo a otro sistema).

Si en diciembre el mes siguiente es enero del año próximo, el script escribe
el año nuevo en el cuadro del año de CDR antes de leer la lista.

## Comprobación del país

Después de escribir cada código, el script copia lo que quedó en el cuadro
amarillo. Si CDR muestra otro país (ej. `SE` en vez de `SI`), lo escribe de
nuevo más despacio, hasta `country_attempts` veces (3). Si aun así no queda:

- en el Word sale `REVISAR: CDR quedó en SE, no en SI` con la captura,
- no se agrega nada de ese país al CSV, y
- aparece en `REVISAR` al final de la corrida.

Si no logra copiar el cuadro, sigue normal y al final lista los países que
hay que comparar a ojo en las capturas. Para escribir más lento desde el
primer intento, sube `key_interval` y `wait_before_enter` en
`calendar_config.json`.

En CDR se escribe el código de Bloomberg (`PD`, `SI`, `SO`); en el Word y el
CSV va el código del Word (`PL`, `SG`, `SK`).

## Velocidad

Por defecto no espera tiempos fijos: después de escribir el país mira la
lista y sigue en cuanto Bloomberg la redibuja y se queda quieta
`settle_time` segundos (máximo `wait_after_enter`). Si alguna vez lee la
lista del país anterior o una lista incompleta, sube `settle_time` (ej. 1.0)
en `calendar_config.json`, o pon `"wait_mode": "fixed"` para volver a esperar
siempre `wait_after_enter` segundos.

## Archivos

- `calendar_logic.py`: lista de países, fechas, nombres, lectura del texto
  del OCR y formato de cada entrada (todo probado con pytest).
- `bloomberg_cdr.py`: clics en CDR, capturas y OCR. Aquí se ajusta si algo
  de la pantalla de Bloomberg se comporta distinto.
- `calendar_update.py`: el flujo completo y el Word.
- `calibrate.py`: guarda las posiciones en `calendar_config.json`.
- `tests/`: `python -m pytest`.
