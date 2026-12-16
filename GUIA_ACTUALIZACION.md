# Guía de actualización del IPERC por sede (QR) – Grupo La Nuez

**Para:** Responsable de SST · **Sitio:** https://bwperez-alt.github.io/iperc-la-nuez/ · **Repositorio:** github.com/bwperez-alt/iperc-la-nuez

## Cómo funciona
Cada sede tiene un QR que abre una dirección fija (por ejemplo `…/iperc-la-nuez/norte/`). Cuando se sube un Excel nuevo, GitHub regenera las páginas y los PDF solo. **La dirección y el QR no cambian; no hay que reimprimir el QR.**

## Actualizar el IPERC (nueva versión del Excel)
1. Actualice la matriz `R-SSOMA-P1-F1` en Excel: suba la **versión y la fecha** (celdas AM2 y AM3 de **todas** las hojas IPERC) y mantenga la estructura (columnas, hojas "IPERC - …", "TABLA DE ID.P Y R.", ÍNDICE). Apruébela con el Comité o Supervisor de SST.
2. Renombre el archivo exactamente: `R-SSOMA-P1-F1_Matriz_IPERC_Grupo_La_Nuez.xlsx`.
3. Entre a github.com con la cuenta `bwperez-alt` → repositorio **iperc-la-nuez** → carpeta **data** → **Add file › Upload files** → arrastre el Excel → en el mensaje escriba, por ejemplo, "IPERC versión 03 – 15/03/2027" → **Commit changes**. El archivo anterior se reemplaza y queda en el historial.
4. Espere 3 a 5 minutos. En la pestaña **Actions** el proceso "Publicar IPERC por sede" debe quedar en verde ✔.
5. Abra el paso "Mostrar avisos de validación": debe decir **Avisos: 0**. Si aparece un aviso (código que no está en la tabla, índices vacíos, residual mayor que el inicial, conteos del ÍNDICE que no cuadran), corrija el Excel y vuelva al paso 3.
6. Escanee el QR de una sede y verifique que el encabezado muestre la nueva versión y fecha.

## Cambios de sedes o personal
Edite `config/sedes.json` en GitHub (ícono del lápiz): trabajadores por razón social, dirección y `areas_excluidas` (procesos que no existen en la sede). Guarde con **Commit changes**; el sitio se regenera solo. Si se abre una **sede nueva**, agréguela al archivo y pida generar su QR y cartel (`python scripts/qr.py --version XX --fecha dd/mm/aaaa`).

## Carteles A5
Están en la carpeta `qr/`. El QR es el mismo para siempre; el cartel muestra la versión y la fecha, así que reimprímalo con cada versión si desea que coincidan. Ubíquelo junto al mapa de riesgos, a 1,2–1,5 m de altura, sin reflejos.

## Si algo falla
- Actions en rojo ✖: abra el error; casi siempre es el nombre del archivo o una hoja renombrada. Corrija y vuelva a subir.
- Para retirar el sitio del público: Settings › Pages › **Unpublish site** (los QR dejarán de abrir).
- Volver a la versión anterior: en `data/`, abra el Excel › History › descargue la versión previa y súbala de nuevo.

*Base legal: Ley N.° 29783 (art. 57) y D.S. N.° 005-2012-TR (art. 77): el IPERC se actualiza al menos una vez al año, ante cambios en las condiciones de trabajo y tras daños a la salud. Elaborado por GreenPulse SAC.*
