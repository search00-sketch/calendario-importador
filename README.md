# Calendario Fiscalización — Importar programación desde Excel

Userscript de Tampermonkey que agrega el botón **📥 Importar Excel** al
[Calendario Dinámico](https://calendario-fiscalizacion.web.app/) y carga muchas actividades de una vez desde una planilla.

## Instalar

1. Tener Tampermonkey en Chrome.
2. Abrir este enlace y tocar **Instalar**:
   https://raw.githubusercontent.com/search00-sketch/calendario-importador/main/calendario-importador-excel.user.js
3. Recargar el Calendario. El botón aparece abajo a la izquierda.

Tampermonkey busca actualizaciones solo (por defecto, una vez por día). Para forzarlo:
Panel de Tampermonkey → *Utilidades* → *Buscar actualizaciones de scripts*.

## Uso

- Iniciar sesión en el Calendario con el usuario del área (las actividades se cargan con ese usuario).
- Elegir el Excel. Formato: ver `Plantilla_Programacion_Calendario.xlsx`
  o armarlo con el generador de programación.
- Revisar la vista previa (nuevas, ya existentes, repetidas, errores) y confirmar.
- «Deshacer última importación» borra solo lo que creó esa carga.

### Columnas

| Columna | Qué va |
|---|---|
| Tipo de trabajo | Obligatorio |
| Polígono | Uno o varios polígonos VNA separados por coma (solo usuario VNA) |
| Lugar | Dirección, si no se usa polígono |
| Fecha | Fecha suelta o varias separadas por coma (anula el rango) |
| Fecha desde / Fecha hasta | Rango en que se repite |
| Días | `L a V`, `lun, mié, vie`, `LMXJV`, `SADOFE`, `todos`… (vacío = todos) |
| Excluir | Fechas del rango que no van (feriados) |
| Hora desde / Hora hasta | `07:00`, `7`, `7.30`, `7hs` |
| Equipos, Observaciones | Texto libre |
| No programada | `SI` / `NO` |

## Publicar una versión nueva

Subir el número en `// @version` del encabezado y hacer push a `main`.
Si no cambia la versión, Tampermonkey no actualiza.
