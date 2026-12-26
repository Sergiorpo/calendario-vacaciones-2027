# Calendario de Vacaciones 2027 (Excel + Office Scripts)

Generador en Python (`openpyxl`) de un libro de Excel moderno y listo para usar (`Vacaciones_2027.xlsx`) pensado para gestionar las vacaciones de un equipo durante **2027**, con soporte simultáneo para los festivos de **España (ES)** y **Colombia (CO)**, eventos de equipo y un **Office Script** opcional para Excel Web (Microsoft 365).

## Características principales

- **Calendarios duales (España y Colombia):** calcula automáticamente los días laborables descontando fines de semana y los festivos del país de cada persona (`NETWORKDAYS.INTL`), con colores diferenciados en el calendario anual y **notas flotantes** al pasar el ratón indicando el nombre de cada festivo.
- **Matriz visual anual (`Calendario_2027`):** los 365 días de 2027 organizados por meses, contadores automáticos de días gastados y restantes, alertas de solapamiento cuando coinciden 2 o más ausencias el mismo día y una fila fija para **eventos de equipo** (comidas, cenas, actividades).
- **Formulario limpio (`Registrar_Vacaciones`):** hoja en blanco con tarjeta centrada, desplegable de empleados, vista previa instantánea de días laborables a descontar y fechas precargadas para abrir el selector de calendario nativo de Excel Web con doble clic.
- **Office Script incluido (`guardar_vacaciones.ts`):** permite añadir un botón *Guardar Vacaciones* en Excel Web (Microsoft 365) que registra la solicitud en la tabla oficial y añade la nota como comentario flotante sobre cada día laborable del calendario.
- **Compatible con Excel en español:** todas las fórmulas se escriben en sintaxis estándar de Excel y se traducen automáticamente al abrir el archivo en Excel en español (España o Colombia).

## Estructura del archivo generado (`Vacaciones_2027.xlsx`)

| Hoja | Descripción |
| :--- | :--- |
| **`Registrar_Vacaciones`** | Tarjeta centrada sobre lienzo blanco para elegir empleado, fechas *Desde / Hasta* (doble clic para abrir el calendario en Excel Web), ver el cálculo previo de días laborables, añadir una nota y guardar mediante el botón del Office Script. |
| **`Calendario_2027`** | Vista anual de solo lectura con paneles inmovilizados, leyenda de colores, fila de **Ausencias por día** (resalta en ámbar cuando hay 2 o más ausencias), fila fija de **Eventos** (`★` en verde) y matriz diaria de hasta 20 empleados. |
| **`Registro_Datos`** | Tabla oficial de Excel (`TablaVacaciones`, `A1:E500`) donde se almacenan todas las solicitudes con validaciones de empleado y de fechas en 2027. También se puede rellenar o editar directamente sin usar scripts. |
| **`Config_Festivos`** | Configuración de festivos nacionales de España 2027, festivos de Colombia 2027 (Ley Emiliani), listado de empleados (`Días_Asignados` y `Calendario` `ES`/`CO`) y listado de eventos (`Eventos_Empresa`). |

### Código de colores en `Calendario_2027`

- **Azul (`#2563EB`):** vacaciones confirmadas (`V`).
- **Rojo suave (`#FECACA`):** festivo de España (con nota flotante del festivo).
- **Amarillo suave (`#FEF08A`):** festivo de Colombia (con nota flotante del festivo).
- **Verde menta (`#A7F3D0`):** evento del equipo (`★` en la fila 5).
- **Gris pizarra (`#CBD5E1`):** fin de semana.
- **Ámbar (`#F59E0B`):** solapamiento de 2 o más ausencias en el mismo día (fila 4).

## Cómo generar el Excel

### Requisitos
- Python 3.9 o superior
- `openpyxl`

### Instalación y ejecución

```bash
pip install -r requirements.txt
python generar_vacaciones_2027.py
```

El script generará `Vacaciones_2027.xlsx` en la misma carpeta.

## Configuración opcional del botón en Excel Web (Microsoft 365)

Si utilizas el libro en **Excel para la Web** con una licencia de Microsoft 365 que incluya la pestaña **Automatizar**:

1. Abre `Vacaciones_2027.xlsx` en Excel Web y sitúate en la pestaña **`Registrar_Vacaciones`**.
2. Ve a **Automatizar → Nuevo script**.
3. Pega el contenido completo de [`guardar_vacaciones.ts`](guardar_vacaciones.ts), renómbralo a **Guardar Vacaciones** y pulsa **Guardar script**.
4. En el panel derecho, pulsa **`...` → Agregar botón** y colócalo sobre el recuadro reservado (`D18:G19`).
5. Activa **Compartir** en el script si el archivo lo va a usar más gente del equipo.

> **Nota:** si abres el archivo en una cuenta sin Office Scripts, todas las fórmulas, validaciones, colores, festivos y eventos siguen funcionando al 100 % introduciendo los registros directamente en la hoja `Registro_Datos`.

## Personalización rápida

Todo se ajusta desde la hoja **`Config_Festivos`** (o editando las listas al inicio de [`generar_vacaciones_2027.py`](generar_vacaciones_2027.py)):
- **Añadir empleados:** completa las columnas `F` (`Empleado`), `G` (`Días_Asignados`) y `H` (`ES` o `CO`).
- **Añadir festivos locales/autonómicos:** hay margen libre hasta la fila 25 en las columnas `A:B` (España) y `C:D` (Colombia).
- **Añadir eventos (cenas, comidas, jornadas):** añádelos en las columnas `J:K` (`Eventos_Empresa` y `Descripción_Evento`).

## Contenido del repositorio

- `generar_vacaciones_2027.py`: script en Python que construye y formatea `Vacaciones_2027.xlsx`.
- `guardar_vacaciones.ts`: Office Script (TypeScript) para el botón *Guardar Vacaciones* en Excel Web.
- `Vacaciones_2027.xlsx`: libro de Excel 2027 ya generado y listo para usar.
- `requirements.txt`: dependencias de Python.
