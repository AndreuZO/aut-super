# Aut Super — Verificador de Cierre de Proyectos (EPC Global Solutions Perú)

Extensión de Google Chrome (**Manifest V3**, **100% local**, **0 llamadas de red**, **0 descargas** y **0 dependencias externas**) con diseño **KIPUGIA** para automatizar el cierre de proyectos de auditoría en **iinvision** y **OneDrive**.

## ¿Qué automatiza?

1. **Importación de Excel de iinvision (`.xlsx` o `.csv`)**:
   - Soporta descargas de iinvision tanto en **español** (`Único`, `Proyecto`, `Condición`, `Auditor`, `Tipo de producto`) como en **inglés** (`Unique #`, `Project #`, `Condition`, `Auditor`, `Product Type`).
   - Selecciona automáticamente la hoja de datos incluso si el libro ya contiene una `Hoja1` dinámica.
   - **Excluye automáticamente `BOS` y accesorios no relevantes** (`AC Adapter`, `Power Cord`, cables, etc.) tanto de la tabla dinámica como de la verificación C/D.
2. **Tabla dinámica en formato nativo de Excel para correo + descarga `.xlsx`**:
   - Genera al instante la tabla `Proyecto → Grado → Auditor` con filtro interactivo de **Tipo de producto**.
   - **Copiar tabla** copia el HTML nativo con formato exacto de tabla dinámica de Excel (`#4F81BD` / `#DCE6F1`, bordes y `Calibri 11pt`) para pegar con `Ctrl+V` directamente en Outlook/Gmail como tabla editable.
   - **Descargar Excel** genera localmente `<N° Proyecto>.xlsx` (ej. `1185184.xlsx`) con dos pestañas: **`TAB 1`** (**Tabla Dinámica real e interactiva de Microsoft Excel** con panel *Campos de tabla dinámica*, filtros desplegables, estilo `PivotStyleMedium9` con cabecera azul `#4F81BD` y filtro `Tipo de producto` activo) y **`TAB2`** (contenido completo importado con cabecera azul `#4F81BD` congelada y autofiltro).
   - Incluye botón **Limpiar** en la barra superior para vaciar los datos en pantalla y empezar otro proyecto al instante.
3. **Verificación automática en OneDrive en segundo plano (sin abrir otra ventana ni descargar nada)**:
   - Al pulsar **Verificar OneDrive**, muestra una animación de comprobación integrada en el mismo tablero mientras lee en segundo plano la carpeta exacta del proyecto (`FOTOS DE AUDITORIA/<Proyecto>`), recorriendo todo el listado virtualizado (`spgrid`) sin descargar fotos ni videos y cerrando automáticamente la pestaña temporal al terminar.
   - Agrupa múltiples fotos y/o videos de un mismo `Unique` de 11 dígitos como **1 solo equipo cubierto**.
   - Solo exige evidencia a equipos **auditados Grado C y Grado D**.
4. **Alertas claras y seguimiento por responsable**:
   - **Alerta roja (`FALTA EVIDENCIA`)**: muestra el `Unique` (con enlace directo a `/Item/Detail/<unique>` en iinvision), grado, modelo, daños y el **Auditor responsable** que debió subirlo.
   - **Aviso informativo (`OK · OTRO USUARIO`)**: indica cuando el equipo está cubierto pero fue subido por otra persona distinta al auditor del Excel (tolerando tildes y segundos nombres).
   - **Resumen por Auditor** con botones para **Copiar alerta para Teams** (por auditor o proyecto completo) y **Exportar CSV**.

## Instalación en Windows

1. Descarga o clona este repositorio (si es un `.zip`, primero haz clic derecho → **Extraer todo...**).
2. Ejecuta **`instalar-extension.bat`** (copia la extensión a `%LOCALAPPDATA%\Aut-Super\extension`, copia la ruta al portapapeles y abre `chrome://extensions`).
3. Activa **Modo de desarrollador** → **Cargar descomprimida** → `Ctrl+V`, Enter y **Seleccionar carpeta**.

## Uso rápido

1. Descarga el Excel del proyecto desde **iinvision**.
2. Haz clic en el ícono de **Aut Super** en Chrome (o en la píldora **Aut Super · Cierre C/D** abajo a la derecha dentro de iinvision).
3. Arrastra el Excel al tablero → copia la imagen de la **Tabla dinámica** para tu correo.
4. Pulsa **Verificar en OneDrive** → la extensión abre la carpeta del proyecto, lee todo el listado automáticamente y actualiza las alertas en el tablero.

## Pruebas automatizadas

```bash
node --test tests/*.test.js
```