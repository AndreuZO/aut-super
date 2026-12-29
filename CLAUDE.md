# Reglas para trabajar en Aut Super

- **Soporte bilingüe (español e inglés):** los archivos Excel descargados de iinvision y las vistas de OneDrive / SharePoint pueden estar en español o en inglés. Toda detección de columnas, estados, textos de "Modificado por / Modified by" y mensajes de carpeta vacía debe aceptar ambos idiomas.
- **Seguridad corporativa (TI):**
  - Manifest V3 con permiso mínimo (`storage`), **0 llamadas de red** (`fetch`/`XHR`/`WebSocket`), **0 dependencias externas (`npm`)** y **0 descargas** de fotos/videos desde OneDrive.
  - Todo el parseo de `.xlsx` y cruce de evidencias se ejecuta 100% local en el navegador.
- **Identidad visual:** paleta **KIPUGIA** (`#071B49`, `#087BC1`, `#00C7D9`, `#00CBA5`), tipografía `Sora` embebida y protección contra el modo oscuro invertido de iinvision.
- **Arquitectura:** *Functional Core, Imperative Shell* — toda la lógica de negocio vive en `extension/lib/` y se valida con pruebas unitarias antes de cada entrega.
- **Pruebas:** `node --test tests/*.test.js`.
