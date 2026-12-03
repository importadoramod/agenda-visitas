# Agenda de Visitas — reglas para trabajar este código

App web instalable (PWA) para agendar visitas de **venta** y **cobro** a ópticas. La usa una persona de unos 70 años:
letra grande, botones grandes, textos simples en español de Ecuador.

## Dónde está cada cosa
- `index.html` — toda la app (HTML + CSS + JS en un solo archivo, sin build).
- `sw.js` — service worker. **Subir `VERSION` (ej. `agenda-v35` → `agenda-v36`) en cada cambio**, o los celulares no se actualizan.
- `manifest.webmanifest`, íconos, `logo-bienvenida.jpg`, `bienvenida.mp3` (tono de marimba de bienvenida y alarma).
- `servidor/Code.gs` — backend en Google Apps Script (hoja de Google + Google Calendar).

## Datos (NO se pueden perder)
- Los datos viven en la hoja de Google «Agenda de Visitas — datos» (pestañas Citas, Opticas, Abonos) y en Google Calendar.
- La app solo guarda en el celular: la configuración (`agenda_config_v1`) y los cambios sin subir (`agenda_pendientes_v1`).
- **Nunca** crear una hoja ni un proyecto de Apps Script nuevo para esta agenda: se usa el existente.
- Al actualizar el servidor: Implementar → Gestionar implementaciones → ✏️ → Nueva versión. **Nunca** «Nueva implementación» (cambia la URL).
- No cambiar los nombres de columnas ni de las claves de localStorage sin migración.

## Cómo habla la app con el servidor
- POST `text/plain` con JSON `{t: clave, a: acción, ...}` a la URL `/exec`.
- Acciones: `listar`, `guardar`, `borrar` (citas) y `tlistar`, `tguardar`, `tborrar` (tablas `opticas`, `abonos`).
- La configuración llega en el enlace: `.../agenda/#s=<url /exec>&t=<clave>`.

## Reglas de trabajo
- Rutas siempre relativas (la app funciona en cualquier subcarpeta, ej. `/agenda/`).
- Funciona sin internet: todo cambio pasa por la cola de pendientes y se sube después.
- Probar en modo normal y nocturno, y en ancho de celular (390 px).
- Alarmas: 24 h antes y 1 h antes; tono de marimba 3 veces + vibración.
