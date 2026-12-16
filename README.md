# Gestión · Agrupación Musical Cautivo (Toledo)

Aplicación web (instalable en el móvil) para la junta y los componentes de la agrupación.

- **Inicio**: próxima cita, convocatorias pendientes, tu asistencia y avisos (ficha, contratos por firmar…).
- **Calendario** de ensayos (morado) y actuaciones (dorado). Cada componente responde si asiste. Los gestores crean, editan, **anulan** (solo ensayos) o **eliminan** convocatorias. En actuaciones: qué pone la banda (autobús, alojamiento), plazo para responder y **cierre** con los Excel de asistencia, autobuses y alojamiento.
- **Formación**: colocación de concierto y de calle, por actuación.
- **Partituras** por voz, con y sin número. Libro cofrade y libro de Navidad en PDF (se montan en el navegador).
- **Componentes**: alta de una persona por vez (con o sin correo), menores con hasta dos tutores, fichas, invitaciones y cambio de correo.
- **Asistencia**: en ensayos cuenta la respuesta y la dirección solo corrige; en actuaciones se pasa lista. Asistencia acumulada por persona.
- **Junta**: Dirección musical (repertorio, guiones, listados, estadísticas), Presidencia, Secretaría y RRSS (personal, asistencia a actuaciones, solicitudes de incorporación con correos y avisos al móvil, estatutos, planificador de redes), Tesorería, Uniformidad (prendas con nº de inventario y cesiones), Instrumentación, Comunicación, Protocolo (autobuses, alojamiento, merchandising, regalos) y **contratos de préstamo** firmados en la app.
- **Ajustes** (gestores): gestores, invitaciones, datos de los contratos, copias de seguridad y registro de actividad.
- **Protección de datos**: aviso de privacidad al entrar, compromiso de confidencialidad de la junta, acceso a las fichas según el cargo, descarga de los datos propios y bajas con seudonimización (ver `privacidad.html`, `confidencialidad.html`, `terminos.html`).

## Cómo está hecho

| Parte | Dónde vive | Archivos |
|---|---|---|
| Web | GitHub Pages | `index.html`, `config.js`, `sw.js`, `manifest.webmanifest`, `escudo.png`, `iconos/`, páginas legales |
| Servidor | Apps Script de la hoja «Gestión AM Cautivo» | `apps-script/Code.gs` |
| Datos | Pestañas de la hoja: Componentes, Gestores, Eventos, Respuestas, Asistencia, Partituras, Config, Formaciones, Marchas, Registros, Auditoria, Contratos (se crean solas) y la pestaña del formulario de solicitudes | — |
| Archivos | Google Drive: «Partituras AM Cautivo» (por enlace), «Documentos junta AM Cautivo» (privados), «Copias de seguridad AM Cautivo» | — |

Se entra con la cuenta de Google o con un código de 6 cifras enviado por correo; la sesión dura 90 días. Solo entran los correos dados de alta. La cuenta propietaria de la hoja (amcautivo.toledo@gmail.com) es siempre gestora. La app no guarda datos de la agrupación en el móvil.

## Tareas automáticas (activador cada 5 minutos)
- Listado del ensayo en PDF a Dirección musical 15 minutos antes (reintenta si falla).
- Avisos de plazo vencido, de solicitudes nuevas (al móvil del Secretario/RRSS o por correo) y de publicaciones de RRSS.
- 02:50 copia de la hoja y de los archivos nuevos; 03:00 comprobación (si hay problemas, correo a la cuenta de la banda); el día 1, copia mensual en Excel. Las copias de archivos borrados en la app se guardan 30 días.
- Limpieza diaria: sesiones caducadas, motivos de ausencia de hace más de un año, registro de actividad de más de un año.

Si el activador falta, la propia app lo vuelve a crear. Funciones para ejecutar a mano en Apps Script: `probarCorreo` (permisos y activador), `copiaSeguridadAhora`, `comprobarAhora`, `copiaMensualAhora`, `limpiarFormulariosCopia`.

## Actualizar
- **Web**: un commit en la rama `main` se publica solo en 1–2 minutos. En la app, botón «Actualizar».
- **Servidor**: pegar `Code.gs` completo en Apps Script → **Implementar → Gestionar implementaciones → ✏️ → Versión: Nueva versión → Implementar**. Nunca «Nueva implementación» (cambiaría la URL).

## Puesta en marcha desde cero (solo si hubiera que rehacerlo)
Con la sesión iniciada en amcautivo.toledo@gmail.com:
1. Crear la hoja «Gestión AM Cautivo» → Extensiones → Apps Script → pegar `Code.gs`.
2. En Google Cloud, crear un ID de cliente OAuth (aplicación web, origen `https://amcautivotoledo.github.io`, pantalla de consentimiento publicada) y ponerlo en `CLIENT_ID` de `Code.gs`.
3. Ejecutar `configurar` y aceptar los permisos; después `probarCorreo`.
4. Implementar como aplicación web: ejecutar como «Yo», acceso «Cualquier usuario». Copiar la URL `/exec`.
5. Poner `CLIENT_ID` y `API_URL` en `config.js` y activar GitHub Pages (main / raíz).
6. Entrar con la cuenta de la banda, añadir gestores en Ajustes y dar de alta a los componentes.

## Notas
- Las partituras se comparten «cualquiera con el enlace»: la app solo enseña a cada uno las de su voz, pero un enlace reenviado se puede abrir. Los guiones y los documentos de la junta son privados y solo se abren desde la app.
- No cambiar los nombres de las pestañas ni de las columnas de la hoja.
- Tamaño máximo por archivo: 20 MB.
