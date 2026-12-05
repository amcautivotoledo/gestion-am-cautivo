# Gestión · Agrupación Musical Cautivo (Toledo)

Aplicación web para la junta de gobierno y los componentes de la agrupación:

- **Calendario** de ensayos y actuaciones. Cada componente confirma su asistencia o la rechaza indicando el motivo.
- **Control de asistencia**: la junta pasa lista (presente, falta o justificada) y ve el porcentaje de asistencia de cada componente.
- **Partituras por voz**, guardadas en Google Drive. Las de percusión pueden subirse para toda la sección. Fuera de instrumentación: Dirección musical (ve todas las partituras), Junta de gobierno, Banderín y Escoltas (sin partituras); ninguno tiene instrumento.
- **Ficha personal**: datos personales, año de ingreso, voz, chaqueta e instrumento (en propiedad o en cesión).
- **Roles**: los gestores (junta de gobierno) programan, suben archivos, pasan lista y ven todas las fichas. Los componentes solo ven lo suyo.

Todos los datos se guardan en una **hoja de cálculo de Google** de la cuenta `amcautivo.toledo@gmail.com`, una pestaña por tipo de dato: Componentes, Gestores, Eventos, Respuestas, Asistencia, Partituras y Config.

## Cómo está hecho

| Parte | Dónde vive | Archivos |
|---|---|---|
| Web (lo que ven los usuarios) | GitHub Pages | `index.html`, `config.js`, `escudo.png` |
| Servidor y datos | Hoja de cálculo de Google + Apps Script | `apps-script/Code.gs` |
| Partituras | Carpeta «Partituras AM Cautivo» en Google Drive | — |

Para entrar se usa la cuenta de Google de cada persona o, para cualquier otro correo (Hotmail, iCloud, Yahoo…), un código de 6 cifras que se envía por correo. La sesión dura 90 días y se renueva sola cada vez que se usa la app. Solo pueden entrar los correos dados de alta en la pestaña **Componentes** o en **Gestores**. La cuenta propietaria de la hoja es siempre gestora.

## Puesta en marcha (una sola vez, unos 20 minutos)

Haz todos los pasos con la sesión iniciada en **amcautivo.toledo@gmail.com**.

### 1. Crear la hoja y pegar el servidor
1. Entra en [sheets.google.com](https://sheets.google.com) y crea una hoja en blanco. Llámala «Gestión AM Cautivo».
2. Menú **Extensiones → Apps Script**.
3. Borra lo que haya y pega el contenido de `apps-script/Code.gs`. Guarda.

### 2. Crear el ID de cliente de Google (para el botón «Iniciar sesión con Google»)
1. Entra en [console.cloud.google.com](https://console.cloud.google.com) y crea un proyecto llamado «AM Cautivo».
2. **APIs y servicios → Pantalla de consentimiento de OAuth**. Tipo **Externo**, nombre «AM Cautivo», correo de asistencia `amcautivo.toledo@gmail.com`. Guarda.
3. En esa misma pantalla pulsa **Publicar aplicación**. Si no lo haces, solo podrán entrar los usuarios de prueba que añadas.
4. **Credenciales → Crear credenciales → ID de cliente de OAuth → Aplicación web**.
   - En **Orígenes de JavaScript autorizados** añade `https://amcautivotoledo.github.io`.
5. Copia el **ID de cliente** (termina en `.apps.googleusercontent.com`).

### 3. Configurar el servidor
1. En Apps Script, pega ese ID en la primera línea: `const CLIENT_ID = '…';`. Guarda.
2. Elige la función **configurar** y pulsa **Ejecutar**. Google pedirá permisos. Si aparece «Google no ha verificado esta aplicación», pulsa **Configuración avanzada → Ir a…**: es vuestra propia app.
3. Comprueba que en la hoja han aparecido las pestañas y que en Drive existe la carpeta «Partituras AM Cautivo».

### 4. Publicar el servidor
1. **Implementar → Nueva implementación → Tipo: Aplicación web**.
   - Ejecutar como: **Yo** (amcautivo.toledo@gmail.com).
   - Quién tiene acceso: **Cualquier usuario**. Es necesario para que la web pueda llamarlo; el propio servidor comprueba quién entra.
2. Copia la **URL de la aplicación web** (termina en `/exec`).

### 5. Configurar y publicar la web
1. En GitHub, edita `config.js` y pega el `CLIENT_ID` (paso 2) y la `API_URL` (paso 4).
2. En el repositorio: **Settings → Pages → Build and deployment → Deploy from a branch → main / (root)**.
3. En un par de minutos la app estará en `https://amcautivotoledo.github.io/gestion-am-cautivo/`.

### 6. Primer uso
1. Entra en la web con **amcautivo.toledo@gmail.com**. Entrarás como gestor.
2. En **Ajustes**, añade los correos de los miembros de la junta como gestores.
3. En **Componentes → Dar de alta**, pega los correos de Google de los músicos, uno por línea.
4. Envía el enlace a la banda. Cada uno entra con su cuenta de Google y rellena su ficha.

## Formación
- Pestaña «Formación», visible para todos y editable solo por gestores. Hay dos formaciones base, de concierto (en arcos, con el director abajo en el centro) y de calle (en filas y columnas), y cada actuación puede tener la suya, creada a partir de una base.
- Se guardan en la pestaña «Formaciones» de la hoja (id, tipo, evento, config, asig).

## Menores y tutores
- En la columna «tutor» de Componentes (o en la ficha, desde la app) se pone el correo de Google del padre, madre o tutor de un menor. Un niño tiene un tutor; un tutor puede tener varios niños.
- El tutor entra con su cuenta y responde por cada niño por separado; si además es componente, responde también por sí mismo. Cada uno cuenta en su propia voz.

## Ensayos: plazo y listado para Dirección Musical
- En los ensayos se puede responder hasta 30 minutos antes del inicio. Después, solo un gestor puede registrar respuestas («Registrar respuesta» en Asistencia).
- 15 minutos antes de cada ensayo se envía por correo un PDF con el listado (asisten en verde, no asisten en rojo con el motivo, sin respuesta en gris), ordenado por voces. Lo recibe quien tenga el cargo «Dirección Musical» en su ficha (a su correo de acceso y al de contacto); si no hay nadie con ese cargo, la cuenta de la banda.
- Lo hace un activador que crea «configurar» y que comprueba cada 5 minutos. Desde la ficha del ensayo, un gestor puede enviarlo también a mano.

## Instalar la app en el móvil
La web es instalable (aplicación web progresiva): al entrar desde el móvil aparece «Instala la app en tu móvil». En Android, Chrome la instala directamente; en iPhone se hace desde Safari → Compartir → Añadir a pantalla de inicio. Archivos: manifest.webmanifest, sw.js e iconos/.

## Cambios en el servidor
Si se modifica `Code.gs`: **Implementar → Gestionar implementaciones → ✏️ → Versión: Nueva versión → Implementar**. Así se mantiene la misma URL.

## Notas
- Las partituras se comparten como «cualquiera con el enlace puede ver». La app solo muestra a cada componente las de su voz, pero un enlace reenviado se puede abrir.
- La hoja de cálculo se puede consultar y filtrar directamente. Conviene no cambiar los nombres de las pestañas ni de las columnas.
- Tamaño máximo por partitura: 20 MB.
