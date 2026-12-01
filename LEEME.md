# Publicación y operación del sitio de la Jornada UVP

Sigue los pasos en orden. La fuente única de datos es el Excel maestro **Puebla_JFSD_Ene27_completada.xlsx**; las ligas de Zoom salen del Word **2. Invitaciones_Zoom_JFSD_2026_2027.docx**. Ambos viven en la carpeta `fuentes/` (junto a `sitio-jornada/`).

## Qué hay en cada carpeta

| Ubicación | Para qué sirve | ¿Se sube a GitHub? |
|---|---|---|
| `sitio-jornada/index.html` | Sitio público (incluye el **Formulario de asistencia**) | Sí |
| `sitio-jornada/admin.html` | Panel de coordinación (protegido con clave) | Sí |
| `sitio-jornada/catalog.json` | Cursos, fechas, aulas, cupos, formulario y preguntas (generado desde el Excel) | Sí |
| `sitio-jornada/assets/img/` | Logotipo, fotos institucionales y edificio Teocalli | Sí |
| `sitio-jornada/assets/fonts/` | Roboto (Apache 2.0), tipografía de los datos variables de la constancia | Sí |
| `sitio-jornada/constancias/` | `constancia.pdf` (plantilla única horizontal), `certificado-ia-agentica.pdf` (vertical) y `generador.js` | Sí |
| `sitio-jornada/Code.gs` | Código de Apps Script (se pega en la hoja). No contiene ligas ni claves | Sí |
| `constancias-PRIVADO/enlaces_zoom.csv` | Ligas de Zoom de cada sesión virtual | **No** |
| `constancias-PRIVADO/codigos_constancias.csv` | Código de QR de cada curso | **No** |
| `constancias-PRIVADO/REVISION_EXCEL.md` | Diferencias que coordinación debe confirmar | **No** |
| `fuentes/` | Excel, invitaciones de Zoom, ajustes del 28 de noviembre y constancias de referencia | **No** |
| `herramientas/excel_a_catalogo.py` | Convierte Excel + invitaciones en `catalog.json`, `Code.gs` y los CSV privados | No hace falta |

---

## Paso 1. Si cambias el Excel o las invitaciones de Zoom, regenera los datos

Desde la carpeta `1. La MICH`:

```powershell
python herramientas/excel_a_catalogo.py
```

Actualiza `catalog.json`, el bloque `OFFERINGS` de `Code.gs`, `enlaces_zoom.csv`, `codigos_constancias.csv` (conserva los códigos que ya existían) y `REVISION_EXCEL.md`. **Revisa ese último archivo** antes de publicar.

Reglas que aplica:
- Horario y duración: los de **Calendarización**. Título, facilitador, objetivo, temas y acreditación: los de **Propuesta**.
- Ligas de Zoom: las del Word de invitaciones (se emparejan con cada sesión por título y fecha); el Excel queda de respaldo.
- Cupo: columna de su modalidad, **un solo cupo por curso**, aunque tenga varias fechas.
- «Requiere computadora»: cuando la fila *Liga de conexión* dice «Traer/Llevar equipo de cómputo».

## Paso 2. Apps Script (con la cuenta coord.formaciondocente@uvp.mx)

1. Abre la hoja de cálculo de la jornada → **Extensiones → Apps Script**.
2. Borra todo y pega el contenido de `sitio-jornada/Code.gs`. Revisa `SITE_URL` (la dirección de GitHub Pages, p. ej. `https://coordformaciondocente-crypto.github.io/jfsd2027/`). Guarda.
3. Ejecuta **`authorizeServices`** y acepta los permisos. Se crean/actualizan las pestañas `Inscripciones`, `Enlaces Zoom`, `Envíos Zoom`, `Códigos de constancia`, `Asistencia` y `Constancias`.
   - `Inscripciones` gana dos columnas: **Cursos inscritos (detalle)** y **Total de cursos** (se rellenan solas, también para las filas que ya existían).
   - Si la pestaña `Constancias` era de una versión anterior, se renombra a «Constancias (versión anterior)» y se crea una nueva.
4. **Implementar → Administrar implementaciones → lápiz → Versión: Nueva versión → Implementar.** Acceso: **Cualquier usuario**. La URL `/exec` no cambia (y es la que ya está en `index.html` y `admin.html`).
   - Cada cambio en `Code.gs` exige publicar una versión nueva; si no, sigue corriendo el código anterior.
   - Los correos salen de la cuenta que publica la implementación: debe ser `coord.formaciondocente@uvp.mx`.

## Paso 3. Cargar ligas de Zoom y códigos

1. Abre `constancias-PRIVADO/enlaces_zoom.csv` en Excel, copia todo **desde la fila 2** y pégalo como valores en la pestaña **Enlaces Zoom** desde A2.
2. Abre `constancias-PRIVADO/codigos_constancias.csv`, copia desde la fila 2 y pégalo en **Códigos de constancia** desde A2.
3. En la hoja: **Jornada UVP → Configurar clave del panel administrativo**.
4. Opcional: **Jornada UVP → Activar envío diario de enlaces de Zoom (7:00)**.

## Paso 4. Subir el sitio a GitHub

Dentro de `sitio-jornada` (ya es un repositorio de git):

```powershell
git add -A
git commit -m "Actualización de la Jornada: formulario de asistencia, constancias y ajustes del 28 de noviembre"
git push
```

Si es la primera vez, antes conecta el repositorio: `git remote add origin https://github.com/coordformaciondocente-crypto/jfsd2027.git` y usa `git push -u origin main`. Después: **Settings → Pages → main / (root)**. Espera un par de minutos y recarga con Ctrl + F5.

## Paso 5. Probar desde el enlace publicado

1. Las cifras «En vivo» cargan (si dicen «—», revisa que publicaste la nueva versión del script).
2. Inscríbete con un correo de prueba (puede ser Gmail) a 3 cursos, uno virtual con liga y uno presencial. Revisa el correo: **una sola liga de Zoom**, el **aula**, Google Calendar y el `.ics`.
3. **Mi agenda**: consulta con el mismo correo y matrícula, y prueba «Reenviar a mi correo».
4. Formulario de asistencia: para probarlo antes del 21 de diciembre, en `Code.gs` pon `CERT_OPEN = "2020-01-01T00:00:00-06:00"` y publica versión nueva; en la pestaña **Códigos de constancia** deja vacío **Inicio** del código de prueba. Al terminar, restablece `CERT_OPEN`.
5. Borra las filas de prueba de `Inscripciones` y `Constancias`.

---

## Reglas de inscripción (ajustes del 28 de noviembre)

- **Cierre automático: 11 de diciembre de 2026, 23:59 h** (`REGISTRATION_CLOSE` en `Code.gs`). Después, el servidor rechaza inscripciones y cambios aunque queden lugares, y el sitio bloquea el formulario. Un cambio de fecha exige publicar versión nueva.
- **Cualquier correo electrónico** es válido (institucional, Gmail, Outlook…).
- El correo de confirmación trae: cursos, fechas, **aula y piso** (presencial) o **una sola liga de Zoom** por curso virtual —aunque tenga varias sesiones— con la aclaración de que sirve para todas, y Google Calendar + `.ics`.
- Los cursos **UVEG en línea** (plataforma) llevan el aviso oficial: matriculación el 4 de enero y fecha límite el 1 de febrero (`PLATFORM_NOTICE` en `Code.gs`).
- Si la persona elige **«Otro»** en división, aparece un recuadro para escribirla.
- **Reporte por participante:** menú **Jornada UVP → Reporte: cursos inscritos por participante** crea la pestaña «Reporte por participante» (una fila por persona con todos sus cursos; descárgala con Archivo → Descargar → Excel). Lo mismo, en CSV, desde el botón del panel `admin.html`.

## Formulario de asistencia y constancias

Botón dorado **Formulario de asistencia** en la barra superior y en la portada. Se abre a pantalla completa (con «Regresar a la portada»).

1. **Al cierre de cada curso** se proyecta el QR del curso (panel → Códigos y QR → **QR**). Abre el formulario con el código escrito. Cada código solo funciona a partir de la hora de inicio de la última sesión de su curso (columna **Inicio**), y desde `CERT_OPEN` (21 de diciembre).
2. **Sección 1:** nombre completo, correo, clave administrativa, curso (agrupado por eje), código del QR, plantel (Puebla, Tehuacán, Tlaxcala) y división/área/departamento (con «Otro»).
3. **Sección 2:** tres escalas de 1 a 5 (nivel de aprendizaje, expertiz del facilitador, aplicabilidad), dos de acuerdo/desacuerdo de 5 niveles (comentarios útiles del tutor; cumplió expectativas) y dos preguntas abiertas obligatorias.
4. **Al enviar** aparece la ventana de confirmación y el servidor manda por correo el **comprobante digital con todas las respuestas** y un **código de descarga de 8 caracteres**.
5. **A partir del 25 de enero de 2027** (`CERT_DOWNLOAD_OPEN`) la persona descarga su PDF en la sección *Constancias* con **matrícula + código**. Si no encuentra el código, «Reenviar mi código» lo manda al correo registrado. Antes de esa fecha el sitio solo le informa que su registro está confirmado.

| Plantilla | Cuándo |
|---|---|
| `constancia.pdf` | Cursos (2 h o de 4 a 12 h) y talleres (3 h), de diciembre y de enero. La palabra «curso/taller» y el mes salen del dato |
| `certificado-ia-agentica.pdf` | «Introducción a la IA agéntica» (Certificado, 9 h) |

**Formato de la constancia** (replica la «constancia bien realizada»): todo el texto variable va centrado sobre la misma columna blanca que «Se otorga la presente» y «Constancia»; «a: Nombre» en una línea (si es muy largo baja de tamaño y pasa a dos); título hasta 2 renglones (3 si es larguísimo); «con una duración de X horas»; lema y fecha «H. Puebla de Z. a 22 de diciembre 2026». No se imprime el renglón «Impartido el…». Folio y QR de verificación quedan en la esquina inferior derecha, lejos de las firmas.

Controles de seguridad:
- **Una sola constancia por matrícula y curso.** Un segundo intento no duplica ni cambia el nombre.
- **Asistencia real:** si pegas la lista en la pestaña **Asistencia** (Curso ID | Matrícula | Nombre), solo esas matrículas registran asistencia en ese curso. Con `REQUIRE_ATTENDANCE_LIST = true` se exige lista para todos.
- La columna **Inscrito en la jornada** marca si la matrícula estaba inscrita en ese curso.
- Seis intentos fallidos de código por matrícula bloquean la descarga 15 minutos.
- Coordinación puede **revocar**, **restablecer** o **corregir el nombre** desde el panel; todo queda en **Historial**.
- **Verificar un folio:** cualquiera escanea el QR del PDF o escribe el folio y ve si es auténtica.

## Panel de coordinación (`admin.html`)

Entra a `https://TU_USUARIO.github.io/TU_REPOSITORIO/admin.html` con la clave del Paso 3.

- **Cupos por curso:** inscritos, ocupación y disponibles; CSV de cupos y CSV de **inscritos con todos sus cursos**.
- **Códigos y QR:** activar o desactivar, fechas de inicio y cierre, regenerar un código, imprimir el QR.
- **Constancias:** filtrar, revocar o restablecer, corregir nombres, CSV con todos los datos y respuestas, y **ZIP** con todas las constancias de un curso.
- **Encuesta de satisfacción:** promedio de cada pregunta por curso.

## Ajustes frecuentes

| Quiero… | Dónde |
|---|---|
| Cambiar cursos, horarios, aulas o cupos | El Excel → Paso 1 → pegar `Code.gs` y nueva versión → subir a GitHub |
| Cerrar inscripciones antes | `Code.gs`: `REGISTRATION_OPEN = false`, nueva versión |
| Mover el cierre del 11 de diciembre | `Code.gs`: `REGISTRATION_CLOSE` y, en `herramientas/excel_a_catalogo.py`, `registrationClose` |
| Cambiar la fecha de descarga de constancias | `Code.gs`: `CERT_DOWNLOAD_OPEN` (`""` = descarga inmediata) |
| Exigir lista de asistencia | `Code.gs`: `REQUIRE_ATTENDANCE_LIST = true` |
| Cambiar una liga de Zoom | Pestaña **Enlaces Zoom** (no hace falta tocar el sitio) |
| Cambiar fotos del encabezado | `assets/img/fotos/jornada-1..5.jpg` (1600 px de ancho, ~150 KB) |
| Cambiar los pisos del Teocalli | `herramientas/excel_a_catalogo.py` → `teocalli` |
| Teléfono o correo de contacto | `index.html` (busca 266 94 88) y `CONTACT_*` en `Code.gs` |

## Privacidad

- Las ligas de Zoom no se publican en la página; solo viajan por correo a los inscritos.
- La URL de Apps Script solo escribe filas y devuelve cifras agregadas; el panel exige clave y solo responde a páginas en `github.io` o `localhost`.
- No publiques la hoja de cálculo: contiene nombres, correos y matrículas.

## Novedades de esta versión (después de pegar el nuevo Code.gs, crea una **nueva versión** de la implementación)

- **Ligas de Zoom en el correo de confirmación:** ahora van dentro del propio Code.gs (bloque `ZOOM_DEFAULT`, generado de las invitaciones). Ya no dependen de la pestaña «Enlaces Zoom», que solo sirve para corregir o agregar ligas.
- **Contador de cupos:** la matrícula se guarda como texto (antes Sheets podía quitar ceros a la izquierda y contar dos veces a la misma persona), los cupos se recalculan justo al escribir y la página ya no acepta una respuesta atrasada sobre una más reciente.
- **Panel (admin.html) → pestaña «Inscritos»:** lista de inscritos, **Modificar** (cambiar cursos, nombre o correo; avisa por correo si quieres), **Eliminar**, **Constancia de prueba** y **Rebobinar inscripciones** (borra pruebas; guarda antes una copia en pestañas «Respaldo …»).
- **Probar la descarga real de constancias antes del 25-ene-2027:** en Code.gs pon temporalmente `CERT_DOWNLOAD_OPEN = ""` y publica nueva versión; al terminar las pruebas vuelve a `"2027-01-25T00:00:00-06:00"`.
