# R19 Management · versión 3, revisión 4 (19 de diciembre de 2026)

## Cambios desde la versión 3

- **Nueva incidencia:** desaparecen los campos **Categoría** y **Ubicación**.
  - Las incidencias que ya tenían categoría o ubicación las conservan.
  - La ubicación sigue apareciendo en la ficha y en el correo a ADMON. La categoría ya no se muestra.
  - En las listas, el icono de cada incidencia es ahora el de su comunidad: edificio (amarillo) o garaje (azul).
- **Informe trimestral:**
  - El texto empieza con **«Te envío el resumen…»** en lugar de «Os enviamos…».
  - Para que todo vaya en singular, el saludo pasa a ser «Hola, vecino:» y la despedida, «Si ves cualquier otra incidencia, puedes responder a este correo».
  - Los documentos que no se adjuntan dicen «disponible si me lo pides» o «si lo necesitas, pídemelo».
- **Portada:** encima de «Roble 19» pone **JMPS WORK APPS** en amarillo, a 9 px (como «MANAGEMENT»), con una línea fina que termina en hexágonos.
- **Actualizaciones más rápidas:** al publicar una versión nueva, el móvil la muestra la primera vez que abres la app con conexión.
  - Antes podía seguir enseñando la anterior un rato, porque GitHub deja guardar los archivos 10 minutos en la memoria del navegador.
  - Ahora el service worker siempre pregunta al servidor.
- `CACHE_VERSION` del service worker: `r19-v3-4`, para que los móviles cojan la versión nueva.
- Comprobado: 137 pruebas de funcionamiento y la prueba sin conexión.

---

# Versión 3 (diciembre de 2026)

Edificio y garaje como dos comunidades distintas, actas y cuentas, un informe trimestral por comunidad con formato fijo, y fotos a ADMON en un solo correo.

## Cómo publicarla

Sustituye **todos** los archivos del repositorio por los de esta carpeta (`index.html`, `styles.css`, `app.js`, `sw.js`, `manifest.webmanifest` y las imágenes).

- **Tus datos se conservan y se adaptan solos:**
  - Las incidencias con la categoría "Garaje" pasan a la comunidad **Garaje**. El resto, al **Edificio**. Todas quedan como **Reparación**.
  - Los documentos que ya tenías pasan a **Acta** (o a **Cuentas** si el nombre habla de cuentas, facturas o presupuestos) del Edificio, con la fecha de subida como fecha de recepción. Revísalos en Documentos: se cambian con un toque.
  - Los vecinos que recibían el informe pasan a la **Lista Edificio**. Los que tienen "Garaje …" como vivienda, a la **Lista Garaje**.
  - El email del administrador pasa a las dos comunidades.
- **Microsoft Entra:** no hace falta tocar nada. Solo si un correo a ADMON no cabe (fotos y un PDF grande, por ejemplo), Microsoft te pedirá **una vez** el permiso `Mail.ReadWrite` (crear borradores de correo). Si quieres, puedes añadirlo en Entra › Permisos de API para que conste, pero no es obligatorio.
- **Móviles con la app instalada:** se actualizan solos la siguiente vez que la abras con conexión.

## Primeros pasos recomendados

1. **Ajustes › Comunidades:** revisa el nombre de cada comunidad (sale en la cabecera del informe) y pon el email de cada administrador. Si es el mismo, pon el mismo en los dos.
2. **Contactos › Vecinos:** marca en cada vecino la **Lista Edificio**, la **Lista Garaje** o las dos. Arriba ves cuántos hay en cada lista.
3. **Documentos › Subir:** guarda las actas y cuentas del trimestre con su fecha de recepción.
4. Con el **modo pruebas** activado, envía los dos informes a tu email para ver cómo quedan.

## Qué hay de nuevo en la versión 3

### Edificio y garaje
- Cada incidencia es del **Edificio** o del **Garaje**, y es una **Reparación** o una **Mejora**. Se elige al crearla y se puede cambiar.
- Desaparece la categoría "Garaje".
- **Inicio** e **Incidencias** tienen el filtro **Todo / Edificio / Garaje**. Las incidencias llevan la etiqueta de su comunidad.
- Cada incidencia se envía al **administrador de su comunidad**. El correo indica la comunidad y el tipo.

### Documentos: solo actas y cuentas
- Al subir eliges la **comunidad**, el **tipo** (Acta o Cuentas) y la **fecha de recepción** (hoy por defecto, editable).
- La fecha de recepción decide el informe: el documento se adjunta al informe del trimestre en que llegó. Por ejemplo, un acta de una junta de marzo que llega en abril va en el informe de abril–junio.
- Los documentos se ven agrupados por ese trimestre, con una etiqueta que indica en qué informe irán o en cuál se enviaron.
- **Más de 3 MB:** la app avisa de que no cabrá en el correo. Puedes **Elegir otro archivo** o **Subir igualmente**. En ese caso, se guarda en OneDrive y el informe lo nombra, pero no lo adjunta.
- Tocando un documento puedes cambiar sus datos, abrir el archivo o eliminarlo.
- En OneDrive se guardan en `documentacion/Edificio/…` y `documentacion/Garaje/…`.

### Vecinos y listas
- El campo pasa a llamarse **Vivienda o garaje**, por ejemplo "1º A", o "Garaje 14" si el propietario solo tiene garaje.
- Cada vecino tiene dos casillas, **Edificio** y **Garaje**, y puede estar en las dos. Hace falta un email para marcarlas.

### Informe trimestral: uno por comunidad y siempre igual
- Son dos correos separados, uno para la Lista Edificio y otro para la Lista Garaje. Cada uno lleva el nombre de su comunidad.
- **Formato fijo:** las secciones van siempre en el mismo orden, aunque alguna esté vacía:
  1. Cabecera.
  2. Saludo.
  3. Cifras: reparaciones, mejoras y pendientes.
  4. Reparaciones realizadas.
  5. Mejoras realizadas.
  6. Pendientes.
  7. Documentos del trimestre.
  8. Despedida y firma.
- El **PDF** adjunto tiene la misma estructura.
- Las actas y cuentas del trimestre **se marcan solas**. Puedes desmarcarlas. Una barra controla que los adjuntos, junto con el PDF, no pasen de **3 MB**.
- Nunca pide permisos extra de Microsoft.
- **Aviso en Inicio** desde el 1 de enero, abril, julio y octubre, con una fila por comunidad y su botón **Preparar**. La campana suma los informes que faltan. Con **Recordármelo mañana**, el aviso se pospone un día.

### Fotos a ADMON en un solo correo
- Las fotos se reducen a 1600 px al subirlas. Así, normalmente las 5 caben en un correo.
- Si aun así no caben, la app vuelve a reducir las fotos solo para ese correo.
- Si todavía no caben (por ejemplo, con un PDF grande), te explica el motivo y te pide el permiso extra de Microsoft **en ese momento**. Si aceptas, todo va en un único correo. Si no, se envía lo que cabe y el correo indica qué falta.
- En la app instalada, Microsoft abre su página para conceder el permiso. Al volver, la app te ofrece terminar el envío.

## Comprobado

- 132 pruebas de funcionamiento con Microsoft y OneDrive simulados:
  - migración de datos;
  - filtros;
  - documentos y avisos de tamaño;
  - listas;
  - los dos informes, con su PDF y adjuntos;
  - modo pruebas;
  - fotos a ADMON con y sin permiso extra;
  - vuelta de Microsoft tras conceder el permiso.
- Funcionamiento sin conexión y requisitos de instalación de la PWA.
- **No** se ha probado con una cuenta Microsoft real ni en un iPhone. En particular, la primera vez que se pida el permiso extra conviene hacerlo en modo pruebas.

## Detalles técnicos

- Formato de datos, cambios de la versión 3:
  - **Incidencias:** `community` (`edificio`/`garaje`) y `kind` (`reparacion`/`mejora`).
  - **Documentos:** `community`, `docType` (`acta`/`cuentas`), `receivedAt` (AAAA-MM-DD) y `size`.
  - **Vecinos:** `lists: { edificio, garaje }`, que sustituye a `receivesReport`.
  - **Ajustes:** `edificioName`, `edificioAdminEmail`, `garajeName` y `garajeAdminEmail`, que sustituyen a `adminEmail`.
  - **Informes enviados:** `community` y `documentIds`.
- Envío normal con `/me/sendMail` (permiso `Mail.Send`, hasta 3 MB de adjuntos).
- Envío grande (solo incidencias a ADMON): borrador en `/me/messages`, adjuntos uno a uno (sesión de subida para los de 3 MiB o más) y `/send`, con el permiso `Mail.ReadWrite`.
- `CACHE_VERSION` del service worker: `r19-v3`. Si cambias imágenes o iconos, súbelo.

---

# Versión 2 (diciembre de 2026)
#### Aspecto
- Nuevo Inicio:
  - Cifras rápidas: pendientes, esperando a ADMON y resueltas este mes.
  - Aviso **Requiere atención** cuando una incidencia lleva 7 días o más enviada a ADMON sin solución.
  - Las últimas incidencias.
- **Barra de navegación inferior** con el botón **+** para crear una incidencia desde cualquier pantalla.
- El botón "atrás" del móvil funciona en todas las pantallas.

#### Incidencias
- **Lista:** buscador, pestañas Pendientes/Reparadas y filtros (Sin enviar, Enviadas, Urgentes).
- **Nueva incidencia:**
  - Botón **Hacer foto**, que abre directamente la cámara.
  - **Categoría**, **ubicación** y **prioridad**.
  - Opción **enviar a ADMON al guardar**.
- **Detalle:**
  - Fotos y archivos, y se pueden añadir más.
  - **Historial:** creada, enviada, recordatorios, reabierta y solucionada.
  - **Notas de seguimiento** internas, que nunca se envían a los vecinos.
  - Compartir por WhatsApp.
  - Editar y eliminar.
- **Recordatorio a ADMON:** reenvía un aviso de una incidencia ya comunicada, sin volver a adjuntar las fotos.

#### Contactos
- Solo dos grupos: **Vecinos** (vivienda, email, teléfono y si recibe el informe) y **Servicios** (administración, fontanería, ascensores…).
- Llamar, WhatsApp o email con un toque.
- Ahora se pueden **editar y eliminar** contactos.

#### Documentos
- Buscador, sugerencias de categoría y **eliminar**. Al eliminar un documento, su archivo también se borra de OneDrive.

#### Ajustes, que se guardan en OneDrive y valen en todos tus dispositivos
- **Email del administrador**: ya no hace falta tocar el código.
- Copia de los correos para ti.
- **Modo pruebas**.
- **Firma** de los correos.

#### Informe trimestral para vecinos
- Por **trimestres naturales completos** (enero–marzo, abril–junio, julio–septiembre, octubre–diciembre).
- **Resumen:**
  - Reparadas en el trimestre, con cómo se resolvió cada una.
  - Pendientes al cierre del trimestre.
  - Incidencias nuevas.
- **Envío desde tu cuenta Outlook:**
  - Va a los vecinos marcados, con **copia oculta (CCO)**, así que nadie ve el email de los demás.
  - Lleva el **PDF** adjunto y, si quieres, fotos.
- **Vista previa** del correo antes de enviarlo.
- Si un trimestre ya se envió, la app lo indica y pide confirmación para reenviarlo.
- **Recordatorio:**
  - **Aviso en Inicio** a partir del 1 de enero, abril, julio y octubre, hasta que lo envíes. Suma uno en la campana y tiene un botón "Mañana".
  - **Cita en el calendario del móvil**, que se repite cada 3 meses con alarma y avisa aunque no abras la app.
