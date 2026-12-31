/* Salida VIN 2.0 · app.js
   Fases configurables por lista, columnas libres desde Excel, modo rápido, escáner,
   notas/fotos e historial. Datos en Supabase (REST). Funciona sin señal: los cambios
   se guardan en el celular y se suben cuando vuelve la conexión. */
(function () {
'use strict';
const VERSION = '2.33.0';
const CFG = window.CFG || {};
const URL_ = (CFG.SUPABASE_URL || '').replace(/\/+$/, '');
const KEY = CFG.SUPABASE_KEY || '';
const CONFIGURED = /^https:\/\//.test(URL_) && KEY.length > 20;
const $ = id => document.getElementById(id);

/* ======================= idioma ======================= */
const EN = {
  'Lista': 'List', 'Tablero': 'Board', 'listos para salir': 'ready to go', 'de': 'of',
  'Avance':'Progress',
  'Siguiente':'Next',
  'Todas las fases listas':'All stages done',
  '¿Cómo llego?':'How do I get there?',
  'No aplica':'Not needed',
  '⊘ No aplica a este carro':'⊘ Not needed for this car',
  'VIN leídos bien':'VINs read OK',
  'para revisar':'to check',
  'Revisa este':'Check this one',
  'Corregido':'Fixed',
  'No encontré VIN en la foto. Escríbelos o pégalos abajo.':'No VINs found in the photo. Type or paste them below.',
  'Continuar':'Continue',
  'Leyendo la foto… puede tardar unos segundos la primera vez.':'Reading the photo… the first time can take a few seconds.',
  'Revisa la lista. Los amarillos pueden tener una letra mal leída: toca y corrige.':'Check the list. Yellow ones may have a misread letter: tap and fix.',
  'No se pudo leer la foto (revisa la conexión la primera vez). Puedes pegar el texto abajo.':'Could not read the photo (the first time needs a connection). You can paste the text below.',
  'No hay VIN para crear la lista':'No VINs to create the list',
  'vehículos de la foto':'vehicles from the photo',
  'Despacho':'Dispatch',
  'Lista desde una foto':'List from a photo',
  '📷 Lista desde foto':'📷 List from photo',
  '¿Faltó alguno? Escríbelo o pega el texto aquí':'Missing one? Type it or paste the text here',
  'Ubicación':'Location',
  'Salida VIN':'VIN Checkout','Lista':'List','carros':'cars','terminados':'done','sin empezar':'not started',
  'Últimos 4 dígitos del VIN':'Last 4 digits of the VIN','⚡ Modo rápido':'⚡ Quick mode','Apagado':'Off',
  'Escribe 4 dígitos (5 si hay dos iguales). Toca una fase para marcarla o desmarcarla; ⋯ para nota o foto. En modo rápido, Enter o el escáner marcan la fase elegida.':'Type 4 digits (5 if two match). Tap a stage to mark or unmark it; ⋯ for a note or photo. In quick mode, Enter or the scanner marks the chosen stage.',
  'Ver más':'Show more','Lista y respaldo':'List & backup','Exportar a Excel':'Export to Excel','Copiar resumen':'Copy summary',
  '🔒 Admin':'🔒 Admin','🔓 Salir de admin':'🔓 Exit admin','Subir Excel':'Upload Excel','Fases de esta lista':'Stages of this list','Columnas':'Columns',
  'Reiniciar lista':'Reset list','Archivar lista':'Archive list','Desarchivar lista':'Unarchive list','Cancelar':'Cancel','Sí':'Yes','Guardar':'Save','Cerrar':'Close',
  '¿Cómo te llamas?':"What's your name?",'Se guarda en este celular y sale junto a lo que marques.':'Saved on this phone and shown next to what you mark.',
  'PIN de administrador':'Admin PIN','Entrar':'Enter','Columnas del Excel':'Excel columns','Nombre de la lista':'List name','Tipo (plantilla de fases)':'Type (stage template)',
  'Agregar a la lista actual':'Add to current list','Crear lista nueva':'Create new list','Se pueden marcar en cualquier orden. Quitar una fase la oculta; lo ya marcado no se borra.':'Stages can be marked in any order. Removing a stage hides it; what was marked is kept.',
  '+ Agregar fase':'+ Add stage','Guardar también como plantilla de este tipo':'Also save as the template for this type','Columnas de esta lista':'Columns of this list',
  'Nota':'Note','📷 Agregar foto':'📷 Add photo','Historial':'History','Guardar nota':'Save note','Escanear VIN':'Scan VIN',
  'Falta configurar Supabase: abre config.js y pon SUPABASE_URL y SUPABASE_KEY.':'Supabase is not set up: open config.js and fill in SUPABASE_URL and SUPABASE_KEY.',
  '⛶ Pantalla completa':'⛶ Full screen','✕ Salir':'✕ Exit','Conectando…':'Connecting…','En vivo · compartido':'Live · shared','Sin conexión':'Offline',
  'cambios por subir':'changes to upload','Sin configurar':'Not set up','Error del servidor':'Server error',
  'Escaneado':'Scanned','Llevado a carga':'Taken to charging','Washing':'Washing','Picking list':'Picking list','Inspeccionado':'Inspected',
  'Destino':'Destination','Modelo':'Model','Color':'Colour','Ubicación':'Location','Despacho':'Dispatch','Quick in / Quick out':'Quick in / Quick out','Otra':'Other',
  'Archivadas':'Archived','(archivada)':'(archived)','No hay ningún VIN que termine en':'No VIN ends in','en esta lista.':'in this list.','Hay':'There are',
  'carros que terminan en':'cars ending in','Confirma con el VIN completo o escribe un dígito más.':'Check the full VIN or type one more digit.',
  'Toca para marcar':'Tap to mark','Todas las fases':'All stages','Sin terminar':'Not finished','Terminados':'Finished','Sin empezar':'Not started','Todos':'All',
  'Les falta':'Missing','La tienen':'Done','Filtrar por…':'Filter by…','Todos los valores':'All values','No hay carros aquí.':'No cars here.',
  'Modo rápido':'Quick mode','cada VIN que confirmes (Enter o escáner) se marca en':'every VIN you confirm (Enter or scanner) is marked as',
  'Marcar':'Mark','ya estaba marcado':'was already marked','¿Desmarcar':'Unmark','en':'on','Desmarcado':'Unmarked',
  'Preparando Excel…':'Preparing Excel…','No se pudo cargar el lector de Excel; revisa la conexión':"Couldn't load the Excel tool; check the connection",
  'Excel listo':'Excel ready','No se pudo descargar el Excel':"Couldn't download the Excel",'Carros':'Cars','Resumen':'Summary','Exportado':'Exported','Total':'Total',
  'fecha':'date','hora':'time','por':'by','Fase':'Stage','Acción':'Action','Fecha':'Date','Hora':'Time','Persona':'Person','marcó':'marked','desmarcó':'unmarked','nota':'note','foto':'photo',
  'Terminados (todas las fases)':'Finished (all stages)','copiado':'copied','No se pudo copiar':"Couldn't copy",
  'No encontré ningún VIN en ese archivo':"I couldn't find any VIN in that file",'No se pudo leer el archivo':"Couldn't read the file",
  'vehículos en la hoja':'vehicles in sheet','VIN en la columna':'VIN in column','no están en la lista actual':'not in the current list',
  'Ver en tarjeta':'Show on card','Solo en detalle':'Detail only','No guardar':"Don't save",'Columna':'Column',
  'Lista creada':'List created','vehículos agregados':'vehicles added','No se pudo guardar; revisa la conexión':"Couldn't save; check the connection",
  'Lista nueva':'New list','¿Desmarcar TODAS las fases de todos los carros de':'Unmark ALL stages of every car in','para todos? Los carros y el historial se mantienen.':'for everyone? Cars and history are kept.',
  'Lista reiniciada':'List reset','¿Archivar':'Archive','? Sigue guardada y puedes consultarla en "Archivadas".':'? It stays saved under "Archived".',
  'Lista archivada':'List archived','Lista activa otra vez':'List active again','PIN incorrecto':'Wrong PIN','Modo admin activado':'Admin mode on','Cambiar nombre':'Change name',
  'Este navegador no permite pantalla completa aquí':"This browser doesn't allow full screen here",'Hay una versión nueva; se actualizó':'A new version was installed',
  'Borrar':'Clear','Escanear código':'Scan code','Clave de Supabase inválida (revisa config.js)':'Invalid Supabase key (check config.js)',
  'Fases guardadas':'Stages saved','Columnas guardadas':'Columns saved','Fase nueva':'New stage','Subir':'Up','Bajar':'Down','Quitar':'Remove',
  'Nota guardada':'Note saved','Subiendo foto…':'Uploading photo…','Foto guardada':'Photo saved','No se pudo subir la foto':"Couldn't upload the photo",
  'Las fotos necesitan conexión':'Photos need a connection','El historial necesita conexión':'History needs a connection','Sin cambios todavía.':'No changes yet.',
  'Hecho':'Done','Pendiente':'Pending','Abriendo cámara…':'Opening camera…','Apunta al código de barras del VIN':'Point at the VIN barcode',
  'No se pudo abrir la cámara. Revisa el permiso en Ajustes > Safari > Cámara.':"Couldn't open the camera. Check Settings > Safari > Camera.",
  'No está en esta lista':'Not in this list','Ver detalle':'Open','Casilla':'Checkbox','Código leído':'Code read','Apunta al código QR o de barras del VIN':'Point at the VIN QR code or barcode','Mapa':'Map','✕ Cerrar mapa':'✕ Close map','Mapa de la yarda':'Yard map','Fase':'Stage'
,"Ver carros":"Show cars","Por fase":"By stage","Toca una fase para filtrar":"Tap a stage to filter","de":"of","Ya la tienen":"Already done","Les falta":"Still missing","Quitar":"Clear","Idioma":"Language","Mostrando {n} carros sin terminar":"Showing {n} unfinished cars","Mostrando {n} carros terminados":"Showing {n} finished cars","Mostrando los {n} carros":"Showing all {n} cars","{n} carros ya tienen {s}":"{n} cars already have {s}","A {n} carros les falta {s}":"{n} cars still need {s}"
,"Herramientas de admin":"Admin tools","Lista desde foto":"List from photo","Borrar lista":"Delete list","Para quitar un solo VIN: toca ⋯ en el carro y luego «Quitar este VIN de la lista».":"To remove one VIN: tap ⋯ on the car, then «Remove this VIN from the list».","Quitar este VIN de la lista":"Remove this VIN from the list","¿Borrar para siempre la lista":"Delete forever the list","carros":"cars","Se borran los carros y todas sus marcas. No se puede deshacer.":"Its cars and all their marks are deleted. This cannot be undone.","Última confirmación: ¿borrar":"Last check: delete","Supabase todavía no deja borrar listas: falta activar el permiso.":"Supabase doesn't allow deleting lists yet: the permission must be turned on.","Lista borrada":"List deleted","¿Quitar el VIN":"Remove VIN","de esta lista? Se quita para todos.":"from this list? It is removed for everyone.","VIN quitado de la lista":"VIN removed from the list"
,"El PIN no es válido o cambió. Entra otra vez como admin.":"The PIN is not valid or has changed. Log in as admin again."
,"Toca la fase que hiciste, en cualquier orden":"Tap the stage you did, in any order","desmarcada":"unmarked"
,"Ordenar":"Sort","Como vino":"As uploaded","Por ubicación":"By location"
,"Listo para salir":"Ready to go","Marcar listo para salir":"Mark ready to go"
,"Zona":"Zone","Todas":"All"
,"Hay una versión nueva · Toca para actualizar":"There is a new version · Tap to update"
,"Agregar VIN a mano":"Add VIN by hand","Entra como admin para agregar carros.":"Log in as admin to add cars.","VIN completo (17 caracteres)":"Full VIN (17 characters)","El VIN debe tener 17 caracteres.":"The VIN must have 17 characters.","Ese VIN ya está en la lista.":"That VIN is already in the list.","El VIN parece mal escrito (no cuadra el dígito de control). ¿Agregarlo igual?":"The VIN looks mistyped (check digit does not match). Add it anyway?","Ubicación (ej. G04-15-02). Puede quedar vacía.":"Location (e.g. G04-15-02). Can be left empty.","agregado a la lista":"added to the list"
,"opcional":"optional","caracteres":"characters","Agregar a la lista":"Add to list","Agregar carro":"Add car","Ubicación":"Location"
,"Editar carro":"Edit car","Guardar cambios":"Save changes","cambios guardados":"changes saved","Editar VIN y datos":"Edit VIN and details"
,"La lista que tenías abierta ya no existe. Cambié a":"The list you had open no longer exists. Switched to"
,"Faltan":"To do","Listos":"Ready","Fase":"Stage","Orden":"Order","Falta":"Missing","Quitar todo":"Clear all","carro":"car","por ubicación":"by location","Elige zona":"Choose zone","Puedes elegir varias.":"You can pick several.","Todas las zonas":"All zones","Área":"Area","Todas las fases":"All stages","Normal":"Normal","Al revés":"Reversed","Ver":"Show","Avance por fase":"Progress by stage"
,"Solo":"Only","Por fase":"By stage","Faltan por zona":"Missing by zone","Por":"By","y":"and","más":"more","¡Todos listos!":"All ready!","Resumen copiado. Pégalo en WeChat o WhatsApp.":"Summary copied. Paste it in WeChat or WhatsApp.",
  "Listos":"Ready", "Listos sin":"Ready without", "Faltan por":"Missing", "No empezados":"Not started", "Con notas o fotos":"With notes or photos", "Listo":"Ready", "Cargando…":"Loading…", "Qué incluir":"What to include", "con tus filtros":"with your filters", "No se pudo cargar la lista; revisa la conexión":"Could not load the list; check the connection", "archivada":"archived", "Membrete guardado":"Letterhead saved", "Marca al menos una opción":"Pick at least one option", "Preparando PDF…":"Preparing PDF…", "No se pudo cargar; revisa la conexión":"Could not load; check the connection", "REPORTE DE ESTADO":"STATUS REPORT", "Generado":"Generated", "Preparado por":"Prepared by", "Filtros":"Filters", "Pendientes":"Pending", "Hechos":"Done", "Faltan":"Missing", "Sin carros en esta sección.":"No cars in this section.", "Último registro":"Last update", "Falta":"Missing", "Notas":"Notes", "Revisado por":"Reviewed by", "Firma":"Signature", "Página":"Page", "Concepto":"Item", "Cantidad":"Qty", "Últimos 5":"Last 5", "Fases hechas":"Stages done",
  "Menú":"Menu", "Reportes":"Reports", "Reporte PDF / Excel":"PDF / Excel report", "Exportar Excel":"Export Excel", "Fases":"Stages", "Membrete":"Letterhead", "Sale arriba en el PDF y el Excel, para todos.":"Shows at the top of the PDF and Excel, for everyone.", "Logo":"Logo", "Quitar fondo blanco del logo":"Remove white background from logo", "Quitar logo":"Remove logo", "Empresa":"Company", "Sitio":"Site", "Guardar membrete":"Save letterhead", "Guardando…":"Saving…", "Esa imagen quedó vacía; prueba sin quitar el fondo":"That image came out empty; try without removing the background", "No se pudo abrir esa imagen":"Could not open that image",
  "Marca al menos una lista":"Pick at least one list", "Reporte combinado":"Combined report", "listas":"lists", "Listas":"Lists", "combinado":"combined", "TOTAL":"TOTAL", "Listas (puedes marcar varias)":"Lists (you can pick several)",
  "Guardar en el teléfono":"Save to phone", "Compartir":"Share", "Guardado en Descargas / Archivos":"Saved to Downloads / Files", "No se pudo compartir; usa Guardar":"Could not share; use Save", "Reporte listo":"Report ready", "En iPhone: Compartir → «Guardar en Archivos» también lo guarda.":"On iPhone: Share → \"Save to Files\" also saves it.",
  "Ocultar":"Hide", "Se escribe en la app":"Typed in the app", "Opciones":"Options", "¿Quitar la columna":"Remove the column", "Lo que ya se llenó se queda guardado, pero no se ve.":"What was filled in stays saved but is hidden.", "Escribe el nombre de la columna":"Type the column name", "Ya hay una columna con ese nombre":"There is already a column with that name", "Escribe al menos una opción, ej. Lark, WMS":"Type at least one option, e.g. Lark, WMS", "Columna creada":"Column created", "Escribir":"Write", "Nueva columna":"New column", "Nombre":"Name", "Cómo se llena":"How it is filled", "Escoger opción":"Pick an option", "Escribir texto":"Type text", "Opciones (separadas por coma)":"Options (comma separated)", "Se ve en":"Shows in", "Crear columna":"Create column", "Cualquiera la llena con un toque en la tarjeta del carro.":"Anyone fills it with one tap on the car card.",
  "Apagada":"Off", "Activa":"On", "Todavía no hay columnas para llenar.":"No fill-in columns yet.", "Columna nueva":"New column", "Columnas para llenar":"Fill-in columns", "➕ Columna con opciones":"➕ Column with options", "➕ Columna de texto":"➕ Text column", "Salen como desplegable en cada carro. Apágala para esconderla sin perder lo llenado.":"Shown as a dropdown on each car. Turn it off to hide it without losing what was filled in.", "Guardar también como plantilla de este tipo (fases y columnas)":"Also save as this type's template (stages and columns)",
  "Daño":"Damage", "Daño / observación":"Damage / remark", "Con daño":"Damaged", "Rayón":"Scratch", "Golpe / abolladura":"Dent", "Vidrio / espejo":"Glass / mirror", "Llanta / rin":"Tyre / rim", "Pintura / sucio":"Paint / dirty", "Otro":"Other", "Foto lista":"Photo ready", "Ver foto":"View photo", "Escoge el tipo de daño":"Pick the damage type", "¿Quitar el daño de este carro?":"Remove the damage from this car?", "Tipos de daño, separados por coma":"Damage types, comma separated", "Guardado":"Saved", "Daños / observaciones":"Damage / remarks", "Marcado por":"Marked by", "Dónde (opcional)":"Where (optional)", "Quitar daño":"Remove damage", "Editar tipos":"Edit types", "Foto":"Photo",
  "Formato":"Format", "Estado por carro":"Status by car", "Lista por fase":"List by stage", "Los dos":"Both", "Incluir":"Include", "⚠ Dañados aparte":"⚠ Damage section", "Cuadros KPI":"KPI boxes", "Pendientes por zona":"Pending by zone", "Por destino":"By destination", "Dañados":"Damaged", "ESTADO POR CARRO":"STATUS BY CAR", "FALTA":"MISSING", "Gráfica":"Chart", "Verde = hecho · Rojo = falta · VIN en rojo con triángulo = tiene daño (ver abajo)":"Green = done · Red = missing · Red VIN with triangle = damaged (see below)",
  "Bahía":"Bay", "Bahía liberada":"Bay released", "Completa los datos para ver la hora de término.":"Fill in the details to see the finish time.", "Con notas":"With notes", "Cuando liberes una bahía, la carga queda aquí.":"When you release a bay, the charge is saved here.", "El % final debe estar entre 1 y 100.":"The target % must be between 1 and 100.", "El carro ya tiene ese % o más.":"The car is already at that % or more.", "Elige el modelo":"Pick the model", "Elige el modelo o escribe los kWh de la batería.":"Pick the model or type the battery kWh.", "Empezó en":"Started at", "Escribe el % actual del carro.":"Type the car's current %.", "Escribe los kW del cargador.":"Type the charger kW.", "Escribe los últimos dígitos del VIN.":"Type the last digits of the VIN.", "Escribe un % entre el inicial y 100.":"Type a % between the starting one and 100.", "Estado":"Status", "Hay varios carros con esos dígitos. Escribe uno más.":"Several cars match those digits. Type one more.", "Las 10 bahías están libres.":"All 10 bays are free.", "Las cargas todavía no están activadas. Avísale al admin.":"Charging is not set up yet. Tell the admin.", "Libre":"Free", "Libres":"Free", "Lista: bahía":"Done: bay", "Llega a":"Reaches", "Llegó a":"Reached", "No está en la lista abierta. Puedes seguir igual.":"Not in the open list. You can carry on anyway.", "No se pudo guardar. Revisa la conexión.":"Could not save. Check the connection.", "Nueva carga":"New charge", "Otra batería":"Other battery", "Próxima: bahía":"Next: bay", "Quitar filtros":"Clear filters", "Sin filtros: salen todos los carros.":"No filters: every car is included.", "Sí, marcar":"Yes, mark it", "Toca para cargar":"Tap to charge", "Toca una para empezar una carga.":"Tap one to start a charge.", "Ya llegó al":"Already reached", "a las":"at", "ayer":"yesterday", "cargador":"charger", "cargando":"charging", "carros en el reporte":"cars in the report", "desde":"since", "faltan":"left", "libres":"free", "mañana":"tomorrow", "notas":"notes", "pendientes":"pending", "toca para liberar":"tap to release", "zona, destino, daño":"zone, destination, damage", "¿Marcar":"Mark", "Falta crear las tablas de cargas en Supabase. Corre el SQL de cargas una vez.":"The charging tables are missing in Supabase. Run the charging SQL once.", "Falta crear las tablas de cargas en Supabase.":"The charging tables are missing in Supabase.", "lista":"done", "Cargas terminadas":"Finished charges", "Las horas son estimadas con la batería y el cargador, descontando 8% de pérdidas. Corrige el % a mitad de carga para afinarlas.":"Times are estimated from the battery and charger, minus 8% losses. Correct the % midway to refine them.", "VIN, últimos 4 o 5":"VIN, last 4 or 5", "% actual":"Current %", "Cargar hasta %":"Charge to %", "Modelo y batería":"Model and battery", "Batería (kWh)":"Battery (kWh)", "Cargador (kW)":"Charger (kW)", "¿Cuándo empezó?":"When did it start?", "Ahora":"Now", "Hace 15 min":"15 min ago", "Hace 30 min":"30 min ago", "Hace 1 hora":"1 hour ago", "Hace 2 horas":"2 hours ago", "Empezar carga":"Start charge", "¿Qué % marca el carro ahora?":"What % does the car show now?", "Guardar este %":"Save this %", "Solo liberar":"Just release", "✓ Sí, marcar":"✓ Yes, mark it", "Terminar y liberar bahía":"Finish and release bay", "Le falta":"Missing", "Ya tiene":"Already done", "Más filtros":"More filters", "Diseño del reporte":"Report layout", "General":"General", "Cargas":"Charging", "Reporte":"Report", "📊 Reporte":"📊 Report", "Ver en cuadros":"Grid view", "Ver en lista":"List view", "Secciones":"Sections", "Vista":"View", "Cargada":"Charged",
  "Bahías":"Bays", "Hoy":"Today", "Ayer":"Yesterday", "Hoy y ayer":"Today & yesterday", "7 días":"7 days", "30 días":"30 days", "Todo":"All", "carga":"charge", "cargas":"charges", "No hay cargas con ese VIN en estas fechas.":"No charges with that VIN in these dates.", "Carga":"Charge", "Horario":"Time", "Duración":"Duration", "Editar":"Edit", "Mover":"Move", "¿A qué bahía la pasamos?":"Move it to which bay?", "(solo libres)":"(free only)", "No, volver":"No, go back", "Sí, borrar":"Yes, delete", "Borrar · fue un error":"Delete · it was a mistake", "Corregir":"Correct", "¿Borrar esta carga del historial?":"Delete this charge from the history?", "Para corregir o borrar del historial entra en modo admin.":"Enter admin mode to correct or delete history.", "% inicial":"Start %", "% final":"End %", "Falta correr en Supabase el SQL del historial de cargas.":"Run the charge history SQL in Supabase first.", "Revisa la bahía y los %.":"Check the bay and the %.", "Carga corregida":"Charge corrected", "Borrada del historial":"Deleted from history", "Empezó":"Started", "Terminó":"Finished", "Historial de cargas":"Charge history", "corregida":"corrected", "¿Borrar la carga de":"Delete the charge of", "La bahía queda libre y esta carga NO se guarda en el historial.":"The bay becomes free and this charge is NOT saved to history.", "libre · no se guardó en el historial":"free · not saved to history", "Sin cambiar":"Unchanged", "✓ Terminar y liberar":"✓ Finish and release",
  "Nombre de este celular":"Name of this phone", "Demasiados intentos. Espera":"Too many tries. Wait", "PIN incorrecto.":"Wrong PIN.", "Te queda 1 intento.":"1 try left.", "Te quedan":"You have", "intentos.":"tries left.", "Tu sesión de admin se cerró. Entra otra vez con el PIN.":"Your admin session was closed. Enter the PIN again.", "Sesión de admin cerrada por inactividad":"Admin session closed for inactivity", "Tu sesión de admin se cierra en":"Your admin session closes in", "por inactividad.":"for inactivity.", "Seguir":"Stay", "Sigues como admin":"You are still admin", "Activo ahora":"Active now", "Hace {n}":"{n} ago", "sesión activa":"active session", "sesiones activas":"active sessions", "Cierra las que no reconozcas.":"Close any you do not recognise.", "Este":"This one", "Salir":"Sign out", "Falta correr en Supabase el SQL de seguridad 2.":"Run the security 2 SQL in Supabase first.", "ya no es admin":"is no longer admin", "Se cierra sola después de":"Closes by itself after", "Solo queda este celular como admin":"Only this phone is admin now", "Sesiones de admin":"Admin sessions", "🔐 Sesiones de admin":"🔐 Admin sessions", "Cerrar todas menos este celular":"Close all except this phone", "Cerrar sola si no se usa por":"Close by itself when unused for", "Vale para todos los celulares.":"Applies to every phone.", "Saliste del modo admin":"You left admin mode", "Celular":"Phone",
  "Admin y seguridad":"Admin & security", "Cargando":"Charging now", "Rayo azul = cargando (el número es la bahía)":"Blue bolt = charging (the number is the bay)", "¡Sacar ya!":"Unplug now!", "Revisar ya":"Check now", "Revisar":"Check", "entre":"between", "por revisar":"to check", "para sacar":"to unplug", "Próxima revisión: bahía":"Next check: bay", "mira el %":"read the %", "calculado":"estimated", "Leído en el carro":"Read on the car", "Modelo sin medir todavía: la hora es menos segura.":"Model not measured yet: the time is less certain.", "Escribe el % que marca el carro":"Type the % shown on the car", "Liberar bahía":"Release bay", "¿Con qué % quedó el carro?":"What % is the car at?", "No lo sé · liberar sin %":"I don't know · release without %", "Las horas dicen cuándo ir a mirar el carro. Son un cálculo: pon el % que marca el carro y la hora se ajusta. Al liberar, escribe el % real para que la app aprenda.":"Times tell you when to go check the car. They are estimates: enter the % shown on the car and the time adjusts. On release, type the real % so the app learns.", "Un momento…":"One moment…", "Avisos activados en este teléfono":"Alerts are on for this phone", "Avisarme en este teléfono":"Alert me on this phone", "En iPhone: toca Compartir → «Agregar a inicio» y abre la app desde ese ícono.":"On iPhone: tap Share → “Add to Home Screen”, then open the app from that icon.", "Este navegador no permite notificaciones.":"This browser does not support notifications.", "Avisos apagados en este teléfono":"Alerts are off for this phone", "El permiso está bloqueado. Actívalo en Ajustes → Notificaciones → Salida VIN.":"Permission is blocked. Turn it on in Settings → Notifications → Salida VIN.", "Listo. Te llega un aviso de prueba.":"Done. A test alert is on its way.", "No se pudo mandar el aviso de prueba. Intenta otra vez.":"The test alert could not be sent. Try again.", "Falta activar los avisos en Supabase.":"Alerts still need to be set up in Supabase.", "No se pudo cambiar los avisos. Revisa la conexión.":"Could not change alerts. Check the connection."
};
const KO = {
"Tablero": "보드", "listos para salir": "출고 준비 완료",
"Avance": "진행",
"Siguiente": "다음",
"Todas las fases listas": "모든 단계 완료",
"¿Cómo llego?": "가는 길",
"No aplica": "해당 없음",
"⊘ No aplica a este carro": "⊘ 이 차량은 해당 없음",
"VIN leídos bien": "정상 인식된 VIN",
"para revisar": "확인 필요",
"Revisa este": "확인하세요",
"Corregido": "자동 수정됨",
"No encontré VIN en la foto. Escríbelos o pégalos abajo.": "사진에서 VIN을 찾지 못했습니다. 아래에 입력하거나 붙여 넣으세요.",
"Continuar": "계속",
"Leyendo la foto… puede tardar unos segundos la primera vez.": "사진을 읽는 중… 처음에는 몇 초 걸릴 수 있습니다.",
"Revisa la lista. Los amarillos pueden tener una letra mal leída: toca y corrige.": "목록을 확인하세요. 노란색은 글자가 잘못 읽혔을 수 있습니다. 눌러서 고치세요.",
"No se pudo leer la foto (revisa la conexión la primera vez). Puedes pegar el texto abajo.": "사진을 읽지 못했습니다(처음에는 인터넷 연결 필요). 아래에 텍스트를 붙여 넣을 수 있습니다.",
"No hay VIN para crear la lista": "목록을 만들 VIN이 없습니다",
"vehículos de la foto": "사진의 차량",
"Despacho": "출고",
"Lista desde una foto": "사진으로 목록 만들기",
"📷 Lista desde foto": "📷 사진으로 목록",
"¿Faltó alguno? Escríbelo o pega el texto aquí": "빠진 것이 있나요? 여기에 입력하거나 붙여 넣으세요",
"Ubicación": "위치",
"Salida VIN": "VIN 출고",
"Lista": "목록",
"carros": "대",
"terminados": "완료",
"sin empezar": "시작 전",
"Últimos 4 dígitos del VIN": "VIN 마지막 4자리",
"⚡ Modo rápido": "⚡ 빠른 모드",
"Apagado": "끔",
"Escribe 4 dígitos (5 si hay dos iguales). Toca una fase para marcarla o desmarcarla; ⋯ para nota o foto. En modo rápido, Enter o el escáner marcan la fase elegida.": "4자리를 입력하세요(같은 번호가 두 개면 5자리). 단계를 눌러 표시하거나 해제하고, ⋯ 를 눌러 메모나 사진을 추가하세요. 빠른 모드에서는 Enter 또는 스캐너로 선택한 단계가 표시됩니다.",
"Ver más": "더 보기",
"Lista y respaldo": "목록 및 백업",
"Exportar a Excel": "Excel로 내보내기",
"Copiar resumen": "요약 복사",
"🔒 Admin": "🔒 관리자",
"🔓 Salir de admin": "🔓 관리자 종료",
"Subir Excel": "Excel 업로드",
"Fases de esta lista": "이 목록의 단계",
"Columnas": "열",
"Reiniciar lista": "목록 초기화",
"Archivar lista": "목록 보관",
"Desarchivar lista": "보관 해제",
"Cancelar": "취소",
"Sí": "예",
"Guardar": "저장",
"Cerrar": "닫기",
"¿Cómo te llamas?": "이름이 무엇인가요?",
"Se guarda en este celular y sale junto a lo que marques.": "이 휴대폰에 저장되며 표시한 항목 옆에 나타납니다.",
"PIN de administrador": "관리자 PIN",
"Entrar": "들어가기",
"Columnas del Excel": "Excel 열",
"Nombre de la lista": "목록 이름",
"Tipo (plantilla de fases)": "유형(단계 템플릿)",
"Agregar a la lista actual": "현재 목록에 추가",
"Crear lista nueva": "새 목록 만들기",
"Se pueden marcar en cualquier orden. Quitar una fase la oculta; lo ya marcado no se borra.": "단계는 순서 없이 표시할 수 있습니다. 단계를 삭제하면 숨겨지며, 이미 표시한 내용은 유지됩니다.",
"+ Agregar fase": "+ 단계 추가",
"Guardar también como plantilla de este tipo": "이 유형의 템플릿으로도 저장",
"Columnas de esta lista": "이 목록의 열",
"Nota": "메모",
"📷 Agregar foto": "📷 사진 추가",
"Historial": "기록",
"Guardar nota": "메모 저장",
"Escanear VIN": "VIN 스캔",
"Falta configurar Supabase: abre config.js y pon SUPABASE_URL y SUPABASE_KEY.": "Supabase가 설정되지 않았습니다: config.js를 열고 SUPABASE_URL과 SUPABASE_KEY를 입력하세요.",
"⛶ Pantalla completa": "⛶ 전체 화면",
"✕ Salir": "✕ 나가기",
"Conectando…": "연결 중…",
"En vivo · compartido": "실시간 · 공유",
"Sin conexión": "오프라인",
"cambios por subir": "건 업로드 대기",
"Sin configurar": "설정 안 됨",
"Error del servidor": "서버 오류",
"Escaneado": "스캔됨",
"Llevado a carga": "충전 이동",
"Washing": "세차",
"Picking list": "피킹 리스트",
"Inspeccionado": "검사 완료",
"Destino": "목적지",
"Modelo": "모델",
"Color": "색상",
"Ubicación": "위치",
"Despacho": "출고",
"Quick in / Quick out": "Quick in / Quick out",
"Otra": "기타",
"Archivadas": "보관됨",
"(archivada)": "(보관됨)",
"No hay ningún VIN que termine en": "끝자리가",
"en esta lista.": "인 VIN이 이 목록에 없습니다.",
"Hay": "총",
"carros que terminan en": "대의 끝자리가",
"Confirma con el VIN completo o escribe un dígito más.": "전체 VIN을 확인하거나 한 자리를 더 입력하세요.",
"Toca para marcar": "눌러서 표시",
"Todas las fases": "모든 단계",
"Sin terminar": "미완료",
"Terminados": "완료",
"Sin empezar": "시작 전",
"Todos": "전체",
"Les falta": "남음",
"La tienen": "완료",
"Filtrar por…": "필터…",
"Todos los valores": "모든 값",
"No hay carros aquí.": "차량이 없습니다.",
"Modo rápido": "빠른 모드",
"cada VIN que confirmes (Enter o escáner) se marca en": "확인한 모든 VIN(Enter 또는 스캐너)이 다음으로 표시됩니다:",
"Marcar": "표시",
"ya estaba marcado": "이미 표시됨",
"¿Desmarcar": "표시 해제:",
"en": "·",
"Desmarcado": "표시 해제됨",
"Preparando Excel…": "Excel 준비 중…",
"No se pudo cargar el lector de Excel; revisa la conexión": "Excel 도구를 불러오지 못했습니다. 연결을 확인하세요",
"Excel listo": "Excel 준비 완료",
"No se pudo descargar el Excel": "Excel을 다운로드하지 못했습니다",
"Carros": "차량",
"Resumen": "요약",
"Exportado": "내보낸 시간",
"Total": "합계",
"fecha": "날짜",
"hora": "시간",
"por": "담당",
"Fase": "단계",
"Acción": "작업",
"Fecha": "날짜",
"Hora": "시간",
"Persona": "담당자",
"marcó": "표시함",
"desmarcó": "해제함",
"nota": "메모",
"foto": "사진",
"Terminados (todas las fases)": "완료(모든 단계)",
"copiado": "복사됨",
"No se pudo copiar": "복사하지 못했습니다",
"No encontré ningún VIN en ese archivo": "이 파일에서 VIN을 찾지 못했습니다",
"No se pudo leer el archivo": "파일을 읽지 못했습니다",
"vehículos en la hoja": "대 (시트)",
"VIN en la columna": "VIN 열:",
"no están en la lista actual": "대는 현재 목록에 없음",
"Ver en tarjeta": "카드에 표시",
"Solo en detalle": "상세에만",
"No guardar": "저장 안 함",
"Columna": "열",
"Lista creada": "목록이 생성되었습니다",
"vehículos agregados": "대 추가됨",
"No se pudo guardar; revisa la conexión": "저장하지 못했습니다. 연결을 확인하세요",
"Lista nueva": "새 목록",
"¿Desmarcar TODAS las fases de todos los carros de": "다음 목록의 모든 차량에서 모든 단계를 해제할까요:",
"para todos? Los carros y el historial se mantienen.": "(모든 사용자에게 적용) 차량과 기록은 유지됩니다.",
"Lista reiniciada": "목록이 초기화되었습니다",
"¿Archivar": "보관할까요:",
"? Sigue guardada y puedes consultarla en \"Archivadas\".": "? '보관됨'에서 계속 볼 수 있습니다.",
"Lista archivada": "목록이 보관되었습니다",
"Lista activa otra vez": "목록이 다시 활성화되었습니다",
"PIN incorrecto": "PIN이 틀렸습니다",
"Modo admin activado": "관리자 모드 켜짐",
"Cambiar nombre": "이름 변경",
"Este navegador no permite pantalla completa aquí": "이 브라우저에서는 전체 화면을 사용할 수 없습니다",
"Hay una versión nueva; se actualizó": "새 버전이 설치되었습니다",
"Borrar": "지우기",
"Escanear código": "코드 스캔",
"Clave de Supabase inválida (revisa config.js)": "Supabase 키가 올바르지 않습니다(config.js 확인)",
"Fases guardadas": "단계가 저장되었습니다",
"Columnas guardadas": "열이 저장되었습니다",
"Fase nueva": "새 단계",
"Subir": "위로",
"Bajar": "아래로",
"Quitar": "해제",
"Nota guardada": "메모가 저장되었습니다",
"Subiendo foto…": "사진 업로드 중…",
"Foto guardada": "사진이 저장되었습니다",
"No se pudo subir la foto": "사진을 업로드하지 못했습니다",
"Las fotos necesitan conexión": "사진은 인터넷 연결이 필요합니다",
"El historial necesita conexión": "기록은 인터넷 연결이 필요합니다",
"Sin cambios todavía.": "아직 변경 사항이 없습니다.",
"Hecho": "완료",
"Pendiente": "대기",
"Abriendo cámara…": "카메라 여는 중…",
"Apunta al código de barras del VIN": "VIN 바코드를 비추세요",
"No se pudo abrir la cámara. Revisa el permiso en Ajustes > Safari > Cámara.": "카메라를 열 수 없습니다. 설정 > Safari > 카메라를 확인하세요.",
"No está en esta lista": "이 목록에 없음",
"Ver detalle": "열기",
"Casilla": "체크박스",
"Código leído": "읽은 코드",
"Apunta al código QR o de barras del VIN": "VIN QR 코드나 바코드를 비추세요",
"Mapa": "지도",
"✕ Cerrar mapa": "✕ 지도 닫기",
"Mapa de la yarda": "야드 지도",
"Ver carros": "차량 보기",
"Por fase": "단계별",
"Toca una fase para filtrar": "단계를 눌러 필터링",
"de": "/",
"Ya la tienen": "완료함",
"Idioma": "언어",
"Mostrando {n} carros sin terminar": "미완료 차량 {n}대",
"Mostrando {n} carros terminados": "완료 차량 {n}대",
"Mostrando los {n} carros": "전체 차량 {n}대",
"{n} carros ya tienen {s}": "{s} 완료 차량 {n}대",
"A {n} carros les falta {s}": "{s} 남은 차량 {n}대"
,"Herramientas de admin":"관리자 도구","Lista desde foto":"사진으로 목록","Borrar lista":"목록 삭제","Para quitar un solo VIN: toca ⋯ en el carro y luego «Quitar este VIN de la lista».":"VIN 하나만 빼려면: 차량의 ⋯ 를 누르고 «이 VIN을 목록에서 빼기»를 누르세요.","Quitar este VIN de la lista":"이 VIN을 목록에서 빼기","¿Borrar para siempre la lista":"목록을 영구 삭제할까요:","carros":"대","Se borran los carros y todas sus marcas. No se puede deshacer.":"차량과 모든 표시가 삭제됩니다. 되돌릴 수 없습니다.","Última confirmación: ¿borrar":"마지막 확인: 삭제할까요","Supabase todavía no deja borrar listas: falta activar el permiso.":"Supabase에서 아직 목록 삭제가 허용되지 않습니다: 권한을 켜야 합니다.","Lista borrada":"목록이 삭제되었습니다","¿Quitar el VIN":"VIN을 뺄까요:","de esta lista? Se quita para todos.":"모든 사람에게서 빠집니다.","VIN quitado de la lista":"VIN을 목록에서 뺐습니다"
,"El PIN no es válido o cambió. Entra otra vez como admin.":"PIN이 맞지 않거나 바뀌었습니다. 다시 관리자로 들어가세요."
,"Toca la fase que hiciste, en cualquier orden":"한 단계를 누르세요 (순서 상관없음)","desmarcada":"표시 해제"
,"Ordenar":"정렬","Como vino":"올린 순서","Por ubicación":"위치순"
,"Listo para salir":"출고 준비 완료","Marcar listo para salir":"출고 준비 완료로 표시"
,"Zona":"구역","Todas":"전체"
,"Hay una versión nueva · Toca para actualizar":"새 버전이 있습니다 · 눌러서 업데이트"
,"Agregar VIN a mano":"VIN 직접 추가","Entra como admin para agregar carros.":"차량을 추가하려면 관리자로 들어가세요.","VIN completo (17 caracteres)":"전체 VIN (17자)","El VIN debe tener 17 caracteres.":"VIN은 17자여야 합니다.","Ese VIN ya está en la lista.":"이미 목록에 있는 VIN입니다.","El VIN parece mal escrito (no cuadra el dígito de control). ¿Agregarlo igual?":"VIN이 잘못 입력된 것 같습니다 (검사 숫자 불일치). 그래도 추가할까요?","Ubicación (ej. G04-15-02). Puede quedar vacía.":"위치 (예: G04-15-02). 비워 둘 수 있습니다.","agregado a la lista":"목록에 추가됨"
,"opcional":"선택","caracteres":"자","Agregar a la lista":"목록에 추가","Agregar carro":"차량 추가","Ubicación":"위치"
,"Editar carro":"차량 수정","Guardar cambios":"변경 저장","cambios guardados":"변경 저장됨","Editar VIN y datos":"VIN·정보 수정"
,"La lista que tenías abierta ya no existe. Cambié a":"열려 있던 목록이 더 이상 없습니다. 다음으로 바꿨습니다:"
,"Faltan":"남음","Listos":"완료","Fase":"단계","Orden":"정렬","Falta":"미완료","Quitar todo":"모두 지우기","carro":"대","por ubicación":"위치순","Elige zona":"구역 선택","Puedes elegir varias.":"여러 개 선택 가능.","Todas las zonas":"모든 구역","Área":"구역","Todas las fases":"모든 단계","Normal":"기본","Al revés":"반대로","Ver":"보기","Avance por fase":"단계별 진행"
,"Solo":"만","Por fase":"단계별","Faltan por zona":"구역별 남은 차량","Por":"별","y":"및","más":"더","¡Todos listos!":"모두 완료!","Resumen copiado. Pégalo en WeChat o WhatsApp.":"요약이 복사되었습니다. WeChat 또는 WhatsApp에 붙여넣으세요.",
  "Listos":"완료", "Listos sin":"완료 (미실시)", "Faltan por":"남음:", "No empezados":"시작 안 함", "Con notas o fotos":"메모/사진 있음", "Listo":"완료", "No aplica":"해당 없음", "Cargando…":"불러오는 중…", "Qué incluir":"포함할 항목", "carros":"대", "con tus filtros":"필터 적용", "No se pudo cargar la lista; revisa la conexión":"목록을 불러올 수 없습니다. 연결을 확인하세요", "archivada":"보관됨", "Membrete guardado":"머리글 저장됨", "Marca al menos una opción":"하나 이상 선택하세요", "Preparando PDF…":"PDF 준비 중…", "Preparando Excel…":"Excel 준비 중…", "No se pudo cargar; revisa la conexión":"불러올 수 없습니다. 연결을 확인하세요", "REPORTE DE ESTADO":"STATUS REPORT", "Generado":"생성", "Preparado por":"작성자", "Filtros":"필터", "Total":"합계", "Pendientes":"대기", "Fase":"단계", "Hechos":"완료", "Faltan":"남음", "Sin carros en esta sección.":"No cars in this section.", "Modelo":"모델", "Color":"색상", "Ubicación":"위치", "Último registro":"마지막 기록", "Falta":"남음", "Notas":"메모", "Revisado por":"검토자", "Firma":"서명", "Página":"Page", "Resumen":"요약", "Concepto":"항목", "Cantidad":"수량", "Últimos 5":"끝 5자리", "Fases hechas":"완료 단계",
  "Menú":"메뉴", "Reportes":"보고서", "Reporte PDF / Excel":"PDF / Excel 보고서", "Exportar Excel":"Excel 내보내기", "Fases":"단계", "Membrete":"머리글", "Sale arriba en el PDF y el Excel, para todos.":"모든 사람의 PDF와 Excel 상단에 표시됩니다.", "Logo":"로고", "Quitar fondo blanco del logo":"로고의 흰 배경 제거", "Quitar logo":"로고 삭제", "Empresa":"회사", "Sitio":"사이트", "Guardar membrete":"머리글 저장", "Guardando…":"저장 중…", "Esa imagen quedó vacía; prueba sin quitar el fondo":"이미지가 비었습니다. 배경 제거 없이 시도하세요", "No se pudo abrir esa imagen":"이미지를 열 수 없습니다",
  "Marca al menos una lista":"목록을 하나 이상 선택하세요", "Reporte combinado":"통합 보고서", "listas":"개 목록", "Listas":"목록", "combinado":"combined", "TOTAL":"합계", "Listas (puedes marcar varias)":"목록 (여러 개 선택 가능)",
  "Guardar en el teléfono":"휴대폰에 저장", "Compartir":"공유", "Guardado en Descargas / Archivos":"다운로드/파일에 저장됨", "No se pudo compartir; usa Guardar":"공유할 수 없습니다. 저장을 사용하세요", "Reporte listo":"보고서 준비됨", "En iPhone: Compartir → «Guardar en Archivos» también lo guarda.":"iPhone: 공유 → \"파일에 저장\"으로도 저장됩니다.",
  "Ocultar":"숨기기", "Se escribe en la app":"앱에서 입력", "Opciones":"옵션", "¿Quitar la columna":"열을 삭제할까요", "Lo que ya se llenó se queda guardado, pero no se ve.":"입력된 값은 저장되지만 보이지 않습니다.", "Escribe el nombre de la columna":"열 이름을 입력하세요", "Ya hay una columna con ese nombre":"같은 이름의 열이 있습니다", "Escribe al menos una opción, ej. Lark, WMS":"옵션을 하나 이상 입력하세요 (예: Lark, WMS)", "Columna creada":"열 생성됨", "Escribir":"입력", "Nueva columna":"새 열", "Nombre":"이름", "Cómo se llena":"입력 방식", "Escoger opción":"옵션 선택", "Escribir texto":"텍스트 입력", "Opciones (separadas por coma)":"옵션 (쉼표로 구분)", "Se ve en":"표시 위치", "Crear columna":"열 만들기", "Cualquiera la llena con un toque en la tarjeta del carro.":"누구나 차량 카드에서 한 번 눌러 입력합니다.",
  "Apagada":"꺼짐", "Activa":"켜짐", "Todavía no hay columnas para llenar.":"입력 열이 아직 없습니다.", "Columna nueva":"새 열", "Columnas para llenar":"입력 열", "➕ Columna con opciones":"➕ 옵션 열", "➕ Columna de texto":"➕ 텍스트 열", "Salen como desplegable en cada carro. Apágala para esconderla sin perder lo llenado.":"각 차량에 드롭다운으로 표시됩니다. 끄면 입력값은 유지되고 숨겨집니다.", "Guardar también como plantilla de este tipo (fases y columnas)":"이 유형의 템플릿으로도 저장 (단계와 열)",
  "Daño":"손상", "Daño / observación":"손상 / 비고", "Con daño":"손상 있음", "Rayón":"긁힘", "Golpe / abolladura":"찌그러짐", "Vidrio / espejo":"유리 / 거울", "Llanta / rin":"타이어 / 휠", "Pintura / sucio":"도장 / 오염", "Otro":"기타", "Foto lista":"사진 준비됨", "Ver foto":"사진 보기", "Escoge el tipo de daño":"손상 유형을 선택하세요", "¿Quitar el daño de este carro?":"이 차량의 손상을 삭제할까요?", "Tipos de daño, separados por coma":"손상 유형 (쉼표로 구분)", "Guardado":"저장됨", "Daños / observaciones":"손상 / 비고", "Marcado por":"표시자", "Dónde (opcional)":"위치 (선택)", "Quitar daño":"손상 삭제", "Editar tipos":"유형 편집", "Foto":"사진",
  "Formato":"형식", "Estado por carro":"차량별 상태", "Lista por fase":"단계별 목록", "Los dos":"둘 다", "Incluir":"포함", "⚠ Dañados aparte":"⚠ 손상 별도", "Cuadros KPI":"KPI 상자", "Pendientes por zona":"구역별 대기", "Por destino":"목적지별", "Dañados":"손상", "ESTADO POR CARRO":"STATUS BY CAR", "FALTA":"MISSING", "Gráfica":"차트", "Verde = hecho · Rojo = falta · VIN en rojo con triángulo = tiene daño (ver abajo)":"Green = done · Red = missing · Red VIN with triangle = damaged (see below)",
  "Cargas":"충전", "Reporte":"보고서", "📊 Reporte":"📊 보고서", "Bahía":"베이", "Libre":"비어 있음", "Nueva carga":"새 충전", "Empezar carga":"충전 시작", "Le falta":"남음", "Ya tiene":"완료", "Más filtros":"필터 더보기", "Diseño del reporte":"보고서 구성", "Quitar filtros":"필터 지우기", "carros en el reporte":"대 보고서 포함", "Cargada":"충전 완료", "Cargando":"충전 중"
};
const ZH = {
"Tablero": "看板", "listos para salir": "可以出库",
"Avance": "进度",
"Siguiente": "下一步",
"Todas las fases listas": "所有阶段已完成",
"¿Cómo llego?": "怎么去？",
"No aplica": "不适用",
"⊘ No aplica a este carro": "⊘ 此车不适用",
"VIN leídos bien": "识别成功的 VIN",
"para revisar": "需要检查",
"Revisa este": "请检查",
"Corregido": "已自动更正",
"No encontré VIN en la foto. Escríbelos o pégalos abajo.": "照片中没有找到 VIN。请在下面输入或粘贴。",
"Continuar": "继续",
"Leyendo la foto… puede tardar unos segundos la primera vez.": "正在读取照片……第一次可能需要几秒钟。",
"Revisa la lista. Los amarillos pueden tener una letra mal leída: toca y corrige.": "请检查列表。黄色的可能有读错的字符：点一下修改。",
"No se pudo leer la foto (revisa la conexión la primera vez). Puedes pegar el texto abajo.": "无法读取照片（第一次需要联网）。你可以在下面粘贴文字。",
"No hay VIN para crear la lista": "没有可以建立列表的 VIN",
"vehículos de la foto": "照片中的车辆",
"Despacho": "发运",
"Lista desde una foto": "从照片建立列表",
"📷 Lista desde foto": "📷 从照片建立列表",
"¿Faltó alguno? Escríbelo o pega el texto aquí": "少了吗？在这里输入或粘贴文字",
"Ubicación": "位置",
"Salida VIN": "VIN 出库",
"Lista": "列表",
"carros": "辆",
"terminados": "已完成",
"sin empezar": "未开始",
"Últimos 4 dígitos del VIN": "VIN 后 4 位",
"⚡ Modo rápido": "⚡ 快速模式",
"Apagado": "关闭",
"Escribe 4 dígitos (5 si hay dos iguales). Toca una fase para marcarla o desmarcarla; ⋯ para nota o foto. En modo rápido, Enter o el escáner marcan la fase elegida.": "输入 4 位数字（如有重复则输入 5 位）。点击阶段即可标记或取消标记；点 ⋯ 添加备注或照片。在快速模式下，按 Enter 或扫描即可标记所选阶段。",
"Ver más": "显示更多",
"Lista y respaldo": "列表与备份",
"Exportar a Excel": "导出到 Excel",
"Copiar resumen": "复制摘要",
"🔒 Admin": "🔒 管理员",
"🔓 Salir de admin": "🔓 退出管理员",
"Subir Excel": "上传 Excel",
"Fases de esta lista": "此列表的阶段",
"Columnas": "列",
"Reiniciar lista": "重置列表",
"Archivar lista": "归档列表",
"Desarchivar lista": "取消归档",
"Cancelar": "取消",
"Sí": "是",
"Guardar": "保存",
"Cerrar": "关闭",
"¿Cómo te llamas?": "你叫什么名字？",
"Se guarda en este celular y sale junto a lo que marques.": "保存在这部手机上，并显示在你标记的内容旁边。",
"PIN de administrador": "管理员 PIN",
"Entrar": "进入",
"Columnas del Excel": "Excel 列",
"Nombre de la lista": "列表名称",
"Tipo (plantilla de fases)": "类型（阶段模板）",
"Agregar a la lista actual": "添加到当前列表",
"Crear lista nueva": "新建列表",
"Se pueden marcar en cualquier orden. Quitar una fase la oculta; lo ya marcado no se borra.": "阶段可按任意顺序标记。删除阶段只会隐藏它，已标记的内容会保留。",
"+ Agregar fase": "+ 添加阶段",
"Guardar también como plantilla de este tipo": "同时保存为此类型的模板",
"Columnas de esta lista": "此列表的列",
"Nota": "备注",
"📷 Agregar foto": "📷 添加照片",
"Historial": "记录",
"Guardar nota": "保存备注",
"Escanear VIN": "扫描 VIN",
"Falta configurar Supabase: abre config.js y pon SUPABASE_URL y SUPABASE_KEY.": "尚未设置 Supabase：请打开 config.js 并填写 SUPABASE_URL 和 SUPABASE_KEY。",
"⛶ Pantalla completa": "⛶ 全屏",
"✕ Salir": "✕ 退出",
"Conectando…": "连接中…",
"En vivo · compartido": "实时 · 共享",
"Sin conexión": "离线",
"cambios por subir": "条更改待上传",
"Sin configurar": "未设置",
"Error del servidor": "服务器错误",
"Escaneado": "已扫描",
"Llevado a carga": "已送充电",
"Washing": "洗车",
"Picking list": "拣货单",
"Inspeccionado": "已检验",
"Destino": "目的地",
"Modelo": "车型",
"Color": "颜色",
"Ubicación": "位置",
"Despacho": "发运",
"Quick in / Quick out": "Quick in / Quick out",
"Otra": "其他",
"Archivadas": "已归档",
"(archivada)": "（已归档）",
"No hay ningún VIN que termine en": "此列表中没有以",
"en esta lista.": "结尾的 VIN。",
"Hay": "共有",
"carros que terminan en": "辆车的尾号为",
"Confirma con el VIN completo o escribe un dígito más.": "请核对完整 VIN 或多输入一位数字。",
"Toca para marcar": "点击标记",
"Todas las fases": "全部阶段",
"Sin terminar": "未完成",
"Terminados": "已完成",
"Sin empezar": "未开始",
"Todos": "全部",
"Les falta": "未做",
"La tienen": "已完成",
"Filtrar por…": "筛选…",
"Todos los valores": "全部值",
"No hay carros aquí.": "这里没有车辆。",
"Modo rápido": "快速模式",
"cada VIN que confirmes (Enter o escáner) se marca en": "每个确认的 VIN（Enter 或扫描）都会标记为",
"Marcar": "标记",
"ya estaba marcado": "已经标记过",
"¿Desmarcar": "取消标记",
"en": "·",
"Desmarcado": "已取消标记",
"Preparando Excel…": "正在准备 Excel…",
"No se pudo cargar el lector de Excel; revisa la conexión": "无法加载 Excel 工具，请检查网络连接",
"Excel listo": "Excel 已就绪",
"No se pudo descargar el Excel": "无法下载 Excel",
"Carros": "车辆",
"Resumen": "摘要",
"Exportado": "导出时间",
"Total": "合计",
"fecha": "日期",
"hora": "时间",
"por": "操作人",
"Fase": "阶段",
"Acción": "操作",
"Fecha": "日期",
"Hora": "时间",
"Persona": "人员",
"marcó": "已标记",
"desmarcó": "已取消",
"nota": "备注",
"foto": "照片",
"Terminados (todas las fases)": "已完成（全部阶段）",
"copiado": "已复制",
"No se pudo copiar": "无法复制",
"No encontré ningún VIN en ese archivo": "在该文件中找不到任何 VIN",
"No se pudo leer el archivo": "无法读取文件",
"vehículos en la hoja": "辆（工作表）",
"VIN en la columna": "VIN 所在列：",
"no están en la lista actual": "辆不在当前列表中",
"Ver en tarjeta": "在卡片上显示",
"Solo en detalle": "仅在详情中",
"No guardar": "不保存",
"Columna": "列",
"Lista creada": "列表已创建",
"vehículos agregados": "辆已添加",
"No se pudo guardar; revisa la conexión": "无法保存，请检查网络连接",
"Lista nueva": "新列表",
"¿Desmarcar TODAS las fases de todos los carros de": "要为所有人取消以下列表中所有车辆的全部阶段吗：",
"para todos? Los carros y el historial se mantienen.": "？车辆和记录会保留。",
"Lista reiniciada": "列表已重置",
"¿Archivar": "归档",
"? Sigue guardada y puedes consultarla en \"Archivadas\".": "？之后仍可在“已归档”中查看。",
"Lista archivada": "列表已归档",
"Lista activa otra vez": "列表已重新启用",
"PIN incorrecto": "PIN 错误",
"Modo admin activado": "管理员模式已开启",
"Cambiar nombre": "更改名字",
"Este navegador no permite pantalla completa aquí": "此浏览器不支持全屏",
"Hay una versión nueva; se actualizó": "已安装新版本",
"Borrar": "清除",
"Escanear código": "扫描条码",
"Clave de Supabase inválida (revisa config.js)": "Supabase 密钥无效（请检查 config.js）",
"Fases guardadas": "阶段已保存",
"Columnas guardadas": "列已保存",
"Fase nueva": "新阶段",
"Subir": "上移",
"Bajar": "下移",
"Quitar": "清除",
"Nota guardada": "备注已保存",
"Subiendo foto…": "正在上传照片…",
"Foto guardada": "照片已保存",
"No se pudo subir la foto": "无法上传照片",
"Las fotos necesitan conexión": "上传照片需要网络连接",
"El historial necesita conexión": "查看记录需要网络连接",
"Sin cambios todavía.": "暂无更改。",
"Hecho": "已完成",
"Pendiente": "待完成",
"Abriendo cámara…": "正在打开相机…",
"Apunta al código de barras del VIN": "对准 VIN 条码",
"No se pudo abrir la cámara. Revisa el permiso en Ajustes > Safari > Cámara.": "无法打开相机。请检查 设置 > Safari > 相机。",
"No está en esta lista": "不在此列表中",
"Ver detalle": "打开",
"Casilla": "复选框",
"Código leído": "已读取的条码",
"Apunta al código QR o de barras del VIN": "对准 VIN 二维码或条形码",
"Mapa": "地图",
"✕ Cerrar mapa": "✕ 关闭地图",
"Mapa de la yarda": "堆场地图",
"Ver carros": "查看车辆",
"Por fase": "按阶段",
"Toca una fase para filtrar": "点击阶段进行筛选",
"de": "/",
"Ya la tienen": "已做",
"Idioma": "语言",
"Mostrando {n} carros sin terminar": "显示 {n} 辆未完成车辆",
"Mostrando {n} carros terminados": "显示 {n} 辆已完成车辆",
"Mostrando los {n} carros": "显示全部 {n} 辆车",
"{n} carros ya tienen {s}": "已完成 {s} 的车辆：{n} 辆",
"A {n} carros les falta {s}": "尚未完成 {s} 的车辆：{n} 辆"
,"Herramientas de admin":"管理员工具","Lista desde foto":"从照片建列表","Borrar lista":"删除列表","Para quitar un solo VIN: toca ⋯ en el carro y luego «Quitar este VIN de la lista».":"只删一个 VIN：点车辆的 ⋯，再点“从列表中移除此 VIN”。","Quitar este VIN de la lista":"从列表中移除此 VIN","¿Borrar para siempre la lista":"永久删除列表","carros":"辆车","Se borran los carros y todas sus marcas. No se puede deshacer.":"车辆和所有标记都会删除，无法撤销。","Última confirmación: ¿borrar":"最后确认：删除","Supabase todavía no deja borrar listas: falta activar el permiso.":"Supabase 还不允许删除列表：需要先开启权限。","Lista borrada":"列表已删除","¿Quitar el VIN":"移除 VIN","de esta lista? Se quita para todos.":"？所有人都会看不到它。","VIN quitado de la lista":"已从列表移除 VIN"
,"El PIN no es válido o cambió. Entra otra vez como admin.":"PIN 无效或已更改，请重新以管理员身份登录。"
,"Toca la fase que hiciste, en cualquier orden":"点你完成的阶段，顺序不限","desmarcada":"已取消"
,"Ordenar":"排序","Como vino":"按上传顺序","Por ubicación":"按位置"
,"Listo para salir":"可出车","Marcar listo para salir":"标记为可出车"
,"Zona":"区域","Todas":"全部"
,"Hay una versión nueva · Toca para actualizar":"有新版本 · 点击更新"
,"Agregar VIN a mano":"手动添加 VIN","Entra como admin para agregar carros.":"以管理员身份登录才能添加车辆。","VIN completo (17 caracteres)":"完整 VIN（17 位）","El VIN debe tener 17 caracteres.":"VIN 必须是 17 位。","Ese VIN ya está en la lista.":"该 VIN 已在列表中。","El VIN parece mal escrito (no cuadra el dígito de control). ¿Agregarlo igual?":"VIN 可能输错了（校验位不符）。仍要添加吗？","Ubicación (ej. G04-15-02). Puede quedar vacía.":"位置（例如 G04-15-02），可留空。","agregado a la lista":"已加入列表"
,"opcional":"可选","caracteres":"位","Agregar a la lista":"加入列表","Agregar carro":"添加车辆","Ubicación":"位置"
,"Editar carro":"编辑车辆","Guardar cambios":"保存更改","cambios guardados":"已保存","Editar VIN y datos":"编辑 VIN 和资料"
,"La lista que tenías abierta ya no existe. Cambié a":"你打开的列表已不存在，已切换到"
,"Faltan":"未完成","Listos":"已完成","Fase":"阶段","Orden":"排序","Falta":"缺","Quitar todo":"全部清除","carro":"辆车","por ubicación":"按位置","Elige zona":"选择区域","Puedes elegir varias.":"可多选。","Todas las zonas":"全部区域","Área":"区","Todas las fases":"全部阶段","Normal":"正序","Al revés":"倒序","Ver":"查看","Avance por fase":"各阶段进度"
,"Solo":"仅","Por fase":"按阶段","Faltan por zona":"各区域未完成","Por":"按","y":"和","más":"更多","¡Todos listos!":"全部完成！","Resumen copiado. Pégalo en WeChat o WhatsApp.":"摘要已复制，可粘贴到微信或 WhatsApp。",
  "Listos":"已完成", "Listos sin":"已完成但缺", "Faltan por":"缺", "No empezados":"未开始", "Con notas o fotos":"有备注或照片", "Listo":"完成", "No aplica":"不适用", "Cargando…":"加载中…", "Qué incluir":"包含内容", "carros":"辆", "con tus filtros":"已筛选", "No se pudo cargar la lista; revisa la conexión":"无法加载列表，请检查网络", "archivada":"已归档", "Membrete guardado":"抬头已保存", "Marca al menos una opción":"请至少选择一项", "Preparando PDF…":"正在生成 PDF…", "Preparando Excel…":"正在生成 Excel…", "No se pudo cargar; revisa la conexión":"无法加载，请检查网络", "REPORTE DE ESTADO":"STATUS REPORT", "Generado":"生成时间", "Preparado por":"制表人", "Filtros":"筛选", "Total":"总数", "Pendientes":"待处理", "Fase":"阶段", "Hechos":"已做", "Faltan":"缺", "Sin carros en esta sección.":"No cars in this section.", "Modelo":"型号", "Color":"颜色", "Ubicación":"位置", "Último registro":"最后记录", "Falta":"缺", "Notas":"备注", "Revisado por":"审核人", "Firma":"签名", "Página":"Page", "Resumen":"汇总", "Concepto":"项目", "Cantidad":"数量", "Últimos 5":"后5位", "Fases hechas":"已完成阶段",
  "Menú":"菜单", "Reportes":"报告", "Reporte PDF / Excel":"PDF / Excel 报告", "Exportar Excel":"导出 Excel", "Fases":"阶段", "Membrete":"抬头", "Sale arriba en el PDF y el Excel, para todos.":"所有人的 PDF 和 Excel 顶部都会显示。", "Logo":"标志", "Quitar fondo blanco del logo":"去除标志白色背景", "Quitar logo":"删除标志", "Empresa":"公司", "Sitio":"场地", "Guardar membrete":"保存抬头", "Guardando…":"保存中…", "Esa imagen quedó vacía; prueba sin quitar el fondo":"图片变空了，请不去背景再试", "No se pudo abrir esa imagen":"无法打开该图片",
  "Marca al menos una lista":"请至少选择一个列表", "Reporte combinado":"合并报告", "listas":"个列表", "Listas":"列表", "combinado":"combined", "TOTAL":"合计", "Listas (puedes marcar varias)":"列表（可多选）",
  "Guardar en el teléfono":"保存到手机", "Compartir":"分享", "Guardado en Descargas / Archivos":"已保存到下载/文件", "No se pudo compartir; usa Guardar":"无法分享，请用保存", "Reporte listo":"报告已生成", "En iPhone: Compartir → «Guardar en Archivos» también lo guarda.":"iPhone：分享 →“存储到文件”也可以保存。",
  "Ocultar":"隐藏", "Se escribe en la app":"在应用中填写", "Opciones":"选项", "¿Quitar la columna":"删除列", "Lo que ya se llenó se queda guardado, pero no se ve.":"已填内容会保留但不显示。", "Escribe el nombre de la columna":"请输入列名", "Ya hay una columna con ese nombre":"已有同名列", "Escribe al menos una opción, ej. Lark, WMS":"请至少输入一个选项，如 Lark, WMS", "Columna creada":"已创建列", "Escribir":"填写", "Nueva columna":"新列", "Nombre":"名称", "Cómo se llena":"填写方式", "Escoger opción":"选择选项", "Escribir texto":"输入文字", "Opciones (separadas por coma)":"选项（用逗号分隔）", "Se ve en":"显示在", "Crear columna":"创建列", "Cualquiera la llena con un toque en la tarjeta del carro.":"任何人在车辆卡片上点一下即可填写。",
  "Apagada":"已关闭", "Activa":"已开启", "Todavía no hay columnas para llenar.":"还没有填写列。", "Columna nueva":"新列", "Columnas para llenar":"填写列", "➕ Columna con opciones":"➕ 选项列", "➕ Columna de texto":"➕ 文字列", "Salen como desplegable en cada carro. Apágala para esconderla sin perder lo llenado.":"在每辆车上显示为下拉框。关闭可隐藏且不丢失已填内容。", "Guardar también como plantilla de este tipo (fases y columnas)":"同时保存为此类型模板（阶段和列）",
  "Daño":"损伤", "Daño / observación":"损伤 / 备注", "Con daño":"有损伤", "Rayón":"划痕", "Golpe / abolladura":"凹痕", "Vidrio / espejo":"玻璃 / 镜子", "Llanta / rin":"轮胎 / 轮毂", "Pintura / sucio":"油漆 / 脏污", "Otro":"其他", "Foto lista":"照片已选", "Ver foto":"查看照片", "Escoge el tipo de daño":"请选择损伤类型", "¿Quitar el daño de este carro?":"删除此车的损伤？", "Tipos de daño, separados por coma":"损伤类型（逗号分隔）", "Guardado":"已保存", "Daños / observaciones":"损伤 / 备注", "Marcado por":"标记人", "Dónde (opcional)":"位置（可选）", "Quitar daño":"删除损伤", "Editar tipos":"编辑类型", "Foto":"照片",
  "Formato":"格式", "Estado por carro":"按车状态", "Lista por fase":"按阶段列表", "Los dos":"两者", "Incluir":"包含", "⚠ Dañados aparte":"⚠ 损伤单列", "Cuadros KPI":"KPI 方块", "Pendientes por zona":"按区域待处理", "Por destino":"按目的地", "Dañados":"损伤", "ESTADO POR CARRO":"STATUS BY CAR", "FALTA":"MISSING", "Gráfica":"图表", "Verde = hecho · Rojo = falta · VIN en rojo con triángulo = tiene daño (ver abajo)":"Green = done · Red = missing · Red VIN with triangle = damaged (see below)",
  "Cargas":"充电", "Reporte":"报告", "📊 Reporte":"📊 报告", "Bahía":"车位", "Libre":"空闲", "Nueva carga":"新充电", "Empezar carga":"开始充电", "Le falta":"缺", "Ya tiene":"已完成", "Más filtros":"更多筛选", "Diseño del reporte":"报告布局", "Quitar filtros":"清除筛选", "carros en el reporte":"辆车在报告中", "Cargada":"已充满", "Cargando":"充电中"
};
const DICT = { en: EN, ko: KO, zh: ZH };
let lang = 'es';
try { const nl = (navigator.language || '').toLowerCase().slice(0, 2); lang = localStorage.getItem('lang') || (['es', 'ko', 'zh'].includes(nl) ? nl : 'en'); } catch (e) {}
if (!['es', 'en', 'ko', 'zh'].includes(lang)) lang = 'es';
const tr = s => { if (lang === 'es') return s; const D = DICT[lang]; return (D && D[s] !== undefined) ? D[s] : (EN[s] !== undefined ? EN[s] : s); };
const LOC = () => ({ en: 'en-AU', ko: 'ko-KR', zh: 'zh-CN' })[lang] || 'es';

/* ======================= utilidades ======================= */
const LS = (() => { try { const t = '__t'; localStorage.setItem(t, t); localStorage.removeItem(t); return localStorage; } catch (e) { return null; } })();
const lget = (k, d) => { try { const v = LS && LS.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } };
let VIEW = lget('c:view', 'list'); // lista o tablero del despacho
let SDIR = lget('c:sdir', 1) === -1 ? -1 : 1; // 1 = ascendente, -1 = descendente
let SORT = lget('c:sort', 'orig'); // orig = como vino en el Excel; loc = por ubicación (área, fila, posición, fondo)
const lset = (k, v) => { try { LS && LS.setItem(k, JSON.stringify(v)); } catch (e) {} };
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;' }[c]));
const ms = v => v ? Date.parse(v) : 0;
const iso = t => t ? new Date(t).toISOString() : null;
const slug = s => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, '_').replace(/^_|_$/g, '').slice(0, 30) || 'col';
const okColor = c => /^#[0-9a-fA-F]{6}$/.test(c || '') ? c : '#5d645e';
function hm(t) { const d = new Date(t); return d.toLocaleDateString(LOC(), { day:'2-digit', month:'short' }) + ' ' + d.toLocaleTimeString(LOC(), { hour:'2-digit', minute:'2-digit' }); }
function hh(t) { return new Date(t).toLocaleTimeString(LOC(), { hour:'2-digit', minute:'2-digit' }); }
function toast(m, d) { const t = $('toast'); t.textContent = m; t.classList.add('on'); clearTimeout(toast.h); toast.h = setTimeout(() => t.classList.remove('on'), d || 2400); }
function ask(m, fn) { $('dlgT').textContent = m; open_('dlg'); $('dlgY').onclick = () => { close_('dlg'); fn(); }; $('dlgN').onclick = () => close_('dlg'); }
function open_(id) { $(id).classList.add('on'); }
function close_(id) { $(id).classList.remove('on'); }
function vinH(v, n) { n = Math.max(4, n || 4); return esc(v.slice(0, -n)) + '<em>' + esc(v.slice(-n)) + '</em>'; }
function loadScript(src) { return new Promise((res, rej) => { const s = document.createElement('script'); s.src = src; s.onload = res; s.onerror = () => rej(new Error('load ' + src)); document.head.appendChild(s); }); }
const VIN_RE = /^[A-HJ-NPR-Z0-9]{17}$/;

/* ======================= Supabase REST ======================= */
async function api(path, opt) {
  opt = opt || {};
  const ctl = new AbortController(); const to = setTimeout(() => ctl.abort(), opt.timeout || 15000);
  try {
    const r = await fetch(URL_ + (opt.raw ? '' : '/rest/v1/') + path, {
      method: opt.method || 'GET', signal: ctl.signal, cache: 'no-store',
      headers: Object.assign({ apikey: KEY, Authorization: 'Bearer ' + KEY }, opt.blob ? { 'Content-Type': opt.blob.type } : { 'Content-Type': 'application/json' }, opt.prefer ? { Prefer: opt.prefer } : {}),
      body: opt.blob ? opt.blob : (opt.body !== undefined ? JSON.stringify(opt.body) : undefined)
    });
    if (!r.ok) { const e = new Error('http ' + r.status); e.status = r.status; throw e; }
    if (r.status === 204) return null;
    const txt = await r.text(); return txt ? JSON.parse(txt) : null;
  } finally { clearTimeout(to); }
}
const enc = encodeURIComponent;
const rpc = (fn, args) => api('rpc/' + fn, { method: 'POST', body: args || {} });
/* Acciones de admin: las hace Supabase después de revisar el PIN. Si la función todavía no existe (404), usa el camino viejo. */
async function adminDo(fn, args, legacy) {
  let r;
  try { r = await rpc(fn, Object.assign({ p_pin: APIN }, args)); }
  catch (e) { if (e.status === 404 && legacy) return legacy(); throw e; }
  if (r === 'pin') { adminOff(); toast(tr('El PIN no es válido o cambió. Entra otra vez como admin.'), 6000); const e = new Error('pin'); e.pin = true; throw e; }
  return r;
}
function failT(e) { if (!e || !e.pin) toast(tr('No se pudo guardar; revisa la conexión')); }

/* ======================= estado ======================= */
let LISTS = lget('c:lists', []);       // [{id,name,type,archived,columns,stages,created_at,updated_at}]
const DEF_TPL = { 'Despacho': [{ id: 'escaneado', label: 'Escaneado', color: '#334155' }, { id: 'carga', label: 'Llevado a carga', color: '#1d5fd6' }, { id: 'washing', label: 'Washing', color: '#0e7490' }, { id: 'picking', label: 'Picking list', color: '#6d28d9' }, { id: 'inspeccionado', label: 'Inspeccionado', color: '#17803f' }], 'Quick in / Quick out': [{ id: 'picking', label: 'Picking list', color: '#6d28d9' }, { id: 'carga', label: 'Llevado a carga', color: '#1d5fd6' }], 'Otra': [{ id: 'escaneado', label: 'Escaneado', color: '#334155' }, { id: 'carga', label: 'Llevado a carga', color: '#1d5fd6' }, { id: 'washing', label: 'Washing', color: '#0e7490' }, { id: 'picking', label: 'Picking list', color: '#6d28d9' }, { id: 'inspeccionado', label: 'Inspeccionado', color: '#17803f' }] };
let TPL = lget('c:tpl', null) || DEF_TPL; // {tipo: [stages]}
let curId = lget('cur', null);
let VEH = [];                           // [{vin, ...campos}]
let MARKS = {};                         // vin -> stage -> {t,by,note,photo}
let OUTBOX = lget('outbox2', []);       // [{list_id,vin,stage,f}]
let ME = lget('me', '');
let APIN = String(lget('apin', '') || '');
let ADMIN = lget('admin', false) === true && !!APIN; // el PIN lo revisa Supabase; aquí solo se recuerda
var TAB = 'cars';
let quick = '';                         // id de fase en modo rápido
let synced = false, online = true, serverErr = '', lastSync = null, vehUpdated = null;
let fstage = '', fmode = 'unfinished', FC = {}, limit = 60, fzones = new Set(), SHEET = ''; // fzones: filas de la yarda elegidas (ej. G02, G04)
const zoneOf = x => (bayOf(x) || '').slice(0, 3);

const L = () => LISTS.find(l => l.id === curId) || null;
const STAGES = () => { const l = L(); return (l && Array.isArray(l.stages) ? l.stages : []).filter(s => s && s.id && !s.hidden); };
const COLS = () => { const l = L(); return (l && Array.isArray(l.columns) ? l.columns : []).filter(c => c && c.key); };
const done = (v, s) => !!(MARKS[v] && MARKS[v][s] && MARKS[v][s].t);
const nDone = v => STAGES().reduce((n, s) => n + (done(v, s.id) ? 1 : 0), 0);
const READY = '_ready'; // "Listo para salir": el carro cuenta como terminado aunque le falten fases
const isReady = v => done(v, READY);
const finished = v => { if (isReady(v)) return true; const S = STAGES(); return S.length > 0 && S.every(s => done(v, s.id)); };
const pendingKey = new Set();
function rebuildPending() { pendingKey.clear(); for (const x of OUTBOX) pendingKey.add(x.list_id + '|' + x.vin + '|' + x.stage); }
rebuildPending();
function loadCache(id) { VEH = lget('c:veh:' + id, []); MARKS = lget('c:marks:' + id, {}); lastSync = lget('c:sync:' + id, null); vehUpdated = lget('c:vehu:' + id, null); }
function saveCache() { if (!curId) return; lset('c:veh:' + curId, VEH); lset('c:marks:' + curId, MARKS); lset('c:sync:' + curId, lastSync); lset('c:vehu:' + curId, vehUpdated); }

/* ======================= conexión ======================= */
function syncUI() {
  const d = $('dot'), s = $('sync'), n = OUTBOX.length, tail = n ? ' · ' + n + ' ' + tr('cambios por subir') : '';
  if (!CONFIGURED) { d.className = 'dot err'; s.textContent = tr('Sin configurar'); return; }
  if (serverErr) { d.className = 'dot err'; s.textContent = tr('Error del servidor') + tail; return; }
  if (!online || n) { d.className = 'dot off'; s.textContent = (online ? tr('Conectando…') : tr('Sin conexión')) + tail; return; }
  d.className = 'dot'; s.textContent = synced ? tr('En vivo · compartido') : tr('Conectando…');
}

/* ======================= marcar ======================= */
function queue(v, s, f) {
  const prev = OUTBOX.find(x => x.list_id === curId && x.vin === v && x.stage === s);
  if (prev) Object.assign(prev.f, f); else OUTBOX.push({ list_id: curId, vin: v, stage: s, f });
  lset('outbox2', OUTBOX); rebuildPending(); saveCache(); render(); flush();
}
function setMark(v, s, on) {
  if (!curId) return;
  const now = Date.now();
  MARKS[v] = MARKS[v] || {};
  const m = Object.assign({}, MARKS[v][s] || {});
  if (on) { m.t = now; m.by = ME; } else { delete m.t; delete m.by; }
  MARKS[v][s] = m;
  queue(v, s, on ? { done_at: iso(now), done_by: ME || null } : { done_at: null, done_by: ME || null });
}
function setNote(v, s, note) {
  MARKS[v] = MARKS[v] || {}; MARKS[v][s] = Object.assign({}, MARKS[v][s] || {}, { note });
  queue(v, s, { note: note || null, done_by: (MARKS[v][s].by || ME || null) });
}
function stageLabel(id) { const s = (L() && L().stages || []).find(x => x.id === id); return s ? tr(s.label) : id; }
function toggle(v, s, fromList) {
  if (done(v, s)) {
    ask(tr('¿Desmarcar') + ' ' + stageLabel(s) + ' ' + tr('en') + ' ' + v.slice(-4) + '?', () => { setMark(v, s, false); toast(tr('Desmarcado') + ' · ' + stageLabel(s)); });
  } else { setMark(v, s, true); toast('✓ ' + v.slice(-4) + ' · ' + stageLabel(s)); if (!fromList) { $('q').value = ''; search(); $('q').focus(); } }
}

let flushing = false;
async function flush() {
  if (flushing || !CONFIGURED || !OUTBOX.length) { syncUI(); return; }
  flushing = true;
  try {
    while (OUTBOX.length) {
      const x = OUTBOX[0];
      try {
        await api('marks?on_conflict=list_id,vin,stage', { method: 'POST', prefer: 'resolution=merge-duplicates,return=minimal', body: [Object.assign({ list_id: x.list_id, vin: x.vin, stage: x.stage }, x.f)] });
        OUTBOX.shift(); lset('outbox2', OUTBOX); rebuildPending(); online = true; serverErr = '';
      } catch (e) {
        if (e.status === 401 || e.status === 403) { serverErr = 'auth'; toast(tr('Clave de Supabase inválida (revisa config.js)')); break; }
        if (e.status === 409 || e.status === 400) { OUTBOX.shift(); lset('outbox2', OUTBOX); rebuildPending(); continue; }
        if (e.status) serverErr = String(e.status); else online = false;
        break;
      }
    }
  } finally { flushing = false; syncUI(); }
}

/* ======================= leer del servidor ======================= */
function applyRows(rows) {
  let ch = false;
  for (const r of rows || []) {
    if (r.list_id !== curId) continue;
    if (!lastSync || ms(r.updated_at) > ms(lastSync)) lastSync = r.updated_at;
    if (pendingKey.has(r.list_id + '|' + r.vin + '|' + r.stage)) continue;
    const m = {}; if (r.done_at) { m.t = ms(r.done_at); m.by = r.done_by || ''; } if (r.note) m.note = r.note; if (r.photo) m.photo = r.photo;
    const old = MARKS[r.vin] && MARKS[r.vin][r.stage];
    if (!old || old.t !== m.t || old.by !== m.by || old.note !== m.note || old.photo !== m.photo) { MARKS[r.vin] = MARKS[r.vin] || {}; MARKS[r.vin][r.stage] = m; ch = true; }
  }
  return ch;
}
async function pullLists() {
  const rows = await api('lists?select=id,name,type,archived,columns,stages,created_at,updated_at&order=created_at.desc');
  LISTS = rows || []; lset('c:lists', LISTS); synced = true;
  const t = await api('settings?key=in.(templates,field_templates,damage_types)&select=key,value'); for (const r of t || []) { if (r.key === 'damage_types' && Array.isArray(r.value) && r.value.length) { DMGT = r.value; lset('c:dmgt', DMGT); } if (r.key === 'templates' && r.value) { TPL = r.value; lset('c:tpl', TPL); } if (r.key === 'field_templates' && r.value) { FTPL = r.value; lset('c:ftpl', FTPL); } }
  if (!L()) { const gone = curId, a = LISTS.find(l => !l.archived) || LISTS[0]; if (a) { await openList(a.id, true); if (gone) toast(tr('La lista que tenías abierta ya no existe. Cambié a') + ' ' + a.name, 7000); } }
  fillLists(); fillQuick(); fillFilters(); render();
}
async function pullVehicles() {
  const l = L(); if (!l) return;
  if (VEH.length && vehUpdated === l.updated_at) return;
  const rows = await api('lists?id=eq.' + enc(curId) + '&select=vehicles,updated_at');
  if (rows && rows[0]) {
    VEH = (Array.isArray(rows[0].vehicles) ? rows[0].vehicles : []).filter(r => r && typeof r.vin === 'string');
    vehUpdated = rows[0].updated_at; saveCache(); fillFilters(); render();
  }
}
async function pullMarks(full) {
  if (!curId) return; const id = curId;
  let q = 'marks?list_id=eq.' + enc(id) + '&select=list_id,vin,stage,done_at,done_by,note,photo,updated_at&order=updated_at.asc&limit=20000';
  if (!full && lastSync) q += '&updated_at=gt.' + enc(new Date(ms(lastSync) - 5000).toISOString());
  const rows = await api(q); if (id !== curId) return;
  if (full) { const keep = {}; for (const v in MARKS) for (const s in MARKS[v]) if (pendingKey.has(id + '|' + v + '|' + s)) { keep[v] = keep[v] || {}; keep[v][s] = MARKS[v][s]; } MARKS = keep; lastSync = null; }
  const ch = applyRows(rows); synced = true; saveCache(); if (ch || full) render();
}
let tick = 0, polling = false;
async function poll() {
  if (polling || !CONFIGURED || document.hidden) return;
  polling = true;
  try {
    await flush();
    if (tick % 2 === 0) await pullLists();           // listas y fases: cada ~6 s (así nadie se queda en una lista borrada o cambiada)
    await pullVehicles();
    await pullMarks(tick % 720 === 0);               // recarga completa: cada ~1 h
    online = true; if (serverErr !== 'auth') serverErr = ''; tick++;
  } catch (e) { if (e.status === 401 || e.status === 403) serverErr = 'auth'; else if (e.status) serverErr = String(e.status); else online = false; }
  finally { polling = false; syncUI(); }
}
async function openList(id, quiet) {
  if (id === curId && VEH.length) { fillLists(); return; }
  curId = id; lset('cur', id); loadCache(id); fstage = ''; fmode = 'unfinished'; FC = {}; fzones = new Set(); limit = 60;
  if (quick && !STAGES().some(s => s.id === quick)) quick = '';
  fillLists(); fillQuick(); fillFilters(); render(); syncUI();
  if (!quiet) { tick = 1; try { await pullVehicles(); await pullMarks(true); online = true; } catch (e) { if (!e.status) online = false; } syncUI(); }
}

/* ======================= pantalla ======================= */
function fillLists() {
  const sel = $('lsel'), act = LISTS.filter(l => !l.archived), arc = LISTS.filter(l => l.archived);
  const opt = l => '<option value="' + esc(l.id) + '">' + esc(l.name) + (l.type ? ' · ' + esc(tr(l.type)) : '') + '</option>';
  sel.innerHTML = act.map(opt).join('') + (arc.length ? '<optgroup label="' + esc(tr('Archivadas')) + '">' + arc.map(opt).join('') + '</optgroup>' : '');
  sel.value = curId || ''; $('lbar').hidden = !LISTS.length;
  const l = L(); $('lname').textContent = l ? l.name + (l.type ? ' · ' + tr(l.type) : '') + (l.archived ? ' ' + tr('(archivada)') : '') : '';
  $('arch').textContent = tr(l && l.archived ? 'Desarchivar lista' : 'Archivar lista');
}
function fillQuick() {
  $('qsel').innerHTML = '<option value="">' + esc(tr('Apagado')) + '</option>' + STAGES().map(s => '<option value="' + esc(s.id) + '">' + esc(tr(s.label)) + '</option>').join('');
  $('qsel').value = quick; const s = STAGES().find(x => x.id === quick), b = $('qban');
  b.hidden = !s; { const hn = document.querySelector('.pad .hint'); if (hn) hn.hidden = !!s; } if (s) { b.style.background = okColor(s.color); b.textContent = '⚡ ' + tr('Modo rápido') + ': ' + tr('cada VIN que confirmes (Enter o escáner) se marca en') + ' ' + tr(s.label); }
}
function fillFilters() {
  const S = STAGES(), C = COLS();
  if (fstage && !S.some(s => s.id === fstage)) fstage = '';
  if (fstage ? !['has', 'missing'].includes(fmode) : !['unfinished', 'finished', 'all'].includes(fmode)) fmode = fstage ? 'missing' : 'unfinished';
  const CCk = colChoices(); for (const k in FC) { const o = CCk.find(x => x.c.key === k); if (!o) { delete FC[k]; continue; } for (const v of [...FC[k]]) if (!o.vals.includes(v)) FC[k].delete(v); if (!FC[k].size) delete FC[k]; }
  void C;
}
const cval = (x, k) => String(x[k] == null ? '' : x[k]).trim();
/* Columnas que llena la gente en la app (ej. Picking record: Lark / WMS). El valor vive en marks con stage '_c_' + key */
const isNoteCol = c => !c.input && /\bnotes?\b|nota|remark|coment|comment|备注|비고/i.test(c.key + ' ' + c.label);
const noteBadge = x => COLS().filter(c => isNoteCol(c) && c.show !== 'no' && cval(x, c.key)).map(c => '<span class="nbad">' + esc(cval(x, c.key)) + '</span>').join('');
/* ⚠ Daños / observaciones: mark '_dmg', note = 'Tipo · dónde', photo = foto */
const DMG = '_dmg', DMG_DEF = ['Rayón', 'Golpe / abolladura', 'Vidrio / espejo', 'Llanta / rin', 'Pintura / sucio', 'Otro'];
let DMGT = lget('c:dmgt', null) || DMG_DEF, DMGF = false, CHGF = false; // CHGF: ver solo los carros conectados en Cargas
const dmgOf = (v, M) => { const m = ((M || MARKS)[v] || {})[DMG]; return m && m.t ? m : null; };
const dmgTxt = (m, f) => { const p = String(m && m.note || '').split(' · '); p[0] = f(p[0]); return p.join(' · '); };
const dmgType = m => String(m && m.note || '').split(' · ')[0] || tr('Daño');
const dmgBadge = x => { const m = dmgOf(x.vin); return m ? '<span class="dmbd">⚠ ' + esc(tr(dmgType(m))) + (m.photo ? ' 📷' : '') + '</span>' : ''; };
const FCOLS = () => COLS().filter(c => c.input && !c.off);
const fpure = x => { const o = Object.assign({}, x); Object.keys(o).forEach(k => { if (k.startsWith('uf_')) delete o[k]; }); return o; };
function fApply(V, M, C) { const F = (C || COLS()).filter(c => c.input); if (!F.length) return; for (const x of V) for (const c of F) { const m = (M[x.vin] || {})['_c_' + c.key]; x[c.key] = m && m.t && m.note ? m.note : ''; } }
function fSet(v, key, val) { if (!curId) return; const s = '_c_' + key, now = Date.now(); MARKS[v] = MARKS[v] || {};
  const m = Object.assign({}, MARKS[v][s] || {}); if (val) { m.t = now; m.by = ME; m.note = val; } else { delete m.t; m.note = ''; } MARKS[v][s] = m;
  queue(v, s, val ? { done_at: iso(now), done_by: ME || null, note: val } : { done_at: null, done_by: ME || null, note: null }); }
function fCtl(x, c) { const v = cval(x, c.key), opts = c.opts || [];
  if (c.input === 'text') return '<button type="button" class="fsl ftx' + (v ? ' on' : '') + '" data-cft="' + esc(c.key) + '" data-v="' + esc(x.vin) + '" aria-label="' + esc(tr(c.label)) + '">' + (v ? esc(v) : '✎') + '</button>';
  return '<select class="fsl' + (v ? ' on' : '') + '" data-cfs="' + esc(c.key) + '" data-v="' + esc(x.vin) + '" aria-label="' + esc(tr(c.label)) + '"><option value="">—</option>'
    + opts.map(o => '<option' + (o === v ? ' selected' : '') + '>' + esc(o) + '</option>').join('') + (v && !opts.includes(v) ? '<option selected>' + esc(v) + '</option>' : '') + '</select>'; }
function fBox(x) { return FCOLS().map(c => '<div class="fld"><span>' + esc(tr(c.label)) + '</span>' + fCtl(x, c) + '</div>').join(''); }
function colChoices() {
  return COLS().filter(c => c.show !== 'no').map(c => ({ c, vals: [...new Set(VEH.map(x => cval(x, c.key)).concat(c.opts || []))].filter(Boolean).sort() }))
    .filter(o => o.vals.length >= 2 && o.vals.length <= 40 && o.vals.length < VEH.length).slice(0, 5);
}
const colOk = x => { if (DMGF && !dmgOf(x.vin)) return false; if (CHGF && !chOf(x.vin)) return false; for (const k in FC) if (FC[k].size && !FC[k].has(cval(x, k))) return false; return true; }; // varias opciones del mismo filtro valen juntas (ej. WASH o PRESERVATION)
function fgOn(c) { const n = parseInt(okColor(c).slice(1), 16); return (0.299 * (n >> 16) + 0.587 * (n >> 8 & 255) + 0.114 * (n & 255)) > 160 ? '#141714' : '#fff'; }
function abbrs() {
  const S = STAGES(), AB = {}, clean = s => tr(s.label).replace(/[^A-Za-zÁÉÍÓÚÑáéíóúñ0-9]/g, '').toUpperCase() || tr(s.label).slice(0, 2);
  S.forEach(s => { const c = clean(s), one = c.slice(0, 1); AB[s.id] = S.filter(o => clean(o).slice(0, 1) === one).length > 1 ? c.slice(0, 2) : one; });
  return AB;
}
function drawFilters(shown) {
  const S = STAGES(), AB = abbrs(), base = VEH.filter(x => colOk(x) && (!fzones.size || fzones.has(zoneOf(x))));
  let fin = 0; const cnt = {}; S.forEach(s => cnt[s.id] = 0);
  for (const x of base) { for (const s of S) if (done(x.vin, s.id)) cnt[s.id]++; if (finished(x.vin)) fin++; }
  const tot = base.length, st = S.find(s => s.id === fstage), hasLoc = VEH.some(x => bayOf(x)), CC = colChoices();
  // 1) Faltan · Listos · Todos
  $('seg').innerHTML = [['unfinished', 'Faltan', tot - fin], ['finished', 'Listos', fin], ['all', 'Todos', tot]].map(m => '<button type="button" data-seg="' + m[0] + '" aria-pressed="' + (!fstage && fmode === m[0]) + '">' + esc(tr(m[1])) + '<b>' + m[2] + '</b></button>').join('');
  // 2) botones que abren cada panel
  const zl = [...fzones].sort(), chip = (k, ico, lab, on) => '<button type="button" class="fchip" data-sheet="' + k + '" aria-pressed="' + !!on + '">' + ico + ' ' + esc(lab) + ' <span aria-hidden="true">▾</span></button>';
  $('fbar').innerHTML = (VEH.some(x => dmgOf(x.vin)) || DMGF ? '<button type="button" class="fchip dmc" data-dmgf="1" aria-pressed="' + DMGF + '">⚠ ' + esc(tr('Con daño')) + ' <b>' + VEH.filter(x => dmgOf(x.vin)).length + '</b></button>' : '')
    + (VEH.some(x => chOf(x.vin)) || CHGF ? '<button type="button" class="fchip chc" data-chgf="1" aria-pressed="' + CHGF + '">⚡ ' + esc(tr('Cargando')) + ' <b>' + VEH.filter(x => chOf(x.vin)).length + '</b></button>' : '')
    + (hasLoc ? chip('zone', '📍', zl.length ? zl[0] + (zl.length > 1 ? ' +' + (zl.length - 1) : '') : tr('Zona'), zl.length) : '')
    + (S.length ? chip('stage', '☑', st ? tr(st.label) : tr('Fase'), st) : '')
    + CC.map(o => { const s = FC[o.c.key], l = s ? [...s].sort() : []; return chip('col:' + o.c.key, '', l.length ? l[0] + (l.length > 1 ? ' +' + (l.length - 1) : '') : tr(o.c.label), l.length); }).join('')
    + (hasLoc ? chip('sort', '⇅', SORT === 'loc' ? (SDIR === 1 ? 'A→Z' : 'Z→A') : tr('Orden'), SORT === 'loc' || SDIR === -1) : '');
  // 3) filtros activos, cada uno con su ✕
  const fcl = []; for (const k in FC) for (const v of [...FC[k]].sort()) fcl.push([k, v]); const pill = (k, txt) => '<button type="button" class="fpill" data-rm="' + esc(k) + '">' + esc(txt) + ' ✕</button>';
  $('fpills').innerHTML = zl.map(z => pill('z:' + z, z)).join('') + (st ? pill('stage', (fmode === 'has' ? '✓ ' : tr('Falta') + ' ') + tr(st.label)) : '') + fcl.map(([k, v]) => pill('c:' + k + '\u0001' + v, v)).join('')
    + (DMGF ? pill('dmg', '⚠ ' + tr('Con daño')) : '') + (CHGF ? pill('chg', '⚡ ' + tr('Cargando')) : '') + (zl.length + (st ? 1 : 0) + fcl.length + (DMGF ? 1 : 0) + (CHGF ? 1 : 0) > 1 ? '<button type="button" class="fpill clr" data-clr="1">' + esc(tr('Quitar todo')) + '</button>' : '');
  // 4) avance por fase (plegable)
  $('cards').innerHTML = S.map(s => { const c = okColor(s.color), p = tot ? Math.round(cnt[s.id] / tot * 100) : 0;
    return '<button type="button" class="card" data-card="' + esc(s.id) + '" aria-pressed="' + (fstage === s.id) + '" style="--c:' + c + ';--f:' + fgOn(c) + '"><span class="t"><span class="l" aria-hidden="true">' + esc(AB[s.id]) + '</span>' + esc(tr(s.label)) + '</span><span class="n">' + cnt[s.id] + ' <small>' + esc(tr('de')) + ' ' + tot + '</small></span><span class="bar"><i style="width:' + p + '%"></i></span></button>'; }).join('');
  $('prog').hidden = !S.length;
  $('sum').innerHTML = '<span><b>' + shown + '</b> ' + esc(tr(shown === 1 ? 'carro' : 'carros')) + (SORT === 'loc' && hasLoc ? ' · ' + esc(tr('por ubicación')) + ' ' + (SDIR === 1 ? 'A→Z' : 'Z→A') : '') + '</span>';
  if (SHEET) drawSheet(shown);
}
function drawSheet(shown) { // panel grande desde abajo para elegir un filtro
  const k = SHEET, S = STAGES(), B = $('fsB'); let t = '', h = '';
  const btn = (attrs, on, txt, sm) => '<button type="button" class="fopt" ' + attrs + ' aria-pressed="' + !!on + '">' + esc(txt) + (sm != null ? ' <small>' + sm + '</small>' : '') + '</button>';
  if (k === 'zone') { t = tr('Elige zona');
    const zc = {}; VEH.forEach(x => { const z = zoneOf(x); if (z) zc[z] = (zc[z] || 0) + 1; }); const byA = {};
    Object.keys(zc).sort().forEach(z => (byA[z[0]] = byA[z[0]] || []).push(z));
    h = '<p class="fsh2">' + esc(tr('Puedes elegir varias.')) + '</p>' + btn('data-fz=""', !fzones.size, tr('Todas las zonas'))
      + Object.keys(byA).map(A => '<p class="fsg">' + esc(tr('Área')) + ' ' + esc(A) + '</p><div class="fgrid">' + byA[A].map(z => btn('data-fz="' + esc(z) + '"', fzones.has(z), z, zc[z])).join('') + '</div>').join(''); }
  else if (k === 'stage') { t = tr('Fase');
    h = '<div class="fgrid">' + btn('data-fhm="missing"', fmode !== 'has', tr('Les falta')) + btn('data-fhm="has"', fmode === 'has', '✓ ' + tr('Ya la tienen')) + '</div>'
      + btn('data-fst=""', !fstage, tr('Todas las fases')) + '<div class="fgrid">' + S.map(s => btn('data-fst="' + esc(s.id) + '" style="--c:' + okColor(s.color) + '"', fstage === s.id, tr(s.label))).join('') + '</div>'; }
  else if (k.startsWith('col:')) { const key = k.slice(4), c = COLS().find(x => x.key === key), o = colChoices().find(x => x.c.key === key); t = c ? tr(c.label) : '';
    h = '<p class="fsh2">' + esc(tr('Puedes elegir varias.')) + '</p>' + btn('data-fcv=""', !(FC[key] && FC[key].size), tr('Todos')) + '<div class="fgrid">' + (o ? o.vals : []).map(v => btn('data-fcv="' + esc(v) + '"', !!(FC[key] && FC[key].has(v)), v, VEH.filter(x => cval(x, key) === v).length)).join('') + '</div>'; }
  else if (k === 'sort') { t = tr('Orden');
    h = '<div class="fgrid">' + btn('data-fso="orig"', SORT === 'orig', tr('Como vino')) + btn('data-fso="loc"', SORT === 'loc', '📍 ' + tr('Por ubicación')) + '</div><div class="fgrid">'
      + btn('data-fsd="1"', SDIR === 1, SORT === 'loc' ? 'A→Z ↑' : '↑ ' + tr('Normal')) + btn('data-fsd="-1"', SDIR === -1, SORT === 'loc' ? 'Z→A ↓' : '↓ ' + tr('Al revés')) + '</div>'; }
  $('fsT').textContent = t; B.innerHTML = h; $('fsOk').textContent = tr('Ver') + ' ' + shown + ' ' + tr(shown === 1 ? 'carro' : 'carros'); }
function openSheet(k) { SHEET = k; render(); open_('fsht'); }
function closeSheet() { SHEET = ''; close_('fsht'); }
$('fsX').onclick = closeSheet; $('fsOk').onclick = closeSheet; $('fsht').addEventListener('click', e => { if (e.target === $('fsht')) closeSheet(); });
function stats() {
  const S = STAGES(); let fin = 0, none = 0; const cnt = {}; S.forEach(s => cnt[s.id] = 0);
  for (const x of VEH) { let k = 0; for (const s of S) if (done(x.vin, s.id)) { cnt[s.id]++; k++; } if (finished(x.vin)) fin++; else if (!k) none++; }
  $('sTot').textContent = VEH.length; $('sDone').textContent = fin; $('sNone').textContent = none;
}
function fieldTags(x, mode) {
  return COLS().filter(c => !(c.input && !c.off && mode !== 'all') && (mode === 'all' ? c.show !== 'no' : c.show === 'card')).map(c => x[c.key] ? '<span class="tag' + (isNoteCol(c) ? ' tnote' : '') + '"><b>' + esc(tr(c.label)) + '</b>' + esc(x[c.key]) + '</span>' : '').join(' ');
}
function stageButtons(x) {
  return '<div class="stg">' + STAGES().map(s => {
    const m = MARKS[x.vin] && MARKS[x.vin][s.id] || {}, on = !!m.t, na = isNA(x.vin, s.id), extra = (m.note && !na ? ' 📝' : '') + (m.photo ? ' 📷' : '');
    return '<div class="sbw" style="position:relative"><button class="sb' + (on ? ' on' : '') + (na ? ' na' : '') + '" style="--c:' + okColor(s.color) + '" data-s="' + esc(s.id) + '" data-v="' + esc(x.vin) + '">' + (on ? '✓ ' : '') + esc(tr(s.label))
      + '<small>' + (na ? esc(tr('No aplica')) : on ? esc(hh(m.t) + (m.by ? ' · ' + m.by : '')) : esc(tr('Toca para marcar'))) + esc(extra) + '</small></button>'
      + '<button class="sx" style="color:' + (on ? '#fff' : okColor(s.color)) + '" data-d="' + esc(s.id) + '" data-v="' + esc(x.vin) + '" aria-label="' + esc(tr('Nota')) + ' / ' + esc(tr('foto')) + '">⋯</button></div>';
  }).join('') + '</div>';
}
function matches() {
  const q = $('q').value.toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (q.length < 4) return { q, m: [] };
  return { q, m: VEH.filter(x => x.vin.endsWith(q) || (q.length >= 6 && x.vin.includes(q))) };
}
function search() {
  const { q, m } = matches(), r = $('res');
  if (q.length < 4) { r.innerHTML = ''; return m; }
  if (!m.length) { r.innerHTML = '<div class="note">' + esc(tr('No hay ningún VIN que termine en')) + ' ' + esc(q) + ' ' + esc(tr('en esta lista.')) + '</div>' + (ADMIN && curId ? '<button type="button" class="pri" style="min-height:52px;margin-top:8px" data-addvin="' + esc(q) + '">➕ ' + esc(tr('Agregar VIN a mano')) + '</button>' : ''); return m; }
  let h = m.length > 1 ? '<div class="note">' + esc(tr('Hay')) + ' ' + m.length + ' ' + esc(tr('carros que terminan en')) + ' ' + esc(q) + '. ' + esc(tr('Confirma con el VIN completo o escribe un dígito más.')) + '</div>' : '';
  const qs = STAGES().find(s => s.id === quick);
  h += m.slice(0, 6).map(x => '<div class="hit' + (finished(x.vin) ? ' done' : '') + '"><div class="vin">' + vinH(x.vin, Math.min(q.length, 6)) + '</div>' + chgBadge(x)
    + (qs && m.length === 1 ? (!done(x.vin, qs.id) ? '<button class="pri qmark" style="background:' + okColor(qs.color) + ';border-color:' + okColor(qs.color) + '" data-s="' + esc(qs.id) + '" data-v="' + esc(x.vin) + '">⚡ ' + esc(tr('Marcar')) + ' ' + esc(tr(qs.label)) + '</button>' : '<div class="qdone">✓ ' + esc(tr(qs.label)) + '</div>') : '')
    + '<div class="fields">' + fieldTags(x, 'all') + '</div>'
    + (m.length === 1 ? nextBox(x) : '')
    + stageButtons(x) + (ADMIN && m.length === 1 ? '<button type="button" class="edv" data-edv="' + esc(x.vin) + '">✏️ ' + esc(tr('Editar VIN y datos')) + '</button>' : '') + '</div>').join('');
  r.innerHTML = h; return m;
}
function filtered() {
  return VEH.filter(x => {
    if (!colOk(x)) return false;
    if (fzones.size && !fzones.has(zoneOf(x))) return false;
    if (fstage) { const d = done(x.vin, fstage); return fmode === 'all' || (fmode === 'has' ? d : !d); }
    if (fmode === 'all') return true;
    const k = nDone(x.vin), f = finished(x.vin);
    return fmode === 'finished' ? f : fmode === 'none' ? (k === 0 && !f) : !f;
  });
}
const listKind = t => { t = String(t || ''); return /despach|dispatch/i.test(t) ? 'despacho' : /quick|qiqo|recib|receiv|inbound/i.test(t) ? 'inbound' : /preserv/i.test(t) ? 'preserv' : t ? 'otro' : 'inbound'; };
const LT_LABEL = { despacho: 'DESPACHO', inbound: 'INBOUND', preserv: 'PRESERVATION' };
function applyTheme() { const l = L(), k = l ? listKind(l.type) : 'inbound', root = document.documentElement;
  if (root.dataset.lt !== k) { root.dataset.lt = k; const mc = document.querySelector('meta[name=theme-color]'); if (mc) mc.content = { despacho: '#0F2A44', inbound: '#ff5a1f', preserv: '#1F7A4C', otro: '#5B3E96' }[k]; }
  const lab = l ? (LT_LABEL[k] || String(tr(l.type) || '').toUpperCase()) : ''; $('ltp').hidden = !lab; if ($('ltp').textContent !== lab) $('ltp').textContent = lab; }
function render() { applyTheme(); fApply(VEH, MARKS);
  stats(); search();
  let Lx = filtered();
  const hasLoc = VEH.some(x => bayOf(x));
  if (hasLoc && SORT === 'loc') { const K = new Map(Lx.map(x => [x.vin, bayOf(x) || '~'])); Lx.sort((a, b) => { const p = K.get(a.vin), q = K.get(b.vin); if (p === '~' || q === '~') return p === q ? 0 : p === '~' ? 1 : -1; return (p < q ? -1 : p > q ? 1 : 0) * SDIR; }); } // sin ubicación siempre al final
  else if (hasLoc && SORT === 'orig' && SDIR === -1) Lx.reverse();
  else if (fstage && fmode === 'has') Lx.sort((a, b) => (MARKS[b.vin][fstage].t || 0) - (MARKS[a.vin][fstage].t || 0));
  drawFilters(Lx.length);
  const S = STAGES(), sh = Lx.slice(0, limit), AB = abbrs(), board = VIEW === 'board';
  document.querySelectorAll('[data-vw]').forEach(b => b.setAttribute('aria-pressed', String(b.dataset.vw === VIEW)));
  $('list').classList.toggle('board', board); $('tbH').hidden = !board;
  if (board) { const N = VEH.length, F = VEH.filter(x => finished(x.vin)).length, pc = N ? Math.round(F / N * 100) : 0; // tablero del despacho
    $('tbH').innerHTML = '<div class="tbt"><b>' + F + '</b> ' + esc(tr('de')) + ' ' + N + ' ' + esc(tr('listos para salir')) + '<span>' + pc + '%</span></div><div class="tbb"><i style="width:' + pc + '%"></i></div>';
    $('list').innerHTML = sh.length ? sh.map(x => { const sub = COLS().filter(c => c.show === 'card' && !c.input && !isNoteCol(c) && x[c.key]).map(c => x[c.key]).join(' · ');
      return '<li class="bc' + (finished(x.vin) ? ' done' : '') + '"><button class="open bv" data-open="' + esc(x.vin) + '" aria-label="' + esc(tr('Ver detalle')) + ' ' + esc(x.vin) + '"><span class="vin">' + vinH(x.vin, 5) + '</span>' + chgBadge(x) + dmgBadge(x) + noteBadge(x) + (sub ? '<span class="sub2">' + esc(sub) + '</span>' : '') + '</button>' + nextBox(x) + '</li>'; }).join('') : '<li class="empty">' + esc(tr('No hay carros aquí.')) + '</li>';
    $('more').style.display = Lx.length > limit ? 'block' : 'none'; $('more').textContent = tr('Ver más') + ' (' + (Lx.length - limit) + ')'; return; }
  const FC1 = FCOLS().filter(c => c.show !== 'no');
  $('list').innerHTML = sh.length ? sh.map(x => {
    const sub = COLS().filter(c => c.show === 'card' && !c.input && !isNoteCol(c) && x[c.key]).map(c => x[c.key]).join(' · ');
    return '<li class="' + (finished(x.vin) ? 'done' : '') + (FC1.length ? ' fr' : '') + '"><button class="grow open" data-open="' + esc(x.vin) + '" aria-label="' + esc(tr('Ver detalle')) + ' ' + esc(x.vin) + '"><span class="vin">' + vinH(x.vin) + '</span>' + chgBadge(x) + dmgBadge(x) + noteBadge(x) + (sub ? '<span class="sub2">' + esc(sub) + '</span>' : '') + '</button><div class="sq">'
      + S.map(s => { const m = MARKS[x.vin] && MARKS[x.vin][s.id]; const on = !!(m && m.t);
        return '<button class="' + (on ? 'on' : '') + (on && isNA(x.vin, s.id) ? ' na' : '') + '" style="--c:' + okColor(s.color) + '" data-l="' + esc(s.id) + '" data-v="' + esc(x.vin) + '" aria-label="' + esc(tr(s.label)) + ': ' + esc(tr(on ? 'Hecho' : 'Pendiente')) + '" title="' + esc(tr(s.label)) + (on ? ' ' + esc(hh(m.t)) : '') + '">' + esc(AB[s.id]) + '</button>'; }).join('')
      + '<button class="rdq' + (isReady(x.vin) ? ' on' : '') + '" data-tg="' + READY + '" data-v="' + esc(x.vin) + '" aria-label="' + esc(tr('Listo para salir')) + '" title="' + esc(tr('Listo para salir')) + '">🏁</button>'
      + '</div>' + (FC1.length ? '<div class="fcl">' + FC1.map(c => fCtl(x, c)).join('') + '</div>' : '') + '</li>'; }).join('') : '<li class="empty">' + esc(tr('No hay carros aquí.')) + '</li>';
  if (FC1.length && sh.length) $('list').insertAdjacentHTML('afterbegin', '<li class="fr lhd" aria-hidden="true"><span>VIN</span><span class="fcl">' + FC1.map(c => '<span>' + esc(tr(c.label)) + '</span>').join('') + '</span></li>');
  $('more').style.display = Lx.length > limit ? 'block' : 'none'; $('more').textContent = tr('Ver más') + ' (' + (Lx.length - limit) + ')';
}

/* ======================= eventos ======================= */
document.body.addEventListener('change', e => { const s = e.target.closest('select[data-cfs]'); if (!s) return; const c = COLS().find(q => q.key === s.dataset.cfs);
  fSet(s.dataset.v, s.dataset.cfs, s.value); toast((s.value ? '✓ ' : '↺ ') + s.dataset.v.slice(-4) + ' · ' + (c ? tr(c.label) : '') + (s.value ? ': ' + s.value : '')); });
document.body.addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return; const d = b.dataset;
  if (d.s && d.v) toggle(d.v, d.s, false);
  else if (d.l && d.v) toggle(d.v, d.l, true);
  else if (d.d && d.v) openDetail(d.v, d.d);
  else if (d.open) { let n = 4; while (n < d.open.length && VEH.filter(x => x.vin.endsWith(d.open.slice(-n))).length > 1) n++; $('q').value = d.open.slice(-n); search(); $('q').closest('.pad').scrollIntoView({ behavior: 'smooth', block: 'start' }); }
  else if (d.seg) { fstage = ''; fmode = d.seg; limit = 60; render(); }
  else if (d.vw) { VIEW = d.vw; lset('c:view', VIEW); limit = 60; render(); }
  else if (d.card) { if (fstage === d.card) { fstage = ''; fmode = 'unfinished'; } else { fstage = d.card; fmode = 'missing'; } limit = 60; render(); }
  else if (d.sheet) openSheet(d.sheet);
  else if (d.fz !== undefined) { if (!d.fz) fzones.clear(); else if (fzones.has(d.fz)) fzones.delete(d.fz); else fzones.add(d.fz); limit = 60; render(); }
  else if (d.fst !== undefined) { fstage = d.fst; fmode = d.fst ? (fmode === 'has' ? 'has' : 'missing') : 'unfinished'; limit = 60; render(); }
  else if (d.fhm) { fmode = d.fhm; if (!fstage) { const S = STAGES(); if (S.length) fstage = S[0].id; } limit = 60; render(); }
  else if (d.fcv !== undefined) { const key = SHEET.slice(4); if (!d.fcv) delete FC[key]; else { const s = FC[key] || (FC[key] = new Set()); if (s.has(d.fcv)) s.delete(d.fcv); else s.add(d.fcv); if (!s.size) delete FC[key]; } limit = 60; render(); }
  else if (d.fso) { SORT = d.fso; lset('c:sort', SORT); limit = 60; render(); }
  else if (d.fsd) { SDIR = +d.fsd; lset('c:sdir', SDIR); limit = 60; render(); }
  else if (d.rm) { if (d.rm === 'dmg') DMGF = false; else if (d.rm === 'chg') CHGF = false; else if (d.rm.startsWith('z:')) fzones.delete(d.rm.slice(2)); else if (d.rm === 'stage') { fstage = ''; fmode = 'unfinished'; } else if (d.rm.startsWith('c:')) { const [k, v] = d.rm.slice(2).split('\u0001'); if (FC[k]) { FC[k].delete(v); if (!FC[k].size) delete FC[k]; } } limit = 60; render(); }
  else if (d.chgf) { CHGF = !CHGF; limit = 60; render(); }
  else if (d.dmgf) { DMGF = !DMGF; limit = 60; render(); }
  else if (d.dmg) dmgOpen(d.dmg);
  else if (d.clr) { DMGF = CHGF = false; fstage = ''; fmode = 'unfinished'; FC = {}; fzones = new Set(); limit = 60; render(); }
});
function quickMark(x) {
  const s = STAGES().find(z => z.id === quick); if (!s || !x) return false;
  if (done(x.vin, s.id)) toast(x.vin.slice(-4) + ' · ' + tr(s.label) + ' ' + tr('ya estaba marcado'));
  else { setMark(x.vin, s.id, true); toast('⚡ ' + x.vin.slice(-4) + ' · ' + tr(s.label)); }
  return true;
}
$('q').addEventListener('input', () => search());
$('q').addEventListener('keydown', e => { if (e.key === 'Enter') { const m = search(); if (m.length === 1 && quick) { quickMark(m[0]); $('q').value = ''; search(); } } });
$('clr').onclick = () => { $('q').value = ''; search(); $('q').focus(); };
$('qsel').onchange = e => { quick = e.target.value; fillQuick(); search(); };
$('more').onclick = () => { limit += 100; render(); };
$('lsel').onchange = e => { $('q').value = ''; quick = ''; openList(e.target.value); };

/* ---------- detalle de fase: nota, foto, historial ---------- */
let det = null;
function openDetail(v, s) {
  det = { v, s }; const m = MARKS[v] && MARKS[v][s] || {};
  $('sdT').textContent = tr(stageLabel(s)) + ' · ' + v.slice(-6);
  $('sdS').textContent = m.t ? '✓ ' + hm(m.t) + (m.by ? ' · ' + m.by : '') : tr('Pendiente');
  $('sdN').value = m.note || '';
  $('sdP').innerHTML = m.photo && /^https:\/\//.test(m.photo) ? '<a href="' + esc(m.photo) + '" target="_blank" rel="noopener"><img class="ph" src="' + esc(m.photo) + '" alt="' + esc(tr('foto')) + '"></a>' : '';
  $('sdDel').hidden = !ADMIN; $('sdEd').hidden = !ADMIN;
  open_('sd');
}
$('sdC').onclick = () => close_('sd');
$('sdDel').onclick = () => { if (!det || !ADMIN) return; const v = det.v, id = curId;
  ask(tr('¿Quitar el VIN') + ' ' + v + ' ' + tr('de esta lista? Se quita para todos.'), async () => {
    try {
      const rows = await api('lists?id=eq.' + enc(id) + '&select=vehicles');
      const cur = rows && rows[0] && Array.isArray(rows[0].vehicles) ? rows[0].vehicles : VEH;
      const nv = cur.filter(x => !(x && x.vin === v));
      await adminDo('admin_list_save', { p_id: id, p_data: { vehicles: nv.map(fpure) } }, () => api('lists?id=eq.' + enc(id), { method: 'PATCH', prefer: 'return=minimal', body: { vehicles: nv.map(fpure) } }));
      try { await adminDo('admin_marks_clear', { p_id: id, p_vin: v }, () => api('marks?list_id=eq.' + enc(id) + '&vin=eq.' + enc(v), { method: 'DELETE', prefer: 'return=minimal' })); } catch (e) {}
      OUTBOX = OUTBOX.filter(x => !(x.list_id === id && x.vin === v)); lset('outbox2', OUTBOX); rebuildPending();
      if (id === curId) { VEH = nv.filter(r => r && typeof r.vin === 'string'); delete MARKS[v]; vehUpdated = null; saveCache(); fillFilters(); render(); search(); }
      close_('sd'); toast(tr('VIN quitado de la lista'));
    } catch (e) { failT(e); }
  }); };
$('sdY').onclick = () => { if (!det) return; setNote(det.v, det.s, $('sdN').value.trim()); close_('sd'); toast(tr('Nota guardada')); };
async function shrink(file) {
  const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = URL.createObjectURL(file); });
  const k = Math.min(1, 1600 / Math.max(img.naturalWidth, img.naturalHeight)), c = document.createElement('canvas');
  c.width = Math.round(img.naturalWidth * k); c.height = Math.round(img.naturalHeight * k);
  c.getContext('2d').drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(img.src);
  return await new Promise(res => c.toBlob(res, 'image/jpeg', 0.8));
}
$('sdF').onchange = async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f || !det) return;
  if (!navigator.onLine) { toast(tr('Las fotos necesitan conexión')); return; }
  const { v, s } = det; toast(tr('Subiendo foto…'));
  try {
    const blob = await shrink(f), path = slug(curId) + '/' + v + '/' + s + '-' + Date.now() + '.jpg';
    await api('/storage/v1/object/fotos/' + path, { raw: true, method: 'POST', blob, timeout: 60000 });
    const url = URL_ + '/storage/v1/object/public/fotos/' + path;
    MARKS[v] = MARKS[v] || {}; MARKS[v][s] = Object.assign({}, MARKS[v][s] || {}, { photo: url });
    queue(v, s, { photo: url, done_by: MARKS[v][s].by || ME || null });
    if (det && det.v === v && det.s === s) openDetail(v, s);
    toast(tr('Foto guardada'));
  } catch (err) { toast(tr('No se pudo subir la foto')); }
};
$('sdH').onclick = async () => {
  if (!det) return; const { v } = det;
  try {
    const rows = await api('events?list_id=eq.' + enc(curId) + '&vin=eq.' + enc(v) + '&select=stage,action,by_name,note,at&order=at.desc&limit=200');
    const act = { done: 'marcó', undo: 'desmarcó', note: 'nota', photo: 'foto' };
    $('hiT').textContent = tr('Historial') + ' · ' + v.slice(-6);
    $('hiL').innerHTML = (rows || []).length ? rows.map(r => '<li><b>' + esc(hm(ms(r.at))) + '</b> · ' + esc(r.by_name || '—') + ' ' + esc(tr(act[r.action] || r.action)) + ' <b>' + esc(stageLabel(r.stage)) + '</b>'
      + (r.action === 'note' && r.note ? '<br>“' + esc(r.note) + '”' : '') + (r.action === 'photo' && /^https:\/\//.test(r.note || '') ? ' <a href="' + esc(r.note) + '" target="_blank" rel="noopener">📷</a>' : '') + '</li>').join('') : '<li>' + esc(tr('Sin cambios todavía.')) + '</li>';
    open_('hi');
  } catch (e) { toast(tr('El historial necesita conexión')); }
};
$('hiC').onclick = () => close_('hi');

/* ---------- copiar y exportar ---------- */
function summaryText() { // resumen bonito para pegar en WeChat o WhatsApp: solo emojis y texto normal (WeChat no entiende * ni ```)
  const l = L(); if (!l) return ''; const S = STAGES(), base = VEH.filter(x => colOk(x) && (!fzones.size || fzones.has(zoneOf(x)))), n = base.length;
  const bar = (k, t, w, q) => { const f = t ? Math.round(k / t * w) : 0; return (q || '🟩').repeat(f) + '⬜'.repeat(w - f); }; // cuadritos emoji: miden igual en cualquier app
  const sq = c => { const m = /^#?([0-9a-f]{6})$/i.exec(okColor(c) || ''); if (!m) return '⬜'; const v = parseInt(m[1], 16), r = v >> 16, g = v >> 8 & 255, b = v & 255;
    const P = [['🟥', 220, 50, 50], ['🟧', 240, 130, 30], ['🟨', 240, 200, 40], ['🟩', 50, 160, 70], ['🟦', 40, 110, 200], ['🟪', 130, 70, 190], ['🟫', 130, 85, 50], ['⬛', 30, 30, 30]];
    return P.reduce((best, p) => { const d = (p[1] - r) ** 2 + (p[2] - g) ** 2 + (p[3] - b) ** 2; return d < best[1] ? [p[0], d] : best; }, ['⬜', 1e9])[0]; };
  const fin = base.filter(x => finished(x.vin)), miss = base.filter(x => !finished(x.vin)), pc = n ? Math.round(fin.length / n * 100) : 0;
  const d = new Date(), when = d.toLocaleDateString(LOC(), { weekday: 'short', day: 'numeric', month: 'short' }) + ' · ' + d.toLocaleTimeString(LOC(), { hour: 'numeric', minute: '2-digit' });
  const out = ['🚗 ' + String(l.name).toUpperCase(), '📅 ' + when + (ME ? ' · ' + ME : '')];
  const fl = []; if (fzones.size) fl.push('📍 ' + [...fzones].sort().join(', ')); for (const k in FC) fl.push([...FC[k]].sort().join(' / '));
  if (fl.length) out.push('🔎 ' + tr('Solo') + ': ' + fl.join(' · '));
  out.push('', '✅ ' + tr('Listos') + ': ' + fin.length + ' ' + tr('de') + ' ' + n + ' (' + pc + '%)', bar(fin.length, n, 10));
  if (S.length) { out.push('', '【' + tr('Por fase') + '】');
    S.forEach(s => { const k = base.filter(x => done(x.vin, s.id)).length, q = sq(s.color); out.push(q + ' ' + tr(s.label) + ' · ' + k + '/' + n, bar(k, n, 10, q === '⬜' ? '🟩' : q)); }); }
  const zc = {}; miss.forEach(x => { const z = zoneOf(x); if (z) zc[z] = (zc[z] || 0) + 1; }); const zs = Object.entries(zc).sort((p, q) => q[1] - p[1] || (p[0] < q[0] ? -1 : 1));
  if (zs.length) out.push('', '【' + tr('Faltan por zona') + '】', '📍 ' + zs.map(([z, c]) => z + ': ' + c).join(' · '));
  const nc = colChoices().filter(o => o.vals.length <= 8).sort((p, q) => (/note|nota/i.test(q.c.key + q.c.label) ? 1 : 0) - (/note|nota/i.test(p.c.key + p.c.label) ? 1 : 0))[0];
  if (nc) { const cc = {}; base.forEach(x => { const v = cval(x, nc.c.key); if (v) cc[v] = (cc[v] || 0) + 1; });
    const ic = v => /wash|lav/i.test(v) ? '🧽 ' : /preserv/i.test(v) ? '🛡 ' : /pdi|insp|check/i.test(v) ? '🔍 ' : /charg|carg|bat/i.test(v) ? '🔋 ' : '• ';
    const es = Object.entries(cc).sort((p, q) => q[1] - p[1]); if (es.length) out.push('', '【' + tr('Por') + ' ' + tr(nc.c.label) + '】', es.map(([v, c]) => ic(v) + v + ' ' + c).join(' · ')); }
  if (miss.length) { const shown = miss.slice(0, 10).map(x => '…' + x.vin.slice(-4)); out.push('', '⚠️ ' + tr('Faltan') + ' ' + miss.length + ': ' + shown.join(', ') + (miss.length > 10 ? ' ' + tr('y') + ' ' + (miss.length - 10) + ' ' + tr('más') : ''));
  } else if (n) out.push('', '🎉 ' + tr('¡Todos listos!'));
  return out.join('\n'); }
$('copy').onclick = async () => { const t = summaryText(); if (!t) return;
  try { await navigator.clipboard.writeText(t); toast(tr('Resumen copiado. Pégalo en WeChat o WhatsApp.')); }
  catch (e) { try { if (navigator.share) { await navigator.share({ text: t }); return; } } catch (z) {} toast(tr('No se pudo copiar')); } };
let xlsxP = null;
function loadXLSX() { if (window.XLSX) return Promise.resolve(window.XLSX); if (!xlsxP) xlsxP = loadScript('https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js').then(() => window.XLSX).catch(e => { xlsxP = null; throw e; }); return xlsxP; }
async function saveFile(name, buf) {
  const file = new File([buf], name, { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  if (navigator.canShare && navigator.canShare({ files: [file] })) { try { await navigator.share({ files: [file], title: name }); return true; } catch (e) { if (e && e.name === 'AbortError') return false; } }
  const a = document.createElement('a'); a.href = URL.createObjectURL(file); a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 4000); return true;
}
$('xls').onclick = async () => {
  const l = L(); if (!l) return; toast(tr('Preparando Excel…'));
  let X; try { X = await loadXLSX(); } catch (e) { toast(tr('No se pudo cargar el lector de Excel; revisa la conexión')); return; }
  const S = STAGES(), C = COLS().filter(c => c.show !== 'no');
  const f = t => { const d = new Date(t); return [d.toLocaleDateString('es-AU'), d.toLocaleTimeString('es-AU', { hour:'2-digit', minute:'2-digit' })]; };
  const H = ['VIN'].concat(C.map(c => tr(c.label)));
  S.forEach(s => H.push(tr(s.label) + ' ' + tr('fecha'), tr(s.label) + ' ' + tr('hora'), tr(s.label) + ' ' + tr('por'), tr(s.label) + ' ' + tr('nota')));
  const rows = VEH.map(x => { const r = [x.vin].concat(C.map(c => x[c.key] == null ? '' : x[c.key])); S.forEach(s => { const m = MARKS[x.vin] && MARKS[x.vin][s.id] || {}; r.push(...(m.t ? f(m.t) : ['', '']), m.t ? (m.by || '') : '', m.note || ''); }); return r; });
  const wb = X.utils.book_new(), ws = X.utils.aoa_to_sheet([H].concat(rows));
  ws['!cols'] = H.map((h, i) => ({ wch: i === 0 ? 20 : Math.min(24, Math.max(9, String(h).length + 2)) })); ws['!autofilter'] = { ref: 'A1:' + X.utils.encode_col(H.length - 1) + (rows.length + 1) };
  X.utils.book_append_sheet(wb, ws, tr('Carros'));
  const rs = [[tr('Lista'), l.name], [tr('Exportado'), f(Date.now()).join(' ')], [tr('Total'), VEH.length]].concat(S.map(s => [tr(s.label), VEH.filter(x => done(x.vin, s.id)).length]), [[tr('Terminados (todas las fases)'), VEH.filter(x => finished(x.vin)).length]]);
  const wr = X.utils.aoa_to_sheet(rs); wr['!cols'] = [{ wch: 26 }, { wch: 24 }]; X.utils.book_append_sheet(wb, wr, tr('Resumen'));
  try {
    const ev = await api('events?list_id=eq.' + enc(l.id) + '&select=vin,stage,action,by_name,note,at&order=at.asc&limit=50000', { timeout: 30000 });
    const act = { done: 'marcó', undo: 'desmarcó', note: 'nota', photo: 'foto' };
    const he = X.utils.aoa_to_sheet([['VIN', tr('Fase'), tr('Acción'), tr('Fecha'), tr('Hora'), tr('Persona'), tr('Nota')]].concat((ev || []).map(r => [r.vin, stageLabel(r.stage), tr(act[r.action] || r.action), ...f(ms(r.at)), r.by_name || '', r.note || ''])));
    he['!cols'] = [{ wch: 20 }, { wch: 16 }, { wch: 10 }, { wch: 11 }, { wch: 7 }, { wch: 14 }, { wch: 40 }]; X.utils.book_append_sheet(wb, he, tr('Historial'));
  } catch (e) { /* sin conexión: se exporta sin historial */ }
  const buf = X.write(wb, { bookType: 'xlsx', type: 'array' }), d = new Date();
  const name = 'SalidaVIN_' + l.name.replace(/[^A-Za-z0-9]+/g, '_') + '_' + d.getFullYear() + String(d.getMonth() + 1).padStart(2, '0') + String(d.getDate()).padStart(2, '0') + '.xlsx';
  try { if (await saveFile(name, buf)) toast(tr('Excel listo')); } catch (e) { toast(tr('No se pudo descargar el Excel')); }
};

/* ---------- admin ---------- */
function adminUI() { $('mnAdm').hidden = !ADMIN; const rb = document.querySelector('#tabs [data-tab=rep]'); if (rb) rb.hidden = !ADMIN; if (!ADMIN) { close_('mh'); if (TAB === 'rep') setTab('cars'); } $('adm').hidden = false; $('adm').textContent = tr(ADMIN ? '🔓 Salir de admin' : '🔒 Admin'); }
function adminOff() { ADMIN = false; APIN = ''; lset('admin', false); try { LS && LS.removeItem('apin'); LS && LS.removeItem('yAdm'); } catch (e) {} adminUI(); if ($('sd').classList.contains('on')) { $('sdDel').hidden = true; $('sdEd').hidden = true; } }
$('adm').onclick = () => { if (ADMIN) { admLogout(); toast(tr('Saliste del modo admin')); return; } $('pinI').value = ''; $('pinI').classList.remove('bad'); $('pinE').hidden = true; $('pinD').value = lget('c:dev', '') || devGuess(); open_('pin'); setTimeout(() => $('pinI').focus(), 50); };
$('pinN').onclick = () => close_('pin'); $('pinX').onclick = () => close_('pin');
function devAgent() { const u = navigator.userAgent || '', os = /iPhone|iPad|iPod/.test(u) ? (/iPad/.test(u) ? 'iPad' : 'iOS') : /Android/.test(u) ? 'Android' : /Windows/.test(u) ? 'Windows' : /Mac/.test(u) ? 'Mac' : /Linux/.test(u) ? 'Linux' : '';
  const br = /EdgA?\//.test(u) ? 'Edge' : /SamsungBrowser/.test(u) ? 'Samsung' : /CriOS|Chrome\//.test(u) ? 'Chrome' : /FxiOS|Firefox\//.test(u) ? 'Firefox' : /Safari\//.test(u) ? 'Safari' : ''; return [br, os].filter(Boolean).join(' · '); }
function devGuess() { const u = navigator.userAgent || '', k = /iPhone/.test(u) ? 'iPhone' : /iPad/.test(u) ? 'iPad' : /Android/.test(u) ? 'Android' : /Windows|Mac|Linux/.test(u) ? 'PC' : tr('Celular'); return ME ? k + ' · ' + ME : k; }
function pinBad(msg) { const i = $('pinI'); i.value = ''; i.classList.remove('bad'); void i.offsetWidth; i.classList.add('bad'); $('pinE').textContent = msg; $('pinE').hidden = false; setTimeout(() => i.focus(), 30); }
$('pinI').addEventListener('input', () => $('pinI').classList.remove('bad'));
$('pinY').onclick = async () => { const p = $('pinI').value.trim(); if (!p) { $('pinI').focus(); return; } const dev = $('pinD').value.trim() || devGuess(); const b = $('pinY'); b.disabled = true;
  try { let tok = '';
    try { const r = await rpc('admin_login', { p_pin: p, p_device: dev, p_agent: devAgent() });
      if (r && r.ok && r.token) tok = r.token;
      else if (r && r.err === 'locked') { pinBad('🔒 ' + tr('Demasiados intentos. Espera') + ' ' + (r.wait || 5) + ' min.'); return; }
      else { const n = r && r.left != null ? r.left : null; pinBad(tr('PIN incorrecto.') + (n != null ? ' ' + tr(n === 1 ? 'Te queda 1 intento.' : 'Te quedan') + (n === 1 ? '' : ' ' + n + ' ' + tr('intentos.')) : '')); return; } }
    catch (e) { if (e.status !== 404) { toast(tr('No se pudo guardar; revisa la conexión')); return; }
      /* sin el SQL nuevo todavía: forma vieja */ let ok = false; try { ok = (await rpc('admin_ok', { p_pin: p })) === true; } catch (e2) { toast(tr('No se pudo guardar; revisa la conexión')); return; }
      if (!ok) { pinBad(tr('PIN incorrecto.')); return; } tok = p; }
    lset('c:dev', dev); ADMIN = true; APIN = tok; lset('apin', tok); lset('admin', true); admTouch(true); close_('pin'); adminUI(); toast(tr('Modo admin activado')); }
  finally { b.disabled = false; } };
/* sesión de admin: se cierra sola si no se usa */
const ADM_S = { idle: 15, ping: 0, warn: false };
async function admIdleLoad() { try { const t = await api('settings?key=eq.admin_idle&select=value'); const v = t && t[0] && +t[0].value; if (v > 0) ADM_S.idle = v; } catch (e) {} }
const admLast = () => +(lget('aAct', 0) || 0);
function admTouch(force) { const now = Date.now(); if (!force && now - admLast() < 15000) return; lset('aAct', now);
  if (ADMIN && APIN.length >= 32 && (force || now - ADM_S.ping > 120000)) { ADM_S.ping = now; rpc('admin_ping', { p_pin: APIN }).then(r => { if (r === 'pin' && ADMIN) { adminOff(); toast(tr('Tu sesión de admin se cerró. Entra otra vez con el PIN.'), 6000); } }).catch(() => {}); } }
function admLogout() { const t = APIN; adminOff(); if (t && t.length >= 32) rpc('admin_logout', { p_pin: t }).catch(() => {}); }
['pointerdown', 'keydown', 'scroll', 'touchstart'].forEach(ev => window.addEventListener(ev, () => { if (ADMIN && !ADM_S.warn) admTouch(); }, { passive: true, capture: true }));
document.addEventListener('visibilitychange', () => { if (!document.hidden) admCheck(); });
function admCheck() { if (!ADMIN) { $('idw').hidden = true; ADM_S.warn = false; return; } const idle = ADM_S.idle * 6e4, gone = Date.now() - (admLast() || Date.now());
  if (gone >= idle) { $('idw').hidden = true; ADM_S.warn = false; admLogout(); toast('🔒 ' + tr('Sesión de admin cerrada por inactividad'), 6000); return; }
  const left = idle - gone; if (left <= 60000) { ADM_S.warn = true; $('idwT').textContent = tr('Tu sesión de admin se cierra en') + ' ' + Math.max(1, Math.ceil(left / 1000)) + ' s'; $('idw').hidden = false; }
  else if (ADM_S.warn) { ADM_S.warn = false; $('idw').hidden = true; } }
$('idwY').onclick = () => { ADM_S.warn = false; $('idw').hidden = true; admTouch(true); toast('✓ ' + tr('Sigues como admin')); };
setInterval(admCheck, 1000); admIdleLoad(); if (ADMIN && !admLast()) lset('aAct', Date.now()); setTimeout(() => { if (ADMIN) admTouch(true); }, 1500);
/* lista de sesiones */
const SES = { list: [] };
function sesAgo(t) { const m = Math.floor((Date.now() - new Date(t).getTime()) / 6e4); return m < 1 ? tr('Activo ahora') : tr('Hace {n}').replace('{n}', m < 60 ? m + ' min' : Math.floor(m / 60) + ' h'); }
function sesDraw() { const L = SES.list, n = L.length;
  $('sesN').textContent = n + ' ' + tr(n === 1 ? 'sesión activa' : 'sesiones activas') + '. ' + tr('Cierra las que no reconozcas.');
  $('sesL').innerHTML = L.map(s => { const ic = /iOS|iPad|Android/.test(s.agent || '') ? '📱' : /Windows|Mac|Linux/.test(s.agent || '') ? '💻' : '📱', ag = sesAgo(s.last_seen);
    return '<div class="sesr' + (s.me ? ' me' : '') + '"><span class="ic" aria-hidden="true">' + ic + '</span><span class="md"><b>' + esc(s.device || tr('Celular')) + (s.me ? '<span class="tag">' + esc(tr('Este')) + '</span>' : '') + '</b><small>' + esc(s.agent || '') + '</small><small' + (/min|ahora|now/i.test(ag) ? ' class="on"' : '') + '>' + esc(ag) + '</small></span>'
      + '<button type="button" data-sesk="' + esc(s.id) + '"' + (s.me ? '' : ' class="k"') + '>' + esc(tr(s.me ? 'Salir' : 'Cerrar')) + '</button></div>'; }).join('') || '<p class="fsh2">—</p>';
  $('sesO').hidden = !L.some(s => !s.me);
  $('sesI').innerHTML = [[5, '5 min'], [15, '15 min'], [30, '30 min'], [60, '1 h']].map(([v, t]) => '<button type="button" data-sesi="' + v + '" aria-pressed="' + (ADM_S.idle === v) + '">' + t + '</button>').join(''); }
async function sesLoad() { try { const r = await adminDo('admin_sessions_list', {}); SES.list = Array.isArray(r) ? r : []; sesDraw(); return true; }
  catch (e) { if (!e.pin) { close_('ses'); toast(tr(e && e.status === 404 ? 'Falta correr en Supabase el SQL de seguridad 2.' : 'No se pudo guardar; revisa la conexión'), 6000); } return false; } }
$('sesB').onclick = async () => { close_('mn'); SES.list = []; sesDraw(); open_('ses'); await admIdleLoad(); sesLoad(); };
$('sesX').onclick = () => close_('ses');
$('ses').addEventListener('click', async e => { const k = e.target.closest('[data-sesk]'), iv = e.target.closest('[data-sesi]');
  if (k) { const s = SES.list.find(x => String(x.id) === k.dataset.sesk); if (!s) return;
    if (s.me) { close_('ses'); admLogout(); toast(tr('Saliste del modo admin')); return; }
    try { await adminDo('admin_session_close', { p_id: s.id }); SES.list = SES.list.filter(x => x !== s); sesDraw(); toast('🗑 ' + (s.device || tr('Celular')) + ' ' + tr('ya no es admin')); } catch (err) { if (!err.pin) toast(tr('No se pudo guardar; revisa la conexión')); } }
  if (iv) { const v = +iv.dataset.sesi; try { await adminDo('admin_setting', { p_key: 'admin_idle', p_value: v }); ADM_S.idle = v; sesDraw(); toast('✓ ' + tr('Se cierra sola después de') + ' ' + iv.textContent); } catch (err) { if (!err.pin) toast(tr('No se pudo guardar; revisa la conexión')); } } });
$('sesO').onclick = async () => { try { await adminDo('admin_session_close', { p_id: null }); SES.list = SES.list.filter(s => s.me); sesDraw(); toast('🗑 ' + tr('Solo queda este celular como admin')); } catch (err) { if (!err.pin) toast(tr('No se pudo guardar; revisa la conexión')); } };
$('pinI').addEventListener('keydown', e => { if (e.key === 'Enter') $('pinY').click(); });

/* Importar Excel con columnas libres */
const colLetter = i => { let s = ''; i++; while (i) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; };
const cleanCell = v => String(v == null ? '' : v).replace(/\s+/g, ' ').trim().replace(/^6(\d{2}-\d{1,3}-\d{1,3})$/, 'G$1'); // el escáner a veces lee la G como 6
const cleanVin = v => String(v == null ? '' : v).toUpperCase().replace(/[^A-Z0-9]/g, '');
function guessLabel(vals, used) {
  const nz = vals.filter(Boolean), all = re => nz.length && nz.filter(v => re.test(v)).length >= nz.length * 0.8;
  const pick = l => used.has(l) ? '' : l;
  if (all(/^[A-Z]{1,2}\d{1,3}(-\d{1,3}){1,3}$/i)) return pick('Ubicación');
  if (all(/\b(BYD|SEALION|SEAL|ATTO|DOLPHIN|SHARK|TANG|HAN|MODEL)\b/i)) return pick('Modelo');
  if (all(/\b(BLACK|WHITE|BLUE|GREY|GRAY|SILVER|RED|GREEN|PINK|PURPLE|GOLD|BEIGE)\b/i)) return pick('Color');
  if (all(/\b(WASH|PDI|PRESERV\w*|INSPECT\w*|CHARG\w*|NOTES?|HOLD|DAMAGE|CLEAN\w*|REPAIR|URGENT|PRIORITY|PR)\b/i) || (nz.length && nz.length <= vals.length * 0.7 && all(/^[A-Za-z][A-Za-z0-9 .\/-]{0,24}$/))) return pick('Notes'); // pocas celdas llenas con palabras = notas
  if (new Set(nz).size <= 12 && all(/[A-Za-z]/) && !used.has('Destino')) return 'Destino';
  return '';
}
function isCheckCol(vals) { const nz = vals.filter(Boolean); return !nz.length || nz.every(v => /^(TRUE|FALSE|VERDADERO|FALSO|X|✓|✔|☐|☑|0|1|YES|NO|SI|SÍ)$/i.test(v)); }
let IMP = null;
$('file').onchange = async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  try {
    let sheets;
    if (/\.csv$/i.test(f.name)) sheets = [{ name: 'CSV', rows: (await f.text()).split(/\r?\n/).map(l => l.split(/[,;\t]/)) }];
    else { const X = await loadXLSX(); const wb = X.read(await f.arrayBuffer()); sheets = wb.SheetNames.map(n => ({ name: n, rows: X.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: false, defval: '' }) })); }
    let best = null;
    for (const sh of sheets) {
      const width = sh.rows.reduce((w, r) => Math.max(w, r.length), 0), hits = new Array(width).fill(0);
      sh.rows.forEach(r => r.forEach((c, i) => { if (VIN_RE.test(cleanVin(c))) hits[i]++; }));
      const vc = hits.indexOf(Math.max(0, ...hits));
      if (vc >= 0 && hits[vc] > 0 && (!best || hits[vc] > best.n)) best = { sh, vc, n: hits[vc], width };
    }
    if (!best) { toast(tr('No encontré ningún VIN en ese archivo')); return; }
    const { sh, vc, width } = best, data = [], seen = new Set(); let first = -1;
    sh.rows.forEach((r, i) => { const v = cleanVin(r[vc]); if (VIN_RE.test(v) && !seen.has(v)) { seen.add(v); data.push(r); if (first < 0) first = i; } });
    const hdr = first > 0 ? sh.rows[first - 1] : null;
    const hasHdr = !!(hdr && !VIN_RE.test(cleanVin(hdr[vc])) && hdr.filter(c => cleanCell(c)).length >= 2);
    const sig = (hasHdr ? 'h:' + hdr.map(cleanCell).join('|') : 'n:' + width + ':' + vc).toLowerCase();
    const saved = (lget('c:colmaps', {})[sig]) || (TPL.__colmaps && TPL.__colmaps[sig]) || null;
    const used = new Set(), cols = [];
    for (let c = 0; c < width; c++) {
      if (c === vc) continue;
      const vals = data.map(r => cleanCell(r[c]));
      if (!vals.some(Boolean)) continue;
      const head = hasHdr ? cleanCell(hdr[c]) : '', chk = isCheckCol(vals);
      let label = head || (chk ? tr('Casilla') + ' ' + colLetter(c) : guessLabel(vals, used)) || (tr('Columna') + ' ' + colLetter(c)); used.add(label);
      let show = chk ? 'no' : /^(Destino|Modelo|Ubicación)$/.test(label) || /dest|model|loc|bay/i.test(head) ? 'card' : 'detail';
      if (saved && saved[c]) { label = saved[c].label || label; show = saved[c].show || show; }
      cols.push({ c, label, show, sample: vals.find(Boolean) || '' });
    }
    IMP = { file: f.name, sig, vc, data, cols };
    $('impInfo').textContent = data.length + ' ' + tr('vehículos en la hoja') + ' "' + sh.name + '" · ' + tr('VIN en la columna') + ' ' + colLetter(vc)
      + (curId ? ' · ' + data.filter(r => !VEH.some(x => x.vin === cleanVin(r[vc]))).length + ' ' + tr('no están en la lista actual') : '');
    $('impMap').innerHTML = cols.map((k, i) => '<div class="mapr"><label style="gap:2px"><input data-ml="' + i + '" value="' + esc(k.label) + '" maxlength="30" aria-label="' + esc(tr('Columna')) + ' ' + colLetter(k.c) + '"><small>' + colLetter(k.c) + ' · ' + esc(k.sample) + '</small></label>'
      + '<select data-ms="' + i + '" aria-label="' + esc(k.label) + '"><option value="card">' + esc(tr('Ver en tarjeta')) + '</option><option value="detail">' + esc(tr('Solo en detalle')) + '</option><option value="no">' + esc(tr('No guardar')) + '</option></select></div>').join('');
    cols.forEach((k, i) => { document.querySelector('[data-ms="' + i + '"]').value = k.show; });
    $('impName').value = f.name.replace(/\.[^.]+$/, '').slice(0, 40);
    try { const t = await api('settings?key=eq.templates&select=value'); if (t && t[0] && t[0].value) { TPL = t[0].value; lset('c:tpl', TPL); } } catch (e) {}
    const types = Object.keys(TPL).filter(k => !k.startsWith('__')); if (!types.length) types.push('Despacho');
    $('impType').innerHTML = types.map(t => '<option value="' + esc(t) + '">' + esc(tr(t)) + '</option>').join('');
    if (types.includes('Despacho')) $('impType').value = 'Despacho';
    $('impA').hidden = !curId; open_('imp');
  } catch (err) { toast(tr('No se pudo leer el archivo')); }
};
function readMapping() {
  const out = [], keys = new Set(['vin']);
  IMP.cols.forEach((k, i) => {
    const label = (document.querySelector('[data-ml="' + i + '"]').value || '').trim() || (tr('Columna') + ' ' + colLetter(k.c));
    const show = document.querySelector('[data-ms="' + i + '"]').value; k.label = label; k.show = show;
    if (show === 'no') return;
    let key = slug(label), n = 2; while (keys.has(key)) key = slug(label) + '_' + n++; keys.add(key);
    out.push({ c: k.c, key, label, show });
  });
  const maps = lget('c:colmaps', {}); maps[IMP.sig] = {}; IMP.cols.forEach(k => { maps[IMP.sig][k.c] = { label: k.label, show: k.show, g: k.g || '' }; }); lset('c:colmaps', maps);
  return out;
}
function rowsToVehicles(map) { return IMP.data.map(r => { const o = { vin: cleanVin(r[IMP.vc]) }; map.forEach(m => { const v = cleanCell(r[m.c]); if (v) o[m.key] = v; }); return o; }); }
$('impC').onclick = () => { close_('imp'); IMP = null; };
$('impY').onclick = async () => {
  if (!IMP) return; const map = readMapping(), name = $('impName').value.trim() || tr('Lista nueva'), type = $('impType').value;
  const stages = JSON.parse(JSON.stringify(TPL[type] || DEF_TPL[type] || DEF_TPL.Despacho));
  const columns = map.map(m => ({ key: m.key, label: m.label, show: m.show })).concat((FTPL[type] || []).map(c => Object.assign({}, c))), vehicles = rowsToVehicles(map);
  const id = slug(name).replace(/_/g, '-') + '-' + Date.now().toString(36);
  close_('imp');
  try { await adminDo('admin_list_save', { p_id: id, p_data: { name, type, columns, stages, vehicles } }, () => api('lists', { method: 'POST', prefer: 'return=minimal', body: { id, name, type, columns, stages, vehicles } })); IMP = null; await pullLists(); await openList(id); toast(tr('Lista creada') + ': ' + vehicles.length); }
  catch (e) { failT(e); }
};
$('impA').onclick = async () => {
  if (!IMP || !curId) return; const map = readMapping(), l = L(); close_('imp');
  try {
    const rows = await api('lists?id=eq.' + enc(curId) + '&select=vehicles,columns');
    const base = rows && rows[0] && Array.isArray(rows[0].vehicles) ? rows[0].vehicles : VEH, columns = rows && rows[0] && Array.isArray(rows[0].columns) ? rows[0].columns.slice() : COLS().slice();
    map.forEach(m => { const ex = columns.find(c => (c.label || '').toLowerCase() === m.label.toLowerCase()); if (ex) m.key = ex.key; else { let k = m.key, n = 2; while (columns.some(c => c.key === k)) k = m.key + '_' + n++; m.key = k; columns.push({ key: k, label: m.label, show: m.show }); } });
    const have = new Set(base.map(x => x.vin)), add = rowsToVehicles(map).filter(x => !have.has(x.vin));
    const body = { vehicles: base.concat(add).map(fpure), columns }, id = curId;
    await adminDo('admin_list_save', { p_id: id, p_data: body }, () => api('lists?id=eq.' + enc(id), { method: 'PATCH', prefer: 'return=minimal', body }));
    IMP = null; vehUpdated = null; await pullLists(); await pullVehicles(); toast(add.length + ' ' + tr('vehículos agregados') + ' · ' + (l ? l.name : ''));
  } catch (e) { failT(e); }
};

/* Editor de fases */
let FE = [];
let FF = [], FTPL = lget('c:ftpl', null) || {};
function ffRender() { $('ffList').innerHTML = FF.length ? FF.map((c, i) => '<div class="ffr' + (c.off ? ' off' : '') + '"><div class="ffh"><input data-ffl="' + i + '" value="' + esc(c.label) + '" maxlength="30" aria-label="' + esc(tr('Nombre')) + '">'
    + '<button type="button" class="ffon" data-ffo="' + i + '" aria-pressed="' + !c.off + '">' + (c.off ? esc(tr('Apagada')) : '✓ ' + esc(tr('Activa'))) + '</button><button type="button" data-ffx="' + i + '" aria-label="' + esc(tr('Quitar')) + '">🗑</button></div>'
    + (c.input === 'opt' ? '<label class="rpl"><span>' + esc(tr('Opciones (separadas por coma)')) + '</span><input data-ffp="' + i + '" value="' + esc((c.opts || []).join(', ')) + '" maxlength="200" placeholder="Lark, WMS"></label>' : '<small class="fsh2">✎ ' + esc(tr('Se escribe en la app')) + '</small>') + '</div>').join('')
  : '<p class="fsh2">' + esc(tr('Todavía no hay columnas para llenar.')) + '</p>'; }
function ffRead() { FF.forEach((c, i) => { const q = s => document.querySelector(s), l = q('[data-ffl="' + i + '"]'), p = q('[data-ffp="' + i + '"]'); if (l) c.label = l.value.trim() || c.label; if (p) c.opts = [...new Set(p.value.split(/[,;\n]+/).map(t => t.trim()).filter(Boolean))].slice(0, 12); }); }
function ffAdd(input) { ffRead(); FF.push(Object.assign({ key: 'uf_' + Date.now().toString(36), label: input === 'opt' ? 'Picking record' : tr('Columna nueva'), show: 'card', input }, input === 'opt' ? { opts: [] } : {})); ffRender();
  const el = document.querySelector('[data-ffl="' + (FF.length - 1) + '"]'); if (el) { el.focus(); el.select(); } }
function feRender() {
  $('feList').innerHTML = FE.map((s, i) => s.hidden ? '' : '<div class="fe"><input type="color" data-fc="' + i + '" value="' + okColor(s.color) + '" aria-label="Color"><input data-fl="' + i + '" value="' + esc(s.label) + '" maxlength="24" aria-label="' + esc(tr('Fase')) + '">'
    + '<button data-fu="' + i + '" aria-label="' + esc(tr('Subir')) + '">↑</button><button data-fd="' + i + '" aria-label="' + esc(tr('Bajar')) + '">↓</button><button data-fx="' + i + '" aria-label="' + esc(tr('Quitar')) + '">✕</button></div>').join('');
}
function feRead() { FE.forEach((s, i) => { const l = document.querySelector('[data-fl="' + i + '"]'), c = document.querySelector('[data-fc="' + i + '"]'); if (l) s.label = l.value.trim() || s.label; if (c) s.color = c.value; }); }
$('fases').onclick = () => { const l = L(); if (!l) return; FE = JSON.parse(JSON.stringify(l.stages || [])); FF = JSON.parse(JSON.stringify((l.columns || []).filter(c => c.input))); $('feTpl').checked = false; feRender(); ffRender(); open_('fe'); };
$('ffAddO').onclick = () => ffAdd('opt'); $('ffAddT').onclick = () => ffAdd('text');
$('ffList').addEventListener('click', e => { const b = e.target.closest('button'); if (!b) return; ffRead(); const d = b.dataset;
  if (d.ffo !== undefined) { FF[+d.ffo].off = !FF[+d.ffo].off; ffRender(); }
  else if (d.ffx !== undefined) { const i = +d.ffx; ask(tr('¿Quitar la columna') + ' "' + FF[i].label + '"? ' + tr('Lo que ya se llenó se queda guardado, pero no se ve.'), () => { FF.splice(i, 1); ffRender(); }); } });
$('feList').addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return; feRead(); const d = b.dataset, vis = FE.map((s, i) => s.hidden ? -1 : i).filter(i => i >= 0);
  const mv = (i, dir) => { const p = vis.indexOf(i), j = vis[p + dir]; if (j === undefined) return; [FE[i], FE[j]] = [FE[j], FE[i]]; };
  if (d.fu) mv(+d.fu, -1); else if (d.fd) mv(+d.fd, 1); else if (d.fx) FE[+d.fx].hidden = true;
  feRender();
});
$('feAdd').onclick = () => { feRead(); let id = 'fase', n = 2; while (FE.some(s => s.id === id)) id = 'fase' + n++; FE.push({ id, label: tr('Fase nueva') + ' ' + (FE.filter(s => !s.hidden).length + 1), color: '#c2410c' }); feRender(); };
$('feC').onclick = () => close_('fe');
$('feY').onclick = async () => {
  feRead(); ffRead(); const l = L(); if (!l) return;
  if (FF.some(c => c.input === 'opt' && !(c.opts || []).length)) { toast(tr('Escribe al menos una opción, ej. Lark, WMS')); return; }
  const cols = (l.columns || []).filter(c => !c.input).concat(FF);
  FE.forEach(s => { if (/^fase\d*$/.test(s.id)) { let id = slug(s.label), n = 2; while (FE.some(o => o !== s && o.id === id)) id = slug(s.label) + n++; s.id = id; } });
  try {
    await adminDo('admin_list_save', { p_id: l.id, p_data: { stages: FE, columns: cols } }, () => api('lists?id=eq.' + enc(l.id), { method: 'PATCH', prefer: 'return=minimal', body: { stages: FE, columns: cols } }));
    if ($('feTpl').checked && l.type) { const t = Object.assign({}, FTPL); t[l.type] = FF.filter(c => !c.off).map(c => Object.assign({}, c)); await adminDo('admin_setting', { p_key: 'field_templates', p_value: t }); FTPL = t; lset('c:ftpl', FTPL); }
    if ($('feTpl').checked && l.type) { const t = Object.assign({}, TPL); t[l.type] = FE.filter(s => !s.hidden).map(s => ({ id: s.id, label: s.label, color: s.color })); await adminDo('admin_setting', { p_key: 'templates', p_value: t }, () => api('settings?on_conflict=key', { method: 'POST', prefer: 'resolution=merge-duplicates,return=minimal', body: [{ key: 'templates', value: t }] })); }
    close_('fe'); await pullLists(); toast(tr('Fases guardadas'));
  } catch (e) { failT(e); }
};

/* Editor de columnas */
let CE = [];
function ceDraw() {
  $('ceList').innerHTML = CE.map((c, i) => c.input ? '' : '<div class="cer"><div class="mapr"><input data-cl="' + i + '" value="' + esc(c.label) + '" maxlength="30" aria-label="' + esc(tr('Columna')) + '"><select data-cs="' + i + '" aria-label="' + esc(c.label) + '"><option value="card">' + esc(tr('Ver en tarjeta')) + '</option><option value="detail">' + esc(tr('Solo en detalle')) + '</option><option value="no">' + esc(c.input ? tr('Ocultar') : tr('No guardar')) + '</option></select></div>'
    + (c.input ? '<div class="cein"><small>' + (c.input === 'text' ? '✎ ' + esc(tr('Se escribe en la app')) : '☑ ' + esc(tr('Opciones')) + ':') + '</small>' + (c.input === 'opt' ? '<input data-co="' + i + '" value="' + esc((c.opts || []).join(', ')) + '" maxlength="200" aria-label="' + esc(tr('Opciones')) + '">' : '') + '<button type="button" class="mi dang" data-cdel="' + i + '">🗑 ' + esc(tr('Quitar')) + '</button></div>' : '') + '</div>').join('');
  CE.forEach((c, i) => { const s = document.querySelector('[data-cs="' + i + '"]'); if (s) s.value = c.show || 'detail'; }); }
function ceRead() { CE.forEach((c, i) => { const q = s => document.querySelector(s); if (!q('[data-cl="' + i + '"]')) return; c.label = q('[data-cl="' + i + '"]').value.trim() || c.label; c.show = q('[data-cs="' + i + '"]').value;
  const o = q('[data-co="' + i + '"]'); if (o) c.opts = [...new Set(o.value.split(/[,;\n]+/).map(t => t.trim()).filter(Boolean))].slice(0, 12); }); }
let NCT = 'opt';
$('cols').onclick = () => { const l = L(); if (!l) return; CE = JSON.parse(JSON.stringify(l.columns || [])); ceDraw(); open_('ce'); };
$('ce').addEventListener('click', e => { const d = e.target.closest('[data-cdel]'); if (d) { ceRead(); const i = +d.dataset.cdel, c = CE[i]; ask(tr('¿Quitar la columna') + ' "' + c.label + '"? ' + tr('Lo que ya se llenó se queda guardado, pero no se ve.'), () => { CE.splice(i, 1); ceDraw(); }); } });
async function ceSave(msg) { const l = L(); if (!l) return false;
  try { await adminDo('admin_list_save', { p_id: l.id, p_data: { columns: CE } }, () => api('lists?id=eq.' + enc(l.id), { method: 'PATCH', prefer: 'return=minimal', body: { columns: CE } })); await pullLists(); render(); toast(msg); return true; } catch (e) { failT(e); return false; } }
$('ceC').onclick = () => close_('ce');
$('ceY').onclick = async () => { ceRead(); if (await ceSave(tr('Columnas guardadas'))) close_('ce'); };

$('reset').onclick = () => { const l = L(); if (!l) return;
  ask(tr('¿Desmarcar TODAS las fases de todos los carros de') + ' "' + l.name + '" ' + tr('para todos? Los carros y el historial se mantienen.'), async () => {
    try { await api('marks?list_id=eq.' + enc(l.id), { method: 'PATCH', prefer: 'return=minimal', body: { done_at: null, done_by: ME || null } });
      OUTBOX = OUTBOX.filter(x => x.list_id !== l.id); lset('outbox2', OUTBOX); rebuildPending(); await pullMarks(true); toast(tr('Lista reiniciada')); }
    catch (e) { toast(tr('No se pudo guardar; revisa la conexión')); } }); };
$('arch').onclick = () => { const l = L(); if (!l) return;
  const go = async () => { try { await adminDo('admin_list_save', { p_id: l.id, p_data: { archived: !l.archived } }, () => api('lists?id=eq.' + enc(l.id), { method: 'PATCH', prefer: 'return=minimal', body: { archived: !l.archived } })); await pullLists(); toast(tr(l.archived ? 'Lista activa otra vez' : 'Lista archivada')); } catch (e) { failT(e); } };
  if (l.archived) go(); else ask(tr('¿Archivar') + ' "' + l.name + '"' + tr('? Sigue guardada y puedes consultarla en "Archivadas".'), go); };
$('del').onclick = () => { const l = L(); if (!l) return; const id = l.id, n = l.id === curId ? VEH.length : 0;
  ask(tr('¿Borrar para siempre la lista') + ' "' + l.name + '"' + (n ? ' (' + n + ' ' + tr('carros') + ')' : '') + '? ' + tr('Se borran los carros y todas sus marcas. No se puede deshacer.'), () =>
  ask(tr('Última confirmación: ¿borrar') + ' "' + l.name + '"?', async () => {
    try {
      const r = await adminDo('admin_list_delete', { p_id: id }, async () => {
        for (const t of ['events', 'marks']) { try { await api(t + '?list_id=eq.' + enc(id), { method: 'DELETE', prefer: 'return=minimal' }); } catch (e) {} }
        const x = await api('lists?id=eq.' + enc(id), { method: 'DELETE', prefer: 'return=representation' }); return x && x.length ? 'ok' : 'no'; });
      if (r !== 'ok') { toast(tr('Supabase todavía no deja borrar listas: falta activar el permiso.'), 7000); return; }
      OUTBOX = OUTBOX.filter(x => x.list_id !== id); lset('outbox2', OUTBOX); rebuildPending();
      try { ['c:veh:', 'c:marks:', 'c:sync:', 'c:vehu:'].forEach(k => LS && LS.removeItem(k + id)); } catch (e) {}
      if (curId === id) { curId = null; lset('cur', null); VEH = []; MARKS = {}; }
      LISTS = LISTS.filter(x => x.id !== id); lset('c:lists', LISTS);
      await pullLists().catch(() => { fillLists(); render(); }); toast(tr('Lista borrada'));
    } catch (e) { if (!e.pin) toast(e.status === 401 || e.status === 403 || e.status === 409 ? tr('Supabase todavía no deja borrar listas: falta activar el permiso.') : tr('No se pudo guardar; revisa la conexión'), 7000); }
  })); };

/* ---------- escáner ---------- */
let scan = null, lastCode = '', lastAt = 0;
function beep() { try { const a = new (window.AudioContext || window.webkitAudioContext)(), o = a.createOscillator(), g = a.createGain(); o.frequency.value = 880; g.gain.value = 0.15; o.connect(g); g.connect(a.destination); o.start(); setTimeout(() => { o.stop(); a.close(); }, 120); } catch (e) {} if (navigator.vibrate) navigator.vibrate(60); }
function vinFrom(text) {
  const up = String(text || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
  const exact = VEH.find(x => up.includes(x.vin)); if (exact) return { x: exact, vin: exact.vin };
  const m = up.match(/[A-HJ-NPR-Z0-9]{17}/g) || []; const v = m.length ? (up.length === 18 && up[0] === 'I' ? up.slice(1) : m[0]) : '';
  return { x: VEH.find(x => x.vin === v) || null, vin: v || up };
}
function onCode(text) {
  const now = Date.now(); if (text === lastCode && now - lastAt < 2500) return; lastCode = text; lastAt = now;
  const { x, vin } = vinFrom(text);
  if (!x) { $('camS').textContent = tr('No está en esta lista') + ': ' + String(vin).slice(0, 40); return; }
  beep();
  if (quick) { quickMark(x); const s = STAGES().find(z => z.id === quick); $('camS').textContent = '⚡ ' + x.vin.slice(-6) + ' · ' + (s ? tr(s.label) : '') + ' ✓'; return; }
  stopScan(); close_('cm'); $('q').value = x.vin; search(); $('res').scrollIntoView({ behavior: 'smooth', block: 'center' });
}
const CAMV = { facingMode: 'environment', width: { ideal: 1280 }, height: { ideal: 720 }, advanced: [{ focusMode: 'continuous' }] };
async function startScan() {
  const v = $('camv'); $('camS').textContent = tr('Abriendo cámara…'); open_('cm');
  try {
    if ('BarcodeDetector' in window) {
      const fm = await window.BarcodeDetector.getSupportedFormats().catch(() => []);
      const want = ['code_39', 'code_128', 'qr_code', 'data_matrix', 'pdf417'].filter(f => fm.includes(f));
      if (want.length) {
        const det = new window.BarcodeDetector({ formats: want });
        const stream = await navigator.mediaDevices.getUserMedia({ video: CAMV, audio: false });
        v.srcObject = stream; await v.play(); $('camS').textContent = tr('Apunta al código QR o de barras del VIN');
        let alive = true; scan = { stop: () => { alive = false; stream.getTracks().forEach(t => t.stop()); v.srcObject = null; } };
        const loop = async () => { if (!alive) return; try { const r = await det.detect(v); if (r && r[0]) onCode(r[0].rawValue); } catch (e) {} setTimeout(loop, 200); };
        loop(); return;
      }
    }
    if (!window.ZXing) await loadScript('https://cdn.jsdelivr.net/npm/@zxing/library@0.21.3/umd/index.min.js');
    const Z = window.ZXing, hints = new Map();
    hints.set(Z.DecodeHintType.POSSIBLE_FORMATS, [Z.BarcodeFormat.CODE_39, Z.BarcodeFormat.CODE_128, Z.BarcodeFormat.QR_CODE, Z.BarcodeFormat.DATA_MATRIX, Z.BarcodeFormat.PDF_417]);
    hints.set(Z.DecodeHintType.TRY_HARDER, true);
    const reader = new Z.BrowserMultiFormatReader(hints, 300);
    scan = { stop: () => { try { reader.reset(); } catch (e) {} } };
    const cb = r => { if (r) onCode(r.getText ? r.getText() : r.text); };
    if (reader.decodeFromConstraints) await reader.decodeFromConstraints({ video: CAMV }, v, cb);
    else await reader.decodeFromVideoDevice(undefined, v, cb);
    $('camS').textContent = tr('Apunta al código QR o de barras del VIN');
  } catch (e) { $('camS').textContent = tr('No se pudo abrir la cámara. Revisa el permiso en Ajustes > Safari > Cámara.'); }
}
function stopScan() { if (scan) { try { scan.stop(); } catch (e) {} scan = null; } }
$('camb').onclick = startScan;
$('camC').onclick = () => { stopScan(); close_('cm'); };

/* ---------- nombre, pantalla completa, idioma ---------- */
function whoUI() { $('who').textContent = '👤 ' + (ME || '—') + ' · ' + tr('Cambiar nombre'); }
function askName() { $('nmI').value = ME; open_('nm'); setTimeout(() => $('nmI').focus(), 50); }
$('nmY').onclick = () => { const v = $('nmI').value.trim(); if (!v) { $('nmI').focus(); return; } ME = v; lset('me', ME); close_('nm'); whoUI(); };
$('nmI').addEventListener('keydown', e => { if (e.key === 'Enter') $('nmY').click(); });
$('who').onclick = askName;
(function () {
  const d = document, E = d.documentElement, b = $('fs'), req = E.requestFullscreen || E.webkitRequestFullscreen;
  if (!req || !(d.fullscreenEnabled || d.webkitFullscreenEnabled)) { b.hidden = true; return; }
  const on = () => !!(d.fullscreenElement || d.webkitFullscreenElement);
  window.__fsUpd = () => { b.textContent = tr(on() ? '✕ Salir' : '⛶ Pantalla completa'); };
  b.onclick = async () => { try { if (on()) await (d.exitFullscreen || d.webkitExitFullscreen).call(d); else await req.call(E, { navigationUI: 'hide' }); } catch (e) { toast(tr('Este navegador no permite pantalla completa aquí')); } };
  d.addEventListener('fullscreenchange', window.__fsUpd); d.addEventListener('webkitfullscreenchange', window.__fsUpd);
})();
const TN = [];
(function walk(n) { for (const c of n.childNodes) { if (c.nodeType === 3) { const t = c.nodeValue.trim(); if (t && EN[t] !== undefined) TN.push([c, c.nodeValue, t]); } else if (c.nodeType === 1 && !/^(SCRIPT|STYLE|SELECT|UL)$/.test(c.tagName) && !['res', 'list', 'sync', 'lname', 'who', 'adm', 'fs', 'lng', 'arch', 'seg', 'cards', 'hm', 'cf', 'sum', 'qban', 'impMap', 'impInfo', 'feList', 'ceList', 'sdT', 'sdS', 'sdP', 'hiT', 'camS', 'dlgT'].includes(c.id)) walk(c); } })(document.body);
function applyLang() {
  document.documentElement.lang = lang === 'zh' ? 'zh-Hans' : lang;
  for (const [n, orig, t] of TN) n.nodeValue = lang === 'es' ? orig : orig.replace(t, tr(t));
  document.querySelectorAll('#chW option').forEach(op => { op.dataset.es = op.dataset.es || op.textContent; op.textContent = tr(op.dataset.es); }); $('lng').value = lang; $('lng').setAttribute('aria-label', tr('Idioma'));
  $('clr').setAttribute('aria-label', tr('Borrar')); $('camb').setAttribute('aria-label', tr('Escanear código')); document.title = tr('Salida VIN');
  if (window.__fsUpd) window.__fsUpd(); else $('fs').textContent = tr('⛶ Pantalla completa');
  adminUI(); whoUI(); fillLists(); fillQuick(); fillFilters(); render(); syncUI();
}
/* Mapa de la yarda (app aparte, con su propia clave) */
$('mapBtn').onclick = () => { const f = $('yframe'); if (!f.src) f.src = '../ubicacion-yarda/'; $('ymap').hidden = false; document.documentElement.style.overflow = 'hidden'; };
$('ymapX').onclick = () => { $('ymap').hidden = true; document.documentElement.style.overflow = ''; document.querySelectorAll('#tabs [data-tab]').forEach(b => b.setAttribute('aria-pressed', b.dataset.tab === TAB)); };
$('lng').onchange = () => { lang = $('lng').value; try { localStorage.setItem('lang', lang); } catch (e) {} applyLang(); };

/* ======================= despacho: siguiente paso, no aplica, ¿cómo llego? ======================= */
const NA = '⊘ No aplica';
const isNA = (v, s) => { const m = MARKS[v] && MARKS[v][s]; return !!(m && m.t && String(m.note || '').startsWith('⊘')); };
const BAY_RE = /\b([A-G]\d{2})-0*(\d{1,2})-0*(\d{1,2})\b/i; // acepta G06-13-01 y G06-013-001
const BAY6_RE = /^\s*6(\d{2})-0*(\d{1,2})-0*(\d{1,2})\s*$/; // el escáner a veces lee la G como 6 (603-017-001 → G03-17-01)
function bayOf(x) { let g = '';
  for (const k in x) { if (k === 'vin') continue; const s = String(x[k] || ''), m = s.match(BAY_RE); if (m) return m[1].toUpperCase() + '-' + m[2].padStart(2, '0') + '-' + m[3].padStart(2, '0'); if (!g) { const n = s.match(BAY6_RE); if (n) g = 'G' + n[1] + '-' + n[2].padStart(2, '0') + '-' + n[3].padStart(2, '0'); } }
  return g; }
function nextBox(x) {
  const S = STAGES(), n = S.length, k = nDone(x.vin), nx = S.find(s => !done(x.vin, s.id)), bay = bayOf(x);
  // las fases se marcan en el orden que cada uno quiera: toca cualquiera para marcarla o desmarcarla
  let h = '<div class="path" role="group" aria-label="' + esc(tr('Avance')) + '">' + S.map(s => { const d = done(x.vin, s.id), na = isNA(x.vin, s.id);
    return '<button type="button" class="' + (na ? 'na' : d ? 'ok' : '') + '" style="--c:' + okColor(s.color) + '" data-tg="' + esc(s.id) + '" data-v="' + esc(x.vin) + '" aria-pressed="' + d + '">' + (d && !na ? '✓ ' : '') + esc(tr(s.label)) + '</button>'; }).join('') + '</div>';
  h += fBox(x);
  { const m = dmgOf(x.vin); h += '<button type="button" class="dmb' + (m ? ' on' : '') + '" data-dmg="' + esc(x.vin) + '">⚠ ' + esc(m ? tr(dmgType(m)) + (m.note && m.note.includes(' · ') ? ' · ' + m.note.split(' · ').slice(1).join(' · ') : '') : tr('Daño / observación')) + (m && m.photo ? ' 📷' : '') + '</button>'; }
  const rd = isReady(x.vin);
  if (nx && n && !rd) h += '<p class="pth">' + esc(tr('Toca la fase que hiciste, en cualquier orden')) + ' · ' + k + ' ' + esc(tr('de')) + ' ' + n + '</p>';
  else if (!nx && n) h += '<p class="fin">✓ ' + esc(tr('Todas las fases listas')) + '</p>';
  h += '<button type="button" class="rdy' + (rd ? ' on' : '') + '" data-tg="' + READY + '" data-v="' + esc(x.vin) + '" aria-pressed="' + rd + '">🏁 ' + esc(tr(rd ? 'Listo para salir' : 'Marcar listo para salir')) + '</button>';
  if (bay) h += '<button class="go" data-go="' + esc(bay) + '">📍 ' + esc(tr('¿Cómo llego?')) + ' · ' + esc(bay) + '</button>';
  return h;
}
let AVE = null; // VIN que se está editando (null = agregar uno nuevo)
function addVinFlow(pre, editVin) { // formulario para agregar o editar un carro: VIN obligatorio, lo demás opcional (mismas columnas de la lista)
  if (!ADMIN) { toast(tr('Entra como admin para agregar carros.')); return; } if (!curId) return;
  AVE = editVin || null; const ex = AVE ? VEH.find(x => x.vin === AVE) || {} : {};
  const C = COLS().filter(c => !c.input), dl = (k, i) => { const vals = [...new Set(VEH.map(x => cval(x, k)).filter(Boolean))].sort().slice(0, 200); return vals.length ? '<datalist id="avd' + i + '">' + vals.map(v => '<option value="' + esc(v) + '">').join('') + '</datalist>' : ''; };
  $('avF').innerHTML = '<label><span class="lt">VIN <b style="color:#b42318">*</b></span><input id="avVin" maxlength="20" autocapitalize="characters" autocomplete="off" spellcheck="false" placeholder="17 ' + esc(tr('caracteres')) + '" value="' + esc(AVE ? AVE : pre && pre.length === 17 ? pre : '') + '"></label>'
    + C.map((c, i) => '<label><span class="lt">' + esc(tr(c.label)) + ' <small>' + esc(tr('opcional')) + '</small></span><input data-avk="' + esc(c.key) + '" list="avd' + i + '" autocomplete="off" value="' + esc(cval(ex, c.key)) + '">' + dl(c.key, i) + '</label>').join('')
    + (C.some(c => VEH.some(x => BAY_RE.test(String(x[c.key] || '')))) ? '' : '<label><span class="lt">' + esc(tr('Ubicación')) + ' <small>' + esc(tr('opcional')) + '</small></span><input data-avk="ubicacion" placeholder="G04-15-02" autocapitalize="characters" autocomplete="off" value="' + esc(cval(ex, 'ubicacion')) + '"></label>');
  $('avT').textContent = tr(AVE ? 'Editar carro' : 'Agregar carro'); $('avYt').textContent = tr(AVE ? 'Guardar cambios' : 'Agregar a la lista');
  open_('av'); setTimeout(() => $('avVin').focus(), 60); }
$('avN').onclick = () => close_('av');
$('sdEd').onclick = () => { if (det && ADMIN) addVinFlow('', det.v); };
$('avY').onclick = async () => {
  let v = $('avVin').value.toUpperCase().replace(/[^A-Z0-9]/g, '');
  if (v.length !== 17) { toast(tr('El VIN debe tener 17 caracteres.')); $('avVin').focus(); return; }
  const old = AVE, chg = old && old !== v;
  if ((!old || chg) && VEH.some(x => x.vin === v)) { toast(tr('Ese VIN ya está en la lista.')); return; }
  if ((!old || chg) && !vinOk(v) && !confirm(tr('El VIN parece mal escrito (no cuadra el dígito de control). ¿Agregarlo igual?'))) return;
  const nv = Object.assign({}, old ? VEH.find(x => x.vin === old) || {} : {}, { vin: v }); document.querySelectorAll('[data-avk]').forEach(i => delete nv[i.dataset.avk]); document.querySelectorAll('[data-avk]').forEach(i => { const t = i.value.trim(); if (t) nv[i.dataset.avk] = BAY_RE.test(t) ? t.toUpperCase() : t; });
  const id = curId; $('avY').disabled = true;
  try { const rows = await api('lists?id=eq.' + enc(id) + '&select=vehicles'), cur = rows && rows[0] && Array.isArray(rows[0].vehicles) ? rows[0].vehicles : VEH;
    if ((!old || chg) && cur.some(x => x && x.vin === v)) { toast(tr('Ese VIN ya está en la lista.')); return; }
    const body = { vehicles: (old ? cur.map(x => x && x.vin === old ? nv : x) : cur.concat([nv])).map(fpure) };
    if (old && !cur.some(x => x && x.vin === old)) body.vehicles.push(nv);
    await adminDo('admin_list_save', { p_id: id, p_data: body }, () => api('lists?id=eq.' + enc(id), { method: 'PATCH', prefer: 'return=minimal', body }));
    if (chg && MARKS[old]) { // las fases ya marcadas pasan al VIN corregido
      const mk = MARKS[old]; MARKS[v] = Object.assign({}, mk); delete MARKS[old];
      for (const s in mk) { const m = mk[s]; queue(v, s, { done_at: m.t ? iso(m.t) : null, done_by: m.by || null, note: m.note || null, photo: m.photo || null }); }
      try { await adminDo('admin_marks_clear', { p_id: id, p_vin: old }, () => api('marks?list_id=eq.' + enc(id) + '&vin=eq.' + enc(old), { method: 'DELETE', prefer: 'return=minimal' })); } catch (z) {} }
    if (id === curId) { VEH = body.vehicles.filter(r => r && typeof r.vin === 'string'); vehUpdated = null; saveCache(); fillFilters(); render(); search(); }
    close_('av'); close_('sd'); toast((old ? '✏️ ' : '➕ ') + v.slice(-5) + ' · ' + tr(old ? 'cambios guardados' : 'agregado a la lista'));
  } catch (e) { failT(e); } finally { $('avY').disabled = false; } };
$('addV').onclick = () => addVinFlow('');
/* ================= ⚡ Cargas AC (10 bahías, compartidas en Supabase) ================= */
const CH_N = 10, CH_EFF = 0.92, CH_H = 36e5;
const CH_MODELS = [['Atto 1 Essential', 30], ['Atto 1 Premium', 43.2], ['Atto 2', 51.1], ['Atto 3', 49.9], ['Atto 3', 60.5], ['Atto 3 Evo', 74.8], ['Dolphin Essential', 44.9], ['Dolphin Premium', 60.5], ['Seal Dynamic', 61.4], ['Seal Premium / Performance', 82.6], ['Sealion 5', 12.9], ['Sealion 5', 18.3], ['Sealion 6', 18.3], ['Sealion 6', 26.6], ['Sealion 7', 82.6], ['Sealion 8 Dynamic FWD', 19], ['Sealion 8 AWD', 35.6], ['Shark 6', 29.6]];
const CH = { bays: {}, hist: [], ok: null, last: 0, view: lget('c:chv', 'grid'), cur: 0, car: null, key: '', sec: 'bays', learn: lget('c:chl', []), range: 'week', q: '', edit: false, hid: 0 };
const chMs = t => t ? new Date(t).getTime() : 0;
/* Velocidad: sale de lo medido en la yarda. CH_SEED = % por hora real por modelo (30/12/2026: 5 cargas de Atto 2 con el % leído en el carro).
   Después aprende con cada carga que se libera con el % del carro. Los modelos sin medir usan la fórmula y avisan antes. */
const CH_SEED = { 'Atto 2': 15.5 }, CH_REAL0 = '2026-12-31T09:00:00Z', chOldRate = (kwh, kw) => kw * CH_EFF / kwh * 100;
const chKey = b => { const dup = CH_MODELS.filter(m => m[0] === b.model).length > 1; return b.model + (dup && b.kwh ? ' · ' + b.kwh + ' kWh' : '') + (b.kw && +b.kw !== 7 ? ' · ' + b.kw + ' kW' : ''); };
function chSpeed(b) { const f = chOldRate(b.kwh, b.kw), sd = CH_SEED[b.model], r0 = sd ? sd * b.kw / 7 : f, k = chKey(b), rs = [];
  for (const h of CH.learn) { if (h.model !== k || h.end_pct == null || rs.length >= 15) continue; const t = (chMs(h.end_at) - chMs(h.start_at)) / CH_H, d = h.end_pct - h.start_pct, v = d / t;
    if (!(t >= 0.75 && d >= 10 && h.end_pct < 98 && v > r0 * 0.6 && v < r0 * 1.8)) continue;
    const old = h.start_pct + f * t - h.end_pct; if (old > -0.1 && old < 1.1) continue; // un teléfono sin actualizar guardó el cálculo viejo, no el % del carro
    rs.push(v); }
  return { rate: (r0 * 3 + rs.reduce((a, v) => a + v, 0)) / (3 + rs.length), known: !!sd || rs.length >= 3 }; }
const chRead1 = b => b.refAt !== b.startAt || b.refPct !== b.startPct; // ya se leyó el % en el carro
const chEta = b => b.refAt + (b.target - b.refPct) / b.rate * CH_H;
const chFast = b => b.refAt + (b.target - b.refPct) / (b.rate * (chRead1(b) || chSpeed(b).known ? 1.08 : 1.25)) * CH_H;
const chSlow = b => b.refAt + (b.target - b.refPct) / (b.rate * 0.85) * CH_H;
const chRev = b => { const l = chFast(b) - b.refAt; return b.refAt + Math.max(l - 6e5, l / 2); }; // hora de ir a mirar: 10 min antes de lo que tardaría el carro más rápido
const chSt = b => { const n = Date.now(); return b.refPct >= b.target || chEta(b) <= n ? 'due' : chRev(b) <= n ? 'rev' : 'run'; };
const chStT = (b, f) => { const s = chSt(b); return s === 'due' ? f('¡Sacar ya!') : s === 'rev' ? f('Revisar ya') : ''; };
const chRange = b => { const a = chWhen(chFast(b)), z = chWhen(chSlow(b)); return a === z ? a : tr('entre') + ' ' + a + ' ' + tr('y') + ' ' + z; };
const chPct = b => Math.max(0, Math.min(100, b.refPct + (Date.now() - b.refAt) / CH_H * b.rate));
const chHm = t => new Date(t).toLocaleTimeString(LOC(), { hour: 'numeric', minute: '2-digit', hour12: true }).replace(/\s?([ap])\.?\s?m\.?/i, (_, x) => ' ' + x.toLowerCase() + 'm');
const chDay = t => { const a = new Date(t), b = new Date(); a.setHours(0, 0, 0, 0); b.setHours(0, 0, 0, 0); const d = Math.round((a - b) / 864e5); return d === 0 ? '' : d === 1 ? tr('mañana') : d === -1 ? tr('ayer') : new Date(t).toLocaleDateString(LOC(), { day: 'numeric', month: 'short' }); };
const chWhen = t => (chDay(t) ? chDay(t) + ' ' : '') + chHm(t);
const chDur = ms => { const m = Math.max(0, Math.ceil(ms / 6e4)), h = Math.floor(m / 60); return h ? h + ' h ' + (m % 60) + ' min' : m + ' min'; };
const chNum = v => String(v == null ? '' : v).trim() === '' ? NaN : Number(String(v).replace(',', '.'));
function chNorm(r) { const b = { bay: +r.bay, vin: r.vin || '', model: r.model || '', kwh: +r.kwh, kw: +r.kw, target: +r.target || 83, startPct: +r.start_pct, startAt: chMs(r.start_at), refPct: +r.ref_pct, refAt: chMs(r.ref_at), rate: +r.rate, listId: r.list_id || '', by: r.done_by || '' };
  if (!chRead1(b) && Math.abs(b.rate - chOldRate(b.kwh, b.kw)) < 0.01) b.rate = chSpeed(b).rate; return b; } // empezada con el cálculo viejo
function chRow(b) { return { bay: b.bay, vin: b.vin, model: b.model, kwh: b.kwh, kw: b.kw, target: b.target, start_pct: b.startPct, start_at: iso(b.startAt), ref_pct: b.refPct, ref_at: iso(b.refAt), rate: b.rate, list_id: b.listId || null, done_by: b.by || null, updated_at: iso(Date.now()) }; }
async function chLoad() { CH.last = Date.now();
  try { const r = await api('charges?select=*&order=bay'); const nb = {}; for (const x of r || []) if (x.bay >= 1 && x.bay <= CH_N) nb[x.bay] = chNorm(x); CH.bays = nb; CH.ok = true; }
  catch (e) { CH.ok = e && (e.status === 404 || e.status === 400) ? false : CH.ok; }
  const k = JSON.stringify(Object.values(CH.bays).map(b => [b.bay, b.vin, b.refAt, b.target]));
  if (k !== CH.key) { CH.key = k; if (TAB === 'cars' && curId) render(); else if (TAB === 'rep') rpDraw(); }
  chAlert(); if (TAB === 'charge') chDraw(); }
const CH_RANGES = [['today', 'Hoy'], ['yest', 'Hoy y ayer'], ['week', '7 días'], ['month', '30 días'], ['all', 'Todo']];
const chFrom = r => { const d = new Date(); d.setHours(0, 0, 0, 0); const back = { today: 0, yest: 1, week: 6, month: 29 }[r]; return back == null ? 0 : d.getTime() - back * 864e5; };
async function chHist() { const f = chFrom(CH.range);
  try { CH.hist = await api('charge_history?select=*&order=end_at.desc&limit=2000' + (f ? '&end_at=gte.' + encodeURIComponent(iso(f)) : '')) || []; } catch (e) {} if (TAB === 'charge') chDraw(); }
async function chLearn() { try { CH.learn = await api('charge_history?select=model,start_pct,start_at,end_pct,end_at&end_at=gte.' + encodeURIComponent(CH_REAL0) + '&order=end_at.desc&limit=300') || []; lset('c:chl', CH.learn); } catch (e) {} }
/* aviso: suena y sale el mensaje cuando toca revisar o sacar un carro (solo con la app abierta) */
let chAC = null; const chAcOn = () => { try { chAC = chAC || new (window.AudioContext || window.webkitAudioContext)(); if (chAC.state === 'suspended') chAC.resume(); } catch (e) {} };
document.addEventListener('pointerdown', chAcOn);
function chBell() { if (chAC && chAC.state === 'running') [0, 0.25, 0.5].forEach(d => { const o = chAC.createOscillator(), g = chAC.createGain(), t = chAC.currentTime + d; o.frequency.value = 990; g.gain.value = 0.2; o.connect(g); g.connect(chAC.destination); o.start(t); o.stop(t + 0.16); }); if (navigator.vibrate) navigator.vibrate([150, 80, 150]); }
const chSaid = {};
function chAlert() { const act = Object.values(CH.bays), w = act.filter(b => chSt(b) !== 'run'), n = $('chTab'); n.hidden = !w.length; n.textContent = w.length; n.classList.toggle('due', w.some(b => chSt(b) === 'due'));
  const now = Date.now(), nw = w.filter(b => { const k = [b.bay, b.startAt, b.refAt, chSt(b)].join(); if (chSaid[k] && (chSt(b) !== 'due' || now - chSaid[k] < 6e5)) return false; chSaid[k] = now; return true; });
  if (nw.length) { chBell(); toast('⚡ ' + nw.map(b => tr('Bahía') + ' ' + b.bay + ': ' + chStT(b, tr)).join(' · '), 8000); if (TAB === 'cars' && curId) render(); } }
/* notificaciones con la app cerrada */
const PU = { on: false, busy: false };
const puOk = () => 'serviceWorker' in navigator && 'PushManager' in window && 'Notification' in window;
const puIOS = () => /iPhone|iPad|iPod/.test(navigator.userAgent) || (navigator.platform === 'MacIntel' && navigator.maxTouchPoints > 1);
const puB = u => Uint8Array.from(atob(u.replace(/-/g, '+').replace(/_/g, '/')), c => c.charCodeAt(0));
const puTime = (p, ms) => Promise.race([p, new Promise((_, no) => setTimeout(() => no(new Error('tiempo')), ms))]);
async function puCall(b) { const r = await puTime(fetch(CFG.SUPABASE_URL + '/functions/v1/avisos', { method: 'POST', headers: { 'Content-Type': 'application/json', apikey: CFG.SUPABASE_KEY }, body: JSON.stringify(b) }), 15000); if (!r.ok) { const e = new Error('avisos'); e.status = r.status; throw e; } return r.json(); }
function puDraw() { const b = $('chNt'); b.disabled = PU.busy; b.setAttribute('aria-pressed', PU.on); b.textContent = PU.busy ? tr('Un momento…') : PU.on ? '🔔 ' + tr('Avisos activados en este teléfono') : '🔔 ' + tr('Avisarme en este teléfono'); }
async function puSub(key) { const reg = await puTime(navigator.serviceWorker.ready, 10000), k = puB(key); let s = await reg.pushManager.getSubscription();
  if (s && s.options.applicationServerKey && String(new Uint8Array(s.options.applicationServerKey)) !== String(k)) { await s.unsubscribe(); s = null; }
  return s || reg.pushManager.subscribe({ userVisibleOnly: true, applicationServerKey: k }); }
async function puInit() { if (!puOk()) return; try { const reg = await puTime(navigator.serviceWorker.ready, 10000), s = await reg.pushManager.getSubscription(); PU.on = !!s && Notification.permission === 'granted' && lget('c:push', 0) > 0; puDraw();
  if (lget('c:push', 0) > 0 && Notification.permission === 'granted' && Date.now() - lget('c:push', 0) > 864e5) { const q = await puSub((await puCall({ op: 'key' })).key); await puCall({ op: 'on', sub: q.toJSON(), lang, name: ME || '' }); lset('c:push', Date.now()); PU.on = true; puDraw(); } } catch (e) {} } // una vez al día confirma el registro
$('chNt').onclick = async () => { if (PU.busy) return;
  if (!puOk()) { toast(tr(puIOS() ? 'En iPhone: toca Compartir → «Agregar a inicio» y abre la app desde ese ícono.' : 'Este navegador no permite notificaciones.'), 8000); return; }
  const off = PU.on, perm = off ? null : Notification.requestPermission(); PU.busy = true; puDraw(); // el permiso se pide con el toque, antes de esperar nada
  try {
    if (off) { const s = await (await puTime(navigator.serviceWorker.ready, 10000)).pushManager.getSubscription(); if (s) { await puCall({ op: 'off', endpoint: s.endpoint }).catch(() => {}); await s.unsubscribe(); } lset('c:push', 0); PU.on = false; toast(tr('Avisos apagados en este teléfono')); }
    else if (await perm !== 'granted') toast(tr('El permiso está bloqueado. Actívalo en Ajustes → Notificaciones → Salida VIN.'), 8000);
    else { const s = await puSub((await puCall({ op: 'key' })).key), r = await puCall({ op: 'on', sub: s.toJSON(), lang, name: ME || '', test: true });
      if (r.ok) { lset('c:push', Date.now()); PU.on = true; toast('✓ ' + tr('Listo. Te llega un aviso de prueba.'), 5000); } else toast(tr('No se pudo mandar el aviso de prueba. Intenta otra vez.'), 6000); }
  } catch (e) { toast(tr(e && (e.status === 404 || e.status === 401) ? 'Falta activar los avisos en Supabase.' : 'No se pudo cambiar los avisos. Revisa la conexión.'), 6000); }
  finally { PU.busy = false; puDraw(); } };
puDraw(); puInit();
if ('serviceWorker' in navigator) navigator.serviceWorker.addEventListener('message', e => { if (e.data === 'cargas') setTab('charge'); });
function chOpen() { puDraw(); chDraw(); chLoad(); chHist(); chLearn(); }
function chOf(vin) { if (!vin) return null; return Object.values(CH.bays).find(b => b.vin && (b.vin === vin || (b.vin.length < 17 && vin.endsWith(b.vin)))) || null; }
function chgBadge(x) { const b = chOf(x.vin); if (!b) return ''; const s = chSt(b); return '<span class="chbd' + (s === 'due' ? ' due' : s === 'rev' ? ' rev' : '') + '">⚡ ' + esc(tr('Bahía')) + ' ' + b.bay + ' · ' + esc(chStT(b, tr) || tr('Revisar') + ' ' + chHm(chRev(b))) + '</span>'; }
function chDraw() {
  const act = Object.values(CH.bays), now = Date.now(), done = act.filter(b => chSt(b) === 'due'), rev = act.filter(b => chSt(b) === 'rev'), run = act.filter(b => chSt(b) === 'run').sort((a, b) => chRev(a) - chRev(b)), free = CH_N - act.length;
  $('chMsg').hidden = CH.ok !== false; if (CH.ok === false) $('chMsg').textContent = tr(ADMIN ? 'Falta crear las tablas de cargas en Supabase. Corre el SQL de cargas una vez.' : 'Las cargas todavía no están activadas. Avísale al admin.');
  $('chSum').textContent = '⚡ ' + free + ' ' + tr('libres') + ' · ' + run.length + ' ' + tr('cargando') + (rev.length ? ' · ' + rev.length + ' ' + tr('por revisar') : '') + (done.length ? ' · ' + done.length + ' ' + tr('para sacar') : '');
  $('chNext').textContent = (done.length ? tr('¡Sacar ya!') + ' ' + tr('Bahía') + ' ' + done.map(b => b.bay).join(', ') + '. ' : '') + (rev.length ? tr('Revisar ya') + ': ' + tr('Bahía') + ' ' + rev.map(b => b.bay).join(', ') + '. ' : '') + (run[0] ? tr('Próxima revisión: bahía') + ' ' + run[0].bay + ', ' + chWhen(chRev(run[0])) + '.' : (act.length ? '' : tr('Las 10 bahías están libres.')));
  document.querySelectorAll('[data-chv]').forEach(b => b.setAttribute('aria-pressed', b.dataset.chv === CH.view));
  $('chG').hidden = CH.view !== 'grid'; $('chL').hidden = CH.view !== 'list';
  const car = b => esc(['…' + b.vin.slice(-5), b.model].filter(x => x && x !== '…').join(' · '));
  if (CH.view === 'grid') $('chG').innerHTML = Array.from({ length: CH_N }, (_, i) => { const n = i + 1, b = CH.bays[n];
    if (!b) return '<button type="button" class="chb free" data-chb="' + n + '"><span class="t1"><span>' + esc(tr('Bahía')) + ' ' + n + '</span></span><span class="t2">' + esc(tr('Libre')) + '</span><span class="t3">+ ' + esc(tr('Toca para cargar')) + '</span></button>';
    const s = chSt(b), d = s === 'due', p = chPct(b);
    return '<button type="button" class="chb ' + s + '" data-chb="' + n + '">' + (d ? '' : '<span class="lv" style="height:' + Math.round(Math.min(p, b.target) / b.target * 100) + '%"></span>') + '<span class="t1"><span>' + esc(tr('Bahía')) + ' ' + n + '</span><span>~' + Math.floor(p) + '%</span></span><span class="t2">' + esc(chStT(b, tr) || chHm(chRev(b))) + '</span><span class="t3">' + (s === 'run' ? esc(tr('Revisar')) + ' · ' : '') + car(b) + '</span></button>'; }).join('');
  else { const rows = done.sort((a, b) => chEta(a) - chEta(b)).concat(rev.sort((a, b) => chEta(a) - chEta(b)), run), fr = Array.from({ length: CH_N }, (_, i) => i + 1).filter(n => !CH.bays[n]);
    $('chL').innerHTML = (rows.length ? '<ul>' + rows.map(b => { const s = chSt(b), p = chPct(b);
      return '<li><button type="button" class="chr ' + s + '" data-chb="' + b.bay + '"><span class="nb">' + b.bay + '</span><span class="mid"><span class="v">' + esc('…' + b.vin.slice(-5)) + ' <small>' + esc(b.model) + '</small></span><span class="bar"><i style="width:' + Math.round(Math.min(p, b.target) / b.target * 100) + '%"></i></span><span class="s">' + '~' + Math.floor(p) + '% ' + esc(tr('de')) + ' ' + b.target + '% · ' + esc(chRange(b)) + '</span></span><span class="rt"><b>' + esc(chStT(b, tr) || chWhen(chRev(b))) + '</b><small>' + esc(s === 'run' ? tr('Revisar') : tr('mira el %')) + '</small></span></button></li>'; }).join('') + '</ul>' : '')
      + (fr.length ? '<div class="chfree"><p>' + esc(tr('Libres')) + ': ' + fr.length + '</p><div>' + fr.map(n => '<button type="button" data-chb="' + n + '" aria-label="' + esc(tr('Bahía')) + ' ' + n + '">' + n + '</button>').join('') + '</div><span class="fsh2">' + esc(tr('Toca una para empezar una carga.')) + '</span></div>' : ''); }
  document.querySelectorAll('[data-chs]').forEach(b => b.setAttribute('aria-pressed', b.dataset.chs === CH.sec));
  $('chBays').hidden = CH.sec !== 'bays'; $('chHv').hidden = CH.sec !== 'hist'; $('chHn').textContent = CH.hist.length || '';
  if (CH.sec === 'hist') chHDraw();
}
const chEp = h => h.end_pct == null ? '?' : +h.end_pct;
const chHRows = () => { const q = CH.q.toUpperCase(); return (CH.hist || []).filter(h => !q || String(h.vin || '').toUpperCase().includes(q)); };
const chDayKey = t => { const d = new Date(t); d.setHours(0, 0, 0, 0); return d.getTime(); };
function chDayName(k) { const t = new Date(); t.setHours(0, 0, 0, 0); const n = Math.round((t.getTime() - k) / 864e5), ds = new Date(k).toLocaleDateString(LOC(), { day: 'numeric', month: 'short' });
  return (n === 0 ? tr('Hoy') + ' · ' : n === 1 ? tr('Ayer') + ' · ' : new Date(k).toLocaleDateString(LOC(), { weekday: 'short' }) + ' ') + ds; }
function chHDraw() { const rows = chHRows();
  $('chHr').innerHTML = CH_RANGES.map(([k, l]) => '<button type="button" data-chr="' + k + '" aria-pressed="' + (CH.range === k) + '">' + esc(tr(l)) + '</button>').join('');
  const g = new Map(); for (const h of rows) { const k = chDayKey(chMs(h.end_at)); if (!g.has(k)) g.set(k, []); g.get(k).push(h); }
  $('chHl').innerHTML = rows.length ? [...g].map(([k, r]) => '<div><p class="chhd"><span>' + esc(chDayName(k)) + '</span><span>' + r.length + ' ' + esc(tr(r.length === 1 ? 'carga' : 'cargas')) + '</span></p>'
    + r.map(h => '<button type="button" class="chhi" data-chh="' + h.id + '"><span class="nb">' + esc(h.bay) + '</span><span class="md"><b>' + esc(h.vin ? '…' + String(h.vin).slice(-5) : '—') + ' <small style="font-size:12px;font-weight:700">' + esc(h.model || '') + '</small></b><small>' + esc(chHm(chMs(h.start_at))) + ' → ' + esc(chHm(chMs(h.end_at))) + ' · ' + chDur(chMs(h.end_at) - chMs(h.start_at)) + '</small></span><span class="rt"><b>' + (+h.start_pct) + '→' + chEp(h) + '%</b><small>' + esc(h.done_by || '') + '</small></span></button>').join('') + '</div>').join('')
    : '<p class="chhe">' + esc(tr(CH.q ? 'No hay cargas con ese VIN en estas fechas.' : 'Cuando liberes una bahía, la carga queda aquí.')) + '</p>';
  $('chHx').textContent = '📗 Excel · ' + rows.length + ' ' + tr(rows.length === 1 ? 'carga' : 'cargas'); $('chHx').disabled = !rows.length; }
$('vCharge').addEventListener('click', e => { const s = e.target.closest('[data-chs]'); if (s) { CH.sec = s.dataset.chs; chDraw(); if (CH.sec === 'hist') chHist(); return; }
  const r = e.target.closest('[data-chr]'); if (r) { CH.range = r.dataset.chr; chHDraw(); chHist(); return; }
  const h = e.target.closest('[data-chh]'); if (h) chHOpen(+h.dataset.chh); });
$('chHq').addEventListener('input', () => { CH.q = $('chHq').value.trim().replace(/[^A-Za-z0-9]/g, ''); chHDraw(); });
function chHOpen(id) { const h = CH.hist.find(x => x.id === id); if (!h) return; CH.hid = id;
  $('chHDT').textContent = (h.vin ? '…' + String(h.vin).slice(-5) + ' · ' : '') + tr('Bahía') + ' ' + h.bay;
  const r = [['VIN', h.vin || '—'], [tr('Modelo'), h.model || '—'], [tr('Carga'), (+h.start_pct) + '% → ' + chEp(h) + '%'], [tr('Horario'), chDayName(chDayKey(chMs(h.end_at))) + ', ' + chHm(chMs(h.start_at)) + ' → ' + chHm(chMs(h.end_at))], [tr('Duración'), chDur(chMs(h.end_at) - chMs(h.start_at))], [tr('Por'), h.done_by || '—']];
  $('chHDi').innerHTML = r.map(([k, v]) => '<dt>' + esc(k) + '</dt><dd>' + esc(v) + '</dd>').join('');
  $('chHDi').hidden = false; $('chHDe').hidden = true; $('chHDc').hidden = true; $('chHDa').hidden = !ADMIN; $('chHDl').hidden = ADMIN; open_('chHD'); }
$('chHDX').onclick = () => close_('chHD');
$('chHE').onclick = () => { const h = CH.hist.find(x => x.id === CH.hid); if (!h) return; $('chHeV').value = h.vin || ''; $('chHeB').value = h.bay; $('chHeM').value = h.model || ''; $('chHeA').value = +h.start_pct; $('chHeZ').value = h.end_pct == null ? '' : +h.end_pct; $('chHDi').hidden = true; $('chHDa').hidden = true; $('chHDe').hidden = false; };
$('chHeN').onclick = () => chHOpen(CH.hid);
$('chHB').onclick = () => { $('chHDa').hidden = true; $('chHDc').hidden = false; };
$('chHcN').onclick = () => { $('chHDc').hidden = true; $('chHDa').hidden = false; };
async function chHAdmin(op, data) { try { const r = await adminDo('admin_charge_hist', { p_op: op, p_id: CH.hid, p_data: data || {} }); return r === 'ok'; }
  catch (e) { if (!e.pin) toast(tr(e && e.status === 404 ? 'Falta correr en Supabase el SQL del historial de cargas.' : 'No se pudo guardar. Revisa la conexión.'), 6000); return false; } }
$('chHeY').onclick = async () => { const b = chNum($('chHeB').value), s = chNum($('chHeA').value), z = chNum($('chHeZ').value);
  if (!(b >= 1 && b <= CH_N) || !(s >= 0 && s <= 100) || !(z >= 0 && z <= 100)) { toast(tr('Revisa la bahía y los %.')); return; }
  const d = { vin: $('chHeV').value.trim().toUpperCase(), model: $('chHeM').value.trim(), bay: b, start_pct: s, end_pct: z };
  if (await chHAdmin('update', d)) { const h = CH.hist.find(x => x.id === CH.hid); Object.assign(h, d); chHOpen(CH.hid); chHDraw(); toast('✓ ' + tr('Carga corregida')); } };
$('chHcY').onclick = async () => { if (await chHAdmin('delete')) { CH.hist = CH.hist.filter(x => x.id !== CH.hid); close_('chHD'); chDraw(); toast('🗑 ' + tr('Borrada del historial')); } };
$('chHx').onclick = async () => { const rows = chHRows(); if (!rows.length) return; toast(tr('Preparando Excel…'));
  let X; try { X = await loadXJ(); } catch (e) { toast(tr('No se pudo cargar el lector de Excel; revisa la conexión')); return; }
  const wb = new X.Workbook(), ws = wb.addWorksheet(tr('Cargas'));
  const H = [tr('Fecha'), 'VIN', tr('Modelo'), tr('Bahía'), tr('% inicial'), tr('% final'), tr('Empezó'), tr('Terminó'), tr('Duración'), tr('Por')];
  ws.columns = [14, 20, 22, 8, 10, 10, 11, 11, 12, 14].map(w => ({ width: w }));
  ws.addRow([tr('Historial de cargas') + ' · ' + tr(CH_RANGES.find(r => r[0] === CH.range)[1]) + (CH.q ? ' · VIN ' + CH.q : '')]).font = { bold: true, size: 14 };
  const hr = ws.addRow(H); hr.font = { bold: true, color: { argb: 'FFFFFFFF' } }; hr.eachCell(c => { c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F2A44' } }; });
  for (const h of rows) { const a0 = chMs(h.start_at), z0 = chMs(h.end_at); ws.addRow([new Date(z0).toLocaleDateString(LOC()), h.vin || '', h.model || '', +h.bay, +h.start_pct, h.end_pct == null ? '?' : +h.end_pct, chHm(a0), chHm(z0), chDur(z0 - a0), h.done_by || '']); }
  ws.views = [{ state: 'frozen', ySplit: 2 }]; ws.autoFilter = { from: { row: 2, column: 1 }, to: { row: 2, column: H.length } };
  const buf = await wb.xlsx.writeBuffer(); rpShare(tr('Cargas') + '_' + new Date().toLocaleDateString('en-CA') + '.xlsx', new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'); };
document.querySelector('.chv').addEventListener('click', e => { const b = e.target.closest('[data-chv]'); if (!b) return; CH.view = b.dataset.chv; lset('c:chv', CH.view); chDraw(); });
$('vCharge').addEventListener('click', e => { const b = e.target.closest('[data-chb]'); if (!b) return; if (CH.ok === false) { toast(tr('Las cargas todavía no están activadas. Avísale al admin.')); return; } const n = +b.dataset.chb; CH.bays[n] ? chDet(n) : chForm(n); });
/* formulario */
$('chM').innerHTML = '<option value="">' + esc(tr('Elige el modelo')) + '</option>' + CH_MODELS.map((m, i) => '<option value="' + i + '">' + esc(m[0]) + ' · ' + m[1] + ' kWh</option>').join('') + '<option value="x">' + esc(tr('Otra batería')) + '</option>';
function chGuess(txt) { txt = String(txt || '').toLowerCase(); let best = -1, bl = 0;
  CH_MODELS.forEach((m, i) => { const fam = m[0].toLowerCase().replace(/ (essential|premium|dynamic|performance|evo|fwd|awd)\b.*$/, '').replace(/ \/.*$/, ''); if (txt.includes(fam) && fam.length > bl) { best = i; bl = fam.length; } });
  return best; }
function chModelCol() { return (COLS().find(c => /model|modelo/i.test(c.key + ' ' + c.label)) || {}).key; }
function chFind() { const v = $('chV').value.trim().toUpperCase().replace(/[^A-Z0-9]/g, ''); CH.car = null; const box = $('chCar');
  if (v.length < 4) { box.hidden = true; return; }
  const m = VEH.filter(x => x.vin.endsWith(v)); box.hidden = false;
  if (m.length === 1) { const x = m[0], mk = chModelCol(), mt = mk ? cval(x, mk) : ''; CH.car = x; box.className = 'chcar ok';
    box.innerHTML = '<b>✓ ' + esc(x.vin) + '</b><br>' + esc([mt, bayOf(x)].filter(Boolean).join(' · '));
    const g = chGuess(mt); if (g >= 0 && $('chM').value === '') { $('chM').value = String(g); } }
  else if (m.length > 1) { box.className = 'chcar no'; box.innerHTML = esc(tr('Hay varios carros con esos dígitos. Escribe uno más.')); }
  else { box.className = 'chcar no'; box.innerHTML = esc(tr('No está en la lista abierta. Puedes seguir igual.')); } }
function chRead() { const p = chNum($('chP').value), t = chNum($('chT').value), m = $('chM').value, kwh = m === 'x' ? chNum($('chKwh').value) : m === '' ? NaN : CH_MODELS[m][1], kw = chNum($('chK').value), w = $('chW').value === 'keep' ? 0 : +$('chW').value || 0, at = Date.now() - w * 6e4;
  if (!(p >= 0 && p < 100)) return { err: tr('Escribe el % actual del carro.') };
  if (!(t > 0 && t <= 100)) return { err: tr('El % final debe estar entre 1 y 100.') };
  if (p >= t) return { err: tr('El carro ya tiene ese % o más.') };
  if (!(kwh > 0)) return { err: tr('Elige el modelo o escribe los kWh de la batería.') };
  if (!(kw > 0)) return { err: tr('Escribe los kW del cargador.') };
  const v = CH.car ? CH.car.vin : $('chV').value.trim().toUpperCase(); const ob = CH.edit && CH.bays[CH.cur]; const sa = $('chW').value === 'keep' && ob ? ob.startAt : at;
  const r = { bay: CH.cur, vin: v, model: m === 'x' ? kwh + ' kWh' : CH_MODELS[m][0], kwh, kw, target: t, startPct: p, startAt: sa, refPct: p, refAt: sa, rate: 0, listId: CH.car ? curId : (ob ? ob.listId : ''), by: ob ? ob.by : ME }; r.rate = chSpeed(r).rate;
  if (ob && chRead1(ob) && ob.startAt === r.startAt && ob.startPct === p && ob.kwh === kwh && ob.kw === kw) Object.assign(r, { refPct: ob.refPct, refAt: ob.refAt, rate: ob.rate }); // editar otra cosa no borra el % ya leído
  return r; }
function chSync() { $('chKwW').hidden = $('chM').value !== 'x'; const r = chRead();
  $('chOut').innerHTML = r.err ? esc(tr('Completa los datos para ver la hora de término.')) : '<b>' + esc(tr('Revisar')) + ' ' + esc(chWhen(chRev(r))) + '</b><br><small>' + esc(tr('Llega a')) + ' ' + r.target + '% ' + esc(chRange(r)) + (chSpeed(r).known ? '' : '<br>' + esc(tr('Modelo sin medir todavía: la hora es menos segura.'))) + '</small>'; }
function chForm(n, edit) { CH.cur = n; CH.car = null; CH.edit = !!edit; const ob = edit && CH.bays[n];
  $('chFT').textContent = tr(edit ? 'Editar' : 'Nueva carga') + ' · ' + tr('Bahía') + ' ' + n; $('chY').textContent = tr(edit ? 'Guardar cambios' : 'Empezar carga');
  $('chW').querySelector('[value=keep]').hidden = !edit;
  if (ob) { const mi = CH_MODELS.findIndex(m => m[0] === ob.model); $('chV').value = ob.vin; $('chP').value = ob.startPct; $('chT').value = ob.target; $('chM').value = mi >= 0 ? String(mi) : 'x'; $('chKwh').value = mi >= 0 ? '' : ob.kwh; $('chK').value = ob.kw; $('chW').value = 'keep'; }
  else { $('chV').value = ''; $('chP').value = ''; $('chT').value = '83'; $('chM').value = ''; $('chKwh').value = ''; $('chK').value = lget('c:chkw', 7); $('chW').value = '0'; }
  $('chCar').hidden = true; $('chErr').hidden = true; if (ob) chFind(); chSync(); open_('chF'); if (!ob) setTimeout(() => $('chV').focus(), 80); }
['chV', 'chP', 'chT', 'chM', 'chKwh', 'chK', 'chW'].forEach(id => $(id).addEventListener('input', () => { if (id === 'chV') chFind(); $('chErr').hidden = true; chSync(); }));
$('chM').addEventListener('change', chSync); $('chW').addEventListener('change', chSync);
$('chFX').onclick = () => close_('chF');
$('chY').onclick = async () => { const r = chRead(); if (r.err) { $('chErr').textContent = r.err; $('chErr').hidden = false; return; }
  if (!r.vin) { $('chErr').textContent = tr('Escribe los últimos dígitos del VIN.'); $('chErr').hidden = false; return; }
  const b = $('chY'); b.disabled = true;
  try { await api('charges?on_conflict=bay', { method: 'POST', prefer: 'resolution=merge-duplicates,return=minimal', body: chRow(r) }); lset('c:chkw', r.kw); CH.bays[r.bay] = r; close_('chF'); if (CH.edit) close_('chD'); chDraw(); render(); toast((CH.edit ? '✏️ ' + tr('Bahía') + ' ' + r.bay + ' ' + tr('corregida') : '⚡ ' + tr('Bahía') + ' ' + r.bay) + ' · …' + r.vin.slice(-5)); }
  catch (e) { $('chErr').textContent = tr(e && (e.status === 404 || e.status === 400) ? 'Falta crear las tablas de cargas en Supabase.' : 'No se pudo guardar. Revisa la conexión.'); $('chErr').hidden = false; }
  finally { b.disabled = false; } };
/* detalle */
function chInfo() { const b = CH.bays[CH.cur]; if (!b) { close_('chD'); return; } $('chDBig').textContent = chStT(b, tr) || tr('Revisar') + ' ' + chWhen(chRev(b));
  $('chDInfo').textContent = ['~' + Math.floor(chPct(b)) + '% ' + tr('calculado'), b.refPct >= b.target ? '' : tr('Llega a') + ' ' + b.target + '% ' + chRange(b), chRead1(b) ? tr('Leído en el carro') + ': ' + b.refPct + '% · ' + chWhen(b.refAt) : '', (b.vin ? '…' + b.vin.slice(-5) : '') + ' ' + b.model, tr('Empezó en') + ' ' + b.startPct + '% · ' + chWhen(b.startAt), b.by].filter(Boolean).join(' · '); }
function chDet(n) { CH.cur = n; $('chDT').textContent = tr('Bahía') + ' ' + n; $('chU').value = ''; $('chUOut').hidden = true; chPanel(''); chInfo(); open_('chD'); }
function chPanel(p) { $('chAsk').hidden = p !== 'ask'; $('chMv').hidden = p !== 'move'; $('chDel').hidden = p !== 'del'; const v = !p; $('chAct').hidden = !v; $('chEnd').hidden = !v; $('chDelB').hidden = !v; $('chU').closest('label').hidden = !v; $('chUY').hidden = !v; if (!v) $('chUOut').hidden = true; }
const chFix = (b, p, now) => { const d = p - b.startPct, t = Math.max(0, now - b.startAt) / CH_H, r0 = chSpeed(b).rate; return Object.assign({}, b, { refPct: p, refAt: now, rate: Math.max(r0 * 0.4, (d + r0 * 0.5) / (t + 0.5)) }); }; // mezcla lo medido en este carro con lo normal; mientras más tiempo lleva, más pesa este carro
$('chU').addEventListener('input', () => { const b = CH.bays[CH.cur], p = chNum($('chU').value), ok = b && p >= b.startPct && p <= 100; $('chUOut').hidden = !ok; if (!ok) return;
  const f = chFix(b, p, Date.now()); $('chUOut').innerHTML = p >= b.target ? esc(tr('Ya llegó al') + ' ' + b.target + '%.') : '<b>' + esc(tr('Llega a')) + ' ' + b.target + '% ' + esc(chRange(f)) + '</b><br><small>' + esc(tr('Revisar')) + ' ' + esc(chWhen(chRev(f))) + '</small>'; });
$('chUY').onclick = async () => { const b = CH.bays[CH.cur], p = chNum($('chU').value); if (!b || !(p >= b.startPct && p <= 100)) { toast(tr('Escribe un % entre el inicial y 100.')); return; }
  const o = chFix(b, p, Date.now()); try { await api('charges?bay=eq.' + b.bay, { method: 'PATCH', prefer: 'return=minimal', body: chRow(o) }); CH.bays[b.bay] = o; chInfo(); chAlert(); chDraw(); render(); $('chU').value = ''; $('chUOut').hidden = true; toast('✓ ' + p + '%'); } catch (e) { toast(tr('No se pudo guardar. Revisa la conexión.')); } };
const chStageOf = S => S.find(s => /charg|carga|batter|bater/i.test(s.id + ' ' + s.label));
const chStage = () => chStageOf(STAGES());
async function chRelease(mark, idk) { const b = CH.bays[CH.cur]; if (!b) return; const now = Date.now(), z = chNum($('chZ').value);
  if (!idk && !(z >= b.startPct && z <= 100)) { $('chZE').textContent = tr('Escribe el % que marca el carro') + ' (' + b.startPct + '–100).'; $('chZE').hidden = false; $('chZ').focus(); return; }
  try { await api('charge_history', { method: 'POST', prefer: 'return=minimal', body: { bay: b.bay, vin: b.vin, model: chKey(b), start_pct: b.startPct, start_at: iso(b.startAt), end_pct: idk ? null : z, end_at: iso(now), list_id: b.listId || null, done_by: ME || null } });
    await api('charges?bay=eq.' + b.bay, { method: 'DELETE', prefer: 'return=minimal' }); }
  catch (e) { toast(tr('No se pudo guardar. Revisa la conexión.')); return; }
  delete CH.bays[b.bay]; close_('chD');
  if (mark) { const x = VEH.find(v => v.vin === b.vin || (b.vin.length < 17 && v.vin.endsWith(b.vin))), s = chStage(); if (x && s && !done(x.vin, s.id)) { setMark(x.vin, s.id, true); toast('✓ …' + x.vin.slice(-5) + ' · ' + tr(s.label)); } }
  else toast(tr('Bahía liberada'));
  chAlert(); chDraw(); render(); chHist(); chLearn(); }
$('chEnd').onclick = () => { const b = CH.bays[CH.cur]; if (!b) return; const x = VEH.find(v => v.vin === b.vin || (b.vin.length < 17 && v.vin.endsWith(b.vin))), s = chStage(), q = !!(x && s && !done(x.vin, s.id));
  CH.askMk = q; $('chZ').value = chRead1(b) && Date.now() - b.refAt < 5 * 6e4 ? b.refPct : ''; $('chZE').hidden = true; $('chAskT').hidden = !q; $('chAskN').textContent = tr(q ? 'Solo liberar' : 'Cancelar');
  if (q) $('chAskT').textContent = tr('¿Marcar') + ' «' + tr(s.label) + '» ' + tr('en') + ' …' + x.vin.slice(-5) + '?'; $('chAskY').textContent = '✓ ' + tr(q ? 'Sí, marcar' : 'Liberar bahía'); chPanel('ask'); setTimeout(() => $('chZ').focus(), 80); };
$('chAskY').onclick = () => chRelease(CH.askMk); $('chAskN').onclick = () => CH.askMk ? chRelease(false) : chPanel('');
$('chZN').onclick = () => chRelease(false, true);
$('chDX').onclick = () => close_('chD');
if (window.visualViewport) { const vv = window.visualViewport, fit = () => { const s = document.documentElement.style; s.setProperty('--vvh', vv.height + 'px'); s.setProperty('--vvt', vv.offsetTop + 'px'); }; vv.addEventListener('resize', fit); vv.addEventListener('scroll', fit); fit(); }
$('chEd').onclick = () => { close_('chD'); chForm(CH.cur, true); };
$('chMvB').onclick = () => { $('chMvG').innerHTML = Array.from({ length: CH_N }, (_, i) => { const n = i + 1, me = n === CH.cur, off = !!CH.bays[n]; return '<button type="button" data-chmv="' + n + '"' + (me ? ' class="me"' : '') + (off ? ' disabled' : '') + ' aria-label="' + esc(tr('Bahía')) + ' ' + n + '">' + n + '</button>'; }).join(''); chPanel('move'); };
$('chMvN').onclick = () => chPanel(''); $('chDelN2').onclick = () => chPanel('');
$('chMvG').addEventListener('click', async e => { const t = e.target.closest('[data-chmv]'); if (!t || t.disabled) return; const n = +t.dataset.chmv, b = CH.bays[CH.cur]; if (!b || CH.bays[n]) return;
  const nb = Object.assign({}, b, { bay: n });
  try { await api('charges?on_conflict=bay', { method: 'POST', prefer: 'resolution=merge-duplicates,return=minimal', body: chRow(nb) }); await api('charges?bay=eq.' + b.bay, { method: 'DELETE', prefer: 'return=minimal' }); }
  catch (err) { toast(tr('No se pudo guardar. Revisa la conexión.')); return; }
  delete CH.bays[b.bay]; CH.bays[n] = nb; close_('chD'); chDraw(); render(); toast('↔ ' + tr('Bahía') + ' ' + b.bay + ' → ' + tr('Bahía') + ' ' + n); });
$('chDelB').onclick = () => { const b = CH.bays[CH.cur]; if (!b) return; $('chDelT').textContent = tr('¿Borrar la carga de') + ' …' + b.vin.slice(-5) + '?'; $('chDelN').textContent = tr('La bahía queda libre y esta carga NO se guarda en el historial.'); chPanel('del'); };
$('chDelY').onclick = async () => { const b = CH.bays[CH.cur]; if (!b) return; try { await api('charges?bay=eq.' + b.bay, { method: 'DELETE', prefer: 'return=minimal' }); } catch (e) { toast(tr('No se pudo guardar. Revisa la conexión.')); return; }
  delete CH.bays[b.bay]; close_('chD'); chDraw(); render(); toast('🗑 ' + tr('Bahía') + ' ' + b.bay + ' ' + tr('libre · no se guardó en el historial')); };
setInterval(() => { if (document.hidden) return; if (TAB === 'charge' || Date.now() - CH.last > 20000) chLoad(); else { chAlert(); } if ($('chD').classList.contains('on')) chInfo(); }, 8000);
chLearn().then(chLoad);
/* ===== Barra de abajo: Carros · Cargas · Mapa · Reporte ===== */
function setTab(t) {
  if (t === 'map') { $('mapBtn').click(); document.querySelectorAll('#tabs [data-tab]').forEach(b => b.setAttribute('aria-pressed', b.dataset.tab === 'map')); return; }
  if (t === 'rep' && !ADMIN) t = 'cars';
  TAB = t; document.body.dataset.tab = t; document.querySelectorAll('#tabs [data-tab]').forEach(b => b.setAttribute('aria-pressed', b.dataset.tab === t));
  window.scrollTo(0, 0);
  if (t === 'charge' && typeof chOpen === 'function') chOpen();
  if (t === 'rep' && typeof rpOpen === 'function') rpOpen();
}
$('tabs').addEventListener('click', e => { const b = e.target.closest('[data-tab]'); if (b) setTab(b.dataset.tab); });
if (new URLSearchParams(location.search).get('ir') === 'cargas') { history.replaceState(null, '', location.pathname); setTimeout(() => setTab('charge'), 0); } // viene de tocar un aviso
function openMap(code) { const f = $('yframe'); f.src = '../ubicacion-yarda/' + (code ? '#/c/' + code : ''); $('ymap').hidden = false; document.documentElement.style.overflow = 'hidden'; }
document.body.addEventListener('click', e => {
  const b = e.target.closest('button'); if (!b) return; const d = b.dataset;
  if (d.nx && d.v) { setMark(d.v, d.nx, true); toast('✓ ' + d.v.slice(-4) + ' · ' + stageLabel(d.nx)); }
  else if (d.tg && d.v) { const on = !done(d.v, d.tg); setMark(d.v, d.tg, on); toast((on ? '✓ ' : '↺ ') + d.v.slice(-4) + ' · ' + (d.tg === READY ? tr('Listo para salir') : stageLabel(d.tg)) + (on ? '' : ' · ' + tr('desmarcada'))); }
  else if (d.cf && d.v) { const c = COLS().find(q => q.key === d.cf), val = cval(VEH.find(q => q.vin === d.v) || {}, d.cf) === d.cv ? '' : d.cv; fSet(d.v, d.cf, val); toast((val ? '✓ ' : '↺ ') + d.v.slice(-4) + ' · ' + (c ? tr(c.label) : '') + (val ? ': ' + val : '')); }
  else if (d.cft && d.v) { const c = COLS().find(q => q.key === d.cft), cur = cval(VEH.find(q => q.vin === d.v) || {}, d.cft), val = prompt((c ? tr(c.label) : '') + ' · ' + d.v.slice(-5), cur); if (val !== null) { fSet(d.v, d.cft, val.trim().slice(0, 80)); toast('✓ ' + d.v.slice(-4)); } }
  else if (d.go) openMap(d.go);
  else if (d.addvin !== undefined) addVinFlow(d.addvin);
  else if (d.edv) addVinFlow('', d.edv);
});
$('sdNA').onclick = () => { if (!det) return; const { v, s } = det, now = Date.now();
  MARKS[v] = MARKS[v] || {}; MARKS[v][s] = Object.assign({}, MARKS[v][s] || {}, { t: now, by: ME, note: NA });
  queue(v, s, { done_at: iso(now), done_by: ME || null, note: NA }); close_('sd'); toast(v.slice(-4) + ' · ' + stageLabel(s) + ' · ' + tr('No aplica')); };

/* ======================= lista desde una foto (lee los VIN en el celular) ======================= */
const VT = { A: 1, B: 2, C: 3, D: 4, E: 5, F: 6, G: 7, H: 8, J: 1, K: 2, L: 3, M: 4, N: 5, P: 7, R: 9, S: 2, T: 3, U: 4, V: 5, W: 6, X: 7, Y: 8, Z: 9 }, VW = [8, 7, 6, 5, 4, 3, 2, 10, 0, 9, 8, 7, 6, 5, 4, 3, 2];
function vinOk(v) { if (!VIN_RE.test(v)) return false; let s = 0; for (let i = 0; i < 17; i++) { const c = v[i]; s += (/\d/.test(c) ? +c : VT[c]) * VW[i]; } const r = s % 11; return v[8] === (r === 10 ? 'X' : String(r)); }
const LOOK = { '0': 'DU', D: '0', U: '0', '8': 'B', B: '8', '5': 'S', S: '5', '2': 'Z', Z: '2', '1': '7T', '7': '1T', T: '17', '6': 'G', G: '6', '4': 'A', A: '4' };
function fixVin(v) { // arregla una letra mal leída usando el dígito de control
  if (vinOk(v)) return { v, st: 'ok' };
  const found = [];
  for (let i = 0; i < 17; i++) for (const c of (LOOK[v[i]] || '')) { const t = v.slice(0, i) + c + v.slice(i + 1); if (vinOk(t)) found.push(t); }
  return found.length === 1 ? { v: found[0], st: 'fix', was: v } : { v, st: 'check' };
}
const BAY_LOOSE = /(?:^|[^A-Z0-9])([A-G£€6])\s?([0-9OQDIE]{2})\s?-\s?([0-9OQDIE]{1,3})\s?-\s?([0-9OQDIE]{1,3})(?![0-9])/;
function bayLoose(raw) { // el lector a veces cambia 0→O/Q y E→£
  const m = raw.match(BAY_LOOSE); if (!m) return '';
  const n = t => t.replace(/[OQD]/g, '0').replace(/I/g, '1').replace(/E/g, '8'), p = t => String(parseInt(n(t), 10)).padStart(2, '0'); // 0→O/Q/D, 1→I, 8→E (A0E → A08)
  return m[1].replace(/[£€]/, 'E').replace('6', 'G') + n(m[2]) + '-' + p(m[3]) + '-' + p(m[4]); // 6→G (603 → G03); G06-013-001 → G06-13-01
}
const TAILD = { A: '4', S: '5', T: '7', L: '1', B: '8', Z: '2', G: '6', D: '0', U: '0', J: '1', Y: '7' };
const digitTail = v => v.split('').map((c, i) => (i === 8 || i >= 11) && TAILD[c] ? TAILD[c] : c).join(''); // dígito de control y los últimos 6 siempre son números
function vinGuess(c, pre) { // prueba lecturas posibles de un VIN mal leído y se queda con la que menos cambios necesita
  const vars = []; // [texto de 17, costo]
  const delCost = (s, i) => s[i] === 'A' && (s[i - 1] === '4' || s[i + 1] === '4') ? 0.2 : 1; // el lector suele ver "4" como "A4"
  if (c.length === 17) vars.push([c, 0]);
  else if (c.length === 18) for (let i = 0; i < 18; i++) vars.push([c.slice(0, i) + c.slice(i + 1), delCost(c, i)]);
  else if (c.length === 19) for (let i = 0; i < 19; i++) for (let j = i + 1; j < 19; j++) { const s1 = c.slice(0, j) + c.slice(j + 1); vars.push([s1.slice(0, i) + s1.slice(i + 1), delCost(c, j) + delCost(s1, i)]); }
  const good = new Map(), add = (v, sc) => { if (vinOk(v) && !(good.get(v) <= sc)) good.set(v, sc); };
  const alts = (ch, i) => (LOOK[ch] || '').split('').filter(x => (i === 8 || i >= 11) ? /\d/.test(x) : true);
  for (const [v0, c0] of vars) {
    const v = digitTail(v0), bases = [[v, c0 + (pre.size && !pre.has(v.slice(0, 8)) ? 1 : 0)]];
    for (const p of pre) { let d = 0; for (let i = 0; i < 8 && d < 3; i++) if (p[i] !== v[i]) d += p[i] === '4' && v[i] === 'A' ? 0.1 : 0.5; if (d && d < 1.6) bases.push([p + v.slice(8), c0 + d]); }
    for (const [b0, cb0] of bases) {
      const ap = []; for (let i = 0; i < 17; i++) if (b0[i] === 'A') ap.push(i);
      for (let m = 0; m < (1 << Math.min(ap.length, 6)); m++) { // cada "A" puede ser un "4"
        let b = b0, cb = cb0; ap.forEach((i, k) => { if (m & (1 << k)) { b = b.slice(0, i) + '4' + b.slice(i + 1); cb += 0.3; } });
        add(b, cb);
        for (let i = 0; i < 17; i++) for (const x of alts(b[i], i)) add(b.slice(0, i) + x + b.slice(i + 1), cb + 1);
      }
    }
  }
  if (!good.size) return { v: digitTail(c.length === 17 ? c : c.slice(0, 17)), st: 'check' };
  const best = Math.min(...good.values()), top = [...good].filter(([, sc]) => sc < best + 0.05).map(([v]) => v);
  return top.length === 1 ? { v: top[0], st: top[0] === c ? 'ok' : best <= 1.3 ? 'fix' : 'check', was: c, k: best } : { v: digitTail(c.length === 17 ? c : top[0]), st: 'check' };
}
function vinsFromText(txt, known, extras) {
  const rows = [];
  String(txt).toUpperCase().split('\n').forEach((raw, li) => {
    const line = raw.replace(/O/g, '0').replace(/I/g, '1').replace(/Q/g, '0'), bay = bayLoose(raw);
    const toks = line.split(/[^A-Z0-9]+/).filter(Boolean);
    toks.forEach((t, i) => { if ((t.match(/\d/g) || []).length < 5) return; if (t.length >= 16 && t.length <= 19) rows.push({ c: t, bay, ex: extras && extras[li] }); else if (i + 1 < toks.length && t.length + toks[i + 1].length === 17) rows.push({ c: t + toks[i + 1], bay, ex: extras && extras[li] }); });
  });
  const pre = new Set((known || []).map(v => v.slice(0, 8))); // inicios de VIN conocidos (de la lista y de los que se leyeron bien)
  rows.forEach(r => { const v = digitTail(r.c); if (v.length === 17 && vinOk(v)) pre.add(v.slice(0, 8)); });
  const cnt = {}; rows.forEach(r => { const g = vinGuess(r.c, pre); if (g.st !== 'check') { const k = g.v.slice(0, 8); cnt[k] = (cnt[k] || 0) + 1; } });
  for (const k in cnt) if (cnt[k] >= 2) pre.add(k); // si 2 o más VIN empiezan igual, ese inicio es confiable
  const out = [], seen = new Set();
  for (const r of rows) {
    const g = vinGuess(r.c, pre);
    if ((g.v.match(/[A-Z]/g) || []).length < 2 || (g.v.match(/\d/g) || []).length < 4 || seen.has(g.v)) continue;
    seen.add(g.v); out.push(Object.assign(g, { bay: r.bay, ex: r.ex }));
  }
  return out;
}
const ocrClean = s => String(s || '').replace(/[|_~—–\[\]{}©®"'\x60;]/g, ' ').replace(/\s+/g, ' ').replace(/^[\s.,:-]+|[\s.,:]+$/g, '').trim();
function photoTable(lines, xs, top) { // reparte las palabras en las columnas de la tabla de la foto
  if (!xs || xs.length < 3) return null;
  const colOf = x => { let i = 0; while (i < xs.length && x > xs[i]) i++; return i; };
  const split = ls => ls.map(l => { const cells = []; l.words.forEach(w => { const c = colOf(w.x); cells[c] = (cells[c] ? cells[c] + ' ' : '') + w.t; }); return { cells, y: l.y, y0: l.y0 }; });
  const L = split(lines);
  const isV = s => /[A-Z0-9]{15,19}/i.test(String(s || '').replace(/[^A-Z0-9]/gi, '')) && (String(s).match(/\d/g) || []).length >= 5;
  const cnt = {}; L.forEach(r => r.cells.forEach((s, c) => { if (isV(s)) cnt[c] = (cnt[c] || 0) + 1; }));
  const vc = +Object.keys(cnt).sort((a, b) => cnt[b] - cnt[a])[0]; if (isNaN(vc)) return null;
  const data = L.map((r, i) => ({ cells: r.cells, i })).filter(o => isV(o.cells[vc])); if (data.length < 2) return null;
  const hd = L.slice(Math.max(0, data[0].i - 3), data[0].i).filter(r => r.y >= top - 5);
  const T = { vc, n: xs.length + 1, data, firstTop: L[data[0].i].y0, head: c => ocrClean(hd.map(r => r.cells[c] || '').join(' ')) };
  T.setHead = hl => { const H = split(hl); T.head = c => H.map(r => r.cells[c] || '').join(' ').replace(/[^\p{L}\p{N}#\s-]/gu, ' ').split(/\s+/).filter(w => w.length > 1).join(' ').trim(); };
  return T;
}
function headCanvas(cv, y0, y1) { // encabezados: a veces son letras blancas sobre color; esas franjas se invierten
  const W = cv.width, dk = cv._dk; if (!dk) return null;
  const fr = y => { let n = 0; for (let x = 0; x < W; x++) n += dk[y * W + x]; return n / W; };
  let s = y0; for (let y = y0; y < y1; y++) { const f = fr(y); if (f > 0.45 && f < 0.95) { s = y; break; } }
  const h = Math.round(y1 - s); if (h < 10) return null;
  const c = document.createElement('canvas'); c.width = W; c.height = h; const g = c.getContext('2d'), id = g.createImageData(W, h), p = id.data;
  for (let y = 0; y < h; y++) { const f = fr(s + y), inv = f > 0.45; for (let x = 0; x < W; x++) { const on = f < 0.95 && (dk[(s + y) * W + x] ? !inv : inv), i = (y * W + x) * 4; p[i] = p[i + 1] = p[i + 2] = on ? 0 : 255; p[i + 3] = 255; } }
  g.putImageData(id, 0, 0); return c;
}
const wordParts = x => { // "Location||Carrier" leído junto: se separa por la raya de la tabla
  const t = x.text || '', W = x.bbox.x1 - x.bbox.x0, out = []; let pos = 0;
  t.split(/(\|+)/).forEach(seg => { if (seg && !/^\|+$/.test(seg)) out.push({ t: seg, x: x.bbox.x0 + W * (pos + seg.length / 2) / Math.max(1, t.length) }); pos += seg.length; });
  return out;
};
const ocrLines = data => { const out = []; (data.blocks || []).forEach(b => (b.paragraphs || []).forEach(p => (p.lines || []).forEach(l => out.push({ y: (l.bbox.y0 + l.bbox.y1) / 2, y0: l.bbox.y0, words: (l.words || []).flatMap(wordParts) })))); return out; };
let PH = [], TB = null, tessP = null;
function loadOCR() { if (window.Tesseract) return Promise.resolve(window.Tesseract); if (!tessP) tessP = loadScript('https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js').then(() => window.Tesseract).catch(e => { tessP = null; throw e; }); return tessP; }
async function prepImg(file) { // gris, más grande y con contraste: el lector acierta más
  const img = await new Promise((res, rej) => { const i = new Image(); i.onload = () => res(i); i.onerror = rej; i.src = URL.createObjectURL(file); });
  const k = Math.min(4, 3000 / Math.max(img.naturalWidth, img.naturalHeight)), c = document.createElement('canvas');
  c.width = Math.round(img.naturalWidth * k); c.height = Math.round(img.naturalHeight * k);
  const g = c.getContext('2d'); g.drawImage(img, 0, 0, c.width, c.height); URL.revokeObjectURL(img.src);
  // blanco y negro + quitar las líneas de la tabla (el lector confunde los bordes con letras)
  const W = c.width, H = c.height, id = g.getImageData(0, 0, W, H), p = id.data, gy = new Uint8Array(W * H), hist = new Array(256).fill(0);
  for (let i = 0; i < W * H; i++) { const v = (p[i * 4] * 0.299 + p[i * 4 + 1] * 0.587 + p[i * 4 + 2] * 0.114) | 0; gy[i] = v; hist[v]++; }
  let sum = 0; for (let t = 0; t < 256; t++) sum += t * hist[t];
  let wb = 0, sb = 0, best = -1, th = 128; for (let t = 0; t < 256; t++) { wb += hist[t]; if (!wb) continue; const wf = W * H - wb; if (!wf) break; sb += t * hist[t]; const d = sb / wb - (sum - sb) / wf, v = wb * wf * d * d; if (v > best) { best = v; th = t; } }
  const dk = new Uint8Array(W * H); for (let i = 0; i < W * H; i++) dk[i] = gy[i] < th ? 1 : 0;
  const kill = new Uint8Array(W * H), LH = Math.round(W * 0.04), LV = Math.round(H * 0.12), cx = [];
  for (let x = 0; x < W; x++) { let r = 0, m = 0, top = 0; for (let y = 0; y < H; y++) { if (dk[y * W + x]) { r++; if (r > m) { m = r; top = y - r + 1; } } else r = 0; } if (m >= H * 0.5) { const l = cx[cx.length - 1]; if (l && x - l.b <= 4) { l.b = x; l.top = Math.min(l.top, top); } else cx.push({ a: x, b: x, top }); } }
  c._dk = dk; c.colX = cx.map(l => (l.a + l.b) / 2); c.tableTop = cx.length ? Math.min(...cx.map(l => l.top)) : 0; // líneas de las columnas de la tabla
  for (let y = 0; y < H; y++) for (let x = 0; x < W;) { if (!dk[y * W + x]) { x++; continue; } let e = x; while (e < W && dk[y * W + e]) e++; if (e - x >= LH) for (let i = x; i < e; i++) kill[y * W + i] = 1; x = e; }
  for (let x = 0; x < W; x++) for (let y = 0; y < H;) { if (!dk[y * W + x]) { y++; continue; } let e = y; while (e < H && dk[e * W + x]) e++; if (e - y >= LV) for (let i = y; i < e; i++) kill[i * W + x] = 1; y = e; }
  for (let i = 0; i < W * H; i++) { const v = dk[i] && !kill[i] ? 0 : 255; p[i * 4] = p[i * 4 + 1] = p[i * 4 + 2] = v; p[i * 4 + 3] = 255; }
  g.putImageData(id, 0, 0); return c;
}
function phDraw() {
  const ok = PH.filter(r => r.st !== 'check').length, bad = PH.length - ok;
  $('phSum').innerHTML = '<span class="g"><b>' + ok + '</b> ' + esc(tr('VIN leídos bien')) + '</span><span class="y"><b>' + bad + '</b> ' + esc(tr('para revisar')) + '</span>';
  $('phL').innerHTML = PH.map((r, i) => '<li class="' + (r.st === 'check' ? 'chk' : '') + '"><input data-pv="' + i + '" value="' + esc(r.v) + '" maxlength="17" autocapitalize="characters" spellcheck="false" aria-label="VIN ' + (i + 1) + '">'
    + (r.bay ? '<small>' + esc(r.bay) + '</small>' : '') + (r.st === 'check' ? '<small>' + esc(tr('Revisa este')) + '</small>' : r.st === 'fix' ? '<small>' + esc(tr('Corregido')) + '</small>' : '')
    + '<button data-px="' + i + '" aria-label="' + esc(tr('Quitar')) + '">✕</button></li>').join('') || '<li class="empty">' + esc(tr('No encontré VIN en la foto. Escríbelos o pégalos abajo.')) + '</li>';
  $('phY').textContent = tr('Continuar') + ' · ' + PH.length;
}
function phRead() { PH.forEach((r, i) => { const el = document.querySelector('[data-pv="' + i + '"]'); if (el) { const v = cleanVin(el.value); if (v !== r.v) { const f = fixVin(v); r.v = f.v; r.st = f.st; } } }); }
$('phL').addEventListener('click', e => { const b = e.target.closest('[data-px]'); if (!b) return; phRead(); PH.splice(+b.dataset.px, 1); phDraw(); });
$('phL').addEventListener('change', () => { phRead(); phDraw(); });
$('phT').addEventListener('change', () => { phRead(); const have = new Set(PH.map(r => r.v)); vinsFromText($('phT').value, VEH.map(x => x.vin).concat(PH.map(r => r.v))).forEach(r => { if (!have.has(r.v)) PH.push(r); }); $('phT').value = ''; phDraw(); });
$('photoF').onchange = async e => {
  const f = e.target.files[0]; e.target.value = ''; if (!f) return;
  PH = []; TB = null; $('phS').textContent = tr('Leyendo la foto… puede tardar unos segundos la primera vez.'); phDraw(); $('phL').innerHTML = '<li class="empty">⏳</li>'; open_('ph');
  try {
    const T = await loadOCR(), cv = await prepImg(f), w = await T.createWorker('eng');
    await w.setParameters({ tessedit_pageseg_mode: '6', preserve_interword_spaces: '1' });
    const { data } = await w.recognize(cv, {}, { text: true, blocks: true });
    TB = photoTable(ocrLines(data), cv.colX, cv.tableTop);
    if (TB) { const hc = headCanvas(cv, cv.tableTop, TB.firstTop - 4); if (hc) { try { TB.setHead(ocrLines((await w.recognize(hc, {}, { text: true, blocks: true })).data)); } catch (e) {} } }
    await w.terminate();
    PH = TB ? vinsFromText(TB.data.map(o => o.cells.map(x => x || '').join('  ')).join('\n'), VEH.map(x => x.vin), TB.data.map(o => o.cells)) : vinsFromText(data.text || '', VEH.map(x => x.vin)); $('phS').textContent = tr('Revisa la lista. Los amarillos pueden tener una letra mal leída: toca y corrige.');
  } catch (err) { $('phS').textContent = tr('No se pudo leer la foto (revisa la conexión la primera vez). Puedes pegar el texto abajo.'); }
  phDraw();
};
$('phC').onclick = () => { close_('ph'); PH = []; };
$('phY').onclick = async () => {
  phRead(); const ok = PH.filter(r => VIN_RE.test(r.v)); if (!ok.length) { toast(tr('No hay VIN para crear la lista')); return; }
  const hasBay = ok.some(r => r.bay), cols = [], data = ok.map(r => [r.v]);
  if (hasBay) { cols.push({ c: 1, label: 'Ubicación', g: 'Ubicación', show: 'card', sample: ok.find(r => r.bay).bay }); data.forEach((d, i) => d.push(ok[i].bay || '')); }
  if (TB) { // las demás columnas de la foto (modelo, color, batch…): el admin escoge si se ven
    const used = new Set(['Ubicación']);
    for (let c = 0; c < TB.n; c++) {
      if (c === TB.vc) continue;
      const vals = ok.map(r => ocrClean(r.ex && r.ex[c]));
      if (!vals.some(Boolean) || vals.every(v => !v || /^\d{1,3}$/.test(v)) || !vals.some(v => (v.match(/[A-Z0-9]/gi) || []).length >= 3)) continue; // vacía, contador o casillas
      if (hasBay && vals.filter(v => bayLoose(' ' + v.toUpperCase())).length >= vals.filter(Boolean).length / 2) continue; // es la columna de ubicación
      const head = TB.head(c), g = guessLabel(vals, used), label = head || g || (tr('Columna') + ' ' + (c + 1)); used.add(label);
      const k = data[0].length; data.forEach((d, i) => d.push(vals[i]));
      cols.push({ c: k, label, g, show: /model|colou?r|dest|note/i.test(label) ? 'card' : 'detail', sample: vals.find(Boolean) });
    }
  }
  const sig = 'foto:' + (TB ? TB.n + ':' + TB.vc : 'x') + (hasBay ? ':b' : ''), saved = lget('c:colmaps', {})[sig];
  if (saved) cols.forEach(k => { if (saved[k.c] && (saved[k.c].g || '') === (k.g || '')) { k.label = saved[k.c].label || k.label; k.show = saved[k.c].show || k.show; } });
  IMP = { file: 'foto', sig, vc: 0, data, cols };
  close_('ph');
  $('impInfo').textContent = ok.length + ' ' + tr('vehículos de la foto') + (curId ? ' · ' + ok.filter(r => !VEH.some(x => x.vin === r.v)).length + ' ' + tr('no están en la lista actual') : '');
  $('impMap').innerHTML = IMP.cols.map((k, i) => '<div class="mapr"><label style="gap:2px"><input data-ml="' + i + '" value="' + esc(tr(k.label)) + '" maxlength="30"><small>' + esc(k.sample) + '</small></label><select data-ms="' + i + '"><option value="card">' + esc(tr('Ver en tarjeta')) + '</option><option value="detail">' + esc(tr('Solo en detalle')) + '</option><option value="no">' + esc(tr('No guardar')) + '</option></select></div>').join('');
  IMP.cols.forEach((k, i) => { document.querySelector('[data-ms="' + i + '"]').value = k.show; });
  const d = new Date(); $('impName').value = tr('Despacho') + ' ' + d.getDate() + '/' + (d.getMonth() + 1);
  try { const t = await api('settings?key=eq.templates&select=value'); if (t && t[0] && t[0].value) { TPL = t[0].value; lset('c:tpl', TPL); } } catch (e) {}
  const types = Object.keys(TPL).filter(k => !k.startsWith('__')); if (!types.length) types.push('Despacho');
  $('impType').innerHTML = types.map(t => '<option value="' + esc(t) + '">' + esc(tr(t)) + '</option>').join('');
  if (types.includes('Despacho')) $('impType').value = 'Despacho';
  $('impA').hidden = !curId; open_('imp');
};

window.addEventListener('storage', e => { if (e.key === 'admin' || e.key === 'apin') { APIN = String(lget('apin', '') || ''); ADMIN = lget('admin', false) === true && !!APIN; adminUI(); } }); // admin compartido con el mapa
/* ======================= arranque ======================= */
$('ver').textContent = 'v' + VERSION;
$('cfg').hidden = CONFIGURED;
if (curId) loadCache(curId);
applyLang();
if (!ME) askName();
window.addEventListener('online', () => { online = true; poll(); });
window.addEventListener('offline', () => { online = false; syncUI(); });
document.addEventListener('visibilitychange', () => { if (!document.hidden) { tick = 0; poll(); } else stopScan(); });
if (CONFIGURED) { poll(); setInterval(poll, 3000); }  // cambios nuevos cada 3 s
window.addEventListener('focus', () => poll());
function updBar(txt) { // botón para cargar la versión nueva cuando la publico
  if (document.getElementById('updBar')) return; const b = document.createElement('button'); b.id = 'updBar'; b.type = 'button'; b.textContent = '🔄 ' + txt;
  b.style.cssText = 'position:fixed;z-index:9999;left:50%;transform:translateX(-50%);bottom:calc(92px + env(safe-area-inset-bottom));min-height:54px;padding:0 24px;border:0;border-radius:27px;background:#1F8A4C;color:#fff;font:800 16px system-ui,sans-serif;box-shadow:0 6px 22px rgba(0,0,0,.35);max-width:92vw;cursor:pointer';
  b.onclick = () => { b.textContent = '⏳ …'; location.reload(); }; document.body.appendChild(b); }
function swWatch(reg, had) { const show = () => updBar(tr('Hay una versión nueva · Toca para actualizar'));
  reg.addEventListener('updatefound', () => { const w = reg.installing; if (w) w.addEventListener('statechange', () => { if ((w.state === 'installed' || w.state === 'activated') && had) show(); }); });
  const chk = () => reg.update().catch(() => {}); setInterval(chk, 5 * 60000); document.addEventListener('visibilitychange', () => { if (!document.hidden) chk(); }); }
/* ---------- 📊 Reporte formal (PDF y Excel con membrete) ---------- */
const RP = { ids: new Set(), Ds: {}, sel: {}, head: lget('c:rhead', null) || { org: 'Yard Operations', site: '', dept: '' } };
const rt = s => lang === 'es' ? s : (EN[s] !== undefined ? EN[s] : s); // el PDF usa letra Helvetica: español o inglés
let jsPdfP = null, xsP = null;
function loadPDF() { if (!jsPdfP) jsPdfP = loadScript('lib/jspdf.umd.min.js').then(() => loadScript('lib/jspdf.autotable.min.js')).then(() => window.jspdf.jsPDF).catch(e => { jsPdfP = null; throw e; }); return jsPdfP; }
function loadXJ() { if (!xsP) xsP = loadScript('lib/exceljs.min.js').then(() => window.ExcelJS).catch(e => { xsP = null; throw e; }); return xsP; }
async function rpData(id) { // datos de cualquier lista (la abierta o una archivada)
  if (id === curId) { const l = L(); return { l, V: VEH, M: MARKS, S: STAGES(), C: COLS(), filt: true }; }
  const r = await api('lists?id=eq.' + enc(id) + '&select=id,name,type,created_at,columns,stages,vehicles'), l = r && r[0]; if (!l) throw new Error('nf');
  const rows = await api('marks?list_id=eq.' + enc(id) + '&select=vin,stage,done_at,done_by,note,photo'), M = {};
  for (const m of rows || []) { if (!m.done_at && !m.note && !m.photo) continue; (M[m.vin] = M[m.vin] || {})[m.stage] = { t: m.done_at ? ms(m.done_at) : 0, by: m.done_by || '', note: m.note || '', photo: m.photo || '' }; }
  const V = (l.vehicles || []).filter(x => x && typeof x.vin === 'string'); fApply(V, M, l.columns || []);
  return { l, V, M, S: (l.stages || []).filter(s => s && s.id && !s.hidden), C: (l.columns || []).filter(c => c && c.key), filt: false };
}
/* filtros propios del reporte (no tocan los de la pantalla principal) */
const RF = { miss: new Set(), has: new Set(), zones: new Set(), dest: new Set(), dmg: false, note: false, chg: false };
const rpDestCol = D => D.C.find(c => !c.input && !isNoteCol(c) && /destin|location|dealer|deliver|address|ciudad|city/i.test(c.key + ' ' + c.label) && !D.V.some(x => BAY_RE.test(cval(x, c.key))) && D.V.some(x => cval(x, c.key)));
const rpHasNote = (D, x) => D.C.some(c => isNoteCol(c) && cval(x, c.key)) || Object.entries(D.M[x.vin] || {}).some(([s, m]) => m.note && !s.startsWith('_c_') && s !== DMG);
function rfOk(D, x, dn, fin) {
  for (const l of RF.miss) { const s = D.S.find(q => q.label === l); if (s && dn(x.vin, s.id)) return false; }
  for (const l of RF.has) { const s = D.S.find(q => q.label === l); if (s && !dn(x.vin, s.id)) return false; }
  if (RF.zones.size && !RF.zones.has(zoneOf(x) || '—')) return false;
  if (RF.dest.size) { const c = rpDestCol(D); if (!c || !RF.dest.has(cval(x, c.key) || '—')) return false; }
  if (RF.dmg && !dmgOf(x.vin, D.M)) return false;
  if (RF.note && !rpHasNote(D, x)) return false;
  if (RF.chg && !chOf(x.vin)) return false;
  return true; }
const rfAny = () => RF.miss.size || RF.has.size || RF.zones.size || RF.dest.size || RF.dmg || RF.note || RF.chg;
const rfText = f => [].concat([...RF.miss].map(l => f('Le falta') + ' ' + l), [...RF.has].map(l => f('Ya tiene') + ' ' + l), RF.zones.size ? [f('Zona') + ' ' + [...RF.zones].sort().join(', ')] : [], RF.dest.size ? [[...RF.dest].join(', ')] : [], RF.dmg ? [f('Con daño')] : [], RF.note ? [f('Con notas')] : [], RF.chg ? [f('Cargando')] : []).join(' · ');
function rpSecs(D) {
  const { V, M, S } = D, dn = (v, s) => !!(M[v] && M[v][s] && M[v][s].t), rdy = v => dn(v, READY), fin = v => rdy(v) || (S.length > 0 && S.every(s => dn(v, s.id)));
  const base = V.filter(x => rfOk(D, x, dn, fin)), out = [];
  out.push({ id: 'ready', t: rt('Listos'), c: [31, 138, 76], rows: base.filter(x => fin(x.vin)) });
  S.forEach(s => out.push({ id: 'rs_' + s.id, t: rt('Listos sin') + ' ' + s.label, c: [217, 119, 6], rows: base.filter(x => rdy(x.vin) && !dn(x.vin, s.id)) }));
  S.forEach(s => out.push({ id: 'ms_' + s.id, t: rt('Faltan por') + ' ' + s.label, c: [192, 57, 43], rows: base.filter(x => !fin(x.vin) && !dn(x.vin, s.id)) }));
  out.push({ id: 'none', t: rt('No empezados'), c: [95, 94, 90], rows: base.filter(x => !rdy(x.vin) && !S.some(s => dn(x.vin, s.id))) });
  out.push({ id: 'dmg', t: rt('Daños / observaciones'), c: [176, 0, 32], rows: base.filter(x => dmgOf(x.vin, M)) });
  out.push({ id: 'notes', t: rt('Con notas o fotos'), c: [24, 95, 165], rows: base.filter(x => M[x.vin] && Object.entries(M[x.vin]).some(([s, m]) => !s.startsWith('_c_') && s !== DMG && (m.note || m.photo))) });
  const k = x => bayOf(x) || '~'; out.forEach(o => o.rows.sort((a, b) => k(a) < k(b) ? -1 : k(a) > k(b) ? 1 : 0));
  return { base, out, dn, fin, rdy };
}
function rpRow(D, x, dn) { // una fila del reporte
  const { M, S, C } = D, mk = M[x.vin] || {}, ck = re => (C.find(c => re.test(c.key + ' ' + c.label)) || {}).key;
  const kMod = ck(/model|modelo/i), kCol = ck(/colou?r/i), last = Object.values(mk).filter(m => m.t).sort((a, b) => b.t - a.t)[0];
  return { vin: x.vin, v5: x.vin.slice(-5), model: kMod ? cval(x, kMod) : '', colour: kCol ? cval(x, kCol) : '', loc: bayOf(x) || '',
    falta: S.filter(s => !dn(x.vin, s.id)).map(s => s.label).join(', ') || '—', hechas: S.filter(s => dn(x.vin, s.id)).map(s => s.label).join(', '),
    notes: Object.entries(mk).filter(([s, m]) => m.note && !s.startsWith('_c_') && s !== DMG).map(([s, m]) => (S.find(q => q.id === s) || { label: s === READY ? rt('Listo') : s }).label + ': ' + String(m.note).replace(/^⊘\s*/, rt('No aplica') + ' ')).join(' | '),
    last: last ? (last.by ? last.by + ' · ' : '') + new Date(last.t).toLocaleString(LOC(), { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' }) : '',
    extra: C.map(c => cval(x, c.key)), dmg: mk[DMG] && mk[DMG].t ? mk[DMG] : null };
}
const rpArea = ls => { const H = RP.head || {}, a = [...new Set(ls.map(l => { const t = String(l.type || ''); return /despach|dispatch/i.test(t) ? 'Dispatch' : /quick|qiqo|recib|receiv/i.test(t) ? 'Receiving' : /preserv/i.test(t) ? 'Preservation' : (t && !/^(otra|other)$/i.test(t) ? t : ''); }))].filter(Boolean);
  return a.length === 1 ? a[0] : a.length > 1 ? 'Yard Operations' : (H.dept || 'Yard Operations'); };
const rpTypeL = l => l.type ? ' · ' + tr(l.type) : '';
const RPO = Object.assign({ fmt: 'car', filt: 'all', dmg: true, kpi: true, chPh: true, chZn: true, chDst: false }, lget('c:rpo', {}) || {});
const RPO_T = [['dmg', '⚠ Dañados aparte'], ['kpi', 'Cuadros KPI'], ['chPh', 'Avance por fase'], ['chZn', 'Pendientes por zona'], ['chDst', 'Por destino']];
function rpDraw() {
  const ord = LISTS.slice().sort((a, b) => (b.id === curId) - (a.id === curId) || (!!a.archived - !!b.archived) || String(b.created_at || '').localeCompare(String(a.created_at || '')));
  $('rpLs').innerHTML = ord.map(l => '<button type="button" class="fopt rpli" data-rpl="' + esc(l.id) + '" aria-pressed="' + RP.ids.has(l.id) + '"><span>' + (RP.ids.has(l.id) ? '☑' : '☐') + ' ' + esc(l.name) + esc(rpTypeL(l)) + '</span><small>' + (l.archived ? esc(tr('archivada')) + ' · ' : '') + (l.created_at ? esc(new Date(l.created_at).toLocaleDateString(LOC(), { day: 'numeric', month: 'short' })) : '') + '</small></button>').join('');
  const ids = ord.filter(l => RP.ids.has(l.id)).map(l => l.id), Ds = ids.map(id => RP.Ds[id]).filter(Boolean);
  $('rpLsum').textContent = ids.length ? ord.filter(l => RP.ids.has(l.id)).map(l => l.name).join(', ') : tr('Marca al menos una lista');
  const labels = [...new Set([].concat(...Ds.map(D => D.S.map(s => s.label))))];
  const chip = (k, v, t, on, cls) => '<button type="button" data-rf="' + k + '\u0001' + esc(v) + '"' + (cls ? ' class="' + cls + '"' : '') + ' aria-pressed="' + !!on + '">' + esc(t) + '</button>';
  $('rfMiss').innerHTML = labels.map(l => chip('miss', l, tr(l), RF.miss.has(l))).join('') || '<span class="fsh2">' + esc(tr('Cargando…')) + '</span>';
  $('rfHas').innerHTML = labels.map(l => chip('has', l, '✓ ' + tr(l), RF.has.has(l))).join('');
  const zones = [...new Set([].concat(...Ds.map(D => D.V.map(x => zoneOf(x)).filter(Boolean))))].sort();
  const dests = [...new Set([].concat(...Ds.map(D => { const c = rpDestCol(D); return c ? D.V.map(x => cval(x, c.key)).filter(Boolean) : []; })))].sort();
  $('rfMore').innerHTML = (zones.length ? '<p>' + esc(tr('Zona')) + '</p><div>' + zones.map(z => chip('zone', z, z, RF.zones.has(z))).join('') + '</div>' : '')
    + (dests.length && dests.length <= 30 ? '<p>' + esc(tr('Destino')) + '</p><div>' + dests.map(d => chip('dest', d, d, RF.dest.has(d))).join('') + '</div>' : '')
    + '<div>' + chip('dmg', '1', '⚠ ' + tr('Con daño'), RF.dmg, 'rfd') + chip('note', '1', tr('Con notas'), RF.note) + chip('chg', '1', '⚡ ' + tr('Cargando'), RF.chg) + '</div>';
  $('rfMoreSum').textContent = [RF.zones.size ? [...RF.zones].join(', ') : '', RF.dest.size ? [...RF.dest].join(', ') : '', RF.dmg ? '⚠' : '', RF.note ? tr('notas') : '', RF.chg ? '⚡' : ''].filter(Boolean).join(' · ') || tr('zona, destino, daño');
  let n = 0, f = 0, ld = false; ids.forEach(id => { const D = RP.Ds[id]; if (!D) { ld = true; return; } const R = rpSecs(D); n += R.base.length; f += R.base.filter(x => R.fin(x.vin)).length; });
  $('rpCount').innerHTML = '<div class="n"><b>' + (ld ? '…' : n) + '</b><span>' + esc(tr('carros en el reporte')) + '</span>' + (rfAny() ? '<button type="button" data-rf="clr">✕ ' + esc(tr('Quitar filtros')) + '</button>' : '') + '</div><small>' + esc(rfAny() ? rfText(tr) : tr('Sin filtros: salen todos los carros.')) + (ld ? '' : ' · ' + f + ' ready · ' + (n - f) + ' ' + tr('pendientes')) + '</small>';
  $('rpPdf').textContent = '📄 PDF · ' + (ld ? '…' : n); $('rpXls').textContent = '📗 Excel · ' + (ld ? '…' : n);
  const grp = (k, opts) => '<div class="rpseg">' + opts.map(([v, t]) => '<button type="button" class="fopt" data-rpo="' + k + ':' + v + '" aria-pressed="' + (RPO[k] === v) + '">' + esc(tr(t)) + '</button>').join('') + '</div>';
  const fmtL = { car: 'Estado por carro', phase: 'Lista por fase', both: 'Los dos' }, filtL = { all: 'Todos', pend: 'Pendientes', ready: 'Ready' };
  $('rpLookSum').textContent = tr(fmtL[RPO.fmt]) + ' · ' + tr(filtL[RPO.filt]);
  $('rpS').innerHTML = '<p class="fsh2"><b>' + esc(tr('Formato')) + '</b></p>' + grp('fmt', [['car', 'Estado por carro'], ['phase', 'Lista por fase'], ['both', 'Los dos']])
    + '<p class="fsh2"><b>' + esc(tr('Carros')) + '</b></p>' + grp('filt', [['all', 'Todos'], ['pend', 'Pendientes'], ['ready', 'Ready']])
    + '<p class="fsh2"><b>' + esc(tr('Incluir')) + '</b></p><div class="fgrid rpg">' + RPO_T.map(([k, t]) => '<button type="button" class="fopt rpo" data-rpt="' + k + '" aria-pressed="' + !!RPO[k] + '">' + (RPO[k] ? '☑ ' : '☐ ') + esc(tr(t)) + '</button>').join('') + '</div>';
}
async function rpLoad(id) { if (RP.Ds[id]) return; try { RP.Ds[id] = await rpData(id); } catch (e) { toast(tr('No se pudo cargar la lista; revisa la conexión')); RP.ids.delete(id); } rpDraw(); }
function rpOpen() { if (!RP.ids.size || ![...RP.ids].every(id => LISTS.some(l => l.id === id))) { RP.Ds = {}; RP.ids = new Set([curId || (LISTS[0] && LISTS[0].id)].filter(Boolean)); }
  rpDraw(); [...RP.ids].forEach(rpLoad); rpHeadLoad(); }
$('rep').onclick = () => setTab('rep');
async function rpHeadLoad() { try { const h = await api('settings?key=eq.report_head&select=value'); if (h && h[0] && h[0].value) { RP.head = h[0].value; lset('c:rhead', RP.head); } } catch (e) {} return RP.head; }
$('rpLs').addEventListener('click', e => { const b = e.target.closest('[data-rpl]'); if (!b) return; const id = b.dataset.rpl; if (RP.ids.has(id)) RP.ids.delete(id); else { RP.ids.add(id); rpLoad(id); } rpDraw(); });
$('vRep').addEventListener('click', e => { const f = e.target.closest('[data-rf]'); if (!f) return; const [k, v] = f.dataset.rf.split('\u0001');
  if (k === 'clr') { RF.miss.clear(); RF.has.clear(); RF.zones.clear(); RF.dest.clear(); RF.dmg = RF.note = RF.chg = false; }
  else if (k === 'dmg' || k === 'note' || k === 'chg') RF[k] = !RF[k];
  else { const S = { miss: RF.miss, has: RF.has, zone: RF.zones, dest: RF.dest }[k]; if (S.has(v)) S.delete(v); else S.add(v); if (k === 'miss') RF.has.delete(v); if (k === 'has') RF.miss.delete(v); }
  rpDraw(); });
$('rpS').addEventListener('click', e => { const b = e.target.closest('[data-rpo],[data-rpt]'); if (!b) return;
  if (b.dataset.rpo) { const [k, v] = b.dataset.rpo.split(':'); RPO[k] = v; } else { const k = b.dataset.rpt; RPO[k] = !RPO[k]; }
  lset('c:rpo', RPO); rpDraw(); });
$('rpSave').onclick = async () => { const v = { org: $('rpOrg').value.trim() || 'Yard Operations', site: $('rpSite').value.trim(), dept: $('rpDept').value.trim(), logo: MH.logo || '' };
  const b = $('rpSave'); b.disabled = true; b.textContent = tr('Guardando…');
  try { await adminDo('admin_setting', { p_key: 'report_head', p_value: v }); RP.head = v; lset('c:rhead', v); b.textContent = '✓ ' + tr('Membrete guardado'); toast(tr('Membrete guardado')); setTimeout(() => close_('mh'), 900); }
  catch (e) { b.textContent = tr('Guardar membrete'); failT(e); if (e && e.pin) close_('mh'); }
  setTimeout(() => { b.disabled = false; b.textContent = tr('Guardar membrete'); }, 2500); };
function imgDims(src) { return new Promise(r => { const i = new Image(); i.onload = () => r({ w: i.naturalWidth || 1, h: i.naturalHeight || 1 }); i.onerror = () => r(null); i.src = src; }); }
/* ⚠ Ventana de daño */
const DM = { v: '', t: '', photo: '', blob: null };
function dmDraw() { const m = dmgOf(DM.v);
  $('dmT').textContent = '⚠ ' + tr('Daño / observación') + ' · …' + DM.v.slice(-5);
  $('dmG').innerHTML = DMGT.map(t => '<button type="button" class="mi" data-dt="' + esc(t) + '" aria-pressed="' + (DM.t === t) + '">' + esc(tr(t)) + '</button>').join('');
  $('dmPh').innerHTML = DM.blob ? '📷 ' + esc(tr('Foto lista')) : DM.photo ? '<a href="' + esc(DM.photo) + '" target="_blank" rel="noopener">📷 ' + esc(tr('Ver foto')) + '</a>' : '';
  $('dmDel').hidden = !m; $('dmTy').hidden = !ADMIN;
  $('dmBy').textContent = m ? (m.by ? m.by + ' · ' : '') + new Date(m.t).toLocaleString(LOC(), { day: 'numeric', month: 'short', hour: '2-digit', minute: '2-digit' }) : ''; }
function dmgOpen(v) { const m = dmgOf(v), p = String(m && m.note || '').split(' · ');
  Object.assign(DM, { v, t: m ? p[0] : '', photo: m && m.photo || '', blob: null }); $('dmW').value = m ? p.slice(1).join(' · ') : ''; dmDraw(); open_('dm'); }
$('dmG').addEventListener('click', e => { const b = e.target.closest('[data-dt]'); if (!b) return; DM.t = DM.t === b.dataset.dt ? '' : b.dataset.dt; dmDraw(); });
$('dmF').onchange = async e => { const f = e.target.files[0]; e.target.value = ''; if (!f) return; try { DM.blob = await shrink(f); dmDraw(); } catch (err) { toast(tr('No se pudo abrir esa imagen')); } };
$('dmX').onclick = () => close_('dm');
$('dmY').onclick = async () => { const v = DM.v; if (!DM.t) { toast(tr('Escoge el tipo de daño')); return; }
  const note = DM.t + ($('dmW').value.trim() ? ' · ' + $('dmW').value.trim().slice(0, 80) : '');
  let photo = DM.photo;
  if (DM.blob) { if (!navigator.onLine) { toast(tr('Las fotos necesitan conexión')); return; }
    toast(tr('Subiendo foto…')); try { const path = slug(curId) + '/' + v + '/' + DMG + '-' + Date.now() + '.jpg'; await api('/storage/v1/object/fotos/' + path, { raw: true, method: 'POST', blob: DM.blob, timeout: 60000 }); photo = URL_ + '/storage/v1/object/public/fotos/' + path; }
    catch (err) { toast(tr('No se pudo subir la foto')); return; } }
  const now = Date.now(); MARKS[v] = MARKS[v] || {}; MARKS[v][DMG] = { t: now, by: ME, note, photo: photo || '' };
  queue(v, DMG, { done_at: iso(now), done_by: ME || null, note, photo: photo || null });
  close_('dm'); render(); toast('⚠ ' + v.slice(-4) + ' · ' + tr(DM.t)); };
$('dmDel').onclick = () => { const v = DM.v; ask(tr('¿Quitar el daño de este carro?'), () => { MARKS[v] = MARKS[v] || {}; MARKS[v][DMG] = {};
  queue(v, DMG, { done_at: null, done_by: ME || null, note: null, photo: null }); close_('dm'); render(); toast('↺ ' + v.slice(-4)); }); };
$('dmTy').onclick = async () => { const s = prompt(tr('Tipos de daño, separados por coma'), DMGT.join(', ')); if (s === null) return;
  const t = [...new Set(s.split(/[,;\n]+/).map(x => x.trim()).filter(Boolean))].slice(0, 12); if (!t.length) return;
  try { await adminDo('admin_setting', { p_key: 'damage_types', p_value: t }); DMGT = t; lset('c:dmgt', t); dmDraw(); toast(tr('Guardado')); } catch (e) { failT(e); } };
/* ☰ Menú (solo admin) */
const MNI = $('menu').innerHTML;
function mnPos() { const r = $('menu').getBoundingClientRect(), m = $('mn'); m.style.paddingTop = Math.round(r.bottom + 10) + 'px'; m.style.paddingRight = Math.max(10, Math.round(innerWidth - r.right - 4)) + 'px'; m.style.paddingBottom = '12px';
  const d = m.firstElementChild; d.style.maxHeight = Math.max(240, innerHeight - r.bottom - 26) + 'px'; d.style.overflow = 'auto'; }
function mgSet(k) { document.querySelectorAll('#mn .mgh').forEach(b => { const on = b.dataset.mg === k; b.setAttribute('aria-expanded', on); b.nextElementSibling.hidden = !on; }); lset('c:mg', k || ''); }
$('menu').onclick = () => { if ($('mn').classList.contains('on')) { close_('mn'); return; } mnPos(); mgSet(lget('c:mg', 'rep')); open_('mn'); };
$('mn').addEventListener('click', e => { const g = e.target.closest('.mgh'); if (!g) return; mgSet(g.getAttribute('aria-expanded') === 'true' ? '' : g.dataset.mg); });
new MutationObserver(() => { const on = $('mn').classList.contains('on'); $('menu').classList.toggle('on', on); $('menu').innerHTML = on ? '<span style="font-size:22px;font-weight:800" aria-hidden="true">✕</span>' : MNI; $('menu').setAttribute('aria-expanded', on); }).observe($('mn'), { attributes: true, attributeFilter: ['class'] });
window.addEventListener('resize', () => { if ($('mn').classList.contains('on')) mnPos(); });
$('mnX').onclick = () => close_('mn');
$('mn').addEventListener('click', e => { if (e.target === $('mn') || e.target.closest('.mi')) setTimeout(() => close_('mn'), 0); });
/* 🏷 Membrete con logo */
const MH = { logo: '', raw: null };
function mhPrev() { $('mhPo').textContent = $('rpOrg').value.trim() || 'Yard Operations'; $('mhPs').textContent = [$('rpSite').value.trim(), $('rpDept').value.trim()].filter(Boolean).join(' · ');
  $('mhLogo').innerHTML = MH.logo ? '<img alt="" src="' + MH.logo + '">' : ''; $('mhLogo').classList.toggle('on', !!MH.logo); $('mhRm').hidden = !MH.logo; }
function mhFill() { const H = RP.head || {}; $('rpOrg').value = H.org || ''; $('rpSite').value = H.site || ''; $('rpDept').value = H.dept || ''; MH.logo = H.logo || ''; MH.raw = null; $('mhF').value = ''; mhPrev(); }
$('mhB').onclick = async () => { mhFill(); open_('mh'); await rpHeadLoad(); if ($('mh').classList.contains('on') && !$('rpOrg').matches(':focus')) mhFill(); };
$('mhX').onclick = () => close_('mh');
['rpOrg', 'rpSite', 'rpDept'].forEach(id => $(id).addEventListener('input', mhPrev));
function mhProcess() { const img = MH.raw; if (!img) return; // achica el logo y quita el fondo blanco (y lo transparente de alrededor)
  const W0 = img.naturalWidth, H0 = img.naturalHeight, k = Math.min(1, 480 / W0, 200 / H0), w = Math.max(1, Math.round(W0 * k)), h = Math.max(1, Math.round(H0 * k));
  const c = document.createElement('canvas'); c.width = w; c.height = h; const g = c.getContext('2d'); g.drawImage(img, 0, 0, w, h);
  const d = g.getImageData(0, 0, w, h), p = d.data;
  if ($('mhBg').checked) { const seen = new Uint8Array(w * h), st = []; // borra solo el blanco conectado al borde, así no se comen las partes blancas del logo
    const white = i => p[i * 4 + 3] < 20 || (p[i * 4] > 225 && p[i * 4 + 1] > 225 && p[i * 4 + 2] > 225);
    for (let x = 0; x < w; x++) { st.push(x, (h - 1) * w + x); } for (let y = 0; y < h; y++) { st.push(y * w, y * w + w - 1); }
    while (st.length) { const i = st.pop(); if (seen[i] || !white(i)) continue; seen[i] = 1; p[i * 4 + 3] = 0; const x = i % w, y = (i / w) | 0; if (x > 0) st.push(i - 1); if (x < w - 1) st.push(i + 1); if (y > 0) st.push(i - w); if (y < h - 1) st.push(i + w); }
    for (let i = 0; i < w * h; i++) if (!seen[i] && p[i * 4 + 3]) { const m = Math.min(p[i * 4], p[i * 4 + 1], p[i * 4 + 2]); if (m > 200) { // suaviza el borde
      const x = i % w, y = (i / w) | 0; if ((x > 0 && seen[i - 1]) || (x < w - 1 && seen[i + 1]) || (y > 0 && seen[i - w]) || (y < h - 1 && seen[i + w])) p[i * 4 + 3] = Math.round(p[i * 4 + 3] * (255 - m) / 55); } }
    g.putImageData(d, 0, 0); }
  let x0 = w, y0 = h, x1 = -1, y1 = -1; for (let y = 0; y < h; y++) for (let x = 0; x < w; x++) if (p[(y * w + x) * 4 + 3] > 16) { if (x < x0) x0 = x; if (x > x1) x1 = x; if (y < y0) y0 = y; if (y > y1) y1 = y; }
  if (x1 < 0) { toast(tr('Esa imagen quedó vacía; prueba sin quitar el fondo')); return; }
  const c2 = document.createElement('canvas'); c2.width = x1 - x0 + 1; c2.height = y1 - y0 + 1; c2.getContext('2d').drawImage(c, x0, y0, c2.width, c2.height, 0, 0, c2.width, c2.height);
  MH.logo = c2.toDataURL('image/png'); mhPrev(); }
$('mhF').onchange = () => { const f = $('mhF').files[0]; if (!f) return; const img = new Image(), u = URL.createObjectURL(f);
  img.onload = () => { MH.raw = img; mhProcess(); URL.revokeObjectURL(u); }; img.onerror = () => toast(tr('No se pudo abrir esa imagen')); img.src = u; };
$('mhBg').onchange = mhProcess;
$('mhRm').onclick = () => { MH.logo = ''; MH.raw = null; $('mhF').value = ''; mhPrev(); };
function rpPick() { const ids = LISTS.filter(l => RP.ids.has(l.id)).map(l => l.id);
  if (!ids.length) { toast(tr('Marca al menos una lista')); return null; }
  if (ids.some(id => !RP.Ds[id])) { toast(tr('Cargando…')); return null; }
  return ids.map(id => { const D = RP.Ds[id], R = rpSecs(D); return { D, R, B: rpBuild(D, R) }; }); }
function rpBuild(D, R) { // datos del reporte nuevo: un VIN por fila, listas por fase, daños, KPI y gráficas
  const k = x => bayOf(x) || '~', all = R.base.slice().sort((a, b) => k(a) < k(b) ? -1 : k(a) > k(b) ? 1 : 0);
  const rows = all.filter(x => RPO.filt === 'all' || (RPO.filt === 'pend' ? !R.fin(x.vin) : R.fin(x.vin)));
  // fase de carga: 'falta' solo si no está conectado; los conectados van aparte como ⚡
  const cs = chStageOf(D.S), chg = x => cs && !R.dn(x.vin, cs.id) ? chOf(x.vin) : null;
  const chT = x => { const b = chOf(x.vin); if (!b) return ''; return rt('Bahía') + ' ' + b.bay + ' · ' + (chStT(b, rt) || rt('Revisar') + ' ' + new Date(chRev(b)).toLocaleString(LOC(), { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' })); };
  const phases = D.S.map(s => ({ s, rows: all.filter(x => !R.fin(x.vin) && !R.dn(x.vin, s.id) && !(s === cs && chg(x))) })), chgR = all.filter(x => !R.fin(x.vin) && chg(x));
  const ready = all.filter(x => R.fin(x.vin)), dmg = all.filter(x => dmgOf(x.vin, D.M)), n = all.length, fin = ready.length;
  const zc = {}; all.filter(x => !R.fin(x.vin)).forEach(x => { const z = zoneOf(x) || '—'; zc[z] = (zc[z] || 0) + 1; });
  const zl = Object.entries(zc).sort((a, b) => b[1] - a[1] || (a[0] < b[0] ? -1 : 1)).slice(0, 12);
  const dc = D.C.find(c => !c.input && !isNoteCol(c) && /destin|location|dealer|deliver|address|ciudad|city/i.test(c.key + ' ' + c.label) && !all.some(x => BAY_RE.test(cval(x, c.key))) && all.some(x => cval(x, c.key)));
  const dm = {}; if (dc) all.forEach(x => { const v = cval(x, dc.key) || '—'; dm[v] = dm[v] || { t: 0, f: 0 }; dm[v].t++; if (R.fin(x.vin)) dm[v].f++; });
  const dl = Object.entries(dm).sort((a, b) => b[1].t - a[1].t).slice(0, 10);
  const ph = D.S.map(s => ({ label: s.label, k: all.filter(x => R.dn(x.vin, s.id)).length }));
  const nc = D.C.filter(c => isNoteCol(c) && c.show !== 'no');
  const notes = x => { const r = rpRow(D, x, R.dn); return nc.map(c => cval(x, c.key)).filter(Boolean).concat(r.notes ? [r.notes] : []).join(' | '); };
  return { cs, chg, chT, chgR, all, rows, phases, ready, dmg, n, fin, zl, dc, dl, ph, notes };
}
const rpStats = ({ D, R }) => { const n = R.base.length, fin = R.base.filter(x => R.fin(x.vin)).length, none = R.base.filter(x => !R.rdy(x.vin) && !D.S.some(s => R.dn(x.vin, s.id))).length, dmg = R.base.filter(x => dmgOf(x.vin, D.M)).length; return { n, fin, none, dmg }; };
const rpName = (P, ext) => 'Reporte_' + (P.length > 1 ? rt('combinado') : String(P[0].D.l.name).replace(/[^\w\-]+/g, '_')) + '_' + new Date().toLocaleDateString('en-CA') + '.' + ext;
const SV = { file: null };
async function rpShare(name, blob, type) { SV.file = new File([blob], name, { type });
  $('svN').textContent = name; $('svS').hidden = !(navigator.canShare && navigator.canShare({ files: [SV.file] })); $('toast').classList.remove('on'); open_('sv'); }
$('svD').onclick = () => { const f = SV.file; if (!f) return; const a = document.createElement('a'); a.href = URL.createObjectURL(f); a.download = f.name; document.body.appendChild(a); a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 60000); toast(tr('Guardado en Descargas / Archivos')); };
$('svS').onclick = async () => { const f = SV.file; if (!f) return; try { await navigator.share({ files: [f], title: f.name }); } catch (e) { if (!e || e.name !== 'AbortError') toast(tr('No se pudo compartir; usa Guardar')); } };
$('svX').onclick = () => close_('sv');
$('rpPdf').onclick = async () => { const P = rpPick(); if (!P) return; toast(tr('Preparando PDF…'));
  let jsPDF; try { jsPDF = await loadPDF(); } catch (e) { toast(tr('No se pudo cargar; revisa la conexión')); return; }
  const H = RP.head || {}, NAVY = [15, 42, 68], ORG = [232, 89, 12], GRN = [31, 138, 76], RED = [192, 57, 43], DMR = [176, 0, 32], BLU = [29, 111, 232];
  const doc = new jsPDF({ unit: 'mm', format: 'a4' }), W = 210, now = new Date(), multi = P.length > 1;
  const area = rpArea(P.map(p => p.D.l)), title = multi ? rt('Reporte combinado') + ' (' + P.length + ' ' + rt('listas') + ')' : String(P[0].D.l.name);
  const LG = H.logo ? await imgDims(H.logo) : null, lgH = 13, lgW = LG ? Math.min(46, lgH * LG.w / LG.h) : 0, tx = LG ? 10 + lgW + 4 + 5 : 14;
  const header = () => { doc.setFillColor(...NAVY); doc.rect(0, 0, W, 24, 'F'); doc.setFillColor(...ORG); doc.rect(0, 24, W, 1.4, 'F');
    if (LG) { doc.setFillColor(255, 255, 255); doc.roundedRect(10, 3.5, lgW + 4, 17, 1.5, 1.5, 'F'); try { doc.addImage(H.logo, 'PNG', 12, 3.5 + (17 - Math.min(lgH, lgW * LG.h / LG.w)) / 2, lgW, Math.min(lgH, lgW * LG.h / LG.w)); } catch (e) {} }
    const maxW = W - 14 - 62 - tx;
    doc.setTextColor(255); doc.setFont('helvetica', 'bold'); doc.setFontSize(15); doc.text(doc.splitTextToSize(String(H.org || 'Yard Operations'), maxW)[0], tx, 11);
    doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.text(doc.splitTextToSize([H.site, area].filter(Boolean).join(' · ') || ' ', maxW).slice(0, 2), tx, 16, { lineHeightFactor: 1.25 });
    doc.setFont('helvetica', 'bold'); doc.setFontSize(11); doc.text(rt('REPORTE DE ESTADO'), W - 14, 11, { align: 'right' });
    doc.setFont('helvetica', 'normal'); doc.setFontSize(9); doc.text(doc.splitTextToSize(title, 58)[0], W - 14, 17, { align: 'right' }); doc.setTextColor(30); };
  const tbl = o => doc.autoTable(Object.assign({ theme: 'grid', margin: { left: 14, right: 14, top: 32 }, didDrawPage: header,
    styles: { fontSize: 7.8, cellPadding: 1.6, lineColor: [210, 214, 220], lineWidth: 0.2, valign: 'middle', overflow: 'linebreak' },
    headStyles: { fillColor: [240, 240, 238], textColor: 30, fontStyle: 'bold' }, alternateRowStyles: { fillColor: [250, 250, 248] } }, o));
  const pc = (k, n) => (n ? Math.round(k / n * 100) : 0) + '%';
  let y = 33; const need = h => { if (y + h > 280) { doc.addPage(); header(); y = 33; } };
  const bar = (t, c) => { need(14); doc.setFillColor(...c); doc.rect(14, y, W - 28, 7, 'F'); doc.setTextColor(255); doc.setFont('helvetica', 'bold'); doc.setFontSize(10); doc.text(doc.splitTextToSize(t, W - 34)[0], 17, y + 4.8); doc.setFont('helvetica', 'normal'); doc.setTextColor(30); y += 7; };
  const boxes = st => { need(24); const { n, fin, dmg } = st, bx = [[rt('Total'), String(n), NAVY], ['Ready', fin + ' (' + pc(fin, n) + ')', GRN], [rt('Pendientes'), String(n - fin), RED], [rt('Dañados'), String(dmg), DMR]];
    const bw = (W - 28 - 9) / 4; bx.forEach(([k, v, c], i) => { const x = 14 + i * (bw + 3); doc.setDrawColor(...c); doc.setLineWidth(0.5); doc.rect(x, y, bw, 17); doc.setFillColor(...c); doc.rect(x, y, bw, 1.6, 'F');
      doc.setTextColor(90); doc.setFont('helvetica', 'normal'); doc.setFontSize(8); doc.text(k.toUpperCase(), x + 3, y + 6.5); doc.setTextColor(...c); doc.setFont('helvetica', 'bold'); doc.setFontSize(14); doc.text(v, x + 3, y + 13.5); doc.setFont('helvetica', 'normal'); }); doc.setTextColor(30); y += 23; };
  const charts = B => { const cs = []; const bw = (W - 28 - 6) / 2;
    if (RPO.chPh && B.ph.length) cs.push({ t: rt('Avance por fase'), h: 12 + B.ph.length * 6, draw: (x, y0) => B.ph.forEach((p, i) => { const yy = y0 + 11 + i * 6, pct = B.n ? p.k / B.n : 0;
      doc.setFontSize(7.5); doc.setTextColor(60); doc.text(doc.splitTextToSize(p.label, 24)[0], x + 3, yy + 2.6); doc.setFillColor(227, 232, 238); doc.rect(x + 29, yy, bw - 44, 3.6, 'F'); doc.setFillColor(...NAVY); doc.rect(x + 29, yy, (bw - 44) * pct, 3.6, 'F');
      doc.setFont('helvetica', 'bold'); doc.text(pc(p.k, B.n), x + bw - 3, yy + 2.8, { align: 'right' }); doc.setFont('helvetica', 'normal'); }) });
    if (RPO.chZn && B.zl.length) cs.push({ t: rt('Pendientes por zona'), h: 48, draw: (x, y0) => { const n = B.zl.length, mx = Math.max(...B.zl.map(z => z[1])), gw = (bw - 8) / n, base = y0 + 40;
      doc.setDrawColor(150); doc.setLineWidth(0.2); doc.line(x + 4, base, x + bw - 4, base);
      B.zl.forEach(([z, v], i) => { const h = 26 * v / mx, bx = x + 4 + i * gw + gw * 0.15; doc.setFillColor(...ORG); doc.rect(bx, base - h, gw * 0.7, h, 'F');
        doc.setFontSize(7); doc.setTextColor(40); doc.setFont('helvetica', 'bold'); doc.text(String(v), bx + gw * 0.35, base - h - 1, { align: 'center' }); doc.setFont('helvetica', 'normal'); doc.setFontSize(n > 8 ? 5.5 : 6.5); doc.text(z, bx + gw * 0.35, base + 3.5, { align: 'center' }); }); } });
    if (RPO.chDst && B.dl.length) cs.push({ t: rt('Por destino') + ' (' + B.dc.label + ')', h: 14 + B.dl.length * 6, draw: (x, y0) => B.dl.forEach(([v, o], i) => { const yy = y0 + 11 + i * 6, mx = Math.max(...B.dl.map(d => d[1].t)), L = (bw - 50) * o.t / mx;
      doc.setFontSize(7.5); doc.setTextColor(60); doc.text(doc.splitTextToSize(String(v), 24)[0], x + 3, yy + 2.6); doc.setFillColor(...ORG); doc.rect(x + 29, yy, L, 3.6, 'F'); doc.setFillColor(...GRN); doc.rect(x + 29, yy, L * o.f / o.t, 3.6, 'F');
      doc.setFont('helvetica', 'bold'); doc.text(o.f + '/' + o.t + ' ready', x + bw - 3, yy + 2.8, { align: 'right' }); doc.setFont('helvetica', 'normal'); }) });
    for (let i = 0; i < cs.length; i += 2) { const row = cs.slice(i, i + 2), h = Math.max(...row.map(c => c.h)); need(h + 5);
      row.forEach((c, j) => { const x = 14 + j * (bw + 6); doc.setDrawColor(210, 214, 220); doc.setLineWidth(0.3); doc.roundedRect(x, y, bw, h, 1.5, 1.5); doc.setFont('helvetica', 'bold'); doc.setFontSize(8.5); doc.setTextColor(...NAVY); doc.text(doc.splitTextToSize(c.t, bw - 6)[0], x + 3, y + 6); doc.setFont('helvetica', 'normal'); c.draw(x, y); });
      doc.setTextColor(30); y += h + 5; } };
  const matrix = ({ D, R, B }) => { if (!B.rows.length) { need(10); doc.setFontSize(9); doc.setTextColor(120); doc.text(rt('Sin carros en esta sección.'), 17, y + 6); doc.setTextColor(30); y += 12; return; }
    const S = D.S, ns = S.length, sw = Math.max(9, Math.min(17, 77 / Math.max(1, ns))), dmgV = new Set(B.dmg.map(x => x.vin));
    const head = ['#', 'VIN', rt('Ubicación')].concat(S.map(s => s.label), [rt('Notas'), rt('Estado')]);
    const body = B.rows.map((x, i) => { const left = S.filter(s => !R.dn(x.vin, s.id)).length, fin = R.fin(x.vin); return [i + 1, x.vin, bayOf(x) || '', ...S.map(s => R.dn(x.vin, s.id) ? 1 : s === B.cs && B.chg(x) ? 2 : 0), B.notes(x), fin ? 'READY' : rt('Faltan') + ' ' + left]; });
    const cs = { 0: { cellWidth: 7, halign: 'center' }, 1: { cellWidth: 37, fontStyle: 'bold' }, 2: { cellWidth: 19 } }; S.forEach((s, i) => { cs[3 + i] = { cellWidth: sw, halign: 'center' }; }); cs[3 + ns + 1] = { cellWidth: 17 };
    tbl({ startY: y, head: [head], body, columnStyles: cs, headStyles: { fillColor: [240, 240, 238], textColor: 30, fontStyle: 'bold', fontSize: ns > 5 ? 6.5 : 7.2, halign: 'center' },
      didParseCell: c => { if (c.section !== 'body') return; const j = c.column.index, r = body[c.row.index];
        if (j >= 3 && j < 3 + ns) { c.cell.text = ['']; c.cell.styles.fillColor = r[j] === 2 ? [226, 238, 253] : r[j] ? [234, 246, 239] : [253, 236, 234]; }
        if (j === 3 + ns && r[j]) { c.cell.styles.fillColor = [255, 240, 140]; c.cell.styles.fontStyle = 'bold'; }
        if (j === 4 + ns) { if (r[j] === 'READY') { c.cell.styles.textColor = GRN; c.cell.styles.fontStyle = 'bold'; } else c.cell.styles.textColor = [110, 117, 128]; }
        if (j === 1 && dmgV.has(r[1])) c.cell.styles.textColor = DMR; },
      didDrawCell: c => { if (c.section !== 'body') return; const j = c.column.index, r = body[c.row.index], cl = c.cell, cx = cl.x + cl.width / 2, cy = cl.y + cl.height / 2;
        if (j >= 3 && j < 3 + ns) { doc.setLineWidth(0.55); if (r[j] === 2) { doc.setFillColor(...BLU); doc.lines([[-2, 2.6], [1.3, 0], [-0.7, 2.2], [2.4, -3], [-1.4, 0], [0.9, -1.8]], cx - 0.8, cy - 2.4, [1, 1], 'F', true); doc.setFontSize(7.5); doc.setFont('helvetica', 'bold'); doc.setTextColor(...BLU); doc.text(String(chOf(r[1]).bay), cx + 1, cy + 1); doc.setFont('helvetica', 'normal'); doc.setTextColor(30); } else if (r[j]) { doc.setDrawColor(...GRN); doc.line(cx - 1.5, cy, cx - 0.4, cy + 1.1); doc.line(cx - 0.4, cy + 1.1, cx + 1.7, cy - 1.3); } else { doc.setDrawColor(...RED); doc.line(cx - 1.2, cy - 1.2, cx + 1.2, cy + 1.2); doc.line(cx - 1.2, cy + 1.2, cx + 1.2, cy - 1.2); } }
        if (j === 1 && dmgV.has(r[1])) { doc.setFontSize(7.8); doc.setFont('helvetica', 'bold'); const tx2 = cl.x + 1.6 + doc.getTextWidth(r[1]) + 1.6; doc.setFillColor(...DMR); doc.triangle(tx2, cy + 1.3, tx2 + 2.8, cy + 1.3, tx2 + 1.4, cy - 1.4, 'F'); doc.setFont('helvetica', 'normal'); } } });
    y = doc.lastAutoTable.finalY + 2; doc.setFontSize(7); doc.setTextColor(110); doc.text(rt('Verde = hecho · Rojo = falta · VIN en rojo con triángulo = tiene daño (ver abajo)') + (B.rows.some(B.chg) ? ' · ' + rt('Rayo azul = cargando (el número es la bahía)') : ''), 14, y + 3); doc.setTextColor(30); y += 9; };
  const simple = (t, c, rows, D, B, R, ready, ex) => { bar(t + '  (' + rows.length + ')', c);
    if (!rows.length) { doc.setFontSize(9); doc.setTextColor(120); doc.text(rt('Sin carros en esta sección.'), 17, y + 6); doc.setTextColor(30); y += 12; return; }
    const hasM = rows.some(x => rpRow(D, x, R.dn).model);
    const head = ['#', 'VIN'].concat(hasM ? [rt('Modelo')] : [], [rt('Ubicación')], ready ? [rt('Estado')] : [ex ? rt('Bahía') : rt('Notas')]);
    const body = rows.map((x, i) => [i + 1, x.vin].concat(hasM ? [rpRow(D, x, R.dn).model] : [], [bayOf(x) || ''], ready ? ['READY'] : [ex ? ex(x) : B.notes(x)]));
    tbl({ startY: y, head: [head], body, columnStyles: { 0: { cellWidth: 7, halign: 'center' }, 1: { cellWidth: 40, fontStyle: 'bold' } },
      didParseCell: c => { if (c.section === 'body' && c.column.index === head.length - 1 && c.cell.raw) { if (ready) { c.cell.styles.textColor = GRN; c.cell.styles.fontStyle = 'bold'; } else { c.cell.styles.fillColor = ex ? [226, 238, 253] : [255, 240, 140]; c.cell.styles.fontStyle = 'bold'; } } } });
    y = doc.lastAutoTable.finalY + 7; };
  const damage = ({ D, R, B }) => { if (!RPO.dmg || !B.dmg.length) return; bar(rt('Dañados').toUpperCase() + '  (' + B.dmg.length + ')', DMR);
    const dt = m => (m.by ? m.by + ' · ' : '') + new Date(m.t).toLocaleString(LOC(), { day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' });
    tbl({ startY: y, head: [['#', 'VIN', rt('Ubicación'), rt('Daño'), rt('Marcado por'), rt('Foto')]], body: B.dmg.map((x, i) => { const m = dmgOf(x.vin, D.M); return [i + 1, x.vin, bayOf(x) || '', dmgTxt(m, rt), dt(m), m.photo ? rt('Sí') : '—']; }),
      columnStyles: { 0: { cellWidth: 7, halign: 'center' }, 1: { cellWidth: 38, fontStyle: 'bold' } } });
    y = doc.lastAutoTable.finalY + 7; };
  header();
  doc.setFontSize(9); doc.setTextColor(90);
  const info = [[multi ? rt('Listas') : rt('Lista'), P.map(p => String(p.D.l.name) + rpTypeL(p.D.l)).join(', ')], [rt('Generado'), now.toLocaleString(LOC(), { dateStyle: 'medium', timeStyle: 'short' })], [rt('Preparado por'), ME || '—']];
  if (rfAny()) info.push([rt('Filtros'), rfText(rt)]);
  info.forEach(([k, v]) => { doc.setFont('helvetica', 'bold'); doc.text(k + ':', 14, y); doc.setFont('helvetica', 'normal'); const t = doc.splitTextToSize(v, W - 56).slice(0, 3); doc.text(t, 42, y); y += t.length * 4.2 + 0.8; });
  y += 3;
  if (multi) { const ST = P.map(rpStats), T = ST.reduce((a, s) => ({ n: a.n + s.n, fin: a.fin + s.fin, dmg: a.dmg + s.dmg }), { n: 0, fin: 0, dmg: 0 });
    if (RPO.kpi) boxes(T);
    tbl({ startY: y, head: [[rt('Lista'), rt('Total'), 'Ready', rt('Pendientes'), rt('Dañados'), '% Ready']], body: P.map((p, i) => [String(p.D.l.name) + rpTypeL(p.D.l), ST[i].n, ST[i].fin, ST[i].n - ST[i].fin, ST[i].dmg, pc(ST[i].fin, ST[i].n)]),
      foot: [[rt('Total'), T.n, T.fin, T.n - T.fin, T.dmg, pc(T.fin, T.n)]], showFoot: 'lastPage', styles: { fontSize: 9, cellPadding: 2.2, lineColor: [200, 200, 200], lineWidth: 0.2 }, headStyles: { fillColor: NAVY, textColor: 255 }, footStyles: { fillColor: [232, 236, 241], textColor: 20, fontStyle: 'bold' },
      didParseCell: c => { if (c.column.index > 0) c.cell.styles.halign = 'center'; } });
    y = doc.lastAutoTable.finalY + 8; }
  P.forEach((p, pi) => { const { D, R, B } = p, l = D.l;
    if (multi) { doc.addPage(); header(); y = 33; doc.setFillColor(...NAVY); doc.rect(14, y, W - 28, 9, 'F'); doc.setTextColor(255); doc.setFont('helvetica', 'bold'); doc.setFontSize(11.5);
      doc.text(doc.splitTextToSize(rt('Lista').toUpperCase() + ' ' + (pi + 1) + ': ' + l.name + rpTypeL(l), W - 34)[0], 17, y + 6.1); doc.setFont('helvetica', 'normal'); doc.setTextColor(30); y += 14; }
    if (RPO.kpi) boxes(rpStats(p));
    charts(B);
    if (RPO.fmt !== 'phase') { bar(rt('ESTADO POR CARRO') + '  (' + B.rows.length + ')' + (RPO.filt === 'pend' ? ' · ' + rt('Pendientes') : RPO.filt === 'ready' ? ' · Ready' : ''), NAVY); matrix(p); }
    damage(p);
    if (RPO.fmt !== 'car') { if (RPO.fmt === 'both') { doc.addPage(); header(); y = 33; }
      if (RPO.filt !== 'ready') B.phases.forEach(f => { simple(rt('FALTA') + ' ' + f.s.label.toUpperCase(), RED, f.rows, D, B, R, false); if (f.s === B.cs && B.chgR.length) simple(rt('Cargando').toUpperCase(), BLU, B.chgR, D, B, R, false, B.chT); });
      if (RPO.fmt === 'phase' && RPO.filt !== 'pend') simple('READY', GRN, B.ready, D, B, R, true); } });
  need(26); doc.setDrawColor(150); doc.setLineWidth(0.3); doc.setFontSize(9); doc.setTextColor(60);
  [[rt('Preparado por'), 14], [rt('Revisado por'), 80], [rt('Firma'), 146]].forEach(([k, x]) => { doc.line(x, y + 14, x + 50, y + 14); doc.text(k, x, y + 19); });
  const pages = doc.getNumberOfPages(); for (let i = 1; i <= pages; i++) { doc.setPage(i); doc.setFontSize(8); doc.setTextColor(130); doc.setDrawColor(220); doc.line(14, 285, W - 14, 285);
    doc.text(doc.splitTextToSize(String(H.org || '') + ' · ' + title + ' · ' + now.toLocaleDateString(LOC()), 140)[0], 14, 290); doc.text(rt('Página') + ' ' + i + ' ' + rt('de') + ' ' + pages, W - 14, 290, { align: 'right' }); }
  await rpShare(rpName(P, 'pdf'), doc.output('blob'), 'application/pdf'); };
$('rpXls').onclick = async () => { const P = rpPick(); if (!P) return; toast(tr('Preparando Excel…'));
  let XJ; try { XJ = await loadXJ(); } catch (e) { toast(tr('No se pudo cargar; revisa la conexión')); return; }
  const H = RP.head || {}, now = new Date(), wb = new XJ.Workbook(), ORGN = String(H.org || 'Yard Operations'), multi = P.length > 1, area = rpArea(P.map(p => p.D.l)), title = multi ? rt('Reporte combinado') : String(P[0].D.l.name);
  wb.creator = ORGN; wb.created = now;
  const LG = H.logo ? await imgDims(H.logo) : null, imgId = LG ? wb.addImage({ base64: H.logo, extension: 'png' }) : null;
  const thin = { style: 'thin', color: { argb: 'FFBFBFBF' } }, BOX = { top: thin, left: thin, bottom: thin, right: thin };
  const NAVY = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F2A44' } }, WHITE = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
  const sub = [H.site, area].filter(Boolean).concat((multi ? rt('Listas') : rt('Lista')) + ': ' + P.map(p => p.D.l.name).join(', '), rt('Preparado por') + ': ' + (ME || '—'), now.toLocaleString(LOC())).concat(rfAny() ? [rt('Filtros') + ': ' + rfText(rt)] : []).join('   |   ');
  const used = new Set();
  const sheet = (name, title, cols, rows, widths, color) => {
    let nm = name.replace(/[\\/?*[\]:]/g, ' ').slice(0, 28), k = 2; while (used.has(nm)) nm = nm.slice(0, 25) + ' ' + k++; used.add(nm);
    const N = cols.length, ws = wb.addWorksheet(nm, { views: [{ state: 'frozen', ySplit: 5, showGridLines: false }],
      pageSetup: { paperSize: 9, orientation: N > 6 ? 'landscape' : 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '1:5', margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.6, header: 0.2, footer: 0.3 } },
      headerFooter: { oddFooter: '&L&8' + ORGN.replace(/&/g, '&&') + ' · ' + title.replace(/&/g, '&&') + '&R&8' + rt('Página') + ' &P ' + rt('de') + ' &N' } });
    ws.columns = widths.map(w => ({ width: w }));
    const lc = LG ? (widths[0] >= 20 ? 1 : 2) : 0;
    ws.getRow(1).height = 30; ws.getRow(2).height = 20; ws.getRow(3).height = 4; ws.getRow(4).height = 24; ws.getRow(5).height = 22;
    for (let c = 1; c <= N; c++) { ws.getCell(1, c).fill = NAVY; ws.getCell(2, c).fill = NAVY; ws.getCell(3, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE8590C' } }; }
    if (lc) { ws.mergeCells(1, 1, 2, lc); ws.getCell(1, 1).fill = WHITE;
      const colPx = widths.slice(0, lc).reduce((s, w) => s + w * 7 + 5, 0) - 12, hPx = 42, wPx = Math.min(colPx, hPx * LG.w / LG.h), h2 = wPx * LG.h / LG.w;
      ws.addImage(imgId, { tl: { col: 0.15, row: (66 - h2) / 2 / 33 }, ext: { width: wPx, height: h2 }, editAs: 'oneCell' }); }
    const c0 = lc + 1;
    if (c0 <= N) { ws.mergeCells(1, c0, 1, N); ws.mergeCells(2, c0, 2, N);
      Object.assign(ws.getCell(1, c0), { value: ORGN, font: { bold: true, size: 16, color: { argb: 'FFFFFFFF' } }, alignment: { vertical: 'middle', indent: 1 } });
      Object.assign(ws.getCell(2, c0), { value: sub, font: { size: 9, color: { argb: 'FFFFFFFF' } }, alignment: { vertical: 'middle', indent: 1 } }); }
    ws.mergeCells(4, 1, 4, N); Object.assign(ws.getCell(4, 1), { value: title, font: { bold: true, size: 13, color: { argb: 'FF' + color } }, alignment: { vertical: 'middle' }, border: { bottom: { style: 'medium', color: { argb: 'FF' + color } } } });
    const hr = ws.getRow(5); cols.forEach((t, i) => Object.assign(hr.getCell(i + 1), { value: t, font: { bold: true, color: { argb: 'FFFFFFFF' } }, fill: NAVY, border: BOX, alignment: { vertical: 'middle', wrapText: true } }));
    rows.forEach((r, j) => { const row = ws.getRow(6 + j); r.forEach((v0, i) => { const o = v0 && typeof v0 === 'object' && 'v' in v0 ? v0 : { v: v0 }, v = o.v;
      Object.assign(row.getCell(i + 1), { value: v === '' ? null : v, border: BOX, font: Object.assign(i === 1 ? { bold: true } : {}, o.bold ? { bold: true } : {}, o.color ? { color: { argb: 'FF' + o.color } } : {}),
        alignment: { vertical: 'top', wrapText: true, horizontal: o.c || typeof v === 'number' ? 'center' : 'left' },
        fill: o.fill ? { type: 'pattern', pattern: 'solid', fgColor: { argb: o.fill } } : j % 2 ? { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF7F7F5' } } : undefined }); }); });
    if (!rows.length) { ws.mergeCells(6, 1, 6, N); Object.assign(ws.getCell(6, 1), { value: rt('Sin carros en esta sección.'), font: { italic: true, color: { argb: 'FF888888' } } }); }
    else ws.autoFilter = { from: { row: 5, column: 1 }, to: { row: 5 + rows.length, column: N } };
    return ws; };
  const pc = (k, n) => (n ? Math.round(k / n * 100) : 0) + '%', ST = P.map(rpStats), sumRows = [], blk = (k, n) => '█'.repeat(n ? Math.round(k / n * 20) : 0);
  const G = { c: 1 }, OKF = 'FFEAF6EF', NOF = 'FFFDECEA';
  if (multi) { const T = ST.reduce((a, s) => ({ n: a.n + s.n, fin: a.fin + s.fin, dmg: a.dmg + s.dmg }), { n: 0, fin: 0, dmg: 0 });
    sumRows.push([rt('TOTAL'), rt('Total'), T.n, '', ''], [rt('TOTAL'), 'Ready', T.n ? T.fin : 0, pc(T.fin, T.n), { v: blk(T.fin, T.n), color: '1F8A4C' }], [rt('TOTAL'), rt('Pendientes'), T.n - T.fin, pc(T.n - T.fin, T.n), { v: blk(T.n - T.fin, T.n), color: 'C0392B' }], [rt('TOTAL'), rt('Dañados'), T.dmg, '', '']); }
  P.forEach(({ D, B }, i) => { const { n, fin, dmg } = ST[i], nm = String(D.l.name);
    if (RPO.kpi) sumRows.push([nm, rt('Total'), n, '', ''], [nm, 'Ready', fin, pc(fin, n), { v: blk(fin, n), color: '1F8A4C' }], [nm, rt('Pendientes'), n - fin, pc(n - fin, n), { v: blk(n - fin, n), color: 'C0392B' }], [nm, rt('Dañados'), dmg, '', '']);
    if (RPO.chPh) B.ph.forEach(p => sumRows.push([nm, rt('Fase') + ': ' + p.label, p.k, pc(p.k, n), { v: blk(p.k, n), color: '0F2A44' }]));
    if (RPO.chZn) { const mx = Math.max(1, ...B.zl.map(z => z[1])); B.zl.forEach(([z, v]) => sumRows.push([nm, rt('Pendientes por zona') + ': ' + z, v, '', { v: blk(v, mx), color: 'E8590C' }])); }
    if (RPO.chDst && B.dc) B.dl.forEach(([v, o]) => sumRows.push([nm, B.dc.label + ': ' + v, o.t, o.f + ' ready', { v: blk(o.f, o.t), color: '1F8A4C' }])); });
  sheet(rt('Resumen'), rt('Resumen') + (multi ? ' · ' + rt('Reporte combinado') : ''), [rt('Lista'), rt('Concepto'), rt('Cantidad'), '%', rt('Gráfica')], sumRows, [24, 34, 11, 11, 24], '0F2A44');
  const pre = D => multi ? String(D.l.name).slice(0, 12) + ' - ' : '';
  for (const { D, R, B } of P) { const S = D.S, xc = D.C.filter(c => !c.input && !isNoteCol(c)), dmgV = new Set(B.dmg.map(x => x.vin));
    if (RPO.fmt !== 'phase') { const cols = ['#', 'VIN', rt('Últimos 5'), rt('Ubicación')].concat(xc.map(c => c.label), S.map(s => s.label), [rt('Notas'), rt('Daño'), rt('Estado')]);
      const rows = B.rows.map((x, i) => { const left = S.filter(s => !R.dn(x.vin, s.id)).length, m = dmgOf(x.vin, D.M), fin = R.fin(x.vin);
        return [i + 1, dmgV.has(x.vin) ? { v: x.vin, color: 'B00020', bold: true } : x.vin, x.vin.slice(-5), bayOf(x) || ''].concat(xc.map(c => cval(x, c.key)),
          S.map(s => R.dn(x.vin, s.id) ? { v: '✓', fill: OKF, color: '1F8A4C', bold: true, c: 1 } : s === B.cs && B.chg(x) ? { v: '⚡ ' + rt('Bahía') + ' ' + B.chg(x).bay, fill: 'FFE2EEFD', color: '1D6FE8', bold: true, c: 1 } : { v: '✗', fill: NOF, color: 'C0392B', bold: true, c: 1 }),
          [B.notes(x) ? { v: B.notes(x), fill: 'FFFFF08C', bold: true } : '', m ? { v: dmgTxt(m, rt), color: 'B00020' } : '', fin ? { v: 'READY', color: '1F8A4C', bold: true } : { v: rt('Faltan') + ' ' + left, color: '6E7580' }]); });
      sheet(pre(D) + rt('Estado por carro'), (multi ? D.l.name + ' · ' : '') + rt('Estado por carro') + '  (' + rows.length + ')', cols, rows, [5, 23, 9, 13].concat(xc.map(() => 15), S.map(() => 11), [22, 24, 12]), '0F2A44'); }
    if (RPO.fmt !== 'car') { if (RPO.filt !== 'ready') B.phases.forEach(f => { const cols = ['#', 'VIN', rt('Últimos 5'), rt('Ubicación')].concat(xc.map(c => c.label), [rt('Notas')]);
        const rows = f.rows.map((x, i) => [i + 1, x.vin, x.vin.slice(-5), bayOf(x) || ''].concat(xc.map(c => cval(x, c.key)), [B.notes(x) ? { v: B.notes(x), fill: 'FFFFF08C', bold: true } : '']));
        sheet(pre(D) + rt('Falta') + ' ' + f.s.label, (multi ? D.l.name + ' · ' : '') + rt('FALTA') + ' ' + f.s.label + '  (' + rows.length + ')', cols, rows, [5, 23, 9, 13].concat(xc.map(() => 15), [28]), 'C0392B');
        if (f.s === B.cs && B.chgR.length) sheet(pre(D) + rt('Cargando'), (multi ? D.l.name + ' · ' : '') + rt('Cargando') + '  (' + B.chgR.length + ')', cols.slice(0, -1).concat(rt('Bahía'), rt('Notas')),
          B.chgR.map((x, i) => [i + 1, x.vin, x.vin.slice(-5), bayOf(x) || ''].concat(xc.map(c => cval(x, c.key)), [{ v: B.chT(x), fill: 'FFE2EEFD', color: '1D6FE8', bold: true }, B.notes(x)])), [5, 23, 9, 13].concat(xc.map(() => 15), [28, 28]), '1D6FE8'); });
      if (RPO.fmt === 'phase' && RPO.filt !== 'pend') sheet(pre(D) + 'Ready', (multi ? D.l.name + ' · ' : '') + 'READY  (' + B.ready.length + ')', ['#', 'VIN', rt('Últimos 5'), rt('Ubicación'), rt('Estado')],
        B.ready.map((x, i) => [i + 1, x.vin, x.vin.slice(-5), bayOf(x) || '', { v: 'READY', color: '1F8A4C', bold: true }]), [5, 23, 9, 13, 12], '1F8A4C'); }
    if (RPO.dmg && B.dmg.length) sheet(pre(D) + rt('Dañados'), (multi ? D.l.name + ' · ' : '') + rt('Dañados') + '  (' + B.dmg.length + ')', ['#', 'VIN', rt('Últimos 5'), rt('Ubicación'), rt('Daño'), rt('Marcado por'), rt('Fecha'), rt('Foto')],
      B.dmg.map((x, i) => { const m = dmgOf(x.vin, D.M); return [i + 1, x.vin, x.vin.slice(-5), bayOf(x) || '', dmgTxt(m, rt), m.by || '', new Date(m.t).toLocaleString(LOC()), m.photo ? { text: rt('Ver foto'), hyperlink: m.photo } : '—']; }), [5, 23, 9, 13, 30, 16, 20, 12], 'B00020'); }
  const buf = await wb.xlsx.writeBuffer();
  await rpShare(rpName(P, 'xlsx'), new Blob([buf]), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'); };

if ('serviceWorker' in navigator) {
  window.addEventListener('load', () => {
    const had = !!navigator.serviceWorker.controller;
    navigator.serviceWorker.register('sw.js').then(reg => swWatch(reg, had)).catch(() => {});
  });
}
})();
