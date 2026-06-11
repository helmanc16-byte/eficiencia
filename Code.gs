// ============================================================
//  Tablero XPROF — Backend (Code.gs)
//  Google Apps Script · Google Sheets como base de datos
//  © 2026 XPROF Technology and Innovation
// ============================================================

const SS_ID    = '1cSv1W2NzmNaDfOLPiVlws2hH8xK9b_zccKQPoWBnJz8';
const SHEET_NM = 'Guías';

// ─── Punto de entrada ────────────────────────────────────────
function doGet() {
  return HtmlService
    .createHtmlOutputFromFile('index')
    .setTitle('Tablero XPROF')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// ─── Lista de guías para el sidebar ──────────────────────────
function getGuidesList() {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(SHEET_NM);
    if (!sheet) return [];
    const last = sheet.getLastRow();
    if (last < 2) return [];
    return sheet.getRange(2, 1, last - 1, 9).getValues()
      .filter(r => r[0] && r[5] === 'Publicado')
      .map(r => ({
        id:          String(r[0]),
        titulo:      r[1]  || '',
        descripcion: r[2]  || '',
        categoria:   r[3]  || '',
        fecha:       r[4]  ? Utilities.formatDate(
                               new Date(r[4]),
                               Session.getScriptTimeZone(),
                               'dd MMM yyyy') : '',
        icono:       r[8]  || '📄'
      }));
  } catch (e) {
    Logger.log('getGuidesList: ' + e);
    return [];
  }
}

// ─── Detalle de una guía ─────────────────────────────────────
function getGuideDetail(id) {
  try {
    const sheet = SpreadsheetApp.openById(SS_ID).getSheetByName(SHEET_NM);
    if (!sheet) return null;
    const last = sheet.getLastRow();
    if (last < 2) return null;
    const rows = sheet.getRange(2, 1, last - 1, 9).getValues();
    const r    = rows.find(row => String(row[0]) === String(id));
    if (!r) return null;
    return {
      id:          String(r[0]),
      titulo:      r[1] || '',
      descripcion: r[2] || '',
      categoria:   r[3] || '',
      fecha:       r[4] ? Utilities.formatDate(
                            new Date(r[4]),
                            Session.getScriptTimeZone(),
                            'dd/MM/yyyy') : '',
      estado:      r[5] || '',
      contenido:   r[6] || '',
      portada:     r[7] || '',
      icono:       r[8] || '📄'
    };
  } catch (e) {
    Logger.log('getGuideDetail: ' + e);
    return null;
  }
}

// ─── Inicializar base de datos con guías de ejemplo ──────────
//  Ejecutar MANUALMENTE una sola vez desde el editor.
function initializeDatabase() {
  const ss = SpreadsheetApp.openById(SS_ID);

  // Crear o limpiar hoja
  let sheet = ss.getSheetByName(SHEET_NM);
  if (sheet) {
    sheet.clearContents();
    sheet.clearFormats();
  } else {
    sheet = ss.insertSheet(SHEET_NM);
  }

  // Encabezados
  const cols = ['ID','Título','Descripción','Categoría','Fecha','Estado','Contenido','Portada','Icono'];
  const hRow = sheet.getRange(1, 1, 1, cols.length);
  hRow.setValues([cols]);
  hRow.setBackground('#6B21A8')
      .setFontColor('#FFFFFF')
      .setFontWeight('bold')
      .setFontSize(12);
  sheet.setFrozenRows(1);

  // Datos de ejemplo
  const rows = [
    [1, 'Introducción a la Inteligencia Artificial',
        'Fundamentos de IA y sus aplicaciones prácticas en el mundo actual',
        'Tecnología', new Date('2026-01-15'), 'Publicado',
        getContent1(),
        'https://images.unsplash.com/photo-1677442135703-1787eea5ce01?w=1200&q=80',
        '🤖'],

    [2, 'Prompts Efectivos con Claude',
        'Aprende a estructurar prompts que maximicen la productividad con IA generativa',
        'IA Generativa', new Date('2026-02-10'), 'Publicado',
        getContent2(),
        'https://images.unsplash.com/photo-1526374965328-7f61d4dc18c5?w=1200&q=80',
        '✨'],

    [3, 'Automatización con Google Workspace',
        'Usa Apps Script e IA para automatizar tareas y flujos de trabajo en tu organización',
        'Productividad', new Date('2026-03-05'), 'Publicado',
        getContent3(),
        'https://images.unsplash.com/photo-1460925895917-afdab827c52f?w=1200&q=80',
        '⚡'],

    [4, 'Machine Learning para No Técnicos',
        'Conceptos esenciales de ML explicados con analogías claras y sin fórmulas matemáticas',
        'Aprendizaje', new Date('2026-04-01'), 'Publicado',
        getContent4(),
        'https://images.unsplash.com/photo-1551288049-bebda4e38f71?w=1200&q=80',
        '🧠'],

    [5, 'Ética en la Inteligencia Artificial',
        'Principios y consideraciones éticas para el uso responsable de la IA en organizaciones',
        'Reflexión', new Date('2026-05-20'), 'Publicado',
        getContent5(),
        'https://images.unsplash.com/photo-1620712943543-bcc4688e7485?w=1200&q=80',
        '⚖️']
  ];

  sheet.getRange(2, 1, rows.length, cols.length).setValues(rows);

  // Formato visual
  sheet.setColumnWidth(7, 500);
  sheet.setColumnWidth(2, 260);
  sheet.setColumnWidth(3, 320);
  sheet.autoResizeColumns(1, 1);
  sheet.autoResizeColumns(4, 6);
  sheet.autoResizeColumns(8, 9);

  SpreadsheetApp.getUi().alert('✅ Base de datos inicializada con ' + rows.length + ' guías de ejemplo.\n\nAhora despliega la webapp desde Implementar → Nueva implementación.');

  return '✅ ' + rows.length + ' guías creadas.';
}

// ============================================================
//  CONTENIDO HTML DE LAS GUÍAS (almacenado en la columna G)
//  Puedes editar este HTML directamente en la celda de Sheets.
// ============================================================

function getContent1() {
  return "<div class='block-key-insight'><div class='insight-label'>Acerca de esta guía</div><div class='insight-text'>Diseñada para profesionales y equipos que quieren entender la IA desde sus fundamentos hasta aplicaciones prácticas, sin necesidad de formación técnica previa.</div></div>" +

  "<h2>¿Qué es la Inteligencia Artificial?</h2>" +
  "<p>La <strong>inteligencia artificial (IA)</strong> es una rama de la ciencia computacional que desarrolla sistemas capaces de realizar tareas que normalmente requieren inteligencia humana: aprender, razonar, resolver problemas, percibir el entorno y entender el lenguaje natural.</p>" +
  "<p>Desde los asistentes de voz hasta los sistemas de diagnóstico médico, la IA está transformando cada industria a una velocidad sin precedentes históricos.</p>" +

  "<div class='block-image'><img src='https://images.unsplash.com/photo-1677442135703-1787eea5ce01?w=900&q=80' alt='Redes neuronales'></div>" +
  "<p class='image-caption'>Representación conceptual de redes neuronales artificiales — la base del aprendizaje profundo moderno</p>" +

  "<h2>Tres tipos de IA</h2>" +
  "<div class='block-cards'>" +
  "<div class='notion-card'><div class='card-num'>A</div><div class='card-title'>IA Estrecha (ANI)</div><div class='card-text'>Diseñada para una sola tarea específica. Reconocimiento facial, filtros de spam, recomendaciones de contenido.</div></div>" +
  "<div class='notion-card'><div class='card-num'>B</div><div class='card-title'>IA General (AGI)</div><div class='card-text'>Capacidad cognitiva equivalente a la humana para cualquier tarea intelectual. Aún en investigación activa.</div></div>" +
  "<div class='notion-card'><div class='card-num'>C</div><div class='card-title'>IA Superinteligente (ASI)</div><div class='card-text'>Superaría la inteligencia humana en todos los aspectos. Concepto futuro y objeto de debate filosófico.</div></div>" +
  "</div>" +

  "<hr class='block-divider'>" +
  "<h2>Conceptos fundamentales</h2>" +

  "<div class='block-component'>" +
  "<div class='component-label'><span class='component-label-dot'></span>Glosario técnico — expandir para ver definiciones</div>" +
  "<div class='component-body'>" +

  "<div class='comp-section'>" +
  "<div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Machine Learning — Aprendizaje Automático</span></div>" +
  "<div class='comp-section-body'><p>Permite a las máquinas aprender de datos sin ser programadas explícitamente para cada tarea. Existen tres paradigmas principales:</p><ul><li><strong>Supervisado:</strong> El modelo aprende con datos etiquetados (respuesta correcta conocida)</li><li><strong>No supervisado:</strong> Encuentra patrones ocultos en datos sin etiquetas previas</li><li><strong>Por refuerzo:</strong> Aprende por prueba y error, optimizando recompensas</li></ul></div>" +
  "</div>" +

  "<div class='comp-section'>" +
  "<div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Deep Learning — Aprendizaje Profundo</span></div>" +
  "<div class='comp-section-body'><p>Usa redes neuronales con múltiples capas para analizar datos complejos: imágenes, audio y texto simultáneamente.</p><div class='block-callout neutral'><span class='callout-icon'>→</span><div class='callout-text'>El deep learning es la tecnología detrás de los modelos de lenguaje, el reconocimiento de voz avanzado y los sistemas de visión computacional.</div></div></div>" +
  "</div>" +

  "<div class='comp-section'>" +
  "<div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Procesamiento de Lenguaje Natural (NLP)</span></div>" +
  "<div class='comp-section-body'><p>Permite a las máquinas entender y generar lenguaje humano con coherencia y contexto. Es la base de los grandes modelos de lenguaje actuales.</p><p style='margin-top:10px'>Modelos líderes en 2026: <span class='badge badge-accent'>Claude</span> <span class='badge badge-blue'>ChatGPT</span> <span class='badge badge-neutral'>Gemini</span> <span class='badge badge-neutral'>LLaMA</span></p></div>" +
  "</div>" +

  "</div></div>" +

  "<hr class='block-divider'>" +
  "<h2>Aplicaciones por sector</h2>" +
  "<table class='block-table'><thead><tr><th>Sector</th><th>Aplicación principal</th><th>Beneficio clave</th><th>Madurez</th></tr></thead><tbody>" +
  "<tr><td>Salud</td><td>Diagnóstico por imagen médica</td><td>Mayor precisión diagnóstica y velocidad</td><td><span class='badge badge-green'>Alta</span></td></tr>" +
  "<tr><td>Finanzas</td><td>Detección de fraude en tiempo real</td><td>Reducción de pérdidas hasta 40 %</td><td><span class='badge badge-green'>Alta</span></td></tr>" +
  "<tr><td>Educación</td><td>Aprendizaje adaptativo personalizado</td><td>Mejor retención y motivación</td><td><span class='badge badge-blue'>Media</span></td></tr>" +
  "<tr><td>Manufactura</td><td>Mantenimiento predictivo de equipos</td><td>Reducción de paradas no planificadas</td><td><span class='badge badge-green'>Alta</span></td></tr>" +
  "<tr><td>Retail</td><td>Recomendación inteligente de productos</td><td>Aumento de ventas 15–25 %</td><td><span class='badge badge-green'>Alta</span></td></tr>" +
  "</tbody></table>" +

  "<h2>La IA en el día a día</h2>" +
  "<div class='block-image'><img src='https://images.unsplash.com/photo-1531746790731-6c087fecd65a?w=900&q=80' alt='IA cotidiana'></div>" +
  "<p class='image-caption'>La inteligencia artificial ya está presente en múltiples momentos de la vida cotidiana, a menudo de forma invisible</p>" +
  "<ul>" +
  "<li>Las <strong>playlists personalizadas</strong> de servicios de streaming utilizan ML para predecir preferencias de escucha</li>" +
  "<li>El <strong>reconocimiento facial</strong> del teléfono es deep learning ejecutándose en tiempo real en el dispositivo</li>" +
  "<li>Los <strong>asistentes de voz</strong> utilizan NLP para entender la intención real del usuario, no solo las palabras literales</li>" +
  "<li>Los <strong>filtros de spam</strong> aprenden continuamente de millones de correos para adaptarse a nuevas amenazas</li>" +
  "<li>Los <strong>sistemas de navegación</strong> predicen el tráfico con modelos probabilísticos actualizados en tiempo real</li>" +
  "</ul>" +

  "<hr class='block-divider'>" +
  "<h2>Plan de inicio recomendado</h2>" +
  "<div class='block-quote'>\"La inteligencia artificial no va a reemplazar a los humanos, pero los humanos que usen IA reemplazarán a los que no la usen.\" — Kai-Fu Lee</div>" +

  "<div class='block-steps'>" +
  "<div class='step-item'><div class='step-num'>1</div><div class='step-content'><div class='step-title'>Explorar herramientas (Semana 1)</div><div class='step-desc'>Usa Claude o ChatGPT para tareas reales de tu trabajo cotidiano. No busques el caso de uso perfecto — empieza con lo que tienes.</div></div></div>" +
  "<div class='step-item'><div class='step-num'>2</div><div class='step-content'><div class='step-title'>Identificar oportunidades (Semana 2)</div><div class='step-desc'>Mapea 3 procesos repetitivos en tu área que podrían automatizarse o acelerarse. Estima el tiempo semanal invertido en cada uno.</div></div></div>" +
  "<div class='step-item'><div class='step-num'>3</div><div class='step-content'><div class='step-title'>Formación conceptual (Semana 3)</div><div class='step-desc'>Toma un curso introductorio sin código: AI For Everyone (Coursera), Google Machine Learning Crash Course, o Platzi IA.</div></div></div>" +
  "<div class='step-item'><div class='step-num'>4</div><div class='step-content'><div class='step-title'>Primer proyecto piloto (Semana 4)</div><div class='step-desc'>Implementa una mejora pequeña y medible. Documenta el tiempo ahorrado. Los datos convencen mejor que los argumentos.</div></div></div>" +
  "</div>" +

  "<div class='block-code'><code># Estructura de un prompt efectivo\n\nROL:         \"Actúa como experto en [ÁREA] con 10 años de experiencia.\"\nCONTEXTO:    \"Estoy trabajando en [SITUACIÓN ESPECÍFICA].\"\nTAREA:       \"Necesito que [analices / redactes / compares / estructures].\"\nFORMATO:     \"Presenta la respuesta como [lista / tabla / párrafos].\"\nRESTRICCIÓN: \"Evita [tecnicismos / más de X palabras / ciertas suposiciones].\"</code></div>" +

  "<div class='block-callout accent'><span class='callout-icon'>→</span><div class='callout-text'><strong>Siguiente paso:</strong> Consulta la guía <em>Prompts Efectivos con Claude</em> en este Tablero para profundizar en la comunicación con modelos de lenguaje.</div></div>";
}

function getContent2() {
  return "<div class='block-key-insight'><div class='insight-label'>Objetivo de la guía</div><div class='insight-text'>Aprenderás a estructurar prompts que obtengan resultados consistentes, precisos y útiles con Claude y otros grandes modelos de lenguaje.</div></div>" +

  "<h2>Por qué importa la calidad del prompt</h2>" +
  "<p>Un modelo de IA es tan bueno como las instrucciones que recibe. Un prompt vago produce respuestas genéricas y poco aplicables. Un prompt bien diseñado convierte al modelo en un colaborador experto para tu área específica.</p>" +

  "<div class='block-image'><img src='https://images.unsplash.com/photo-1526374965328-7f61d4dc18c5?w=900&q=80' alt='Prompt engineering'></div>" +
  "<p class='image-caption'>La ingeniería de prompts es la habilidad más estratégica para quienes trabajan con inteligencia artificial</p>" +

  "<h2>Los 5 elementos de un prompt efectivo</h2>" +
  "<div class='block-cards'>" +
  "<div class='notion-card'><div class='card-num'>1</div><div class='card-title'>Rol</div><div class='card-text'>Define quién debe ser la IA. «Actúa como experto en marketing digital con enfoque en startups B2B...»</div></div>" +
  "<div class='notion-card'><div class='card-num'>2</div><div class='card-title'>Contexto</div><div class='card-text'>Proporciona el fondo necesario. Cuanto más específico sea el contexto, más relevante será la respuesta.</div></div>" +
  "<div class='notion-card'><div class='card-num'>3</div><div class='card-title'>Tarea</div><div class='card-text'>Describe exactamente qué quieres. Usa verbos concretos: analiza, resume, compara, reescribe, estructura.</div></div>" +
  "<div class='notion-card'><div class='card-num'>4</div><div class='card-title'>Formato</div><div class='card-text'>Especifica la forma de la respuesta: lista, tabla, párrafos, longitud máxima, nivel de formalidad.</div></div>" +
  "<div class='notion-card'><div class='card-num'>5</div><div class='card-title'>Restricciones</div><div class='card-text'>Indica lo que no debe incluirse: tecnicismos, clichés, longitud excesiva, suposiciones no verificadas.</div></div>" +
  "</div>" +

  "<hr class='block-divider'>" +
  "<h2>Plantillas por tipo de tarea</h2>" +

  "<div class='block-component'>" +
  "<div class='component-label'><span class='component-label-dot'></span>Biblioteca de plantillas — selecciona una tarea para ver el prompt</div>" +
  "<div class='component-body'>" +

  "<div class='comp-section'><div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Redacción y contenido profesional</span></div>" +
  "<div class='comp-section-body'><div class='block-code'><code>Actúa como copywriter B2B con experiencia en [TU INDUSTRIA].\nEscribe un correo de seguimiento post-reunión para [NOMBRE] de [EMPRESA],\nque mostró interés en [PRODUCTO/SERVICIO]. Reunión: [FECHA].\nTono: profesional pero cercano. Longitud: máximo 150 palabras.\nNo uses frases hechas ni clichés corporativos.</code></div></div></div>" +

  "<div class='comp-section'><div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Análisis de datos y reportes ejecutivos</span></div>" +
  "<div class='comp-section-body'><div class='block-code'><code>Analiza los siguientes datos de ventas del trimestre:\n[DATOS AQUÍ]\n\nEntrega:\n1. Tendencias principales observadas\n2. Anomalías o valores atípicos\n3. Segmentos / productos con mayor crecimiento\n4. 3 recomendaciones accionables para el próximo trimestre\n\nFormato: resumen ejecutivo (100 palabras) + tabla comparativa.</code></div></div></div>" +

  "<div class='comp-section'><div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Ideación y resolución de problemas</span></div>" +
  "<div class='comp-section-body'><div class='block-code'><code>Actúa como consultor de innovación con experiencia en [SECTOR].\nGenera 8 ideas para resolver: [PROBLEMA].\n\nPor cada idea:\n— Nombre (máximo 5 palabras)\n— Descripción en 2 líneas\n— Viabilidad: Alta / Media / Baja\n— Recurso principal necesario\n\nOrdena de mayor a menor viabilidad.</code></div></div></div>" +

  "<div class='comp-section'><div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Síntesis y resúmenes ejecutivos</span></div>" +
  "<div class='comp-section-body'><div class='block-code'><code>Resume el siguiente texto en exactamente 5 puntos clave.\nAudiencia: directivos sin formación técnica.\nCada punto: máximo 2 líneas. Prioriza impacto en negocio.\nEvita jerga especializada.\n\n[TEXTO A RESUMIR]</code></div></div></div>" +

  "</div></div>" +

  "<hr class='block-divider'>" +
  "<h2>Prompts débiles vs. prompts efectivos</h2>" +
  "<table class='block-table'><thead><tr><th>Prompt débil</th><th>Prompt efectivo</th></tr></thead><tbody>" +
  "<tr><td>«Escríbeme un correo»</td><td>«Escribe un correo formal de 100 palabras para posponer una reunión con un cliente VIP, manteniendo la relación positiva y proponiendo nueva fecha para la próxima semana»</td></tr>" +
  "<tr><td>«Dame ideas de marketing»</td><td>«Dame 5 ideas de marketing digital para una PYME de servicios educativos con presupuesto de USD 500/mes, enfocadas en LinkedIn y WhatsApp Business»</td></tr>" +
  "<tr><td>«Explícame Machine Learning»</td><td>«Explica overfitting en ML usando una analogía con el estudio para exámenes, sin fórmulas matemáticas, para un directivo sin formación técnica»</td></tr>" +
  "</tbody></table>" +

  "<div class='block-quote'>«El arte de hacer buenas preguntas es más poderoso que tener todas las respuestas. Con la IA, quien sabe preguntar bien multiplica su productividad de forma exponencial.» — XPROF</div>" +

  "<div class='block-callout success'><span class='callout-icon'>→</span><div class='callout-text'><strong>Práctica recomendada:</strong> Toma una tarea real de tu semana y escríbela como prompt usando la estructura ROL + CONTEXTO + TAREA + FORMATO + RESTRICCIONES. Compara el resultado con un prompt simple.</div></div>";
}

function getContent3() {
  return "<div class='block-key-insight'><div class='insight-label'>Punto de partida</div><div class='insight-text'>Google Workspace incluye herramientas integradas de automatización e IA que la mayoría de organizaciones no está aprovechando. Esta guía te muestra cómo empezar sin código avanzado.</div></div>" +

  "<h2>El ecosistema de automatización de Google</h2>" +
  "<p>Google Workspace ofrece un conjunto completo de herramientas para automatizar flujos de trabajo: desde macros simples en Sheets hasta aplicaciones web completas con Apps Script e inteligencia artificial nativa con Gemini.</p>" +

  "<div class='block-image'><img src='https://images.unsplash.com/photo-1460925895917-afdab827c52f?w=900&q=80' alt='Automatización de procesos'></div>" +
  "<p class='image-caption'>La automatización inteligente libera tiempo para el trabajo estratégico y creativo de alto valor</p>" +

  "<h2>Herramientas disponibles</h2>" +
  "<div class='block-cards'>" +
  "<div class='notion-card'><div class='card-num'>G</div><div class='card-title'>Google Sheets + IA</div><div class='card-text'>Funciones inteligentes y análisis automático de datos con Gemini integrado directamente en celdas.</div></div>" +
  "<div class='notion-card'><div class='card-num'>AS</div><div class='card-title'>Apps Script</div><div class='card-text'>JavaScript en la nube de Google para automatizar tareas entre apps del ecosistema y servicios externos vía API.</div></div>" +
  "<div class='notion-card'><div class='card-num'>AP</div><div class='card-title'>AppSheet</div><div class='card-text'>Aplicaciones móviles sin código a partir de datos en Sheets o Drive. Ideal para formularios de campo.</div></div>" +
  "<div class='notion-card'><div class='card-num'>Gm</div><div class='card-title'>Gemini for Workspace</div><div class='card-text'>Asistente IA integrado en Gmail, Docs, Sheets y Meet. Redacta, resume y analiza con contexto organizacional.</div></div>" +
  "</div>" +

  "<hr class='block-divider'>" +
  "<h2>Casos de uso de alto impacto</h2>" +
  "<table class='block-table'><thead><tr><th>Proceso</th><th>Tecnología</th><th>Tiempo ahorrado</th><th>Dificultad</th></tr></thead><tbody>" +
  "<tr><td>Generación de reportes periódicos</td><td>Apps Script + Sheets → PDF</td><td>3–5 hrs / semana</td><td><span class='badge badge-green'>Baja</span></td></tr>" +
  "<tr><td>Clasificación de correos entrantes</td><td>Gmail + filtros + IA</td><td>1–2 hrs / día</td><td><span class='badge badge-green'>Baja</span></td></tr>" +
  "<tr><td>Seguimiento de solicitudes internas</td><td>Forms → Sheets → notificaciones</td><td>2 hrs / semana</td><td><span class='badge badge-green'>Baja</span></td></tr>" +
  "<tr><td>Onboarding automatizado de clientes</td><td>Forms → Drive → email automático</td><td>4 hrs / cliente</td><td><span class='badge badge-blue'>Media</span></td></tr>" +
  "<tr><td>Dashboard ejecutivo en tiempo real</td><td>Sheets + Looker Studio + API</td><td>5 hrs / semana</td><td><span class='badge badge-blue'>Media</span></td></tr>" +
  "</tbody></table>" +

  "<h2>Primer proyecto: reporte automático semanal</h2>" +
  "<p>El siguiente ejemplo envía un resumen de ventas por correo cada lunes a las 8 AM, sin intervención manual.</p>" +

  "<div class='block-component'>" +
  "<div class='component-label'><span class='component-label-dot'></span>Código de ejemplo — Apps Script</div>" +
  "<div class='component-body'>" +

  "<div class='comp-section'><div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Función principal — enviarReporteSemanal()</span></div>" +
  "<div class='comp-section-body'><div class='block-code'><code>// Apps Script: Reporte semanal de ventas por email\nfunction enviarReporteSemanal() {\n  const sheet = SpreadsheetApp\n    .openById('TU_SPREADSHEET_ID')\n    .getSheetByName('Ventas');\n\n  const datos = sheet.getDataRange().getValues();\n\n  const totalVentas = datos\n    .slice(1) // saltar encabezados\n    .reduce((suma, fila) => suma + (Number(fila[2]) || 0), 0);\n\n  const htmlReporte = '\n    &lt;h2&gt;Reporte Semanal de Ventas&lt;/h2&gt;\n    &lt;p&gt;Total: &lt;strong&gt;$' + totalVentas.toFixed(2) + '&lt;/strong&gt;&lt;/p&gt;\n    &lt;p&gt;Registros: ' + (datos.length - 1) + '&lt;/p&gt;\n  ';\n\n  MailApp.sendEmail({\n    to: 'equipo@tuempresa.com',\n    subject: 'Reporte Semanal — ' + new Date().toLocaleDateString('es'),\n    htmlBody: htmlReporte\n  });\n}</code></div></div></div>" +

  "<div class='comp-section'><div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Configurar ejecución automática cada lunes</span></div>" +
  "<div class='comp-section-body'><div class='block-steps'>" +
  "<div class='step-item'><div class='step-num'>1</div><div class='step-content'><div class='step-title'>Abrir el panel de activadores</div><div class='step-desc'>En el editor de Apps Script, ir a Activadores (icono de reloj) en la barra lateral izquierda.</div></div></div>" +
  "<div class='step-item'><div class='step-num'>2</div><div class='step-content'><div class='step-title'>Crear nuevo activador</div><div class='step-desc'>Clic en «Agregar activador» → Función: <strong>enviarReporteSemanal</strong> → Evento: Basado en tiempo.</div></div></div>" +
  "<div class='step-item'><div class='step-num'>3</div><div class='step-content'><div class='step-title'>Configurar la frecuencia</div><div class='step-desc'>Temporizador semanal → Lunes → Hora: 8:00–9:00 AM. Guardar y autorizar permisos.</div></div></div>" +
  "</div><div class='block-callout success'><span class='callout-icon'>→</span><div class='callout-text'>A partir de ese momento, el reporte se enviará cada lunes de forma autónoma. Cero intervención manual requerida.</div></div></div></div>" +

  "</div></div>" +

  "<div class='block-callout neutral'><span class='callout-icon'>→</span><div class='callout-text'><strong>Recurso gratuito:</strong> El curso «Apps Script Fundamentals» de Google está disponible en developers.google.com/apps-script para cualquier cuenta de Google.</div></div>";
}

function getContent4() {
  return "<div class='block-key-insight'><div class='insight-label'>Premisa de esta guía</div><div class='insight-text'>No se necesitan matemáticas avanzadas ni programación para entender y aplicar Machine Learning en el trabajo. Esta guía entrega la base conceptual que un profesional realmente necesita.</div></div>" +

  "<h2>¿Qué hace realmente el Machine Learning?</h2>" +
  "<p>Imagina enseñarle a un niño a identificar perros en fotografías. No le explicas las reglas matemáticas del pelaje o la forma de las orejas: simplemente le muestras miles de fotos de perros y no-perros. El niño aprende el patrón solo. Eso es exactamente el ML: <strong>aprender de ejemplos en lugar de seguir reglas predefinidas</strong>.</p>" +

  "<div class='block-image'><img src='https://images.unsplash.com/photo-1551288049-bebda4e38f71?w=900&q=80' alt='Visualización de datos ML'></div>" +
  "<p class='image-caption'>El machine learning encuentra patrones en datos que serían imposibles de codificar manualmente</p>" +

  "<h2>Tipos de aprendizaje — con analogías reales</h2>" +

  "<div class='block-component'>" +
  "<div class='component-label'><span class='component-label-dot'></span>Paradigmas del Machine Learning — expandir para ver cada uno</div>" +
  "<div class='component-body'>" +

  "<div class='comp-section'><div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Aprendizaje Supervisado — el alumno con respuestas</span></div>" +
  "<div class='comp-section-body'><p>El modelo aprende de datos etiquetados, como un estudiante que practica con exámenes que incluyen las respuestas correctas.</p><p><strong>Ejemplo:</strong> Un modelo entrenado con miles de correos clasificados como spam/no-spam aprende a hacer esa clasificación de forma autónoma.</p><p style='margin-top:8px'><span class='badge badge-neutral'>Predicción de precios</span> <span class='badge badge-neutral'>Detección de fraude</span> <span class='badge badge-neutral'>Diagnóstico médico</span></p></div></div>" +

  "<div class='comp-section'><div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Aprendizaje No Supervisado — el explorador sin mapa</span></div>" +
  "<div class='comp-section-body'><p>El modelo encuentra patrones en datos sin etiquetas previas. Como un analista que examina información sin saber qué encontrará.</p><p><strong>Ejemplo:</strong> Un banco analiza el comportamiento de 2 millones de clientes y el algoritmo descubre automáticamente 7 perfiles distintos para personalizar productos, sin que ningún analista los hubiera definido.</p></div></div>" +

  "<div class='comp-section'><div class='comp-section-header'><span class='comp-arrow'>▶</span><span class='comp-section-title'>Aprendizaje por Refuerzo — aprender de la retroalimentación</span></div>" +
  "<div class='comp-section-body'><p>El modelo aprende por prueba y error, recibiendo recompensas por decisiones correctas y penalizaciones por errores.</p><p><strong>Ejemplo:</strong> AlphaGo de Google aprendió a jugar Go mejor que cualquier campeón mundial jugando más de 30 millones de partidas contra sí mismo en pocos días.</p></div></div>" +

  "</div></div>" +

  "<hr class='block-divider'>" +
  "<h2>Conceptos que todo profesional debe conocer</h2>" +
  "<table class='block-table'><thead><tr><th>Concepto</th><th>Definición simple</th><th>Por qué importa</th></tr></thead><tbody>" +
  "<tr><td><strong>Datos de entrenamiento</strong></td><td>Los ejemplos con los que aprende el modelo</td><td>Datos de mala calidad producen modelos de mala calidad</td></tr>" +
  "<tr><td><strong>Overfitting</strong></td><td>El modelo memoriza en vez de generalizar</td><td>Funciona en pruebas pero falla con datos reales nuevos</td></tr>" +
  "<tr><td><strong>Sesgo algorítmico</strong></td><td>El modelo hereda prejuicios de los datos históricos</td><td>Puede generar decisiones discriminatorias sin intención</td></tr>" +
  "<tr><td><strong>Precisión vs. Recall</strong></td><td>¿Cuántos aciertos? vs. ¿Cuántos casos detectó?</td><td>La métrica correcta depende del contexto de uso</td></tr>" +
  "</tbody></table>" +

  "<h2>Herramientas de ML sin código para empezar hoy</h2>" +
  "<div class='block-cards'>" +
  "<div class='notion-card'><div class='card-num'>TM</div><div class='card-title'>Teachable Machine</div><div class='card-text'>Herramienta visual de Google para crear modelos de reconocimiento de imagen, audio y poses. Funciona desde el navegador. Gratuita.</div></div>" +
  "<div class='notion-card'><div class='card-num'>ML</div><div class='card-title'>Google AutoML</div><div class='card-text'>Entrena modelos con tus propios datos sin código. Clasificación de imágenes, texto y datos tabulares.</div></div>" +
  "<div class='notion-card'><div class='card-num'>BQ</div><div class='card-title'>BigQuery ML</div><div class='card-text'>Ejecuta modelos de ML sobre datos en BigQuery usando SQL estándar. Sin gestionar infraestructura.</div></div>" +
  "</div>" +

  "<div class='block-callout success'><span class='callout-icon'>→</span><div class='callout-text'><strong>Experimento inmediato (5 minutos):</strong> Ve a teachablemachine.withgoogle.com, sube 20 fotos de dos categorías, entrena el modelo y pruébalo con tu cámara web. Es la forma más directa de experimentar el machine learning en primera persona.</div></div>";
}

function getContent5() {
  return "<div class='block-key-insight'><div class='insight-label'>Perspectiva central</div><div class='insight-text'>La IA es tan ética como quienes la diseñan y la usan. Comprender sus implicaciones no es responsabilidad exclusiva de los equipos técnicos — es una competencia profesional transversal.</div></div>" +

  "<h2>Por qué la ética en IA es urgente</h2>" +
  "<p>El ritmo de adopción de la inteligencia artificial ha superado el desarrollo de marcos éticos y regulatorios. Como profesionales, necesitamos entender los riesgos y responsabilidades que implica el uso cotidiano de estas tecnologías en nuestras organizaciones.</p>" +

  "<div class='block-image'><img src='https://images.unsplash.com/photo-1620712943543-bcc4688e7485?w=900&q=80' alt='Ética en IA'></div>" +
  "<p class='image-caption'>La ética en IA no es un lujo filosófico — es una necesidad práctica para construir sistemas que beneficien a la sociedad de forma equitativa</p>" +

  "<h2>Los 5 principios éticos fundamentales</h2>" +
  "<div class='block-cards'>" +
  "<div class='notion-card'><div class='card-num'>1</div><div class='card-title'>Transparencia</div><div class='card-text'>Los sistemas deben ser explicables. Las personas afectadas tienen derecho a saber cómo se toman las decisiones automatizadas.</div></div>" +
  "<div class='notion-card'><div class='card-num'>2</div><div class='card-title'>Equidad</div><div class='card-text'>Los algoritmos no deben discriminar por raza, género, edad u otras características protegidas por legislación.</div></div>" +
  "<div class='notion-card'><div class='card-num'>3</div><div class='card-title'>Privacidad</div><div class='card-text'>Los datos personales deben protegerse con el mínimo privilegio. Nada de vigilancia sin consentimiento informado.</div></div>" +
  "<div class='notion-card'><div class='card-num'>4</div><div class='card-title'>Seguridad</div><div class='card-text'>Los sistemas deben ser robustos ante errores y ataques. Crítico en salud, finanzas, justicia e infraestructura pública.</div></div>" +
  "<div class='notion-card'><div class='card-num'>5</div><div class='card-title'>Beneficio social</div><div class='card-text'>La IA debe desarrollarse para el bien común, no solo para maximizar el beneficio corporativo o concentrar el poder.</div></div>" +
  "</div>" +

  "<hr class='block-divider'>" +
  "<h2>Casos documentados de sesgo algorítmico</h2>" +
  "<div class='block-callout neutral'><span class='callout-icon'>!</span><div class='callout-text'>Los modelos aprenden de datos históricos que contienen sesgos humanos. Sin auditorías activas, esos sesgos se amplifican y escalan masivamente.</div></div>" +

  "<table class='block-table'><thead><tr><th>Caso documentado</th><th>Sesgo detectado</th><th>Consecuencia</th></tr></thead><tbody>" +
  "<tr><td>Reclutamiento IA — Amazon (2018)</td><td>Penalizaba currículums de mujeres</td><td>Proyecto cancelado internamente</td></tr>" +
  "<tr><td>Reconocimiento facial — NIST</td><td>Error 10–100× mayor en personas negras</td><td>Arrestos erróneos documentados en EE.UU.</td></tr>" +
  "<tr><td>Algoritmo crediticio — múltiples bancos</td><td>Discriminación por código postal (proxy de raza)</td><td>Demandas y multas regulatorias</td></tr>" +
  "<tr><td>Algoritmo COMPAS — tribunales EE.UU.</td><td>Mayor predicción de reincidencia en personas negras</td><td>Cuestionado en varios sistemas judiciales estatales</td></tr>" +
  "</tbody></table>" +

  "<div class='block-quote'>«No se puede delegar la responsabilidad ética a un algoritmo. La IA amplifica las decisiones humanas — para bien y para mal. La responsabilidad sigue siendo nuestra.» — Kate Crawford, MIT</div>" +

  "<h2>Marco práctico para uso responsable</h2>" +

  "<div class='block-toggle'><div class='toggle-header'><span class='toggle-arrow'>▶</span><span class='toggle-title'>Lista de verificación — antes de implementar IA en tu organización</span></div>" +
  "<div class='toggle-body'><div class='block-checklist'>" +
  "<div class='check-item'><div class='check-box'><svg viewBox='0 0 12 12'><polyline points='2,6 5,9 10,3'/></svg></div><span class='check-text'>Los datos de entrenamiento representan equitativamente a todos los grupos afectados</span></div>" +
  "<div class='check-item'><div class='check-box'><svg viewBox='0 0 12 12'><polyline points='2,6 5,9 10,3'/></svg></div><span class='check-text'>Las personas afectadas pueden apelar o cuestionar decisiones automatizadas</span></div>" +
  "<div class='check-item pending'><div class='check-box'><svg viewBox='0 0 12 12'><polyline points='2,6 5,9 10,3'/></svg></div><span class='check-text'>Existe supervisión humana para decisiones de alto impacto (contratación, crédito, salud)</span></div>" +
  "<div class='check-item pending'><div class='check-box'><svg viewBox='0 0 12 12'><polyline points='2,6 5,9 10,3'/></svg></div><span class='check-text'>Los datos personales tienen base legal clara (GDPR, LGPD, legislación local aplicable)</span></div>" +
  "<div class='check-item pending'><div class='check-box'><svg viewBox='0 0 12 12'><polyline points='2,6 5,9 10,3'/></svg></div><span class='check-text'>Se ha evaluado el impacto ambiental del entrenamiento del modelo</span></div>" +
  "<div class='check-item pending'><div class='check-box'><svg viewBox='0 0 12 12'><polyline points='2,6 5,9 10,3'/></svg></div><span class='check-text'>Existe un plan de auditoría y revisión ética periódica del sistema</span></div>" +
  "<div class='check-item pending'><div class='check-box'><svg viewBox='0 0 12 12'><polyline points='2,6 5,9 10,3'/></svg></div><span class='check-text'>El equipo de desarrollo incluye diversidad de disciplinas y perspectivas</span></div>" +
  "</div></div></div>" +

  "<div class='block-toggle'><div class='toggle-header'><span class='toggle-arrow'>▶</span><span class='toggle-title'>Regulaciones globales clave — referencia rápida</span></div>" +
  "<div class='toggle-body'><p><strong>AI Act — Unión Europea (2024):</strong> Primera ley integral de IA del mundo. Clasifica sistemas por nivel de riesgo e impone requisitos proporcionales.</p><p style='margin-top:10px'><strong>Executive Order sobre IA Segura — EE.UU. (2023):</strong> Estándares de seguridad y evaluaciones de riesgo obligatorias para modelos de gran escala.</p><p style='margin-top:10px'><strong>Recomendación UNESCO sobre Ética de la IA (2021):</strong> Marco global ratificado por 193 países para el desarrollo responsable de IA.</p></div></div>" +

  "<div class='block-callout success'><span class='callout-icon'>→</span><div class='callout-text'><strong>Recursos de referencia sin costo:</strong> AI Ethics Guidelines Global Inventory (algorithmwatch.org) · Responsible AI de Google (ai.google/responsibility) · Curso «AI For Everyone» de Andrew Ng en Coursera.</div></div>" +

  "<div class='block-callout accent'><span class='callout-icon'>→</span><div class='callout-text'><strong>Reflexión final:</strong> La pregunta ya no es si usar IA. La pregunta es <em>cómo</em> usarla de forma que potencie lo mejor de la humanidad. Eso comienza con comprender sus implicaciones — exactamente lo que estás haciendo aquí.</div></div>";
}
