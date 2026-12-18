// Genera el documento funcional del algoritmo de reservas de stock (Word).
// Uso:  node generar_doc_funcional_reservas.js
// Salida: Documento_funcional_algoritmo_reservas_stock_Ondupet_V12.docx
const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  AlignmentType, LevelFormat, HeadingLevel, Footer, PageNumber, PageBreak,
} = require('docx');

const SALIDA = 'Documento_funcional_algoritmo_reservas_stock_Ondupet_V12.docx';
const AZUL = '1A5376', AZUL2 = '2E74B5', GRIS = '555555', ANCHO = 9070; // A4 con márgenes de 2,5 cm
const FONT = 'Arial';

// Texto con **negritas** y `código`
function runs(texto, base = {}) {
  return String(texto).split(/(\*\*[^*]+\*\*|`[^`]+`)/).filter(Boolean).map(t =>
    t.startsWith('**') ? new TextRun({ ...base, text: t.slice(2, -2), bold: true })
      : t.startsWith('`') ? new TextRun({ ...base, text: t.slice(1, -1), font: 'Consolas', size: 19 })
        : new TextRun({ ...base, text: t }));
}
const P = (t, o = {}) => new Paragraph({ spacing: { after: 100 }, ...o, children: runs(t, o.run || {}) });
const TITULOS = [];
const H1 = t => { TITULOS.push(t); return new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: false, children: [new TextRun(t)] }); };
const H2 = t => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun(t)] });
const B = (t, nivel = 0) => new Paragraph({ numbering: { reference: 'vinetas', level: nivel }, spacing: { after: 60 }, children: runs(t) });
let lista = 0;
const N = items => { lista++; return items.map(t => new Paragraph({ numbering: { reference: 'numeros', level: 0, instance: lista }, spacing: { after: 60 }, children: runs(t) })); };
const NOTA = (t, color = 'FFF7E6', borde = 'E0A100') => new Paragraph({
  spacing: { before: 80, after: 140 }, shading: { type: ShadingType.CLEAR, fill: color, color: 'auto' },
  border: { left: { style: BorderStyle.SINGLE, size: 18, color: borde, space: 8 } }, indent: { left: 160, right: 160 },
  children: runs(t),
});
const CODIGO = lineas => lineas.map((l, i) => new Paragraph({
  spacing: { after: 0, before: i ? 0 : 80 }, shading: { type: ShadingType.CLEAR, fill: 'F2F5F8', color: 'auto' }, indent: { left: 200 },
  children: [new TextRun({ text: l || ' ', font: 'Consolas', size: 18 })],
}));

const borde = { style: BorderStyle.SINGLE, size: 4, color: 'BFC9D4' };
const bordes = { top: borde, bottom: borde, left: borde, right: borde };
function tabla(cab, filas, pesos) {
  const tot = pesos.reduce((a, b) => a + b, 0);
  const anchos = pesos.map(p => Math.floor(ANCHO * p / tot));
  anchos[anchos.length - 1] += ANCHO - anchos.reduce((a, b) => a + b, 0);
  const celda = (t, i, cabecera) => new TableCell({
    borders: bordes, width: { size: anchos[i], type: WidthType.DXA },
    shading: cabecera ? { type: ShadingType.CLEAR, fill: AZUL, color: 'auto' } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: String(t).split('\n').map(l => new Paragraph({ spacing: { after: 0 }, children: runs(l, cabecera ? { bold: true, color: 'FFFFFF', size: 19 } : { size: 19 }) })),
  });
  return new Table({
    width: { size: ANCHO, type: WidthType.DXA }, columnWidths: anchos,
    rows: [new TableRow({ tableHeader: true, children: cab.map((c, i) => celda(c, i, true)) }),
      ...filas.map(f => new TableRow({ cantSplit: true, children: f.map((c, i) => celda(c, i, false)) }))],
  });
}
const ESP = () => new Paragraph({ spacing: { after: 60 }, children: [] });

// ======================================================================================
// CONTENIDO
// ======================================================================================
const c = [];
c.push(new Paragraph({ spacing: { before: 1800, after: 200 }, children: [new TextRun({ text: 'Documento funcional del algoritmo de reservas de stock', bold: true, size: 48, color: AZUL })] }));
c.push(new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: 'Pedidos de venta · Partes de carga · Reservas manuales, urgentes, de cliente y por horizonte · P1/P2/P3/P4/P5', size: 26, color: AZUL2 })] }));
c.push(new Paragraph({ spacing: { after: 600 }, children: [new TextRun({ text: 'Versión funcional V12 — 18/12/2026', size: 24, color: GRIS })] }));
c.push(NOTA('**Objetivo:** reservar el stock disponible contra partes de carga, pedidos de venta y reservas de cliente, respetando las reservas manuales P1, las urgencias P2, las reservas de cliente P3 y el horizonte P4/P5, con la regla operativa de que, a igualdad de prioridad, las partes de carga van antes que los pedidos.', 'EAF2FA', AZUL2));
c.push(P('Este documento sustituye a la versión funcional V7.2 (12/05/2026). Describe la lógica que hoy ejecutan las dos pantallas (planificación y comercial), que usan exactamente el mismo código, y el bloc de notas `algoritmo_reservas_Ondupet_V12_javascript.txt`.'));
c.push(H2('Historial de versiones'));
c.push(tabla(['Versión', 'Cambios funcionales'], [
  ['V7.2 (12/05/2026)', 'Base: P1 manual, P2 urgente, P3 por clientes y referencias prioritarias, P4/P5 por horizonte; partes antes que pedidos.'],
  ['V8', 'Mismo comportamiento que la V7.2 con el código revisado y validado contra los casos del documento.'],
  ['V9', 'Desaparece el P3 de clientes y referencias prioritarias. El **P3 pasa a ser la reserva de cliente**: una cantidad reservada a un cliente para un periodo, aunque no tenga pedido. Los lotes se consumen por fecha de notificación (el más antiguo primero). Nueva pantalla comercial.'],
  ['V10', 'Solo se reparte stock MTS. Se elige el **lote que cubre entera la necesidad** (si hay varios, el más antiguo). Las líneas sin fecha van al final. Las cantidades no válidas cuentan como 0.'],
  ['V11 (15/12/2026)', 'MTO definido **a nivel de material** (maestro de materiales). Las partes de carga de un pedido urgente **heredan la urgencia**. El cliente se reconoce por su **código**. Las expediciones llegan solas a una **tabla de expediciones**, que descuenta de las reservas de cliente.'],
  ['V12 (18/12/2026)', 'La reserva de cliente pasa a ser un **stock de seguridad**: reserva su cantidad entera **solo entre su fecha de inicio y fin**; ni lo expedido ni los pedidos la descuentan (se muestran para el seguimiento). Los pedidos del cliente en el periodo **suben todos, enteros, a P3** (sin límite de cantidad). **Propuesta de cantidad** a partir de la previsión. Pantalla comercial **en pestañas**; KPI de partes de carga con **días vista configurables** y **Ver detalle**.'],
], [2, 8]));
c.push(new Paragraph({ children: [new PageBreak()] }));
const POS_INDICE = c.length;
c.push(new Paragraph({ children: [new PageBreak()] }));

// 1
c.push(H1('1. Objetivo del algoritmo'));
c.push(P('El algoritmo asigna el stock disponible a tres tipos de demanda: partes de carga (notas), pedidos de venta y reservas de cliente. La finalidad es una reserva trazable, auditable y coherente con las prioridades operativas.'));
[
  'Conservar las reservas manuales P1 como prioridad máxima e inquebrantable.',
  'Eliminar únicamente las reservas automáticas anteriores al volver a ejecutar el algoritmo.',
  'Reservar primero las demandas urgentes P2. Si un pedido es urgente, todas sus partes de carga también lo son.',
  'Después, P3: los pedidos y partes de los clientes con reserva de cliente (todos los del periodo, enteros) y, al final, su stock de seguridad (cantidad de un material reservada al cliente para un periodo, aunque aún no tenga pedido).',
  'Aplicar el horizonte P4/P5 al resto de demandas.',
  'Mantener la preferencia de las partes de carga frente a los pedidos dentro de la misma prioridad.',
  'Repartir solo stock común (materiales MTS). El stock de un material MTO solo va al pedido para el que se fabricó.',
  'No consumir stock de materiales distintos ni generar stock negativo.',
  'Mantener la trazabilidad por lote, material, destino, prioridad, regla y cantidad reservada.',
].forEach(t => c.push(B(t)));

// 2
c.push(H1('2. Pantallas funcionales'));
c.push(P('Hay dos pantallas que comparten los mismos datos y el mismo algoritmo. Cuando una guarda algo, la otra se actualiza al momento.'));
c.push(tabla(['Pantalla', 'Bloque', 'Funcionalidad'], [
  ['Planificación', 'Pedidos', 'Alta, edición, listado y eliminación de pedidos: nº pedido, código de cliente, cliente, fechas de pedido y entrega, material, cantidad y check urgente P2 (sus partes de carga heredan la urgencia).'],
  ['Planificación', 'Partes de carga', 'Alta, edición, listado y eliminación de partes asociadas a un pedido: nº nota, fechas de creación y entrega, cantidad y check urgente P2.'],
  ['Planificación', 'Stock y reservas', 'Alta de stock (lote, material, fecha de notificación, tipo de fabricación del material y, si es MTO, el pedido para el que se fabricó), reserva manual P1, horizonte P4, ejecución del algoritmo, detalle de stock y detalle de reservas.'],
  ['Comercial', 'KPIs (cabecera)', 'KPIs del algoritmo (P1, P2, P3, botón Ejecutar y última ejecución) y KPIs de servicio (partes de carga a N días sin reserva completa, con días configurables y Ver detalle, y cobertura de la cartera). Debajo, el resto de la pantalla va en pestañas.'],
  ['Comercial', 'Pestaña P1 · P4/P5', 'Reserva a mano con filtros por cliente y material, cantidades en uds o palets y aviso de picos de palet. En la misma pestaña, la fecha de horizonte P4/P5.'],
  ['Comercial', 'Pestaña P2 Urgentes', 'Marcar partes de carga y pedidos como urgentes con filtros, y tabla de control de lo marcado.'],
  ['Comercial', 'Pestaña P3 Reserva de cliente', 'Alta del stock de seguridad (código, nombre, material, periodo, días a cubrir, meses de previsión, propuesta y cantidad), tabla con lo reservado, lo expedido y lo que hay en pedidos, y detalle de seguimiento.'],
  ['Comercial', 'Pestaña Cobertura por cliente', 'Uds pedidas, uds con stock, % de cobertura y urgentes sin cubrir por cliente.'],
  ['Comercial', 'Datos', 'Exportar e importar una copia de los datos y cargar datos de ejemplo.'],
], [2, 2.4, 6.6]));
c.push(NOTA('Las pantallas son un diseño: al integrarlas en el sistema, el maestro de materiales (MTS/MTO), las uds por palet, las expediciones y las previsiones vendrán informados desde el propio sistema.'));

// 3
c.push(H1('3. Entidades principales'));
c.push(tabla(['Entidad', 'Campos principales', 'Uso en el algoritmo'], [
  ['Pedido de venta', 'Nº pedido, código de cliente, cliente, fecha pedido, fecha entrega, material, cantidad, urgente.', 'Demanda del cliente. Se reserva como pedido solo si no tiene partes, o por el resto no cubierto por partes.'],
  ['Parte de carga / nota', 'Nº nota, pedido asociado, fecha creación, fecha entrega, cantidad, urgente.', 'Demanda operativa; va antes que los pedidos dentro de la misma prioridad. Usa el cliente y el material de su pedido.'],
  ['Stock (lote)', 'ID, lote, material, nombre, cantidad, fecha de notificación y, si el material es MTO, pedido para el que se fabricó.', 'Fuente de las reservas. Solo se consume stock del mismo material. La fecha de notificación decide qué lote es más antiguo.'],
  ['Maestro de materiales', 'Material y tipo de fabricación (MTS o MTO).', 'Un material MTO no tiene stock común. Un material que no está en el maestro es MTS.'],
  ['Reserva', 'Prioridad, modo (MANUAL/AUTO), lote, material, tipo y destino, cantidad, fecha de orden, regla.', 'Resultado del algoritmo o acción manual; permite auditar cada asignación.'],
  ['Reserva de cliente', 'Código de cliente, cliente, material, cantidad, desde, hasta, días a cubrir, meses de previsión, propuesta y origen de la cantidad (propuesta o a mano).', 'Stock de seguridad P3 para el cliente, aunque no tenga pedido. Además sube a P3 todos sus pedidos no urgentes con entrega en el periodo.'],
  ['Expedición', 'Fecha, albarán, código de cliente, cliente, material, cantidad.', 'La registra el sistema al expedir. Solo seguimiento: no descuenta.'],
  ['Previsión', 'Material, mes (AAAA-MM), cantidad.', 'Solo para proponer la cantidad del stock de seguridad; el algoritmo no la usa.'],
  ['Configuración', 'Horizonte P4, uds por palet de cada material, días vista del KPI de partes de carga.', 'El horizonte decide P4/P5. Las uds por palet y los días vista solo afectan a cómo se muestra la información.'],
], [2.1, 4, 4.4]));

// 4
c.push(H1('4. Prioridades funcionales'));
c.push(tabla(['Prioridad', 'Nombre', 'Cuándo aplica', 'Regla clave'], [
  ['P1', 'Manual', 'Reserva creada a mano por el usuario.', 'No se elimina ni se modifica al ejecutar el algoritmo. Máxima prioridad.'],
  ['P2', 'Urgente', 'Parte o pedido con el check urgente, y todas las partes de un pedido urgente.', 'Va antes que P3, P4 y P5, sin excepción de horizonte. Todos los urgentes valen lo mismo.'],
  ['P3', 'Reserva de cliente', 'Pedidos y partes no urgentes de un cliente con reserva vigente (mismo material, entrega en el periodo), todos y enteros, y su stock de seguridad.', 'Va después de P2 y antes de P4/P5. Primero los pedidos y partes del cliente, al final el stock de seguridad. Un urgente le puede quitar stock; un P4/P5 no.'],
  ['P4', 'Dentro de horizonte', 'Demandas no urgentes ni de reserva de cliente con entrega hasta la fecha de horizonte.', 'Partes primero, después pedidos; dentro de cada grupo, por fechas.'],
  ['P5', 'Fuera de horizonte', 'Demandas no urgentes ni de reserva de cliente con entrega posterior al horizonte, o si no hay horizonte.', 'Las partes van antes que los pedidos aunque su fecha sea posterior.'],
], [1.45, 1.9, 3.6, 3.6]));

// 5
c.push(H1('5. Regla P2: urgentes'));
[
  'Una parte de carga o un pedido es urgente si tiene marcado el check urgente.',
  '**Herencia:** si el pedido es urgente, todas sus partes de carga son urgentes, también las que se creen después. No hace falta marcarlas una a una.',
  'Una parte de carga puede ser urgente por sí sola aunque su pedido no lo sea.',
  'Todos los urgentes valen lo mismo. Entre ellos se ordena con los mismos criterios que en P4/P5: partes antes que pedidos, dentro de horizonte antes que fuera y, después, por fechas.',
  'Un urgente de un cliente con reserva de cliente sigue siendo P2 (no baja a P3).',
  'En la pantalla comercial, al marcar un pedido se marcan también sus partes, y al quitar la urgencia de un pedido se quita también la de sus partes. Antes de marcar, la pantalla avisa de a qué líneas se les quitará stock.',
].forEach(t => c.push(B(t)));

// 6
c.push(H1('6. Regla P3: reserva de cliente (stock de seguridad)'));
c.push(P('La reserva de cliente es un **stock de seguridad**: una cantidad de un material reservada a un cliente para un periodo (desde - hasta), aunque el cliente todavía no tenga pedido. Sustituye al antiguo P3 de clientes y referencias prioritarias, que ya no existe.'));
c.push(H2('6.1. Qué entra en P3'));
[
  '**Todos los pedidos y partes del cliente del periodo:** los no urgentes del mismo cliente y material con fecha de entrega dentro del periodo (desde - hasta) suben a P3, aunque por fecha fueran P4 o P5, **sin límite de cantidad**.',
  '**Los urgentes del cliente** siguen en P2 (van antes que P3).',
  '**Nunca se parte una parte de carga ni un pedido:** cada línea sube entera a P3 o, si no es del cliente o su entrega cae fuera del periodo, sigue entera con su prioridad.',
  '**El stock de seguridad:** la cantidad de la reserva, **entera**.',
  '**No se descuentan entre sí:** ni lo expedido ni los pedidos del cliente reducen el stock de seguridad. El cliente tiene reservados sus pedidos que han entrado en P3 y, además, su stock de seguridad.',
  'Dentro de P3 van primero las partes de carga, después los pedidos y al final el stock de seguridad: el pedido real se sirve antes que el colchón.',
].forEach(t => c.push(B(t)));
c.push(NOTA('**Por qué todos y sin límite de cantidad:** si solo subiera a P3 una parte de los pedidos del cliente (por ejemplo, hasta la cantidad de la reserva), podría haber pedidos de ese cliente sin stock en P4/P5 mientras hay material reservado para él mismo en P3 como stock de seguridad. Subiendo todos los del periodo, el pedido real del cliente siempre se sirve antes que su colchón. **No se parten líneas** porque una parte de carga es un camión y un pedido es un compromiso con el cliente: tener una mitad reservada y la otra no complica la carga y el seguimiento.', 'EAF2FA', AZUL2));
c.push(H2('6.2. Dónde se sitúa'));
[
  'Va **después** de las manuales (P1) y de los urgentes (P2): un urgente le puede quitar stock.',
  'Va **antes** de P4 y P5: un pedido normal no le puede quitar stock. Al revés sí: P3 se queda con el stock antes que los P4/P5 de cualquier cliente, aunque ya lo tuvieran asignado (nunca se lo quita a manuales ni a urgentes).',
  'Si no hay stock suficiente, se reserva lo que haya y el resto queda pendiente, sin error (en la pantalla comercial sale "Faltan X").',
  'Solo para materiales **MTS**. No se pueden crear reservas de cliente de materiales MTO; si existiera alguna, el algoritmo la ignora.',
].forEach(t => c.push(B(t)));
c.push(H2('6.3. Periodo y vigencia'));
[
  '**Solo reserva stock entre su fecha de inicio (desde) y su fecha de fin (hasta), ambas incluidas.** Antes de la fecha de inicio no bloquea stock; el día de inicio pasa a pedir su cantidad entera (al ejecutar el algoritmo ese día, la pantalla avisa de que el reparto no está al día). En la tabla de la pantalla comercial aparece como "Empieza el dd/mm".',
  'Sus pedidos y partes con entrega dentro del periodo suben a P3 aunque la reserva todavía no haya empezado (por ejemplo, un pedido de enero de una reserva de enero creada en diciembre ya es P3).',
  'El periodo desde - hasta decide qué pedidos y partes del cliente suben a P3 y qué expediciones salen en el seguimiento. **Solo cuenta el periodo, no el horizonte P4:** lo que tiene entrega dentro del periodo puede subir aunque esté fuera del horizonte, y lo que cae fuera del periodo no sube.',
  'Cada parte de carga y cada resto de pedido se mira por su propia fecha de entrega: la parte que cae dentro del periodo sube y el resto del mismo pedido, si cae fuera, no.',
  'Una reserva vencida (hasta anterior a hoy) ya no reserva nada ni sube pedidos a P3: desde el día siguiente a "hasta" su stock queda libre.',
].forEach(t => c.push(B(t)));
c.push(H2('6.4. Identificación del cliente'));
[
  'El cliente se reconoce por su **código de cliente**. Dos registros (pedido, reserva o expedición) son del mismo cliente si los dos tienen código y coincide, sin distinguir mayúsculas ni espacios al principio o al final.',
  'Así, "EMBALAJES LEVANTE" y "EMBALAJES LEVANTE S.L." con el mismo código son el mismo cliente.',
  'Si alguno de los dos no tiene código, se compara el nombre exacto.',
  'En la pantalla comercial se muestra siempre "código · nombre". Al escribir un código conocido en el alta de la reserva, el nombre se rellena solo.',
].forEach(t => c.push(B(t)));
c.push(H2('6.5. Cantidad: propuesta por previsión'));
[
  'La cantidad la decide el comercial. La pantalla propone una a partir de la **previsión mensual del material**.',
  'Propuesta = media mensual de la previsión en los **meses de previsión** elegidos (de 1 a 12, por defecto 3, empezando por el mes de "desde"; con 1, solo ese mes) / 30 × **días a cubrir** (por defecto 15).',
  'Si a alguno de esos meses le falta previsión, la media se hace con los meses que sí la tienen y la pantalla lo indica. Si no hay previsión, hay que indicar la cantidad a mano.',
  'El botón "Usar propuesta" la copia a la cantidad, que se puede cambiar. Se guardan los días, los meses, la propuesta y si la cantidad final fue la propuesta o una a mano.',
].forEach(t => c.push(B(t)));
c.push(NOTA('**Ejemplo:** previsión media de 30 uds/mes en los próximos 3 meses y 15 días a cubrir → propuesta de **15 uds** (30 / 30 × 15).', 'EAF7EE', '2E8B57'));
c.push(H2('6.6. Seguimiento'));
[
  'Para cada reserva vigente la pantalla muestra: **stock de seguridad** (la cantidad que metió comercial al crearla, que no cambia), **reservado cliente** (stock reservado ahora para ese cliente y material en P3: sus pedidos y partes del periodo más el stock de seguridad, con el desglose), **expedido** en el periodo (tabla de expediciones), **en pedidos** (pedidos y partes pendientes del periodo; cuánto reserva en P3 y cuánto es urgente en P2), stock asignado al stock de seguridad y estado.',
  'El botón "Seguimiento" lista las expediciones y los pedidos del periodo. Es solo información: no cambia el reparto.',
].forEach(t => c.push(B(t)));
c.push(NOTA('**Ejemplos con un stock de seguridad de 2.500 uds:** (1) un urgente de 1.500 y un pedido de 1.000 en el periodo: el urgente sigue en P2 y el pedido sube entero a P3. (2) Un pedido de 4.000 en el periodo: sube entero a P3. (3) Un pedido con entrega posterior a "hasta": sigue en P4/P5. En todos los casos la reserva pide además sus 2.500 enteras, al final de P3.', 'EAF7EE', '2E8B57'));
c.push(P('En la tabla de reservas de cliente, la columna "En pedidos" indica también cuántas uds de esos pedidos reservan en P3 y cuántas son urgentes (P2).'));

c.push(H2('6.7. Decisiones de negocio sobre la regla P3'));
c.push(tabla(['Punto', 'Efecto', 'Decisión'], [
  ['A. Tamaño de lo que sube a P3', 'Una reserva pequeña sube a P3 todos los pedidos del cliente en el periodo, sean del tamaño que sean.', 'Se acepta: suben todos, enteros y sin límite de cantidad. Limitarlo dejaría pedidos del cliente sin stock en P4/P5 con material reservado para él en P3 (apartado 6.1). Comercial controla qué reservas se crean. Queda como duda cómo acotarlo sin dejar material del cliente parado (apartado 18, punto 3).'],
  ['B. Stock bloqueado doble', 'El cliente tiene sus pedidos en P3 y, además, su stock de seguridad entero: con poco stock, los P4/P5 de otros clientes pueden quedarse sin nada.', 'Lo revisa comercial de forma manual; el algoritmo no lo corrige.'],
  ['C. Horizonte', 'Un pedido del cliente con entrega lejana podría pasar delante de pedidos P4 más cercanos de otros clientes.', 'Manda el periodo del stock de seguridad (inicio y fin): solo sube a P3 lo que tiene entrega entre esas fechas.'],
  ['D. Partes y pedido con fechas distintas', 'La parte de carga dentro del periodo sube y el resto del pedido, si su fecha cae fuera, no.', 'Es el comportamiento correcto: cada línea por su fecha.'],
], [2.3, 4, 3.7]));

// 7
c.push(H1('7. Expediciones'));
[
  'Las expediciones se registran **solas** en una tabla cuando el material se expide de verdad. Ya no se apuntan a mano.',
  'Cada expedición lleva fecha, albarán, código de cliente, cliente, material y cantidad.',
  '**Solo seguimiento:** desde la V12 las expediciones no descuentan del stock de seguridad. La pantalla muestra, en cada reserva, lo expedido al mismo cliente y material con fecha dentro de su periodo.',
  'Una expedición nueva no cambia el reparto, así que no hace falta volver a ejecutar el algoritmo por ella.',
].forEach(t => c.push(B(t)));
c.push(NOTA('**Importante para la integración:** cuando se expide un pedido (o una parte de carga), debe salir de la cartera pendiente o bajar su cantidad. Si no, seguiría reservando stock como pedido pendiente.'));

// 8
c.push(H1('8. Tratamiento de pedidos con partes de carga'));
c.push(P('Cuando un pedido tiene partes de carga, el algoritmo no reserva el pedido completo como una única demanda: genera una demanda por cada parte y, si queda diferencia, otra por el resto del pedido.'));
[
  'Cantidad pedido = cantidad total del pedido de venta.',
  'Cantidad partes = suma de las cantidades de todas sus partes de carga.',
  'Pendiente de carga = cantidad pedido − cantidad partes.',
  'Si el pendiente de carga es mayor que 0, se crea una demanda tipo PEDIDO por ese resto; si no, no se crea.',
  'Las partes no se limitan a la cantidad del pedido: si suman más, cada parte pide su cantidad.',
  'Las reservas contra partes se muestran separadas de las reservas contra el pedido o su resto.',
].forEach(t => c.push(B(t)));

// 9
c.push(H1('9. Clasificación de demandas'));
c.push(tabla(['Condición', 'Prioridad', 'Comentario'], [
  ['Reserva creada a mano por el usuario', 'P1', 'No forma parte de la ejecución automática; se conserva.'],
  ['Parte o pedido con el check urgente', 'P2', 'Prevalece sobre la reserva de cliente y el horizonte.'],
  ['Parte de carga de un pedido urgente', 'P2', 'Urgencia heredada, aunque la parte no tenga el check.'],
  ['Parte o pedido no urgente de un cliente con reserva vigente del mismo material y entrega en el periodo', 'P3', 'Entera y sin límite de cantidad. No descuenta del stock de seguridad.'],
  ['Stock de seguridad (reserva de cliente)', 'P3', 'Cantidad entera; va detrás de los pedidos y partes P3.'],
  ['Resto no urgente con entrega hasta el horizonte', 'P4', 'Dentro del horizonte configurado.'],
  ['Resto no urgente con entrega posterior al horizonte', 'P5', 'Fuera del horizonte configurado.'],
  ['Sin horizonte configurado y no P2/P3', 'P5', 'Se trata como automática general fuera de horizonte.'],
], [4.5, 1.2, 4.3]));

// 10
c.push(H1('10. Ordenación de las demandas automáticas'));
c.push(P('La lista de demandas se ordena con una clave estable y auditable. El grupo PARTE/PEDIDO se evalúa antes que el subcriterio de horizonte, para no romper la preferencia de las partes sobre los pedidos dentro de la misma prioridad.'));
c.push(...N([
  '**Prioridad** ascendente: P2 → P3 → P4 → P5 (P1 queda fuera porque es manual).',
  '**Grupo:** PARTE antes que PEDIDO o resto de pedido; dentro de P3, el stock de seguridad va el último.',
  '**Subcriterio de horizonte:** dentro antes que fuera.',
  '**Fecha de entrega** ascendente; en el stock de seguridad, su fecha "desde". Las líneas sin fecha van al final.',
  '**Fecha secundaria** ascendente: fecha de creación de la nota o fecha de pedido; en el stock de seguridad, su fecha "hasta".',
  '**Número de documento** como desempate; en el stock de seguridad, "Reserva" + código · nombre del cliente.',
]));
c.push(...CODIGO(['prioridad → grupo PARTE/PEDIDO/CLIENTE → horizonte → fecha entrega → fecha secundaria → documento']));
c.push(ESP());

// 11
c.push(H1('11. Stock MTS / MTO y elección de lote'));
c.push(H2('11.1. MTS y MTO a nivel de material'));
[
  'El tipo de fabricación se define en el **maestro de materiales**, no en cada lote.',
  '**MTS** (o material que no está en el maestro): stock común que se reparte entre todos según las prioridades.',
  '**MTO:** el material se fabrica contra pedido y no tiene stock común. Cada lote va solo al pedido para el que se fabricó y a sus partes de carga. Ningún otro pedido, urgente o reserva de cliente puede usarlo.',
  'Un lote de material MTO sin pedido es un error de planta: el algoritmo no lo reserva a nadie y no hace nada más.',
].forEach(t => c.push(B(t)));
c.push(H2('11.2. Elección de lote'));
[
  'La antigüedad del lote es su **fecha de notificación**; los lotes sin fecha van después, por ID de línea de stock.',
  'Para cada necesidad se elige el **lote que la cubra entera**, aunque sea más nuevo; si varios la cubren, el más antiguo. Así se evita partir una carga entre lotes.',
  'Si ninguno la cubre, se toma el más antiguo con stock y se repite la búsqueda con lo que falte.',
  'El material no caduca: la fecha de notificación solo decide qué lote sale primero.',
].forEach(t => c.push(B(t)));

// 12
c.push(H1('12. Consumo de stock y generación de reservas'));
[
  'Antes de ejecutar se eliminan las reservas automáticas existentes; las manuales P1 se mantienen y reducen el disponible.',
  'Se recorren las demandas en el orden del apartado 10.',
  'Para cada demanda: pendiente = cantidad de su destino − lo que ese destino ya tiene reservado (incluidas las manuales). Ninguna línea se parte: cada parte de carga y cada pedido (o resto de pedido) tiene un solo turno.',
  'Se buscan lotes del mismo material que la demanda pueda usar (apartado 11) y se reserva hasta cubrir el pendiente o agotar el stock.',
  'Nunca se reserva por encima del stock de un lote: no hay stock negativo.',
  'Si no hay stock suficiente, la demanda queda parcial o sin reserva.',
  'Una cantidad vacía, no numérica o negativa cuenta como 0.',
  'Cada reserva automática queda registrada con modo AUTO, prioridad, lote, material, destino, cantidad, fecha de orden y regla aplicada.',
].forEach(t => c.push(B(t)));

// 13
c.push(H1('13. Reserva manual P1'));
[
  'Se puede crear desde planificación (Stock y reservas) o desde la pantalla comercial, contra una parte de carga, un pedido sin partes o el resto de un pedido.',
  'No se elimina al ejecutar el algoritmo y reduce el stock disponible para el resto de prioridades. Solo se elimina o cambia a mano.',
  'En la pantalla comercial: filtros por cliente y material; solo se ofrecen lotes del mismo material (si es MTO, solo los fabricados para ese pedido); cantidad en uds o en palets; máximo lo que le falta a la línea y lo que admite el lote; aviso de picos de palet; y aviso, antes de guardar, de a qué líneas se les quitará stock.',
  'Una manual sobre un lote de otro material o sobre un lote que ya no existe se marca como "no válida": no cubre la línea y conviene liberarla.',
].forEach(t => c.push(B(t)));

// 14
c.push(H1('14. Pantalla comercial: KPIs, pestañas, palets y tablas'));
c.push(tabla(['Bloque', 'Indicador', 'Cálculo'], [
  ['KPIs del algoritmo', 'P1 · Reservado a mano', 'Palets reservados en reservas manuales (y nº de reservas y uds).'],
  ['KPIs del algoritmo', 'P2 · Urgentes sin cubrir', 'Partes y pedidos urgentes sin todo su stock, en número (sin cubrir / total) y en palets que faltan.'],
  ['KPIs del algoritmo', 'P3 · Reservado para clientes', 'Palets de stock de seguridad con stock asignado, frente al total de stock de seguridad de las reservas activas; y palets expedidos en sus periodos.'],
  ['KPIs del algoritmo', 'Ejecución', 'Botón Ejecutar algoritmo, fecha de la última ejecución y estado "Reparto al día" o "Pendiente de ejecutar".'],
  ['KPIs de servicio', 'Partes de carga a N días sin reserva completa', 'Partes sin reserva completa / partes totales con entrega en los próximos N días (incluye las de fecha ya pasada). N se elige en el propio KPI (por defecto 7) y se guarda. Muestra también los palets que faltan.'],
  ['KPIs de servicio', 'Cobertura de la cartera', 'Uds pedidas con stock reservado / uds pedidas (%).'],
], [2.2, 3, 4.8]));
c.push(ESP());
[
  '**Palets:** cada material tiene sus uds por palet; si aún no las tiene, se proponen 2.500. Las cantidades se pueden indicar en uds o en palets.',
  '**Picos de palet:** si una cantidad no es un número entero de palets, la pantalla avisa y ofrece dejarla en los palets completos o subir al siguiente.',
  '**Tabla de urgentes:** turno de reserva, documento, cliente, material, entrega, uds, uds con stock, cobertura, estado y notas (reserva manual, manual no válida).',
  '**Ver detalle (KPI de partes de carga):** tabla bajo los KPIs con parte de carga, fecha de entrega, cantidad pendiente (uds y palets), material, cliente (código · nombre), pedido asociado, prioridad y estado. Opción "Ver también las completas".',
  '**Pestañas:** debajo de los KPIs, P1 + Horizonte P4/P5, P2 Urgentes (con contador de urgentes sin cubrir), P3 Reserva de cliente (con contador de reservas sin todo su stock) y Cobertura por cliente. Se recuerda la última pestaña abierta.',
  '**Tabla de reservas de cliente:** cliente (código · nombre) y material, periodo, stock de seguridad (lo introducido, con días, meses de previsión y origen de la cantidad), reservado cliente (pedidos P3 + stock de seguridad con stock), expedido, en pedidos, stock asignado y estado.',
  '**Cobertura por cliente:** pedidos, uds pedidas, uds con stock, % de cobertura y urgentes sin cubrir; marca "P3" en los clientes con una reserva activa.',
  'Toda acción que mueve stock (reserva manual, marcar urgente, reserva de cliente) recalcula el reparto al momento y avisa antes a qué líneas se les quitará stock.',
].forEach(t => c.push(B(t)));

// 15
c.push(H1('15. Estados calculados'));
c.push(tabla(['Estado', 'Condición', 'Interpretación'], [
  ['Reservado', 'Reservado del destino ≥ cantidad de la demanda.', 'Cubierta completamente.'],
  ['Parcial', 'Reservado > 0 y < cantidad.', 'Cubierta en parte.'],
  ['Sin reserva', 'Reservado = 0.', 'No tiene stock asignado.'],
  ['Tiene partes', 'Pedido con una o más partes de carga.', 'Se evalúan sus partes y, si aplica, su resto.'],
  ['Cubre / Insuficiente / Sin pendiente', 'Disponible del material frente a su pendiente.', 'Si el stock libre del material cubre lo que falta.'],
  ['Reserva de cliente: Vencida', 'Hasta anterior a hoy.', 'Ya no reserva nada.'],
  ['Reserva de cliente: Empieza el dd/mm', 'Desde posterior a hoy.', 'Todavía no reserva stock; sus pedidos con entrega en el periodo ya son P3.'],
  ['Reserva de cliente: Material MTO', 'Reserva vigente de un material MTO.', 'No reserva nada.'],
  ['Reserva de cliente: Con stock / Faltan X', 'Stock asignado frente al stock de seguridad.', 'Si el stock de seguridad tiene stock detrás.'],
  ['Reparto al día / Pendiente de ejecutar', 'Si ejecutar ahora daría el mismo reparto que el guardado.', 'Avisa de que hay cambios sin aplicar (horizonte, pedidos, stock, etc.).'],
], [3, 3.5, 3.5]));

// 16
c.push(H1('16. Pseudocódigo funcional'));
c.push(...N([
  'Conservar las reservas manuales P1 y descartar las automáticas anteriores.',
  'Leer el horizonte P4, el maestro de materiales y las reservas de cliente vigentes.',
  'Para cada pedido con partes: una demanda por parte (urgente si lo es la parte o su pedido) y, si queda resto, una demanda PEDIDO por el resto.',
  'Para cada pedido sin partes: una demanda PEDIDO por la cantidad completa.',
  'Clasificar: urgente → P2; si no, por horizonte → P4/P5. Ordenar (apartado 10).',
  'Para cada reserva de cliente vigente de material MTS: subir enteros a P3 todos los pedidos y partes no urgentes del cliente y material con entrega en el periodo (los urgentes siguen en P2) y, si hoy ya ha llegado su fecha de inicio, añadir su stock de seguridad (cantidad entera) al final de P3. Calcular lo expedido y lo que hay en pedidos solo para el seguimiento.',
  'Volver a ordenar la lista.',
  'Recorrer las demandas: pendiente = cantidad − reservado del destino; elegir lotes usables del material (lote que cubre entero; si no, el más antiguo) y reservar hasta cubrir o agotar.',
  'Registrar cada reserva automática con prioridad, destino, lote, material, cantidad, fecha y regla.',
  'Guardar y mostrar los resultados en KPIs, tablas y detalle de reservas.',
]));

// 17
c.push(H1('17. Casos de validación'));
c.push(P('Datos del ejemplo del bloc de notas V12 (hoy = 12/05/2026; horizonte 20/05/2026), más los casos generales. Todos se han comprobado con las dos pantallas y con el bloc de notas.'));
c.push(tabla(['Caso', 'Datos', 'Resultado esperado'], [
  ['P1 se conserva', 'Lote con reserva manual previa.', 'La manual permanece y reduce el disponible.'],
  ['P2 antes que P3', 'Urgente y reserva de cliente del mismo material sin stock para ambos.', 'Reserva primero el urgente; a la reserva le falta stock.'],
  ['Urgencia heredada', 'Pedido urgente PV2 con la parte NC3 sin el check.', 'NC3 es P2.'],
  ['Partes antes que pedidos en P2', 'Parte urgente NC3 y pedido urgente PV6 con fecha anterior.', 'Reserva primero la parte.'],
  ['Pedido con partes y resto', 'PV2 de 8.000 uds con la parte NC3 de 3.000.', 'NC3 por 3.000 y resto de PV2 por 5.000.'],
  ['Lote que cubre entero', 'NC3 pide 3.000; lotes ST2 (3.000, más antiguo) y ST1 (12.000).', 'NC3 sale entera de ST2; NC2 (4.000) sale entera de ST1.'],
  ['Material MTO', 'ONDUPET-003 es MTO; lote ST4 fabricado para PV5; PV6 urgente del mismo material.', 'ST4 va entero a PV5; PV6 no recibe nada aunque sea urgente.'],
  ['Cliente por código', 'Reserva RC1 con código C002 y pedido PV3 de "EMBALAJES LEVANTE S.L." con código C002.', 'PV3 es del cliente de RC1.'],
  ['Pedido grande del cliente', 'RC1 de 4.000; PV3 de 6.000, no urgente, en el periodo (por fecha sería P5).', 'PV3 sube entero a P3 (sin límite de cantidad, no se parte).'],
  ['Urgente del cliente', 'PV4 urgente (1.000) del cliente de RC1.', 'Sigue en P2.'],
  ['Sin descuento', 'RC1 de 4.000 con 500 expedidas en el periodo y 7.000 en pedidos.', 'El stock de seguridad pide sus 4.000 enteras; expedido 500 y en pedidos 7.000 solo para el seguimiento.'],
  ['Orden dentro de P3', 'ST3 con 3.000: PV4 (P2) se lleva 1.000.', 'PV3 (P3) recibe 2.000 antes que el stock de seguridad de RC1, que se queda sin stock (faltan 4.000).'],
  ['Urgente y pedido del cliente', 'Reserva de 1.000; urgente del cliente de 1.000 y pedido de 500 en el periodo.', 'El urgente en P2 y el pedido en P3.'],
  ['Todos los del periodo', 'Reserva de 1.000; pedidos de 600, 600 y 600 con entrega en el periodo.', 'Los tres suben enteros a P3.'],
  ['Pedido y stock de seguridad', 'Reserva de 5.000 y pedido del cliente de 2.500 en el periodo; 6.000 en stock.', 'El pedido (P3) se sirve entero (2.500); el stock de seguridad recibe las 3.500 restantes.'],
  ['Fuera del periodo', 'Pedido del cliente con entrega posterior a "hasta".', 'No sube a P3: sigue en P4/P5.'],
  ['Stock de seguridad que aún no ha empezado', 'RC2 de 4.000 de un cliente sin pedidos, de junio; hoy es 12/05.', 'RC2 no reserva nada: las 3.000 uds que quedan tras los urgentes van al resto de PV1 (P4). Desde el 01/06 pedirá sus 4.000.'],
  ['Propuesta por previsión', 'Previsión 12.000 / 15.000 / 18.000 uds en 3 meses; 15 días a cubrir.', '3 meses: 7.500 uds; 2 meses: 6.750; 1 mes: 6.000.'],
  ['KPI a N días', 'Días vista del KPI de partes de carga cambiados de 7 a 20.', 'El KPI y el detalle pasan a las partes con entrega en los próximos 20 días.'],
  ['Reserva vencida', 'RC3 con hasta anterior a hoy.', 'No reserva nada.'],
  ['Reserva de material MTO', 'Reserva de cliente de un material MTO.', 'La pantalla no deja crearla; el algoritmo la ignora.'],
  ['Horizonte P4/P5', 'Demanda no urgente dentro y otra fuera del horizonte.', 'P4 y P5; en P5 la parte va antes que el pedido aunque su fecha sea posterior.'],
  ['Stock insuficiente', 'Demanda mayor que el stock.', 'Reserva parcial sin stock negativo.'],
], [2.4, 4, 3.6]));
c.push(NOTA('Además se comprueban de forma automática miles de escenarios aleatorios: lotes nunca por encima de su stock, lotes MTO solo para su pedido, partes de pedidos urgentes siempre P2, stock de seguridad pedido siempre entero, ninguna línea partida, todo lo no urgente del cliente en el periodo en P3, urgentes que siguen en P2, pedidos del cliente en P3 antes que su stock de seguridad, y el mismo reparto que la V11 cuando no hay reservas de cliente.', 'EAF2FA', AZUL2));

// 18
c.push(H1('18. Puntos pendientes de confirmar'));
c.push(P('No cambian el algoritmo hasta que se decidan. Los efectos de la regla P3 ya decididos están en el apartado 6.7. El antiguo punto 10 (reserva con "desde" futuro) ya está decidido: solo reserva entre su fecha de inicio y fin (apartado 6.3).', { keepNext: true }));
c.push(tabla(['Punto', 'Situación actual', 'Alternativa a valorar'], [
  ['1. Reservas dinámicas o congeladas', 'Cada ejecución recalcula todas las reservas automáticas: una línea puede perder su stock si entra algo más prioritario.', 'Que algunas reservas queden fijas una vez hechas (por ejemplo, una parte de carga ya preparada). Pendiente de confirmar con planta.'],
  ['2. Reparto cuando no hay stock para todos', 'Se completa cada línea por orden de prioridad y fecha antes de pasar a la siguiente.', 'Repartir en proporción entre las líneas o clientes del mismo nivel.'],
  ['3. Reserva de cliente pequeña', 'Todos los pedidos no urgentes del cliente con entrega en el rango suben a P3, aunque el stock de seguridad sea pequeño (una reserva de 1 palet puede priorizar todos sus pedidos del periodo).', 'A: los pedidos del cliente consumen su stock de seguridad (suben a P3 hasta su cantidad y el stock de seguridad reserva solo lo que no cubren). B: cupo + rescate (suben a P3 hasta la cantidad del stock de seguridad, que se mantiene entero, y si un pedido del cliente se queda sin stock en P4/P5 lo toma de su stock de seguridad). En ambas se evita tener material del cliente parado mientras un pedido suyo está sin stock.'],
], [2.6, 3.7, 3.7]));

// 19
c.push(H1('19. Reglas que no deben cambiarse sin validación'));
[
  'No eliminar ni modificar las reservas manuales P1 al ejecutar el algoritmo.',
  'No permitir que una reserva de cliente (P3) pase por delante de un urgente (P2).',
  'No permitir que un P4/P5 quite stock a una reserva de cliente ni a los pedidos P3 de ese cliente.',
  'No dejar fuera de P3 pedidos no urgentes del cliente con entrega en el periodo, ni subir a P3 pedidos con entrega fuera de su periodo.',
  'No reservar stock de seguridad antes de su fecha de inicio ni después de su fecha de fin.',
  'No partir nunca una parte de carga ni un pedido entre P3 y P4/P5.',
  'El stock de seguridad no se descuenta con expediciones ni pedidos.',
  'Las partes de un pedido urgente son siempre urgentes.',
  'No reservar pedidos completos si tienen partes, salvo por el resto pendiente de carga.',
  'No permitir que los pedidos pasen por delante de las partes dentro de la misma prioridad.',
  'No usar el stock de un material MTO para nada que no sea el pedido para el que se fabricó.',
  'No consumir stock de materiales distintos ni generar stock negativo.',
  'No generar reservas automáticas duplicadas sin limpiar las automáticas anteriores.',
].forEach(t => c.push(B(t)));

// 20
c.push(H1('20. Resumen ejecutivo'));
c.push(P('La lógica queda definida por una jerarquía clara: P1 manual se conserva siempre; P2 urgente se ejecuta antes que cualquier otra automática, y las partes de un pedido urgente heredan su urgencia; P3 recoge, para los clientes con reserva de cliente, todos sus pedidos no urgentes del periodo, enteros, y, al final, su stock de seguridad entero (sin descontar lo expedido ni los pedidos, que se muestran para el seguimiento); P4/P5 se calculan por horizonte para el resto. Dentro de cada prioridad, las partes de carga van antes que los pedidos, y la fecha ordena dentro del mismo tipo.'));
c.push(P('Solo se reparte stock común (MTS); el stock de los materiales MTO va únicamente al pedido para el que se fabricó. Para cada necesidad se elige el lote que la cubre entera y, a igualdad, el más antiguo. Los clientes se reconocen por su código. La cantidad del stock de seguridad se propone a partir de la previsión. Cada reserva queda registrada con la regla que la originó, de forma que el reparto es auditable en las dos pantallas.'));

c.splice(POS_INDICE, 0, new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: 'Índice', bold: true, size: 30, color: AZUL })] }),
  ...TITULOS.map(t => new Paragraph({ spacing: { after: 70 }, indent: { left: 200 }, children: [new TextRun({ text: t, size: 22 })] })));

// ======================================================================================
const doc = new Document({
  creator: 'Ondupet', title: 'Documento funcional del algoritmo de reservas de stock V12',
  styles: {
    default: { document: { run: { font: FONT, size: 21 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { font: FONT, size: 30, bold: true, color: AZUL }, paragraph: { spacing: { before: 320, after: 140 }, keepNext: true, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { font: FONT, size: 24, bold: true, color: AZUL2 }, paragraph: { spacing: { before: 200, after: 100 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: { config: [
    { reference: 'vinetas', levels: [
      { level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 280 } } } },
      { level: 1, format: LevelFormat.BULLET, text: '–', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 900, hanging: 280 } } } }] },
    { reference: 'numeros', levels: [
      { level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 500, hanging: 320 } } } }] },
  ] },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1418, bottom: 1418, left: 1418, right: 1418 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [
      new TextRun({ text: 'Algoritmo de reservas de stock · Ondupet · V12 · página ', size: 16, color: GRIS }),
      new TextRun({ children: [PageNumber.CURRENT], size: 16, color: GRIS })] })] }) },
    children: c,
  }],
});
Packer.toBuffer(doc).then(b => { fs.writeFileSync(SALIDA, b); console.log('Generado', SALIDA); });
