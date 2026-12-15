// Genera el documento funcional del algoritmo de reservas de stock (Word).
// Uso:  node generar_doc_funcional_reservas.js
// Salida: Documento_funcional_algoritmo_reservas_stock_Ondupet_V11.docx
const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType, BorderStyle,
  AlignmentType, LevelFormat, HeadingLevel, Footer, PageNumber, PageBreak,
} = require('docx');

const SALIDA = 'Documento_funcional_algoritmo_reservas_stock_Ondupet_V11.docx';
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
c.push(new Paragraph({ spacing: { after: 600 }, children: [new TextRun({ text: 'Versión funcional V11 — 15/12/2026', size: 24, color: GRIS })] }));
c.push(NOTA('**Objetivo:** reservar el stock disponible contra partes de carga, pedidos de venta y reservas de cliente, respetando las reservas manuales P1, las urgencias P2, las reservas de cliente P3 y el horizonte P4/P5, con la regla operativa de que, a igualdad de prioridad, las partes de carga van antes que los pedidos.', 'EAF2FA', AZUL2));
c.push(P('Este documento sustituye a la versión funcional V7.2 (12/05/2026). Describe la lógica que hoy ejecutan las dos pantallas (planificación y comercial), que usan exactamente el mismo código, y el bloc de notas `algoritmo_reservas_Ondupet_V11_javascript.txt`.'));
c.push(H2('Historial de versiones'));
c.push(tabla(['Versión', 'Cambios funcionales'], [
  ['V7.2 (12/05/2026)', 'Base: P1 manual, P2 urgente, P3 por clientes y referencias prioritarias, P4/P5 por horizonte; partes antes que pedidos.'],
  ['V8', 'Mismo comportamiento que la V7.2 con el código revisado y validado contra los casos del documento.'],
  ['V9', 'Desaparece el P3 de clientes y referencias prioritarias. El **P3 pasa a ser la reserva de cliente**: una cantidad reservada a un cliente para un periodo, aunque no tenga pedido. Los lotes se consumen por fecha de notificación (el más antiguo primero). Nueva pantalla comercial.'],
  ['V10', 'Solo se reparte stock MTS. Se elige el **lote que cubre entera la necesidad** (si hay varios, el más antiguo). Las líneas sin fecha van al final. Las cantidades no válidas cuentan como 0.'],
  ['V11 (15/12/2026)', 'MTO definido **a nivel de material** (maestro de materiales). Las partes de carga de un pedido urgente **heredan la urgencia**. El cliente se reconoce por su **código**. Las expediciones llegan solas a una **tabla de expediciones**, que descuenta de las reservas de cliente.'],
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
  'Después, las reservas de cliente P3: cantidad de un material reservada a un cliente para un periodo, aunque aún no tenga pedido.',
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
  ['Comercial', 'KPIs', 'KPIs del algoritmo (P1, P2, P3, botón Ejecutar y última ejecución) y KPIs de servicio (partes de carga a 7 días sin reserva completa y cobertura de la cartera).'],
  ['Comercial', 'P1 Reserva manual', 'Reserva a mano con filtros por cliente y material, cantidades en uds o palets y aviso de picos de palet.'],
  ['Comercial', 'P2 Urgentes', 'Marcar partes de carga y pedidos como urgentes con filtros, y tabla de control de lo marcado.'],
  ['Comercial', 'P3 Reserva de cliente', 'Alta de reservas de cliente (código, nombre, material, periodo y cantidad), tabla de seguimiento y consulta de las expediciones que descuentan.'],
  ['Comercial', 'P4 · P5 Horizonte', 'Fecha de horizonte y explicación de P4/P5.'],
  ['Comercial', 'Cobertura por cliente', 'Uds pedidas, uds con stock, % de cobertura y urgentes sin cubrir por cliente.'],
  ['Comercial', 'Datos', 'Exportar e importar una copia de los datos y cargar datos de ejemplo.'],
], [2, 2.4, 6.6]));
c.push(NOTA('Las pantallas son un diseño: al integrarlas en el sistema, el maestro de materiales (MTS/MTO), las uds por palet y las expediciones vendrán informados desde el propio sistema.'));

// 3
c.push(H1('3. Entidades principales'));
c.push(tabla(['Entidad', 'Campos principales', 'Uso en el algoritmo'], [
  ['Pedido de venta', 'Nº pedido, código de cliente, cliente, fecha pedido, fecha entrega, material, cantidad, urgente.', 'Demanda del cliente. Se reserva como pedido solo si no tiene partes, o por el resto no cubierto por partes.'],
  ['Parte de carga / nota', 'Nº nota, pedido asociado, fecha creación, fecha entrega, cantidad, urgente.', 'Demanda operativa; va antes que los pedidos dentro de la misma prioridad. Usa el cliente y el material de su pedido.'],
  ['Stock (lote)', 'ID, lote, material, nombre, cantidad, fecha de notificación y, si el material es MTO, pedido para el que se fabricó.', 'Fuente de las reservas. Solo se consume stock del mismo material. La fecha de notificación decide qué lote es más antiguo.'],
  ['Maestro de materiales', 'Material y tipo de fabricación (MTS o MTO).', 'Un material MTO no tiene stock común. Un material que no está en el maestro es MTS.'],
  ['Reserva', 'Prioridad, modo (MANUAL/AUTO), lote, material, tipo y destino, cantidad, fecha de orden, regla.', 'Resultado del algoritmo o acción manual; permite auditar cada asignación.'],
  ['Reserva de cliente', 'Código de cliente, cliente, material, cantidad, desde, hasta.', 'Demanda P3: reserva stock para el cliente aunque no tenga pedido.'],
  ['Expedición', 'Fecha, albarán, código de cliente, cliente, material, cantidad.', 'La registra el sistema al expedir. Descuenta de la reserva de cliente.'],
  ['Configuración', 'Horizonte P4, uds por palet de cada material.', 'El horizonte decide P4/P5. Las uds por palet solo sirven para mostrar palets y avisar de picos.'],
], [2.1, 4, 4.4]));

// 4
c.push(H1('4. Prioridades funcionales'));
c.push(tabla(['Prioridad', 'Nombre', 'Cuándo aplica', 'Regla clave'], [
  ['P1', 'Manual', 'Reserva creada a mano por el usuario.', 'No se elimina ni se modifica al ejecutar el algoritmo. Máxima prioridad.'],
  ['P2', 'Urgente', 'Parte o pedido con el check urgente, y todas las partes de un pedido urgente.', 'Va antes que P3, P4 y P5, sin excepción de horizonte. Todos los urgentes valen lo mismo.'],
  ['P3', 'Reserva de cliente', 'Reserva de un cliente para un material MTS y un periodo; también la parte de sus pedidos y partes que la consumen.', 'Va después de P2 y antes de P4/P5. Un urgente le puede quitar stock; un P4/P5 no.'],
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
  'Un urgente también descuenta de la reserva de su cliente (si la tiene), pero sigue siendo P2.',
  'En la pantalla comercial, al marcar un pedido se marcan también sus partes, y al quitar la urgencia de un pedido se quita también la de sus partes. Antes de marcar, la pantalla avisa de a qué líneas se les quitará stock.',
].forEach(t => c.push(B(t)));

// 6
c.push(H1('6. Regla P3: reserva de cliente'));
c.push(P('La reserva de cliente es una cantidad de un material reservada a un cliente para un periodo (desde - hasta), aunque el cliente todavía no tenga pedido. Sustituye al antiguo P3 de clientes y referencias prioritarias, que ya no existe.'));
c.push(H2('6.1. Dónde se sitúa'));
[
  'Va **después** de las manuales (P1) y de los urgentes (P2): un urgente le puede quitar stock.',
  'Va **antes** de P4 y P5: un pedido normal no le puede quitar stock. Al revés sí: la reserva se queda con el stock antes que los P4/P5 de cualquier cliente, aunque ya lo tuvieran asignado (nunca se lo quita a manuales ni a urgentes).',
  'Si no hay stock suficiente, se reserva lo que haya y el resto queda pendiente, sin error (en la pantalla comercial sale "Faltan X").',
  'Solo para materiales **MTS**. No se pueden crear reservas de cliente de materiales MTO; si existiera alguna, el algoritmo la ignora.',
].forEach(t => c.push(B(t)));
c.push(H2('6.2. Periodo y vigencia'));
[
  'Bloquea stock desde el momento en que se crea hasta el día "hasta" incluido, aunque "desde" sea una fecha futura (punto pendiente de confirmar, ver apartado 18).',
  'El periodo desde - hasta decide qué expediciones, pedidos y partes del cliente la descuentan.',
  'Una reserva vencida (hasta anterior a hoy) ya no reserva nada: desde el día siguiente a "hasta" su stock queda libre.',
].forEach(t => c.push(B(t)));
c.push(H2('6.3. Identificación del cliente'));
[
  'El cliente se reconoce por su **código de cliente**. Dos registros (pedido, reserva o expedición) son del mismo cliente si los dos tienen código y coincide, sin distinguir mayúsculas ni espacios al principio o al final.',
  'Así, "EMBALAJES LEVANTE" y "EMBALAJES LEVANTE S.L." con el mismo código son el mismo cliente.',
  'Si alguno de los dos no tiene código, se compara el nombre exacto.',
  'En la pantalla comercial se muestra siempre "código · nombre". Al escribir un código conocido en el alta de la reserva, el nombre se rellena solo.',
].forEach(t => c.push(B(t)));
c.push(H2('6.4. Cómo se va descontando la reserva'));
c.push(...N([
  '**Lo ya expedido:** las expediciones del mismo cliente y material con fecha dentro del periodo (apartado 7).',
  '**Sus pedidos y partes:** los del mismo cliente y material con fecha de entrega dentro del periodo, en el mismo orden en que se reparte el stock (urgentes, luego P4, luego P5; partes antes que pedidos; por fecha).',
  '**Lo que queda** se reserva al cliente "sin pedido" (destino tipo CLIENTE).',
]));
[
  'Si la línea no es urgente, la parte que consume de la reserva **sube a P3**. Si pide más de lo que queda en la reserva, se divide en dos tramos: lo cubierto por la reserva (P3) y el resto con su prioridad normal (P4/P5).',
  'Si la línea es urgente, sigue siendo P2, pero también descuenta de la reserva para no contar dos veces el mismo stock.',
  'Si el cliente tiene varias reservas del mismo material, se aplica primero la que empieza antes (a igualdad, la que termina antes). Una misma línea puede descontar de más de una.',
].forEach(t => c.push(B(t)));
c.push(NOTA('**Ejemplo:** 5.000 uds reservadas − 500 expedidas en el periodo − 2.500 en pedidos del periodo = **2.000 uds sin pedido**, que se reservan para el cliente.', 'EAF7EE', '2E8B57'));

// 7
c.push(H1('7. Expediciones'));
[
  'Las expediciones se registran **solas** en una tabla cuando el material se expide de verdad. Ya no se apuntan a mano.',
  'Cada expedición lleva fecha, albarán, código de cliente, cliente, material y cantidad.',
  'Una reserva de cliente descuenta las expediciones del mismo cliente y material con fecha dentro de su periodo (desde y hasta incluidos). Una expedición sin fecha no cuenta en una reserva con periodo.',
  '**Cada expedición cuenta una sola vez.** Si dos reservas del cliente se solapan, se aplica primero a la que empieza antes, y solo lo que sobre pasa a la siguiente.',
  'En la pantalla comercial, el botón "Expediciones" de cada reserva muestra las expediciones que le afectan. Es solo consulta.',
].forEach(t => c.push(B(t)));
c.push(NOTA('**Importante para la integración:** cuando se expide un pedido (o una parte de carga), debe salir de la cartera pendiente o bajar su cantidad. Si no, esas uds se descontarían dos veces de la reserva del cliente (como expedición y como pedido) y la parte "sin pedido" saldría más baja de lo debido.'));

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
  ['Parte o pedido no urgente que consume una reserva de su cliente', 'P3', 'Solo la parte consumida; el resto mantiene su prioridad P4/P5.'],
  ['Lo que queda de una reserva de cliente sin pedido', 'P3', 'Va detrás de los pedidos y partes P3.'],
  ['Resto no urgente con entrega hasta el horizonte', 'P4', 'Dentro del horizonte configurado.'],
  ['Resto no urgente con entrega posterior al horizonte', 'P5', 'Fuera del horizonte configurado.'],
  ['Sin horizonte configurado y no P2/P3', 'P5', 'Se trata como automática general fuera de horizonte.'],
], [4.5, 1.2, 4.3]));

// 10
c.push(H1('10. Ordenación de las demandas automáticas'));
c.push(P('La lista de demandas se ordena con una clave estable y auditable. El grupo PARTE/PEDIDO se evalúa antes que el subcriterio de horizonte, para no romper la preferencia de las partes sobre los pedidos dentro de la misma prioridad.'));
c.push(...N([
  '**Prioridad** ascendente: P2 → P3 → P4 → P5 (P1 queda fuera porque es manual).',
  '**Grupo:** PARTE antes que PEDIDO o resto de pedido; dentro de P3, la reserva sin pedido va la última.',
  '**Subcriterio de horizonte:** dentro antes que fuera.',
  '**Fecha de entrega** ascendente; en la reserva sin pedido, su fecha "desde". Las líneas sin fecha van al final.',
  '**Fecha secundaria** ascendente: fecha de creación de la nota o fecha de pedido; en la reserva sin pedido, su fecha "hasta".',
  '**Número de documento** como desempate; en la reserva sin pedido, "Reserva" + código · nombre del cliente.',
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
  'Para cada demanda: pendiente = objetivo de su destino − lo que ese destino ya tiene reservado (incluidas las manuales). El objetivo es necesario porque una misma línea puede tener dos turnos (tramo P3 y resto P4/P5).',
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
c.push(H1('14. Pantalla comercial: KPIs, palets y tablas'));
c.push(tabla(['Bloque', 'Indicador', 'Cálculo'], [
  ['KPIs del algoritmo', 'P1 · Reservado a mano', 'Palets reservados en reservas manuales (y nº de reservas y uds).'],
  ['KPIs del algoritmo', 'P2 · Urgentes sin cubrir', 'Partes y pedidos urgentes sin todo su stock, en número (sin cubrir / total) y en palets que faltan.'],
  ['KPIs del algoritmo', 'P3 · Reservado para clientes', 'Palets reservados por el algoritmo como P3, y el mismo dato contando lo ya expedido en las reservas activas.'],
  ['KPIs del algoritmo', 'Ejecución', 'Botón Ejecutar algoritmo, fecha de la última ejecución y estado "Reparto al día" o "Pendiente de ejecutar".'],
  ['KPIs de servicio', 'Partes de carga a 7 días sin reserva completa', 'Partes con entrega en los próximos 7 días (o ya pasada) que no tienen todo su stock: número, palets que faltan y detalle.'],
  ['KPIs de servicio', 'Cobertura de la cartera', 'Uds pedidas con stock reservado / uds pedidas (%).'],
], [2.2, 3, 4.8]));
c.push(ESP());
[
  '**Palets:** cada material tiene sus uds por palet; si aún no las tiene, se proponen 2.500. Las cantidades se pueden indicar en uds o en palets.',
  '**Picos de palet:** si una cantidad no es un número entero de palets, la pantalla avisa y ofrece dejarla en los palets completos o subir al siguiente.',
  '**Tabla de urgentes:** turno de reserva, documento, cliente, material, entrega, uds, uds con stock, cobertura, estado y notas (reserva manual, manual no válida).',
  '**Tabla de reservas de cliente:** cliente (código · nombre) y material, periodo, reservado, expedido, en pedidos, sin pedido, stock de lo sin pedido y estado.',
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
  ['Reserva de cliente: Cubierta por pedidos y expediciones', 'Sin pedido = 0.', 'Toda la reserva la consumen expediciones y pedidos.'],
  ['Reserva de cliente: Con stock / Faltan X', 'Stock asignado a lo sin pedido frente a lo sin pedido.', 'Si lo reservado sin pedido tiene stock detrás.'],
  ['Reparto al día / Pendiente de ejecutar', 'Si ejecutar ahora daría el mismo reparto que el guardado.', 'Avisa de que hay cambios sin aplicar (horizonte, expediciones nuevas, etc.).'],
], [3, 3.5, 3.5]));

// 16
c.push(H1('16. Pseudocódigo funcional'));
c.push(...N([
  'Conservar las reservas manuales P1 y descartar las automáticas anteriores.',
  'Leer el horizonte P4, el maestro de materiales, las reservas de cliente vigentes y la tabla de expediciones.',
  'Para cada pedido con partes: una demanda por parte (urgente si lo es la parte o su pedido) y, si queda resto, una demanda PEDIDO por el resto.',
  'Para cada pedido sin partes: una demanda PEDIDO por la cantidad completa.',
  'Clasificar: urgente → P2; si no, por horizonte → P4/P5. Ordenar (apartado 10).',
  'Para cada reserva de cliente vigente de material MTS, en orden de "desde": descontar sus expediciones del periodo (cada una una sola vez), después sus pedidos y partes del periodo en el orden calculado; lo que queda es la demanda P3 "sin pedido".',
  'Subir a P3 la parte consumida de las líneas no urgentes (partiéndolas en dos tramos si hace falta) y volver a ordenar.',
  'Recorrer las demandas: pendiente = objetivo − reservado del destino; elegir lotes usables del material (lote que cubre entero; si no, el más antiguo) y reservar hasta cubrir o agotar.',
  'Registrar cada reserva automática con prioridad, destino, lote, material, cantidad, fecha y regla.',
  'Guardar y mostrar los resultados en KPIs, tablas y detalle de reservas.',
]));

// 17
c.push(H1('17. Casos de validación'));
c.push(P('Datos del ejemplo del bloc de notas V11 (hoy = 12/05/2026; horizonte 20/05/2026), más los casos generales. Todos se han comprobado con las dos pantallas y con el bloc de notas.'));
c.push(tabla(['Caso', 'Datos', 'Resultado esperado'], [
  ['P1 se conserva', 'Lote con reserva manual previa.', 'La manual permanece y reduce el disponible.'],
  ['P2 antes que P3', 'Urgente y reserva de cliente del mismo material sin stock para ambos.', 'Reserva primero el urgente; a la reserva le falta stock.'],
  ['Urgencia heredada', 'Pedido urgente PV2 con la parte NC3 sin el check.', 'NC3 es P2.'],
  ['Partes antes que pedidos en P2', 'Parte urgente NC3 y pedido urgente PV6 con fecha anterior.', 'Reserva primero la parte.'],
  ['Pedido con partes y resto', 'PV2 de 8.000 uds con la parte NC3 de 3.000.', 'NC3 por 3.000 y resto de PV2 por 5.000.'],
  ['Lote que cubre entero', 'NC3 pide 3.000; lotes ST2 (3.000, más antiguo) y ST1 (12.000).', 'NC3 sale entera de ST2; NC2 (4.000) sale entera de ST1.'],
  ['Material MTO', 'ONDUPET-003 es MTO; lote ST4 fabricado para PV5; PV6 urgente del mismo material.', 'ST4 va entero a PV5; PV6 no recibe nada aunque sea urgente.'],
  ['Cliente por código', 'Reserva RC1 con código C002 y pedido PV3 de "EMBALAJES LEVANTE S.L." con código C002.', 'PV3 descuenta de RC1.'],
  ['Expediciones del periodo', 'RC1 de 4.000 (mayo); expediciones de 500 (10/05) y 700 (15/04).', 'Solo cuentan 500: quedan 3.500 para pedidos.'],
  ['Urgente dentro de una reserva', 'PV4 urgente (1.000) del cliente de RC1.', 'Descuenta 1.000 de RC1 y sigue siendo P2.'],
  ['Tramo P3 y resto', 'PV3 de 6.000 consume 2.500 de RC1.', '2.500 suben a P3 y 3.500 siguen en P5.'],
  ['Reserva sin pedido', 'RC2 de 4.000 de un cliente sin pedidos; quedan 3.000 tras los urgentes.', 'RC2 recibe 3.000 (faltan 1.000); los P4/P5 del material se quedan sin stock.'],
  ['Reserva vencida', 'RC3 con hasta anterior a hoy.', 'No reserva nada.'],
  ['Reserva de material MTO', 'Reserva de cliente de un material MTO.', 'La pantalla no deja crearla; el algoritmo la ignora.'],
  ['Una expedición, dos reservas', 'Expedición de 1.500 y dos reservas solapadas del cliente de 1.000.', '1.000 a la primera reserva y 500 a la segunda.'],
  ['Horizonte P4/P5', 'Demanda no urgente dentro y otra fuera del horizonte.', 'P4 y P5; en P5 la parte va antes que el pedido aunque su fecha sea posterior.'],
  ['Stock insuficiente', 'Demanda mayor que el stock.', 'Reserva parcial sin stock negativo.'],
], [2.4, 4, 3.6]));
c.push(NOTA('Además se comprueban de forma automática miles de escenarios aleatorios: lotes nunca por encima de su stock, lotes MTO solo para su pedido, partes de pedidos urgentes siempre P2, expediciones contadas una sola vez y reservas de cliente que cuadran (expedido + en pedidos + sin pedido = reservado).', 'EAF2FA', AZUL2));

// 18
c.push(H1('18. Puntos pendientes de confirmar'));
c.push(P('No cambian el algoritmo hasta que se decidan.'));
c.push(tabla(['Punto', 'Situación actual', 'Alternativa a valorar'], [
  ['1. Reservas dinámicas o congeladas', 'Cada ejecución recalcula todas las reservas automáticas: una línea puede perder su stock si entra algo más prioritario.', 'Que algunas reservas queden fijas una vez hechas (por ejemplo, una parte de carga ya preparada). Pendiente de confirmar con planta.'],
  ['2. Reparto cuando no hay stock para todos', 'Se completa cada línea por orden de prioridad y fecha antes de pasar a la siguiente.', 'Repartir en proporción entre las líneas o clientes del mismo nivel.'],
  ['10. Reserva de cliente con "desde" futuro', 'Bloquea stock desde que se crea hasta "hasta".', 'Que solo bloquee stock a partir de su fecha "desde".'],
], [2.6, 3.7, 3.7]));

// 19
c.push(H1('19. Reglas que no deben cambiarse sin validación'));
[
  'No eliminar ni modificar las reservas manuales P1 al ejecutar el algoritmo.',
  'No permitir que una reserva de cliente (P3) pase por delante de un urgente (P2).',
  'No permitir que un P4/P5 quite stock a una reserva de cliente.',
  'Las partes de un pedido urgente son siempre urgentes.',
  'No reservar pedidos completos si tienen partes, salvo por el resto pendiente de carga.',
  'No permitir que los pedidos pasen por delante de las partes dentro de la misma prioridad.',
  'No usar el stock de un material MTO para nada que no sea el pedido para el que se fabricó.',
  'No contar dos veces una expedición ni descontar expediciones fuera del periodo de la reserva.',
  'No consumir stock de materiales distintos ni generar stock negativo.',
  'No generar reservas automáticas duplicadas sin limpiar las automáticas anteriores.',
].forEach(t => c.push(B(t)));

// 20
c.push(H1('20. Resumen ejecutivo'));
c.push(P('La lógica queda definida por una jerarquía clara: P1 manual se conserva siempre; P2 urgente se ejecuta antes que cualquier otra automática, y las partes de un pedido urgente heredan su urgencia; P3 reserva stock para un cliente y un periodo, descontando lo ya expedido (tabla automática de expediciones) y sus pedidos del periodo; P4/P5 se calculan por horizonte para el resto. Dentro de cada prioridad, las partes de carga van antes que los pedidos, y la fecha ordena dentro del mismo tipo.'));
c.push(P('Solo se reparte stock común (MTS); el stock de los materiales MTO va únicamente al pedido para el que se fabricó. Para cada necesidad se elige el lote que la cubre entera y, a igualdad, el más antiguo. Los clientes se reconocen por su código. Cada reserva queda registrada con la regla que la originó, de forma que el reparto es auditable en las dos pantallas.'));

c.splice(POS_INDICE, 0, new Paragraph({ spacing: { after: 200 }, children: [new TextRun({ text: 'Índice', bold: true, size: 30, color: AZUL })] }),
  ...TITULOS.map(t => new Paragraph({ spacing: { after: 70 }, indent: { left: 200 }, children: [new TextRun({ text: t, size: 22 })] })));

// ======================================================================================
const doc = new Document({
  creator: 'Ondupet', title: 'Documento funcional del algoritmo de reservas de stock V11',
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
      new TextRun({ text: 'Algoritmo de reservas de stock · Ondupet · V11 · página ', size: 16, color: GRIS }),
      new TextRun({ children: [PageNumber.CURRENT], size: 16, color: GRIS })] })] }) },
    children: c,
  }],
});
Packer.toBuffer(doc).then(b => { fs.writeFileSync(SALIDA, b); console.log('Generado', SALIDA); });
