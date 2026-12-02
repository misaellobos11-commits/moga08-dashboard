// Generador de informes Excel (.xlsx) a partir de lecturas sintéticas en RAM.
// No escribe en disco y no contiene ninguna credencial.
const ExcelJS = require('exceljs');
const MAX = 5000;
const COLUMNAS = [
  {header:'Fecha/hora UTC (ISO 8601)',key:'fechaISO',width:29},
  {header:'Ciclo',key:'ciclo',width:10},
  {header:'Estado de datos',key:'hayDatos',width:21},
  {header:'Plagas (insectos)',key:'plagas',width:19},
  {header:'Sector',key:'sector',width:12},
  {header:'Alarma preventiva',key:'alertaPreventiva',width:20},
  {header:'Alarma crítica',key:'alertaCritica',width:17},
  {header:'Solicitud de tratamiento',key:'tratamientoSimulado',width:27},
  {header:'Umbral preventivo',key:'umbralPreventivo',width:20},
  {header:'Umbral crítico',key:'umbralCritico',width:18},
  {header:'KPI máximo (insectos)',key:'kpiMaximo',width:24},
  {header:'KPI promedio (insectos)',key:'kpiPromedio',width:26},
  {header:'KPI alarmas críticas',key:'kpiAlarmasCriticas',width:23},
  {header:'KPI tiempo en alerta (%)',key:'kpiTiempoAlerta',width:27},
  {header:'KPI disponibilidad (%)',key:'kpiDisponibilidad',width:25}
];
function textoEstado(v) {
  return v === null || v === undefined ? 'Sin datos' : (v === true ? 'Sí' : 'No');
}
async function crearExcel(registros) {
  const datos = (Array.isArray(registros) ? registros : []).slice(-MAX);
  const wb = new ExcelJS.Workbook();
  wb.creator = 'MOGA08 - Dashboard público';
  wb.lastModifiedBy = 'Node-RED Cloud';
  wb.subject = 'Historial de detecciones sintéticas en Render';
  wb.created = new Date();
  const sh = wb.addWorksheet('Historial', {views:[{state:'frozen',ySplit:4}],properties:{defaultRowHeight:19}});
  sh.columns = COLUMNAS.map(c => ({key:c.key,width:c.width}));
  sh.mergeCells('A1:O1');
  sh.getCell('A1').value = 'MOGA08 · HISTORIAL DE DETECCIONES DE PLAGAS';
  sh.getCell('A1').font={name:'Aptos Display',size:17,bold:true,color:{argb:'FFFFFFFF'}};
  sh.getCell('A1').fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF236E48'}};
  sh.getCell('A1').alignment={vertical:'middle'};sh.getRow(1).height=36;
  sh.mergeCells('A2:O2');
  sh.getCell('A2').value = 'Origen: Node-RED Cloud, datos simulados; sin enlace a PLCSIM ni equipos físicos.';
  sh.getCell('A2').font={name:'Aptos',size:11,italic:true,color:{argb:'FF365D44'}};sh.getRow(2).height=25;
  sh.mergeCells('A3:O3');
  sh.getCell('A3').value = 'Generado: ' + new Date().toISOString() + ' | Registros incluidos: ' + datos.length + ' | Memoria temporal, máximo 5.000 ciclos';
  sh.getCell('A3').font={name:'Aptos',size:10,color:{argb:'FF4A6652'}};sh.getRow(3).height=24;
  const encabezado=sh.getRow(4);
  COLUMNAS.forEach((c,i) => {const cel=encabezado.getCell(i+1);cel.value=c.header;cel.font={name:'Aptos',bold:true,color:{argb:'FFFFFFFF'},size:10};cel.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF2D7652'}};cel.alignment={wrapText:true,vertical:'middle'};});
  encabezado.height=34;
  for(let n=0;n<datos.length;n++){
    const d=datos[n];
    const fila=sh.addRow({
      fechaISO: d.fechaISO || '',
      ciclo: Number.isFinite(d.ciclo)?d.ciclo:null,
      hayDatos: d.hayDatos?'Activo':'Interrupción simulada',
      plagas: Number.isFinite(d.plagas)?d.plagas:null,
      sector: Number.isFinite(d.sector)?d.sector:null,
      alertaPreventiva: textoEstado(d.alertaPreventiva),
      alertaCritica: textoEstado(d.alertaCritica),
      tratamientoSimulado: d.tratamientoSimulado===null?'Sin datos':(d.tratamientoSimulado>0?'Sector '+d.tratamientoSimulado:'No solicitado'),
      umbralPreventivo: d.umbralPreventivo,
      umbralCritico: d.umbralCritico,
      kpiMaximo: d.kpiMaximo,
      kpiPromedio: d.kpiPromedio,
      kpiAlarmasCriticas: d.kpiAlarmasCriticas,
      kpiTiempoAlerta: d.kpiTiempoAlerta,
      kpiDisponibilidad: d.kpiDisponibilidad
    });
    fila.height=19;
    if(n%2===1){fila.eachCell(c=>{c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FFF0F6F1'}};});}
    if(d.alertaCritica===true){fila.getCell(7).font={bold:true,color:{argb:'FFBC3232'}};}
  }
  if(datos.length)sh.autoFilter=`A4:O${datos.length+4}`;
  const resumen=wb.addWorksheet('Resumen', {views:[{state:'frozen',ySplit:2}]});
  resumen.columns=[{width:40},{width:27},{width:36}];
  resumen.mergeCells('A1:C1');resumen.getCell('A1').value='RESUMEN DE DATOS SIMULADOS';
  resumen.getCell('A1').font={bold:true,size:16,color:{argb:'FFFFFFFF'}};
  resumen.getCell('A1').fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF236E48'}};resumen.getRow(1).height=32;
  resumen.addRow(['Concepto','Valor','Nota']);
  const last=datos[datos.length-1]||{};
  const resumenRows=[
    ['Registros exportados',datos.length,'Últimos 5.000 ciclos como máximo'],
    ['Primera lectura (UTC)',datos.length?datos[0].fechaISO:'Sin registros',''],
    ['Última lectura (UTC)',last.fechaISO||'Sin registros',''],
    ['Máximo de plagas',last.kpiMaximo??'—','KPI sintético'],
    ['Promedio de lecturas',last.kpiPromedio??'—','KPI sintético'],
    ['Eventos críticos',last.kpiAlarmasCriticas??'—','KPI sintético'],
    ['Tiempo en alerta (%)',last.kpiTiempoAlerta??'—','KPI sintético'],
    ['Disponibilidad (%)',last.kpiDisponibilidad??'—','Disponibilidad de datos simulados'],
    ['Umbral preventivo',10,'Insectos por lectura'],
    ['Umbral crítico',20,'Insectos por lectura']
  ];
  resumenRows.forEach(row=>resumen.addRow(row));
  const h=resumen.getRow(2);h.eachCell(c=>{c.font={bold:true,color:{argb:'FFFFFFFF'}};c.fill={type:'pattern',pattern:'solid',fgColor:{argb:'FF2D7652'}};});
  resumen.getColumn(3).alignment={wrapText:true};
  resumen.addRow([]);
  resumen.addRow(['Importante','Esta descarga es manual.','Render Free puede reiniciar el servicio y borrar datos en memoria.']);
  resumen.addRow(['Periodo','Solo desde el último inicio.','No se recuperan ciclos anteriores a un reinicio.']);
  resumen.addRow(['Datos','Simulados','No son lecturas reales del PLC de TIA Portal.']);
  const salida=await wb.xlsx.writeBuffer();
  return Buffer.from(salida);
}
module.exports={crearExcel};
