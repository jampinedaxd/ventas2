function doGet(e) {
  const api = (e && e.parameter && e.parameter.api) ? e.parameter.api : '';

  if (api === 'resumenVentasHoy') {
    return ContentService
      .createTextOutput(JSON.stringify(getResumenVentasHoy_()))
      .setMimeType(ContentService.MimeType.JSON);
  }

  // ↓↓↓ deja aquí abajo tu return actual del HTML
  return HtmlService
    .createHtmlOutputFromFile('FormularioVentas')
    .setTitle('Registrar Venta')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
function _checkAndSetIdempKey_(key, resultado) {
  if (!key) return null;
  var props = PropertiesService.getScriptProperties();
  var pKey = 'idemp_' + key;
  var existing = props.getProperty(pKey);
  if (existing) {
    try { return JSON.parse(existing); } catch(e) { return null; }
  }
  if (resultado !== undefined) {
    try {
      props.setProperty(pKey, JSON.stringify(resultado));
      // Limpiar llaves viejas (guardamos solo las últimas 50)
      var allKeys = props.getKeys().filter(function(k){ return k.indexOf('idemp_') === 0; });
      if (allKeys.length > 50) {
        allKeys.slice(0, allKeys.length - 50).forEach(function(k){ try{ props.deleteProperty(k); }catch(e){} });
      }
    } catch(e) {}
  }
  return null;
}

const FOLDER_BOLETAS_ID = '1ZYQgPhxPe4nEe0vPa3twPFUZY8qSNZ0U';
function _toCLP_(v){
  // Deja solo dígitos: "$ 2.500", "2.500", "2,500", "2500" => 2500
  return Number(String(v || '').replace(/[^\d]/g, '')) || 0;
}

function _inventarioColumnMap_() {
  return { colQR:0, colNombre:1, colK:10, colL:11, colPrecioVenta:12, colImagen:13, colPrecioCompra:14 };
}

function subirPDFVenta(pdfDataUri, numeroVenta) {
  var folder = DriveApp.getFolderById(FOLDER_BOLETAS_ID);
  var base64 = pdfDataUri.split(',')[1];
  var blob = Utilities.newBlob(Utilities.base64Decode(base64), 'application/pdf', 'boleta_' + numeroVenta + '.pdf');
  var it = folder.getFilesByName('boleta_' + numeroVenta + '.pdf');
  while (it.hasNext()) it.next().setTrashed(true);
  var file = folder.createFile(blob);
  return { ok: true, url: file.getUrl(), id: file.getId() };
}

function getLinkBoleta(numeroVenta) {
  var folder = DriveApp.getFolderById(FOLDER_BOLETAS_ID);
  var it = folder.getFilesByName('boleta_' + numeroVenta + '.pdf');
  if (it.hasNext()) { var f = it.next(); return { ok: true, url: f.getUrl(), id: f.getId() }; }
  return { ok: false, error: 'No hay PDF guardado.' };
}
function _toYmd_(valor, tz) {
  if (!valor) return '';

  // Si ya es Date
  if (Object.prototype.toString.call(valor) === '[object Date]' && !isNaN(valor)) {
    return Utilities.formatDate(valor, tz, 'yyyy-MM-dd');
  }

  // Si viene como texto tipo "1/4/2026 10:36:53"
  const s = String(valor).trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  if (m) {
    const dd = Number(m[1]);
    const mm = Number(m[2]);
    const yyyy = Number(m[3]);
    return Utilities.formatString('%04d-%02d-%02d', yyyy, mm, dd);
  }

  // Último intento
  const d = new Date(s);
  if (!isNaN(d)) {
    return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  }

  return '';
}

function getResumenVentasHoy_() {
  try {
    const tz = Session.getScriptTimeZone() || 'America/Santiago';
    const hoyYmd = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
    const cache = CacheService.getScriptCache();
    const cacheKey = 'resumenVentasHoy:' + hoyYmd;

    const cached = cache.get(cacheKey);
    if (cached) return JSON.parse(cached);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const ventasUnicas = new Set();
    let totalValorPedido = 0;

    // ── REGISTROS (perfumes) ──
    const shReg = ss.getSheetByName('REGISTROS');
    if (shReg) {
      const lastRow = shReg.getLastRow();
      if (lastRow >= 2) {
        const data = shReg.getRange(2, 2, lastRow - 1, 7).getValues();
        for (let i = data.length - 1; i >= 0; i--) {
          const valorPedido = Number(data[i][0] || 0); // B
          const fechaReg    = data[i][5];              // G
          const numeroVenta = String(data[i][6] || '').trim(); // H

          const fechaYmd = _toYmd_(fechaReg, tz);
          if (!fechaYmd) continue;
          if (fechaYmd < hoyYmd) break;
          if (fechaYmd > hoyYmd) continue;

          if (numeroVenta) ventasUnicas.add(numeroVenta);
          totalValorPedido += valorPedido;
        }
      }
    }

    // ── VENTAJOYAS ──
    try {
      const shJoy = ss.getSheetByName('VentaJoyas');
      if (shJoy) {
        const lastRowJ = shJoy.getLastRow();
        if (lastRowJ >= 2) {
          // Columnas: A=Fecha, C=NumeroVenta, D=MontoJoya
          const dataJ = shJoy.getRange(2, 1, lastRowJ - 1, 4).getValues();
          for (let i = dataJ.length - 1; i >= 0; i--) {
            const fechaJ      = dataJ[i][0]; // A
            const numeroVenta = String(dataJ[i][2] || '').trim(); // C
            const montoJoya   = Number(dataJ[i][3] || 0); // D

            const fechaYmd = _toYmd_(fechaJ, tz);
            if (!fechaYmd) continue;
            if (fechaYmd < hoyYmd) break;
            if (fechaYmd > hoyYmd) continue;

            // Solo sumar el monto de joyas si este número de venta
            // NO está ya contado en REGISTROS (venta mixta)
            if (numeroVenta && !ventasUnicas.has(numeroVenta)) {
              ventasUnicas.add(numeroVenta);
            }
            totalValorPedido += montoJoya;
          }
        }
      }
    } catch(e) {
      Logger.log('Error leyendo VentaJoyas en resumen: ' + e);
    }

    const res = {
      ok: true,
      fecha: hoyYmd,
      cantidadVentas: ventasUnicas.size,
      totalValorPedido: Math.round(totalValorPedido)
    };

    cache.put(cacheKey, JSON.stringify(res), 20);
    return res;

  } catch (err) {
    return {
      ok: false,
      error: err && err.message ? err.message : String(err)
    };
  }
}
function reconstruirDetalleVenta(numeroVenta) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var hojaReg = ss.getSheetByName('Registros');
  var hojaInv = ss.getSheetByName('Inventario');
  var vals = hojaReg.getDataRange().getValues();
  var inv = hojaInv.getRange("A:N").getDisplayValues();
  var nV = Number(numeroVenta);
  if (!nV) return { ok:false, error:'numeroVenta invalido' };

  var byQR = {};
  for (var i = 1; i < inv.length; i++) {
    var qr = inv[i][0]; if (!qr) continue;
    var pvRaw = Number(String(inv[i][12]||'').replace(/[^\d]/g,''))||0;
    byQR[String(qr)] = { nombre:inv[i][1]||'', precio:pvRaw, k:inv[i][10]||'', l:inv[i][11]||'', img:inv[i][13]||'' };
  }

  var filas = [];
  for (var r = 1; r < vals.length; r++) { if (Number(vals[r][7]) === nV) filas.push(vals[r]); }

  var montoJoyas = 0;
  try {
    var hj = ss.getSheetByName('VentaJoyas');
    if (hj) { var jd = hj.getDataRange().getValues(); for (var j=1;j<jd.length;j++) { if (Number(jd[j][2])===nV) { montoJoyas=Number(jd[j][3]||0); break; } } }
  } catch(e){}

  if (!filas.length && !montoJoyas) return { ok:false, error:'No hay filas para ese numero de venta.' };

  var numeroCliente='', valorPedido=0, items=[];
  if (filas.length) {
    numeroCliente = String(filas[0][0]||'').replace(/^'/,'');
    filas.forEach(function(row){
      valorPedido += Number(row[1]||0);
      var qr=String(row[3]||''), nom=String(row[4]||''), cant=Number(row[5]||0);
      var inv2=byQR[qr]||null;
      items.push({ codigoQR:qr, nombreProducto:nom||(inv2?inv2.nombre:''), cantidad:cant,
        precioVenta:inv2?Number(inv2.precio||0):0,
        detalleExtra:inv2?((inv2.k&&inv2.l)?(inv2.k+' '+inv2.l):(inv2.k||inv2.l)):'',
        urlImagen:inv2?(inv2.img||''):'' });
    });
  }
  if (!numeroCliente && montoJoyas) {
    try { var hj2=ss.getSheetByName('VentaJoyas'); var jd2=hj2.getDataRange().getValues();
      for (var j2=1;j2<jd2.length;j2++) { if (Number(jd2[j2][2])===nV) { numeroCliente=String(jd2[j2][1]||'').replace(/^'/,''); break; } }
    } catch(e){}
  }

  return { ok:true, datos:{ numeroVenta:nV, numeroCliente:numeroCliente,
    valorPedido:Math.round(valorPedido)+montoJoyas, montoJoyas:montoJoyas,
    montoPerfumes:Math.round(valorPedido), qrLista:items } };
}

function subirFotoDrive(fotoDataUrl, numeroVenta) {
  var folder = DriveApp.getFolderById(FOLDER_BOLETAS_ID);
  var byteArray = Utilities.base64Decode(String(fotoDataUrl).split(',')[1]);
  var archivoBlob = Utilities.newBlob(byteArray, 'image/jpeg');
  var nombreArchivo = 'foto_venta_' + numeroVenta + '_' + new Date().getTime() + '.jpg';
  var archivo = folder.createFile(archivoBlob.setName(nombreArchivo));
  var urlImagen = archivo.getUrl();

  // Poner link en Registros (1 fila)
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Registros');
  var lastRow = hoja.getLastRow();
  if (lastRow >= 2) {
    var colH = hoja.getRange(2,8,lastRow-1,1).getValues();
    var nv = Number(numeroVenta);
    for (var i=0;i<colH.length;i++) { if (Number(colH[i][0])===nv) { hoja.getRange(i+2,9).setValue(urlImagen); break; } }
  }

  // Tambien poner link en VentaJoyas
  try {
    var hj = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('VentaJoyas');
    if (hj) { var lr=hj.getLastRow(); if (lr>=2) { var cc=hj.getRange(2,3,lr-1,1).getValues();
      for (var j=0;j<cc.length;j++) { if (Number(cc[j][0])===Number(numeroVenta)) { hj.getRange(j+2,5).setValue(urlImagen); break; } } } }
  } catch(e){}
  return { ok:true, url:urlImagen, id:archivo.getId() };
}

function buscarProductoYPrecio(qr) {
  var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Inventario');
  var mapa = _inventarioColumnMap_();
  var datos = hoja.getRange("A:O").getDisplayValues();
  var nombreProducto="Producto no encontrado", precioVenta=0, detalleExtra="", urlImagen="", precioCompra=0;
  for (var i=0;i<datos.length;i++) {
    if (String(datos[i][mapa.colQR])==String(qr)) {
      nombreProducto=datos[i][mapa.colNombre]||"";
      precioVenta=Number(String(datos[i][mapa.colPrecioVenta]||'').replace(/[^\d]/g,''))||0;
      var k=datos[i][mapa.colK]||"", l=datos[i][mapa.colL]||"";
      urlImagen=datos[i][mapa.colImagen]||"";
      precioCompra=Number(String(datos[i][mapa.colPrecioCompra]||'').replace(/[^\d]/g,''))||0;
      detalleExtra = k && l ? (k+' '+l) : (k||l); break;
    }
  }
  return [nombreProducto, precioVenta, detalleExtra, urlImagen, precioCompra];
}

function buscarProductos(query, limit) {
  try {
    var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Inventario');
    var datos = hoja.getRange("A:Z").getDisplayValues();
    var q = String(query||'').toLowerCase().replace(/\u00A0/g,' ').replace(/[\u200B-\u200D\uFEFF]/g,'').replace(/\s+/g,' ').trim();
    var lim = Number(limit||100), items = [];
    if (!q || q.length<2) return { ok:true, items:[] };
    for (var i=1;i<datos.length;i++) {
      var qr=datos[i][0]; if(!qr) continue;
      var nombreCaja=datos[i][1]||'', stock=datos[i][8]||'', k=datos[i][10]||'', l=datos[i][11]||'';
      var pvs=datos[i][12]||'', img=datos[i][13]||'', pcs=datos[i][14]||'', nc=datos[i][16]||'';
      var pv = _toCLP_(pvs);
var pc = _toCLP_(pcs);

      var texto=(qr+' '+nombreCaja+' '+nc+' '+k+' '+l).toLowerCase().replace(/\u00A0/g,' ').replace(/[\u200B-\u200D\uFEFF]/g,'').replace(/\s+/g,' ').trim();
      if (texto.indexOf(q)!==-1) {
        items.push({ codigoQR:qr, nombreProducto:nombreCaja, stock:stock, detalleExtra:(k&&l)?(k+' '+l):(k||l), precioVenta:pv, urlImagen:img, precioCompra:pc });
        if (items.length>=lim) break;
      }
    }
    return { ok:true, items:items };
  } catch(e) { return { ok:false, error:String(e) }; }
}

function marcarPedidoJuntado(numeroCliente) {
  var hp = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Preventas');
  var dp = hp.getDataRange().getValues();
  var ni = normalizarNumero(numeroCliente);
  for (var i=dp.length-1;i>=0;i--) {
    var ne = normalizarNumero(String(dp[i][0]));
    if (sonNumerosSimilares(ni,ne)) { hp.getRange(i+1,6).setValue("Pedido Juntado"); break; }
  }
}

function normalizarNumero(numero) { return numero.replace(/[^0-9]/g,'').replace(/^56/,'').replace(/^0+/,'').slice(-8); }

function sonNumerosSimilares(num1, num2) {
  if (num1.length!==8||num2.length!==8) return false;
  let d=0; for(let i=0;i<8;i++){if(num1[i]!==num2[i])d++;if(d>2)return false;} return true;
}
function _getOrCreateSheet_(ss, name, headers){
  var sh = ss.getSheetByName(name);
  if (!sh){
    sh = ss.insertSheet(name);
    if (headers && headers.length) sh.appendRow(headers);
  }
  return sh;
}

function _sumComisionesPorVendedor_(comisiones, tipo){
  var out = { Jam:0, Tais:0, Arlet:0 };
  (Array.isArray(comisiones)?comisiones:[]).forEach(function(c){
    if (!c) return;
    if (String(c.tipo) !== String(tipo)) return;
    var v = String(c.vendedor||'');
    var m = Math.floor(Number(c.monto||0));
    if (!m) return;
    if (!out[v]) out[v] = 0;
    out[v] += m;
  });
  return out;
}

function _sumByTipo_(arr, tipo){
  var t = 0;
  (Array.isArray(arr)?arr:[]).forEach(function(x){
    if (!x) return;
    if (String(x.tipo) !== String(tipo)) return;
    t += Math.floor(Number(x.monto||0));
  });
  return t;
}

function guardarVenta(datos) {
  // ── IDEMPOTENCIA: si esta llave ya fue procesada, devolver resultado anterior ──
  var idempKey = datos && datos._idempKey ? String(datos._idempKey) : null;
  if (idempKey) {
    var yaGuardado = _checkAndSetIdempKey_(idempKey, undefined);
    if (yaGuardado) {
      Logger.log('Idempotencia: venta ya guardada para llave ' + idempKey + ', retornando caché.');
      return yaGuardado;
    }
  }

  var lock = LockService.getScriptLock();
  var intentos=0, maxIntentos=10, obtenido=false;
  while(intentos<maxIntentos&&!obtenido){try{lock.waitLock(5000);obtenido=true;}catch(e){intentos++;}}
  if(!obtenido) return { error:"Otro usuario esta usando el sistema." };
  
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var hoja = ss.getSheetByName('Registros');

    // NUMERO DE VENTA: maximo entre Registros y VentaJoyas
    var maxR=0; var ulR=hoja.getLastRow(); if(ulR>1) maxR=Number(hoja.getRange(ulR,8).getValue())||0;
    var maxJ=0;
    try { var hj=ss.getSheetByName('VentaJoyas'); if(hj){ var ulJ=hj.getLastRow(); if(ulJ>1){
      var jns=hj.getRange(2,3,ulJ-1,1).getValues(); for(var jj=0;jj<jns.length;jj++){var nj=Number(jns[jj][0]||0);if(nj>maxJ)maxJ=nj;} } } } catch(e){}
    var numeroVenta = Math.max(maxR,maxJ)+1;

    if (!datos.forzar) {
  var ncNorm = _normTel8_(String(datos.numeroCliente || ''));
  var hoy = new Date(); hoy.setHours(0, 0, 0, 0);
  var manana = new Date(hoy); manana.setDate(manana.getDate() + 1);

  var dupMap = {};

  // Buscar en Registros
  var dupVals = hoja.getDataRange().getValues();
  for (var d = 1; d < dupVals.length; d++) {
    var dFecha = dupVals[d][6];
    var dFechaD = dFecha instanceof Date ? dFecha : new Date(dFecha);
    if (dFechaD < hoy || dFechaD >= manana) continue;
    var dCli = _normTel8_(String(dupVals[d][0] || ''));
    if (!ncNorm || !dCli || !sonNumerosSimilares(ncNorm, dCli)) continue;
    var dNV = Number(dupVals[d][7] || 0); if (!dNV) continue;
    if (!dupMap[dNV]) dupMap[dNV] = { nv: dNV, monto: 0 };
    dupMap[dNV].monto += Number(dupVals[d][1] || 0);
  }

  // Buscar en VentaJoyas
  try {
    var hjDup = ss.getSheetByName('VentaJoyas');
    if (hjDup) {
      var jdDup = hjDup.getDataRange().getValues();
      for (var jd2 = 1; jd2 < jdDup.length; jd2++) {
        var jFecha = jdDup[jd2][0];
        var jFechaD = jFecha instanceof Date ? jFecha : new Date(jFecha);
        if (jFechaD < hoy || jFechaD >= manana) continue;
        var jCli = _normTel8_(String(jdDup[jd2][1] || ''));
        if (!ncNorm || !jCli || !sonNumerosSimilares(ncNorm, jCli)) continue;
        var jNV2 = Number(jdDup[jd2][2] || 0); if (!jNV2) continue;
        if (!dupMap[jNV2]) dupMap[jNV2] = { nv: jNV2, monto: 0 };
        dupMap[jNV2].monto += Number(jdDup[jd2][3] || 0);
      }
    }
  } catch(e) {}

  var dupList = Object.keys(dupMap).map(function(k){ return dupMap[k]; });
  if (dupList.length > 0) {
    lock.releaseLock();
    return { duplicado: true, ventasExistentes: dupList };
  }
}
    var items = Array.isArray(datos.qrLista)?datos.qrLista:[];
    var montoJoyas = Math.floor(Number(datos.montoJoyas||0));
    var montoPerfumes = Math.floor(Number(datos.montoPerfumes||0));
    var comisiones = Array.isArray(datos.comisiones) ? datos.comisiones : [];
var armados    = Array.isArray(datos.armados) ? datos.armados : [];


    if (montoJoyas<=0 && items.length===0) return { error:'Sin items de perfumes ni monto de joyas.' };

    var sumaCantidad = 0;

    // REGISTROS (solo si montoPerfumes > 0 y hay items)
    if (montoPerfumes>0 && items.length>0) {
  var n = items.length;

  // ✅ NO redeclarar comisiones/armados aquí, ya vienen definidos arriba

  var totA = _sumByTipo_(armados, 'Perfumes'); 
  var totS = Math.floor(Number(datos.comSobranteTotal||0));

  var sumPerf = _sumComisionesPorVendedor_(comisiones, 'Perfumes');
  var comJamPerf   = Math.floor(sumPerf.Jam || 0);
  var comTaisPerf  = Math.floor(sumPerf.Tais || 0);
  var comArletPerf = Math.floor(sumPerf.Arlet || 0);

  var Lv=new Array(n).fill(0), Mv=new Array(n).fill(0);
  var bL=Math.floor(totA/n), bM=Math.floor(totS/n), aL=0, aM=0;
  for(var i=0;i<n;i++){Lv[i]=bL;aL+=bL;Mv[i]=bM;aM+=bM;}
  Lv[n-1]+=(totA-aL); Mv[n-1]+=(totS-aM);

  for(var i=0;i<n;i++){
    hoja.appendRow([
      "'"+datos.numeroCliente,
      montoPerfumes/n,
      comTaisPerf/n,
      items[i].codigoQR,
      items[i].nombreProducto,
      items[i].cantidad,
      new Date(),
      numeroVenta,
      "",
      comJamPerf/n,
      comArletPerf/n,
      Lv[i],
      Mv[i]
    ]);
    sumaCantidad += Number(items[i].cantidad||0);
  }
}



    // VENTAJOYAS (si montoJoyas > 0)
if (montoJoyas > 0) {
  try {
    var hj2 = ss.getSheetByName('VentaJoyas');
    if (!hj2) hj2 = ss.insertSheet('VentaJoyas');

    // ✅ asegurar headers (no romper si ya existe)
    var headers = ['Fecha','NumeroCliente','NumeroVenta','MontoJoya','FotoPedido',
                   'ComJamJoyas','ComTaisJoyas','ComArletJoyas','ArmadoJoyas'];
    var lastCol = hj2.getLastColumn();
    var firstRow = lastCol ? hj2.getRange(1,1,1,lastCol).getValues()[0] : [];
    if (!firstRow.some(function(x){ return String(x).trim() !== ''; })) {

      hj2.getRange(1,1,1,headers.length).setValues([headers]);
    } else if (firstRow.length < headers.length) {
      hj2.getRange(1, firstRow.length + 1, 1, headers.length - firstRow.length)
         .setValues([headers.slice(firstRow.length)]);
    }

    // ✅ sumar comisiones Joyas por vendedor + armado Joyas
    var sumJoy = _sumComisionesPorVendedor_(comisiones, 'Joyas');
    var comJamJoy   = Math.floor(sumJoy.Jam   || 0);
    var comTaisJoy  = Math.floor(sumJoy.Tais  || 0);
    var comArletJoy = Math.floor(sumJoy.Arlet || 0);

    var armadoJoy = Math.floor(_sumByTipo_(armados, 'Joyas') || 0);

    hj2.appendRow([
      new Date(),
      "'" + datos.numeroCliente,
      numeroVenta,
      montoJoyas,
      "",              // FotoPedido
      comJamJoy,
      comTaisJoy,
      comArletJoy,
      armadoJoy
    ]);

  } catch(e) {
    Logger.log('Error VentaJoyas: ' + e);
  }
}


    datos.numeroVenta = numeroVenta;
// Guardar DETALLE comisiones/armados (perfumes y joyas)
try{
  var shC = _getOrCreateSheet_(ss, 'ComisionesDetalle', ['Fecha','NumeroVenta','NumeroCliente','Vendedor','Tipo','Monto']);
  var shA = _getOrCreateSheet_(ss, 'ArmadosDetalle', ['Fecha','NumeroVenta','NumeroCliente','Tipo','Monto']);

  var now = new Date();
  (Array.isArray(datos.comisiones)?datos.comisiones:[]).forEach(function(c){
    if (!c) return;
    var m = Math.floor(Number(c.monto||0)); if (!m) return;
    shC.appendRow([now, numeroVenta, "'"+datos.numeroCliente, String(c.vendedor||''), String(c.tipo||''), m]);
  });

  (Array.isArray(datos.armados)?datos.armados:[]).forEach(function(a){
    if (!a) return;
    var m = Math.floor(Number(a.monto||0)); if (!m) return;
    shA.appendRow([now, numeroVenta, "'"+datos.numeroCliente, String(a.tipo||''), m]);
  });
}catch(e){
  Logger.log('Error guardando detalle comisiones/armados: '+e);
}

    // Foto pendiente
    try{var key='PEND_FOTO_NV_'+numeroVenta;var up=PropertiesService.getScriptProperties().getProperty(key);
      if(up){
        if(montoPerfumes>0&&items.length>0){var lr2=hoja.getLastRow();var v2=hoja.getRange(2,1,lr2-1,9).getValues();var pg=0;
          for(var x=v2.length-1;x>=0;x--){var nr=Number(v2[x][7]||0);if(nr===numeroVenta){hoja.getRange(x+2,9).setValue(up);pg++;}else if(pg>0)break;}}
        if(montoJoyas>0){try{var hjj=ss.getSheetByName('VentaJoyas');if(hjj){var lrj=hjj.getLastRow();if(lrj>=2){var ccj=hjj.getRange(2,3,lrj-1,1).getValues();
          for(var jk=ccj.length-1;jk>=0;jk--){if(Number(ccj[jk][0])===numeroVenta){hjj.getRange(jk+2,5).setValue(up);break;}}}}}catch(e){}}
        PropertiesService.getScriptProperties().deleteProperty(key);}}catch(e){}

        // Limpiar caché del resumen del día para que la app vea el cambio al tiro
    try {
      const tz = Session.getScriptTimeZone() || 'America/Santiago';
      const hoyYmd = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
      CacheService.getScriptCache().remove('resumenVentasHoy:' + hoyYmd);
    } catch (e) {
      Logger.log('No se pudo limpiar cache resumenVentasHoy: ' + e);
    }

    // ── Guardar resultado en caché de idempotencia ──
    if (idempKey) {
      _checkAndSetIdempKey_(idempKey, datos);
    }
    return datos;
  } finally { lock.releaseLock(); }
}

function limpiarFormulario() {
  try {
    var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Formulario');
    if (hoja) hoja.getRange("A2:D10").clearContent();
  } catch(e){}
}

function obtenerNumeroVenta() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(); var h=ss.getSheetByName('Registros');
  var mr=0; var ul=h.getLastRow(); if(ul>1) mr=Number(h.getRange(ul,8).getValue())||0;
  var mj=0;
  try{var hj=ss.getSheetByName('VentaJoyas');if(hj){var ulj=hj.getLastRow();if(ulj>1){
    var jns=hj.getRange(2,3,ulj-1,1).getValues();for(var j=0;j<jns.length;j++){var nj=Number(jns[j][0]||0);if(nj>mj)mj=nj;}}}}catch(e){}
  return Math.max(mr,mj)+1;
}

function _normTel8_(s){ return String(s||'').replace(/[^0-9]/g,'').replace(/^56/,'').replace(/^0+/,'').slice(-8); }

function buscarVentas(params) {
  try {
    params=params||{}; var ss=SpreadsheetApp.getActiveSpreadsheet();
    var sh=ss.getSheetByName('Registros'); var values=sh.getDataRange().getValues();
    var telQ=_normTel8_(params.numeroCliente||''), nvQ=Number(params.numeroVenta||0);
    var d1=params.desde?new Date(params.desde+'T00:00:00'):null, d2=params.hasta?new Date(params.hasta+'T23:59:59'):null;
    var map={};

    for(var i=1;i<values.length;i++){
      var row=values[i]; var nc=String(row[0]||''), vp=Number(row[1]||0), cant=Number(row[5]||0), fecha=row[6], nv=Number(row[7]||0);
      if(!nv) continue; if(nvQ&&nv!==nvQ) continue;
      if(telQ){var tr=_normTel8_(nc);if(!tr||tr.length!==8||telQ.length!==8)continue;if(!sonNumerosSimilares(telQ,tr))continue;}
      if(d1||d2){var f=fecha instanceof Date?fecha:new Date(fecha);if(d1&&f<d1)continue;if(d2&&f>d2)continue;}
      if(!map[nv]) map[nv]={numeroVenta:nv,numeroCliente:nc,fecha:(fecha instanceof Date?fecha:new Date(fecha)),totalPedido:0,totalCant:0,filas:0,tieneJoyas:false,montoJoyas:0};
      map[nv].totalPedido+=vp; map[nv].totalCant+=cant; map[nv].filas+=1;
      var f2=(fecha instanceof Date?fecha:new Date(fecha)); if(f2<map[nv].fecha) map[nv].fecha=f2;
    }

    // VentaJoyas
    try{var hj=ss.getSheetByName('VentaJoyas');if(hj){var jv=hj.getDataRange().getValues();
      for(var j=1;j<jv.length;j++){var jr=jv[j],jf=jr[0],jc=String(jr[1]||''),jn=Number(jr[2]||0),jm=Number(jr[3]||0);
        if(!jn)continue;if(nvQ&&jn!==nvQ)continue;
        if(telQ){var tj=_normTel8_(jc);if(!tj||tj.length!==8||telQ.length!==8)continue;if(!sonNumerosSimilares(telQ,tj))continue;}
        if(d1||d2){var fj=jf instanceof Date?jf:new Date(jf);if(d1&&fj<d1)continue;if(d2&&fj>d2)continue;}
        if(!map[jn]) map[jn]={numeroVenta:jn,numeroCliente:jc,fecha:(jf instanceof Date?jf:new Date(jf)),totalPedido:0,totalCant:0,filas:0,tieneJoyas:false,montoJoyas:0};
        map[jn].tieneJoyas=true;map[jn].montoJoyas=jm;map[jn].totalPedido+=jm;}}}catch(e){}

    var items=Object.keys(map).map(function(k){var it=map[k];return{numeroVenta:it.numeroVenta,numeroCliente:it.numeroCliente,
      fechaIso:Utilities.formatDate(it.fecha,Session.getScriptTimeZone(),"yyyy-MM-dd HH:mm"),
      totalPedido:Math.round(it.totalPedido),totalCant:it.totalCant,tieneJoyas:it.tieneJoyas,montoJoyas:it.montoJoyas};
    }).sort(function(a,b){return b.numeroVenta-a.numeroVenta;});
    var lim=Number(params.limit||50); if(items.length>lim) items=items.slice(0,lim);
    return {ok:true,items:items};
  } catch(e){ return {ok:false,error:String(e)}; }
}

function getInventarioMiniMap() {
  var ss=SpreadsheetApp.getActiveSpreadsheet(); if(!ss) return {ok:false,error:'No hay ActiveSpreadsheet'};
  var sheets=ss.getSheets(), sh=null;
  for(var i=0;i<sheets.length;i++){if(String(sheets[i].getName()||'').trim().toLowerCase()==='inventario'){sh=sheets[i];break;}}
  if(!sh) return {ok:false,error:'No encontre hoja Inventario'};
  var lastRow=sh.getLastRow(); if(lastRow<2) return {ok:true,count:0,map:{}};
  var data=sh.getRange(2,1,lastRow-1,15).getDisplayValues(); var map={}, count=0;
  for(var r=0;r<data.length;r++){
    var row=data[r]; var qr=String(row[0]||'').trim(); if(!qr) continue;
    var nombre=row[1]||'',k=row[10]||'',l=row[11]||'';
    var pvStr=String(row[12]||'').replace(/[^\d]/g,'');
    var pcStr=String(row[14]||'').replace(/[^\d]/g,'');
    var pv=Number(pvStr)||0;
    var pc=Number(pcStr)||0;
    var img=row[13]||'';
    map[qr]=[nombre,pv,(k&&l)?(k+' '+l):(k||l),img,pc]; count++;
  }
  return {ok:true,count:count,map:map};
}
