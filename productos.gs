// Detalle por producto para la solapa "Productos" del dashboard.
// Lee la hoja BASE y devuelve [mes, cliente, producto, cajas, monto] por cada línea. No modifica nada.
function detalleProductos() {
  try {
    var hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('BASE');
    var rango = hoja.getDataRange();
    var valores = rango.getValues();
    var textos = rango.getDisplayValues();
    var cab = textos[0].map(function (t) { return t.trim().toUpperCase(); });
    var iCli = cab.indexOf('CLIENTE'), iProd = cab.indexOf('PRODUCTO'), iMonto = cab.indexOf('MONTO'),
        iCant = cab.indexOf('CANTIDAD'), iMes = cab.indexOf('MES');
    var res = [];
    for (var f = 1; f < valores.length; f++) {
      var cajas = Number(valores[f][iCant]) || 0;
      var prod = textos[f][iProd].trim();
      if (!prod || !cajas) continue;
      res.push([textos[f][iMes].trim(), textos[f][iCli].trim(), prod, cajas, Number(valores[f][iMonto]) || 0]);
    }
    return res;
  } catch (e) {
    return []; // si algo falla, el resto del dashboard sigue funcionando
  }
}
