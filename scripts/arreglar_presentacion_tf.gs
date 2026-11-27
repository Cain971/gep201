function arreglarPresentacionIndividual() {
  var SHEET_ID = '1XGk13XxKvQJzPZFI7iV1LtBFMURh6HZV1O024r_zwAA';
  var ss = SpreadsheetApp.openById(SHEET_ID);
  var sh = ss.getSheetByName('Consolidacion');
  var N = 17;

  var yFormulas = [];
  for (var i = 0; i < N; i++) {
    var r = 4 + i;
    // COUNTIFS/SUMIFS y no SUMPRODUCT con "=": en Registro_Sesiones el código llega
    // como número (appendRow) y en Consolidacion!A es texto; la igualdad directa
    // nunca coincidía y Y quedaba vacía (corregido en el Sheet el 2026-11-27).
    var crit = 'Registro_Sesiones!$C:$C,"Modo 3",Registro_Sesiones!$E:$E,$A' + r;
    // Si no hay ninguna fila de Modo 3 para este alumno todavía, queda en blanco
    // (pendiente de sustentación). Si ya la tiene, toma esa nota directo — ya no
    // depende de Notas_Manuales!K (esa columna queda sin uso). Ojo: SUMA todas las
    // filas de Modo 3 del alumno; un envío repetido se suma.
    yFormulas.push(['=IF(COUNTIFS(' + crit + ')=0,"",SUMIFS(Registro_Sesiones!$I:$I,' + crit + '))']);
  }

  sh.getRange(4, 25, N, 1).setFormulas(yFormulas); // Y: TF Presentación Individual

  Logger.log('Presentación individual del TF ahora se toma directo de Modo 3 en Registro_Sesiones (columna Notas_Manuales K queda sin uso).');
}
