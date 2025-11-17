function onEdit(e) {
  // Verifica que el evento exista (no ejecutar manualmente)
  if (!e) return;

  const hoja = e.source.getActiveSheet();
  const rango = e.range;

  // ✅ Lista de hojas donde se aplicará el script
  const hojasPermitidas = ["SIN B 9/10", "CON B 9/10"]; // <-- cambia los nombres según tus hojas

  // Si la hoja editada no está en la lista, termina
  if (!hojasPermitidas.includes(hoja.getName())) return;

  // Columna "MOVIMIENTO" (C = 3)
  const columnaMovimiento = 3;

  // Columna "FECHA" (F = 6)
  const columnaFecha = 6;

  // Solo ejecutar si se edita la columna MOVIMIENTO
  if (rango.getColumn() !== columnaMovimiento) return;

  // Si se borra el valor del desplegable, limpiar la fecha
  if (rango.getValue() === "") {
    hoja.getRange(rango.getRow(), columnaFecha).clearContent();
    return;
  }

  // Si hay un nuevo valor, colocar la fecha actual
  hoja.getRange(rango.getRow(), columnaFecha)
    .setValue(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "dd/MM/yyyy"));
}
