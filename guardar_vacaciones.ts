/**
 * Office Script para Excel Web: "Guardar Vacaciones"
 *
 * Lee la tarjeta de la hoja "Registrar_Vacaciones" (D8, D11, F11, D15),
 * guarda el registro en la primera fila libre de "Registro_Datos" (TablaVacaciones)
 * y añade la nota como comentario flotante en los días laborables correspondientes
 * de la hoja "Calendario_2027".
 */
function main(workbook: ExcelScript.Workbook) {
  const wsForm = workbook.getWorksheet("Registrar_Vacaciones");
  const wsReg = workbook.getWorksheet("Registro_Datos");
  const wsCal = workbook.getWorksheet("Calendario_2027");
  const wsCfg = workbook.getWorksheet("Config_Festivos");

  if (!wsForm || !wsReg || !wsCal || !wsCfg) {
    throw new Error("Falta alguna de las hojas requeridas del libro Vacaciones_2027.");
  }

  const statusCell = wsForm.getRange("D20");
  const setStatus = (msg: string, isError: boolean) => {
    statusCell.setValue(msg);
    statusCell.getFormat().getFont().setColor(isError ? "#DC2626" : "#15803D");
  };

  // 1. Leer valores del formulario
  const empleado = String(wsForm.getRange("D8").getValue() ?? "").trim();
  const fechaInicioRaw = wsForm.getRange("D11").getValue();
  const fechaFinRaw = wsForm.getRange("F11").getValue();
  const nota = String(wsForm.getRange("D15").getValue() ?? "").trim();

  // 2. Validar datos
  if (!empleado) {
    setStatus("⚠ Selecciona un empleado antes de guardar.", true);
    return;
  }
  if (typeof fechaInicioRaw !== "number" || typeof fechaFinRaw !== "number") {
    setStatus("⚠ Introduce fechas válidas en Desde y Hasta (ej. 04/01/2027).", true);
    return;
  }

  const SERIAL_2027_START = 46388; // 2027-01-01
  const SERIAL_2027_END = 46752;   // 2027-12-31
  const fechaInicio = Math.floor(fechaInicioRaw);
  const fechaFin = Math.floor(fechaFinRaw);

  if (fechaInicio < SERIAL_2027_START || fechaFin > SERIAL_2027_END) {
    setStatus("⚠ Las fechas deben estar dentro del año 2027.", true);
    return;
  }
  if (fechaFin < fechaInicio) {
    setStatus("⚠ La fecha Hasta debe ser igual o posterior a la fecha Desde.", true);
    return;
  }

  // 3. Buscar empleado y su calendario ("ES" o "CO") en Config_Festivos!F2:H30
  const cfgEmps = wsCfg.getRange("F2:H30").getValues();
  let empIdx = -1;
  let pais = "ES";
  for (let i = 0; i < cfgEmps.length; i++) {
    if (String(cfgEmps[i][0] ?? "").trim() === empleado) {
      empIdx = i;
      pais = String(cfgEmps[i][2] ?? "ES").trim().toUpperCase();
      break;
    }
  }
  if (empIdx === -1) {
    setStatus("⚠ El empleado no existe en la hoja Config_Festivos.", true);
    return;
  }

  // 4. Buscar la primera fila vacía en Registro_Datos!A2:A500
  const regEmps = wsReg.getRange("A2:A500").getValues();
  let targetRow = -1;
  for (let i = 0; i < regEmps.length; i++) {
    if (String(regEmps[i][0] ?? "").trim() === "") {
      targetRow = i + 2;
      break;
    }
  }
  if (targetRow === -1) {
    setStatus("⚠ No quedan filas libres en Registro_Datos (máx. 500).", true);
    return;
  }

  // 5. Escribir el registro en Registro_Datos (dejando intacta la fórmula en col D)
  wsReg.getRange(`A${targetRow}:C${targetRow}`).setValues([
    [empleado, fechaInicio, fechaFin],
  ]);
  wsReg.getRange(`E${targetRow}`).setValue(nota);

  // 6. Cargar festivos del país del empleado para no poner notas en festivos ni findes
  const festivosRange = pais === "CO" ? "C2:C25" : "A2:A25";
  const festivosVals = wsCfg.getRange(festivosRange).getValues();
  const festivosSet = new Set<number>();
  for (const row of festivosVals) {
    if (typeof row[0] === "number") {
      festivosSet.add(Math.floor(row[0]));
    }
  }

  // 7. Añadir/actualizar nota flotante en cada día laborable de Calendario_2027
  let diasLaborables = 0;
  const calRowIdx = empIdx + 5; // Fila 6 de Excel = índice 5 (0-based, fila 5 es Eventos)
  const excelEpochUtc = Date.UTC(1899, 11, 30);

  for (let serial = fechaInicio; serial <= fechaFin; serial++) {
    const dt = new Date(excelEpochUtc + serial * 86400000);
    const dow = dt.getUTCDay(); // 0 = domingo, 6 = sábado
    if (dow === 0 || dow === 6 || festivosSet.has(serial)) {
      continue;
    }
    diasLaborables++;

    if (nota && calRowIdx < 25) {
      const colIdx = (serial - SERIAL_2027_START) + 3; // Columna D = índice 3 (0-based)
      const cell = wsCal.getCell(calRowIdx, colIdx);
      const textoComentario = `${empleado}: ${nota}`;

      try {
        const existing = wsCal.getCommentByCell(cell);
        existing.setContent(textoComentario);
      } catch {
        workbook.addComment(cell, textoComentario, ExcelScript.ContentType.plain);
      }
    }
  }

  // 7b. Sincronizar notas de Eventos_Empresa (Config_Festivos!J2:K25) en la fila 5 del calendario
  const eventosVals = wsCfg.getRange("J2:K25").getValues();
  for (const row of eventosVals) {
    if (typeof row[0] === "number" && row[1]) {
      const evSerial = Math.floor(row[0]);
      if (evSerial >= SERIAL_2027_START && evSerial <= SERIAL_2027_END) {
        const evColIdx = (evSerial - SERIAL_2027_START) + 3;
        const evCell = wsCal.getCell(4, evColIdx); // Fila 5 = índice 4 (0-based)
        const evTexto = `Evento: ${String(row[1]).trim()}`;
        try {
          const existingEv = wsCal.getCommentByCell(evCell);
          existingEv.setContent(evTexto);
        } catch {
          workbook.addComment(evCell, evTexto, ExcelScript.ContentType.plain);
        }
      }
    }
  }

  // 8. Limpiar campos del formulario (reiniciando fechas a 01-ene-2027 para mantener el doble clic)
  wsForm.getRange("D8").clear(ExcelScript.ClearApplyTo.contents);
  wsForm.getRange("D11").setValue(SERIAL_2027_START);
  wsForm.getRange("F11").setValue(SERIAL_2027_START);
  wsForm.getRange("D15").clear(ExcelScript.ClearApplyTo.contents);

  const fmtDate = (s: number) => {
    const d = new Date(excelEpochUtc + s * 86400000);
    const dd = String(d.getUTCDate()).padStart(2, "0");
    const mm = String(d.getUTCMonth() + 1).padStart(2, "0");
    return `${dd}/${mm}/${d.getUTCFullYear()}`;
  };

  setStatus(
    `✔ Guardado: ${empleado} (${fmtDate(fechaInicio)} al ${fmtDate(fechaFin)} · ${diasLaborables} días laborables)`,
    false
  );
}
