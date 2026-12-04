(function () {
  const inputExcel = document.getElementById('inputExcel');
  const inputWord = document.getElementById('inputWord');
  const btnAnalizar = document.getElementById('btnAnalizar');
  const btnGenerar = document.getElementById('btnGenerar');
  const btnLimpiar = document.getElementById('btnLimpiar');
  const seccionDiagnostico = document.getElementById('seccionDiagnostico');
  const seccionGenerar = document.getElementById('seccionGenerar');
  const tablaColumnas = document.getElementById('tablaColumnas');
  const estadoGeneral = document.getElementById('estadoGeneral');
  const infoFilas = document.getElementById('infoFilas');
  const barraProgreso = document.getElementById('barraProgreso');
  const estadoTexto = document.getElementById('estadoTexto');
  const logEl = document.getElementById('log');

  const spinnerGenerar = document.getElementById('spinnerGenerar');
  const textoBtnGenerar = document.getElementById('textoBtnGenerar');

  let plantillaBuffer = null;
  let filasExcel = [];

  // ✅ CAMPOS GENERADOS AUTOMÁTICAMENTE (NO SE EXIGEN EN EL EXCEL)
  const camposIgnorados = ['fecha'];

  // ✅ NORMALIZACIÓN DE ENCABEZADOS Y ETIQUETAS
  function normalizar(texto) {
    return (texto ?? '')
      .toString()
      .trim()
      .toLowerCase()
      .normalize("NFD")
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/\s+/g, '');
  }

  function sanitizeFilename(nombre) {
    return nombre
      .replace(/[\\/:*?"<>|]/g, '_')
      .replace(/_+/g, '_')
      .replace(/^_+|_+$/g, '')
      .trim();
  }

  function obtenerFechaHoy() {
    const hoy = new Date();
    return (
      String(hoy.getDate()).padStart(2, '0') + '/' +
      String(hoy.getMonth() + 1).padStart(2, '0') + '/' +
      hoy.getFullYear()
    );
  }

  // ✅ LECTURA UNIVERSAL DEL EXCEL (USA LAS VARIABLES DEL WORD O DETECTA LA PRIMERA TABLA REAL)
  async function leerExcel(file, variablesWord = []) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const hoja = wb.Sheets[wb.SheetNames[0]];

    const raw = XLSX.utils.sheet_to_json(hoja, {
      header: 1,
      defval: ''
    });

    const varsBuscadas = variablesWord.filter(v => !camposIgnorados.includes(v));

    // 1. Buscar la fila que coincida con alguna variable {{...}} del Word
    let filaHeader = raw.findIndex(row =>
      row.some(cell => varsBuscadas.includes(normalizar(cell)))
    );

    // 2. Respaldo: si no coincidió ninguna, tomar la primera fila con al menos 2 encabezados no vacíos
    if (filaHeader === -1) {
      filaHeader = raw.findIndex(row =>
        row.filter(cell => String(cell ?? '').trim() !== '').length >= 2
      );
    }

    if (filaHeader === -1) {
      throw new Error("No se encontró una tabla con encabezados válidos en el Excel");
    }

    const data = XLSX.utils.sheet_to_json(hoja, {
      range: filaHeader,
      defval: '',
      raw: false
    });

    // Ignorar filas totalmente vacías
    return data.filter(fila =>
      Object.values(fila).some(val => String(val ?? '').trim() !== '')
    );
  }

  function resetTodo() {
    inputExcel.value = '';
    inputWord.value = '';
    filasExcel = [];
    plantillaBuffer = null;

    tablaColumnas.innerHTML = '';
    estadoGeneral.textContent = '';
    infoFilas.textContent = '';
    barraProgreso.style.width = '0%';
    estadoTexto.textContent = '';
    logEl.innerHTML = '';

    seccionDiagnostico.hidden = true;
    seccionGenerar.hidden = true;
    btnGenerar.disabled = false;

    if (spinnerGenerar) spinnerGenerar.classList.add('hidden');
    if (textoBtnGenerar) textoBtnGenerar.textContent = 'Generar Certificados (.ZIP)';
  }

  btnLimpiar.addEventListener('click', resetTodo);

  // ✅ EXTRAER VARIABLES DEL WORD (CON SOPORTE PARA DIVISIONES DE NODOS XML)
  function extraerVariablesWord(buffer) {
    const zip = new PizZip(buffer);
    const xmlDoc = zip.files["word/document.xml"]?.asText() || '';

    const textoPlano = xmlDoc
      .replace(/<\/w:p>/g, '\n')
      .replace(/<[^>]+>/g, ' ');

    const regex = /\{\{(.*?)\}\}/g;
    const variables = new Set();

    let match;
    while ((match = regex.exec(textoPlano)) !== null) {
      const limpio = normalizar(match[1]);
      if (limpio) variables.add(limpio);
    }

    return [...variables];
  }

  // ✅ ANALIZAR ESTRUCTURA WORD VS EXCEL
  btnAnalizar.addEventListener('click', async () => {
    if (!inputExcel.files[0] || !inputWord.files[0]) {
      alert('Selecciona Excel y Word');
      return;
    }

    try {
      plantillaBuffer = await inputWord.files[0].arrayBuffer();
      const variablesWord = extraerVariablesWord(plantillaBuffer);
      filasExcel = await leerExcel(inputExcel.files[0], variablesWord);

      if (filasExcel.length === 0) throw new Error("Excel sin registros válidos");

      const columnasOriginales = Object.keys(filasExcel[0]);
      const columnasExcel = columnasOriginales.map(c => normalizar(c));

      let html = `<strong>Validación Word vs Excel:</strong><br><br>`;
      let errores = 0;
      let correctos = 0;

      variablesWord.forEach(v => {
        if (camposIgnorados.includes(v)) {
          html += `🟡 ${v} (GENERADO AUTOMÁTICO)<br>`;
          return;
        }

        const existe = columnasExcel.includes(v);

        if (existe) {
          html += `✅ ${v}<br>`;
          correctos++;
        } else {
          html += `❌ ${v} (NO EXISTE en Excel)<br>`;
          errores++;
        }
      });

      html += `<br><strong>Columnas Excel sin uso:</strong><br>`;
      const variablesFiltradas = variablesWord.filter(v => !camposIgnorados.includes(v));

      columnasOriginales.forEach((col, i) => {
        if (!variablesFiltradas.includes(columnasExcel[i])) {
          html += `⚠ ${col}<br>`;
        }
      });

      tablaColumnas.innerHTML = html;

      estadoGeneral.textContent = errores === 0
        ? `✅ Todo correcto (${correctos} OK)`
        : `⚠ ${errores} campos faltantes`;

      infoFilas.textContent = `Registros válidos: ${filasExcel.length}`;

      btnGenerar.disabled = errores > 0;

      seccionDiagnostico.hidden = false;
      seccionGenerar.hidden = false;

    } catch (e) {
      alert("Error: " + e.message);
    }
  });

  // ✅ GENERAR DOCUMENTOS Y EMPAQUETAR ZIP
  btnGenerar.addEventListener('click', async () => {
    const zipSalida = new JSZip();
    let generados = 0;
    const errores = [];
    const fechaFormateada = obtenerFechaHoy();

    // Bloquear controles y encender círculo de carga
    btnGenerar.disabled = true;
    btnAnalizar.disabled = true;
    btnLimpiar.disabled = true;
    if (spinnerGenerar) spinnerGenerar.classList.remove('hidden');
    if (textoBtnGenerar) textoBtnGenerar.textContent = 'Procesando...';

    logEl.innerHTML = '';
    barraProgreso.style.width = '0%';

    try {
      for (let i = 0; i < filasExcel.length; i++) {
        const filaOriginal = filasExcel[i];
        const filaProcesada = { fecha: fechaFormateada };

        for (const key in filaOriginal) {
          filaProcesada[normalizar(key)] = String(filaOriginal[key] ?? '').trim();
        }

        try {
          const zipInterno = new PizZip(plantillaBuffer);
          const doc = new docxtemplater(zipInterno, {
            delimiters: { start: '{{', end: '}}' },
            nullGetter() { return ''; }
          });

          doc.render(filaProcesada);

          const blob = doc.getZip().generate({ type: 'blob' });

          // 1. Mantener lógica base si existen nro, asegurado o poliza
          let nombreCrudo = `${filaProcesada.nro || ''}_${filaProcesada.asegurado || ''}_${filaProcesada.poliza || ''}`;
          let nombreBase = sanitizeFilename(nombreCrudo);

          // 2. Respaldo si ninguno de los tres existe: incluir poliza si está presente y completar hasta 3 campos con valor
          if (!nombreBase) {
            const partes = [];

            if (filaProcesada.poliza) {
              partes.push(filaProcesada.poliza);
            }

            for (const [clave, valor] of Object.entries(filaProcesada)) {
              if (clave === 'fecha' || clave === 'poliza' || !valor) continue;
              partes.push(valor);
              if (partes.length === 3) break;
            }

            nombreBase = sanitizeFilename(partes.join('_'));
          }

          zipSalida.file(`${nombreBase || `Cert_${i + 1}`}.docx`, blob);
          generados++;

        } catch (err) {
          errores.push(`Fila ${i + 2}: ${err.message}`);
        }

        barraProgreso.style.width = Math.round(((i + 1) / filasExcel.length) * 100) + '%';
        estadoTexto.textContent = `Procesando ${i + 1}/${filasExcel.length}`;
        await new Promise(r => setTimeout(r, 1));
      }

      if (generados > 0) {
        if (textoBtnGenerar) textoBtnGenerar.textContent = 'Empaquetando ZIP...';
        estadoTexto.textContent = 'Comprimiendo archivos en memoria, espera unos segundos...';
        await new Promise(r => setTimeout(r, 50));

        const zipBlob = await zipSalida.generateAsync({ type: 'blob' });
        const url = URL.createObjectURL(zipBlob);

        const a = document.createElement('a');
        a.href = url;
        a.download = "DOCUMENTOS.zip";
        a.click();

        URL.revokeObjectURL(url);
        estadoTexto.textContent = `✅ ${generados} certificados en Word generados`;
      }

    } catch (err) {
      errores.push(`Error general: ${err.message}`);
    } finally {
      // Apagar círculo de carga y reactivar botones
      if (spinnerGenerar) spinnerGenerar.classList.add('hidden');
      if (textoBtnGenerar) textoBtnGenerar.textContent = 'Generar Certificados (.ZIP)';
      btnGenerar.disabled = false;
      btnAnalizar.disabled = false;
      btnLimpiar.disabled = false;
    }

    if (errores.length) {
      logEl.innerHTML = errores.join('<br>');
    }
  });

})();