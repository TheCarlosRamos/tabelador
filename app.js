// ---- Utilidades -----------------------------------------------------------
function normalizeKey(s){
  return String(s||"")
    .trim()
    .toUpperCase()
    .normalize("NFD")
    .replace(/[̀-ͯ]/g, "");
}

function alertaBadge(value){
  const v = String(value ?? "").trim();
  let level = (v === "0" || v.toLowerCase() === "ok") ? 0 :
              (v === "1" || v.toLowerCase().includes("atenc")) ? 1 :
              (v === "2" || v.toLowerCase().includes("crit")) ? 2 : (Number.isFinite(+v)? +v : 0);
  // Corrigido: nível 2 = vermelho (a2), nível 0 = verde (a0)
  const cls = level === 2 ? "a2" : level === 1 ? "a1" : "a0";
  return `<span class="alert-badge" title="${level===2?"Crítico":level===1?"Atenção":"OK"}"><span class="alert-dot ${cls}"></span></span>`;
}

function formatarDataBrasil(data){
  if(!data || data.trim() === "") return "";
  
  // Tentar diferentes formatos de entrada
  const dataStr = String(data).trim();
  
  // Se já estiver no formato DD/MM/YYYY, retornar como está
  if(/^\d{2}\/\d{2}\/\d{4}$/.test(dataStr)){
    return dataStr;
  }
  
  // Tentar converter de formatos comuns
  let dataObj;
  
  // Formato ISO: YYYY-MM-DD ou YYYY/MM/DD
  if(/^\d{4}[-\/]\d{2}[-\/]\d{2}$/.test(dataStr)){
    const partes = dataStr.split(/[-\/]/);
    dataObj = new Date(partes[0], partes[1] - 1, partes[2]);
  }
  // Formato DD-MM-YYYY ou DD/MM/YYYY
  else if(/^\d{2}[-\/]\d{2}[-\/]\d{4}$/.test(dataStr)){
    const partes = dataStr.split(/[-\/]/);
    dataObj = new Date(partes[2], partes[1] - 1, partes[0]);
  }
  // Tentar parse automático
  else{
    dataObj = new Date(dataStr);
  }
  
  // Verificar se a data é válida
  if(isNaN(dataObj.getTime())){
    return dataStr; // Retorna original se não conseguir converter
  }
  
  // Formatar para DD/MM/YYYY
  const dia = String(dataObj.getDate()).padStart(2, '0');
  const mes = String(dataObj.getMonth() + 1).padStart(2, '0');
  const ano = dataObj.getFullYear();
  
  return `${dia}/${mes}/${ano}`;
}

async function readExcel(file){
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try{
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: "array" });
        const sheetName = workbook.SheetNames[0];
        const ws = workbook.Sheets[sheetName];
        const rows = XLSX.utils.sheet_to_json(ws, { defval: "", raw: false });
        resolve(rows);
      }catch(err){ reject(err); }
    };
    reader.onerror = reject;
    reader.readAsArrayBuffer(file);
  });
}

function projectRow(row){
  const keysMap = {};
  Object.keys(row).forEach(k => keysMap[normalizeKey(k)] = k);
  const pick = (key, altKeys=[])=>{
    const nk = normalizeKey(key);
    if(keysMap[nk]) return row[keysMap[nk]];
    for(const ak of altKeys){ const n2 = normalizeKey(ak); if(keysMap[n2]) return row[keysMap[n2]]; }
    return "";
  };
  return {
    EMPREENDIMENTO: pick("EMPREENDIMENTO"),
    "INTERVENÇÃO AFETADA": pick("INTERVENÇÃO AFETADA", ["INTERVENCAO AFETADA"]),
    "KM I": pick("KM I", ["KM INICIAL", "KM INICIO", "KM_INICIAL"]),
    "KM F": pick("KM F", ["KM FINAL", "KM FIM", "KM_FINAL"]),
    "INTERFERÊNCIA": pick("INTERFERÊNCIA", ["INTERFERENCIA"]),
    PRINCIPAL: pick("PRINCIPAL"),
    ALERTA: pick("ALERTA", ["NÍVEL DE ALERTA", "NIVEL DE ALERTA", "NIVEL", "NÍVEL"]),
    "Nº PROCESSO": pick("Nº PROCESSO", ["N° PROCESSO","NUMERO PROCESSO","N PROCESO","N PROCESSO"]),
    "DATA DO PROTOCOLO": pick("DATA DO PROTOCOLO", ["DATA PROTOCOLO","DATA PROTOCOL0"]) // tolerância
  };
}

function populateTable(tbody, rows){
  const filterGreen = document.getElementById('filterGreen').checked;
  
  const filteredRows = filterGreen ? rows.filter(row => {
    const r2 = projectRow(row);
    const alertValue = String(r2.ALERTA ?? "").trim();
    const level = (alertValue === "0" || alertValue.toLowerCase() === "ok") ? 0 :
                  (alertValue === "1" || alertValue.toLowerCase().includes("atenc")) ? 1 :
                  (alertValue === "2" || alertValue.toLowerCase().includes("crit")) ? 2 : 
                  (Number.isFinite(+alertValue) ? +alertValue : 0);
    // Não mostrar nível 2 (verde) se o filtro estiver ativo
    return level !== 2;
  }) : rows;
  
  const html = filteredRows.map(r => {
    const r2 = projectRow(r);
    return `<tr>
      <td class="col-emp"       title="${r2.EMPREENDIMENTO}">${r2.EMPREENDIMENTO}</td>
      <td class="col-int-afet"  title="${r2["INTERVENÇÃO AFETADA"]}">${r2["INTERVENÇÃO AFETADA"]}</td>
      <td class="col-km-i"       title="${r2["KM I"]}">${r2["KM I"]}</td>
      <td class="col-km-f"       title="${r2["KM F"]}">${r2["KM F"]}</td>
      <td class="col-interf"    title="${r2["INTERFERÊNCIA"]}">${r2["INTERFERÊNCIA"]}</td>
      <td class="col-principal" title="${r2.PRINCIPAL}">${r2.PRINCIPAL}</td>
      <td class="col-alerta">${alertaBadge(r2.ALERTA)}</td>
      <td class="col-proc"      title="${r2["Nº PROCESSO"]}">${r2["Nº PROCESSO"]}</td>
      <td class="col-data">${formatarDataBrasil(r2["DATA DO PROTOCOLO"])}</td>
    </tr>`;
  }).join("");
  
  const rowCount = filteredRows.length;
  const totalCount = rows.length;
  const statusText = filterGreen && rowCount < totalCount 
    ? `Exibindo ${rowCount} de ${totalCount} registros (alertas verdes ocultos).`
    : `Exibindo todos os ${totalCount} registros.`;
  
  tbody.innerHTML = html || `<tr><td colspan="9" class="muted">Nenhum dado encontrado.</td></tr>`;
  
  // Atualizar mensagem de status
  const statusElement = tbody.parentElement.querySelector('.muted');
  if(statusElement) {
    statusElement.textContent = statusText;
  }
}

async function exportPDF(){
  const { jsPDF } = window.jspdf;
  const doc = new jsPDF({ unit: "pt", format: "a3", orientation: "landscape", compress: true });
  const margin = 20;

  // Carregar imagens dos ícones
  async function loadImages(){
    const loadImage = (src) => {
      return new Promise((resolve, reject) => {
        const img = new Image();
        img.onload = () => resolve(img);
        img.onerror = reject;
        img.src = src;
      });
    };

    try {
      const [imgOk, imgAlert, imgCritical] = await Promise.all([
        loadImage('certo_verde.png'),
        loadImage('exclamacao.png'), 
        loadImage('vermelho.png')
      ]);

      return { imgOk, imgAlert, imgCritical };
    } catch(err) {
      console.error('Erro ao carregar imagens:', err);
      return null;
    }
  }

  const images = await loadImages();

  function addTableFromDom(sel, titulo, first=true){
    const table = document.querySelector(sel);
    if(!first) doc.addPage();
    // Título
    doc.setFont("helvetica", "bold"); doc.setFontSize(12); doc.setTextColor(30);
    doc.text(titulo, margin, 40);
    doc.setFont("helvetica", "normal"); doc.setTextColor(20);

    // Aplicar o mesmo filtro da interface
    const filterGreen = document.getElementById('filterGreen').checked;
    
    if(filterGreen){
      // Criar tabela temporária sem os alertas verdes
      const tempTable = document.createElement('table');
      tempTable.innerHTML = table.innerHTML;
      const rows = Array.from(tempTable.querySelectorAll('tbody tr'));
      const filteredRows = rows.filter(row => {
        const alertCell = row.querySelector('.col-alerta');
        if(!alertCell) return true;
        return !alertCell.innerHTML.includes('a2'); // Não incluir nível 2 (verde)
      });
      
      const tbody = tempTable.querySelector('tbody');
      tbody.innerHTML = '';
      filteredRows.forEach(row => tbody.appendChild(row));
      
      doc.autoTable({
        html: tempTable,
        startY: 58,
        margin: { left: margin, right: margin },
        styles: { fontSize: 8.8, cellPadding: 3, overflow: 'linebreak' },
        headStyles: { fillColor: [217,221,225], textColor: [43,47,51], fontStyle: 'bold' },
        bodyStyles: { textColor: [32,32,32] },
        alternateRowStyles: { fillColor: [245,247,249] },
        columnStyles: {
          0: { cellWidth: 140 },  // EMPREENDIMENTO
          1: { cellWidth: 130 },  // INTERVENÇÃO AFETADA
          2: { cellWidth: 80 },   // KM I
          3: { cellWidth: 80 },   // KM F
          4: { cellWidth: 120 },  // INTERFERÊNCIA
          5: { cellWidth: 320 },  // PRINCIPAL
          6: { cellWidth: 60, halign: 'center' }, // ALERTA
          7: { cellWidth: 140 },  // Nº PROCESSO
          8: { cellWidth: 70 }    // DATA DO PROTOCOLO
        },
        willDrawCell: (data) => {
          if(data.section==='body' && data.column.index===6){
            data.cell.text = [''];
          }
        },
        didDrawCell: (data) => {
          if(data.section==='body' && data.column.index===6 && images){
            const html = data.cell.raw?.innerHTML || '';
            const m = html.match(/class="alert-dot (a[0-2])"/);
            if(m){
              const imageMap = {
                a0: images.imgCritical,
                a1: images.imgAlert,
                a2: images.imgOk
              };
              
              const img = imageMap[m[1]];
              if(img){
                const doc = data.doc;
                const x = data.cell.x + (data.cell.width - 16) / 2;
                const y = data.cell.y + (data.cell.height - 16) / 2;
                
                const canvas = document.createElement('canvas');
                canvas.width = img.width;
                canvas.height = img.height;
                const ctx = canvas.getContext('2d');
                ctx.drawImage(img, 0, 0);
                
                const imgData = canvas.toDataURL('image/png');
                doc.addImage(imgData, 'PNG', x, y, 16, 16);
              }
            }
          }
        },
        pageBreak: 'auto'
      });
    } else {
      // Usar tabela original sem filtro
      doc.autoTable({
        html: table,
        startY: 58,
        margin: { left: margin, right: margin },
        styles: { fontSize: 8.8, cellPadding: 3, overflow: 'linebreak' },
        headStyles: { fillColor: [217,221,225], textColor: [43,47,51], fontStyle: 'bold' },
        bodyStyles: { textColor: [32,32,32] },
        alternateRowStyles: { fillColor: [245,247,249] },
        columnStyles: {
          0: { cellWidth: 160 },  // EMPREENDIMENTO
          1: { cellWidth: 160 },  // INTERVENÇÃO AFETADA
          2: { cellWidth: 80 },   // KM I
          3: { cellWidth: 80 },   // KM F
          4: { cellWidth: 120 },  // INTERFERÊNCIA
          5: { cellWidth: 320 },  // PRINCIPAL
          6: { cellWidth: 60, halign: 'center' }, // ALERTA
          7: { cellWidth: 140 },  // Nº PROCESSO
          8: { cellWidth: 70 }    // DATA DO PROTOCOLO
        },
        willDrawCell: (data) => {
          if(data.section==='body' && data.column.index===6){
            data.cell.text = [''];
          }
        },
        didDrawCell: (data) => {
          if(data.section==='body' && data.column.index===6 && images){
            const html = data.cell.raw?.innerHTML || '';
            const m = html.match(/class="alert-dot (a[0-2])"/);
            if(m){
              const imageMap = {
                a0: images.imgCritical,
                a1: images.imgAlert,
                a2: images.imgOk
              };
              
              const img = imageMap[m[1]];
              if(img){
                const doc = data.doc;
                const x = data.cell.x + (data.cell.width - 16) / 2;
                const y = data.cell.y + (data.cell.height - 16) / 2;
                
                const canvas = document.createElement('canvas');
                canvas.width = img.width;
                canvas.height = img.height;
                const ctx = canvas.getContext('2d');
                ctx.drawImage(img, 0, 0);
                
                const imgData = canvas.toDataURL('image/png');
                doc.addImage(imgData, 'PNG', x, y, 16, 16);
              }
            }
          }
        },
        pageBreak: 'auto'
      });
    }
  }

  addTableFromDom('#table1', 'META (2026)', true);
  addTableFromDom('#table2', 'META (2027)', false);
  // addHeaderFooter(); - removido para não exibir numeração de página

  doc.save('tabelas_2026_2027.pdf');
}

// ---- Eventos --------------------------------------------------------------
let data1 = null, data2 = null;

// Função para atualizar ambas as tabelas
function updateTables(){
  if(data1){
    populateTable(document.querySelector('#table1 tbody'), data1);
  }
  if(data2){
    populateTable(document.querySelector('#table2 tbody'), data2);
  }
}

document.getElementById('filterGreen').addEventListener('change', updateTables);

document.getElementById('file1').addEventListener('change', async (e) => {
  const f = e.target.files[0]; if(!f) return;
  data1 = await readExcel(f);
  populateTable(document.querySelector('#table1 tbody'), data1);
  document.getElementById('card1').hidden = false;
  document.getElementById('btnPdf').disabled = !(data1 && data2);
});

document.getElementById('file2').addEventListener('change', async (e) => {
  const f = e.target.files[0]; if(!f) return;
  data2 = await readExcel(f);
  populateTable(document.querySelector('#table2 tbody'), data2);
  document.getElementById('card2').hidden = false;
  document.getElementById('btnPdf').disabled = !(data1 && data2);
});

document.getElementById('btnPdf').addEventListener('click', exportPDF);
