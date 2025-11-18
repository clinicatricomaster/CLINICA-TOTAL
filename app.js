/* ============================
   Dashboard TricoMaster - Lógica
   ============================ */

let sheetData = [];
let protocolosSheetData = [];
let dataToExport = []; // base filtrada (consultas)
let comparisonMatches = [];        // comparativo - todos os matches
let comparisonFiltered = [];       // comparativo - após filtros
let currentPage = 1;
const rowsPerPage = 20;

// Estruturas derivadas para exportar (Consultas)
let EX_distServicos = [];
let EX_distProcedimentos = [];
let EX_faturamentoMedico = [];
let EX_atendMedicoProc = [];
let EX_midia = [];
let EX_perfilSexo = [];
let EX_perfilFaixa = [];
let EX_procMidia = []; // Novo para exportação (Procedimento x Mídia)

// --- Utilidades DOM ---
const loadingModal = document.getElementById('loading-modal');

// CONSULTAS
const fileUpload = document.getElementById('file-upload');
const selectFileBtn = document.getElementById('select-file-btn');
const fileNameEl = document.getElementById('file-name');
const analyzeBtn = document.getElementById('analyze-btn');
const startDateEl = document.getElementById('start-date');
const endDateEl = document.getElementById('end-date');
const dashboardContent = document.getElementById('dashboard-content');
const initialMessage = document.getElementById('initial-message');
const backupBtn = document.getElementById('backup-btn');
const uploadBackupBtn = document.getElementById('upload-backup-btn');
const backupUploadInput = document.getElementById('backup-upload-input');
const exportXlsxBtn = document.getElementById('export-xlsx-btn');

// PROTOCOLOS
const fileUploadProtocolos = document.getElementById('file-upload-protocolos');
const selectFileProtocolosBtn = document.getElementById('select-file-protocolos-btn');
const fileNameProtocolosEl = document.getElementById('file-name-protocolos');
const analyzeBtnProtocolos = document.getElementById('analyze-btn-protocolos');
const startDateProtocolosEl = document.getElementById('start-date-protocolos');
const endDateProtocolosEl = document.getElementById('end-date-protocolos');
const dashboardContentProtocolos = document.getElementById('dashboard-content-protocolos');
const initialMessageProtocolos = document.getElementById('initial-message-protocolos');
const kpiTicketMedioProtocolosEl = document.getElementById('kpi-ticket-medio-protocolos');

// COMPARATIVO
const compareBtn = document.getElementById('compare-btn');
const comparisonResultsContainer = document.getElementById('comparison-results-container');
const comparisonSummaryContainer = document.getElementById('comparison-summary-container');
const comparisonProcTypeSummaryContainer = document.getElementById('comparison-proc-type-summary-container');
const comparisonTableContainer = document.getElementById('comparison-table-container');
const initialMessageComparativo = document.getElementById('initial-message-comparativo');
const paginationContainer = document.getElementById('pagination-container');

// Filtros comparativo
const compStartDateEl = document.getElementById('comp-start-date');
const compEndDateEl = document.getElementById('comp-end-date');
const compMedicoEl = document.getElementById('comp-medico');
const compTipoConsultaEl = document.getElementById('comp-tipo-consulta');
const compResetBtn = document.getElementById('comp-reset');

// Navegação
const navConsultas = document.getElementById('nav-consultas');
const navProtocolos = document.getElementById('nav-protocolos');
const navComparativo = document.getElementById('nav-comparativo');
const pageConsultas = document.getElementById('page-consultas');
const pageProtocolos = document.getElementById('page-protocolos');
const pageComparativo = document.getElementById('page-comparativo');
const navButtons = [navConsultas, navProtocolos, navComparativo];
const pages = [pageConsultas, pageProtocolos, pageComparativo];

// Listeners base
if (selectFileBtn) selectFileBtn.addEventListener('click', () => fileUpload.click());
if (selectFileProtocolosBtn) selectFileProtocolosBtn.addEventListener('click', () => fileUploadProtocolos.click());

fileUpload.addEventListener('change', (e) => handleFile(e, 'consultas'));
fileUploadProtocolos.addEventListener('change', (e) => handleFile(e, 'protocolos'));

analyzeBtn.addEventListener('click', analyzeData);
analyzeBtnProtocolos.addEventListener('click', analyzeProtocolosData);

compareBtn.addEventListener('click', runComparison);

navConsultas.addEventListener('click', () => showPage(pageConsultas, navConsultas));
navProtocolos.addEventListener('click', () => showPage(pageProtocolos, navProtocolos));
navComparativo.addEventListener('click', () => showPage(pageComparativo, navComparativo));

backupBtn.addEventListener('click', handleBackupSave);
uploadBackupBtn.addEventListener('click', () => backupUploadInput.click());
backupUploadInput.addEventListener('change', handleBackupUpload);

exportXlsxBtn.addEventListener('click', exportWorkbookAll);

if(compStartDateEl) compStartDateEl.addEventListener('change', onComparisonFiltersChange);
if(compEndDateEl) compEndDateEl.addEventListener('change', onComparisonFiltersChange);
if(compMedicoEl) compMedicoEl.addEventListener('change', onComparisonFiltersChange);
if(compTipoConsultaEl) compTipoConsultaEl.addEventListener('change', onComparisonFiltersChange);
if(compResetBtn) compResetBtn.addEventListener('click', resetComparisonFilters);


// Navegação
function showPage(pageToShow, btnToActivate){
  pages.forEach(p => p.classList.add('hidden'));
  navButtons.forEach(b => b.classList.remove('nav-btn-active'));
  pageToShow.classList.remove('hidden');
  btnToActivate.classList.add('nav-btn-active');
}

// Helpers de formato
function parseCurrency(value){
  if (typeof value === 'number') return value;
  if (typeof value !== 'string') return 0;
  const cleaned = value.replace(/R\$\s?/, '').replace(/\./g, '').replace(',', '.');
  const num = parseFloat(cleaned);
  return Number.isNaN(num) ? 0 : num;
}
const formatCurrency = (v) => (v || 0).toLocaleString('pt-BR',{style:'currency',currency:'BRL'});
const formatDate = (d) => d ? new Date(d).toLocaleDateString('pt-BR') : 'N/A';

// Leitura de arquivos
function handleFile(event, type){
  const file = event.target.files[0];
  const isConsultas = (type === 'consultas');
  const targetEl = isConsultas ? fileNameEl : fileNameProtocolosEl;

  if (!file){
    targetEl.textContent = `Nenhuma planilha selecionada.`;
    if (isConsultas) sheetData = []; else protocolosSheetData = [];
    return;
  }

  targetEl.textContent = `Arquivo selecionado: ${file.name}`;
  loadingModal.classList.remove('hidden');

  const reader = new FileReader();
  reader.onload = (e) => {
    try{
      const data = new Uint8Array(e.target.result);
      const workbook = XLSX.read(data, { type:'array', cellDates:true });
      const firstSheetName = workbook.SheetNames[0];
      const worksheet = workbook.Sheets[firstSheetName];
      const aoa = XLSX.utils.sheet_to_json(worksheet, { header:1, defval:"" });

      let headerRowIndex = -1;
      const requiredConsultas = ['data','profissional','cliente','valor pago no dia'];
      const requiredProtocolos = ['cliente','data','recebido','profissional'];
      const headersToFind = isConsultas ? requiredConsultas : requiredProtocolos;

      for (let i=0;i<aoa.length;i++){
        const row = aoa[i].map(c => String(c || '').trim().toLowerCase());
        if (headersToFind.every(h => row.includes(h))){ headerRowIndex = i; break; }
      }

      if (headerRowIndex === -1){
        throw new Error(`Cabeçalho não encontrado. Verifique as colunas: ${headersToFind.join(', ')}.`);
      }

      const headers = aoa[headerRowIndex].map(h => h.trim());
      const dataRows = aoa.slice(headerRowIndex + 1);

      const processed = dataRows.map(row => {
        const obj = {};
        headers.forEach((h, idx) => { obj[h] = row[idx]; });
        return obj;
      }).filter(r => r.Data && (r.Data instanceof Date)); // garante Data válida

      if (isConsultas){
        sheetData = processed;
        populateDateRange(sheetData, startDateEl, endDateEl);
      } else {
        protocolosSheetData = processed.map(r => ({
          Cliente: r.Cliente,
          Data: r.Data,
          Valor: r.Recebido || 0,
          Profissional: r.Profissional || 'N/A'
        }));
        populateDateRange(protocolosSheetData, startDateProtocolosEl, endDateProtocolosEl);
      }

    } catch(err){
      alert(err.message);
      console.error(err);
    } finally {
      loadingModal.classList.add('hidden');
    }
  };
  reader.readAsArrayBuffer(file);
}

function populateDateRange(data, startEl, endEl){
  if (!data.length) return;
  const valid = data.map(d => d.Data?.getTime()).filter(t => !Number.isNaN(t));
  if (!valid.length) return;
  const min = new Date(Math.min.apply(null, valid));
  const max = new Date(Math.max.apply(null, valid));
  startEl.valueAsDate = min;
  endEl.valueAsDate = max;
}

// Análise: CONSULTAS
function analyzeData(){
  if (!sheetData.length){ alert('Por favor, carregue a planilha de consultas primeiro.'); return; }
  loadingModal.classList.remove('hidden');

  setTimeout(() => {
    const startDate = startDateEl.valueAsDate;
    const endDate = endDateEl.valueAsDate;
    if (!startDate || !endDate){ alert('Por favor, selecione datas válidas.'); loadingModal.classList.add('hidden'); return; }
    startDate.setHours(0,0,0,0);
    endDate.setHours(23,59,59,999);

    const filtered = sheetData.filter(r => new Date(r.Data) >= startDate && new Date(r.Data) <= endDate);
    if (!filtered.length){ alert('Nenhum dado encontrado no período selecionado.'); loadingModal.classList.add('hidden'); return; }

    dataToExport = filtered;
    renderDashboard(filtered);

    dashboardContent.classList.remove('hidden');
    initialMessage.classList.add('hidden');
    loadingModal.classList.add('hidden');
  }, 100);
}

function renderDashboard(data){
  const totalFaturamento = data.reduce((s, r) => s + parseCurrency(r['Valor Pago no Dia']), 0);
  const totalAtend = data.length;
  const presentes = data.filter(r => String(r.Presença).toLowerCase() === 'sim').length;
  const taxa = totalAtend > 0 ? (presentes/totalAtend)*100 : 0;
  const ticket = presentes > 0 ? totalFaturamento/presentes : 0;

  document.getElementById('kpi-faturamento').textContent = formatCurrency(totalFaturamento);
  document.getElementById('kpi-atendimentos').textContent = totalAtend;
  document.getElementById('kpi-presenca').textContent = `${taxa.toFixed(1)}%`;
  document.getElementById('kpi-ticket-medio').textContent = formatCurrency(ticket);

  buildDistribuicao(data, 'Servicos', 'servicos-container', totalAtend);
  buildDistribuicao(data, 'Procedimentos', 'procedimentos-container', totalAtend);
  buildFaturamentoMedico(data, totalFaturamento);
  buildAtendimentosMedico(data);
  buildAnaliseMidia(data, totalAtend);
  buildProcedimentoPorMidia(data); // NOVO: Constrói o card cruzado
  buildPerfilGeral(data);
}

// ---------- Construções dos painéis + datasets para export ----------
function buildFaturamentoMedico(data, total){
  const porMedico = data.reduce((acc, r) => {
    const medico = r.Profissional || 'Não especificado';
    const valor = parseCurrency(r['Valor Pago no Dia']);
    acc[medico] = (acc[medico] || 0) + valor;
    return acc;
  }, {});

  EX_faturamentoMedico = Object.entries(porMedico)
    .sort(([,a],[,b]) => b-a)
    .map(([medico, fat]) => ({
      medico,
      faturamento: +fat.toFixed(2),
      percentual: total>0 ? +((fat/total)*100).toFixed(2) : 0
    }));

  let html = `<table class="min-w-full divide-y divide-gray-200"><thead class="bg-gray-50"><tr>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Médico</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Faturamento</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">% do Total</th>
  </tr></thead><tbody class="bg-white divide-y divide-gray-200">`;

  EX_faturamentoMedico.forEach(row => {
    html += `<tr>
      <td class="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">${row.medico}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${formatCurrency(row.faturamento)}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${row.percentual.toFixed(2)}%</td>
    </tr>`;
  });
  html += `</tbody></table>`;
  document.getElementById('faturamento-medico-container').innerHTML = html;
}

function buildAtendimentosMedico(data){
  const proceduresOfInterest = ['consulta','nova consulta','retorno','reavaliaco']; // normalização
  const medicos = [...new Set(data.map(r => r.Profissional || 'Não especificado'))].sort();

  const totalsByProc = {};
  const dataByProc = {};
  proceduresOfInterest.forEach(p => { totalsByProc[p]=0; dataByProc[p]={}; medicos.forEach(m => dataByProc[p][m]=0); });

  data.forEach(r => {
    let proc = (r.Procedimentos || '').toLowerCase().trim();
    if (proc === 'reavaliacao') proc = 'reavaliaco'; // normaliza para agrupar
    if (proceduresOfInterest.includes(proc)){
      const medico = r.Profissional || 'Não especificado';
      dataByProc[proc][medico]++; totalsByProc[proc]++;
    }
  });

  EX_atendMedicoProc = [];
  proceduresOfInterest.forEach(proc => {
    const total = totalsByProc[proc];
    const display = proc.replace('reavaliaco','reavaliação').replace(/(^\w)|(\s\w)/g, c => c.toUpperCase());
    medicos.forEach(m => {
      const qtd = dataByProc[proc][m];
      const pct = total>0 ? +((qtd/total)*100).toFixed(1) : 0;
      EX_atendMedicoProc.push({
        procedimento: display,
        medico: m,
        quantidade: qtd,
        percentualDentroDoProcedimento: pct
      });
    });
  });

  // Tabela pivot
  let html = `<table class="min-w-full divide-y divide-gray-200"><thead class="bg-gray-50"><tr>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Procedimento</th>`;
  medicos.forEach(m => { html += `<th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">${m}</th>`; });
  html += `</tr></thead><tbody class="bg-white divide-y divide-gray-200">`;

  proceduresOfInterest.forEach(proc => {
    const display = proc.replace('reavaliaco','reavaliação').replace(/(^\w)|(\s\w)/g, c => c.toUpperCase());
    html += `<tr><td class="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">${display}</td>`;
    medicos.forEach(m => {
      const qtd = dataByProc[proc][m];
      const total = totalsByProc[proc];
      const pct = total>0 ? (qtd/total)*100 : 0;
      html += `<td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${qtd} (${pct.toFixed(1)}%)</td>`;
    });
    html += `</tr>`;
  });
  html += `</tbody></table>`;
  document.getElementById('atendimentos-medico-container').innerHTML = html;
}

function buildDistribuicao(data, key, containerId, total){
  const counts = data.reduce((acc, r) => {
    const item = r[key] || 'Não especificado';
    if (String(item).trim() !== '') acc[item] = (acc[item] || 0) + 1;
    return acc;
  }, {});

  const arr = Object.entries(counts).map(([nome, qtd]) => ({
    nome,
    quantidade: qtd,
    percentual: total>0 ? +((qtd/total)*100).toFixed(1) : 0
  })).sort((a,b) => b.quantidade - a.quantidade);

  if (key === 'Servicos') EX_distServicos = arr;
  if (key === 'Procedimentos') EX_distProcedimentos = arr;

  const container = document.getElementById(containerId);
  container.innerHTML = '';

  arr.forEach(({nome, quantidade, percentual}) => {
    const block = document.createElement('div');
    block.innerHTML = `
      <div class="flex justify-between items-center mb-1">
        <span class="text-sm font-medium text-gray-700">${nome}</span>
        <span class="text-sm text-gray-500">${quantidade} (${percentual.toFixed(1)}%)</span>
      </div>
      <div class="bg-gray-200 rounded overflow-hidden">
        <div class="bg-tm-gold h-5 text-white text-center text-sm leading-5" style="width:${percentual.toFixed(1)}%"></div>
      </div>
    `;
    container.appendChild(block);
  });
}

function buildAnaliseMidia(data, totalAtend){
  const midiaData = data.reduce((acc, r) => {
    const midia = r['Mídia'] || 'ND'; // Alterado
    if (!acc[midia]) acc[midia] = { count:0, sexos:[], idades:[] };
    acc[midia].count++;
    if (r.Sexo) acc[midia].sexos.push(r.Sexo);
    if (r.Nascimento instanceof Date && !isNaN(r.Nascimento)){
      const idade = new Date().getFullYear() - r.Nascimento.getFullYear();
      if (idade>0 && idade<100) acc[midia].idades.push(idade);
    }
    return acc;
  }, {});

  EX_midia = [];
  let html = `<table class="min-w-full divide-y divide-gray-200"><thead class="bg-gray-50"><tr>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Origem</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Qtd.</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">% Total</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Perfil Sexo</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Idade Média</th>
  </tr></thead><tbody class="bg-white divide-y divide-gray-200">`;

  Object.entries(midiaData).sort(([,a],[,b]) => b.count - a.count).forEach(([midia, d]) => {
    const pct = totalAtend>0 ? (d.count/totalAtend)*100 : 0;
    const idadeMedia = d.idades.length ? d.idades.reduce((a,b)=>a+b,0)/d.idades.length : 'N/A';

    const sexoCounts = d.sexos.reduce((acc, s) => {
      const val = String(s||'').trim();
      if (val) { const key = val.charAt(0).toUpperCase(); acc[key] = (acc[key] || 0) + 1; }
      return acc;
    }, {});
    const perfilSexo = Object.entries(sexoCounts).map(([k,v]) => `${k}: ${v}`).join(', ');
    const perfilSexoOut = perfilSexo || 'N/A';

    EX_midia.push({
      origem: midia,
      quantidade: d.count,
      percentualTotal: +pct.toFixed(2),
      perfilSexo: perfilSexoOut,
      idadeMedia: (typeof idadeMedia === 'number') ? +idadeMedia.toFixed(1) : 'N/A'
    });

    html += `<tr>
      <td class="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">${midia}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${d.count}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${pct.toFixed(2)}%</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${perfilSexoOut}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${typeof idadeMedia==='number' ? idadeMedia.toFixed(1) : 'N/A'}</td>
    </tr>`;
  });

  html += `</tbody></table>`;
  document.getElementById('midia-container').innerHTML = html;
}

// ===== NOVO: Função para construir o card "Tipo de Consulta x Origem" =====
function buildProcedimentoPorMidia(data) {
  const container = document.getElementById('proc-midia-container');
  if (!container) return; // Se o usuário não adicionou o div no HTML, ignora silenciosamente

  // 1. Agrupar dados: Procedimento -> Mídia -> Contagem
  const matrix = {};
  data.forEach(r => {
      // Normalizar nome do procedimento (Primeira letra maiúscula)
      let proc = (r.Procedimentos || 'Não Especificado').trim().toLowerCase();
      // Ajuste simples de capitalização
      proc = proc.charAt(0).toUpperCase() + proc.slice(1);
      
      const midia = (r['Mídia'] || 'ND').trim();
      
      if(!matrix[proc]) matrix[proc] = {};
      if(!matrix[proc][midia]) matrix[proc][midia] = 0;
      matrix[proc][midia]++;
  });

  // 2. Ordenar procedimentos por volume total
  const sortedProcs = Object.entries(matrix).sort(([,a], [,b]) => {
      const totalA = Object.values(a).reduce((acc, v) => acc + v, 0);
      const totalB = Object.values(b).reduce((acc, v) => acc + v, 0);
      return totalB - totalA;
  });

  EX_procMidia = []; // Prepara para exportação se necessário

  let html = '';

  sortedProcs.forEach(([procName, midias]) => {
      // Ordenar mídias dentro do procedimento
      const sortedMidias = Object.entries(midias).sort(([,a], [,b]) => b - a);
      
      // Preencher exportação
      sortedMidias.forEach(([m, qtd]) => EX_procMidia.push({ procedimento: procName, midia: m, quantidade: qtd }));

      html += `
        <div class="border border-gray-200 rounded-md p-3">
            <h4 class="font-semibold text-tm-text mb-2 border-b border-gray-100 pb-1 flex justify-between">
                <span>${procName}</span>
                <span class="text-xs bg-gray-100 px-2 py-0.5 rounded-full text-gray-500">Total: ${Object.values(midias).reduce((a,b)=>a+b,0)}</span>
            </h4>
            <div class="grid grid-cols-2 sm:grid-cols-3 gap-2 text-sm">
      `;
      
      sortedMidias.forEach(([midiaName, qtd]) => {
          html += `
            <div class="flex justify-between items-center bg-gray-50 px-2 py-1 rounded">
                <span class="text-gray-600 truncate mr-2" title="${midiaName}">${midiaName}</span>
                <span class="font-bold text-tm-gold">${qtd}</span>
            </div>
          `;
      });

      html += `</div></div>`;
  });

  container.innerHTML = html;
}

function buildPerfilGeral(data){
  const sexoCountsRaw = data.reduce((acc, r) => {
    const raw = (r.Sexo || '').trim();
    const isND = !raw || ['não especificado', 'nao especificado', 'n/a'].includes(raw.toLowerCase());
    const key = isND ? 'ND' : raw;
    acc[key] = (acc[key] || 0) + 1;
    return acc;
  }, {});

  const ordered = {};
  ['Feminino','Masculino','ND'].forEach(k => { if (sexoCountsRaw[k]) ordered[k] = sexoCountsRaw[k]; });
  Object.keys(sexoCountsRaw).forEach(k => { if (!ordered[k]) ordered[k] = sexoCountsRaw[k]; });

  EX_perfilSexo = Object.entries(ordered).map(([sexo, quantidade]) => ({ sexo, quantidade }));

  const idades = data.map(r => {
    if (r.Nascimento instanceof Date && !isNaN(r.Nascimento)){
      return new Date().getFullYear() - r.Nascimento.getFullYear();
    } return null;
  }).filter(i => i && i>0 && i<100);

  const faixas = {"0-20":0,"21-30":0,"31-40":0,"41-50":0,"51-60":0,"61+":0};
  idades.forEach(i => {
    if(i<=20) faixas["0-20"]++;
    else if(i<=30) faixas["21-30"]++;
    else if(i<=40) faixas["31-40"]++;
    else if(i<=50) faixas["41-50"]++;
    else if(i<=60) faixas["51-60"]++;
    else faixas["61+"]++;
  });

  EX_perfilFaixa = Object.entries(faixas).map(([faixa, quantidade]) => ({ faixa, quantidade }));

  let sexoHTML = `<div class="bg-tm-card rounded-lg p-4 shadow">
    <h4 class="font-semibold mb-2">Por Sexo</h4><ul class="space-y-1">`;
  EX_perfilSexo.forEach(({sexo, quantidade}) => {
    sexoHTML += `<li class="text-sm flex justify-between"><span>${sexo}:</span> <strong>${quantidade}</strong></li>`;
  });
  sexoHTML += `</ul></div>`;

  let idadeHTML = `<div class="bg-tm-card rounded-lg p-4 shadow">
    <h4 class="font-semibold mb-2">Por Faixa Etária</h4><ul class="space-y-1">`;
  EX_perfilFaixa.forEach(({faixa, quantidade}) => {
    idadeHTML += `<li class="text-sm flex justify-between"><span>${faixa} anos:</span> <strong>${quantidade}</strong></li>`;
  });
  idadeHTML += `</ul></div>`;

  document.getElementById('perfil-geral-container').innerHTML = sexoHTML + idadeHTML;
}

// Análise: PROTOCOLOS
function analyzeProtocolosData(){
  if (!protocolosSheetData.length){ alert('Por favor, carregue a planilha de protocolos primeiro.'); return; }
  loadingModal.classList.remove('hidden');

  setTimeout(() => {
    const startDate = startDateProtocolosEl.valueAsDate;
    const endDate = endDateProtocolosEl.valueAsDate;
    if (!startDate || !endDate){ alert('Por favor, selecione datas válidas para os protocolos.'); loadingModal.classList.add('hidden'); return; }
    startDate.setHours(0,0,0,0);
    endDate.setHours(23,59,59,999);

    const filtered = protocolosSheetData.filter(r => new Date(r.Data) >= startDate && new Date(r.Data) <= endDate);
    if (!filtered.length){ alert('Nenhum dado de protocolo encontrado no período selecionado.'); loadingModal.classList.add('hidden'); return; }

    renderProtocolosDashboard(filtered);

    dashboardContentProtocolos.classList.remove('hidden');
    initialMessageProtocolos.classList.add('hidden');
    loadingModal.classList.add('hidden');
  }, 100);
}

function renderProtocolosDashboard(data){
  const totalFaturamento = data.reduce((s, r) => s + parseCurrency(r.Valor), 0);
  const totalProtocolos = data.length;
  const ticketMedio = totalProtocolos > 0 ? totalFaturamento / totalProtocolos : 0;

  document.getElementById('kpi-faturamento-protocolos').textContent = formatCurrency(totalFaturamento);
  if (kpiTicketMedioProtocolosEl) {
    kpiTicketMedioProtocolosEl.textContent = formatCurrency(ticketMedio);
  }

  const porProf = data.reduce((acc, r) => {
    const prof = r.Profissional || 'Não especificado';
    const val = parseCurrency(r.Valor);
    if (!acc[prof]) {
      acc[prof] = { valor: 0, count: 0 };
    }
    acc[prof].valor += val;
    acc[prof].count += 1;
    return acc;
  }, {});

  let html = `<table class="min-w-full divide-y divide-gray-200"><thead class="bg-gray-50"><tr>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Profissional</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Faturamento (Protocolos)</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Quantidade</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">% do Faturamento</th>
  </tr></thead><tbody class="bg-white divide-y divide-gray-200">`;

  Object.entries(porProf).sort(([,a],[,b]) => b.valor - a.valor).forEach(([prof, d]) => {
    const pct = totalFaturamento > 0 ? (d.valor / totalFaturamento) * 100 : 0;
    html += `<tr>
      <td class="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">${prof}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${formatCurrency(d.valor)}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${d.count}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${pct.toFixed(2)}%</td>
    </tr>`;
  });
  html += `</tbody></table>`;

  document.getElementById('faturamento-protocolos-container').innerHTML = html;
}

// COMPARATIVO: Vendas Confirmadas + Eficiência Comercial + ROI de Mídia + ORIGEM
function runComparison(){
  if (!sheetData.length || !protocolosSheetData.length){
    alert('É necessário carregar as planilhas de Consultas e de Protocolos antes de gerar o comparativo.');
    return;
  }
  
  const consultaStartDate = startDateEl.valueAsDate;
  const consultaEndDate = endDateEl.valueAsDate;
  
  if (!consultaStartDate || !consultaEndDate) {
      alert('Por favor, selecione um período e clique em "Analisar" na aba "Consultas" primeiro.');
      return;
  }

  consultaStartDate.setHours(0,0,0,0);
  consultaEndDate.setHours(23,59,59,999);

  loadingModal.classList.remove('hidden');

  setTimeout(() => {
    // 1. Filtrar universo de consultas no período (Denominador)
    const consultasNoPeriodo = sheetData.filter(r => {
        const dataConsulta = new Date(r.Data);
        return dataConsulta >= consultaStartDate && dataConsulta <= consultaEndDate;
    });

    // Filtrar apenas procedimentos de entrada (Consultas reais)
    const consultasRelevantesLista = consultasNoPeriodo.filter(r =>
        ['consulta','nova consulta'].includes((r.Procedimentos || '').toLowerCase().trim())
    );
    
    const totalRelevantConsultasNoPeriodo = consultasRelevantesLista.length;

    // 1.1 Contar consultas por Médico (para taxa de conversão individual)
    const consultasPorMedicoCount = {};
    // 1.2 Contar consultas por Mídia (para taxa de conversão por canal) - DENOMINADOR
    const mediaStats = {};

    consultasRelevantesLista.forEach(r => {
        // Médico
        const med = r.Profissional || 'Não especificado';
        consultasPorMedicoCount[med] = (consultasPorMedicoCount[med] || 0) + 1;

        // Mídia (Origem)
        const rawMedia = String(r['Mídia'] || 'ND').trim();
        // Inicializa se não existir
        if (!mediaStats[rawMedia]) mediaStats[rawMedia] = { leads: 0, sales: 0, revenue: 0 };
        mediaStats[rawMedia].leads++;
    });

    // 2. Preparar base histórica para busca de match
    const consultasRelevantesTodas = sheetData
      .filter(r => ['consulta','nova consulta'].includes((r.Procedimentos || '').toLowerCase().trim()))
      .sort((a,b) => new Date(b.Data) - new Date(a.Data));

    const matches = [];
    const summary = {};
    const summaryByProcType = { 'Consulta': 0, 'Nova Consulta': 0 };
    let totalMatchedRevenue = 0;

    // 3. Cruzar e filtrar por período de análise
    protocolosSheetData.forEach(prot => {
      const clienteProt = String(prot.Cliente || '').trim().toLowerCase();
      if (!clienteProt) return;
      const dataProt = new Date(prot.Data);

      // Busca consulta anterior
      const consultaAnterior = consultasRelevantesTodas.find(c => {
        const clienteCons = String(c.Cliente || '').trim().toLowerCase();
        return clienteCons === clienteProt && new Date(c.Data) <= dataProt;
      });

      if (consultaAnterior){
        // VERIFICAÇÃO CRUCIAL: A consulta "gatilho" está dentro do período analisado?
        const dataConsulta = new Date(consultaAnterior.Data);
        const isInAnalysisPeriod = dataConsulta >= consultaStartDate && dataConsulta <= consultaEndDate;

        if (isInAnalysisPeriod) {
          const valor = parseCurrency(prot.Valor);
          const procAnterior = (consultaAnterior.Procedimentos || '').toLowerCase().trim();
          let procDisplay = 'Consulta';
          if (procAnterior === 'nova consulta') procDisplay = 'Nova Consulta';

          // Match encontrado
          const item = {
            cliente: prot.Cliente,
            dataConsulta: consultaAnterior.Data,
            medicoConsulta: consultaAnterior.Profissional,
            procedimentoConsulta: procDisplay,
            dataProtocolo: prot.Data,
            valorProtocolo: prot.Valor,
            origemConsulta: consultaAnterior['Mídia'] || 'ND' // <--- NOVA PROPRIEDADE
          };
          matches.push(item);

          // Agregar totais por Médico
          const medico = item.medicoConsulta;
          if (!summary[medico]) summary[medico] = { sameDaySales:0, differentDaySales:0, totalSales:0, matchCount: 0 };
          
          const dC = new Date(item.dataConsulta); dC.setHours(0,0,0,0);
          const dP = new Date(item.dataProtocolo); dP.setHours(0,0,0,0);
          
          if (dC.getTime() === dP.getTime()) summary[medico].sameDaySales += valor;
          else summary[medico].differentDaySales += valor;
          
          summary[medico].totalSales += valor;
          summary[medico].matchCount += 1; 
          summaryByProcType[procDisplay] += valor;
          totalMatchedRevenue += valor;

          // 3.1 Agregar totais por Mídia (NUMERADOR)
          const rawMedia = String(consultaAnterior['Mídia'] || 'ND').trim();
          if (!mediaStats[rawMedia]) mediaStats[rawMedia] = { leads: 0, sales: 0, revenue: 0 };
          mediaStats[rawMedia].sales++;
          mediaStats[rawMedia].revenue += valor;
        }
      }
    });

    // 4. KPIs Gerais
    const combinedTicketMedio = matches.length > 0 
        ? totalMatchedRevenue / matches.length 
        : 0;
    
    const globalConversionRate = totalRelevantConsultasNoPeriodo > 0 
        ? (matches.length / totalRelevantConsultasNoPeriodo) * 100 
        : 0;

    comparisonMatches = matches.sort((a,b) => new Date(b.dataProtocolo) - new Date(a.dataProtocolo));
    comparisonFiltered = [...comparisonMatches];
    currentPage = 1;

    renderComparisonPage(summary, summaryByProcType, combinedTicketMedio, globalConversionRate, consultasPorMedicoCount, mediaStats);
    populateComparisonDoctorOptions();

    comparisonResultsContainer.classList.remove('hidden');
    initialMessageComparativo.classList.add('hidden');
    loadingModal.classList.add('hidden');
  }, 100);
}

function renderComparisonPage(summary, summaryByProcType, combinedTicketMedio, globalConversionRate, consultasPorMedicoCount, mediaStats){
  renderProcTypeSummary(summaryByProcType, combinedTicketMedio, globalConversionRate); 
  renderSummaryCards(summary, consultasPorMedicoCount);
  renderMediaAnalysis(mediaStats); 
  renderPaginatedTable();
  renderPaginationControls();
}

// Renderiza Tabela de Performance por Mídia
function renderMediaAnalysis(mediaStats){
  let mediaContainer = document.getElementById('media-analysis-container');
  if (!mediaContainer) {
      mediaContainer = document.createElement('div');
      mediaContainer.id = 'media-analysis-container';
      mediaContainer.className = 'bg-tm-card rounded-lg p-6 shadow';
      comparisonSummaryContainer.parentNode.insertBefore(mediaContainer, comparisonTableContainer.parentNode);
  }
  
  mediaContainer.innerHTML = ''; 

  const sortedMedia = Object.entries(mediaStats).sort(([,a], [,b]) => b.revenue - a.revenue);

  let html = `
    <h3 class="text-lg font-bold text-tm-text mb-4">Performance por Origem (Mídia)</h3>
    <div class="overflow-x-auto">
      <table class="min-w-full divide-y divide-gray-200">
        <thead class="bg-gray-50">
          <tr>
            <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Origem</th>
            <th class="px-6 py-3 text-center text-xs font-medium text-gray-500 uppercase tracking-wider">Leads (Consultas)</th>
            <th class="px-6 py-3 text-center text-xs font-medium text-gray-500 uppercase tracking-wider">Vendas (Matches)</th>
            <th class="px-6 py-3 text-center text-xs font-medium text-gray-500 uppercase tracking-wider">Taxa Conv.</th>
            <th class="px-6 py-3 text-right text-xs font-medium text-gray-500 uppercase tracking-wider">Faturamento</th>
            <th class="px-6 py-3 text-right text-xs font-medium text-gray-500 uppercase tracking-wider">Ticket Médio</th>
          </tr>
        </thead>
        <tbody class="bg-white divide-y divide-gray-200">
  `;

  sortedMedia.forEach(([mediaName, stats]) => {
     const convRate = stats.leads > 0 ? (stats.sales / stats.leads) * 100 : 0;
     const ticket = stats.sales > 0 ? stats.revenue / stats.sales : 0;
     const highlightClass = convRate > 30 ? 'text-green-600 font-bold' : 'text-gray-500';

     html += `
        <tr>
          <td class="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">${mediaName}</td>
          <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500 text-center">${stats.leads}</td>
          <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500 text-center">${stats.sales}</td>
          <td class="px-6 py-4 whitespace-nowrap text-sm text-center ${highlightClass}">${convRate.toFixed(1)}%</td>
          <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500 text-right">${formatCurrency(stats.revenue)}</td>
          <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500 text-right">${formatCurrency(ticket)}</td>
        </tr>
     `;
  });

  html += `</tbody></table></div>`;
  mediaContainer.innerHTML = html;
}

function renderProcTypeSummary(summaryByProcType, combinedTicketMedio, globalConversionRate){
  comparisonProcTypeSummaryContainer.innerHTML = '';

  const createCard = (title, value, isPercent = false) => {
    const card = document.createElement('div');
    card.className = 'bg-tm-card rounded-xl p-4 shadow border-l-[5px] border-l-tm-gold min-w-[240px] flex-shrink-0';
    const displayValue = isPercent ? `${value.toFixed(1)}%` : formatCurrency(value);
    
    card.innerHTML = `
      <h3 class="text-tm-muted text-sm font-medium">${title}</h3>
      <p class="text-2xl font-bold text-tm-text mt-1">${displayValue}</p>
    `;
    return card;
  };

  comparisonProcTypeSummaryContainer.appendChild(createCard('Taxa de Conversão Global', globalConversionRate, true));
  comparisonProcTypeSummaryContainer.appendChild(createCard('Ticket Médio (Vendas)', combinedTicketMedio));

  const sortedProcs = Object.entries(summaryByProcType).sort(([,a], [,b]) => b - a);
  sortedProcs.forEach(([title, value]) => {
     comparisonProcTypeSummaryContainer.appendChild(createCard(`Faturamento ${title}`, value));
  });
}


function renderSummaryCards(summary, consultasPorMedicoCount){
  comparisonSummaryContainer.innerHTML = '';
  
  const order = Object.keys(summary).sort((a,b) => summary[b].totalSales - summary[a].totalSales);

  order.forEach(medico => {
    const d = summary[medico];
    
    const totalConsultasDoMedico = consultasPorMedicoCount[medico] || 0;
    const taxaConversao = totalConsultasDoMedico > 0 
        ? (d.matchCount / totalConsultasDoMedico) * 100 
        : 0;

    const card = document.createElement('div');
    card.className = 'bg-tm-card rounded-xl p-4 shadow border-l-[5px] border-l-tm-gold min-w-[320px] flex-shrink-0 relative';
    
    card.innerHTML = `
      <div class="flex justify-between items-start">
        <h3 class="text-tm-muted text-sm font-medium truncate pr-2" title="${medico}">${medico}</h3>
        <span class="bg-gray-100 text-gray-600 text-xs font-bold px-2 py-1 rounded-full border border-gray-200">
          Conv: ${taxaConversao.toFixed(1)}%
        </span>
      </div>
      
      <p class="text-2xl font-bold text-tm-text mt-2">${formatCurrency(d.totalSales)}</p>
      
      <div class="text-xs text-tm-muted mt-3 space-y-1 border-t pt-2 border-gray-100">
        <p class="flex justify-between">
            <span>Consultas: ${totalConsultasDoMedico}</span>
            <span>Vendas: ${d.matchCount}</span>
        </p>
        <div class="w-full bg-gray-200 rounded-full h-1.5 mt-1">
            <div class="bg-tm-gold h-1.5 rounded-full" style="width: ${Math.min(taxaConversao, 100)}%"></div>
        </div>
        <p class="flex justify-between pt-1"><span>No Dia:</span> <strong class="text-tm-text">${formatCurrency(d.sameDaySales)}</strong></p>
        <p class="flex justify-between"><span>Pós-Consulta:</span> <strong class="text-tm-text">${formatCurrency(d.differentDaySales)}</strong></p>
      </div>
    `;
    comparisonSummaryContainer.appendChild(card);
  });
}

// ATUALIZADO: Adicionado coluna ORIGEM
function renderPaginatedTable(){
  const start = (currentPage - 1) * rowsPerPage;
  const end = start + rowsPerPage;
  const page = comparisonFiltered.slice(start, end);

  if (!comparisonFiltered.length){
    comparisonTableContainer.innerHTML = '<p class="text-tm-muted">Nenhuma venda de protocolo encontrada para os filtros selecionados.</p>';
    paginationContainer.innerHTML = '';
    return;
  }

  let html = `<table class="min-w-full divide-y divide-gray-200"><thead class="bg-gray-50"><tr>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Cliente</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Origem</th> <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Data Consulta</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Médico (Consulta)</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Tipo Consulta</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Data Venda</th>
    <th class="px-6 py-3 text-left text-xs font-medium text-gray-500 uppercase tracking-wider">Valor Protocolo</th>
  </tr></thead><tbody class="bg-white divide-y divide-gray-200">`;

  page.forEach(m => {
    html += `<tr>
      <td class="px-6 py-4 whitespace-nowrap text-sm font-medium text-gray-900">${m.cliente}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-600 font-medium">${m.origemConsulta}</td> <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${formatDate(m.dataConsulta)}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${m.medicoConsulta}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${m.procedimentoConsulta}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${formatDate(m.dataProtocolo)}</td>
      <td class="px-6 py-4 whitespace-nowrap text-sm text-gray-500">${formatCurrency(m.valorProtocolo)}</td>
    </tr>`;
  });

  html += `</tbody></table>`;
  comparisonTableContainer.innerHTML = html;
}

function renderPaginationControls(){
  const totalPages = Math.ceil(comparisonFiltered.length / rowsPerPage);
  if (totalPages <= 1){ paginationContainer.innerHTML=''; return; }

  paginationContainer.innerHTML = `
    <button id="prev-page-btn" class="px-3 py-1 bg-gray-200 rounded-md hover:bg-gray-300 disabled:opacity-50 disabled:cursor-not-allowed" ${currentPage===1?'disabled':''}>Anterior</button>
    <span>Página ${currentPage} de ${totalPages}</span>
    <button id="next-page-btn" class="px-3 py-1 bg-gray-200 rounded-md hover:bg-gray-300 disabled:opacity-50 disabled:cursor-not-allowed" ${currentPage===totalPages?'disabled':''}>Próxima</button>
  `;

  document.getElementById('prev-page-btn').addEventListener('click', () => {
    if (currentPage>1){ currentPage--; renderPaginatedTable(); renderPaginationControls(); }
  });
  document.getElementById('next-page-btn').addEventListener('click', () => {
    if (currentPage<totalPages){ currentPage++; renderPaginatedTable(); renderPaginationControls(); }
  });
}

// Filtros comparativo
function populateComparisonDoctorOptions(){
  if (!compMedicoEl) return;
  const medicos = [...new Set(comparisonMatches.map(m => m.medicoConsulta || 'Não especificado'))]
    .sort((a,b) => a.localeCompare(b));
  compMedicoEl.innerHTML = `<option value="">Todos</option>` +
    medicos.map(m => `<option value="${escapeHtml(m)}">${escapeHtml(m)}</option>`).join('');
}

function onComparisonFiltersChange(){
  const startVal = compStartDateEl?.value || '';
  const endVal = compEndDateEl?.value || '';
  const medicoVal = compMedicoEl?.value || '';
  const tipoConsultaVal = compTipoConsultaEl?.value || '';

  let startDate = startVal ? new Date(startVal) : null;
  let endDate = endVal ? new Date(endVal) : null;
  if (startDate) startDate.setHours(0,0,0,0);
  if (endDate) endDate.setHours(23,59,59,999);

  comparisonFiltered = comparisonMatches.filter(m => {
    const d = new Date(m.dataProtocolo);
    const okStart = startDate ? d >= startDate : true;
    const okEnd = endDate ? d <= endDate : true;
    const okMed = medicoVal ? (String(m.medicoConsulta||'') === medicoVal) : true;
    const okTipo = tipoConsultaVal ? (m.procedimentoConsulta === tipoConsultaVal) : true;
    return okStart && okEnd && okMed && okTipo;
  });

  currentPage = 1;
  renderPaginatedTable();
  renderPaginationControls();
}

function resetComparisonFilters(){
  if (compStartDateEl) compStartDateEl.value = '';
  if (compEndDateEl) compEndDateEl.value = '';
  if (compMedicoEl) compMedicoEl.value = '';
  if (compTipoConsultaEl) compTipoConsultaEl.value = '';
  comparisonFiltered = [...comparisonMatches];
  currentPage = 1;
  renderPaginatedTable();
  renderPaginationControls();
}

function escapeHtml(s){
  return String(s).replace(/[&<>"']/g, (m) => ({
    '&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'
  }[m]));
}

// Backup (JSON)
function handleBackupSave(){
  if (!sheetData.length){ alert('Nenhum dado de consulta para salvar.'); return; }
  const jsonString = JSON.stringify(sheetData, null, 2);
  const blob = new Blob([jsonString], { type:'application/json' });
  const link = document.createElement('a');
  link.href = URL.createObjectURL(blob);
  link.download = `backup_consultas_tricomaster_${new Date().toISOString().split('T')[0]}.json`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
}

function handleBackupUpload(e){
  const file = e.target.files[0];
  if (!file) return;
  loadingModal.classList.remove('hidden');

  const reader = new FileReader();
  reader.onload = (ev) => {
    try{
      const parsed = JSON.parse(ev.target.result);
      sheetData = parsed.map(r => {
        r.Data = new Date(r.Data);
        r.Nascimento = r.Nascimento ? new Date(r.Nascimento) : null;
        return r;
      });
      fileNameEl.textContent = `Backup de consultas carregado: ${file.name}`;
      populateDateRange(sheetData, startDateEl, endDateEl);
      dashboardContent.classList.add('hidden');
      initialMessage.classList.remove('hidden');
    } catch(err){
      alert('Erro ao ler o arquivo de backup. Ele está no formato correto?');
      console.error('Backup parse error:', err);
    } finally {
      loadingModal.classList.add('hidden');
      e.target.value = '';
    }
  };
  reader.readAsText(file);
}

/* ========== EXPORTAÇÃO XLSX (TODAS AS ABAS) ========== */
function exportWorkbookAll(){
  if (!dataToExport.length){
    alert('Analise um período primeiro para habilitar a exportação.');
    return;
  }

  const ws_base = dataToExport.map(r => ({
    Data: formatDate(r.Data),
    Profissional: r.Profissional || '',
    Cliente: r.Cliente || '',
    Procedimentos: r.Procedimentos || '',
    Servicos: r.Servicos || '',
    Presenca: r.Presença || '',
    Valor_Pago_no_Dia: +parseCurrency(r['Valor Pago no Dia']).toFixed(2)
  }));

  const ws_fatMedico = EX_faturamentoMedico.map(r => ({
    Medico: r.medico,
    Faturamento: r.faturamento,
    Percentual_do_Total: r.percentual
  }));

  const ws_atdMedProc = EX_atendMedicoProc.map(r => ({
    Procedimento: r.procedimento,
    Medico: r.medico,
    Quantidade: r.quantidade,
    Percent_no_Procedimento: r.percentualDentroDoProcedimento
  }));
  
  // Nova aba de exportação: Procedimento x Mídia
  const ws_procMidia = EX_procMidia.map(r => ({
    Procedimento: r.procedimento,
    Midia: r.midia,
    Quantidade: r.quantidade
  }));

  const ws_distServ = EX_distServicos.map(r => ({
    Servico: r.nome,
    Quantidade: r.quantidade,
    Percentual_do_Total: r.percentual
  }));

  const ws_distProc = EX_distProcedimentos.map(r => ({
    Procedimento: r.nome,
    Quantidade: r.quantidade,
    Percentual_do_Total: r.percentual
  }));

  const ws_midia = EX_midia.map(r => ({
    Origem: r.origem,
    Quantidade: r.quantidade,
    Percentual_Total: r.percentualTotal,
    Perfil_Sexo: r.perfilSexo,
    Idade_Media: r.idadeMedia
  }));

  const ws_perfilSexo = EX_perfilSexo.map(r => ({
    Sexo: r.sexo,
    Quantidade: r.quantidade
  }));

  const ws_perfilFaixa = EX_perfilFaixa.map(r => ({
    Faixa_Etaria: r.faixa,
    Quantidade: r.quantidade
  }));

  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ws_base), 'Base_Filtrada');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ws_fatMedico), 'Faturamento_Medico');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ws_atdMedProc), 'Atend_Med_Proced');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ws_procMidia), 'Procedimento_x_Midia'); // Nova Aba
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ws_distServ), 'Dist_Servicos');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ws_distProc), 'Dist_Procedimentos');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ws_midia), 'Analise_Midia');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ws_perfilSexo), 'Perfil_Sexo');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ws_perfilFaixa), 'Perfil_Faixa');

  const filename = `relatorio_tricomaster_${startDateEl.value}_a_${endDateEl.value}.xlsx`;
  XLSX.writeFile(wb, filename);
}