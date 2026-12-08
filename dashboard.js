
//  CONFIGURAÇÃO E SEGURANÇA (URLs e Permissões)

const URL_LISTAR = 'https://defaultb61d49822acd47e681e86b2c66e20b.13.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/13/workflows/348016b3bde54a47b4159b6b45544cba/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=NlhP96NiVsK85m-VTk7gLW9qbFpsnTqMR-YP6R5ZO60';
const EMAIL_ADMIN = 'ronady.santos@totalexpress.com.br';

// Mapeia qual regional cada e-mail pode ver
const MAPA_REGIONAIS = {
  'igor.pinheiro@totalexpress.com.br': 'NE',
  'robson.santos@totalexpress.com.br': 'MG/RJ/ES',
  'adriele.costa@totalexpress.com.br': 'SUL',
  'debora.medici@totalexpress.com.br': 'SP',
  'giovanna.gomes@totalexpress.com.br': 'CO/N'
};

//  VERIFICAÇÃO DE SESSÃO 

// Pega o e-mail salvo no login. Se não tiver ninguém logado, chuta pro index.
const emailLogado = (sessionStorage.getItem('usuarioAutenticado') || '').toLowerCase();
if (!emailLogado) window.location.href = 'index.html';

// Verifica se é o Admin (vê tudo) ou Regional
const isAdmin = emailLogado === EMAIL_ADMIN;
const regionalDoUsuario = isAdmin ? 'TODAS' : (MAPA_REGIONAIS[emailLogado] || '');

// Se não for Admin e não tiver uma regional mapeada, chuta pro index (Segurança)
if (!isAdmin && !regionalDoUsuario) window.location.href = 'index.html';

// Mostra o e-mail de quem logou no cantinho da tela
document.getElementById('usuarioLogado').textContent = emailLogado;


// 3. FUNÇÕES AUXILIARES
const $ = (id) => document.getElementById(id); // Atalho para não escrever document.getElementById toda hora

// Cria um elemento HTML de forma mais rápida
const criar = (tag, classe, texto) => {
  const e = document.createElement(tag);
  if (classe) e.className = classe;
  if (texto !== undefined) e.textContent = texto;
  return e;
};

// Limpa o texto (deixa maiúsculo e sem espaços) para podermos comparar
const norm = (v) => String(v || '').trim().toUpperCase().replace(/\s+/g, '');

// Função "caçadora de dados". Ela procura em várias chaves possíveis para achar a informação que quero
function pegar(item, nomes) {
  for (const n of nomes) if (item[n] !== undefined && item[n] !== null && String(item[n]).trim() !== '') return item[n];
  for (const c of Object.keys(item)) if (nomes.some(n => c.toLowerCase().includes(n.toLowerCase()))) {
    if (item[c] !== undefined && item[c] !== null && String(item[c]).trim() !== '') return item[c];
  }
  return '';
}

const texto = (v) => (v && typeof v === 'object') ? (v.Value || '') : String(v || ''); // Lida com objetos estranhos do Power Automate
const soData = (v) => { const m = String(v || '').match(/^(\d{4}-\d{2}-\d{2})/); return m ? m[1] : ''; }; // Pega só o YYYY-MM-DD
const brData = (iso) => iso ? iso.split('-').reverse().join('/') : '—'; // Transforma YYYY-MM-DD em DD/MM/YYYY
const hojeISO = () => { const d = new Date(); return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0'); }; // Data de hoje
const diasEntre = (aISO, bISO) => Math.round((new Date(bISO + 'T00:00:00') - new Date(aISO + 'T00:00:00')) / 86400000); // Calcula diferença de dias

// Converte ISO, DD/MM/YYYY, serial do Excel ou data do JS em YYYY-MM-DD
function paraISO(v) {
  const s = String(v || '').trim(), p = (n) => String(n).padStart(2, '0');
  if (!s) return '';
  let m = s.match(/^(\d{4}-\d{2}-\d{2})/); if (m) return m[1];
  m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})/); if (m) return `${m[3]}-${m[2]}-${m[1]}`;
  if (/^\d{5}(\.\d+)?$/.test(s)) return new Date(Math.round((Number(s) - 25569) * 864e5)).toISOString().slice(0, 10);
  const d = new Date(s);
  return isNaN(d) ? '' : d.getFullYear() + '-' + p(d.getMonth() + 1) + '-' + p(d.getDate());
}

// Regras de prazo (reaproveitadas nos cartões, nos filtros e na tabela)
const atrasadoFn = (i, h) => i.grupo !== 'fim' && !!i.prevFim && i.prevFim < h;
const proximoFn = (i, h) => i.grupo !== 'fim' && !!i.prevFim && i.prevFim >= h && diasEntre(h, i.prevFim) <= 7;
const FILTROS_SIT = {
  pend: (i) => i.grupo === 'pend', and: (i) => i.grupo === 'and', fim: (i) => i.grupo === 'fim',
  atr: (i) => atrasadoFn(i, hojeISO()), prox: (i) => proximoFn(i, hojeISO())
};
// Selo de situação de cada linha da tabela: [classe, texto]
function selo(i, hoje) {
  if (i.grupo === 'fim') return ['finalizado', 'Concluído'];
  if (!i.prevFim) return ['pendente', i.grupo === 'and' ? 'Em andamento' : 'Sem prazo'];
  const d = diasEntre(hoje, i.prevFim);
  return d < 0 ? ['atrasado', 'Atrasado ' + (-d) + 'd'] : ['pendente', d === 0 ? 'Vence hoje' : 'Vence em ' + d + 'd'];
}

// Função que conversa com o Power Automate
async function chamarFluxo(payload, url) {
  const r = await fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(payload) });
  if (!r.ok) throw new Error(await r.text());
  const t = await r.text();
  return t ? JSON.parse(t) : {};
}

//  NORMALIZAÇÃO DOS DADOS (Arrumando a bagunça do Excel/API)

// Função blindada para extrair o mês (YYYY-MM) de qualquer formato de data
function extrairMes(valor) {
  if (!valor) return '';
  const str = String(valor).trim();

  // 1. Formato ISO: YYYY-MM-DD (ex: 2026-11-18)
  const iso = str.match(/^(\d{4})-(\d{2})-\d{2}/);
  if (iso) return `${iso[1]}-${iso[2]}`;

  // 2. Formato Brasileiro: DD/MM/YYYY (ex: 18/11/2026)
  const br = str.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  if (br) return `${br[3]}-${br[2]}`;

  // 3. Serial numérico do Excel (ex: 46344)
  if (/^\d{5}(\.\d+)?$/.test(str)) {
    const dExcel = new Date(Math.round((Number(str) - 25569) * 86400 * 1000));
    if (!isNaN(dExcel.getTime())) {
      return dExcel.getUTCFullYear() + '-' + String(dExcel.getUTCMonth() + 1).padStart(2, '0');
    }
  }

  // 4. Fallback padrão do JavaScript
  const d = new Date(str);
  if (!isNaN(d.getTime())) {
    return d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0');
  }

  return '';
}

function normalizar(item) {
  const sit = String(texto(pegar(item, ['Situacao', 'situacao', 'Status', 'status']))).trim().toLowerCase();
  
  let grupo = 'pend'; 
  if (sit === 'finalizado' || sit === 'concluído' || sit === 'concluido') grupo = 'fim';
  else if (sit === 'em andamento') grupo = 'and';

  // Adicionamos 'Data' e 'data' na lista para garantir que ache o campo de data
  const criado = texto(pegar(item, [
    'criadoEm', 'CriadoEm', 'Created', 'Criado', 
    'DataCriacao', 'DataAbertura', 'Data', 'data'
  ]));
  
  const mes = extrairMes(criado);

  return {
    id: String(pegar(item, ['idFormulario', 'IDFormulario']) || pegar(item, ['ID', 'id']) || ''),
    problema: texto(pegar(item, ['Problema', 'problema'])),
    regional: texto(pegar(item, ['Regional', 'regional'])),
    area: texto(pegar(item, ['Area', 'area', 'Área'])),
    responsavel: texto(pegar(item, ['Responsavel', 'responsavel', 'Responsável'])),
    grupo,
    mes,
    prevFim: soData(pegar(item, ['DataPrevisaoConclusao', 'dataPrevisaoConclusao', 'PrevisaoConclusao', 'Prazo', 'prazo'])),
    prevIni: soData(pegar(item, ['DataPrevisaoInicio'])),
    iniReal: soData(pegar(item, ['DataInicioReal'])),
    fimReal: soData(pegar(item, ['DataConclusaoReal'])),
    criado: paraISO(criado),
    causa: texto(pegar(item, ['Causa'])),
    plano: texto(pegar(item, ['Plano'])),
    comentario: texto(pegar(item, ['Comentario']))
  };
}

//  ESTADO GLOBAL DO DASHBOARD

let todos = []; // Aqui ficam todos os dados vindos do Power Automate
const CORES = { 
  pend: '#E30613', // Vermelho Total Express
  and:  '#003366', // Azul Total Express
  fim:  '#17703a'  // Verde (mantido para indicar concluído)
};
const ROTULOS = { pend: 'Pendente de preenchimento', and: 'Em andamento', fim: 'Concluído' };
let filtroSit = '';          // filtro aplicado pelos cartões: pend, and, fim, atr ou prox
let modoTabela = 'atencao';  // 'atencao' (atrasados e próximos) ou 'todas'


//  CARREGAMENTO DOS DADOS

async function carregar() {
  $('dashMsg').hidden = false;
  $('dashMsg').textContent = 'Carregando...';
  $('dashConteudo').hidden = true;
  
  try {
    // Chama o fluxo do Power Automate
    const res = await chamarFluxo({ acao: 'listar', emailLogado }, URL_LISTAR);
    const brutos = res.value || res.itens || res;
    
    // Filtra para manter apenas itens válidos (que tenham "problema")
    const validos = (Array.isArray(brutos) ? brutos : []).filter(i => i && /problema/i.test(JSON.stringify(i)));
    todos = validos.map(normalizar);

    // Se NÃO for admin, filtra para ver apenas os dados da própria regional
    if (!isAdmin) todos = todos.filter(i => !i.regional || norm(i.regional) === norm(regionalDoUsuario));

    montarFiltros(); // Monta as caixinhas de seleção
    desenhar();
    $('atualizadoEm').textContent = 'Atualizado às ' + new Date().toLocaleTimeString('pt-BR', { hour: '2-digit', minute: '2-digit' });
    
    // Esconde a mensagem de "Carregando" e mostra o conteúdo
    $('dashMsg').hidden = true;
    $('dashConteudo').hidden = false;
  } catch (e) {
    console.error(e);
    $('dashMsg').textContent = 'Não foi possível carregar os dados.';
  }
}


//  FILTROS (Montagem e Aplicação)

function montarFiltros() {
  const preencher = (sel, valores) => {
    const atual = sel.value;
    sel.innerHTML = '<option value="">Todas</option>';
    // Pega os valores únicos, ordena e coloca no select
    [...new Set(valores.filter(Boolean))].sort().forEach(v => sel.append(new Option(v, v)));
    sel.value = atual;
  };
  preencher($('fRegional'), todos.map(i => i.regional));
  preencher($('fArea'), todos.map(i => i.area));
  
  // Esconde o filtro de regional se não for admin (ele só vê a dele)
  $('boxRegional').style.display = isAdmin ? '' : 'none';
}

// Filtra a lista global baseada no que o usuário selecionou na tela
function filtrados(semSit) {
  const r = $('fRegional').value, a = $('fArea').value, q = $('fBusca').value.trim().toLowerCase();
  return todos.filter(i =>
    (!r || i.regional === r) && (!a || i.area === a) &&
    (semSit || !filtroSit || FILTROS_SIT[filtroSit](i)) &&
    (!q || [i.problema, i.causa, i.plano, i.responsavel, i.id].join(' ').toLowerCase().includes(q))
  );
}

//  DESENHO DA TELA 
function desenhar() {
  const itens = filtrados(), base = filtrados(true); // base = sem o filtro dos cartões, para os números não "sumirem"
  const hoje = hojeISO();
  
  // Funções de cálculo
  const atrasado = (i) => i.grupo !== 'fim' && i.prevFim && i.prevFim < hoje;
  const contar = (g) => base.filter(i => i.grupo === g).length;
  
  const total = base.length, pend = contar('pend'), and = contar('and'), fim = contar('fim');
  const atrasados = base.filter(atrasado).length;
  const proximos = base.filter(i => proximoFn(i, hoje)).length;
  const comFim = base.filter(i => i.grupo === 'fim' && i.fimReal);
  const comPrazo = comFim.filter(i => i.prevFim).length;
  const noPrazo = comFim.filter(i => i.prevFim && i.fimReal <= i.prevFim).length;
  const durs = comFim.filter(i => i.criado).map(i => diasEntre(i.criado, i.fimReal)).filter(d => d >= 0);
  const tmp = durs.length ? Math.round(durs.reduce((a, b) => a + b, 0) / durs.length) : null;
  const taxa = total ? Math.round(fim / total * 100) : 0; // Porcentagem de concluídos

  //Bloco A: Desenha os cartõezinhos de cima (KPIs) 
  const kpis = $('kpis');
  kpis.innerHTML = '';
  [['total', 'Total de ocorrências', total, 'visão geral'],
   ['pend', 'Pendentes de preenchimento', pend, 'aguardando a regional'],
   ['and', 'Em andamento', and, 'tratativa em curso'],
   ['fim', 'Concluídas', fim, taxa + '% do total'],
   ['atr', 'Atrasadas', atrasados, 'prazo vencido'],
   ['prox', 'Vencem em 7 dias', proximos, 'ainda no prazo'],
   ['prazo', 'Concluídas no prazo', comPrazo ? Math.round(noPrazo / comPrazo * 100) + '%' : '—', comPrazo ? noPrazo + ' de ' + comPrazo : 'sem datas suficientes'],
   ['tmp', 'Tempo médio de conclusão', tmp === null ? '—' : tmp + ' dias', 'da abertura ao fim']]
    .forEach(([cls, rot, n, sub]) => {
      const k = criar('div', 'kpi ' + cls + (filtroSit === cls ? ' ativo' : ''));
      k.append(criar('small', '', rot), criar('strong', '', String(n)), criar('em', '', sub));
      if (cls === 'total' || FILTROS_SIT[cls]) {
        const alternar = () => { filtroSit = (cls === 'total' || filtroSit === cls) ? '' : cls; desenhar(); };
        k.tabIndex = 0; k.setAttribute('role', 'button'); k.title = 'Clique para filtrar o painel';
        k.addEventListener('click', alternar);
        k.addEventListener('keydown', (e) => { if (e.key === 'Enter') alternar(); });
      }
      kpis.append(k);
    });

  //  Bloco B: Desenha o Gráfico de Rosca
  const partes = [['pend', pend], ['and', and], ['fim', fim]];
  let acc = 0;
  // Calcula as fatias do gráfico em porcentagem
  const fatias = total ? partes.map(([g, n]) => {
    const ini = acc; acc += n / total * 100;
    return CORES[g] + ' ' + ini + '% ' + acc + '%';
  }).join(', ') : 'var(--borda) 0 100%';
  
  $('donut').style.background = 'conic-gradient(' + fatias + ')';
  $('donutTxt').textContent = taxa + '%';
  
  // Desenha a legenda
  const leg = $('legendaDonut');
  leg.innerHTML = '';
  partes.forEach(([g, n]) => {
    const li = criar('li');
    const cor = criar('i'); cor.style.background = CORES[g];
    li.append(cor, ROTULOS[g] + ': ' + n);
    leg.append(li);
  });

  //  Bloco C: Chama as barras laterais 
  barras($('graficoRegional'), itens, 'regional');
  barras($('graficoArea'), itens, 'area');
  barras($('graficoResp'), itens.filter(i => i.responsavel), 'responsavel', 6);

  //  Bloco D: Gráfico de Colunas (Abertas por Mês) 
  const porMes = {};
  // Conta quantos itens tem em cada mês
  itens.forEach(i => { if (i.mes) porMes[i.mes] = (porMes[i.mes] || 0) + 1; });
  
  const meses = Object.keys(porMes).sort().slice(-6); // Pega os últimos 6 meses com dados
  const max = Math.max(1, ...meses.map(m => porMes[m]));
  
  const gm = $('graficoMes');
  gm.innerHTML = '';
  if (!meses.length) gm.append(criar('p', 'vazio', 'Sem dados de data de abertura.'));
  
  meses.forEach(m => {
    const col = criar('div', 'coluna');
    const pilar = criar('div', 'pilar');
    pilar.style.height = (porMes[m] / max * 100) + '%';
    
    const partesData = m.split('-'); 
    const label = partesData.length === 2 ? `${partesData[1]}/${partesData[0].slice(2)}` : m;
    
    col.append(criar('b', '', String(porMes[m])), pilar, criar('em', '', label));
    gm.append(col);
  });

  //  Bloco E: Tabela de Planos Atrasados 
  // Filtra os atrasados ou os que vencem em até 7 dias
  const lista = (modoTabela === 'atencao' ? itens.filter(i => atrasado(i) || proximoFn(i, hoje)) : itens)
    .sort((a, b) => (a.grupo === 'fim') - (b.grupo === 'fim') || (a.prevFim || '9999').localeCompare(b.prevFim || '9999'));

  $('tabTitulo').textContent = modoTabela === 'atencao' ? 'Planos atrasados e com prazo próximo (7 dias)' : 'Todas as ocorrências';
  $('tabContagem').textContent = lista.length + (lista.length === 1 ? ' ocorrência' : ' ocorrências');
  document.querySelectorAll('[data-modo]').forEach(b => b.classList.toggle('ativo', b.dataset.modo === modoTabela));

  const tb = $('tabelaAtencao');
  tb.innerHTML = '';
  if (!lista.length) {
    const tr = criar('tr'); const td = criar('td', 'vazio-td', 'Nenhuma ocorrência para mostrar com os filtros atuais.');
    td.colSpan = 7; tr.append(td); tb.append(tr);
  }

  lista.forEach(i => {
    const tr = criar('tr', 'clicavel'); tr.tabIndex = 0;
    const [tipo, rotulo] = selo(i, hoje);
    const tdSit = criar('td'); tdSit.append(criar('span', 'badge ' + tipo, rotulo));
    tr.append(
      criar('td', '', i.id.length > 10 ? i.id.slice(0, 8) + '...' : i.id),
      criar('td', '', i.regional), criar('td', '', i.area),
      criar('td', 'prob', i.problema), criar('td', '', i.responsavel || '—'),
      criar('td', '', brData(i.prevFim)), tdSit
    );

    // Linha de detalhes (abre ao clicar)
    const det = criar('tr', 'detalhe'); det.hidden = true;
    const td = criar('td'); td.colSpan = 7;
    const grade = criar('div', 'det-grade');
    [['Causa raiz', i.causa], ['Plano de ação', i.plano], ['Último comentário', i.comentario],
     ['Aberta em', brData(i.criado)], ['Previsão de início', brData(i.prevIni)], ['Início real', brData(i.iniReal)],
     ['Conclusão real', brData(i.fimReal)], ['ID completo', i.id]].forEach(([r, v]) => {
      const d = criar('div', 'det-item'); d.append(criar('small', '', r), criar('p', '', v || '—')); grade.append(d);
    });
    td.append(grade); det.append(td);

    const abrir = () => { det.hidden = !det.hidden; tr.classList.toggle('aberta', !det.hidden); };
    tr.addEventListener('click', abrir);
    tr.addEventListener('keydown', (e) => { if (e.key === 'Enter') abrir(); });
    tb.append(tr, det);
  });
}

//  DESENHAR BARRAS HORIZONTAIS (Usado para Regional e Área)

function barras(el, itens, campo, limite = 99) {
  el.innerHTML = '';
  const grupos = {};
  
  // Agrupa os itens por regional ou por área
  itens.forEach(i => {
    const k = i[campo] || 'N/D';
    (grupos[k] = grupos[k] || { pend: 0, and: 0, fim: 0, t: 0 });
    grupos[k][i.grupo]++; 
    grupos[k].t++; // Total
  });
  
  // Ordena do maior para o menor
  const chaves = Object.keys(grupos).sort((a, b) => grupos[b].t - grupos[a].t).slice(0, limite);
  if (!chaves.length) { el.append(criar('p', 'vazio', 'Sem dados.')); return; }
  
  const max = Math.max(...chaves.map(k => grupos[k].t));
  
  chaves.forEach(k => {
    const g = grupos[k];
    const linha = criar('div', 'barra-linha');
    const trilho = criar('div', 'barra-trilho');
    trilho.style.width = (g.t / max * 100) + '%'; // Define o tamanho da barra baseada no maior valor
    
    // Pinta as fatias coloridas dentro da barra
    ['pend', 'and', 'fim'].forEach(s => {
      if (!g[s]) return;
      const seg = criar('span', 'leg-' + s);
      seg.style.width = (g[s] / g.t * 100) + '%';
      seg.title = ROTULOS[s] + ': ' + g[s];
      trilho.append(seg);
    });
    
    const nome = criar('div', 'nome', k); nome.title = k;
    const caixa = criar('div'); caixa.append(trilho);
    
    linha.append(nome, caixa, criar('div', 'num', String(g.t)));
    el.append(linha);
  });
}

//  EXPORTAR CSV (respeita os filtros da tela; abre direto no Excel)
function exportarCSV() {
  const cab = ['ID', 'Regional', 'Área', 'Problema', 'Causa raiz', 'Plano de ação', 'Responsável', 'Situação', 'Aberta em', 'Previsão de conclusão', 'Conclusão real', 'Comentário'];
  const cel = (v) => { let s = String(v ?? ''); if (/^[=+\-@]/.test(s)) s = "'" + s; return '"' + s.replace(/"/g, '""') + '"'; };
  const linhas = filtrados().map(i => [i.id, i.regional, i.area, i.problema, i.causa, i.plano, i.responsavel, ROTULOS[i.grupo], brData(i.criado), brData(i.prevFim), brData(i.fimReal), i.comentario]);
  const csv = '\uFEFF' + [cab, ...linhas].map(l => l.map(cel).join(';')).join('\r\n');
  const a = criar('a');
  a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
  a.download = 'plano-de-acao-' + hojeISO() + '.csv';
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1000);
}

//  EVENTOS E START (Inicialização)

// Se mudar o filtro, desenha de novo
['fRegional', 'fArea'].forEach(id => $(id).addEventListener('change', desenhar));
$('fBusca').addEventListener('input', desenhar);
$('btnAtualizar').addEventListener('click', carregar);
$('btnExportar').addEventListener('click', exportarCSV);
document.querySelectorAll('[data-modo]').forEach(b => b.addEventListener('click', () => { modoTabela = b.dataset.modo; desenhar(); }));

// Roda tudo na primeira vez que abre a página
carregar();