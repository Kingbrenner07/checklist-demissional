'use strict';
const $=id=>document.getElementById(id), W='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
let employees=[],discount=false,alojamento='alojado',dias=0,batchOnlySelected=false;
const fmtMoney=n=>n.toLocaleString('pt-BR',{style:'currency',currency:'BRL'}),daily=()=>alojamento==='alojado'?61.72:33.52;
const normalize=v=>String(v??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().replace(/[^a-z0-9]/g,'');
function showStatus(m,c=''){ $('status').className=c;$('status').textContent=m; }
function excelDate(v,cell){if(v instanceof Date&&!isNaN(v))return v.toLocaleDateString('pt-BR');if(typeof v==='number'&&cell&&cell.t==='n'){const d=XLSX.SSF.parse_date_code(v);if(d)return `${String(d.d).padStart(2,'0')}/${String(d.m).padStart(2,'0')}/${d.y}`;}return String(v??'').trim();}
async function readExcel(file){const wb=XLSX.read(await file.arrayBuffer(),{type:'array',cellDates:true}),ws=wb.Sheets[wb.SheetNames[0]],matrix=XLSX.utils.sheet_to_json(ws,{header:1,defval:'',raw:true});if(!matrix.length)throw Error('A planilha está vazia.');const headers=matrix[0].map(normalize),aliases={nome:['colaborador','nome','nomecolaborador'],matricula:['matricula'],cargo:['cargo'],centro_custo:['nomccu','centrocusto','centrodecusto'],admissao:['admissao','datadeadmissao']},ix={};for(const [k,a] of Object.entries(aliases))ix[k]=headers.findIndex(h=>a.includes(h));const missing=Object.keys(ix).filter(k=>ix[k]<0);if(missing.length)throw Error('Não encontrei as colunas obrigatórias: '+missing.join(', '));const rows=[];for(let r=1;r<matrix.length;r++){const row=matrix[r];if(!row[ix.nome])continue;const o={};for(const k of Object.keys(ix))o[k]=excelDate(row[ix[k]],ws[XLSX.utils.encode_cell({r,c:ix[k]})]);o.nome=String(o.nome).trim();o.matricula=String(o.matricula).trim();rows.push(o);}if(!rows.length)throw Error('Não encontrei colaboradores na primeira aba.');return rows;}
function escapeHtml(s){return String(s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));}
function renderOptions(term=''){const q=normalize(term),found=employees.map((e,i)=>({e,i})).filter(({e})=>!q||normalize(e.nome).includes(q)||normalize(e.matricula).includes(q));$('employee').innerHTML='<option value="">Selecione um colaborador...</option>'+found.map(({e,i})=>`<option value="${i}">${escapeHtml(e.nome)} — ${escapeHtml(e.matricula)}</option>`).join('');$('searchCount').textContent=q?`${found.length} colaborador(es) encontrado(s).`:`${employees.length} colaborador(es) disponíveis.`;}
function clearEmployee(){['nome','matricula','cargo','centro','admissao'].forEach(id=>$(id).value='');}
$('excel').addEventListener('change',async e=>{const f=e.target.files[0];if(!f)return;showStatus('Lendo e validando a planilha...');try{employees=await readExcel(f);renderOptions('');renderBatchRows();$('employee').disabled=false;$('employeeSearch').disabled=false;$('generate').disabled=false;$('batchGenerate').disabled=false;showStatus(`${employees.length} colaborador(es) carregado(s) com sucesso.`,'ok');}catch(err){employees=[];$('employee').disabled=true;$('employeeSearch').disabled=true;$('generate').disabled=true;showStatus(err.message,'err');}});
$('employeeSearch').addEventListener('input',e=>{renderOptions(e.target.value);$('employee').value='';clearEmployee();});
$('employee').addEventListener('change',()=>{const e=employees[Number($('employee').value)];if(!e){clearEmployee();return;} $('nome').value=e.nome;$('matricula').value=e.matricula;$('cargo').value=e.cargo;$('centro').value=e.centro_custo;$('admissao').value=e.admissao;});
function updateCalc(){const d=Number($('dias').value||0);$('modalCalc').textContent=d>0?`${fmtMoney(daily())} × ${d} dia(s) = ${fmtMoney(daily()*d)}`:'Informe os dias para visualizar o cálculo.';}
$('noDiscount').onclick=()=>{discount=false;$('noDiscount').classList.add('active');$('yesDiscount').classList.remove('active');$('noDiscount').setAttribute('aria-pressed','true');$('yesDiscount').setAttribute('aria-pressed','false');$('calcSummary').textContent='Sem desconto de alimentação.';};
$('yesDiscount').onclick=()=>{$('modal').classList.remove('hidden');$('dias').value=dias||'';$('alojamento').value=alojamento;updateCalc();};
$('alojamento').onchange=()=>{alojamento=$('alojamento').value;updateCalc();};$('dias').oninput=updateCalc;$('cancelModal').onclick=()=>{$('modal').classList.add('hidden');};
$('confirmModal').onclick=()=>{const d=Number($('dias').value);if(!Number.isInteger(d)||d<1||d>366){alert('Informe uma quantidade de dias entre 1 e 366.');return;}dias=d;alojamento=$('alojamento').value;discount=true;$('modal').classList.add('hidden');$('noDiscount').classList.remove('active');$('yesDiscount').classList.add('active');$('noDiscount').setAttribute('aria-pressed','false');$('yesDiscount').setAttribute('aria-pressed','true');$('calcSummary').textContent=`Desconto: ${fmtMoney(daily())} × ${dias} dia(s) = ${fmtMoney(daily()*dias)}.`;};
function xmlText(el){return Array.from(el.getElementsByTagNameNS(W,'t')).map(t=>t.textContent||'').join('');}
function setParagraphText(p,v){const ts=Array.from(p.getElementsByTagNameNS(W,'t'));if(!ts.length)throw Error('Campo esperado não encontrado no modelo Word.');ts[0].textContent=v;for(let i=1;i<ts.length;i++)ts[i].textContent='';}
function setRunText(p,i,v){const ts=Array.from(p.getElementsByTagNameNS(W,'t'));if(i>=ts.length)throw Error('Campo do modelo Word não localizado ('+i+').');ts[i].textContent=v;}
const brl=n=>Number(n).toLocaleString('pt-BR',{minimumFractionDigits:2,maximumFractionDigits:2});
function parsePrize(raw){let s=String(raw||'').trim().replace(/R\$/gi,'').replace(/\s/g,'');if(!s)return 0;if(s.includes(','))s=s.replace(/\./g,'').replace(',','.');const n=Number(s);if(!Number.isFinite(n)||n<0)throw Error('Informe uma premiação válida.');return n;}
async function buildDocxBlob(emp,leave,cfg,modelBuffer){
  const response=modelBuffer?null:await fetch('./modelo_checklist.docx');
  if(response&&!response.ok)throw Error(`Não foi possível carregar o modelo Word (HTTP ${response.status}). Verifique se modelo_checklist.docx está na raiz do site.`);
  const source=modelBuffer||await response.arrayBuffer();
  const zip=await JSZip.loadAsync(source),xml=await zip.file('word/document.xml').async('string'),parsed=new DOMParser().parseFromString(xml,'application/xml');
  if(parsed.getElementsByTagName('parsererror').length)throw Error('Modelo Word inválido.');
  const tables=Array.from(parsed.getElementsByTagNameNS(W,'tbl'));
  if(tables.length<2)throw Error('Estrutura do modelo Word não reconhecida.');
  const rows=Array.from(tables[0].getElementsByTagNameNS(W,'tr'));
  const vals=[`NOME: ${emp.nome}`,`MATRÍCULA: ${emp.matricula}`,`CARGO: ${emp.cargo}`,`CENTRO CUSTO: ${emp.centro_custo}`,`DATA DE ADMISSÃO: ${emp.admissao}`,`DATA DE DESLIGAMENTO: ${new Date(leave+'T12:00:00').toLocaleDateString('pt-BR')}`];
  vals.forEach((v,i)=>{const p=rows[i+1]?.getElementsByTagNameNS(W,'p')[0];if(!p)throw Error('Cabeçalho do checklist não localizado.');setParagraphText(p,v);});
  const paras=Array.from(tables[1].getElementsByTagNameNS(W,'p')),benefit=paras.find(p=>xmlText(p).includes('VALOR: R$ 201,12')&&xmlText(p).includes('NÃO'));
  if(!benefit)throw Error('Campos de desconto não localizados no modelo.');
  const hasDiscount=!!cfg.discount,rate=cfg.alojamento==='alojado'?61.72:33.52,days=Number(cfg.dias||0),prize=parsePrize(cfg.premiacao);
  setRunText(benefit,1,hasDiscount?'X':'  ');setRunText(benefit,7,hasDiscount?` ${brl(rate*days)}`:' ______');setRunText(benefit,16,hasDiscount?' ':'X');setRunText(benefit,54,prize?` ${brl(prize)}`:'                      ');
  const dateP=paras.find(p=>xmlText(p).startsWith('Data:'));
  if(dateP){const parts=leave.split('-');setRunText(dateP,2,parts[2][0]);setRunText(dateP,3,parts[2][1]);setRunText(dateP,4,'/'+parts[1]);setRunText(dateP,5,'/'+parts[0]);}
  zip.file('word/document.xml',new XMLSerializer().serializeToString(parsed));
  return zip.generateAsync({type:'blob',mimeType:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'});
}
function downloadBlob(blob,name){const url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download=name;document.body.appendChild(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),1500);}
async function generateDocx(){
  const idx=$('employee').value;if(idx===''){alert('Selecione um colaborador.');return;}
  const emp=employees[Number(idx)],leave=$('desligamento').value;if(!leave){alert('Informe a data de desligamento.');$('desligamento').focus();return;}
  if(discount&&(!dias||dias<1))throw Error('Configure o desconto de alimentação.');
  const blob=await buildDocxBlob(emp,leave,{discount,alojamento,dias,premiacao:$('premiacao').value});
  const safe=emp.nome.replace(/[\\\\/:*?"<>|]/g,'').trim();downloadBlob(blob,`CHECKLIST - ${safe}.docx`);
}
function renderBatchRows(){
  const host=$('batchRows');if(!host)return;
  host.innerHTML=employees.map((e,i)=>`<div class="batchrow" data-index="${i}">
    <label class="batchname"><input class="batch-check" type="checkbox" checked> <span><strong>${escapeHtml(e.nome)}</strong><small>Matrícula: ${escapeHtml(e.matricula)}</small></span></label>
    <label>Desligamento<input class="batch-date" type="date" required></label>
    <label>Vale-alimentação<select class="batch-va"><option value="nao">Não</option><option value="sim">Sim</option></select></label>
    <label>Alojamento<select class="batch-stay" disabled><option value="alojado">Alojado — R$ 61,72/dia</option><option value="nao_alojado">Não alojado — R$ 33,52/dia</option></select></label>
    <label>Dias<input class="batch-days" type="number" min="1" max="366" step="1" placeholder="Dias" disabled></label>
    <label>Premiação (R$)<input class="batch-prize" inputmode="decimal" placeholder="0,00"></label>
  </div>`).join('');
  host.querySelectorAll('.batchrow').forEach(row=>{
    row.querySelector('.batch-check').addEventListener('change',filterBatchRows);
    row.querySelector('.batch-va').addEventListener('change',e=>{const on=e.target.value==='sim';row.querySelector('.batch-stay').disabled=!on;row.querySelector('.batch-days').disabled=!on;});
  });
  filterBatchRows();
}
function filterBatchRows(){
  const q=normalize($('batchSearch')?.value||''),rows=Array.from(document.querySelectorAll('.batchrow'));
  let visible=0;
  rows.forEach(row=>{
    const text=normalize(row.querySelector('.batchname')?.innerText||'');
    const isSelected=!!row.querySelector('.batch-check')?.checked;
    const match=(!q||text.includes(q))&&(!batchOnlySelected||isSelected);
    row.style.display=match?'':'none';
    if(match)visible++;
  });
  const selected=rows.filter(row=>row.querySelector('.batch-check')?.checked).length;
  $('batchCount').textContent=`Exibindo ${visible} de ${employees.length} colaborador(es). ${selected} selecionado(s) no lote.`;
}
$('batchSearch').addEventListener('input',filterBatchRows);
$('batchFilterSelected').addEventListener('click',()=>{batchOnlySelected=!batchOnlySelected;$('batchFilterSelected').setAttribute('aria-pressed',String(batchOnlySelected));$('batchFilterSelected').textContent=batchOnlySelected?'Mostrar todos':'Filtrar selecionados';$('batchFilterSelected').classList.toggle('active',batchOnlySelected);filterBatchRows();});
$('batchApplyDate').addEventListener('click',()=>{const date=$('batchDefaultDate').value;if(!date){alert('Informe primeiro a data padrão.');return;}document.querySelectorAll('.batchrow .batch-check:checked').forEach(ch=>{ch.closest('.batchrow').querySelector('.batch-date').value=date;});});
$('batchSelectAll').addEventListener('click',()=>{document.querySelectorAll('.batch-check').forEach(c=>c.checked=true);filterBatchRows();});
$('batchClearAll').addEventListener('click',()=>{document.querySelectorAll('.batch-check').forEach(c=>c.checked=false);filterBatchRows();});
$('batchGenerate').addEventListener('click',async()=>{
  const btn=$('batchGenerate'),selected=Array.from(document.querySelectorAll('.batchrow')).filter(r=>r.querySelector('.batch-check').checked);
  if(!selected.length){alert('Selecione pelo menos um colaborador.');return;}
  const jobs=[];
  try{
    for(const row of selected){
      const i=Number(row.dataset.index),leave=row.querySelector('.batch-date').value,has=row.querySelector('.batch-va').value==='sim',days=Number(row.querySelector('.batch-days').value||0),stay=row.querySelector('.batch-stay').value,prize=row.querySelector('.batch-prize').value;
      if(!leave)throw Error(`Informe a data de desligamento de ${employees[i].nome}.`);
      if(has&&(!Number.isInteger(days)||days<1||days>366))throw Error(`Informe entre 1 e 366 dias de vale-alimentação para ${employees[i].nome}.`);
      parsePrize(prize);jobs.push({emp:employees[i],leave,cfg:{discount:has,alojamento:stay,dias:days,premiacao:prize}});
    }
    btn.disabled=true;btn.textContent='Gerando lote...';
    const modelResponse=await fetch('./modelo_checklist.docx');if(!modelResponse.ok)throw Error(`Não foi possível carregar o modelo Word (HTTP ${modelResponse.status}).`);
    const modelBuffer=await modelResponse.arrayBuffer(),archive=new JSZip(),used=new Set();
    for(let n=0;n<jobs.length;n++){
      const job=jobs[n],blob=await buildDocxBlob(job.emp,job.leave,job.cfg,modelBuffer);
      let base=job.emp.nome.replace(/[\\\\/:*?"<>|]/g,'').trim()||`COLABORADOR-${n+1}`;
      let filename=`CHECKLIST - ${base}.docx`;
      if(used.has(filename.toLowerCase()))filename=`CHECKLIST - ${base} - ${job.emp.matricula||n+1}.docx`;
      used.add(filename.toLowerCase());archive.file(filename,blob);
      btn.textContent=`Gerando ${n+1} de ${jobs.length}...`;
    }
    const result=await archive.generateAsync({type:'blob',compression:'DEFLATE',compressionOptions:{level:6}});
    downloadBlob(result,'CHECKLISTS_DEMISSIONAIS_LOTE.zip');
    showStatus(`Lote concluído: ${jobs.length} checklist(s) incluído(s) no ZIP.`,'ok');
  }catch(err){alert(err.message||'Erro ao gerar o lote.');}
  finally{btn.disabled=false;btn.textContent='Gerar checklists selecionados (ZIP)';}
});
$('modeIndividual').addEventListener('click',()=>{ $('individualPanel').classList.remove('hidden');$('batchPanel').classList.add('hidden');$('modeIndividual').classList.add('active');$('modeBatch').classList.remove('active');});
$('modeBatch').addEventListener('click',()=>{ $('individualPanel').classList.add('hidden');$('batchPanel').classList.remove('hidden');$('modeBatch').classList.add('active');$('modeIndividual').classList.remove('active');if(employees.length)renderBatchRows();});
$('generate').addEventListener('click',async()=>{const b=$('generate');b.disabled=true;b.textContent='Gerando documento...';try{await generateDocx();}catch(e){alert(e.message||'Erro ao gerar Word.');}finally{b.disabled=false;b.textContent='Gerar checklist em Word';}});
