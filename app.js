const $=s=>document.querySelector(s);
const norm=s=>String(s==null?'':s).normalize('NFD').replace(/[\u0300-\u036f]/g,'').toLowerCase().trim();
const dig=s=>String(s||'').replace(/\D/g,'');
const esc=s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const ST=['Novo','Contatado','Retornar','Sem interesse','Cliente'];
const M={nome:/^nome$/,fant:/fantasia/,end:/^endere/,uf:/^estado$|^uf$/,mun:/^munic|^cidade/,bai:/^bairro/,ddd:/^ddd/,t1:/^(telefone|fone)( ?1)?$/,t2:/(telefone|fone) ?2/,cont:/^contato/,doc:/cnpj|cpf/,ie:/^ins/,mail:/mail/,site:/home|site/,status:/^status$/,obs:/^observa/};
const PS=40;
let focusId='',seen={},R=[],S={},Q='',fs={uf:'',mun:'',bai:'',st:-1,tel:false,mail:false},sortBy='nome',page=0,open=new Set();
try{S=JSON.parse(localStorage.getItem('carteira-v1')||'{}')}catch(e){S={}}
function save(){try{localStorage.setItem('carteira-v1',JSON.stringify(S))}catch(e){}}

function phone(ddd,t){
  let d=dig(t); if(!d) return null;
  let full=d.length>=10?d:dig(ddd)+d;
  if(full.length>=12&&full.slice(0,2)==='55') full=full.slice(2);
  let txt=full;
  if(full.length===11) txt='('+full.slice(0,2)+') '+full.slice(2,7)+'-'+full.slice(7);
  else if(full.length===10) txt='('+full.slice(0,2)+') '+full.slice(2,6)+'-'+full.slice(6);
  else if(full.length===9||full.length===8) txt=full;
  return {full,txt,mobile:full.length===11&&full[2]==='9',ok:full.length>=10};
}

const ckey=v=>dig(v.doc)||norm(v.nome)+'|'+norm(v.mun);
function mk(v,i){
  const o={raw:v,nome:v.nome,fant:v.fant,end:v.end,uf:v.uf.toUpperCase(),mun:v.mun,bai:v.bai,cont:v.cont,doc:v.doc,ie:v.ie,mail:v.mail,site:v.site,manual:!!v._id};
  o.p=[phone(v.ddd,v.t1),phone(v.ddd,v.t2)].filter(Boolean);
  let id=v._id||dig(v.doc)||('r'+i); if(!v._id&&seen[id]) id+='_'+i; seen[id]=1; o.id=id;
  const all=[v.nome,v.fant,v.end,o.uf,v.mun,v.bai,v.cont,v.doc,v.ie,v.mail,v.site,v.ddd,v.t1,v.t2].join(' ');
  o.k=norm(all)+' '+dig(all)+' '+o.p.map(p=>p.full).join(' ');
  return o;
}
const NK='carteira-novos-v1';
function loadNew(){try{return JSON.parse(localStorage.getItem(NK)||'[]')}catch(e){return []}}
function saveNew(){try{localStorage.setItem(NK,JSON.stringify(R.filter(r=>r.manual).map(r=>Object.assign({_id:r.id},r.raw))))}catch(e){}}

function readFile(f){
  $('#msg').textContent='';
  const r=new FileReader();
  r.onload=e=>{
    try{
      const wb=XLSX.read(e.target.result,{type:'array'});
      const a=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1,defval:'',raw:false});
      init(a);
    }catch(x){$('#msg').textContent='Não consegui ler esse arquivo. Confira se é uma planilha .xlsx válida.'}
  };
  r.readAsArrayBuffer(f);
}

function init(a){
  if(!a.length){$('#msg').textContent='A planilha está vazia.';return}
  const hdr=a[0].map(norm),idx={};
  for(const k in M) idx[k]=hdr.findIndex(h=>M[k].test(h));
  if(idx.nome<0){$('#msg').textContent='Não encontrei a coluna “Nome” na primeira linha. Colunas lidas: '+a[0].map(h=>String(h).trim()).filter(Boolean).join(', ');return}
  const rows=a.slice(1).filter(r=>r.some(c=>String(c).trim())).map(r=>{
    const v={};
    for(const k in M) v[k]=idx[k]>=0?String(r[idx[k]]==null?'':r[idx[k]]).trim():'';
    return v;
  });
  seen={};
  R=rows.map(mk);
  const have=new Set(R.map(r=>ckey(r.raw)));
  loadNew().filter(v=>!have.has(ckey(v))).forEach(v=>R.push(mk(v,R.length)));
  R.forEach(r=>{
    const si=ST.findIndex(t=>norm(t)===norm(r.raw.status)),ob=r.raw.obs;
    if(si>0||ob){const x=S[r.id]||(S[r.id]={});if(si>0&&!x.s)x.s=si;if(ob&&!x.n)x.n=ob}
  });
  save();saveNew();
  fs={uf:'',mun:'',bai:'',st:-1,tel:false,mail:false};Q='';page=0;open=new Set();
  $('#q').value='';$('#ftel').checked=false;$('#fmail').checked=false;
  $('#empty').style.display='none';$('#app').style.display='grid';$('#swap').style.display=$('#add').style.display=$('#exp').style.display='';
  render();
}

const stOf=r=>(S[r.id]&&S[r.id].s)||0;
function match(r,skip){
  if(Q&&!Q.split(/\s+/).every(t=>r.k.includes(t))) return false;
  if(skip!=='uf'&&fs.uf&&r.uf!==fs.uf) return false;
  if(skip!=='mun'&&fs.mun&&r.mun!==fs.mun) return false;
  if(skip!=='bai'&&fs.bai&&r.bai!==fs.bai) return false;
  if(fs.tel&&!r.p.length) return false;
  if(fs.mail&&!r.mail) return false;
  if(fs.st>=0&&stOf(r)!==fs.st) return false;
  return true;
}
function opts(sel,key,pool,label){
  const vals=[...new Set(pool.map(r=>r[key]).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'pt'));
  if(fs[key]&&!vals.includes(fs[key])) fs[key]='';
  sel.innerHTML='<option value="">'+label+'</option>'+vals.map(v=>'<option'+(v===fs[key]?' selected':'')+' value="'+esc(v)+'">'+esc(v)+'</option>').join('');
}
function render(){
  opts($('#uf'),'uf',R,'Todos');
  opts($('#mun'),'mun',R.filter(r=>!fs.uf||r.uf===fs.uf),'Todos');
  opts($('#bai'),'bai',R.filter(r=>(!fs.uf||r.uf===fs.uf)&&(!fs.mun||r.mun===fs.mun)),'Todos');
  const base=R.filter(r=>{const s=fs.st;fs.st=-1;const m=match(r);fs.st=s;return m});
  const cnt=ST.map((_,i)=>base.filter(r=>stOf(r)===i).length);
  $('#chips').innerHTML='<button class="chip'+(fs.st<0?' on':'')+'" data-st="-1">Todos '+base.length+'</button>'+
    ST.map((n,i)=>'<button class="chip'+(fs.st===i?' on':'')+'" data-st="'+i+'"><i style="background:var(--c-'+['novo','contatado','retornar','sem','cliente'][i]+')"></i>'+n+' '+cnt[i]+'</button>').join('');
  let L=R.filter(r=>match(r));
  L.sort((a,b)=>{
    if(sortBy==='st') return stOf(a)-stOf(b)||a.nome.localeCompare(b.nome,'pt');
    return (a[sortBy]||'').localeCompare(b[sortBy]||'','pt',{numeric:true})||a.nome.localeCompare(b.nome,'pt');
  });
  if(focusId){const ix=L.findIndex(r=>r.id===focusId);if(ix>=0) page=Math.floor(ix/PS)}
  const pages=Math.max(1,Math.ceil(L.length/PS)); if(page>=pages) page=pages-1;
  $('#count').textContent=L.length.toLocaleString('pt-BR')+' de '+R.length.toLocaleString('pt-BR')+' clientes';
  $('#list').innerHTML=L.length?L.slice(page*PS,page*PS+PS).map(row).join(''):'<div class="none">Nenhum cliente com esses filtros.</div>';
  $('#pg').innerHTML=pages>1?'<button class="btn" data-pg="-1"'+(page===0?' disabled':'')+'>Anterior</button><span>Página '+(page+1)+' de '+pages+'</span><button class="btn" data-pg="1"'+(page>=pages-1?' disabled':'')+'>Próxima</button>':'';
  if(focusId){const el=[...document.querySelectorAll('.row')].find(x=>x.dataset.id===focusId);if(el){el.classList.add('flash');el.scrollIntoView({block:'center'})}focusId=''}
}
function siteUrl(s){s=s.trim();if(!s) return '';if(/^https?:\/\//i.test(s)) return s;return /^[\w.-]+\.[a-z]{2,}/i.test(s)?'https://'+s:''}
function row(r){
  const s=stOf(r),isOpen=open.has(r.id),n=(S[r.id]&&S[r.id].n)||'';
  const pills=r.p.map(p=>{
    if(p.mobile) return '<a class="pill wa" target="_blank" rel="noopener" href="https://wa.me/55'+p.full+'" title="Abrir no WhatsApp">WhatsApp '+esc(p.txt)+'</a>';
    return '<a class="pill" href="tel:+55'+p.full+'" title="Ligar">'+esc(p.txt)+'</a>';
  }).join('');
  const mail=r.mail?'<a class="pill" href="mailto:'+esc(r.mail.split(/[;,\s]+/)[0])+'">E-mail</a>':'';
  const su=siteUrl(r.site);
  let h='<article class="row s'+s+'" data-id="'+esc(r.id)+'"><div class="main"><div class="who"><b>'+esc(r.nome)+(r.manual?' <em class="tag">novo</em>':'')+'</b>'+(r.fant&&r.fant!==r.nome?'<span>'+esc(r.fant)+'</span>':'')+'</div>'+
    '<div class="loc">'+esc([r.mun,r.uf].filter(Boolean).join(' – '))+(r.bai?'<br>'+esc(r.bai):'')+'</div>'+
    '<div class="acts">'+pills+mail+'<select class="stsel" aria-label="Status">'+ST.map((t,i)=>'<option value="'+i+'"'+(i===s?' selected':'')+'>'+t+'</option>').join('')+'</select></div></div>';
  if(isOpen) h+='<div class="more"><div><small>Endereço</small>'+esc(r.end||'—')+'</div><div><small>Contato</small>'+esc(r.cont||'—')+'</div><div><small>CNPJ/CPF</small>'+esc(r.doc||'—')+'</div><div><small>Inscrição estadual</small>'+esc(r.ie||'—')+'</div><div><small>E-mail</small>'+esc(r.mail||'—')+'</div><div><small>Site</small>'+(su?'<a href="'+esc(su)+'" target="_blank" rel="noopener">'+esc(r.site)+'</a>':esc(r.site||'—'))+'</div><div class="obs"><small>Observações (salvas só neste navegador)</small><textarea class="note" placeholder="Ex.: pediu retorno na sexta">'+esc(n)+'</textarea></div>'+(r.manual?'<div class="obs"><button class="btn" data-act="edit">Editar cadastro</button> <button class="btn" data-act="del">Excluir cadastro</button></div>':'')+'</div>';
  return h+'</article>';
}

$('#q').oninput=e=>{Q=norm(e.target.value);page=0;render()};
$('#uf').onchange=e=>{fs.uf=e.target.value;fs.mun='';fs.bai='';page=0;render()};
$('#mun').onchange=e=>{fs.mun=e.target.value;fs.bai='';page=0;render()};
$('#bai').onchange=e=>{fs.bai=e.target.value;page=0;render()};
$('#ftel').onchange=e=>{fs.tel=e.target.checked;page=0;render()};
$('#fmail').onchange=e=>{fs.mail=e.target.checked;page=0;render()};
$('#sort').onchange=e=>{sortBy=e.target.value;page=0;render()};
$('#clear').onclick=()=>{fs={uf:'',mun:'',bai:'',st:-1,tel:false,mail:false};Q='';$('#q').value='';$('#ftel').checked=false;$('#fmail').checked=false;page=0;render()};
$('#chips').onclick=e=>{const b=e.target.closest('.chip');if(b){fs.st=+b.dataset.st;page=0;render()}};
$('#pg').onclick=e=>{const b=e.target.closest('[data-pg]');if(b){page+=+b.dataset.pg;render();scrollTo(0,0)}};
$('#list').onclick=e=>{
  const ab=e.target.closest('[data-act]');
  if(ab){
    const el=ab.closest('.row'),r=R.find(x=>x.id===el.dataset.id);
    if(ab.dataset.act==='edit') openForm(r);
    else if(!ab.dataset.sure){ab.dataset.sure=1;ab.textContent='Confirmar exclusão'}
    else{R=R.filter(x=>x!==r);delete S[r.id];save();saveNew();open.delete(r.id);render()}
    return;
  }
  if(e.target.closest('a,select,textarea,button')) return;
  const el=e.target.closest('.row');if(!el) return;
  const id=el.dataset.id;open.has(id)?open.delete(id):open.add(id);render();
};
$('#list').onchange=e=>{
  const el=e.target.closest('.row');if(!el) return;const id=el.dataset.id;
  S[id]=S[id]||{};
  if(e.target.classList.contains('stsel')){S[id].s=+e.target.value;save();render()}
  else if(e.target.classList.contains('note')){S[id].n=e.target.value;save()}
};
const pick=()=>$('#file').click();
$('#drop').onclick=pick;$('#swap').onclick=pick;
$('#drop').onkeydown=e=>{if(e.key==='Enter'||e.key===' '){e.preventDefault();pick()}};
$('#file').onchange=e=>{if(e.target.files[0]) readFile(e.target.files[0]);e.target.value=''};
['dragover','dragenter'].forEach(t=>document.addEventListener(t,e=>{e.preventDefault();$('#drop').classList.add('over')}));
['dragleave','drop'].forEach(t=>document.addEventListener(t,e=>{e.preventDefault();$('#drop').classList.remove('over')}));
document.addEventListener('drop',e=>{const f=e.dataTransfer&&e.dataTransfer.files[0];if(f) readFile(f)});

/* ---------- Cadastro de cliente ---------- */
const FIELDS=[['nome','Nome *','full'],['fant','Nome fantasia'],['doc','CNPJ/CPF'],['ie','Inscrição estadual'],['end','Endereço','full'],['uf','Estado (UF)','','dl-uf'],['mun','Município','','dl-mun'],['bai','Bairro','','dl-bai'],['ddd','DDD'],['t1','Telefone'],['t2','Telefone 2'],['cont','Contato'],['mail','E-mail'],['site','Site']];
const frm=$('#frm');let editing=null;
$('#fields').innerHTML=FIELDS.map(f=>'<label'+(f[2]==='full'?' class="full"':'')+'>'+f[1]+'<input name="'+f[0]+'"'+(f[3]?' list="'+f[3]+'"':'')+(f[0]==='uf'?' maxlength="2"':'')+(['ddd','t1','t2'].includes(f[0])?' inputmode="tel"':'')+' autocomplete="off"></label>').join('');
function fillDL(){
  ['uf','mun','bai'].forEach(k=>{
    const vals=[...new Set(R.map(x=>x[k]).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'pt')).slice(0,500);
    $('#dl-'+k).innerHTML=vals.map(x=>'<option value="'+esc(x)+'">').join('');
  });
}
function toast(t){const el=$('#toast');el.textContent=t;el.classList.add('show');clearTimeout(toast.t);toast.t=setTimeout(()=>el.classList.remove('show'),3000)}
function openForm(r){
  editing=r||null;
  $('#dt').textContent=r?'Editar cadastro':'Novo cliente';
  $('#ferr').textContent='';$('#ferr').className='';
  FIELDS.forEach(f=>frm.elements[f[0]].value=r?(r.raw[f[0]]||''):'');
  fillDL();
  $('#fmore').hidden=!!r;
  $('#dlg').showModal();frm.elements.nome.focus();
}
frm.onsubmit=e=>{
  e.preventDefault();$('#ferr').className='';
  const v={_id:editing?editing.id:'n'+Date.now()};
  FIELDS.forEach(f=>v[f[0]]=frm.elements[f[0]].value.trim());
  if(!v.nome){$('#ferr').textContent='Informe o nome do cliente.';return}
  const dg=dig(v.doc),dup=dg&&R.find(x=>x!==editing&&dig(x.doc)===dg);
  if(dup){$('#ferr').textContent='Já existe um cliente com este CNPJ/CPF: '+dup.nome+'.';return}
  const o=mk(v,R.length);
  if(editing) R[R.indexOf(editing)]=o; else R.push(o);
  saveNew();
  if(!editing&&e.submitter&&e.submitter.dataset.more){
    FIELDS.forEach(f=>frm.elements[f[0]].value='');
    fillDL();render();
    $('#ferr').className='ok';$('#ferr').textContent='Salvo: '+v.nome+'. Pode cadastrar o próximo.';
    frm.elements.nome.focus();
    return;
  }
  $('#dlg').close();
  fs={uf:'',mun:'',bai:'',st:-1,tel:false,mail:false};Q='';
  $('#q').value='';$('#ftel').checked=false;$('#fmail').checked=false;
  open.add(o.id);focusId=o.id;render();
  toast('Cliente salvo: '+v.nome);
};
$('#add').onclick=()=>openForm();
$('#fcancel').onclick=()=>$('#dlg').close();

/* ---------- Exportar planilha ---------- */
$('#exp').onclick=()=>{
  const H=['Nome','N Fantasia','Endereco','Estado','Municipio','Bairro','DDD','Telefone','Telefone 2','Contato','CNPJ/CPF','Ins. Estad.','E-Mail','Home-Page','Status','Observações'];
  const K=['nome','fant','end','uf','mun','bai','ddd','t1','t2','cont','doc','ie','mail','site'];
  const aoa=[H].concat(R.map(r=>K.map(k=>r.raw[k]||'').concat([ST[stOf(r)],(S[r.id]&&S[r.id].n)||''])));
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,XLSX.utils.aoa_to_sheet(aoa),'Clientes');
  XLSX.writeFile(wb,'carteira-de-clientes.xlsx');
};
