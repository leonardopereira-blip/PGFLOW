import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import vm from 'node:vm';
import {execFileSync} from 'node:child_process';
import {createHash} from 'node:crypto';
import {isDeepStrictEqual} from 'node:util';
import {createRequire} from 'node:module';
import {initAuth} from '../node_modules/@google/clasp/build/src/auth/auth.js';
import {initClaspInstance} from '../node_modules/@google/clasp/build/src/core/clasp.js';
const require=createRequire(import.meta.url);
const {google}=require('../node_modules/googleapis');
const mx=require('../tools/molde-node.cjs');
const modelos = [['FORMA CERTA','1IHF8gtkoAMty56oFLB67BoexcsDa2Dnn','e7ab6ab5944e046882d725d3c4c2a055aec4571b1e8139a010b2bf826c17c480','FormaCerta']];
const hash=s=>createHash('sha256').update(s).digest('hex');
const key=f=>f.type+':'+f.remotePath;
const hashes=files=>Object.fromEntries(files.map(f=>[key(f),hash(f.source.replace(/\r\n/g,'\n'))]));
const igual=(a,b)=>isDeepStrictEqual(a,b);
const output=t=>{console.log(t);if(process.env.GITHUB_STEP_SUMMARY)fs.appendFileSync(process.env.GITHUB_STEP_SUMMARY,t+'\n');};
const authPath=path.join(os.homedir(),'.clasprc.json');
const pasta=fs.mkdtempSync(path.join(os.tmpdir(),'pgflow-principal-v2-'));
let stage='autenticação';
try {
  const scriptId='1jaTpQs2B7fqtPnjZ4oaC7RDGnq_eMm1cE2t_fFtopxJlV8Hc97VRjUgu';
  if(JSON.parse(fs.readFileSync('.clasp.json','utf8')).scriptId!==scriptId)throw Error('Projeto PGFLOW não corresponde.');
  fs.writeFileSync(authPath,JSON.stringify(JSON.parse(process.env.CLASPRC_JSON)),{mode:0o600});
  const {credentials}=await initAuth({});
  const clasp=await initClaspInstance({credentials});
  const script=google.script({version:'v1',auth:credentials});
  const drive=google.drive({version:'v3',auth:credentials});
  const remoto=()=>clasp.files.fetchRemote();
  const head=await remoto(), antes=hashes(head);
  const alvo=(await clasp.project.listDeployments()).results.filter(d=>
    String(d.deploymentId||'').endsWith('c-pAgtrC2A') &&
    (d.entryPoints||[]).some(e=>e.entryPointType==='WEB_APP'));
  if(alvo.length!==1)throw Error('Implantação PGFlow /exec ambígua; nada foi alterado.');
  const baseVersao=Number(alvo[0].deploymentConfig.versionNumber);
  if(!baseVersao || baseVersao<139)throw Error('O /exec mudou desde a última conferência; nada foi publicado.');
  const base=await clasp.files.fetchRemote(baseVersao);
  const baseHashes=hashes(base);
  const src=base.map(f=>({...f}));
  const diffs=(a,b)=>[...new Set([...Object.keys(a),...Object.keys(b)])].filter(k=>a[k]!==b[k]);
  output('Base /exec: v'+baseVersao+'. Módulos diferentes no DEV: '+diffs(antes,baseHashes).join(', '));
  const principal=src.find(f=>f.remotePath==='PrincipalRicargraf');
  if(!principal)throw Error('Geração Principal V2 ausente.');
  const inclusoes=[];
  const originais={};
  for(const [grafica,id,wanted,label] of modelos){
    stage='ler e mapear '+grafica;
    // Localizador de projeto para staging privado, sem alterar permissões.
    // Drive ACL stays owner-only; this locator does not authorize download.
    const r=await drive.files.get({fileId:id,alt:'media',supportsAllDrives:true},{responseType:'arraybuffer'});
    const bytes=Buffer.from(r.data);
    if(bytes.length!==15731076||hash(bytes)!==wanted)throw Error('Original não corresponde ao anexo recebido.');
    const file=path.join(pasta,'CALCULADORA '+grafica+' - LIVROS PRINCIPAIS COL 2027 V2.xlsx');
    fs.writeFileSync(file,bytes);originais[grafica]=file;
    const result=execFileSync(process.execPath,['--max-old-space-size=6000','tools/mapear-molde.cjs',file,label+'PrincipalCalc'],
      {encoding:'utf8',timeout:150000,maxBuffer:2000000});
    const remotePath='Molde'+label+'PrincipalCalc';
    const source=fs.readFileSync(remotePath+'.js','utf8');
    new vm.Script(source);
    inclusoes.push({type:'SERVER_JS',remotePath,source});
    output(grafica+' original verificado e mapeado: '+result.trim());
  }
  if(!src.some(f=>f.remotePath==='PrincipalProtecaoV2'))throw Error('Proteção V2 ausente.');
  stage='substituir só o molde Forma Certa';
  const anterior=src.find(f=>key(f)===key(inclusoes[0]));
  if(!anterior || !principal.source.includes("case 'FORMA CERTA':return _moldeFormaCertaPrincipalCalc_();"))
    throw Error('Molde Forma Certa ausente na produção.');
  const graficas=JSON.parse(/var PRINCIPAL_GRAFICAS_V2=(\[[^\r\n]+\]);/.exec(principal.source)[1]);
  const novo=src.map(f=>key(f)===key(anterior)?inclusoes[0]:f);
  const expected=hashes(novo);
  const alterados=Object.keys(expected).filter(k=>expected[k]!==baseHashes[k]);
  if(!igual(alterados,['SERVER_JS:MoldeFormaCertaPrincipalCalc']))
    throw Error('Alteração fora do escopo ou modelo já ativo.');

  stage='testar o gerador real no mesmo código da implantação';
  const modules=new Map(novo.map(f=>[f.remotePath,f.source]));
  const util=mx.utilitiesNode();
  util.zip=(parts,name)=>util.newBlob(mx.escreverZip(parts.map(p=>({nome:p.getName(),dados:p.getBytes()}))), 'application/zip',name);
  const ctx=vm.createContext({Utilities:util,console});
  for(const n of ['MoldeXlsx','MacroProtecao','ProtecaoLogprint','ValidaReentradasSPG','ReentradasExcel',
    'PrincipalSPGSelecao','PrincipalProtecaoV2','PrincipalRicargraf','MoldeLogprintDepara','MoldeBercromPrincipalCalc','MoldeLogprintPrincipalCalc',...inclusoes.filter(f=>f.remotePath.startsWith('Molde')).map(f=>f.remotePath)]){
    if(!modules.has(n))throw Error('Dependência real ausente: '+n);
    vm.runInContext(modules.get(n),ctx,{filename:n+'.js'});
  }
  const chamadas=vm.runInContext(String.raw`(function(g){
    var ks=['200713648','SKU-TESTE-02','SKU-TESTE-03'], tech=['DIGITAL','PLANA','ROTATIVA'];
    var tecs=new Map(ks.map(function(k,i){return [k,tech[i]];})), nums={};
    ks.forEach(function(k,i){nums[k]={avulso:i+1,kit:10,maleta:3,total:i+14};});
    var nc={porSku:nums,calc:ks.map(function(k){return {kit:k,sku:k,quant:nums[k].total};}),
      especificacoes:ks.map(function(k){var r=Array(80).fill('');r[0]=k;return r;})};
    var original=_reSpConstrucaoNC_;
    _reSpConstrucaoNC_=function(){return nc;};
    var params={};
    var campos=['CAPA','FORRO / GUARDAS','MIOLO PRINCIPAL','MIOLO DO PROFESSOR','ENCARTES','ADESIVOS','AJUSTE DE PAPEL'];
    tech.forEach(function(t){params[t]={'SERVIÇO GRÁFICO - ACABAMENTO|Fornecedor':t,
      'SERVIÇO GRÁFICO - MANUSEIO & FORMAÇÃO DE KITS|Fornecedor':t};
      campos.forEach(function(k){params[t][t+' - '+k+'|Fornecimento']='GRÁFICA';});});
    var vazio={headers:[],linhas:[]};
    try{return _principalLivros_({espec:vazio,tiragem:vazio,arvore:vazio,tecnologias:tecs,
      miolosPadrao:new Map(),total:45},{graficas:[g],tecnologias:tech,parametros:params});}
    finally{_reSpConstrucaoNC_=original;}
  })`,ctx);
  const senha=String(vm.runInContext('_reSpSenhaHash_(RE_SP_CONFIG.senhaProtecao)',ctx));
  for(const [g,,,label] of modelos){
    stage='validar XLSX gerado de '+g;
    const model=ctx._principalMoldeV2_({graficas:[g]});
    if(model.origem.sha256!==modelos.find(x=>x[0]===g)[2])throw Error('Roteamento ao arquivo original incorreto.');
    const built=chamadas(g);
    if(built.skus!==3||built.tiragem!==45)throw Error('O gerador não preservou os itens/tiragem de teste.');
    const out=path.join(pasta,g+'-saida.xlsx');
    fs.writeFileSync(out,built.calc.getBytes());
    const geral=mx.lerZip(built.calc.getBytes(),n=>n==='xl/worksheets/sheet2.xml')[0].dados.toString('utf8');
    for(const [cell,value] of [['D6','200713648'],['D7','SKU-TESTE-02'],['D8','SKU-TESTE-03'],
      ['Z6','DIGITAL'],['Z7','PLANA'],['Z8','ROTATIVA']]){
      const re=new RegExp('<c\\b[^>]*\\br="'+cell+'"[^>]*>[\\s\\S]*?'+value+'[\\s\\S]*?<\\/c>');
      if(!re.test(geral))throw Error('Entrada de geração não conferiu em '+cell);
    }
    const audit=execFileSync('python3',['tools/auditar-protecao-principal-v2.py',originais[g],out,senha],
      {encoding:'utf8',timeout:130000,maxBuffer:2000000});
    output(g+': '+audit.trim());
    global.gc?.();
  }

  // Exercita também dois modelos já publicados para cobrir a correção compartilhada.
  for(const g of ['BERCROM','LOGPRINT']){
    stage='validar regressão de proteção em '+g;
    const m=ctx._principalMoldeV2_({graficas:[g]});
    const entrada=path.join(pasta,g+'-perfil-original.xlsx');
    const origParts=ctx._mxGerarArquivos_(m).filter(p=>p.nome==='xl/styles.xml'||/^xl\/worksheets\/sheet\d+\.xml$/.test(p.nome));
    fs.writeFileSync(entrada,mx.escreverZip(origParts.map(p=>({nome:p.nome,dados:mx.bytesDoArquivo(p)}))));
    const built=chamadas(g);
    const out=path.join(pasta,g+'-regressao.xlsx');
    fs.writeFileSync(out,built.calc.getBytes());
    const audit=execFileSync('python3',['tools/auditar-protecao-principal-v2.py',entrada,out,senha],
      {encoding:'utf8',timeout:130000,maxBuffer:2000000});
    output(g+' (regressão): '+audit.trim());
    global.gc?.();
  }

  const escopo=new Set(alterados);
  for(const k of escopo)if(antes[k]!==baseHashes[k]&&antes[k]!==expected[k])throw Error('Há alterações no DEV no mesmo módulo da publicação; nada foi gravado: '+k);
  const devResult=head.map(f=>key(f)===key(anterior)?inclusoes[0]:f);
  const devExpected=hashes(devResult);
  if (!head.some(f=>key(f)===key(anterior))) throw Error('Molde ausente no DEV.');
  const deploymentId=alvo[0].deploymentId;
  let execUrl='';
  const live=async()=>(await script.projects.deployments.get({scriptId,deploymentId})).data;
  const confirma=async versao=>{
    const d=await live();
    if(Number(d.deploymentConfig?.versionNumber)!==versao)throw Error('Versão da implantação existente não conferiu.');
    return d;
  };
  const salvar=async(files)=>script.projects.updateContent({scriptId,requestBody:{files:files.map(f=>({name:f.remotePath,type:f.type,source:f.source}))}});
  const titulo='Principal V2: Forma Certa 14-12 15h27 (Nardo)';
  if(process.env.PGFLOW_TARGET==='dev'){
    stage='gravar e verificar só o DEV';
    await confirma(baseVersao);
    if(!igual(hashes(await remoto()),antes))throw Error('O DEV mudou desde a leitura; nada foi gravado.');
    await salvar(devResult);
    if(!igual(hashes(await remoto()),devExpected))throw Error('A releitura do DEV não conferiu.');
    await confirma(baseVersao);
    output('DEV CONFIRMADO: Oceano no Principal V2; /exec permanece na versão '+baseVersao+'.');
  }else{
  if(process.env.PGFLOW_TARGET!=='exec')throw Error('Destino de publicação não autorizado.');
  let versao;
  stage='confirmar a base e criar a versão';
  await confirma(baseVersao);
  if(!igual(hashes(await remoto()),antes))throw Error('Uma edição concorrente mudou o HEAD; nada foi gravado.');
  if(!igual(hashes(await clasp.files.fetchRemote(baseVersao)),baseHashes))throw Error('A base de produção não conferiu.');
  let created=false;
  try{
    await salvar(novo);
    if(!igual(hashes(await remoto()),expected))throw Error('A releitura do HEAD de publicação não conferiu.');
    const r=await script.projects.versions.create({scriptId,requestBody:{description:titulo}});
    versao=Number(r.data.versionNumber);
    if(!versao||!igual(hashes(await clasp.files.fetchRemote(versao)),expected))throw Error('A versão não coincide com as fontes testadas.');
    created=true;
  }finally{
    const atual=hashes(await remoto());
    if(igual(atual,expected)){
      await salvar(created?devResult:head);
      if(!igual(hashes(await remoto()),created?devExpected:antes))throw Error('O DEV não conferiu após recompor os arquivos.');
    }else if(!igual(atual,antes)){throw Error('O HEAD sofreu alteração concorrente; não foi sobrescrito nem houve publicação.');}
  }
  stage='publicar na implantação /exec existente';
  await confirma(baseVersao);
  if(!igual(hashes(await remoto()),devExpected))throw Error('HEAD divergiu antes da publicação.');
  const descricao='Versão '+versao+' - '+titulo;
  await clasp.project.deploy(descricao,deploymentId,versao);
  stage='confirmar /exec por releitura';
  for(let i=0;i<12;i++){
    const d=await live();
    const app=(d.entryPoints||[]).find(e=>e.entryPointType==='WEB_APP');
    if(Number(d.deploymentConfig?.versionNumber)===versao&&d.deploymentConfig?.description===descricao&&app){
      if(!igual(hashes(await clasp.files.fetchRemote(versao)),expected))throw Error('Versão ativa diverge das fontes testadas.');
      execUrl=app.webApp?.url||('https://script.google.com/macros/s/'+deploymentId+'/exec');break;
    }
    await new Promise(r=>setTimeout(r,2500));
  }
  if(!execUrl)throw Error('A releitura não confirmou a versão ativa.');
  output('PUBLICAÇÃO CONFIRMADA NO /exec: '+descricao+' | '+execUrl+' | '+graficas.length+' gráficas V2.');
  }
}catch(e){
  console.error('Falha na etapa '+stage+': '+(e.status||e.response?.status||'')+' '+String(e.message||'').split('\n')[0].slice(0,450));
  if(e.stderr && /auditar-protecao|mapear-molde/.test(String(e.message||'')))console.error(String(e.stderr).split('\n').slice(-8).join('\n'));
  process.exitCode=1;
}finally{
  fs.rmSync(authPath,{force:true});
  fs.rmSync(pasta,{recursive:true,force:true});
}
