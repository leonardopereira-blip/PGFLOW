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
const modelos = [["PIFFERPRINT","1qRZ1kU-8u9-e94qMGWBo1BUO-tzGvNwX","4c9f2ecc70bc337e0728800c41a075248ea59f0908e14b542f7753682bc56476","Pifferprint"]];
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
  const src=await remoto(), antes=hashes(src);
  const alvo=(await clasp.project.listDeployments()).results.filter(d=>
    String(d.deploymentId||'').endsWith('c-pAgtrC2A') &&
    (d.entryPoints||[]).some(e=>e.entryPointType==='WEB_APP'));
  if(alvo.length!==1 || alvo[0].deploymentConfig.versionNumber!==136 ||
    alvo[0].deploymentConfig.description!=='Versão 136 - Principal V2: São Francisco')throw Error('Implantação /exec mudou desde a auditoria.');
  if(!igual(hashes(await clasp.files.fetchRemote(136)),antes))throw Error('Produção e HEAD divergiram. Nada alterado.');
  const principal=src.find(f=>f.remotePath==='PrincipalRicargraf');
  if(!principal)throw Error('Geração Principal V2 ausente.');
  const inclusoes=[];
  const originais={};
  for(const [grafica,id,wanted,label] of modelos){
    stage='ler e mapear '+grafica;
    const r=await drive.files.get({fileId:id,alt:'media',supportsAllDrives:true},{responseType:'arraybuffer'});
    const bytes=Buffer.from(r.data);
    if(hash(bytes)!==wanted)throw Error('Original não corresponde ao anexo recebido.');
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
  stage='substituir exclusivamente Pifferprint';
  const p=principal.source;
  const m=/var PRINCIPAL_GRAFICAS_V2=(\[[^\r\n]+\]);/.exec(p);
  if(!m||JSON.parse(m[1]).length!==11||!JSON.parse(m[1]).includes('PIFFERPRINT')||!p.includes("case 'PIFFERPRINT':return _moldePifferprintPrincipalCalc_();"))throw Error('Roteamento da Pifferprint ausente.');
  if(!p.includes('_pv2ProtecaoAplicar_(xml,book.perfisV2&&book.perfisV2[k])'))throw Error('Proteção de células ausente.');
  if(inclusoes.length!==1||src.filter(f=>key(f)===key(inclusoes[0])).length!==1)throw Error('Molde original ausente ou duplicado.');
  const novo=src.map(f=>key(f)===key(inclusoes[0])?inclusoes[0]:f);
  const expected=hashes(novo);
  const alterados=Object.keys(expected).filter(k=>expected[k]!==antes[k]);
  if(!igual(alterados,['SERVER_JS:MoldePifferprintPrincipalCalc']))throw Error('A substituição não corresponde ao escopo exclusivo da Pifferprint.');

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

  stage='conferir e salvar DEV';
  if(!igual(hashes(await remoto()),antes))throw Error('Uma edição concorrente mudou o HEAD; nada foi gravado.');
  const payload=novo.map(f=>({name:f.remotePath,type:f.type,source:f.source}));
  output('Escopo: '+alterados.join(', ')+'. V1, Reentradas, SPG e demais versões sem alteração nesta subida.');
  await script.projects.updateContent({scriptId,requestBody:{files:payload}});
  if(!igual(hashes(await remoto()),expected))throw Error('A releitura do DEV não conferiu.');
  const deploymentId=alvo[0].deploymentId;
  const live=async()=>(await script.projects.deployments.get({scriptId,deploymentId})).data;
  const confirma=async versao=>{
    const d=await live();
    if(Number(d.deploymentConfig?.versionNumber)!==versao)throw Error('Versão da implantação existente não conferiu.');
    return d;
  };
  stage='criar versão de produção validada';
  await confirma(136);
  const titulo='Principal V2: Pifferprint - molde atualizado';
  const created=await script.projects.versions.create({scriptId,requestBody:{description:titulo}});
  const versao=Number(created.data.versionNumber);
  if(!versao||!igual(hashes(await clasp.files.fetchRemote(versao)),expected))throw Error('A versão não coincide com as fontes testadas.');
  stage='publicar na implantação /exec existente';
  await confirma(136);
  if(!igual(hashes(await remoto()),expected))throw Error('HEAD divergiu entre a geração e a publicação.');
  const descricao='Versão '+versao+' - '+titulo;
  await clasp.project.deploy(descricao,deploymentId,versao);
  stage='confirmar /exec por releitura';
  let confirmado=false;
  for(let i=0;i<12;i++){
    const d=await live();
    if(Number(d.deploymentConfig?.versionNumber)===versao&&d.deploymentConfig?.description===descricao&&
      (d.entryPoints||[]).some(e=>e.entryPointType==='WEB_APP')){
      if(!igual(hashes(await clasp.files.fetchRemote(versao)),expected))throw Error('Versão ativa diverge das fontes testadas.');
      confirmado=true;break;
    }
    await new Promise(r=>setTimeout(r,2500));
  }
  if(!confirmado)throw Error('A releitura ainda não confirma a publicação.');
  output('PUBLICAÇÃO CONFIRMADA NO /exec: '+descricao+'. 11 gráficas V2, mesma implantação e endereço.');
}catch(e){
  // Não imprimir o corpo de respostas OAuth nem artefatos contendo os modelos.
  console.error('Falha na etapa '+stage+': '+(e.status||e.response?.status||'')+' '+String(e.message||'').split('\n')[0]);
  if(e.stderr && /auditar-protecao|mapear-molde/.test(String(e.message||'')))console.error(String(e.stderr).split('\n').slice(-8).join('\n'));
  process.exitCode=1;
}finally{
  fs.rmSync(authPath,{force:true});
  fs.rmSync(pasta,{recursive:true,force:true});
}
