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
const modelos = [['FORMA CERTA','136yNx8tKVdr3KdDUWCwcbGFVSu-39nNW','e7ab6ab5944e046882d725d3c4c2a055aec4571b1e8139a010b2bf826c17c480','FormaCerta']];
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
  const modules=new Map(src.map(f=>[f.remotePath,f.source]));
  const util=mx.utilitiesNode();
  util.zip=(parts,name)=>util.newBlob(mx.escreverZip(parts.map(p=>({nome:p.getName(),dados:p.getBytes()}))), 'application/zip',name);
  const ctx=vm.createContext({Utilities:util,console});
  for(const n of ['MoldeXlsx','MacroProtecao','ProtecaoLogprint','ValidaReentradasSPG','ReentradasExcel',
    'PrincipalSPGSelecao','PrincipalProtecaoV2','PrincipalRicargraf','MoldeLogprintDepara','MoldeBercromPrincipalCalc','MoldeLogprintPrincipalCalc','MoldeFormaCertaPrincipalCalc']){
    if(!modules.has(n))throw Error('Dependência real ausente: '+n);
    vm.runInContext(modules.get(n),ctx,{filename:n+'.js'});
  }
  const chamadas=vm.runInContext(String.raw`(function(g,escolhidas,mistas){
    var ks=['200713648','SKU-TESTE-02','SKU-TESTE-03'], tech=['DIGITAL','PLANA','ROTATIVA'];
    var tecs=new Map(ks.map(function(k,i){return [k,mistas?tech[i]:escolhidas[0]];})), nums={};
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
      miolosPadrao:new Map(),total:45},{graficas:[g],tecnologias:escolhidas,parametros:params});}
    finally{_reSpConstrucaoNC_=original;}
  })`,ctx);

  const cases=[['DIGITAL',false],['PLANA',false],['ROTATIVA',false],['DIGITAL',true]];
  const sample=['200713648','SKU-TESTE-02','SKU-TESTE-03'];
  console.log('VERSAO_ATIVA '+baseVersao);
  const lines=principal.source.split('\n');for(let i=0;i<lines.length;i++)if(/pedido\.tecnologias|CALC Digital|CALC Plana|CALC Rotativa|function _principalLivros_|tecnologias\.indexOf/.test(lines[i])&&!/token|senha|password|https?:/i.test(lines[i]))console.log('REGRA '+(i+1)+' '+lines[i].trim().slice(0,450));
  for(const [tec,mistas] of cases)try{
    const built=chamadas('FORMA CERTA',[tec],mistas);
    const out={};
    for(const p of mx.lerZip(built.calc.getBytes(),n=>/^xl\/worksheets\/sheet[2-5]\.xml$/.test(n))){
      const xml=p.dados.toString('utf8');const count={};
      for(const id of sample)count[id]=xml.split(id).length-1;
      const sel=Array.from(xml.matchAll(/<c\b[^>]*\br="Z[6-8]"[^>]*>([\s\S]*?)<\/c>/g)).map(m=>m[1].slice(0,120));
      out[p.nome]={count,sel};
    }
    console.log(JSON.stringify({tec,mistas,skus:built.skus,tiragem:built.tiragem,out}));
  }catch(e){console.log(JSON.stringify({tec,mistas,erro:String(e.message).slice(0,250)}));}
} catch(e){console.error('TESTE FALHOU: '+String(e.message).slice(0,250));process.exitCode=1;}
finally {fs.rmSync(authPath,{force:true});fs.rmSync(pasta,{recursive:true,force:true});}
