import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import {createHash} from 'node:crypto';
import {isDeepStrictEqual} from 'node:util';
import {createRequire} from 'node:module';
import {initAuth} from '../node_modules/@google/clasp/build/src/auth/auth.js';
import {initClaspInstance} from '../node_modules/@google/clasp/build/src/core/clasp.js';
const require=createRequire(import.meta.url);
const {google}=require('../node_modules/googleapis');
const auth=path.join(os.homedir(),'.clasprc.json');
let stage='preparar';
const log=m=>{console.log(m);if(process.env.GITHUB_STEP_SUMMARY)fs.appendFileSync(process.env.GITHUB_STEP_SUMMARY,m+'\n');};
try {
  const scriptId='1jaTpQs2B7fqtPnjZ4oaC7RDGnq_eMm1cE2t_fFtopxJlV8Hc97VRjUgu';
  fs.writeFileSync(auth,JSON.stringify(JSON.parse(process.env.CLASPRC_JSON)),{mode:0o600});
  const {credentials}=await initAuth({});
  const clasp=await initClaspInstance({credentials});
  if(clasp.options.project.scriptId!==scriptId)throw Error('Projeto inesperado.');
  const script=google.script({version:'v1',auth:credentials});
  const key=f=>f.type+':'+f.remotePath;
  const hash=s=>createHash('sha256').update(s.replace(/\r\n/g,'\n')).digest('hex');
  const hashes=files=>Object.fromEntries(files.map(f=>[key(f),hash(f.source)]));
  const igual=isDeepStrictEqual;
  const base=JSON.parse(fs.readFileSync('.github/pgflow-base-google-rona-walprint.json','utf8')).files;
  const head=await clasp.files.fetchRemote(),wanted=hashes(head);
  const diff=[...new Set([...Object.keys(base),...Object.keys(wanted)])].filter(k=>base[k]!==wanted[k]);
  const permitidos=['SERVER_JS:PrincipalRicargraf','SERVER_JS:PrincipalProtecaoV2','SERVER_JS:MoldeRonaPrincipalCalc','SERVER_JS:MoldeWalprintPrincipalCalc'];
  if(!igual(new Set(diff),new Set(permitidos)))throw Error('HEAD não coincide com o escopo testado.');
  if(hash(fs.readFileSync('.github/PrincipalProtecaoV2.source','utf8'))!==wanted['SERVER_JS:PrincipalProtecaoV2'])
    throw Error('A rotina de proteção não coincide com a testada.');
  const index=new Map(head.map(f=>[f.remotePath,f.source]));
  if(!index.get('PrincipalRicargraf').includes('_pv2ProtecaoAplicar_(xml,book.perfisV2&&book.perfisV2[k])')||
     !index.get('MoldeRonaPrincipalCalc').includes('dceb74ca8e41f037bb69f291322f1dfecd7828e1ea62279d1831bacee461cd17')||
     !index.get('MoldeWalprintPrincipalCalc').includes('ebe4839faa914b58578eb03775dfd62f7b31b83939d0a5663088c224cda6f5ca'))
    throw Error('Os modelos gravados não conferem com os dois anexos.');
  stage='identificar implantação existente';
  const alvo=(await clasp.project.listDeployments()).results.filter(d=>d.deploymentId.endsWith('c-pAgtrC2A'));
  if(alvo.length!==1)throw Error('Não há implantação correspondente única.');
  const deploymentId=alvo[0].deploymentId;
  const live=async()=>(await script.projects.deployments.get({scriptId,deploymentId})).data;
  const titulo='Principal V2: Rona e Walprint (Nardo)';
  const getLiveVersion=d=>Number(d.deploymentConfig?.versionNumber||0);
  let atual=await live();
  let versao=getLiveVersion(atual);
  log('Versão ativa observada no /exec: '+versao+'.');
  const descricao=v=>'Versão '+v+' - '+titulo;
  if(versao!==134){
    if(atual.deploymentConfig?.description!==descricao(versao)||!igual(hashes(await clasp.files.fetchRemote(versao)),wanted))
      throw Error('Outra versão foi publicada durante o trabalho. Não sobrescrever.');
  } else {
    stage='reencontrar versão previamente testada';
    if(atual.deploymentConfig.description!=='08121617'||!igual(hashes(await clasp.files.fetchRemote(134)),base))
      throw Error('Versão base não corresponde à que foi conferida.');
    const all=await script.projects.versions.list({scriptId,pageSize:25});
    const candidatos=(all.data.versions||[]).filter(v=>v.description===titulo&&Number(v.versionNumber)>134);
    versao=0;
    for(const v of candidatos.sort((a,b)=>b.versionNumber-a.versionNumber)){
      if(igual(hashes(await clasp.files.fetchRemote(v.versionNumber)),wanted)){versao=v.versionNumber;break;}
    }
    if(!versao)throw Error('A versão já gerada não foi encontrada; nenhuma outra versão será criada por esta etapa.');
    stage='promover versão já testada';
    if(getLiveVersion(await live())!==134||!igual(hashes(await clasp.files.fetchRemote()),wanted))
      throw Error('Mudança concorrente; nenhuma implantação alterada.');
    await clasp.project.deploy(descricao(versao),deploymentId,versao);
  }
  stage='confirmar /exec por releitura';
  for(let i=0;i<9;i++){
    atual=await live();
    if(getLiveVersion(atual)===versao&&atual.deploymentConfig?.description===descricao(versao)&&
       (atual.entryPoints||[]).some(e=>e.entryPointType==='WEB_APP')){
      if(!igual(hashes(await clasp.files.fetchRemote(versao)),wanted))throw Error('Versão ativa diverge das fontes testadas.');
      log('PUBLICAÇÃO CONFIRMADA NO /exec: '+descricao(versao)+'. Mesma implantação e endereço.');
      break;
    }
    if(i===8)throw Error('A releitura ainda não confirma a publicação.');
    await new Promise(r=>setTimeout(r,2500));
  }
}catch(e){console.error('Falha '+stage+': '+String(e.message||'').split('\n')[0]); process.exitCode=1;}
finally{fs.rmSync(auth,{force:true});}
