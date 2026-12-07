const test=require('node:test');
const assert=require('node:assert/strict');
const fs=require('node:fs'),vm=require('node:vm'),path=require('node:path');
const ctx=vm.createContext({});
vm.runInContext(fs.readFileSync(path.join(__dirname,'../PrincipalSPGSelecao.js'),'utf8'),ctx);
const ch=['versaoId','versaoNumero','edicaoRef','tipo','classificacao','marca','envio','kitCode','kitEnvio','sku','cdDestino','quantidade','grafica1'];
const th=['MARCA','GRAFICA','1. ID_Código Kit','1. ID_Código SKU','15. DES_CD envio','16. TIR_Item'];
const c=['v','1','V2-27-X-PRINCIPAL','OFICIAL','PRINCIPAL','M','V2','KIT','V2','SKU','CD',12,'G'],t=['M','G','KIT','SKU','CD',12];
const other=(idx,val)=>c.map((x,i)=>i===idx?val:x);
const cases=[
['V2 isolado',[ch,c],[th,t],true],
['V1 mesma chave',[ch,c,other(6,'V1')],[th,t],false],
['Reentrada mesma chave',[ch,c,other(3,'REENTRADA')],[th,t],false],
['SPOT mesma chave',[ch,c,other(4,'SPOT')],[th,t],false],
['CD diferente não mistura',[ch,c,other(10,'CD2').map((x,i)=>i===6?'V1':x)],[th,t],true],
['Gráfica diferente não mistura',[ch,c,other(12,'G2').map((x,i)=>i===6?'V1':x)],[th,t],true],
['Tiragem duplicada',[ch,c],[th,t,t],false],
['Quantidade divergente',[ch,c],[th,t.map((x,i)=>i===5?13:x)],false],
['Sem tiragem',[ch,c],[th],false],
['Consolidado duplicado',[ch,c,c],[th,t],false],
['Reentrada com nome principal',[ch,other(3,'REENTRADA')],[th,t],false]
];
for(const [name,a,b,want] of cases)test(name,()=>assert.equal(ctx._principalSpgSelecionar_(a,b,'V2',['G'],['SKU']).liberado,want));
test('Coluna de controle ausente bloqueia',()=>assert.throws(()=>ctx._principalSpgSelecionar_([ch.filter((x,i)=>i!==8),c.filter((x,i)=>i!==8)],[th,t],'V2',['G'],['SKU']),/Coluna de controle ausente/));
test('Coluna opcional ausente fica em branco sem deslocar demais',()=>assert.equal(JSON.stringify(ctx._principalSpgMapearColunas_([['B','A'],[2,1]],['A','Ausente','B'],['A'])),JSON.stringify([['A','Ausente','B'],[1,'',2]])));
