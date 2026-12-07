// PGFLOW — seleção isolada de Principal 2027. Módulo puro, ainda não ligado ao fluxo de geração.
// Nunca usar apenas SKU para separar ciclos. Não publicar arquivos quando liberado=false.
// As colunas opcionais ausentes são preservadas em branco; as de controle são obrigatórias.

function _principalSpgNorm_(v){return v===null||v===undefined?"":String(v).trim().toUpperCase();}

function _principalSpgCab_(matrix,required){
  if(!Array.isArray(matrix)||!Array.isArray(matrix[0]))throw new Error("Matriz SPG sem cabeçalho.");
  var map=Object.create(null);
  matrix[0].forEach(function(h,i){var k=_principalSpgNorm_(h);if(!k)return;if(Object.prototype.hasOwnProperty.call(map,k))throw new Error("Cabeçalho duplicado: "+h);map[k]=i;});
  required.forEach(function(h){if(!Object.prototype.hasOwnProperty.call(map,_principalSpgNorm_(h)))throw new Error("Coluna de controle ausente: "+h);});
  return map;
}

function _principalSpgVal_(row,head,name){var i=head[_principalSpgNorm_(name)];return i===undefined||row[i]===undefined||row[i]===null?"":row[i];}

function _principalSpgKey_(parts){var p=parts.map(_principalSpgNorm_);return p.some(function(x){return !x||x==="-";})?"":JSON.stringify(p);}

function _principalSpgQuantity_(x){
  if(typeof x==="number"&&Number.isSafeInteger(x)&&x>=0)return x;
  var s=String(x==null?"":x).trim();
  if(!/^(?:\d+|\d{1,3}(?:\.\d{3})+)$/.test(s))return null;
  var n=Number(s.replace(/\./g,""));return Number.isSafeInteger(n)&&n>=0?n:null;
}

function _principalSpgIsScope_(row,h,envio){
  var get=function(n){return _principalSpgNorm_(_principalSpgVal_(row,h,n));};
  var ed=get("edicaoRef"),tipo=get("tipo");
  return get("envio")===envio&&get("kitEnvio")===envio&&get("classificacao")==="PRINCIPAL"&&["OFICIAL","CALIBRACAO","PREVIA"].indexOf(tipo)!==-1&&ed.indexOf(envio+"-27-")===0&&!/REENTRADA|(?:^|-)SPOT(?:-|$)/.test(ed);
}

function _principalSpgMapearColunas_(matrix,headers,obrigatorias){
  var map=_principalSpgCab_(matrix,obrigatorias||[]);
  return [headers.slice()].concat(matrix.slice(1).map(function(row){return headers.map(function(h){return _principalSpgVal_(row,map,h);});}));
}

function _principalSpgSelecionar_(consolidado,tiragem,envio,graficas,skus){
  envio=_principalSpgNorm_(envio);
  if(["V1","V2"].indexOf(envio)===-1)throw new Error("Selecione V1 ou V2 explicitamente.");
  var pc=["versaoId","versaoNumero","edicaoRef","tipo","classificacao","marca","envio","kitCode","kitEnvio","sku","cdDestino","quantidade","grafica1"];
  var tc=["MARCA","GRAFICA","1. ID_Código Kit","1. ID_Código SKU","15. DES_CD envio","16. TIR_Item"];
  var ch=_principalSpgCab_(consolidado,pc),th=_principalSpgCab_(tiragem,tc);
  var selected=new Set((graficas||[]).map(_principalSpgNorm_)),skuSet=new Set((skus||[]).map(_principalSpgNorm_));
  var scope=new Map(),outside=new Set(),source=new Map(),blocked=[],valid=[],expected=new Set();
  consolidado.slice(1).forEach(function(row,i){
    var get=function(n){return _principalSpgVal_(row,ch,n);};
    var key=_principalSpgKey_([get("marca"),get("grafica1"),get("kitCode"),get("sku"),get("cdDestino")]);
    var eligible=_principalSpgIsScope_(row,ch,envio);
    if(!key){if(eligible&&_principalSpgNorm_(get("grafica1"))&&_principalSpgNorm_(get("grafica1"))!=="-"&&(!selected.size||selected.has(_principalSpgNorm_(get("grafica1"))))&&(!skuSet.size||skuSet.has(_principalSpgNorm_(get("sku")))))blocked.push({origem:"ConsolidadoProducao",linha:i+2,motivo:"Chave incompleta"});return;}
    if(!eligible){outside.add(key);return;}
    if(selected.size&&!selected.has(_principalSpgNorm_(get("grafica1"))))return;
    if(skuSet.size&&!skuSet.has(_principalSpgNorm_(get("sku"))))return;
    expected.add(key);
    var record={linha:i+2,versaoId:get("versaoId"),versaoNumero:get("versaoNumero"),edicaoRef:get("edicaoRef"),quantidade:_principalSpgQuantity_(get("quantidade"))};
    if(!scope.has(key))scope.set(key,[]);
    scope.get(key).push(record);
  });
  tiragem.slice(1).forEach(function(row,i){
    var key=_principalSpgKey_(tc.slice(0,5).map(function(n){return _principalSpgVal_(row,th,n);}));
    if(!key||!expected.has(key))return;
    if(!source.has(key))source.set(key,[]);
    source.get(key).push({linha:i+2,row:row});
  });
  expected.forEach(function(key){
    var c=scope.get(key),t=source.get(key)||[],reason="";
    if(outside.has(key))reason="Chave também existe fora do ciclo Principal selecionado";
    else if(c.length!==1)reason="Consolidado possui chave repetida";
    else if(!_principalSpgNorm_(c[0].versaoId)||!_principalSpgNorm_(c[0].versaoNumero))reason="Versão de origem ausente";
    else if(t.length!==1)reason=t.length?"Tiragem possui chave repetida":"Tiragem sem correspondência";
    else if(c[0].quantidade===null||_principalSpgQuantity_(_principalSpgVal_(t[0].row,th,"16. TIR_Item"))!==c[0].quantidade)reason="Quantidade divergente ou inválida";
    if(reason){blocked.push({chave:key,motivo:reason,consolidado:c.map(function(x){return x.linha;}),tiragem:t.map(function(x){return x.linha;})});return;}
    valid.push({chave:key,consolidado:c[0],linhaTiragem:t[0].linha,row:t[0].row.slice()});
  });
  return {envio:envio,esperadas:expected.size,validas:valid,impedimentos:blocked,liberado:expected.size>0&&blocked.length===0&&valid.length===expected.size};
}
