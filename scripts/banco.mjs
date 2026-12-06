import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { parseArgs } from 'node:util';
import { crearBitacora } from '../bitacora.mjs';

export async function banco(app, ejecutar) {
  const {values}=parseArgs({options:Object.fromEntries(['caso','categoria','repeticiones','presupuesto'].map(k=>[k,{type:'string'}]))});
  const rep=Number(values.repeticiones??3), presupuesto=Number(values.presupuesto??2000000);
  for(const n of [rep,presupuesto]) if(!Number.isSafeInteger(n)||n<1) throw Error('Se requiere un entero positivo.');
  const casos=fs.readdirSync('tests/escenarios').filter(f=>f.endsWith('.json')).sort().map(f=>JSON.parse(fs.readFileSync(path.join('tests/escenarios',f)))).filter(c=>(!values.caso||c.id===values.caso)&&(!values.categoria||c.categoria===values.categoria));
  if(!casos.length) throw Error('Ningún caso coincide con el filtro.');
  const huella=crypto.createHash('sha256').update(JSON.stringify(casos)).digest('hex');
  const commit=execFileSync('git',['rev-parse','HEAD'],{encoding:'utf8'}).trim();
  const bit=crearBitacora({dir:'logs',app,version:JSON.parse(fs.readFileSync('package.json')).version});
  const trabajos=casos.flatMap(caso=>Array.from({length:rep},(_,i)=>({caso,repeticion:i+1})));
  const filas=[];let total=0,reservado=0,siguiente=0,bloqueo='',modelo='';
  const inicioBanco=new Date();
  console.log(`${app}: ${casos.length} casos × ${rep}; presupuesto ${presupuesto}; expectativas SHA256 ${huella}`);
  async function trabajador(){
    while(!bloqueo && siguiente<trabajos.length){
      const {caso,repeticion}=trabajos[siguiente++];const inicio=Date.now();let tokens=0,llamadas=0,error='';
      async function proveedor(url,init){
        const body=JSON.parse(init.body);modelo=body.model;
        const entradaMax=Buffer.byteLength(init.body)+1024;
        const margen=presupuesto-total-reservado-entradaMax;
        if(margen<1) throw Error('Presupuesto insuficiente para otra llamada.');
        body.max_tokens=Math.min(body.max_tokens||4096,margen);body.stream=false;
        const reserva=entradaMax+body.max_tokens;reservado+=reserva;
        try{
          const r=await fetch(url,{...init,body:JSON.stringify(body),signal:AbortSignal.timeout(120000)});
          if(!r.ok) throw Error('Proveedor HTTP '+r.status);
          const j=await r.clone().json();const uso=j.usage?.total_tokens??(j.usage?.prompt_tokens+j.usage?.completion_tokens);
          if(!Number.isFinite(uso)||uso<0) throw Error('Proveedor sin contador de tokens.');
          tokens+=uso;total+=uso;llamadas++;
          return r;
        }finally{reservado-=reserva;}
      }
      let resultado;
      try{resultado=await ejecutar(caso,proveedor);}
      catch(e){error=e.message;bloqueo=error;resultado={pasos:null,fallas:[]};}
      // Solo libros sintéticos; no se guarda la respuesta HTTP del proveedor ni su razonamiento.
      const traza=resultado.traza;
      if(traza?.herramientas) traza.herramientas=traza.herramientas.map(t=>({...t,args:JSON.stringify(t.args).slice(0,1200),resultado:JSON.stringify(t.resultado).slice(0,1600)}));
      const fila={id:caso.id,categoria:caso.categoria,repeticion,...resultado,tokens,llamadas,ms:Date.now()-inicio,bloqueo:error};
      filas.push(fila);bit.escribir({origen:'prueba',tipo:'escenario',id:caso.id,categoria:caso.categoria,repeticion,pasos:fila.pasos,tokens,llamadas,ms:fila.ms,ok:!error&&!fila.fallas.length,fallas:fila.fallas,bloqueo:error});
      console.log(`${caso.id} #${repeticion}: ${error?'BLOQUEO':fila.fallas.length?'FALLA':'OK'}; ${tokens} tokens; ${fila.ms} ms`);
    }
  }
  await Promise.all(Array.from({length:3},trabajador));
  filas.sort((a,b)=>a.id.localeCompare(b.id)||a.repeticion-b.repeticion);
  const fecha=new Intl.DateTimeFormat('sv-SE',{timeZone:'America/Lima'}).format(inicioBanco);
  const sello=inicioBanco.toISOString().replace(/[:.]/g,'-');
  const archivo=`${fecha}-escenarios-${sello}.json`;
  fs.mkdirSync('docs/pruebas',{recursive:true});
  fs.writeFileSync(path.join('docs/pruebas',archivo),JSON.stringify({app,modelo,commit,huella,inicio:inicioBanco.toISOString(),repeticiones:rep,presupuesto,tokens:total,previstas:trabajos.length,corridas:filas},null,2)+'\n');
  const linea=x=>String(x).replace(/[|\r\n]/g,' ');
  const tasa=xs=>xs.length?(100*xs.filter(x=>!x.bloqueo&&!x.fallas.length).length/xs.length).toFixed(1)+' %':'Sin medición';
  const resumen=campo=>[...new Set(casos.map(c=>c[campo]))].map(k=>{const xs=filas.filter(x=>x[campo]===k);return `| ${k} | ${xs.length} | ${tasa(xs)} |`;});
  const informe=[`## Corrida ${inicioBanco.toISOString()}`,'',`Modelo: ${modelo||'sin respuesta'}. Commit: ${commit}. Expectativas SHA256: ${huella}.`,`Repeticiones previstas: ${rep}; completadas ${filas.length}/${trabajos.length}. Tokens: ${total}/${presupuesto}. Éxito global: ${tasa(filas)}.`,`Evidencia completa de herramientas, confirmaciones y respuestas: [${archivo}](${archivo}).`,'','| Categoría | Corridas | Éxito |','|---|---:|---:|',...resumen('categoria'),'','| Caso | Corridas | Éxito |','|---|---:|---:|',...resumen('id'),'','| Caso | Rep. | Pasos | ms | Tokens | Resultado y evidencia |','|---|---:|---:|---:|---:|---|',...filas.map(f=>'| '+[f.id,f.repeticion,f.pasos??'—',f.ms,f.tokens,f.bloqueo||f.fallas.join(' / ')||'OK'].map(linea).join(' | ')+' |'),''];
  fs.appendFileSync(`docs/pruebas/${fecha}-escenarios.md`,informe.join('\n')+'\n');
  if(bloqueo) throw Error(bloqueo);
  if(filas.some(f=>f.fallas.length))process.exitCode=1;
}
