import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { execFileSync } from 'node:child_process';
import { parseArgs } from 'node:util';
import { crearBitacora } from '../bitacora.mjs';

export function motivoCuota(cuerpo) {
  const codigo=String(cuerpo?.error?.code??'');
  if(!/^(?:1113|130[89]|131[013-9]|132[01])$/.test(codigo)) return null;
  const mensaje=String(cuerpo?.error?.message??'');
  const reinicio=mensaje.match(/\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(?::\d{2})?(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?/)?.[0];
  return `Proveedor HTTP 429 (código ${codigo})`+(reinicio?`. Reinicio anunciado por el proveedor: ${reinicio}.`:'. La cuota o suscripción requiere revisión.');
}

export function reanudarCorridas(trabajos, corridas) {
  const clave=(id,repeticion)=>`${id}#${repeticion}`;
  const previstas=new Set(trabajos.map(t=>clave(t.caso.id,t.repeticion)));
  const terminadas=new Map();
  for(const fila of corridas) {
    const k=clave(fila.id,fila.repeticion);
    if(previstas.has(k) && !fila.bloqueo) terminadas.set(k,fila);
  }
  return {filas:[...terminadas.values()],pendientes:trabajos.filter(t=>!terminadas.has(clave(t.caso.id,t.repeticion)))};
}

export async function banco(app, ejecutar) {
  const {values}=parseArgs({options:Object.fromEntries(['caso','categoria','repeticiones','presupuesto','reanudar'].map(k=>[k,{type:'string'}]))});
  const rep=Number(values.repeticiones??3);
  // El historial de herramientas de Excel se reenvía en cada paso. PPT suele hacer una sola llamada.
  const presupuesto=Number(values.presupuesto??(app==='glm-excel'?12000000:900000));
  for(const n of [rep,presupuesto]) if(!Number.isSafeInteger(n)||n<1) throw Error('Se requiere un entero positivo.');
  const casos=fs.readdirSync('tests/escenarios').filter(f=>f.endsWith('.json')).sort().map(f=>JSON.parse(fs.readFileSync(path.join('tests/escenarios',f)))).filter(c=>(!values.caso||c.id===values.caso)&&(!values.categoria||c.categoria===values.categoria));
  if(!casos.length) throw Error('Ningún caso coincide con el filtro.');
  const huella=crypto.createHash('sha256').update(JSON.stringify(casos)).digest('hex');
  const commit=execFileSync('git',['rev-parse','HEAD'],{encoding:'utf8'}).trim();
  const archivosAgente=app==='glm-excel'?['src/agent.js','src/analisis.js','server.mjs']:['server.mjs','panel.js','presentacion.mjs'];
  const revision=crypto.createHash('sha256');
  for(const archivo of archivosAgente) revision.update(fs.readFileSync(archivo));
  const codigo=revision.digest('hex');
  const previo=values.reanudar?JSON.parse(fs.readFileSync(values.reanudar,'utf8')):null;
  if(previo && (previo.app!==app || previo.huella!==huella || previo.repeticiones!==rep ||
      (previo.codigo?previo.codigo!==codigo:previo.commit!==commit))) {
    throw Error('La medición anterior debe usar la misma aplicación, código del agente, casos y repeticiones.');
  }
  const bit=crearBitacora({dir:'logs',app,version:JSON.parse(fs.readFileSync('package.json')).version});
  const trabajos=Array.from({length:rep},(_,i)=>casos.map(caso=>({caso,repeticion:i+1}))).flat();
  const {filas,pendientes}=reanudarCorridas(trabajos,previo?.corridas??[]);
  let total=previo?.tokens??0,reservado=0,siguiente=0,bloqueo='',modelo=previo?.modelo??'';
  const inicioBanco=new Date();
  const sello=inicioBanco.toISOString().replace(/[:.]/g,'-');
  fs.mkdirSync('logs',{recursive:true});
  const parcial=path.join('logs',`escenarios-${sello}.ndjson`);
  console.log(`${app}: ${casos.length} casos × ${rep}; ${pendientes.length} pendientes; presupuesto ${presupuesto}; expectativas SHA256 ${huella}`);
  async function trabajador(){
    while(!bloqueo && siguiente<pendientes.length){
      const {caso,repeticion}=pendientes[siguiente++];const inicio=Date.now();let tokens=0,llamadas=0,error='';
      async function proveedor(url,init){
        const body=JSON.parse(init.body);
        const vision=body.messages?.some(m=>Array.isArray(m.content)&&m.content.some(c=>c.type==='image_url'));
        if(!vision) {
          if(previo?.modelo && previo.modelo!==body.model) throw Error('El modelo configurado difiere del usado en la medición anterior.');
          modelo=body.model;
        }
        const entradaMax=Buffer.byteLength(init.body)+1024;
        const margen=presupuesto-total-reservado-entradaMax;
        if(margen<1) throw Error('Presupuesto insuficiente para otra llamada.');
        body.max_tokens=Math.min(body.max_tokens||4096,margen);body.stream=false;
        const reserva=entradaMax+body.max_tokens;reservado+=reserva;
        try{
          let r;
          for(let intento=0;intento<4;intento++) {
            r=await fetch(url,{...init,body:JSON.stringify(body),signal:AbortSignal.timeout(120000)});
            if(r.status!==429) break;
            const motivo=motivoCuota(await r.clone().json().catch(()=>null));
            if(motivo) { await r.body?.cancel(); throw Error(motivo); }
            if(intento===3) break;
            const espera=Math.min(30000,Math.max(1000,Number(r.headers.get('retry-after'))*1000||5000*(intento+1)));
            await r.body?.cancel();
            console.log(`Proveedor ocupado (429); reintento ${intento+1} en ${espera} ms`);
            await new Promise(ok=>setTimeout(ok,espera));
          }
          if(r.status===400) return r; // El servidor decide si reintenta sin parámetros opcionales.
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
      if(traza?.herramientas) traza.herramientas=traza.herramientas.map(t=>({...t,args:String(JSON.stringify(t.args)??'').slice(0,1200),resultado:String(JSON.stringify(t.resultado)??'').slice(0,1600)}));
      const fila={id:caso.id,categoria:caso.categoria,repeticion,...resultado,tokens,llamadas,ms:Date.now()-inicio,bloqueo:error};
      filas.push(fila);bit.escribir({origen:'prueba',tipo:'escenario',id:caso.id,categoria:caso.categoria,repeticion,pasos:fila.pasos,tokens,llamadas,ms:fila.ms,ok:!error&&!fila.fallas.length,fallas:fila.fallas,bloqueo:error});
      fs.appendFileSync(parcial,JSON.stringify(fila)+'\n');
      console.log(`${caso.id} #${repeticion}: ${error?'BLOQUEO':fila.fallas.length?'FALLA':'OK'}; ${tokens} tokens; ${fila.ms} ms`);
    }
  }
  const concurrencia=Math.min(3,Math.max(1,Math.floor(Number(process.env.ESCENARIOS_CONCURRENCIA)||2)));
  await Promise.all(Array.from({length:concurrencia},trabajador));
  filas.sort((a,b)=>a.id.localeCompare(b.id)||a.repeticion-b.repeticion);
  const fecha=new Intl.DateTimeFormat('sv-SE',{timeZone:'America/Lima'}).format(inicioBanco);
  const archivo=`${fecha}-escenarios-${sello}.json`;
  fs.mkdirSync('docs/pruebas',{recursive:true});
  fs.writeFileSync(path.join('docs/pruebas',archivo),JSON.stringify({app,modelo,commit,codigo,huella,inicio:inicioBanco.toISOString(),reanuda:values.reanudar?path.basename(values.reanudar):undefined,repeticiones:rep,presupuesto,tokens:total,previstas:trabajos.length,corridas:filas},null,2)+'\n');
  const linea=x=>String(x).replace(/[|\r\n]/g,' ');
  const tasa=xs=>{ const medidas=xs.filter(x=>!x.bloqueo); return medidas.length?(100*medidas.filter(x=>!x.fallas.length).length/medidas.length).toFixed(1)+' %':'Sin medición'; };
  const resumen=campo=>[...new Set(casos.map(c=>c[campo]))].map(k=>{const xs=filas.filter(x=>x[campo]===k);return `| ${k} | ${xs.filter(x=>!x.bloqueo).length}/${xs.length} | ${tasa(xs)} |`;});
  const informe=[`## Corrida ${inicioBanco.toISOString()}`,'',`Modelo: ${modelo||'sin respuesta'}. Commit: ${commit}. Expectativas SHA256: ${huella}.`,`Repeticiones previstas: ${rep}; completadas ${filas.length}/${trabajos.length}. Tokens: ${total}/${presupuesto}. Éxito global: ${tasa(filas)}.`,`Evidencia completa de herramientas, confirmaciones y respuestas: [${archivo}](${archivo}).`,'','| Categoría | Corridas | Éxito |','|---|---:|---:|',...resumen('categoria'),'','| Caso | Corridas | Éxito |','|---|---:|---:|',...resumen('id'),'','| Caso | Rep. | Pasos | ms | Tokens | Resultado y evidencia |','|---|---:|---:|---:|---:|---|',...filas.map(f=>'| '+[f.id,f.repeticion,f.pasos??'—',f.ms,f.tokens,f.bloqueo||f.fallas.join(' / ')||'OK'].map(linea).join(' | ')+' |'),''];
  fs.appendFileSync(`docs/pruebas/${fecha}-escenarios.md`,informe.join('\n')+'\n');
  if(bloqueo) throw Error(bloqueo);
  if(filas.some(f=>f.fallas.length))process.exitCode=1;
}
