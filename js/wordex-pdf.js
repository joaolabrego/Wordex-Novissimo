'use strict';
// Conversão local de páginas já paginadas. Não consulta a IA nem a rede.
// Uma fila FIFO por processo Node.js, compartilhada por todos os clientes.
// Limites de admissão protegem a memória; cada conversão possui um navegador isolado.
const concurrency=Number(process.env.WORDEX_PDF_CONCURRENCY || 2);
if(!Number.isInteger(concurrency)||concurrency<1||concurrency>8)throw Error('WORDEX_PDF_CONCURRENCY deve estar entre 1 e 8.');
const queueMB=Number(process.env.WORDEX_PDF_QUEUE_MB || 128);
if(!Number.isFinite(queueMB)||queueMB<=0||!Number.isSafeInteger(queueMB*1024*1024))throw Error('WORDEX_PDF_QUEUE_MB deve ser um valor positivo válido em MB.');
const MAX_PENDING_BYTES=queueMB*1024*1024;
const QUEUE_TIMEOUT=120000, RENDER_TIMEOUT=60000;
const queue=[];
let active=0, pendingBytes=0;
function failure(message,code){return Object.assign(Error(message),{code});}
function drain(){
    while(active<concurrency&&queue.length){
        const job=queue.shift();
        pendingBytes-=job.bytes;
        clearTimeout(job.timer);
        job.signal?.removeEventListener('abort',job.cancel);
        if(job.signal?.aborted){job.reject(failure('Solicitação cancelada.','PDF_CANCELLED'));continue;}
        active++;
        const controller=new AbortController();
        const abort=()=>controller.abort(failure('Solicitação cancelada.','PDF_CANCELLED'));
        job.signal?.addEventListener('abort',abort,{once:true});
        const timer=setTimeout(()=>controller.abort(failure('Tempo de conversão excedido.','PDF_TIMEOUT')),RENDER_TIMEOUT);
        (async()=>{
            try{job.resolve(await convertPdf(job.input,controller.signal));}
            catch(e){job.reject(controller.signal.aborted?controller.signal.reason:e);}
            finally{
                clearTimeout(timer);
                job.signal?.removeEventListener('abort',abort);
                active--;
                drain();
            }
        })();
    }
}
async function renderPdf(input,{signal,bytes}={}) {
    if (!input || !Array.isArray(input.pages) || !input.pages.length || input.pages.length > 2000 || !Array.isArray(input.styles) || !input.styles.every(s=>typeof s==='string') || !input.pages.every(p=>p && typeof p.html==='string' && [p.width,p.height].every(n=>Number.isFinite(n)&&n>=10&&n<=20000))) throw failure('Páginas inválidas.','PDF_INVALID');
    if(signal?.aborted)throw failure('Solicitação cancelada.','PDF_CANCELLED');
    const size=Number.isSafeInteger(bytes)&&bytes>=0?bytes:Buffer.byteLength(JSON.stringify(input));
    if(pendingBytes+size>MAX_PENDING_BYTES)throw failure('Fila de PDF lotada.','PDF_QUEUE_FULL');
    return new Promise((resolve,reject)=>{
        const job={input,bytes:size,signal,resolve,reject,timer:null,cancel:null};
        const remove=(error)=>{
            const i=queue.indexOf(job);
            if(i<0)return;
            queue.splice(i,1);pendingBytes-=size;
            clearTimeout(job.timer);signal?.removeEventListener('abort',job.cancel);
            reject(error);
            drain();
        };
        job.cancel=()=>remove(failure('Solicitação cancelada.','PDF_CANCELLED'));
        job.timer=setTimeout(()=>remove(failure('Tempo de espera na fila excedido.','PDF_QUEUE_TIMEOUT')),QUEUE_TIMEOUT);
        queue.push(job);pendingBytes+=size;
        signal?.addEventListener('abort',job.cancel,{once:true});
        drain();
    });
}
async function convertPdf(input,signal){
    let browser, closing;
    const close=()=>browser ? (closing ||= browser.close()) : Promise.resolve();
    const abort=()=>{close().catch(()=>{});};
    signal.addEventListener('abort',abort,{once:true});
    try {
        signal.throwIfAborted();
        const {chromium}=require('playwright-core');
        const executablePath=process.env.WORDEX_PDF_BROWSER;
        browser=await chromium.launch({headless:true,timeout:15000,...(executablePath?{executablePath}:{channel:'msedge'}),chromiumSandbox:!(process.platform==='linux'&&process.getuid?.()===0)});
        signal.throwIfAborted();
        const dimension=(n,def)=>Number.isFinite(n)?Math.max(100,Math.min(8192,Math.round(n))):def;
        const context=await browser.newContext({viewport:{width:dimension(input.viewport?.width,1280),height:dimension(input.viewport?.height,900)},javaScriptEnabled:false,serviceWorkers:'block',acceptDownloads:false});
        // Documento isolado, sem acesso à rede, arquivos locais ou código executável.
        await context.route('**/*',route=>route.abort());
        const page=await context.newPage();
        page.setDefaultTimeout(30000);
        await page.emulateMedia({media:'screen'});
        const rules=input.pages.map((p,i)=>`@page wx${i}{size:${p.width}px ${p.height}px;margin:0}#mergeResultBody>.pagex-page:nth-child(${i+1}){page:wx${i};width:${p.width}px!important;height:${p.height}px!important;}`).join('\n');
        const styles=input.styles.map(s=>'<style>'+s.replace(/<\/style/gi,'<\\/style')+'</style>').join('\n');
        const css=`html,body{margin:0!important;padding:0!important;background:white!important;display:block!important;width:auto!important;height:auto!important;min-height:0!important;overflow:visible!important}#mergeResultBody{display:block!important;margin:0!important;padding:0!important;height:auto!important;max-height:none!important;overflow:visible!important;background:white!important}#mergeResultBody>.pagex-page{margin:0!important;box-shadow:none!important;break-inside:avoid;break-after:page;overflow:hidden!important;-webkit-print-color-adjust:exact;print-color-adjust:exact}#mergeResultBody>.pagex-page:last-child{break-after:auto}${rules}`;
        const html='<!DOCTYPE html><html lang="pt-BR"><head><meta charset="UTF-8"><meta http-equiv="Content-Security-Policy" content="default-src \'none\'; img-src data:; font-src data:; style-src \'unsafe-inline\'; base-uri \'none\'; form-action \'none\'; frame-src \'none\'; object-src \'none\'">'+styles+'<style>'+css+'</style></head><body><div id="mergeResultBody">'+input.pages.map(p=>p.html).join('')+'</div></body></html>';
        await page.setContent(html,{waitUntil:'load',timeout:30000});
        await page.evaluate(async()=>{await document.fonts.ready;await Promise.all([...document.images].map(img=>img.decode()));});
        const actual=await page.locator('#mergeResultBody > .pagex-page').count();
        if(actual!==input.pages.length)throw Error('A estrutura do Paginado não foi preservada.');
        const pdf=await page.pdf({printBackground:true,preferCSSPageSize:true,displayHeaderFooter:false,margin:{top:0,bottom:0,left:0,right:0}});
        if((pdf.toString('latin1').match(/\/Type\s*\/Page\b/g)||[]).length!==actual)throw Error('O Chromium alterou a quantidade de páginas.');
        signal.throwIfAborted();
        return pdf;
    } finally {
        signal.removeEventListener('abort',abort);
        await close();
    }
}
module.exports={renderPdf};
