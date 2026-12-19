// Tests actual JS functions from wordex.html in Node, with simulated DOM/HTTP.
// Does not require running the C# server or create any real license.
import {readFileSync} from 'node:fs';
import vm from 'node:vm';
import assert from 'node:assert/strict';
const html=readFileSync(new URL('../../wordex.html',import.meta.url),'utf8');
const start=html.indexOf('// Licenciamento é independente');
const end=html.indexOf('// O Paginado consulta',start);
assert(start>=0&&end>start);
const pdfStart=html.indexOf('async function wordexBuildPdf(pages, status)');
const pdfEnd=html.indexOf('function wordexPdfRuntime',pdfStart);
const nodes=new Map();
function node(id) {
    if(!nodes.has(id))nodes.set(id,{value:'',hidden:false,disabled:false,open:false,textContent:'',listeners:{},
        showModal(){this.open=true;},close(){this.open=false;this.listeners.close?.();},focus(){},select(){},
        addEventListener(type,handler){this.listeners[type]=handler;}});
    return nodes.get(id);
}
const classes=new Set(['wx-license-locked','wx-license-checking']);
const document={getElementById:node,documentElement:{classList:{
    contains:c=>classes.has(c),remove:c=>classes.delete(c),toggle(c,force){if(force)classes.add(c);else classes.delete(c);}
}},fonts:{ready:Promise.resolve()}};
const ctx={document,console,AbortSignal,wxPwaHasAI:false,wxApiAvailable:false,navigator:{clipboard:{writeText:async()=>{}}},Date};
ctx.window=ctx;ctx.self=ctx;ctx.top=ctx;ctx.wxWorkAbort=e=>{throw e;};
let state={valid:false,kind:null,expiration:null,message:'Licença não encontrada.',requestCode:'WXREQ1.TESTE'};
let mode='online',calls=[];
ctx.wxAiFetch=async(path,options)=>{
    if(mode==='offline')throw Error('offline');
    if(path.endsWith('/status'))return {ok:true,json:async()=>mode==='old'?{aiAvailable:true}:{aiAvailable:state.valid,license:state}};
    calls.push(JSON.parse(options.body));
    if(calls.at(-1).license==='GOOD'){
        state={valid:true,kind:'first',expiration:null,message:'Licença válida.',requestCode:null};
        return {ok:true,json:async()=>({license:state})};
    }
    return {ok:false,json:async()=>({license:{valid:false,message:'Chave inválida.'}})};
};
ctx.wordexPreviewHost=()=>ctx;
ctx.wordexNativePdf=async()=>({size:100});
ctx.wordexBuildLocalPdf=async()=>({size:100});
const context=vm.createContext(ctx);
vm.runInContext(html.slice(start,end)+html.slice(pdfStart,pdfEnd),context);
vm.runInContext('window.wordexApiAvailable=wxPwaRefreshAI;wxLicenseInitialize()',context);
let workStarts=0;ctx.beginWork=()=>{workStarts++;};
vm.runInContext('wxLicenseWorkStart=beginWork',context);
const check=(condition,description)=>{assert(condition,description);console.log('OK '+description);};
const build=async()=>ctx.wordexBuildPdf([{querySelectorAll:()=>[],getBoundingClientRect:()=>({width:100,height:100})}],{});
check(classes.has('wx-license-locked')&&classes.has('wx-license-checking')&&!node('wxLicenseBlocked').open&&!node('wxLicenseDialog').open,'validação inicial silenciosa, editor bloqueado sem exibir aviso');
check(html.includes('html.wx-license-checking #wxLicenseBlocked,')&&!html.includes('Verificando licença do Wordex…'),'tela inicial de validação removida do HTML');
await ctx.wxPwaRefreshAI();
check(!classes.has('wx-license-checking')&&classes.has('wx-license-locked')&&node('wxLicenseBlocked').open&&workStarts===0,'tela branca e nenhuma autorização de pasta sem licença');
check(node('wxLicenseDialog').open&&node('wxLicenseRequest').value==='WXREQ1.TESTE','aviso de licença ausente e identificação');
node('wxLicenseDialog').close();
check(classes.has('wx-license-locked')&&node('wxLicenseBlocked').open,'fechar ativação mantém bloqueio');
await node('wxLicenseBlockedOpen').onclick();
check(node('wxLicenseDialog').open,'botão reabre licenciamento');
await assert.rejects(build,/Licença não encontrada/);console.log('OK PDF bloqueado sem licença');
mode='offline';
await assert.rejects(build,/Licença não encontrada/);console.log('OK fallback não contorna rejeição');
mode='online';node('wxLicenseKey').value='BAD';await node('wxLicenseInstall').onclick();
check(node('wxLicenseFeedback').textContent==='Chave inválida.','ativação recusada');
node('wxLicenseKey').value='GOOD';await node('wxLicenseInstall').onclick();
check(!classes.has('wx-license-locked')&&!node('wxLicenseBlocked').open,'ativação libera o editor imediatamente');
node('wxLicenseDialog').close();await Promise.resolve();
check(workStarts===1,'autorização inicial da pasta somente após licença válida');
check((await build()).engine==='chromium','PDF nativo permitido após ativação');
mode='offline';
check((await build()).engine==='javascript','fallback após confirmação nesta sessão');
check(!classes.has('wx-license-locked'),'válida na sessão permanece liberada sem API');
mode='old';
await assert.rejects(build,/atualizada/);console.log('OK API antiga não autoriza');
check(classes.has('wx-license-locked')&&node('wxLicenseBlocked').open,'API antiga bloqueia toda a interface');
mode='online';state={valid:true,kind:'temporary',expiration:'2099-01-17',message:'Licença válida.',requestCode:null};
await ctx.wxPwaRefreshAI();
check(node('wxLicenseMessage').textContent.includes('17/01/2099'),'aviso de validade temporária');
state={valid:true,kind:'temporary',expiration:'2000-01-01',message:'Licença válida.',requestCode:null};
await assert.rejects(build,/expirada/);console.log('OK expiração local bloqueia PDF');
check(classes.has('wx-license-locked')&&node('wxLicenseBlockedMessage').textContent.includes('expirada'),'expiração volta à tela branca');
node('wxLicenseDialog').close();
check(node('wxLicenseBlocked').open,'tela branca permanece ao fechar aviso de expiração');
mode='offline';await assert.rejects(build,/expirada/);console.log('OK expirada mesmo offline');
vm.runInContext('wxLicenseState=null',context);
await assert.rejects(build,/Inicie a API/);console.log('OK nova sessão offline não autoriza');
check(classes.has('wx-license-locked'),'nova sessão offline bloqueia editor');
mode='online';state={valid:true,kind:'first',expiration:null,message:'Licença válida.',requestCode:null};
await ctx.wxPwaRefreshAI();
check(!classes.has('wx-license-locked')&&workStarts===1,'revalidação restaura editor sem reiniciar a pasta');

node('wxLicenseDialog').close();
node('wxLicenseBlocked').close();
classes.add('wx-license-checking');classes.add('wx-license-locked');
vm.runInContext("wxLicenseState=null;wxLicenseReady=false;wxLicenseNoticeKey=''",context);
await ctx.wxPwaRefreshAI();
check(classes.has('wx-license-checking')&&!node('wxLicenseBlocked').open,'consulta antecipada não altera tela antes do editor carregar');
vm.runInContext('wxLicenseInitialize();wxLicenseRender()',context);
check(!classes.has('wx-license-checking')&&!classes.has('wx-license-locked')&&!node('wxLicenseDialog').open&&!node('wxLicenseBlocked').open,'licença permanente válida abre diretamente o editor sem aviso');
