/* Master Order Helper 1.36 — browser-only Google Sheets and local video workflow. */
const MOD_FFMPEG_VERSION="0.12.10", MOD_FFMPEG_SCRIPT=`https://cdn.jsdelivr.net/npm/@ffmpeg/ffmpeg@0.12.10/dist/umd/ffmpeg.js`, MOD_FFMPEG_CORE=`https://cdn.jsdelivr.net/npm/@ffmpeg/core@0.12.10/dist/umd`, MOD_FFMPEG_WORKER=`https://cdn.jsdelivr.net/npm/@ffmpeg/ffmpeg@0.12.10/dist/umd/814.ffmpeg.js`;
const MOD_CLIENT_ID = "154634144934-9hg9o4ra7uriu5hrivaaj73mduj7udf4.apps.googleusercontent.com";
const MOD_DISCOVERY = "https://sheets.googleapis.com/$discovery/rest?version=v4";
const MOD_SCOPE = "https://www.googleapis.com/auth/spreadsheets";
const modState = { id:"", title:"", tabs:[], sourceHeaders:[], sourceRows:[], vendors:[], assignments:new Map(), activeSource:"", tokenClient:null, gapiReady:false, gisReady:false, accessToken:"", mapping:{}, cut:null, cutObjectUrl:"", activeRangeVideo:null, screeners:[], screenerMetadata:new Map(), screenerMetadataPromise:null, shots:[], frameObserver:null, frameCleanupObserver:null, ensureShotFrames:null, releaseShotFrames:null, sourceDurationIndex:-1, exportingAe:false, excelJsPromise:null, worker:null, paddleOcr:null, paddleLoadPromise:null, ffmpeg:null, mediaMetadata:null, metadataPromise:null, ffmpegLogs:[], aeTapeTitles:new Map(), aeReviewMode:false, aeReviewIndex:0, aeOrderBlob:null, aeOrderFileName:"", aeOrderRevision:0, aeOrderPreparedRevision:-1, aeOrderPrepareError:"", aeOrderDeferPrepare:false, generalOrderMode:false, foxOrderMode:false, generalReviewStarted:false, generalEditingDetails:false, generalOrderBlob:null, generalOrderFileName:"", generalOrderRevision:0, generalOrderPreparedRevision:-1, generalOrderPrepareError:"", exportingPerSecond:false, generalOrderDeferPrepare:false, activeOrderDownloaded:false, switchingPerSecond:false, sourceSeekProfiles:new Map(), visualStartTcCache:new Map(), diagnostics:null };
const mod$ = id => document.getElementById(id);
const MOD_FIELDS = [
  {key:"vendor",label:"Source / Vendor",aliases:["source","vendor","vendor/source","archive source"]},
  {key:"type",label:"EDL Type",aliases:["type","archival class","media type","class"]},
  {key:"filename",label:"Original File Name",aliases:["original file name","original filename","source file name","source filename","original file"]},
  {key:"sftype",label:"Still / Footage (S/F)",aliases:["still(s)/ftg(f)","still/footage","still footage","s/f","media type"]},
  {key:"srcIn",label:"Source In",aliases:["source in","source in tc","src in","source in timecode"]},
  {key:"srcOut",label:"Source Out",aliases:["source out","source out tc","src out","source out timecode"]},
  {key:"timeIn",label:"Cut / Timeline In",aliases:["time in","timeline in","program in","record in"]},
  {key:"timeOut",label:"Cut / Timeline Out",aliases:["time out","timeline out","program out","record out"]},
  {key:"description",label:"Description / Notes",aliases:["description","file description","notes","comments"]},
  {key:"arc",label:"ARC / Final File Name",aliases:["final file name","arc number","arc","file name"]},
  {key:"sourceDuration",label:"Source Duration (EDL)",aliases:["source duration","edl duration","source duration (edl)","duration"]},
  {key:"audioVideo",label:"Audio/Video or Tracks (optional)",aliases:["audio/video","audio video","a/v","av","tracks","track"]}
];
function modStatus(message,kind=""){const el=mod$("modConnectionStatus");if(el){el.textContent=message;el.className="mod-status "+kind;}mod$("modStatusPill").textContent=kind==="error"?"Needs attention":kind==="good"?"Connected":"Ready";}
function modErr(e){return e?.result?.error?.message||e?.message||String(e);}
function modDiagReset(){modState.diagnostics={startedAt:new Date().toISOString(),startedClock:performance.now(),events:[],files:new Map(),shotNumber:0};const panel=mod$("modDiagPanel");panel?.classList.remove("hidden");modDiagCurrent("Waiting for frame preparation…");mod$("modDiagRecent")&&(mod$("modDiagRecent").textContent="Timings are recorded locally for this review.");}
function modDiagFile(file,role="source"){
  if(!modState.diagnostics||!file)return role==="cut"?"Reference cut":"Screener";
  const key=`${file.webkitRelativePath||file.name}:${file.size}:${file.lastModified}`,files=modState.diagnostics.files;
  if(files.has(key))return files.get(key).label;
  const label=role==="cut"?"Reference cut":`Screener ${[...files.values()].filter(x=>x.role==="source").length+1}`;
  const ext=String(file.name||"").split(".").pop()?.toLowerCase()||"unknown";
  files.set(key,{label,role:role==="cut"?"reference-cut":"source",sizeBytes:file.size,extension:ext});return label;
}
function modDiagCurrent(message){const el=mod$("modDiagCurrent");if(el)el.textContent=message;}
function modDiagRecord(stage,details={}){
  const d=modState.diagnostics;if(!d)return;
  const safe={elapsedMs:Math.round(performance.now()-d.startedClock),stage,...details};d.events.push(safe);
  const recent=mod$("modDiagRecent");if(recent){const last=d.events.slice(-3).reverse().map(e=>`${e.stage}: ${Number(e.durationMs||0).toFixed(0)} ms${e.asset?` · ${e.asset}`:""}${e.ok===false?" · failed":""}`).join(" | ");recent.textContent=last;}
}
function modDownloadDiagnostics(){
  const d=modState.diagnostics;if(!d)return;
  const events=d.events,totals={};for(const event of events){const key=event.stage;const item=totals[key]||(totals[key]={count:0,totalMs:0,maxMs:0,failures:0});item.count++;item.totalMs+=Number(event.durationMs)||0;item.maxMs=Math.max(item.maxMs,Number(event.durationMs)||0);if(event.ok===false)item.failures++;}
  const report={report:"Master Order Helper local performance diagnostics",version:"1.36",startedAt:d.startedAt,browser:navigator.userAgent,privacy:"No video, screenshots, source filenames, timecodes, spreadsheet values, or Google credentials are included. File labels are anonymized.",files:[...d.files.values()],stageTotals:totals,events};
  const blob=new Blob([JSON.stringify(report,null,2)],{type:"application/json"}),url=URL.createObjectURL(blob),a=document.createElement("a");a.href=url;a.download="Master Order Helper timing report.json";document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),30000);modDiagCurrent("Timing report downloaded. It contains local processing timings and anonymized file labels only.");
}
function modCellText(v){if(v==null)return "";if(typeof v==="object")return String(v.text??v.result??"").trim();return String(v).trim();}
function modTcNorm(v){return modCellText(v).replace(/\s+/g,"").replace(/\./g,":");}
function modExtractTc(v){return modCellText(v).match(/\d{2}:\d{2}:\d{2}[:;]\d{2}/)?.[0]||"";}
function modRate(v){const s=modCellText(v);const f=s.match(/(\d+(?:\.\d+)?)\s*\/\s*(\d+(?:\.\d+)?)/);if(f&&Number(f[2]))return Number(f[1])/Number(f[2]);const n=Number(s);return Number.isFinite(n)&&n>0?n:null;}
function modNominal(fps){return Math.abs(fps-23.976)<.02?24:Math.abs(fps-29.97)<.02?30:Math.abs(fps-59.94)<.02?60:Math.round(fps);}
function modParseTcFrames(tc,fps){const raw=modTcNorm(tc),p=raw.replace(";",":").split(":").map(Number),nom=modNominal(fps);if(p.length!==4||p.some(x=>!Number.isFinite(x))||p[1]>59||p[2]>59||p[3]>=nom)throw Error(`Invalid timecode: ${tc}`);let n=((p[0]*60+p[1])*60+p[2])*nom+p[3];if(raw.includes(";")&&(Math.abs(fps-29.97)<.02||Math.abs(fps-59.94)<.02))n-=(nom===60?4:2)*(p[0]*60+p[1]-Math.floor((p[0]*60+p[1])/10));return n;}
function modNormalizeFps(fps){fps=Number(fps);if(!Number.isFinite(fps)||fps<=0)return null;return Math.abs(fps-23.98)<.02?23.976:Math.abs(fps-29.98)<.03?29.97:Math.abs(fps-59.96)<.03?59.94:fps;}
function modMakeMetadata(fps,start,source){fps=modNormalizeFps(fps);start=modExtractTc(start);if(!fps||!start)throw Error("The file metadata did not include both a starting timecode and frame rate. The helper will not guess these values.");return{fps,startTimecode:start,source};}
function modFrameRateOnlyMetadata(fps,source){fps=modNormalizeFps(fps);if(!fps)throw Error("The file metadata did not include a usable video frame rate.");return{fps,startTimecode:"",source:source+" (frame rate only)"};}
function modMetadataFromProbe(p,allowMissingTc=false){const streams=p?.streams||[],v=streams.find(x=>x.codec_type==="video")||{},tags={...(p?.format?.tags||{}),...(v.tags||{})},fps=modRate(v.avg_frame_rate)||modRate(v.r_frame_rate),tc=Object.entries(tags).filter(([k])=>/time.?code|start.?time/i.test(k)).map(([,x])=>modExtractTc(x)).find(Boolean);return tc?modMakeMetadata(fps,tc,"FFmpeg"):allowMissingTc?modFrameRateOnlyMetadata(fps,"FFmpeg"):modMakeMetadata(fps,tc,"FFmpeg");}
function modMediaInfoMetadata(result,allowMissingTc=false){let tracks=result?.media?.track||result?.Media?.track||[];if(!Array.isArray(tracks))tracks=[tracks];const find=t=>tracks.find(x=>modCellText(x?.["@type"]).toLowerCase()===t.toLowerCase())||{},vid=find("Video"),gen=find("General"),get=(o,names)=>{for(const name of names){const k=Object.keys(o).find(x=>x.toLowerCase()===name.toLowerCase());if(k&&modCellText(o[k]))return o[k];}return "";};const a=get(vid,["FrameRate_Num","FrameRateNumerator"]),b=get(vid,["FrameRate_Den","FrameRateDenominator"]),fps=a&&b?Number(a)/Number(b):modRate(get(vid,["FrameRate","FrameRate_Original","FrameRate_Nominal"]));const tc=[get(vid,["TimeCode_FirstFrame","TimeCode_FirstFrame_Original","TimeCode_Start"]),get(gen,["TimeCode_FirstFrame","TimeCode","TimeCode_Start"]),get(vid,["TimeCode"]),...tracks.flatMap(x=>Object.entries(x||{}).filter(([k,v])=>/time.?code|start.?time/i.test(k)&&modCellText(v)).map(([,v])=>v))].map(modExtractTc).find(Boolean);return tc?modMakeMetadata(fps,tc,"MediaInfo"):allowMissingTc?modFrameRateOnlyMetadata(fps,"MediaInfo"):modMakeMetadata(fps,tc,"MediaInfo");}
function modFFmpegClass(){return window.FFmpegWASM?.FFmpeg||window.FFmpeg?.FFmpeg||(typeof window.FFmpeg==="function"?window.FFmpeg:null);}
function modLoadScript(url){return new Promise((resolve,reject)=>{const s=document.createElement("script");s.src=url;s.onload=resolve;s.onerror=()=>reject(Error("Could not load FFmpeg metadata tools."));document.head.append(s);});}
async function modBlobUrl(url,type){const r=await fetch(url);if(!r.ok)throw Error(`Could not load FFmpeg core (${r.status}).`);return URL.createObjectURL(new Blob([await r.blob()],{type}));}
async function modMediaInfoScan(file,allowMissingTc=false){let factory=window.MediaInfo?.default||window.MediaInfo?.mediaInfoFactory||window.MediaInfo||window.mediaInfoFactory;if(!factory){await modLoadScript("https://unpkg.com/mediainfo.js@0.3.7/dist/umd/index.min.js");factory=window.MediaInfo?.default||window.MediaInfo?.mediaInfoFactory||window.MediaInfo||window.mediaInfoFactory;}if(!factory)throw Error("MediaInfo did not load.");const mi=await factory({format:"object",full:true}),result=await mi.analyzeData(file.size,async(size,offset)=>new Uint8Array(await file.slice(offset,offset+size).arrayBuffer()));return modMediaInfoMetadata(result,allowMissingTc);}
async function modDetectMetadata(file,isScreener=false){
  modState.mediaMetadata=isScreener?modState.mediaMetadata:null;
  const status=isScreener?null:mod$("modMetadataStatus");
  if(status){status.className="mod-status";status.textContent="Reading embedded start timecode and frame rate with MediaInfo…";}
  let metadata=null,mediaInfoError=null,ffmpegError=null;
  // MediaInfo reads metadata in small file slices; try it first so multi-gigabyte cuts
  // do not need to be copied into one in-memory FFmpeg buffer for the common path.
  try{metadata=await modMediaInfoScan(file);}catch(e){mediaInfoError=e;}
  if(!metadata){
    try{
      if(!modFFmpegClass())await modLoadScript(MOD_FFMPEG_SCRIPT);
      const FFmpeg=modFFmpegClass();if(!FFmpeg)throw Error("FFmpeg library did not load.");
      if(!modState.ffmpeg){const urls=await Promise.all([modBlobUrl(MOD_FFMPEG_CORE+"/ffmpeg-core.js","text/javascript"),modBlobUrl(MOD_FFMPEG_CORE+"/ffmpeg-core.wasm","application/wasm"),modBlobUrl(MOD_FFMPEG_WORKER,"text/javascript")]);modState.ffmpeg=new FFmpeg();await modState.ffmpeg.load({coreURL:urls[0],wasmURL:urls[1],classWorkerURL:urls[2]});modState.ffmpeg.on?.("log",({message})=>modState.ffmpegLogs.push(message));}
      const ff=modState.ffmpeg,name="cut-"+Date.now()+"-"+file.name.replace(/[^\w.-]/g,"_");modState.ffmpegLogs=[];
      await ff.writeFile(name,new Uint8Array(await file.arrayBuffer()));
      try{if(typeof ff.ffprobe==="function"){await ff.ffprobe(["-v","error","-select_streams","v:0","-show_entries","stream=avg_frame_rate,r_frame_rate,width,height:stream_tags=timecode:format=duration:format_tags=timecode","-of","json",name,"-o","mod-probe.json"]);metadata=modMetadataFromProbe(JSON.parse(new TextDecoder().decode(await ff.readFile("mod-probe.json"))),isScreener);}}catch(e){ffmpegError=e;}
      if(!metadata){modState.ffmpegLogs=[];try{await ff.exec(["-hide_banner","-i",name]);}catch{}const report=modState.ffmpegLogs.join("\n"),tc=report.match(/time.?code\s*[:=]\s*([^\s,]+)/i)?.[1]||report.match(/time.?code[^\n]*?(\d{2}:\d{2}:\d{2}[:;]\d{2})/i)?.[1],rate=report.match(/(\d+(?:\.\d+)?)\s+(?:fps|tbr)\b/i)?.[1];try{metadata=tc?modMakeMetadata(modRate(rate),tc,"FFmpeg report"):isScreener?modFrameRateOnlyMetadata(modRate(rate),"FFmpeg report"):modMakeMetadata(modRate(rate),tc,"FFmpeg report");}catch(e){ffmpegError=e;}}
      try{await ff.deleteFile(name);}catch{}try{await ff.deleteFile("mod-probe.json");}catch{}
    }catch(e){ffmpegError=e;}
  }
  if(!metadata){const failure=mediaInfoError||ffmpegError||Error("Could not detect the file metadata.");if(status){status.className="mod-status error";status.textContent="Automatic detection failed: "+modErr(failure)+" Please confirm the file contains embedded start timecode metadata.";}throw failure;}
  if(isScreener)return metadata;
  modState.mediaMetadata=metadata;
  if(status){status.className="mod-status good";status.textContent=`Detected from ${metadata.source}: file starts at ${metadata.startTimecode} · ${metadata.fps} fps. EDL timecodes will be matched frame for frame.`;}
  mod$("modTimelineStart").value=metadata.startTimecode;mod$("modFps").value=String(metadata.fps);document.querySelector(".mod-cut-options")?.classList.remove("hidden");return metadata;
}
function modScreenerKey(file){return file.webkitRelativePath||file.name;}
async function modDetectScreenerMetadata(files){modState.screenerMetadata.clear();modState.visualStartTcCache.clear();mod$("modScreenerMetadataDetails").classList.add("hidden");mod$("modScreenerMetadataList").replaceChildren();const status=mod$("modScreenerMetadataStatus");if(!files.length){status.textContent="Choose the raw screener folder to detect each file’s start timecode and frame rate.";return;}status.className="mod-status";status.textContent=`Detecting metadata for ${files.length} screener file${files.length===1?"":"s"}…`;const errors=[];for(let i=0;i<files.length;i++){const file=files[i];try{let meta;try{meta=await modMediaInfoScan(file,true);}catch{meta=await modDetectMetadata(file,true);}modState.screenerMetadata.set(modScreenerKey(file),meta);}catch(e){errors.push(file.name+": "+modErr(e));}status.textContent=`Detected screener metadata for ${modState.screenerMetadata.size} of ${files.length} files (${i+1}/${files.length} scanned).`;}const list=mod$("modScreenerMetadataList"),details=mod$("modScreenerMetadataDetails"),table=document.createElement("table");table.className="mod-table";const head=document.createElement("tr");["Screener file","Start timecode","Frame rate","Read by"].forEach(text=>{const th=document.createElement("th");th.textContent=text;head.append(th);});const thead=document.createElement("thead");thead.append(head);const tbody=document.createElement("tbody");for(const file of files){const meta=modState.screenerMetadata.get(modScreenerKey(file)),tr=document.createElement("tr");[file.webkitRelativePath||file.name,meta?.startTimecode|| (meta?.fps?"Not embedded · clip-relative if valid":"Not detected"),meta?`${meta.fps} fps`:"",meta?.source||""].forEach(text=>{const td=document.createElement("td");td.textContent=text;tr.append(td);});tbody.append(tr);}table.append(thead,tbody);list.replaceChildren(table);details.classList.toggle("hidden",files.length===0);const withFps=[...modState.screenerMetadata.values()].filter(m=>Number.isFinite(m.fps)).length,withTc=[...modState.screenerMetadata.values()].filter(m=>modLooksLikeTc(m.startTimecode)).length;status.className=errors.length?"mod-status":"mod-status good";status.textContent=errors.length?`Detected a frame rate for ${withFps} of ${files.length} screener files; ${errors.length} file(s) still need review. ${withTc} include embedded start timecode.`:withTc===files.length?`Detected start timecode and frame rate for all ${files.length} screener files. Expand the list to verify each value.`:`Detected frame rates for all ${files.length} screeners; ${withTc} also include embedded start timecode. Screeners without embedded timecode use a valid clip-relative EDL position and are marked for visual verification.`;}

function modQuote(s){return "'"+String(s).replaceAll("'","''")+"'";}
function modParseId(url){const m=String(url).match(/docs\.google\.com\/spreadsheets\/d\/([\w-]+)/);if(!m)throw Error("Please paste a valid Google Sheets URL.");return m[1];}
function modNorm(s){return String(s??"").toLowerCase().replace(/[\s_\-()]/g,"").replace(/[^a-z0-9]/g,"");}
function modOptions(select,items){select.replaceChildren(...items.map(x=>{const o=document.createElement("option");o.value=x.value;o.textContent=x.label;return o;}));}
function modInitGoogle(){if(modState.gapiReady&&modState.gisReady){mod$("modConnect").disabled=false;return;}if(!window.gapi||!window.google?.accounts?.oauth2){setTimeout(modInitGoogle,250);return;}gapi.load("client",async()=>{try{await gapi.client.init({discoveryDocs:[MOD_DISCOVERY]});modState.gapiReady=true;modMaybeReady();}catch(e){modStatus("Google Sheets API could not initialize: "+modErr(e),"error");}});modState.tokenClient=google.accounts.oauth2.initTokenClient({client_id:MOD_CLIENT_ID,scope:MOD_SCOPE,callback:""});modState.gisReady=true;modMaybeReady();}
function modMaybeReady(){if(modState.gapiReady&&modState.gisReady){mod$("modConnect").disabled=false;modStatus("Ready. Paste a tracker link, then connect your Google account.");}}
function modAuthorize(){return new Promise((resolve,reject)=>{if(!modState.tokenClient)return reject(Error("Google sign-in is not ready yet."));modState.tokenClient.callback=r=>{if(r.error)return reject(Error(r.error));modState.accessToken=r.access_token;gapi.client.setToken({access_token:r.access_token});resolve();};modState.tokenClient.requestAccessToken({prompt:gapi.client.getToken()?"":"consent"});});}
async function modConnect(){try{modState.id=modParseId(mod$("modSheetUrl").value);modStatus("Connecting…");await modAuthorize();const r=await gapi.client.sheets.spreadsheets.get({spreadsheetId:modState.id,fields:"properties(title),sheets(properties(sheetId,title,gridProperties(rowCount,columnCount)))"});modState.title=r.result.properties.title;modState.tabs=r.result.sheets.map(s=>s.properties);const sourceTabs=modState.tabs,opts=sourceTabs.map(t=>({value:t.title,label:t.title}));modOptions(mod$("modSourceTab"),opts);const found=sourceTabs.find(t=>/cost|legal|flag|tracker/i.test(t.title));if(found)mod$("modSourceTab").value=found.title;mod$("modTabs").classList.remove("hidden");mod$("modDisconnect").disabled=false;modStatus(`Connected to “${modState.title}”. Choose a sheet tab.`,"good");}catch(e){modStatus("Could not connect: "+modErr(e),"error");}}
async function modDisconnect(){const t=gapi.client.getToken();if(t?.access_token)google.accounts.oauth2.revoke(t.access_token);gapi.client.setToken("");modState.id="";modState.sourceRows=[];modState.vendors=[];modState.assignments.clear();modState.activeSource="";modState.generalOrderMode=false;modState.generalReviewStarted=false;modState.generalEditingDetails=false;modState.shots=[];mod$("modTabs").classList.add("hidden");mod$("modMappingCard").classList.add("hidden");mod$("modOrderCard").classList.add("hidden");mod$("modSecondCard").classList.add("hidden");modStatus("Disconnected.");mod$("modDisconnect").disabled=true;}
async function modReadTab(title){const r=await gapi.client.sheets.spreadsheets.values.get({spreadsheetId:modState.id,range:modQuote(title)+"!A1:AZ",valueRenderOption:"FORMATTED_VALUE"});return r.result.values||[];}
function modInferMediaKind(row){const track=String(row?.audioVideo||"").trim().toLowerCase(),text=`${row?.type||""} ${row?.sftype||""} ${row?.filename||""}`.toLowerCase();if(/audio/.test(track)||/^a+(?:\d+)?$/.test(track)||/\baudio\b|sound|music/.test(text))return"Audio";if((/v/.test(track)&&/a/.test(track))||/audio\s*[/&+]\s*video|video\s*[/&+]\s*audio/.test(text))return"Audio/Video";if(/video/.test(track)||/^v\d*$/.test(track)||/video|footage|\bf\b/.test(text))return"Video";if(/still|photo|image|^s$/.test(String(row?.sftype||"").toLowerCase()))return"Still";return"";}
function modLooksLikeTc(value){return /^\d{2}[:;]\d{2}[:;]\d{2}[:;]\d{2}$/.test(String(value??"").trim());}
function modTimeHeaderScore(key,header){
  const raw=String(header??"").toLowerCase(),h=modNorm(header),tokens=raw.split(/[^a-z0-9]+/).filter(Boolean),side=key.endsWith("In")?"in":"out",isSource=key.startsWith("src");
  const hasSide=tokens.includes(side)||tokens.some(t=>[`${side}tc`,`${side}time`,`${side}timecode`,`time${side}`,`timecode${side}`,`tc${side}`,`source${side}`,`src${side}`,`cut${side}`,`timeline${side}`,`program${side}`,`record${side}`].includes(t));
  if(!hasSide){if(!isSource&&/timecode|tc/.test(h)&&((side==="in"&&/start|begin/.test(h))||(side==="out"&&/end|finish/.test(h))))return 95;return -100;}
  if(isSource){if(/source|src/.test(h))return h===`source${side}`||h===`src${side}`?150:120;if(/raw|original/.test(h))return 70;return -100;}
  if(/source|src|raw/.test(h))return -100;
  if(/cut|timeline|show|program|record|sequence|edit/.test(h))return 130;
  if(h===`time${side}`)return 115;
  if(/timecode|tc/.test(h))return 90;
  if(/time/.test(h))return 85;
  if(tokens.length===1&&tokens[0]===side)return 30;
  return -100;
}
function modResolveTimeColumns(headers,data,current){
  const resolved={...current},adjusted=[];
  for(const key of ["srcIn","srcOut","timeIn","timeOut"]){
    const candidates=headers.map((header,index)=>{
      const nonempty=data.map(r=>String(r[index]??"").trim()).filter(Boolean),valid=nonempty.filter(modLooksLikeTc).length;
      const ratio=nonempty.length?valid/nonempty.length:0,headerScore=modTimeHeaderScore(key,header);
      return{index,header,valid,ratio,headerScore,score:headerScore+ratio*45};
    }).filter(c=>c.headerScore>0&&c.valid>0&&c.ratio>=.5).sort((a,b)=>b.score-a.score||b.valid-a.valid);
    if(!candidates.length)continue;
    const selected=Number(resolved[key]),chosen=candidates.find(c=>c.index===selected&&c.headerScore>=85)||candidates[0];
    if(selected!==chosen.index){resolved[key]=chosen.index;adjusted.push(`${key} → ${String.fromCharCode(65+chosen.index)} (${chosen.header})`);}
  }
  return{mapping:resolved,adjusted};
}
function modBuildMap(headers){const holder=mod$("modColumnMap");holder.replaceChildren();MOD_FIELDS.forEach(field=>{const box=document.createElement("div");box.className="field";const lab=document.createElement("label");lab.textContent=field.label;lab.htmlFor="modMap_"+field.key;const sel=document.createElement("select");sel.id="modMap_"+field.key;const options=[{value:"",label:"Not mapped"},...headers.map((h,i)=>({value:String(i),label:`${String.fromCharCode(65+i)} · ${h||"(blank header)"}`}))];modOptions(sel,options);const alias=field.aliases.map(modNorm);let index=headers.findIndex(h=>alias.includes(modNorm(h)));if(index<0)index=headers.findIndex(h=>alias.some(a=>a.length>3&&modNorm(h).includes(a)));if(index>=0)sel.value=String(index);const sample=document.createElement("div");sample.className="mod-note mod-map-sample";sample.id=`modMapSample_${field.key}`;const update=()=>{const i=Number(sel.value);sample.textContent=i>=0&&headers[i]!==undefined?`Column sample: ${String(headers[i]||"(blank header)")} · first value: ${String(modState.mappingPreview?.[i]??"")||"(blank)"}`:"Column sample: not mapped";};sel.addEventListener("change",update);box.append(lab,sel,sample);holder.append(box);update();});mod$("modMappingCard").classList.remove("hidden");}
async function modLoadRows(){try{modStatus("Loading source tab…");const rows=await modReadTab(mod$("modSourceTab").value);if(rows.length<2)throw Error("The selected tab needs a header row and data rows.");modState.sourceHeaders=rows[0];modState.mapping={};MOD_FIELDS.forEach(f=>{const v=mod$("modMap_"+f.key).value;modState.mapping[f.key]=v===""?null:Number(v);});const tcResolution=modResolveTimeColumns(rows[0],rows.slice(1),modState.mapping);modState.mapping=tcResolution.mapping;modState.sourceDurationIndex=Number.isInteger(modState.mapping.sourceDuration)?modState.mapping.sourceDuration:-1;for(const key of ["srcIn","srcOut","timeIn","timeOut"]){const sel=mod$("modMap_"+key);if(sel&&modState.mapping[key]!=null)sel.value=String(modState.mapping[key]);}modState.mappingPreview=rows[1]||[];MOD_FIELDS.forEach(({key})=>{const sel=mod$("modMap_"+key);if(sel)sel.dispatchEvent(new Event("change"));});const get=(row,key)=>{const i=modState.mapping[key];return i==null?"":String(row[i]??"").trim();};modState.sourceRows=rows.slice(1).map((r,i)=>({rowNumber:i+2,values:r,vendor:get(r,"vendor"),type:get(r,"type"),filename:get(r,"filename"),sftype:get(r,"sftype"),srcIn:get(r,"srcIn"),srcOut:get(r,"srcOut"),sourceDuration:modState.sourceDurationIndex>=0?modCellText(r[modState.sourceDurationIndex]):"",audioVideo:get(r,"audioVideo"),timeIn:get(r,"timeIn"),timeOut:get(r,"timeOut"),description:get(r,"description"),arc:get(r,"arc")})).filter(r=>r.vendor&&(r.filename||r.timeIn||r.timeOut||r.srcIn||r.description));if(!modState.sourceRows.length)throw Error("No source rows found. Check the source, filename, and timecode column mappings.");const sources=[...new Set(modState.sourceRows.map(r=>r.vendor))].sort((a,b)=>a.localeCompare(b));modState.vendors=sources;modState.assignments.clear();sources.forEach(name=>modState.assignments.set(name,""));mod$("modOrderCard").classList.remove("hidden");modRenderSourceAssignments();const correction=tcResolution.adjusted.length?` Timecode columns were corrected from tracker values: ${tcResolution.adjusted.join("; ")}.`:" Timecode column samples are shown above for review.";mod$("modOrderStatus").textContent=`Loaded ${modState.sourceRows.length} EDL rows across ${sources.length} sources. Choose how each source should be handled.`;mod$("modLoadStatus").textContent=correction;modStatus("Source list loaded.","good");}catch(e){mod$("modLoadStatus").textContent=modErr(e);modStatus("Could not load rows: "+modErr(e),"error");}}
function modIsAEMediaResources(name){return String(name||"").trim().toUpperCase()==="A+E MEDIA RESOURCES";}
function modIsFoxArchive(name){return /\bFOX\b/i.test(String(name||""))&&/(ARCHIV|NEWS)/i.test(String(name||""));}
function modDurationSeconds(value,fps){
  const s=String(value??"").trim();if(!s)return null;
  if(s.includes(":")||s.includes(";")){
    const tc=s.replace(/;/g,":").split(":");
    if(tc.length===4&&tc.every(x=>/^\d+$/.test(x))){const [h,m,sec,frames]=tc.map(Number);if(m>59||sec>59||!fps||frames>=modNominal(fps))return null;return h*3600+m*60+sec+frames/fps;}
    if(tc.length===3&&tc.slice(0,2).every(x=>/^\d+$/.test(x))&&/^\d+(?:\.\d+)?$/.test(tc[2])){const h=Number(tc[0]),m=Number(tc[1]),sec=Number(tc[2]);if(m>59||sec>=60)return null;return h*3600+m*60+sec;}
    if(tc.length===2&&tc.every(x=>/^\d+(?:\.\d+)?$/.test(x))){const m=Number(tc[0]),sec=Number(tc[1]);if(sec>=60)return null;return m*60+sec;}
    return null;
  }
  const n=Number(s.replace(/,/g,""));return Number.isFinite(n)&&n>=0?n:null;
}
function modTcExcelDay(tc,fps){const s=String(tc||"").trim().replace(/;/g,":").replace(/\./g,":");const p=s.split(":").map(Number);if(p.length!==4||p.some(x=>!Number.isFinite(x))||!fps)return null;const [h,m,sec,frames]=p;if(m>59||sec>59||frames>=modNominal(fps))return null;return(h*3600+m*60+sec+frames/fps)/86400;}
function modAeRoundedRange(shot,fps){const parse=tc=>{const p=String(tc||"").trim().split(/[:;.]/).map(Number);if(!modLooksLikeTc(tc)||p.length!==4||p.some(n=>!Number.isInteger(n)||n<0)||p[1]>59||p[2]>59||p[3]>=modNominal(fps))return null;return {seconds:p[0]*3600+p[1]*60+p[2],frames:p[3]};};const a=parse(shot.ocrIn),b=parse(shot.ocrOut);if(!a||!b||b.seconds<a.seconds||(b.seconds===a.seconds&&b.frames<=a.frames))return null;const end=b.seconds+(b.frames>0?1:0);return {start:a.seconds,end,duration:end-a.seconds};}
function modAeOrderIssues(){
  const issues=[];if(!String(mod$("modAeClient")?.value||"").trim())issues.push("enter a Client");if(!String(mod$("modAeProject")?.value||"").trim())issues.push("enter a Project / Episode");if(!String(mod$("modAeOrderDate")?.value||"").trim())issues.push("enter an Order Date");if(!modState.shots.length)issues.push("build the shot review");
  for(const shot of modState.shots){if(shot.skipped)continue;if(!shot.confirmed)issues.push(`confirm shot from tracker row ${shot.rowNumber}`);if(!shot.processedOnce)issues.push(`prepare screenshots for tracker row ${shot.rowNumber}`);if(!modLooksLikeTc(shot.ocrIn)||!modLooksLikeTc(shot.ocrOut))issues.push(`verify burnt-in timecodes on tracker row ${shot.rowNumber}`);if(!String(shot.aeTapeNumber||"").trim()||!String(shot.aeProgramTitle||"").trim()||!String(shot.aeDescription||"").trim())issues.push(`complete the A+E fields on tracker row ${shot.rowNumber}`);const durationFps=modState.screenerMetadata.get(shot.screener?modScreenerKey(shot.screener):"")?.fps||modState.mediaMetadata?.fps||24;if(!modAeRoundedRange(shot,durationFps))issues.push(`check OCR timecode range on tracker row ${shot.rowNumber}`);if(!shot.screener||shot.sourceInAvailable!==true)issues.push(`Source In image is unavailable on tracker row ${shot.rowNumber}`);}
  return issues;
}
function modInvalidatePerSecondOrderBlob(){modState.generalOrderRevision++;modState.generalOrderBlob=null;modState.generalOrderFileName="";modState.generalOrderPreparedRevision=-1;modState.generalOrderPrepareError="";}
function modInvalidateAeOrderBlob(){modState.aeOrderRevision++;modState.aeOrderBlob=null;modState.aeOrderFileName="";modState.aeOrderPreparedRevision=-1;modState.aeOrderPrepareError="";modInvalidatePerSecondOrderBlob();}
function modUpdateAeOrderState(deferPrepare=modState.aeOrderDeferPrepare){if(modState.generalOrderMode){modUpdatePerSecondOrderState(modState.generalOrderDeferPrepare);return;}const button=mod$("modExportAeOrder"),status=mod$("modAeOrderStatus"),setup=mod$("modAeOrderSetup");if(!button||!status)return;const isAe=modIsAEMediaResources(modState.activeSource),allConfirmed=modState.shots.some(shot=>shot.confirmed&&!shot.skipped)&&modState.shots.every(shot=>shot.confirmed||shot.skipped);if(setup)setup.classList.toggle("hidden",!isAe);mod$("modPerSecondOrderSetup")?.classList.add("hidden");mod$("modWriteSecond")?.classList.add("hidden");button.classList.toggle("hidden",!isAe||!allConfirmed);status.classList.toggle("hidden",!isAe||!allConfirmed);modUpdateAeReviewControls();if(!isAe){button.disabled=true;return;}const confirmed=modState.shots.filter(shot=>shot.confirmed&&!shot.skipped).length,issues=modAeOrderIssues();button.disabled=issues.length>0||modState.exportingAe||(!modState.aeOrderBlob&&!modState.aeOrderPrepareError);button.textContent=modState.aeOrderBlob&&modState.aeOrderPreparedRevision===modState.aeOrderRevision?"Download A+E Order Form":modState.aeOrderPrepareError?"Retry Form Preparation":modState.aeOrderDeferPrepare?"Finish Order Details":"Preparing Order Form…";if(issues.length)status.textContent=`${confirmed} of ${modState.shots.length} shots confirmed. ${issues[0]||""}`;else if(modState.exportingAe)status.textContent="Preparing the Excel order form and adding Source In images…";else if(deferPrepare)status.textContent="Order details changed. Move out of the field to prepare the updated form.";else if(modState.aeOrderBlob&&modState.aeOrderPreparedRevision===modState.aeOrderRevision)status.textContent="Order form ready. Select Download A+E Order Form.";else if(modState.aeOrderPrepareError)status.textContent=`Could not prepare the order form: ${modState.aeOrderPrepareError}. Select Retry Form Preparation to try again.`;else status.textContent="Preparing the Excel order form…";if(allConfirmed&&!issues.length&&!deferPrepare&&!modState.exportingAe&&!modState.aeOrderBlob&&!modState.aeOrderPrepareError)void modPrepareAeOrderForm();}
function modUpdatePerSecondOrderState(deferPrepare=modState.generalOrderDeferPrepare){const button=mod$("modExportPerSecondOrder"),status=mod$("modPerSecondOrderStatus");if(!button||!status)return;const active=modState.generalOrderMode,isFox=modState.foxOrderMode,allConfirmed=modState.shots.some(shot=>shot.confirmed&&!shot.skipped)&&modState.shots.every(shot=>shot.confirmed||shot.skipped);button.classList.toggle("hidden",!active||!allConfirmed);status.classList.toggle("hidden",!active||!allConfirmed);mod$("modAeOrderSetup")?.classList.add("hidden");mod$("modPerSecondOrderSetup")?.classList.toggle("hidden",!active||(modState.generalReviewStarted&&!modState.generalEditingDetails));document.querySelectorAll(".mod-generic-order-field").forEach(el=>el.classList.toggle("hidden",isFox));document.querySelectorAll(".mod-fox-order-field").forEach(el=>el.classList.toggle("hidden",!isFox));const heading=document.querySelector(".mod-general-order-heading");if(heading)heading.textContent=isFox?"FOX Archives Order Details":"Per Second Order Details";mod$("modWriteSecond")?.classList.add("hidden");modUpdateAeReviewControls();if(!active){button.disabled=true;return;}const confirmed=modState.shots.filter(shot=>shot.confirmed&&!shot.skipped).length,issues=modGeneralOrderIssues();button.disabled=issues.length>0||modState.exportingPerSecond||(!modState.generalOrderBlob&&!modState.generalOrderPrepareError);button.textContent=modState.generalOrderBlob&&modState.generalOrderPreparedRevision===modState.generalOrderRevision?(isFox?"Download FOX Order Form":"Download Per Second Order Form"):modState.generalOrderPrepareError?"Retry Form Preparation":"Preparing Order Form…";if(issues.length)status.textContent=`${confirmed} of ${modState.shots.length} shots confirmed. ${issues[0]||""}`;else if(modState.exportingPerSecond)status.textContent=`Preparing the ${isFox?"FOX":"Per Second"} Excel form and adding Source In images…`;else if(deferPrepare)status.textContent="Order details changed. Move out of the field to prepare the updated form.";else if(modState.generalOrderBlob&&modState.generalOrderPreparedRevision===modState.generalOrderRevision)status.textContent=`Order form ready. Select Download ${isFox?"FOX":"Per Second"} Order Form.`;else if(modState.generalOrderPrepareError)status.textContent=`Could not prepare the form: ${modState.generalOrderPrepareError}. Select Retry Form Preparation to try again.`;else status.textContent="Preparing the Excel order form…";if(allConfirmed&&!issues.length&&!deferPrepare&&!modState.exportingPerSecond&&!modState.generalOrderBlob&&!modState.generalOrderPrepareError)void modPreparePerSecondOrderForm();}
function modVendorRows(){return modState.sourceRows.filter(r=>r.vendor===modState.activeSource);}
function modRenderSourceAssignments(){const root=mod$("modSourceAssignments");root.replaceChildren();for(const name of modState.vendors){const rows=modState.sourceRows.filter(r=>r.vendor===name),line=document.createElement("div");line.className="mod-source-assignment";const title=document.createElement("div");title.className="mod-source-name";title.textContent=name;const detail=document.createElement("div");detail.className="mod-note";detail.textContent=`${rows.length} EDL row${rows.length===1?"":"s"}`;const select=document.createElement("select");select.setAttribute("aria-label",`Order type for ${name}`);select.dataset.source=name;modOptions(select,[{value:"",label:"Select type"},{value:"asset",label:"Per Asset"},{value:"second",label:"Per Second"},{value:"na",label:"N/A"},{value:"fairuse",label:"Fair Use"},{value:"pd",label:"Public Domain"}]);select.value=modState.assignments.get(name)||"";select.addEventListener("change",()=>{modState.assignments.set(name,select.value);modUpdateOutputControls();});line.append(title,detail,select);root.append(line);}modUpdateOutputControls();}
function modSetDateToday(input){if(!input||input.value)return;const now=new Date();input.value=`${now.getFullYear()}-${String(now.getMonth()+1).padStart(2,"0")}-${String(now.getDate()).padStart(2,"0")}`;}
function modUpdateNextReviewControl(){
  const select=mod$("modSecondVendorSelect"),button=mod$("modStartSecondReview"),note=mod$("modNextReviewNote");if(!select||!button)return;
  const selected=select.value,current=modState.activeSource,hasCurrent=Boolean(current),same=selected===current,hasShots=modState.shots.length>0,allConfirmed=hasShots&&modState.shots.every(s=>s.confirmed),needsDownload=hasShots&&allConfirmed&&!modState.activeOrderDownloaded,resetNeeded=hasCurrent&&modState.activeOrderDownloaded;
  button.textContent=hasCurrent?"Start Next Review":"Start Shot Review";
  button.disabled=modState.switchingPerSecond||!selected||(hasCurrent&&(same||(hasShots&&!allConfirmed)||needsDownload||resetNeeded));
  mod$("modResetSecondReview")?.classList.toggle("hidden",!resetNeeded);
  if(!note)return;
  note.textContent=!selected?"Choose a source marked Per Second.":!hasCurrent?"Choose a source, then start its review.":same&&hasShots?`Currently reviewing ${current}. Choose another source after confirming and downloading this order.`:same?`${current} is selected. Complete its order details in the shot review pane below.`:hasShots&&!allConfirmed?`Finish confirming all shots for ${current} before switching sources.`:needsDownload?`Download the completed ${current} order form before starting the next review.`:resetNeeded?"Order downloaded. Select Reset Per Second Order Feature to choose the next source.":`${current} is complete. Start the next review for ${selected}.`;
}
function modRestoreReviewControls(){
  const rehome=(homeId,nodeId)=>{const home=mod$(homeId),node=mod$(nodeId);if(home&&node)home.append(node);};
  rehome("modAeOrderActionHome","modExportAeOrder");rehome("modAeOrderActionHome","modAeOrderStatus");
  rehome("modPerSecondOrderActionHome","modExportPerSecondOrder");rehome("modPerSecondOrderActionHome","modPerSecondOrderStatus");
  const card=mod$("modSecondCard"),controls=mod$("modAeReviewControls");if(card&&controls)card.append(controls);
}
function modResetActiveReview(){
  modRestoreReviewControls();
  modInvalidateAeOrderBlob();
  modState.frameObserver?.disconnect();modState.frameCleanupObserver?.disconnect();modState.frameObserver=null;modState.frameCleanupObserver=null;
  modState.shots=[];modState.activeOrderDownloaded=false;modState.aeReviewMode=false;modState.aeReviewIndex=0;modState.generalReviewStarted=false;modState.generalEditingDetails=false;modState.aeTapeTitles.clear();modState.aeOrderBlob=null;modState.aeOrderFileName="";modState.aeOrderPreparedRevision=-1;modState.aeOrderPrepareError="";modState.generalOrderBlob=null;modState.generalOrderFileName="";modState.generalOrderPreparedRevision=-1;modState.generalOrderPrepareError="";
  for(const id of ["modShots","modAeTapeList"])mod$(id)?.replaceChildren();
  for(const id of ["modExportAeOrder","modAeOrderStatus","modExportPerSecondOrder","modPerSecondOrderStatus","modAeReviewControls","modAeTapePage","modAeOrderSetup","modPerSecondOrderSetupStatus"])mod$(id)?.classList.add("hidden");
  mod$("modShots")?.classList.add("hidden");mod$("modBuildFrames").disabled=false;mod$("modProgressBar").style.width="0%";mod$("modFrameStatus").textContent="";
}
async function modStartSelectedSecondReview(){
  const name=mod$("modSecondVendorSelect").value,note=mod$("modNextReviewNote");if(!name)return;
  if(modState.assignments.get(name)!=="second"){if(note)note.textContent=`${name} is no longer assigned Per Second. Update the source assignment first.`;return;}
  if(modState.activeSource&&modState.activeSource!==name&&modState.shots.length){
    if(!modState.shots.every(s=>s.confirmed)){if(note)note.textContent=`Finish confirming every ${modState.activeSource} shot before switching.`;return;}
    if(!modState.activeOrderDownloaded){if(note)note.textContent=`Download the completed ${modState.activeSource} order form, then reset before starting another review.`;return;}
    if(note)note.textContent="Select Reset Per Second Order Feature before starting another source.";return;
  }
  modState.switchingPerSecond=true;modUpdateNextReviewControl();
  try{
    modResetActiveReview();const isAe=modIsAEMediaResources(name),isFox=modIsFoxArchive(name);modState.activeSource=name;modState.generalOrderMode=!isAe;modState.foxOrderMode=isFox;modState.activeOrderDownloaded=false;
    mod$("modBuildFrames").classList.toggle("hidden",!isAe);mod$("modWriteSecond").disabled=true;mod$("modWriteSecond").classList.add("hidden");
    mod$("modExportAeOrder").disabled=true;mod$("modExportPerSecondOrder").disabled=true;mod$("modSecondCard").classList.add("mod-ae-review-layout");mod$("modSecondCard").classList.remove("mod-ae-review-running");
    mod$("modReviewSourceName").textContent=`${name} · Per Second`;mod$("modSecondCard").classList.remove("hidden");
    if(isAe){mod$("modSecondCard").scrollIntoView({behavior:"smooth",block:"start"});await modBuildFrames();}
    else{
      mod$("modPerSecondStartReview").textContent="Start Shot Review";mod$("modPerSecondOrderSetup").classList.remove("hidden");modUpdatePerSecondOrderState();
      mod$("modPerSecondOrderSetup").scrollIntoView({behavior:"smooth",block:"center"});mod$("modPerSecondOrderSetupStatus").className="mod-status";mod$("modPerSecondOrderSetupStatus").textContent=`${name} selected. Enter the order details, then start its shot review.`;
    }
  }catch(e){const message=`Could not start ${name}: ${modErr(e)}`;mod$("modFrameStatus").textContent=message;if(note)note.textContent=message;}
  finally{modState.switchingPerSecond=false;modUpdateNextReviewControl();}
}
function modResetPerSecondFeature(){
  modResetActiveReview();modState.activeSource="";modState.generalOrderMode=false;modState.foxOrderMode=false;modState.generalReviewStarted=false;modState.generalEditingDetails=false;modState.activeOrderDownloaded=false;
  mod$("modSecondVendorSelect").value="";mod$("modSecondCard").classList.add("hidden");mod$("modSecondCard").classList.remove("mod-ae-review-running","mod-ae-review-layout");mod$("modReviewSourceName").textContent="Per Second shot review";
  mod$("modAeTapePage").classList.add("hidden");mod$("modAeOrderSetup").classList.add("hidden");mod$("modPerSecondOrderSetup").classList.add("hidden");mod$("modAeReviewControls").classList.add("hidden");mod$("modResetSecondReview").classList.add("hidden");mod$("modStartSecondReview").textContent="Start Shot Review";
  modUpdateNextReviewControl();mod$("modSecondVendorSelect").focus();mod$("modSecondSources").scrollIntoView({behavior:"smooth",block:"center"});
}
function modUpdateOutputControls(){
  const second=[...modState.assignments].filter(([,kind])=>kind==="second").map(([name])=>name),select=mod$("modSecondVendorSelect");
  const previous=select.value;modOptions(select,[{value:"",label:second.length?"Select Per Second source":"Assign a source as Per Second first"},...second.map(name=>({value:name,label:name}))]);
  if(second.includes(previous))select.value=previous;else if(second.length===1)select.value=second[0];
  mod$("modSecondSetup").classList.toggle("hidden",!second.length);mod$("modOutputSummary").textContent=`${second.length} Per Second · ${[...modState.assignments.values()].filter(x=>x==="asset").length} Per Asset · ${[...modState.assignments.values()].filter(x=>x==="fairuse").length} Fair Use · ${[...modState.assignments.values()].filter(x=>x==="pd").length} Public Domain · ${[...modState.assignments.values()].filter(x=>x==="na").length} N/A · ${[...modState.assignments.values()].filter(x=>!x).length} Unassigned`;
  modUpdateNextReviewControl();
}
function modAddTabRequest(title){return gapi.client.sheets.spreadsheets.batchUpdate({spreadsheetId:modState.id,resource:{requests:[{addSheet:{properties:{title}}}]}});}
function modUniqueTabName(base){const stamp=new Date().toISOString().slice(0,19).replace(/[T:]/g,"-");return (base+" "+stamp).slice(0,95);}
async function modWriteTab(title,values,styleHeader=false){const created=await gapi.client.sheets.spreadsheets.batchUpdate({spreadsheetId:modState.id,resource:{requests:[{addSheet:{properties:{title,gridProperties:{rowCount:Math.max(1000,values.length+20),columnCount:Math.max(26,values[0]?.length||26)}}}}]}});await gapi.client.sheets.spreadsheets.values.update({spreadsheetId:modState.id,range:modQuote(title)+"!A1",valueInputOption:"RAW",resource:{values}});if(styleHeader){const sheetId=created.result.replies[0].addSheet.properties.sheetId;await gapi.client.sheets.spreadsheets.batchUpdate({spreadsheetId:modState.id,resource:{requests:[{repeatCell:{range:{sheetId,startRowIndex:0,endRowIndex:1,startColumnIndex:0,endColumnIndex:values[0].length},cell:{userEnteredFormat:{backgroundColor:{red:0.84,green:0.92,blue:0.98},textFormat:{bold:true}}},fields:"userEnteredFormat.backgroundColor,userEnteredFormat.textFormat.bold"}}]}});}}
function modVendorBlock(vendor){const ids=[...new Set(modState.sourceRows.filter(r=>r.vendor===vendor).map(r=>r.filename.trim()).filter(Boolean))];return {vendor,ids};}
function modAssetMatrix(blocks){const width=blocks.length*2-1,max=Math.max(1,...blocks.map(b=>b.ids.length));const grid=Array.from({length:max+1},()=>Array(width).fill(""));blocks.forEach((b,i)=>{const c=i*2;grid[0][c]=b.vendor;b.ids.forEach((id,r)=>grid[r+1][c]=id);});return grid;}
async function modGenerateOrders(){const assets=[...modState.assignments].filter(([,k])=>k==="asset").map(([n])=>n),fair=[...modState.assignments].filter(([,k])=>k==="fairuse").map(([n])=>n),pd=[...modState.assignments].filter(([,k])=>k==="pd").map(([n])=>n);const total=assets.length+fair.length+pd.length;if(!total)return alert("There are no Per Asset, Fair Use, or Public Domain tabs to create yet. Sources marked N/A or left unassigned are skipped.");if(!confirm(`Create output tabs for ${assets.length} Per Asset source(s), ${fair.length} Fair Use source(s), and ${pd.length} Public Domain source(s)? Sources marked N/A or left unassigned will be skipped.`))return;const button=mod$("modGenerateOrders");button.disabled=true;try{const made=[];if(assets.length){const blocks=assets.map(modVendorBlock);const name=modUniqueTabName("MO Asset");await modWriteTab(name,modAssetMatrix(blocks),true);made.push(`${name} (Per Asset)`);}if(fair.length){const rows=modState.sourceRows.filter(r=>fair.includes(r.vendor));const values=[["Element / Original File Name","Source","Show In","Show Out","Description","Tracker Row"],...rows.map(r=>[r.filename,r.vendor,r.timeIn,r.timeOut,r.description,r.rowNumber])];const name=modUniqueTabName("MO Fair Use");await modWriteTab(name,values);made.push(`${name} (Fair Use)`);}if(pd.length){const rows=modState.sourceRows.filter(r=>pd.includes(r.vendor)),values=[modState.sourceHeaders,...rows.map(r=>r.values)];const name=modUniqueTabName("MO Public Domain");await modWriteTab(name,values);made.push(`${name} (Public Domain)`);}mod$("modOrderStatus").textContent="Created: "+made.join(" · ");}catch(e){mod$("modOrderStatus").textContent="Could not create all output tabs: "+modErr(e);}finally{button.disabled=false;}}
function modArcKey(value){const match=String(value||"").match(/(?:^|[^A-Z0-9])([A-Z0-9]+ARC\d{4,})(?=$|[^A-Z0-9])/i);return match?match[1].toUpperCase():"";}
function modExtractArc(row){return modArcKey(row.arc)||modArcKey(row.filename)||modArcKey(`${row.arc||""} ${row.filename||""}`);}
function modFindScreener(arc){const key=modArcKey(arc);if(!key)return null;return modState.screeners.find(file=>modArcKey(file.name)===key||modArcKey(file.webkitRelativePath)===key)||null;}
function modExtractAeTapeNumber(filename){const name=String(filename||""),pattern=name.match(/(?:^|[_-])[A-Z0-9]{3}_[A-Z0-9]{4,}_(\d{5,7})(?=_|$)/i);if(pattern)return pattern[1];const legacy=name.match(/(?:^|[_-])(\d{4,})(?=[_-]CRS(?:[_\-.]|$))/i);return legacy?legacy[1]:"";}
function modApplyAeTapeTitle(tapeId,title){const normalized=String(tapeId||"").trim();if(!normalized)return;const value=String(title||"").trim();modState.aeTapeTitles.set(normalized,value);let changed=false;for(const shot of modState.shots){if(String(shot.aeTapeNumber||"").trim()!==normalized)continue;shot.aeProgramTitle=value;if(shot.inputProgram)shot.inputProgram.value=value;if(shot.confirmed){shot.confirmed=false;changed=true;}}if(changed)modInvalidateAeOrderBlob();modUpdateAeOrderState();}
function modBuildAeTapePage(){const root=mod$("modAeTapeList"),groups=new Map();for(const file of modState.screeners){const id=modExtractAeTapeNumber(file.name);if(!id)continue;if(!groups.has(id))groups.set(id,[]);groups.get(id).push(file);}const entries=[...groups.entries()].sort((a,b)=>a[0].localeCompare(b[0],undefined,{numeric:true}));root.replaceChildren();if(!entries.length){root.innerHTML='<div class="mod-empty">No A+E tape IDs were recognized in the uploaded elements folder. You can enter Tape # and Program/Tape Title manually on each shot.</div>';mod$("modAeTapeStatus").textContent="No matching A+E Tape IDs detected. The shot review remains available for manual entry.";mod$("modAeStartReview").disabled=false;return;}const table=document.createElement("table");table.className="mod-table mod-ae-tape-table";const head=document.createElement("tr");["A+E Tape #","Uploaded files","Matching ARC numbers","Program/Tape Title"].forEach(label=>{const th=document.createElement("th");th.textContent=label;head.append(th);});const thead=document.createElement("thead");thead.append(head);const tbody=document.createElement("tbody");for(const [id,files] of entries){const shots=modState.shots.filter(s=>String(s.aeTapeNumber||"").trim()===id),arcs=[...new Set(shots.map(s=>s.arc).filter(Boolean))],tr=document.createElement("tr"),tape=document.createElement("td"),fileCount=document.createElement("td"),arcCell=document.createElement("td"),titleCell=document.createElement("td"),input=document.createElement("input");tape.textContent=id;fileCount.textContent=String(files.length);arcCell.textContent=arcs.length?arcs.join(", "):"No EDL rows matched";input.type="text";input.value=modState.aeTapeTitles.get(id)||"";input.placeholder="Enter program or tape title";input.setAttribute("aria-label",`Program/Tape Title for A+E Tape ${id}`);input.addEventListener("input",()=>{modApplyAeTapeTitle(id,input.value);modUpdateAeTapeStatus(entries);});titleCell.append(input);tr.append(tape,fileCount,arcCell,titleCell);tbody.append(tr);}table.append(thead,tbody);root.append(table);modUpdateAeTapeStatus(entries);}
function modUpdateAeTapeStatus(entries){const ids=entries||[...new Map(modState.screeners.map(f=>[modExtractAeTapeNumber(f.name),f]).filter(([id])=>id))];const required=ids.filter(([id])=>modState.shots.some(s=>String(s.aeTapeNumber||"").trim()===id));const missing=required.filter(([id])=>!String(modState.aeTapeTitles.get(id)||"").trim());const matched=required.length;mod$("modAeTapeStatus").textContent=`Detected ${ids.length} unique A+E Tape ID${ids.length===1?"":"s"}; ${matched} ID${matched===1?"":"s"} match this order's EDL shots. ${missing.length?`Add a title for each matched ID before continuing (${missing.map(([id])=>id).join(", ")}).`:`Matched tape titles are ready. IDs without matching EDL shots are optional.`}`;mod$("modAeStartReview").disabled=missing.length>0;}
function modAeShotIssues(shot){const issues=[];if(!shot)return ["shot is unavailable"];if(!modLooksLikeTc(shot.ocrIn))issues.push("confirm TC In");if(!modLooksLikeTc(shot.ocrOut))issues.push("confirm TC Out");if(!String(shot.aeTapeNumber||"").trim())issues.push("enter A+E Tape #");if(!String(shot.aeProgramTitle||"").trim())issues.push("enter Program/Tape Title");if(!String(shot.aeDescription||"").trim())issues.push("enter Clip/Shot Description");const fps=modState.screenerMetadata.get(shot.screener?modScreenerKey(shot.screener):"")?.fps||modState.mediaMetadata?.fps||24;if(!modAeRoundedRange(shot,fps))issues.push("OCR timecode range is invalid");if(!shot.processedOnce||!shot.framesReady)issues.push("wait for this shot's screenshots to finish loading");if(!shot.screener||shot.sourceInAvailable!==true)issues.push("Source In image is unavailable");return issues;}
function modGeneralShotIssues(shot,requireFrames=true){const issues=[];if(!shot)return ["shot is unavailable"];if(!modLooksLikeTc(shot.ocrIn))issues.push("confirm TC In");if(!modLooksLikeTc(shot.ocrOut))issues.push("confirm TC Out");if(!String(shot.sourceDuration||"").trim())issues.push("Source Duration is missing");else{const fps=modState.screenerMetadata.get(shot.screener?modScreenerKey(shot.screener):"")?.fps||modState.mediaMetadata?.fps||24;if(modDurationSeconds(shot.sourceDuration,fps)==null)issues.push("Source Duration is invalid");}if(modState.foxOrderMode&&!String(shot.orderDescription||"").trim())issues.push("enter Shot Description");if(!modState.foxOrderMode&&!shot.mediaKind)issues.push("select Audio/Video");if(requireFrames&&(!shot.processedOnce||!shot.framesReady))issues.push("wait for this shot's frames to load");if(!shot.screener||shot.sourceInAvailable!==true)issues.push("Source In image is unavailable");return issues;}
function modGeneralOrderIssues(){const issues=[];if(modState.foxOrderMode){if(!String(mod$("modFoxLicenseCompany")?.value||"").trim())issues.push("enter Company Name (License)");if(!String(mod$("modFoxInvoiceCompany")?.value||"").trim())issues.push("enter Company Name (Invoice)");}else{if(!String(mod$("modOrderSeries")?.value||"").trim())issues.push("enter Series");if(!String(mod$("modOrderEpisode")?.value||"").trim())issues.push("enter Episode Number");if(!String(mod$("modOrderLicensee")?.value||"").trim())issues.push("enter Licensee LLC");if(!String(mod$("modOrderDate")?.value||"").trim())issues.push("enter Date");}if(!modState.shots.length)issues.push("build the shot review");for(const shot of modState.shots){if(shot.skipped)continue;if(!shot.confirmed)issues.push(`confirm shot from tracker row ${shot.rowNumber}`);const shotIssues=modGeneralShotIssues(shot,false);if(shotIssues.length)issues.push(`${shotIssues[0]} on tracker row ${shot.rowNumber}`);}return issues;}
function modUpdateAeReviewControls(){const controls=mod$("modAeReviewControls"),previous=mod$("modAePrevShot"),count=mod$("modAeReviewCount"),validation=mod$("modAeValidation"),tapePage=mod$("modAeTapePage");if(!controls)return;modUpdateNextReviewControl();const active=modState.aeReviewMode&&(modIsAEMediaResources(modState.activeSource)||modState.generalOrderMode);controls.classList.toggle("hidden",!active);if(!active)return;const index=modState.aeReviewIndex,shot=modState.shots[index],confirmed=modState.shots.filter(s=>s.confirmed&&!s.skipped).length;if(previous)previous.disabled=index<=0;const skip=mod$("modSkipShot"),next=mod$("modNextShot");if(skip){skip.disabled=!shot;skip.textContent=shot?.skipped?"Restore Shot":"Skip Shot";}if(next)next.disabled=index>=modState.shots.length-1;count.textContent=`Shot ${Math.min(index+1,modState.shots.length)} of ${modState.shots.length} · ${confirmed} confirmed · ${modState.shots.filter(s=>s.skipped).length} skipped`;const button=shot?.confirmButton,edit=mod$("modAeEditTapeTitles");if(edit){edit.textContent=modState.generalOrderMode?"Order Details":"Edit Tape Titles";edit.classList.toggle("hidden",!modState.generalOrderMode&&!modIsAEMediaResources(modState.activeSource));}if(button){const issues=modState.generalOrderMode?modGeneralShotIssues(shot):modAeShotIssues(shot);button.disabled=issues.length>0||(shot.confirmed&&index===modState.shots.length-1);button.textContent=shot.confirmed?(index===modState.shots.length-1?"Last Shot Confirmed":"Continue to Next Shot"):(index===modState.shots.length-1?"Confirm Last Shot":"Confirm Shot & Continue");if(validation)validation.textContent=issues.length?`To confirm: ${issues.join(" · ")}`:"Ready to confirm.";}else if(validation)validation.textContent="";if(shot?.skipped){if(button){button.disabled=true;button.textContent="Shot Skipped";}if(validation)validation.textContent="Excluded from order. Restore Shot to include it.";}if(modState.shots.length&&modState.shots.every(s=>s.skipped)&&validation)validation.textContent="All shots skipped. Restore a shot to create an order.";if(tapePage&&!tapePage.classList.contains("hidden"))controls.classList.add("hidden");}
async function modShowAeShot(index){if(!modState.aeReviewMode||!modState.shots.length)return;const nextIndex=Math.max(0,Math.min(modState.shots.length-1,index)),previous=modState.shots[modState.aeReviewIndex];if(previous&&previous!==modState.shots[nextIndex]){previous.nearViewport=false;previous.keepFrames=false;modState.releaseShotFrames?.(previous);}modState.aeReviewIndex=nextIndex;modState.shots.forEach((shot,i)=>shot.card.classList.toggle("mod-ae-active",i===nextIndex));const current=modState.shots[nextIndex];current.card.append(mod$("modAeReviewControls"));current.nearViewport=true;current.keepFrames=true;mod$("modShots").classList.remove("hidden");mod$("modAeTapePage").classList.add("hidden");modUpdateAeReviewControls();mod$("modFrameStatus").textContent=`Preparing shot ${nextIndex+1} of ${modState.shots.length}…`;await modState.ensureShotFrames?.(current);modUpdateAeReviewControls();current.card.scrollIntoView({behavior:"smooth",block:"start"});}
async function modConfirmAeShot(shot){if(shot.skipped)return;const issues=modState.generalOrderMode?modGeneralShotIssues(shot):modAeShotIssues(shot);if(issues.length){mod$("modFrameStatus").textContent=`This shot needs attention before confirmation: ${issues.join("; ")}.`;return;}if(!shot.confirmed)modInvalidateAeOrderBlob();shot.confirmed=true;modUpdateAeOrderState();if(modState.aeReviewIndex<modState.shots.length-1)await modShowAeShot(modState.aeReviewIndex+1);else{mod$("modFrameStatus").textContent=modState.generalOrderMode?`Review reached the last shot. Preparing the Per Second order form…`:`Review reached the last shot. Preparing the A+E order form…`;modUpdateAeReviewControls();}}
function modLoadLocalFiles(){const cut=mod$("modCutFile").files[0];modState.cut=cut||null;modState.screeners=[...mod$("modScreenerFiles").files].filter(f=>f.type.startsWith("video/")||/\.(mov|mp4|mxf|m4v|avi|mpg|mpeg|mkv|webm|mts|m2ts)$/i.test(f.name));}
function modVideoLoadCore(video,file){
  const key=`${file.name}:${file.size}:${file.lastModified}`;
  if(video.dataset.fileKey===key&&video.readyState>=1)return Promise.resolve(video.duration);
  return new Promise((resolve,reject)=>{
    video.pause();
    if(video.dataset.objectUrl)URL.revokeObjectURL(video.dataset.objectUrl);
    video.removeAttribute("src");video.load();
    video.onloadedmetadata=()=>{video.dataset.fileKey=key;delete video.dataset.lastTargetTime;delete video.dataset.lastMediaTime;resolve(video.duration);};
    video.onerror=()=>reject(Error(`Could not read video “${file.name}” in this browser.`));
    video.dataset.objectUrl=URL.createObjectURL(file);video.src=video.dataset.objectUrl;
  });
}
function modVideoLoad(video,file){
  const role=video===mod$("modVideoCut")?"cut":"source",asset=modDiagFile(file,role),key=`${file?.name}:${file?.size}:${file?.lastModified}`,reused=video?.dataset.fileKey===key&&video.readyState>=1,started=performance.now();
  modDiagCurrent(`${reused?"Reusing":"Loading"} ${asset} in the browser…`);
  return modVideoLoadCore(video,file).then(duration=>{modDiagRecord("video-load",{asset,role,reused,durationMs:Math.round(performance.now()-started),durationSeconds:Number.isFinite(duration)?Number(duration.toFixed(2)):null,ok:true});return duration;},error=>{modDiagRecord("video-load",{asset,role,reused,durationMs:Math.round(performance.now()-started),ok:false});throw error;});
}
function modNextDecodedFrame(video,targetTime,fps){
  if(typeof video.requestVideoFrameCallback!=="function")return{promise:new Promise(resolve=>setTimeout(()=>resolve(video.currentTime),180)),cancel:()=>{}};
  let cancel=()=>{};
  const promise=new Promise((resolve,reject)=>{
    let done=false,callbackId=null,timer=null;
    const tolerance=Math.max(.10,2.5/(Number(fps)||24));
    const cleanup=()=>{clearTimeout(timer);if(callbackId!==null&&typeof video.cancelVideoFrameCallback==="function")video.cancelVideoFrameCallback(callbackId);};
    const finish=(error,mediaTime,cancelled=false)=>{if(done)return;done=true;cleanup();if(error){reject(error);return;}if(!cancelled&&Number.isFinite(mediaTime)){video.dataset.lastTargetTime=String(targetTime);video.dataset.lastMediaTime=String(mediaTime);}resolve(mediaTime);};
    cancel=()=>finish(null,NaN,true);
    timer=setTimeout(()=>finish(Error(`No new frame appeared at ${Number(targetTime).toFixed(2)}s; refusing to reuse the previous screenshot.`)),3000);
    const onFrame=(_now,metadata)=>{callbackId=null;const mediaTime=Number(metadata?.mediaTime);if(!Number.isFinite(mediaTime)||Math.abs(mediaTime-targetTime)<=tolerance){finish(null,mediaTime);return;}callbackId=video.requestVideoFrameCallback(onFrame);};
    callbackId=video.requestVideoFrameCallback(onFrame);
  });
  return{promise,cancel:()=>cancel()};
}
function modWaitForPaint(){return new Promise(resolve=>{if(typeof requestAnimationFrame!=="function"){setTimeout(resolve,40);return;}requestAnimationFrame(()=>requestAnimationFrame(resolve));});}
function modSeekedFrameIsReady(video,targetTime,fps){return !video.seeking&&video.readyState>=2&&Math.abs(video.currentTime-targetTime)<=Math.max(.10,1.5/(Number(fps)||24));}
async function modSeekCore(video,time,fps=24){
  const t=Number(time);
  if(!Number.isFinite(t)||t<0)throw Error("The requested frame is earlier than the cut timeline start. Check the start TC.");
  if(t>video.duration+.05)throw Error(`The requested frame (${t.toFixed(2)}s) is beyond this video’s duration (${video.duration.toFixed(2)}s). Check the cut timeline start TC.`);
  if(Math.abs(video.currentTime-t)>.002){
    const sourceVideo=video===mod$("modVideoSource"),profileKey=sourceVideo?video.dataset.fileKey:"";
    let profile=sourceVideo?(modState.sourceSeekProfiles.get(profileKey)||{seekCount:0,slowSeekCount:0,adaptive:false}):null;
    if(sourceVideo)modState.sourceSeekProfiles.set(profileKey,profile);
    const seekStarted=performance.now();let frameWaiter=null,framePromise=null;
    if(!sourceVideo||!profile.adaptive){frameWaiter=modNextDecodedFrame(video,t,fps);framePromise=frameWaiter.promise.then(value=>({value}),error=>({error}));}
    await new Promise((resolve,reject)=>{
      const timer=setTimeout(()=>{cleanup();reject(Error("Timed out while seeking to the requested timecode."));},10000);
      const cleanup=()=>{clearTimeout(timer);video.removeEventListener("seeked",done);video.removeEventListener("error",bad);};
      const done=()=>{cleanup();resolve();};const bad=()=>{cleanup();reject(Error("Could not seek to the requested timecode."));};
      video.addEventListener("seeked",done,{once:true});video.addEventListener("error",bad,{once:true});video.currentTime=t;
    });
    const seekMs=performance.now()-seekStarted;
    if(sourceVideo){profile.seekCount++;profile.lastSeekMs=seekMs;profile.maxSeekMs=Math.max(profile.maxSeekMs||0,seekMs);if(seekMs>=450)profile.slowSeekCount++;if(profile.slowSeekCount>=1)profile.adaptive=true;}
    if(sourceVideo&&profile.adaptive){
      await modWaitForPaint();
      if(modSeekedFrameIsReady(video,t,fps)){frameWaiter?.cancel();video.dataset.lastTargetTime=String(t);video.dataset.lastMediaTime=String(video.currentTime);return;}
    }
    if(framePromise){
      if(sourceVideo){
        const early=await Promise.race([framePromise,new Promise(resolve=>setTimeout(()=>resolve({delayed:true}),250))]);
        if(early.delayed){await modWaitForPaint();if(modSeekedFrameIsReady(video,t,fps)){profile.adaptive=true;profile.delayedFrameCallbacks=(profile.delayedFrameCallbacks||0)+1;frameWaiter?.cancel();video.dataset.lastTargetTime=String(t);video.dataset.lastMediaTime=String(video.currentTime);return;}}
        else if(early.error){const landed=modSeekedFrameIsReady(video,t,fps);if(video.seeking||video.readyState<2||!landed)throw early.error;}
      }
      const frameResult=await framePromise;
      if(frameResult.error){const landed=modSeekedFrameIsReady(video,t,fps);if(video.seeking||video.readyState<2||!landed)throw frameResult.error;}
      if(frameWaiter&&sourceVideo&&profile.adaptive)frameWaiter.cancel();
      video.dataset.lastTargetTime=String(t);video.dataset.lastMediaTime=String(video.currentTime);
    }else if(!modSeekedFrameIsReady(video,t,fps)){
      frameWaiter=modNextDecodedFrame(video,t,fps);framePromise=frameWaiter.promise.then(value=>({value}),error=>({error}));const frameResult=await framePromise;if(frameResult.error)throw frameResult.error;
    }else{video.dataset.lastTargetTime=String(t);video.dataset.lastMediaTime=String(video.currentTime);}
  }else{video.dataset.lastTargetTime=String(t);video.dataset.lastMediaTime=String(video.currentTime);}
}
async function modSeek(video,time,fps=24){
  const role=video===mod$("modVideoCut")?"cut":"source",asset=role==="cut"?"Reference cut":(modState.diagnostics?.activeSourceLabel||"Screener"),started=performance.now();
  modDiagCurrent(`Seeking ${asset} to ${Number(time).toFixed(2)} seconds…`);
  try{await modSeekCore(video,time,fps);modDiagRecord("seek",{asset,role,durationMs:Math.round(performance.now()-started),ok:true});}
  catch(error){modDiagRecord("seek",{asset,role,durationMs:Math.round(performance.now()-started),ok:false});throw error;}
}
function modTcSeconds(tc,fps=24){
  const p=String(tc||"").replaceAll(";",":").split(":").map(Number);
  if(p.length<3||p.some(Number.isNaN))throw Error(`Invalid timecode “${tc}”. Use HH:MM:SS:FF.`);
  return p.slice(0,3).reduce((n,x)=>n*60+x,0)+(p[3]||0)/fps;
}
async function modCaptureCore(video,file,tc,canvas,offset=0,ocrEngine=null,readOcr=false,deferOcr=false,secondsOverride=null){
  if(!file)return "";await modVideoLoad(video,file);
  let fps,seconds;
  if(video===mod$("modVideoCut")){
    if(!modState.mediaMetadata)throw Error("Reference cut metadata has not been detected.");
    fps=modState.mediaMetadata.fps;seconds=modCutSeconds(tc)+offset/fps;
  }else{
    let metadata=modState.screenerMetadata.get(modScreenerKey(file));
    if(!metadata)throw Error(`Could not read embedded start timecode and frame rate for screener ${file.name}.`);
    fps=metadata.fps;
    if(Number.isFinite(secondsOverride))seconds=secondsOverride;
    else{
      const tcFrames=modParseTcFrames(tc,fps),relativeSeconds=tcFrames/fps-offset/fps;
      if(!modLooksLikeTc(metadata.startTimecode)){
        if(relativeSeconds<0||relativeSeconds>video.duration+.05)throw Error(`This screener has no embedded start timecode, and Source TC ${tc} does not fit its ${video.duration.toFixed(2)}s duration as a clip-relative position.`);
        seconds=relativeSeconds;const clipRelativeTcs=[...new Set([...(metadata.clipRelativeTcs||[]),String(tc)])];metadata={...metadata,clipRelativeTcs};modState.screenerMetadata.set(modScreenerKey(file),metadata);
      }else{
      const startFrames=modParseTcFrames(metadata.startTimecode,fps);let frames=tcFrames-startFrames;seconds=frames/fps-offset;
      if(seconds<0||seconds>video.duration+.05){
        let relativeSeconds=NaN;try{relativeSeconds=tcFrames/fps-offset/fps;}catch{}
        // If the EDL TC predates the detected file start but its clip-relative position is valid,
        // the expensive first-frame OCR cannot make that absolute mapping a usable position.
        if(frames<0&&relativeSeconds>=0&&relativeSeconds<=video.duration+.05){
          seconds=relativeSeconds;const clipRelativeTcs=[...new Set([...(metadata.clipRelativeTcs||[]),String(tc)])];metadata={...metadata,clipRelativeTcs};modState.screenerMetadata.set(modScreenerKey(file),metadata);
        }else{
          try{const visualStart=await modGetVisualStartTc(video,file,fps);if(visualStart){const visualFrames=tcFrames-modParseTcFrames(visualStart,fps),visualSeconds=visualFrames/fps-offset;if(visualSeconds>=0&&visualSeconds<=video.duration+.05){metadata={...metadata,startTimecode:visualStart,source:metadata.source+" + first-frame BITC OCR"};modState.screenerMetadata.set(modScreenerKey(file),metadata);seconds=visualSeconds;}}}catch(e){console.warn("Could not align screener from first-frame BITC",e);}
          if((seconds<0||seconds>video.duration+.05)&&relativeSeconds>=0&&relativeSeconds<=video.duration+.05){seconds=relativeSeconds;const clipRelativeTcs=[...new Set([...(metadata.clipRelativeTcs||[]),String(tc)])];metadata={...metadata,clipRelativeTcs};modState.screenerMetadata.set(modScreenerKey(file),metadata);}
        }
      }
      if(seconds<0||seconds>video.duration+.05)throw Error(`Source TC ${tc} maps to ${seconds.toFixed(2)}s in a ${video.duration.toFixed(2)}s screener (detected start ${metadata.startTimecode}). Check the Source In/Out column mapping or the screener’s start timecode.`);
      }
    }
    if(seconds<0||seconds>video.duration+.05)throw Error(`Fallback frame at ${seconds.toFixed(2)}s is beyond this ${video.duration.toFixed(2)}s screener.`);
  }
  await modSeek(video,seconds,fps);
  const sourceWidth=video.videoWidth||640,sourceHeight=video.videoHeight||360;
  const scale=Math.min(1,960/sourceWidth),previewWidth=Math.max(1,Math.round(sourceWidth*scale)),previewHeight=Math.max(1,Math.round(sourceHeight*scale));
  let ocr="",full=null,ocrPromise=null;
  try{
    const target=canvas.getContext("2d");canvas.width=previewWidth;canvas.height=previewHeight;
    if(readOcr){
      full=document.createElement("canvas");full.width=sourceWidth;full.height=sourceHeight;full.getContext("2d").drawImage(video,0,0,sourceWidth,sourceHeight);
      target.drawImage(full,0,0,previewWidth,previewHeight);
      if(deferOcr)ocrPromise=Promise.resolve(ocrEngine).then(engine=>modReadBurntInTc(engine,full)).finally(()=>{if(full){full.width=1;full.height=1;}});
      else ocr=await modReadBurntInTc(ocrEngine,full);
    }else target.drawImage(video,0,0,previewWidth,previewHeight);
    canvas.dataset.captured="true";canvas.hidden=false;delete canvas.dataset.error;
    const placeholder=canvas.parentElement?.querySelector(".mod-frame-placeholder");if(placeholder)placeholder.hidden=true;
  }finally{if(full&&!ocrPromise){full.width=1;full.height=1;}}
  return deferOcr&&ocrPromise?{ocrPromise}:ocr;
}
async function modCapture(video,file,tc,canvas,offset=0,ocrEngine=null,readOcr=false,deferOcr=false,secondsOverride=null){
  const role=video===mod$("modVideoCut")?"cut":"source",asset=modDiagFile(file,role),started=performance.now();
  if(modState.diagnostics&&role==="source")modState.diagnostics.activeSourceLabel=asset;
  modDiagCurrent(`Preparing ${role==="cut"?"show":"source"} frame from ${asset}…`);
  try{const result=await modCaptureCore(video,file,tc,canvas,offset,ocrEngine,readOcr,deferOcr,secondsOverride);modDiagRecord("frame-capture",{asset,role,durationMs:Math.round(performance.now()-started),width:canvas?.width||0,height:canvas?.height||0,ok:true});modDiagCurrent(`Captured ${role==="cut"?"show":"source"} frame from ${asset}.`);return result;}
  catch(error){modDiagRecord("frame-capture",{asset,role,durationMs:Math.round(performance.now()-started),ok:false});modDiagCurrent(`Frame capture failed for ${asset}; see the shot warning and timing report.`);throw error;}
}
function modCutSeconds(tc){
  const metadata=modState.mediaMetadata;
  if(!metadata)throw Error("Reference cut metadata has not been detected.");
  const frames=modParseTcFrames(tc,metadata.fps)-modParseTcFrames(metadata.startTimecode,metadata.fps);
  if(frames<0)throw Error(`EDL time ${tc} is before the reference file start ${metadata.startTimecode}.`);
  return frames/metadata.fps;
}
function modSourceOutFallbackSeconds(shot,video){
  const file=shot?.screener,metadata=file?modState.screenerMetadata.get(modScreenerKey(file)):null;
  if(!metadata||!Number.isFinite(metadata.fps)||metadata.fps<=0)throw Error("Screener frame rate is unavailable for the duration fallback.");
  const fps=metadata.fps,inFrames=modParseTcFrames(shot.srcIn,fps);
  const relative=!modLooksLikeTc(metadata.startTimecode)||(Array.isArray(metadata.clipRelativeTcs)&&metadata.clipRelativeTcs.includes(String(shot.srcIn)));
  const startFrames=relative?0:modParseTcFrames(metadata.startTimecode,fps);
  const sourceInSeconds=(inFrames-startFrames)/fps;
  const duration=modDurationSeconds(shot.sourceDuration,fps);
  if(!(duration>0))throw Error("EDL Source Duration is missing or invalid; cannot calculate the fallback frame.");
  const durationFrames=Math.max(1,Math.round(duration*fps));
  const target=sourceInSeconds+(durationFrames-1)/fps;
  if(!Number.isFinite(target)||target<0||target>video.duration+.05)throw Error(`Source In + EDL duration lands at ${Number(target).toFixed(2)}s, outside the ${video.duration.toFixed(2)}s screener.`);
  return target;
}
async function modVisualStartTc(video,file,fps){
  await modVideoLoad(video,file);
  if(video.readyState<2)await new Promise((resolve,reject)=>{const timer=setTimeout(()=>{video.removeEventListener("loadeddata",ok);reject(Error("Timed out decoding the first video frame for timecode alignment."));},10000);const ok=()=>{clearTimeout(timer);resolve();};video.addEventListener("loadeddata",ok,{once:true});});
  await modSeek(video,0,fps);
  const canvas=document.createElement("canvas");canvas.width=video.videoWidth||640;canvas.height=video.videoHeight||360;canvas.getContext("2d").drawImage(video,0,0,canvas.width,canvas.height);
  let paddle=null;try{paddle=await modEnsurePaddle();}catch(e){console.warn("PaddleOCR unavailable for start-timecode alignment",e);}
  const tc=await modReadBurntInTc(paddle,canvas);
  return modLooksLikeTc(tc)?tc:"";
}
async function modGetVisualStartTc(video,file,fps){
  const key=modScreenerKey(file);let pending=modState.visualStartTcCache.get(key);
  if(!pending){pending=modVisualStartTc(video,file,fps).catch(error=>{console.warn("Could not read first-frame BITC for screener",error);return "";});modState.visualStartTcCache.set(key,pending);}
  return pending;
}
async function modAlignReferenceCutStart(){
  const meta=modState.mediaMetadata;if(!meta||meta.visualStartChecked||!/^00:00:00[:;]00$/.test(meta.startTimecode))return;
  meta.visualStartChecked=true;mod$("modFrameStatus").textContent="Reference cut metadata starts at zero; checking its first visible frame for the show timecode…";
  try{const tc=await modVisualStartTc(mod$("modVideoCut"),modState.cut,meta.fps);if(tc&&!/^00:00:00[:;]00$/.test(tc)){meta.startTimecode=tc;meta.source+=" + first-frame BITC OCR";mod$("modTimelineStart").value=tc;mod$("modMetadataStatus").textContent=`Metadata timecode was reset to zero. Read first-frame BITC ${tc}; cut frames will use this show-timecode start.`;}}catch(e){console.warn("Could not align reference cut from first-frame BITC",e);}
}
function modWaitForMedia(video,eventName,timeoutMs=15000){
  return new Promise((resolve,reject)=>{
    if(eventName==="loadedmetadata"&&video.readyState>=1)return resolve();
    let timer;
    const cleanup=()=>{clearTimeout(timer);video.removeEventListener(eventName,ok);video.removeEventListener("error",bad);};
    const ok=()=>{cleanup();resolve();};
    const bad=()=>{cleanup();reject(Error(`The browser could not load this cut (${video.error?.message||"unsupported or unreadable video format"}).`));};
    timer=setTimeout(()=>{cleanup();reject(Error("Timed out while preparing the cut player."));},timeoutMs);
    video.addEventListener(eventName,ok,{once:true});video.addEventListener("error",bad,{once:true});
  });
}
function modAttachCutRange(video,row,status){
  video.dataset.rangeStart=String(modCutSeconds(row.timeIn));
  video.dataset.rangeEnd=String(modCutSeconds(row.timeOut));
  video.dataset.rangeFps=String(modState.mediaMetadata.fps);
  video.tabIndex=0;
  if(Number(video.dataset.rangeEnd)<=Number(video.dataset.rangeStart))throw Error(`Cut OUT ${row.timeOut} must be later than IN ${row.timeIn}.`);
  video.addEventListener("timeupdate",()=>{
    const start=Number(video.dataset.rangeStart),end=Number(video.dataset.rangeEnd),epsilon=1/(Number(video.dataset.rangeFps)||24);
    if(video.currentTime<start-epsilon){video.pause();video.currentTime=start;}
    else if(video.currentTime>=end){video.pause();video.currentTime=end;status.textContent=`Reached Cut OUT ${row.timeOut}. Use “Play cut range” to replay.`;}
  });
  video.addEventListener("play",()=>{
    const start=Number(video.dataset.rangeStart),end=Number(video.dataset.rangeEnd);
    if(video.currentTime>=end){video.currentTime=start;status.textContent=`Playing ${row.timeIn} to ${row.timeOut} with picture and audio.`;}
  });
}
async function modPlayCutRange(video,row,status,button,placeholder){
  try{
    status.className="mod-player-status";if(button){button.disabled=true;button.textContent="Loading reference cut section…";}
    if(!modState.cut||!modState.cutObjectUrl)throw Error("Choose the reference cut first.");
    const start=modCutSeconds(row.timeIn),end=modCutSeconds(row.timeOut),fps=modState.mediaMetadata.fps;
    if(end<=start)throw Error(`Cut OUT ${row.timeOut} must be later than IN ${row.timeIn}.`);
    if(modState.activeRangeVideo&&modState.activeRangeVideo!==video){modState.activeRangeVideo.pause();modState.activeRangeVideo.removeAttribute("src");delete modState.activeRangeVideo.dataset.cutUrl;modState.activeRangeVideo.load();}
    modState.activeRangeVideo=video;
    if(video.dataset.cutUrl!==modState.cutObjectUrl){
      video.pause();video.src=modState.cutObjectUrl;video.dataset.cutUrl=modState.cutObjectUrl;video.load();
      status.textContent="Opening the local reference cut…";await modWaitForMedia(video,"loadedmetadata");
    }
    if(end>video.duration+.05)throw Error(`Cut OUT ${row.timeOut} is beyond the reference cut duration (${video.duration.toFixed(2)} seconds). Check the detected start timecode.`);
    video.muted=false;video.volume=1;
    if(Math.abs(video.currentTime-start)>.002){const seeked=modWaitForMedia(video,"seeked");video.currentTime=start;await seeked;}
    video.hidden=false;if(placeholder)placeholder.hidden=true;video.focus({preventScroll:true});
    if(button){button.disabled=false;button.textContent="Play Reference Cut Section";}
    status.textContent=`Starting ${row.timeIn} to ${row.timeOut} with picture and audio…`;
    try{await video.play();status.textContent=`Playing ${row.timeIn} to ${row.timeOut} with picture and audio.`;}
    catch(e){status.textContent=`Ready at ${row.timeIn}. Press Play on the video controls to start picture and audio.`;}
  }catch(e){status.textContent=modErr(e);status.className="mod-player-status error";if(button){button.disabled=false;button.textContent="Play Reference Cut Section";}}
}
function modStepCutFrame(event){
  if(event.key!=="ArrowLeft"&&event.key!=="ArrowRight")return;
  const video=modState.activeRangeVideo,wrap=video?.closest(".mod-cut-player-wrap");
  if(!video||video.hidden||!wrap||(!wrap.contains(document.activeElement)&&!wrap.contains(event.target)))return;
  if(event.target?.matches?.("input,textarea,select,[contenteditable='true']"))return;
  const fps=Number(video.dataset.rangeFps),start=Number(video.dataset.rangeStart),end=Number(video.dataset.rangeEnd);
  if(!Number.isFinite(fps)||fps<=0||!Number.isFinite(start)||!Number.isFinite(end))return;
  event.preventDefault();event.stopPropagation();
  video.pause();
  const frame=1/fps,max=Math.max(start,end-frame),delta=event.key==="ArrowRight"?frame:-frame;
  video.currentTime=Math.max(start,Math.min(max,video.currentTime+delta));
  const status=wrap.querySelector("[data-player-status]");
  if(status)status.textContent=`Paused · stepped one frame ${delta>0?"forward":"back"}. Use the arrow keys again to continue frame by frame.`;
}
function modSetFramePlaceholder(canvas,message){canvas.width=1;canvas.height=1;canvas.hidden=true;delete canvas.dataset.captured;const placeholder=canvas.parentElement?.querySelector(".mod-frame-placeholder");if(placeholder){placeholder.textContent=message;placeholder.hidden=false;}}
function modMarkFrameUnavailable(canvas,label){const ctx=canvas.getContext("2d");canvas.width=640;canvas.height=360;ctx.fillStyle="#151b2a";ctx.fillRect(0,0,canvas.width,canvas.height);ctx.fillStyle="#d5d9e3";ctx.font="600 20px Arial, sans-serif";ctx.textAlign="center";ctx.textBaseline="middle";ctx.fillText(label,canvas.width/2,canvas.height/2,canvas.width-40);canvas.hidden=false;canvas.dataset.captured="";canvas.dataset.error="true";const placeholder=canvas.parentElement?.querySelector(".mod-frame-placeholder");if(placeholder)placeholder.hidden=true;}
function modOpenFrame(canvas){
  try{const w=window.open();if(w){w.document.write(`<title>Frame review</title><img src="${canvas.toDataURL("image/png")}" style="max-width:100%;height:auto;background:#111">`);w.document.close();}}catch(e){console.warn("Could not open full-size frame",e);}
}
function modEsc(s){return String(s??"").replace(/[&<>"']/g,c=>({"&":"&amp;","<":"&lt;",">":"&gt;",'"':"&quot;","'":"&#39;"}[c]));}
async function modEnsurePaddle(){if(!mod$("modRunOcr").checked)return null;if(modState.paddleOcr)return modState.paddleOcr;if(!modState.paddleLoadPromise)modState.paddleLoadPromise=(async()=>{const {PaddleOCR}=await import("https://esm.sh/@paddleocr/paddleocr-js");modState.paddleOcr=await PaddleOCR.create({lang:"en",ocrVersion:"PP-OCRv5",ortOptions:{backend:"wasm",wasmPaths:"https://cdn.jsdelivr.net/npm/onnxruntime-web/dist/"}});return modState.paddleOcr;})().catch(e=>{modState.paddleLoadPromise=null;throw e;});return modState.paddleLoadPromise;}
async function modEnsureTesseract(){if(!window.Tesseract)return null;if(modState.worker)return modState.worker;modState.worker=await Tesseract.createWorker("eng",1,{logger:()=>{}});await modState.worker.setParameters({tessedit_char_whitelist:"0123456789:;.",tessedit_pageseg_mode:"7",preserve_interword_spaces:"1"});return modState.worker;}
function modOcrCrop(source,region,mode="raw"){const x=Math.round(source.width*region.x),y=Math.round(source.height*region.y),w=Math.round(source.width*region.w),h=Math.round(source.height*region.h),scale=4,crop=document.createElement("canvas");crop.width=w*scale;crop.height=h*scale;const ctx=crop.getContext("2d",{willReadFrequently:true});ctx.imageSmoothingEnabled=true;ctx.imageSmoothingQuality="high";ctx.drawImage(source,x,y,w,h,0,0,crop.width,crop.height);if(mode!=="raw"){const pixels=ctx.getImageData(0,0,crop.width,crop.height);for(let i=0;i<pixels.data.length;i+=4){const gray=.299*pixels.data[i]+.587*pixels.data[i+1]+.114*pixels.data[i+2],white=gray>145,v=mode==="invert"?(white?0:255):(white?255:0);pixels.data[i]=pixels.data[i+1]=pixels.data[i+2]=v;pixels.data[i+3]=255;}ctx.putImageData(pixels,0,0);}return crop;}
async function modReadBurntInTcCore(paddle,canvas){const regions=[{x:.28,y:0,w:.68,h:.14},{x:.08,y:.02,w:.84,h:.20},{x:.08,y:.68,w:.84,h:.27}];if(paddle){for(const region of regions)for(const mode of ["raw","threshold"]){try{const [result]=await paddle.predict(modOcrCrop(canvas,region,mode));const tc=modCleanOcr((result?.items||[]).map(x=>x.text||"").join(" "));if(tc)return tc;}catch(e){console.warn("PaddleOCR crop failed",e);}}}try{const worker=await modEnsureTesseract();if(worker)for(const region of regions)for(const mode of ["threshold","invert","raw"]){const result=await worker.recognize(modOcrCrop(canvas,region,mode));const tc=modCleanOcr(result.data.text);if(tc)return tc;}}catch(e){console.warn("Tesseract OCR failed",e);}return "";}
async function modReadBurntInTc(paddle,canvas){
  const started=performance.now();modDiagCurrent("Reading a frame with OCR…");
  try{const result=await modReadBurntInTcCore(paddle,canvas);modDiagRecord("ocr",{durationMs:Math.round(performance.now()-started),ok:true,recognized:!!result});return result;}
  catch(error){modDiagRecord("ocr",{durationMs:Math.round(performance.now()-started),ok:false});throw error;}
}
async function modBuildFrames(){
  const requiredIds=["modSecondCard","modShots","modAeReviewControls","modAeOrderSetup","modPerSecondOrderSetup","modAeTapePage","modExportAeOrder","modAeOrderStatus","modExportPerSecondOrder","modPerSecondOrderStatus","modFrameStatus","modProgressBar","modRunOcr","modDiagPanel","modDiagCurrent","modDiagRecent","modDownloadDiagnostics"];const missingIds=requiredIds.filter(id=>!mod$(id));if(missingIds.length)throw Error(`Page files are out of sync. Replace both master-order-delivery.html and master-order-delivery.js (missing: ${missingIds.join(", ")}).`);
  if(modState.exportingAe||modState.exportingPerSecond)return;
  modLoadLocalFiles();
  if(modState.metadataPromise)await modState.metadataPromise;
  if(modState.screenerMetadataPromise)await modState.screenerMetadataPromise;
  if(!modState.cut)return alert("Choose the reference cut first.");
  if(!modState.mediaMetadata)return alert("Wait for the reference cut's start timecode and frame rate to be detected before building the shot review.");
  if(!modState.screeners.length)return alert("Choose the raw screener folder.");
  modDiagReset();
  const isAeVendor=modIsAEMediaResources(modState.activeSource),isFoxVendor=modState.foxOrderMode,isGenericVendor=modState.generalOrderMode&&!isAeVendor&&!isFoxVendor,isClickReview=isAeVendor||isGenericVendor||isFoxVendor;modInvalidateAeOrderBlob();modState.aeOrderPrepareError="";modState.generalOrderPrepareError="";mod$("modAeOrderActionHome").append(mod$("modExportAeOrder"),mod$("modAeOrderStatus"));mod$("modPerSecondOrderActionHome").append(mod$("modExportPerSecondOrder"),mod$("modPerSecondOrderStatus"));mod$("modSecondCard").append(mod$("modAeReviewControls"));mod$("modSecondCard").classList.toggle("mod-ae-review-layout",isClickReview);mod$("modExportAeOrder").classList.add("hidden");mod$("modAeOrderStatus").classList.add("hidden");mod$("modExportPerSecondOrder").classList.add("hidden");mod$("modPerSecondOrderStatus").classList.add("hidden");mod$("modAeOrderSetup").classList.toggle("hidden",!isAeVendor);mod$("modPerSecondOrderSetup").classList.add("hidden");mod$("modWriteSecond").classList.add("hidden");mod$("modAeTapePage").classList.add("hidden");mod$("modAeReviewControls").classList.add("hidden");if(isAeVendor&&!String(mod$("modAeProject").value||"").trim())mod$("modAeProject").value=modState.title||"";mod$("modSecondCard").classList.toggle("mod-ae-review-running",isClickReview);
  await modAlignReferenceCutStart();
  const fps=modState.mediaMetadata.fps;
  const rows=[...modVendorRows()].sort((a,b)=>{
    let ai,bi;try{ai=modParseTcFrames(a.timeIn,fps);}catch{ai=Number.POSITIVE_INFINITY;}
    try{bi=modParseTcFrames(b.timeIn,fps);}catch{bi=Number.POSITIVE_INFINITY;}
    if(ai!==bi)return ai-bi;
    let ao,bo;try{ao=modParseTcFrames(a.timeOut,fps);}catch{ao=Number.POSITIVE_INFINITY;}
    try{bo=modParseTcFrames(b.timeOut,fps);}catch{bo=Number.POSITIVE_INFINITY;}
    return ao-bo||(a.rowNumber||0)-(b.rowNumber||0);
  });
  if(!rows.length)return;
  const badCutRows=rows.filter(r=>!modLooksLikeTc(r.timeIn)||!modLooksLikeTc(r.timeOut));
  if(badCutRows.length){const examples=badCutRows.slice(0,3).map(r=>`row ${r.rowNumber}: In “${r.timeIn||"blank"}”, Out “${r.timeOut||"blank"}”`).join("; ");mod$("modFrameStatus").textContent=`Shot review stopped before capture: ${badCutRows.length} row(s) do not have valid Cut/Timeline In and Out timecodes (${examples}). Check the timecode column samples above.`;return;}
  modState.frameObserver?.disconnect();modState.frameCleanupObserver?.disconnect();
  const container=mod$("modShots");container.replaceChildren();container.classList.remove("hidden");container.classList.toggle("mod-ae-click-review",isClickReview);modState.shots=[];modState.aeReviewMode=false;modState.aeReviewIndex=0;if(isGenericVendor||isFoxVendor)modState.generalReviewStarted=true;mod$("modWriteSecond").disabled=true;mod$("modProgressBar").style.width="0%";
  mod$("modFrameStatus").textContent=isAeVendor?`Preparing ${rows.length} A+E shots in show order.`:isGenericVendor||isFoxVendor?`Preparing ${rows.length} shots for one-by-one review.`:`Building ${rows.length} shot cards in show order.`;
  const fragment=document.createDocumentFragment();
  const shots=rows.map((row,index)=>{
    const arc=modExtractArc(row),file=modFindScreener(arc),detectedTape=isAeVendor?modExtractAeTapeNumber(file?.name||row.filename):"",card=document.createElement("article");card.className="mod-shot";
    const shot={...row,arc,arcFileName:row.arc,screener:file,ocrIn:"",ocrOut:"",mediaKind:isGenericVendor?modInferMediaKind(row):"",orderDescription:String(row.description||""),aeTapeNumber:detectedTape,aeProgramTitle:detectedTape?(modState.aeTapeTitles.get(detectedTape)||""):"",aeDescription:"",confirmed:false,sourceInAvailable:null,card,processing:false,queued:false,keepFrames:false,framesReady:false,processedOnce:false,ocrDone:!mod$("modRunOcr").checked,nearViewport:false,cleanupNear:false};
    const badge=file?`<span class="mod-badge" title="Matched by ARC only: ${modEsc(file.webkitRelativePath||file.name)}">ARC matched</span>`:`<span class="mod-badge">Screener not matched</span>`;
    card.innerHTML=`<div class="mod-shot-head"><div class="mod-shot-id" title="${modEsc(row.filename||"")}"><strong class="mod-shot-title">Shot ${index+1}</strong><span class="mod-shot-arc">${modEsc(arc||"ARC not found")}</span></div><div class="mod-toolbar mod-shot-badges"><span class="mod-badge">${modEsc(row.vendor)}</span>${badge}</div></div><div class="mod-frame-grid">${[["Cut In · 3 frames in",row.timeIn],["Cut Out · 3 frames in",row.timeOut],["Screener Source In",row.srcIn],["Screener Source Out",row.srcOut]].map((x,i)=>`<div class="mod-frame"><canvas data-frame="${i}" hidden></canvas><div class="mod-frame-placeholder">Waiting for this shot to enter view</div><label>${x[0]} · ${modEsc(x[1])}</label></div>`).join("")}</div><div class="mod-shot-fields ${isAeVendor?"mod-ae-fields":""}"><div class="field"><label>Burnt-In TC In suggestion</label><input data-ocr="in" placeholder="OCR suggestion or enter manually"></div><div class="field"><label>Burnt-In TC Out suggestion</label><input data-ocr="out" placeholder="OCR suggestion or enter manually"></div>${isAeVendor?`<div class="field"><label>A+E Tape #</label><input data-ae="tape" value="${modEsc(shot.aeTapeNumber)}" placeholder="Enter A+E tape number"></div><div class="field"><label>Program/Tape Title</label><input data-ae="program" value="${modEsc(shot.aeProgramTitle)}" placeholder="Enter program or tape title"></div><div class="field"><label>Clip/Shot Description</label><input data-ae="description" placeholder="Enter clip or shot description"></div><div class="field"><label>Source Duration (EDL · exact)</label><input data-ae="duration" value="${modEsc(row.sourceDuration||"")}" readonly></div>`:""}${isFoxVendor?`<div class="field"><label>Shot Description</label><input data-fox="description" list="modFoxDescriptionOptions" value="${modEsc(shot.orderDescription)}" placeholder="Choose or enter a shot description"></div>`:""}${isGenericVendor?`<div class="field"><label>Description</label><input data-general="description" value="${modEsc(shot.orderDescription)}" placeholder="Enter description"></div><div class="field"><label>Source Duration (EDL · exact)</label><input data-general="duration" value="${modEsc(row.sourceDuration||"")}" readonly></div><div class="field"><label>Audio / Video</label><select data-general="media-kind" aria-label="Audio or video"><option value="">Select type</option><option value="Audio">Audio</option><option value="Video">Video</option><option value="Audio/Video">Audio/Video</option><option value="Still">Still</option></select></div>`:""}</div><div class="mod-note mod-help">Cut: ${modEsc(row.timeIn)} – ${modEsc(row.timeOut)} · Source: ${modEsc(row.srcIn)} – ${modEsc(row.srcOut)} · Review is ordered by show Cut In, then Cut Out. Click a frame to enlarge.</div>`;
    shot.canvases=[...card.querySelectorAll("canvas")];shot.inputIn=card.querySelector('[data-ocr="in"]');shot.inputOut=card.querySelector('[data-ocr="out"]');
    shot.inputIn.addEventListener("input",()=>{shot.ocrIn=shot.inputIn.value;if(shot.confirmed){if(modState.generalOrderMode)modInvalidatePerSecondOrderBlob();else modInvalidateAeOrderBlob();}shot.confirmed=false;modUpdateAeOrderState();});shot.inputOut.addEventListener("input",()=>{shot.ocrOut=shot.inputOut.value;if(shot.confirmed){if(modState.generalOrderMode)modInvalidatePerSecondOrderBlob();else modInvalidateAeOrderBlob();}shot.confirmed=false;modUpdateAeOrderState();});
    if(isFoxVendor){shot.inputDescription=card.querySelector('[data-fox="description"]');shot.inputDescription.addEventListener("input",()=>{shot.orderDescription=shot.inputDescription.value;shot.confirmed=false;modInvalidatePerSecondOrderBlob();modUpdatePerSecondOrderState();});}if(isGenericVendor){shot.inputDescription=card.querySelector('[data-general="description"]');shot.inputDescription.addEventListener("input",()=>{shot.orderDescription=shot.inputDescription.value;shot.confirmed=false;modInvalidateAeOrderBlob();modUpdateAeOrderState();});shot.inputMediaKind=card.querySelector('[data-general="media-kind"]');shot.inputMediaKind.value=shot.mediaKind;shot.inputMediaKind.addEventListener("change",()=>{shot.mediaKind=shot.inputMediaKind.value;shot.confirmed=false;modInvalidateAeOrderBlob();modUpdateAeOrderState();});}if(isAeVendor){shot.inputTape=card.querySelector('[data-ae="tape"]');shot.inputProgram=card.querySelector('[data-ae="program"]');shot.inputDescription=card.querySelector('[data-ae="description"]');shot.inputDuration=card.querySelector('[data-ae="duration"]');shot.inputTape.addEventListener("input",()=>{shot.aeTapeNumber=shot.inputTape.value;const mappedTitle=modState.aeTapeTitles.get(String(shot.aeTapeNumber||"").trim())||"";shot.aeProgramTitle=mappedTitle;shot.inputProgram.value=mappedTitle;shot.confirmed=false;modInvalidateAeOrderBlob();modUpdateAeOrderState();});shot.inputProgram.addEventListener("input",()=>{shot.aeProgramTitle=shot.inputProgram.value;shot.confirmed=false;modInvalidateAeOrderBlob();modUpdateAeOrderState();});shot.inputDescription.addEventListener("input",()=>{shot.aeDescription=shot.inputDescription.value;shot.confirmed=false;modInvalidateAeOrderBlob();modUpdateAeOrderState();});}
    if(isClickReview){const actions=document.createElement("div");actions.className="mod-actions mod-ae-shot-actions";shot.confirmButton=document.createElement("button");shot.confirmButton.type="button";shot.confirmButton.className="button primary";shot.confirmButton.addEventListener("click",()=>modConfirmAeShot(shot));actions.append(shot.confirmButton);card.append(actions);}
    shot.canvases.forEach(c=>c.addEventListener("click",()=>modOpenFrame(c)));fragment.append(card);return shot;
  });
  container.replaceChildren(fragment);modState.shots=shots;if(isFoxVendor){let list=mod$("modFoxDescriptionOptions");if(list)list.replaceChildren();else{list=document.createElement("datalist");list.id="modFoxDescriptionOptions";document.body.append(list);}const values=[...new Set(modState.sourceRows.map(r=>String(r.description||"").trim()).filter(Boolean))];for(const value of values){const option=document.createElement("option");option.value=value;list.append(option);}}if(isAeVendor&&shots.length){const actions=shots[shots.length-1].confirmButton.parentElement;actions.append(mod$("modExportAeOrder"),mod$("modAeOrderStatus"));}else if((isGenericVendor||isFoxVendor)&&shots.length){const actions=shots[shots.length-1].confirmButton.parentElement;actions.append(mod$("modExportPerSecondOrder"),mod$("modPerSecondOrderStatus"));}mod$("modBuildFrames").disabled=true;
  let completed=shots.filter(s=>s.processedOnce).length,running=false;const queue=[];let worker=null,ocrMode=mod$("modRunOcr").checked?"PaddleOCR":"off";
  const update=()=>{mod$("modProgressBar").style.width=Math.round(completed/shots.length*100)+"%";if(isClickReview){mod$("modFrameStatus").textContent=`Frames ready: ${completed} of ${shots.length}. Review one shot at a time. OCR: ${ocrMode}.`;if(completed===shots.length){mod$("modBuildFrames").disabled=false;mod$("modFrameStatus").textContent=`All ${shots.length} shots are ready for one-by-one review.`;}}else{mod$("modFrameStatus").textContent=`Frames ready: ${completed} of ${shots.length}. Previews load near the viewport and release offscreen. OCR: ${ocrMode}.`;if(completed===shots.length){mod$("modWriteSecond").disabled=false;mod$("modBuildFrames").disabled=false;mod$("modFrameStatus").textContent=`All ${shots.length} shots are ready in show order.`;}}};
  const captureShot=async shot=>{
    const shotStarted=performance.now();if(modState.diagnostics)modState.diagnostics.shotNumber++;const shotNumber=modState.diagnostics?.shotNumber||0;
    shot.sourceOutFallback=false;if(shot.sourceOutFallbackNode){shot.sourceOutFallbackNode.remove();shot.sourceOutFallbackNode=null;}
    shot.processing=true;shot.canvases.forEach(c=>{const ph=c.parentElement?.querySelector(".mod-frame-placeholder");if(ph&&!c.dataset.captured)ph.textContent="Loading frame…";});
    const errors=[],wantsOcr=mod$("modRunOcr").checked&&shot.screener&&!shot.ocrDone,pendingOcr=[];
    let workerPromise=Promise.resolve(worker);
    if(wantsOcr&&!worker){mod$("modFrameStatus").textContent="Loading OCR while screenshots are captured…";const ocrLoadStarted=performance.now();modDiagCurrent("Loading the OCR model in the background…");workerPromise=modEnsurePaddle().then(engine=>{worker=engine;modDiagRecord("ocr-engine-load",{durationMs:Math.round(performance.now()-ocrLoadStarted),ok:true});return engine;}).catch(e=>{ocrMode="Tesseract fallback";modDiagRecord("ocr-engine-load",{durationMs:Math.round(performance.now()-ocrLoadStarted),ok:false});console.warn("PaddleOCR could not start; using Tesseract",e);return null;});}
    const cutRequests=[[shot.timeIn,shot.canvases[0],3,"Cut In"],[shot.timeOut,shot.canvases[1],-3,"Cut Out"]];
    for(const [tc,canvas,frames,label] of cutRequests){try{await modCapture(mod$("modVideoCut"),modState.cut,tc,canvas,frames);}catch(e){errors.push(`${label}: ${modErr(e)}`);modMarkFrameUnavailable(canvas,`${label} frame unavailable`);}}
    if(shot.screener){
      const sourceFps=modState.screenerMetadata.get(modScreenerKey(shot.screener))?.fps||fps,zeroSourceIn=modIsZeroSourceTc(shot.srcIn,sourceFps);
      const sourceRequests=[[zeroSourceIn?modFirstFrameAfterZero(shot.srcIn,sourceFps):shot.srcIn,shot.canvases[2],"in","Source In"],[shot.srcOut,shot.canvases[3],"out","Source Out"]];
      for(const [tc,canvas,which,label] of sourceRequests){
        if(!modLooksLikeTc(tc)){errors.push(`${label}: “${tc||"blank"}” is not a timecode; check the tracker column sample.`);modMarkFrameUnavailable(canvas,`${label} timecode unavailable`);if(which==="in")shot.sourceInAvailable=false;continue;}
        let result;
        try{result=await modCapture(mod$("modVideoSource"),shot.screener,tc,canvas,0,workerPromise,wantsOcr,true);}
        catch(e){
          if(which==="out"&&modLooksLikeTc(shot.srcIn)&&modDurationSeconds(shot.sourceDuration,modState.screenerMetadata.get(modScreenerKey(shot.screener))?.fps||fps)>0){
            try{const fallbackSeconds=modSourceOutFallbackSeconds(shot,mod$("modVideoSource"));result=await modCapture(mod$("modVideoSource"),shot.screener,tc,canvas,0,workerPromise,wantsOcr,true,fallbackSeconds);shot.sourceOutFallback=true;}
            catch(fallbackError){errors.push(`${label}: direct timecode seek failed (${modErr(e)}); Source In + EDL duration fallback failed (${modErr(fallbackError)}).`);modMarkFrameUnavailable(canvas,`${label} frame unavailable`);continue;}
          }else{errors.push(`${label}: ${modErr(e)}`);modMarkFrameUnavailable(canvas,`${label} frame unavailable`);if(which==="in")shot.sourceInAvailable=false;continue;}
        }
        if(which==="in")shot.sourceInAvailable=true;
        if(wantsOcr&&result?.ocrPromise){pendingOcr.push(result.ocrPromise.then(ocr=>{const input=which==="in"?shot.inputIn:shot.inputOut;if(ocr&&!input.value.trim()){if(which==="in")shot.ocrIn=ocr;else shot.ocrOut=ocr;input.value=ocr;modUpdateAeOrderState();}return ocr;}).catch(e=>{console.warn(`OCR suggestion failed for ${label}`,e);return "";}));}
      }
      if(shot.sourceOutFallback){if(!shot.sourceOutFallbackNode){shot.sourceOutFallbackNode=document.createElement("p");shot.sourceOutFallbackNode.className="mod-note mod-help";const head=shot.card.querySelector(".mod-shot-head");if(head)head.after(shot.sourceOutFallbackNode);else shot.card.prepend(shot.sourceOutFallbackNode);}shot.sourceOutFallbackNode.textContent="Source Out fallback used: captured the last frame at Source In + EDL Source Duration because the direct Source Out seek failed. Verify this frame visually.";}
      const sourceSeekProfile=modState.sourceSeekProfiles.get(mod$("modVideoSource").dataset.fileKey);if(sourceSeekProfile?.adaptive){if(!shot.adaptiveSeekNode){shot.adaptiveSeekNode=document.createElement("p");shot.adaptiveSeekNode.className="mod-note mod-help";const head=shot.card.querySelector(".mod-shot-head");if(head)head.after(shot.adaptiveSeekNode);else shot.card.prepend(shot.adaptiveSeekNode);}shot.adaptiveSeekNode.textContent=`Adaptive source capture enabled for this screener after ${sourceSeekProfile.slowSeekCount||0} slow seek(s) or delayed frame callback(s). The helper now uses the browser’s completed seek plus frame-ready checks.`;}
    }else{shot.sourceInAvailable=false;errors.push("Source In/Out: no matching screener file");modMarkFrameUnavailable(shot.canvases[2],"No screener matched");modMarkFrameUnavailable(shot.canvases[3],"No screener matched");}
    if(wantsOcr){shot.ocrDone=true;shot.ocrPending=Promise.all(pendingOcr).then(()=>{if(modState.shots.includes(shot))modUpdateAeReviewControls();});}
    if(shot.screener){const sourceMeta=modState.screenerMetadata.get(modScreenerKey(shot.screener)),fallbackTcs=sourceMeta?.clipRelativeTcs||[],usedForShot=[shot.srcIn,shot.srcOut].filter(tc=>fallbackTcs.includes(String(tc)));if(usedForShot.length&&!shot.alignmentNode){shot.alignmentNode=document.createElement("p");shot.alignmentNode.className="mod-note mod-help";const head=shot.card.querySelector(".mod-shot-head");if(head)head.after(shot.alignmentNode);else shot.card.prepend(shot.alignmentNode);}if(usedForShot.length)shot.alignmentNode.textContent=modLooksLikeTc(sourceMeta.startTimecode)?`Timecode alignment check: the file metadata starts at ${sourceMeta.startTimecode}, but the EDL source TC is ${usedForShot.join(" and ")}. These frames were captured from clip-relative positions; verify them visually.`:`No embedded start timecode was found. These frames were captured at the valid clip-relative EDL positions ${usedForShot.join(" and ")}; verify them against the burned-in timecode.`;}
    if(modLooksLikeTc(shot.srcIn)&&modLooksLikeTc(shot.srcOut)&&shot.screener){try{const sourceFps=modState.screenerMetadata.get(modScreenerKey(shot.screener))?.fps||fps;if(modParseTcFrames(shot.srcOut,sourceFps)<modParseTcFrames(shot.srcIn,sourceFps))errors.push("Source Out precedes Source In; verify the source-timecode columns.");}catch{}}
    shot.error=errors.join(" · ");if(errors.length){if(!shot.warningNode){shot.warningNode=document.createElement("p");shot.warningNode.className="mod-status error mod-shot-warning";const head=shot.card.querySelector(".mod-shot-head");if(head)head.after(shot.warningNode);else shot.card.prepend(shot.warningNode);}shot.warningNode.textContent="Review this row: "+shot.error;}else if(shot.warningNode){shot.warningNode.remove();shot.warningNode=null;}
    modDiagRecord("shot-preparation",{shotNumber,durationMs:Math.round(performance.now()-shotStarted),ok:errors.length===0,sourceFound:!!shot.screener});
    shot.processing=false;shot.framesReady=true;if(!shot.processedOnce){shot.processedOnce=true;completed++;}if(!shot.nearViewport&&!shot.cleanupNear&&!shot.keepFrames){shot.canvases.forEach(c=>modSetFramePlaceholder(c,"Preview released to save memory · scroll back to reload"));shot.framesReady=false;}update();modUpdateAeOrderState();
  };
  const settleShot=shot=>{const waiters=shot.frameWaiters||[];shot.frameWaiters=[];waiters.forEach(resolve=>resolve());};
  const runQueue=async()=>{if(running)return;running=true;while(queue.length){const shot=queue.shift();shot.queued=false;if(shot.processing||shot.framesReady){settleShot(shot);continue;}try{await captureShot(shot);}catch(e){shot.processing=false;shot.error=modErr(e);shot.canvases.forEach(c=>modMarkFrameUnavailable(c,"Frame unavailable"));shot.framesReady=true;if(!shot.processedOnce){shot.processedOnce=true;completed++;}update();modUpdateAeOrderState();}settleShot(shot);}running=false;};
  const enqueue=shot=>{if(shot.framesReady)return Promise.resolve();return new Promise(resolve=>{shot.frameWaiters=shot.frameWaiters||[];shot.frameWaiters.push(resolve);if(shot.processing||shot.queued)return;shot.queued=true;queue.push(shot);runQueue();});};
  modState.frameObserver=!isClickReview&&typeof IntersectionObserver==="function"?new IntersectionObserver(entries=>{for(const entry of entries){const shot=shots.find(s=>s.card===entry.target);if(!shot)continue;shot.nearViewport=entry.isIntersecting;if(entry.isIntersecting)enqueue(shot);else if(!shot.cleanupNear&&shot.processedOnce&&!shot.processing&&!shot.keepFrames&&shot.framesReady){shot.canvases.forEach(c=>modSetFramePlaceholder(c,"Preview released to save memory · scroll back to reload"));shot.framesReady=false;}}},{rootMargin:"1200px 0px"}):null;
  modState.frameCleanupObserver=!isClickReview&&typeof IntersectionObserver==="function"?new IntersectionObserver(entries=>{for(const entry of entries){const shot=shots.find(s=>s.card===entry.target);if(!shot)continue;const wasNear=shot.cleanupNear;shot.cleanupNear=entry.isIntersecting;if(!entry.isIntersecting&&wasNear&&shot.processedOnce&&!shot.processing&&!shot.keepFrames&&shot.framesReady){shot.canvases.forEach(c=>modSetFramePlaceholder(c,"Preview released to save memory · scroll back to reload"));shot.framesReady=false;}}},{rootMargin:"2200px 0px"}):null;
  if(isClickReview){}else if(modState.frameObserver){for(const shot of shots){modState.frameObserver.observe(shot.card);modState.frameCleanupObserver?.observe(shot.card);}}else{for(const shot of shots)enqueue(shot);}
  if(!mod$("modRunOcr").checked)for(const shot of shots)shot.ocrDone=true;
  modState.ensureShotFrames=async shot=>{shot.keepFrames=true;await enqueue(shot);};modState.releaseShotFrames=shot=>{shot.keepFrames=false;if(!shot.nearViewport&&!shot.cleanupNear&&shot.framesReady){shot.canvases.forEach(c=>modSetFramePlaceholder(c,"Preview released to save memory · scroll back to reload"));shot.framesReady=false;}};
  if(isAeVendor){modState.aeReviewMode=true;modState.aeReviewIndex=0;container.classList.add("hidden");mod$("modAeTapePage").classList.remove("hidden");modBuildAeTapePage();modUpdateAeOrderState();mod$("modFrameStatus").textContent=`Detected A+E tape IDs in ${modState.screeners.length} uploaded file(s). Add titles for matched IDs, then review each shot.`;}else if(isGenericVendor||isFoxVendor){modState.aeReviewMode=true;modState.aeReviewIndex=0;modState.generalReviewStarted=true;modState.generalEditingDetails=false;mod$("modPerSecondOrderSetup").classList.add("hidden");modUpdateAeOrderState();void modShowAeShot(0);}else{modUpdateAeOrderState();mod$("modFrameStatus").textContent=`All ${shots.length} shot cards are in show order. Scroll through the list to load previews.`;if(!modState.frameObserver)update();}
}
function modCleanOcr(text){const normalized=String(text||"").toUpperCase().replace(/[OQD]/g,"0").replace(/[IL|]/g,"1").replace(/[.,]/g,":").replace(/\s+/g,"");const m=normalized.match(/\d{2}[:;]\d{2}[:;]\d{2}[:;]\d{2}/g);return m?m[0].replaceAll(";",":"):"";}
async function modEnsureExcelJs(){if(window.ExcelJS?.Workbook)return window.ExcelJS;if(!modState.excelJsPromise)modState.excelJsPromise=new Promise((resolve,reject)=>{const script=document.createElement("script");script.src="https://cdn.jsdelivr.net/npm/exceljs@4.4.0/dist/exceljs.min.js";script.onload=()=>window.ExcelJS?.Workbook?resolve(window.ExcelJS):reject(Error("ExcelJS did not initialize."));script.onerror=()=>reject(Error("Could not load the Excel workbook generator."));document.head.append(script);}).catch(e=>{modState.excelJsPromise=null;throw e;});return modState.excelJsPromise;}
function modImageJpeg(canvas){const maxWidth=640,scale=Math.min(1,maxWidth/(canvas.width||1)),temp=document.createElement("canvas");temp.width=Math.max(1,Math.round((canvas.width||640)*scale));temp.height=Math.max(1,Math.round((canvas.height||360)*scale));temp.getContext("2d").drawImage(canvas,0,0,temp.width,temp.height);const data=temp.toDataURL("image/jpeg",.88);temp.width=1;temp.height=1;return data;}
function modAeSortedShots(){const fps=modState.mediaMetadata?.fps||24;return [...modState.shots].filter(s=>s.confirmed&&!s.skipped).sort((a,b)=>String(a.aeTapeNumber).localeCompare(String(b.aeTapeNumber),undefined,{numeric:true,sensitivity:"base"})||String(a.aeProgramTitle).localeCompare(String(b.aeProgramTitle),undefined,{numeric:true,sensitivity:"base"})||(modTcFramesSafe(a.ocrIn,fps)-modTcFramesSafe(b.ocrIn,fps))||(a.rowNumber||0)-(b.rowNumber||0));}
function modTcFramesSafe(tc,fps){try{return modParseTcFrames(tc,fps);}catch{return Number.MAX_SAFE_INTEGER;}}
function modIsZeroSourceTc(tc,fps){try{return modParseTcFrames(tc,fps)===0;}catch{return false;}}
function modFirstFrameAfterZero(tc,fps){const p=String(tc||"").replaceAll(";",":").split(":").map(Number);if(p.length<4||p.some(n=>!Number.isFinite(n)))return tc;const total=modParseTcFrames(tc,fps)+1,nom=modNominal(fps),ff=total%nom,seconds=Math.floor(total/nom),ss=seconds%60,minutes=Math.floor(seconds/60),mm=minutes%60,hh=Math.floor(minutes/60),sep=String(tc).includes(";")?";":":";return`${String(hh).padStart(2,"0")}:${String(mm).padStart(2,"0")}:${String(ss).padStart(2,"0")}${sep}${String(ff).padStart(2,"0")}`;}
async function modCreateAeOrderBlobCore(revision){
  const status=mod$("modAeOrderStatus");status.textContent="Loading the formatted A+E order form…";
  const [ExcelJS,response]=await Promise.all([modEnsureExcelJs(),fetch(new URL("ae-order-form-template.xlsx?v=1.26",document.baseURI))]);
  if(!response.ok)throw Error(`Could not load the A+E form template (HTTP ${response.status}).`);
  const templateBytes=await response.arrayBuffer();if(new TextDecoder().decode(templateBytes.slice(0,2))!=="PK")throw Error("The A+E template response is not an .xlsx file. Check that the included template is installed beside the page.");const workbook=new ExcelJS.Workbook();try{await workbook.xlsx.load(templateBytes);}catch(e){throw Error(`Could not read the included A+E Excel template (${modErr(e)}). Replace ae-order-form-template.xlsx with the file from this v1.26 package and try again.`);}workbook.creator="Lovely Runner";workbook.created=new Date();workbook.subject="A+E Media Resources per-second order";workbook.title="A+E Media Resources Order Form";
  const ws=workbook.getWorksheet("Hi-Res Clip Order Form");if(!ws)throw Error("The A+E template is missing its order-form sheet.");
  ws.getCell("B2").value="Hi-Res Clip Order Template";
  ws.getCell("C3").value=String(mod$("modAeClient").value||"").trim();ws.getCell("C4").value=String(mod$("modAeProject").value||"").trim();
  const dateParts=String(mod$("modAeOrderDate").value||"").split("-").map(Number);if(dateParts.length!==3||dateParts.some(n=>!Number.isFinite(n)))throw Error("Enter a valid order date.");
  ws.getCell("C5").value=new Date(Date.UTC(dateParts[0],dateParts[1]-1,dateParts[2]));ws.getCell("C5").numFmt="dd-mmm-yy";
  const copyStyleRow=(sourceIndex,targetIndex)=>{const source=ws.getRow(sourceIndex),target=ws.getRow(targetIndex);target.height=source.height;for(let col=2;col<=9;col++)target.getCell(col).style=structuredClone(source.getCell(col).style);};
  const shots=modAeSortedShots(),fps=modState.mediaMetadata?.fps||24;if(!shots.length)throw Error("There are no confirmed shots to include.");
  let row=13,totalDuration=0,groupKey="";
  for(let i=0;i<shots.length;i++){
    if(revision!==modState.aeOrderRevision)throw Error("The order changed during preparation.");
    const shot=shots[i],key=String(shot.aeTapeNumber).trim()+"\u0000"+String(shot.aeProgramTitle).trim();
    if(key!==groupKey){groupKey=key;if(row!==13)copyStyleRow(13,row);ws.getCell(`B${row}`).value=String(shot.aeTapeNumber).trim();ws.getCell(`C${row}`).value=String(shot.aeProgramTitle).trim();ws.getCell(`D${row}`).value="In";ws.getCell(`E${row}`).value="Out";ws.getCell(`F${row}`).value="Description";ws.getCell(`G${row}`).value="TRT (secs)";ws.getCell(`H${row}`).value="";ws.getCell(`I${row}`).value="Image";row++;}
    if(row!==14)copyStyleRow(14,row);
    if(!shot.canvases[2].dataset.captured){status.textContent=`Preparing Source In image ${i+1} of ${shots.length}…`;await modState.ensureShotFrames(shot);}
    if(revision!==modState.aeOrderRevision)throw Error("The order changed during preparation.");
    if(!shot.canvases[2].dataset.captured||shot.canvases[2].dataset.error==="true")throw Error(`Could not include the Source In image for tracker row ${shot.rowNumber}.`);
    const sourceFps=modState.screenerMetadata.get(modScreenerKey(shot.screener))?.fps||fps,range=modAeRoundedRange(shot,sourceFps);
    if(!range)throw Error(`Invalid OCR timecode range on tracker row ${shot.rowNumber}.`);const inValue=range.start/86400,outValue=range.end/86400,durationSeconds=range.duration;
    ws.getCell(`B${row}`).value=String(shot.aeTapeNumber).trim();ws.getCell(`C${row}`).value=String(shot.aeProgramTitle).trim();ws.getCell(`D${row}`).value=inValue;ws.getCell(`E${row}`).value=outValue;ws.getCell(`F${row}`).value=String(shot.aeDescription).trim();ws.getCell(`G${row}`).value=durationSeconds/86400;ws.getCell(`H${row}`).value=null;ws.getCell(`D${row}`).numFmt="h:mm:ss";ws.getCell(`E${row}`).numFmt="h:mm:ss";ws.getCell(`G${row}`).numFmt="[h]:mm:ss";
    for(let col=2;col<=9;col++)ws.getCell(row,col).alignment={wrapText:true,vertical:"top"};
    ws.getRow(row).height=104;const imageData=modImageJpeg(shot.canvases[2]),imageId=workbook.addImage({base64:imageData,extension:"jpeg"});ws.addImage(imageId,`I${row}:I${row}`);totalDuration+=durationSeconds/86400;row++;
    if(!shot.nearViewport&&!shot.cleanupNear)modState.releaseShotFrames?.(shot);
  }
  ws.getCell("G11").value=totalDuration;ws.getCell("G11").numFmt="[h]:mm:ss";status.textContent="Assembling the formatted Excel order form…";
  const buffer=await workbook.xlsx.writeBuffer(),blob=new Blob([buffer],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}),slug=String(mod$("modAeProject").value||"A+E Order").replace(/[^A-Za-z0-9_-]+/g,"-").replace(/^-|-$/g,"");
  return{blob,fileName:`A+E Media Resources Order - ${slug||"Order"}.xlsx`,shotCount:shots.length};
}
async function modCreateAeOrderBlob(revision){
  const started=performance.now();modDiagCurrent("Preparing the A+E Excel form and embedding reviewed images…");
  try{const result=await modCreateAeOrderBlobCore(revision);modDiagRecord("workbook-build",{orderType:"A+E",durationMs:Math.round(performance.now()-started),shotCount:result.shotCount,ok:true});return result;}
  catch(error){modDiagRecord("workbook-build",{orderType:"A+E",durationMs:Math.round(performance.now()-started),ok:false});throw error;}
}
function modGeneralHeaderIssues(){const issues=[];if(modState.foxOrderMode){if(!String(mod$("modFoxLicenseCompany")?.value||"").trim())issues.push("Company Name (License)");if(!String(mod$("modFoxInvoiceCompany")?.value||"").trim())issues.push("Company Name (Invoice)");return issues;}if(!String(mod$("modOrderSeries").value||"").trim())issues.push("Series");if(!String(mod$("modOrderEpisode").value||"").trim())issues.push("Episode Number");if(!String(mod$("modOrderLicensee").value||"").trim())issues.push("Licensee LLC");if(!String(mod$("modOrderDate").value||"").trim())issues.push("Date");return issues;}
function modStartPerSecondReview(){const required=["modPerSecondOrderSetupStatus","modPerSecondOrderSetup","modPerSecondStartReview","modShots","modAeReviewControls","modFrameStatus"];const missingPageIds=required.filter(id=>!mod$(id));if(missingPageIds.length){const target=mod$("modPerSecondOrderSetupStatus");if(target){target.className="mod-status error";target.textContent=`Page files are out of sync. Replace both master-order-delivery.html and master-order-delivery.js (missing: ${missingPageIds.join(", ")}).`;}return;}const status=mod$("modPerSecondOrderSetupStatus");const missing=modGeneralHeaderIssues();if(missing.length){status.className="mod-status error";status.textContent=`Fill in ${missing.join(", ")}.`;return;}status.className="mod-status hidden";if(modState.generalReviewStarted&&modState.shots.length){modState.generalEditingDetails=false;mod$("modPerSecondOrderSetup").classList.add("hidden");mod$("modShots").classList.remove("hidden");mod$("modAeReviewControls").classList.remove("hidden");void modShowAeShot(modState.aeReviewIndex);return;}modState.generalEditingDetails=false;mod$("modPerSecondStartReview").disabled=true;mod$("modPerSecondStartReview").textContent="Preparing…";mod$("modPerSecondOrderSetup").classList.add("hidden");void modBuildFrames().catch(e=>{status.className="mod-status error";status.textContent=modErr(e);}).finally(()=>{mod$("modPerSecondStartReview").disabled=false;mod$("modPerSecondStartReview").textContent=modState.generalReviewStarted?"Return to Shot Review":(modState.foxOrderMode?"Start FOX Shot Review":"Start Shot Review");if(!modState.generalReviewStarted&&modState.generalOrderMode)mod$("modPerSecondOrderSetup").classList.remove("hidden");});}
async function modCreateFoxOrderBlobCore(revision){
  const status=mod$("modPerSecondOrderStatus");status.textContent="Loading the formatted FOX Archives order form…";
  const [ExcelJS,response]=await Promise.all([modEnsureExcelJs(),fetch(new URL("fox-order-form-template.xlsx?v=1.31",document.baseURI))]);
  if(!response.ok)throw Error(`Could not load the FOX form template (HTTP ${response.status}).`);
  const templateBytes=await response.arrayBuffer();if(new TextDecoder().decode(templateBytes.slice(0,2))!=="PK")throw Error("The FOX template response is not an .xlsx file. Check that fox-order-form-template.xlsx is installed beside the page.");const workbook=new ExcelJS.Workbook();try{await workbook.xlsx.load(templateBytes);}catch(e){throw Error(`Could not read the FOX Excel template (${modErr(e)}). Replace fox-order-form-template.xlsx with the file from this v1.31 package and try again.`);}workbook.creator="Lovely Runner";workbook.subject="FOX Archives footage order";workbook.title="FOX Archives Order Form";
  const ws=workbook.getWorksheet("Sheet10");if(!ws)throw Error("The FOX template is missing its Sheet10 order-form sheet.");
  const foxHeaderValues=[[5,"modFoxLicenseCompany"],[6,"modFoxInvoiceCompany"],[7,"modFoxAddress"],[8,"modFoxCompanyContact"],[9,"modFoxInvoiceContact"],[10,"modFoxProductionTitle"],[11,"modFoxNetwork"],[12,"modFoxRuntime"],[13,"modFoxEpisodes"],[14,"modFoxRights"],[15,"modFoxLicenseStart"],[17,"modFoxAgency"]];
  for(const [row,id] of foxHeaderValues){const cell=ws.getCell(`B${row}`),label=String(cell.value||"").split(":")[0];cell.value=`${label}: ${String(mod$(id)?.value||"").trim()}`;}
  const fps=modState.mediaMetadata?.fps||24,shots=[...modState.shots].filter(shot=>shot.confirmed&&!shot.skipped).sort((a,b)=>modTcFramesSafe(a.timeIn,fps)-modTcFramesSafe(b.timeIn,fps)||modTcFramesSafe(a.timeOut,fps)-modTcFramesSafe(b.timeOut,fps)||(a.rowNumber||0)-(b.rowNumber||0));if(!shots.length)throw Error("There are no confirmed shots to include.");
  let totalDurationSeconds=0;for(const shot of shots){const sourceFps=modState.screenerMetadata.get(shot.screener?modScreenerKey(shot.screener):"")?.fps||fps;const seconds=modDurationSeconds(shot.sourceDuration,sourceFps);if(!modLooksLikeTc(shot.ocrIn)||!modLooksLikeTc(shot.ocrOut)||seconds==null||!String(shot.orderDescription||"").trim())throw Error(`A BITC, duration, or Shot Description is incomplete on tracker row ${shot.rowNumber}.`);totalDurationSeconds+=seconds;}
  const totalCell=ws.getCell("B16"),totalLabel=String(totalCell.value||"").split(":")[0];totalCell.value=`${totalLabel}: ${totalDurationSeconds.toFixed(2)} seconds`;
  const targetColumns=[2,4,5,6,7,10,12],dataRows=[];for(let row=41;row<=1020;row++){const usable=targetColumns.every(col=>{const cell=ws.getCell(row,col);return !cell.isMerged||cell.master.address===cell.address;});if(usable)dataRows.push(row);}if(shots.length>dataRows.length)throw Error(`The FOX template has room for ${dataRows.length} shots; this order exceeds that limit.`);
  for(const row of dataRows){for(const col of targetColumns)ws.getCell(row,col).value=null;}
  for(let i=0;i<shots.length;i++){
    if(revision!==modState.generalOrderRevision)throw Error("The order changed during preparation.");
    const shot=shots[i],row=dataRows[i];if(!shot.canvases[2].dataset.captured){status.textContent=`Preparing Source In image ${i+1} of ${shots.length}…`;await modState.ensureShotFrames(shot);}
    if(revision!==modState.generalOrderRevision)throw Error("The order changed during preparation.");if(!shot.canvases[2].dataset.captured||shot.canvases[2].dataset.error==="true")throw Error(`Could not include the Source In image for tracker row ${shot.rowNumber}.`);
    const values=[[2,String(shot.filename||"").trim()],[4,String(shot.ocrIn||"").trim()],[5,String(shot.ocrOut||"").trim()],[6,String(shot.sourceDuration||"").trim()],[10,String(shot.orderDescription||"").trim()]];
    for(const [col,value] of values){const cell=ws.getCell(row,col);cell.value=value;cell.numFmt="@";cell.alignment={...(cell.alignment||{}),wrapText:true,vertical:"top"};}
    ws.getCell(row,7).value=null;ws.getCell(row,12).value=null;ws.getRow(row).height=modIsZeroSourceTc(shot.srcIn,sourceFps)?120:102;
    const imageId=workbook.addImage({base64:modImageJpeg(shot.canvases[2]),extension:"jpeg"});ws.addImage(imageId,`L${row}:L${row}`);
    if(!shot.nearViewport&&!shot.cleanupNear)modState.releaseShotFrames?.(shot);
  }
  status.textContent="Assembling the formatted FOX Archives order form…";const buffer=await workbook.xlsx.writeBuffer(),blob=new Blob([buffer],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}),slug=String(mod$("modFoxProductionTitle").value||"FOX Order").replace(/[^A-Za-z0-9_-]+/g,"-").replace(/^-|-$/g,"");return{blob,fileName:`FOX Archives Order - ${slug||"Order"}.xlsx`,shotCount:shots.length};
}
async function modCreatePerSecondOrderBlobCore(revision){
  if(modState.foxOrderMode)return modCreateFoxOrderBlobCore(revision);
  const status=mod$("modPerSecondOrderStatus");status.textContent="Loading the formatted order form…";
  const [ExcelJS,response]=await Promise.all([modEnsureExcelJs(),fetch(new URL("per-second-order-template.xlsx?v=1.26",document.baseURI))]);
  if(!response.ok)throw Error(`Could not load the Per Second form template (HTTP ${response.status}).`);
  const templateBytes=await response.arrayBuffer();if(new TextDecoder().decode(templateBytes.slice(0,2))!=="PK")throw Error("The Per Second template response is not an .xlsx file. Check that the included template is installed beside the page.");const workbook=new ExcelJS.Workbook();try{await workbook.xlsx.load(templateBytes);}catch(e){throw Error(`Could not read the included Per Second Excel template (${modErr(e)}). Replace per-second-order-template.xlsx with the file from this v1.26 package and try again.`);}workbook.creator="Lovely Runner";workbook.created=new Date();workbook.subject="Per Second footage order";workbook.title="Per Second Order Form";
  const ws=workbook.getWorksheet("MASTER ORDER TEMPLATE");if(!ws)throw Error("The Per Second template is missing the MASTER ORDER TEMPLATE sheet.");
  ws.getCell("B1").value=String(mod$("modOrderSeries").value||"").trim();ws.getCell("B2").value=String(mod$("modOrderEpisode").value||"").trim();ws.getCell("B3").value=String(mod$("modOrderLicensee").value||"").trim();ws.getCell("B4").value=String(mod$("modOrderAddress").value||"").trim();
  const dateParts=String(mod$("modOrderDate").value||"").split("-").map(Number);if(dateParts.length!==3||dateParts.some(n=>!Number.isFinite(n)))throw Error("Enter a valid order date.");ws.getCell("B5").value=new Date(Date.UTC(dateParts[0],dateParts[1]-1,dateParts[2]));ws.getCell("B5").numFmt="mm/dd/yyyy";
  const sourceStyle=ws.getRow(7),bodyBorder={top:{style:"thin",color:{argb:"FFD3D9E5"}},bottom:{style:"thin",color:{argb:"FFD3D9E5"}},left:{style:"thin",color:{argb:"FFD3D9E5"}},right:{style:"thin",color:{argb:"FFD3D9E5"}}},copyStyleRow=(targetIndex)=>{const target=ws.getRow(targetIndex);target.height=sourceStyle.height||96;for(let col=1;col<=8;col++){const cell=target.getCell(col);cell.style=structuredClone(sourceStyle.getCell(col).style);cell.fill={type:"pattern",pattern:"solid",fgColor:{argb:"FFFFFFFF"}};cell.border=structuredClone(bodyBorder);cell.font={name:"Arial",size:10,color:{argb:"FF172033"}};cell.alignment={vertical:"top",wrapText:true};}};
  const fps=modState.mediaMetadata?.fps||24,shots=[...modState.shots].filter(shot=>shot.confirmed&&!shot.skipped).sort((a,b)=>modTcFramesSafe(a.timeIn,fps)-modTcFramesSafe(b.timeIn,fps)||modTcFramesSafe(a.timeOut,fps)-modTcFramesSafe(b.timeOut,fps)||(a.rowNumber||0)-(b.rowNumber||0));if(!shots.length)throw Error("There are no confirmed shots to include.");
  let row=7;
  for(let i=0;i<shots.length;i++){
    if(revision!==modState.generalOrderRevision)throw Error("The order changed during preparation.");
    const shot=shots[i];if(!shot.canvases[2].dataset.captured){status.textContent=`Preparing Source In image ${i+1} of ${shots.length}…`;await modState.ensureShotFrames(shot);}
    if(revision!==modState.generalOrderRevision)throw Error("The order changed during preparation.");
    if(!shot.canvases[2].dataset.captured||shot.canvases[2].dataset.error==="true")throw Error(`Could not include the Source In image for tracker row ${shot.rowNumber}.`);
    const sourceFps=modState.screenerMetadata.get(shot.screener?modScreenerKey(shot.screener):"")?.fps||fps;
    if(!modLooksLikeTc(shot.ocrIn)||!modLooksLikeTc(shot.ocrOut)||!String(shot.sourceDuration||"").trim()||modDurationSeconds(shot.sourceDuration,sourceFps)==null||!shot.mediaKind)throw Error(`A timecode, duration, or media type is incomplete on tracker row ${shot.rowNumber}.`);
    copyStyleRow(row);const cells=[null,String(shot.arcFileName||shot.arc||"").trim(),String(shot.filename||"").trim(),String(shot.ocrIn).trim(),String(shot.ocrOut).trim(),String(shot.sourceDuration).trim(),shot.mediaKind,String(shot.orderDescription||"").trim()];
    for(let col=2;col<=8;col++){const cell=ws.getRow(row).getCell(col);cell.value=cells[col-1];cell.numFmt="@";cell.alignment={...(cell.alignment||{}),wrapText:true,vertical:"top"};}
    ws.getCell(`D${row}`).numFmt="@";ws.getCell(`E${row}`).numFmt="@";ws.getCell(`F${row}`).numFmt="@";ws.getRow(row).height=modIsZeroSourceTc(shot.srcIn,sourceFps)?120:Math.max(sourceStyle.height||0,96);
    const imageId=workbook.addImage({base64:modImageJpeg(shot.canvases[2]),extension:"jpeg"});ws.addImage(imageId,`A${row}:A${row}`);row++;
    if(!shot.nearViewport&&!shot.cleanupNear)modState.releaseShotFrames?.(shot);
  }
  status.textContent="Assembling the formatted Excel order form…";const buffer=await workbook.xlsx.writeBuffer(),blob=new Blob([buffer],{type:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}),base=`${mod$("modOrderSeries").value||"Per Second Order"} Ep ${mod$("modOrderEpisode").value||""}`.replace(/[^A-Za-z0-9_-]+/g,"-").replace(/^-|-$/g,"");return{blob,fileName:`Per Second Order - ${base||"Order"}.xlsx`,shotCount:shots.length};
}
async function modCreatePerSecondOrderBlob(revision){
  const started=performance.now(),orderType=modState.foxOrderMode?"FOX Archives":"Per Second";modDiagCurrent(`Preparing the ${orderType} Excel form and embedding reviewed images…`);
  try{const result=await modCreatePerSecondOrderBlobCore(revision);modDiagRecord("workbook-build",{orderType,durationMs:Math.round(performance.now()-started),shotCount:result.shotCount,ok:true});return result;}
  catch(error){modDiagRecord("workbook-build",{orderType,durationMs:Math.round(performance.now()-started),ok:false});throw error;}
}
async function modPreparePerSecondOrderForm(){if(!modState.generalOrderMode||modState.exportingPerSecond)return;const issues=modGeneralOrderIssues();if(issues.length){modUpdatePerSecondOrderState();return;}const revision=modState.generalOrderRevision;modState.exportingPerSecond=true;modState.generalOrderPrepareError="";modUpdatePerSecondOrderState();try{const prepared=await modCreatePerSecondOrderBlob(revision);if(revision!==modState.generalOrderRevision||modState.shots.some(shot=>!shot.confirmed&&!shot.skipped))return;modState.generalOrderBlob=prepared.blob;modState.generalOrderFileName=prepared.fileName;modState.generalOrderPreparedRevision=revision;}catch(e){if(revision===modState.generalOrderRevision)modState.generalOrderPrepareError=modErr(e);}finally{modState.exportingPerSecond=false;modUpdatePerSecondOrderState();}}
function modExportPerSecondOrderForm(){if(!modState.generalOrderMode)return;if(!modState.generalOrderBlob||modState.generalOrderPreparedRevision!==modState.generalOrderRevision){if(!modState.exportingPerSecond){modState.generalOrderPrepareError="";void modPreparePerSecondOrderForm();}return;}try{const url=URL.createObjectURL(modState.generalOrderBlob),a=document.createElement("a");a.href=url;a.download=modState.generalOrderFileName||"Per Second Order.xlsx";document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);modState.activeOrderDownloaded=true;modUpdateNextReviewControl();mod$("modPerSecondOrderStatus").textContent=`Download started: ${a.download}`;}catch(e){modState.generalOrderPrepareError=modErr(e);modUpdatePerSecondOrderState();}}
async function modPrepareAeOrderForm(){
  if(!modIsAEMediaResources(modState.activeSource)||modState.exportingAe)return;const issues=modAeOrderIssues();if(issues.length){modUpdateAeOrderState();return;}const revision=modState.aeOrderRevision;modState.exportingAe=true;modState.aeOrderPrepareError="";modUpdateAeOrderState();
  try{const prepared=await modCreateAeOrderBlob(revision);if(revision!==modState.aeOrderRevision||modState.shots.some(shot=>!shot.confirmed&&!shot.skipped))return;modState.aeOrderBlob=prepared.blob;modState.aeOrderFileName=prepared.fileName;modState.aeOrderPreparedRevision=revision;}
  catch(e){if(revision===modState.aeOrderRevision)modState.aeOrderPrepareError=modErr(e);}
  finally{modState.exportingAe=false;modUpdateAeOrderState();}
}
function modExportAeOrderForm(){
  if(!modIsAEMediaResources(modState.activeSource))return;if(!modState.aeOrderBlob||modState.aeOrderPreparedRevision!==modState.aeOrderRevision){if(!modState.exportingAe){modState.aeOrderPrepareError="";void modPrepareAeOrderForm();}return;}
  try{const url=URL.createObjectURL(modState.aeOrderBlob),a=document.createElement("a");a.href=url;a.download=modState.aeOrderFileName||"A+E Media Resources Order.xlsx";document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),60000);modState.activeOrderDownloaded=true;modUpdateNextReviewControl();mod$("modAeOrderStatus").textContent=`Download started: ${a.download}`;}
  catch(e){modState.aeOrderPrepareError=modErr(e);modUpdateAeOrderState();}
}
async function modWriteSecond(){if(!modState.shots.length)return;const vendor=modState.activeSource;if(!confirm(`Write ${modState.shots.length} reviewed per-second rows for ${vendor} to a new tracker tab?`))return;const headers=["Vendor","Original File Name","ARC Number","Description","Source In","Source Out","Cut / Timeline In","Cut / Timeline Out","Burnt-In TC In (Review)","Burnt-In TC Out (Review)","Screener File","Tracker Row","Review Notes"];const values=[headers,...modState.shots.map(s=>[s.vendor,s.filename,s.arc,s.description,s.srcIn,s.srcOut,s.timeIn,s.timeOut,s.ocrIn,s.ocrOut,s.screener?.name||"",s.rowNumber,""])];try{const name=modUniqueTabName("MO Sec "+vendor.replace(/[^A-Za-z0-9 ]/g,"").slice(0,35));await modWriteTab(name,values);mod$("modFrameStatus").textContent=`Created “${name}”. Burnt-In TC fields contain OCR suggestions for human review.`;}catch(e){mod$("modFrameStatus").textContent="Could not write the per-second tab: "+modErr(e);}}
mod$("modCutFile").addEventListener("change",()=>{const file=mod$("modCutFile").files[0];if(modState.activeRangeVideo){modState.activeRangeVideo.pause();modState.activeRangeVideo.removeAttribute("src");delete modState.activeRangeVideo.dataset.cutUrl;modState.activeRangeVideo.load();modState.activeRangeVideo=null;}if(modState.cutObjectUrl)URL.revokeObjectURL(modState.cutObjectUrl);modState.cut=file||null;modState.cutObjectUrl=file?URL.createObjectURL(file):"";modState.mediaMetadata=null;document.querySelector(".mod-cut-options")?.classList.add("hidden");if(file)modState.metadataPromise=modDetectMetadata(file).catch(e=>{console.warn("Cut metadata detection failed",e);return null;});else{mod$("modMetadataStatus").textContent="Choose a reference cut to detect its embedded start timecode and frame rate.";}});
mod$("modScreenerFiles").addEventListener("change",()=>{modLoadLocalFiles();const selected=[...modState.screeners],previous=modState.screenerMetadataPromise||Promise.resolve();modState.screenerMetadataPromise=previous.catch(()=>null).then(()=>modDetectScreenerMetadata(selected)).catch(e=>{console.warn("Screener metadata scan failed",e);return null;});});
mod$("modConnect").addEventListener("click",modConnect);mod$("modDisconnect").addEventListener("click",modDisconnect);
mod$("modSourceTab").addEventListener("change",async()=>{try{const x=await modReadTab(mod$("modSourceTab").value);modBuildMap(x[0]||[]);}catch(e){mod$("modLoadStatus").textContent=modErr(e);}});
mod$("modLoadRows").addEventListener("click",modLoadRows);mod$("modGenerateOrders").addEventListener("click",modGenerateOrders);mod$("modBuildFrames").addEventListener("click",modBuildFrames);mod$("modDownloadDiagnostics").addEventListener("click",modDownloadDiagnostics);mod$("modExportAeOrder").addEventListener("click",modExportAeOrderForm);mod$("modExportPerSecondOrder").addEventListener("click",modExportPerSecondOrderForm);mod$("modPerSecondStartReview").addEventListener("click",modStartPerSecondReview);mod$("modSecondVendorSelect").addEventListener("change",modUpdateNextReviewControl);mod$("modStartSecondReview").addEventListener("click",()=>{void modStartSelectedSecondReview();});mod$("modResetSecondReview").addEventListener("click",modResetPerSecondFeature);
const aeHeaderFields=["modAeClient","modAeProject","modAeOrderDate"];modSetDateToday(mod$("modAeOrderDate"));aeHeaderFields.forEach(id=>{const field=mod$(id);field.addEventListener("focus",()=>{modState.aeOrderDeferPrepare=true;});field.addEventListener("input",()=>{modInvalidateAeOrderBlob();modUpdateAeOrderState(true);});field.addEventListener("blur",()=>{setTimeout(()=>{modState.aeOrderDeferPrepare=aeHeaderFields.includes(document.activeElement?.id);modUpdateAeOrderState();},0);});});
const generalHeaderFields=["modOrderSeries","modOrderEpisode","modOrderLicensee","modOrderAddress","modOrderDate"];modSetDateToday(mod$("modOrderDate"));generalHeaderFields.forEach(id=>{const field=mod$(id);field.addEventListener("focus",()=>{modState.generalOrderDeferPrepare=true;});field.addEventListener("input",()=>{modInvalidatePerSecondOrderBlob();modUpdatePerSecondOrderState(true);});field.addEventListener("blur",()=>{setTimeout(()=>{modState.generalOrderDeferPrepare=generalHeaderFields.includes(document.activeElement?.id);modUpdatePerSecondOrderState();},0);});});const foxHeaderFields=["modFoxLicenseCompany","modFoxInvoiceCompany","modFoxAddress","modFoxCompanyContact","modFoxInvoiceContact","modFoxProductionTitle","modFoxNetwork","modFoxRuntime","modFoxEpisodes","modFoxRights","modFoxLicenseStart","modFoxAgency"];foxHeaderFields.forEach(id=>{const field=mod$(id);field.addEventListener("focus",()=>{modState.generalOrderDeferPrepare=true;});field.addEventListener("input",()=>{modInvalidatePerSecondOrderBlob();modUpdatePerSecondOrderState(true);});field.addEventListener("change",()=>{modInvalidatePerSecondOrderBlob();modUpdatePerSecondOrderState();});field.addEventListener("blur",()=>{setTimeout(()=>{modState.generalOrderDeferPrepare=foxHeaderFields.includes(document.activeElement?.id);modUpdatePerSecondOrderState();},0);});});
mod$("modAeStartReview").addEventListener("click",()=>{if(mod$("modAeStartReview").disabled)return;mod$("modAeTapePage").classList.add("hidden");mod$("modShots").classList.remove("hidden");mod$("modAeReviewControls").classList.remove("hidden");void modShowAeShot(modState.aeReviewIndex);});
mod$("modNextShot").addEventListener("click",()=>modShowAeShot(modState.aeReviewIndex+1));
mod$("modSkipShot").addEventListener("click",async()=>{const shot=modState.shots[modState.aeReviewIndex];if(!shot)return;shot.skipped=!shot.skipped;shot.confirmed=false;modState.activeOrderDownloaded=false;modInvalidateAeOrderBlob();modUpdateAeOrderState();if(shot.skipped&&modState.aeReviewIndex<modState.shots.length-1)await modShowAeShot(modState.aeReviewIndex+1);});
mod$("modAePrevShot").addEventListener("click",()=>modShowAeShot(modState.aeReviewIndex-1));
mod$("modAeEditTapeTitles").addEventListener("click",()=>{if(modState.generalOrderMode){modState.generalEditingDetails=true;mod$("modShots").classList.add("hidden");mod$("modAeReviewControls").classList.add("hidden");mod$("modPerSecondOrderSetup").classList.remove("hidden");mod$("modPerSecondStartReview").textContent="Return to Shot Review";modUpdatePerSecondOrderState();mod$("modPerSecondOrderSetup").scrollIntoView({behavior:"smooth",block:"center"});return;}const shot=modState.shots[modState.aeReviewIndex];if(shot){shot.nearViewport=false;shot.keepFrames=false;modState.releaseShotFrames?.(shot);}mod$("modShots").classList.add("hidden");mod$("modAeTapePage").classList.remove("hidden");modUpdateAeTapeStatus();modUpdateAeReviewControls();});
modInitGoogle();

window.addEventListener("pagehide",()=>{modState.frameObserver?.disconnect();modState.frameCleanupObserver?.disconnect();if(modState.cutObjectUrl)URL.revokeObjectURL(modState.cutObjectUrl);});

document.addEventListener("keydown",modStepCutFrame,true);
