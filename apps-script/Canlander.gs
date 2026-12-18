
// Canlander v4.1 RC2.4 — an entry may carry two archetypes ("Combo / Control"), counted half to each in shares.
// RC2.3: series rules read from the Series sheet (adds Year End, prefix YE-). Builds on RC2.2.
// Install on a COPY of the workbook first. Run Canlander > Initialize RC2 once after installing; it fills Series D:H and adds YE.
// Existing RC1 audit history is retained.
function onOpen(){SpreadsheetApp.getUi().createMenu('Canlander')
.addItem('Submit event','submitCanlanderEvent').addItem('Register new players and submit','confirmRegistrationAndSubmit').addItem('Refresh statistics and lists','setupCanlander').addItem('Refresh QP standings','refreshQpStandings')
.addSeparator().addItem('Preview consolidation','previewConsolidation').addItem('Apply consolidation','applyConsolidation')
.addSeparator().addItem('Load record','loadRecord').addItem('Preview correction','previewCorrection').addItem('Apply correction','applyCorrection')
.addSeparator().addItem('Preview archetype change','previewArchetype').addItem('Apply archetype change','applyArchetype')
.addSeparator().addItem('Initialize RC2','initializeReleaseCandidate').addItem('Apply chart palettes','applyChartPalettesRC2').addItem('Validate database','validateDatabase').addItem('Show maintenance sheets','showMaintenance').addItem('Hide maintenance sheets','hideMaintenance').addItem('Open editor guide','openEditorGuide').addToUi();}
function db_(){const s=SpreadsheetApp.getActiveSpreadsheet();return n=>{const t=s.getSheetByName(n);if(!t)throw Error('Missing sheet: '+n);return t;};}
function rows_(s,n){return s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,n).getValues().filter(r=>r[0]!=='' );}
function cleanName_(s){return String(s??'').normalize('NFC').replace(/[-–—]/g,' ').replace(/[\p{P}\p{S}\p{Cf}]/gu,'').trim().replace(/\s+/g,' ');}
function key_(s){return cleanName_(s).normalize('NFD').replace(/\p{M}/gu,'').toLowerCase();}
function next_(ids,prefix){return Math.max(0,...ids.map(x=>String(x).startsWith(prefix)?Number(String(x).slice(prefix.length))||0:0))+1;}
function id_(p,n,len){return p+String(n).padStart(len,'0');}
function space_(s,n){if(s.getMaxRows()<n)s.insertRowsAfter(s.getMaxRows(),n-s.getMaxRows());}
function append_(s,rows,start){if(!rows.length)return;space_(s,start+rows.length-1);s.getRange(start,1,rows.length,rows[0].length).setValues(rows);}
function setupCanlander(){const get=db_(), ss=SpreadsheetApp.getActiveSpreadsheet(), e=get('Event Entry'), p=get('Players'), r=get('Results'), ev=get('Events'), a=get('Archetypes');
 const names=rows_(p,2).map(x=>x[1]).sort(), decks=[...new Set(rows_(r,4).map(x=>x[3]).filter(Boolean))].sort();
 function list(range,items,strict){if(items.length)range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(items,true).setAllowInvalid(!strict).build());}
 list(e.getRange('A10:A109'),names,false);ensureEntryChecks_();list(e.getRange('B10:B109'),decks,false);list(e.getRange('C10:C109'),archOptionsRC24_(activeArches_()),true);list(r.getRange('E2:E'),archOptionsRC24_(activeArches_()),false);list(e.getRange('B2'),activeSeries_(),true);list(e.getRange('B6'),['Recorded field','Recorded finishers','Partial','No results'],true);
 list(get('Player Dashboard').getRange('D2'),rows_(p,2).map(x=>x[1]+' ('+x[0]+')').sort(),true);list(get('Event Dashboard').getRange('D2'),rows_(ev,4).map(x=>x[3]+' | '+Utilities.formatDate(x[2],ss.getSpreadsheetTimeZone(),'yyyy-MM-dd')+' ('+x[0]+')'),true); r.getRange('M2:M').setNumberFormat('@');refreshMaintenanceLists_();
 // Do not modify existing dashboard formulas or visual styling.
 const data=rows_(r,16), last=lastIdRow_(r);space_(r,last);if(last>1){const fs=[];for(let i=2;i<=last;i++)fs.push([`=IF(B${i}="","",IFERROR(VLOOKUP(B${i},Events!$A$2:$C,2,FALSE),""))`,`=IF(B${i}="","",IFERROR(VLOOKUP(B${i},Events!$A$2:$C,3,FALSE),""))`,`=IF(C${i}="","",IFERROR(VLOOKUP(C${i},Players!$A$2:$B,2,FALSE),""))`,`=IF(AND(P${i}="Yes",COUNT(G${i}:I${i})=3),SUM(G${i}:I${i}),0)`,`=IF(T${i}>0,G${i},0)`,`=IF(T${i}>0,H${i},0)`,`=IF(T${i}>0,I${i},0)`]);r.getRange(2,17,fs.length,7).setFormulas(fs);r.getRange(2,18,fs.length,1).setNumberFormat('yyyy-mm-dd');}
 // Color analytics are derived only from included entries with known color labels.
 let c=ss.getSheetByName('Color Analytics')||ss.insertSheet('Color Analytics');c.clearContents();// Columns B:E keep their RC2.2 positions (ALTF4, DDM, SG, All recorded); later series are appended to the right.
 const legacy=['ALTF4','DDM','SG'],colHeads=['Color',...legacy,'All recorded',...[...seriesRules_().keys()].filter(x=>!legacy.includes(x))],lastCol=colHeads.length;c.getRange(1,1,1,lastCol).setValues([colHeads]);
 ['W','U','B','R','G','C'].forEach((x,i)=>{let row=i+2;c.getRange(row,1).setValue(x);for(let j=2;j<=lastCol;j++){let col=String.fromCharCode(64+j), extra=colHeads[j-1]==='All recorded'?'':`,Results!Q2:Q,${col}$1`;c.getRange(row,j).setFormula(`=IFERROR(COUNTIFS(Results!P2:P,"Yes",Results!F2:F,"*"&$A${row}&"*"${extra})/COUNTIFS(Results!P2:P,"Yes",Results!F2:F,"<>"${extra}),"")`);}});c.getRange(2,2,6,lastCol-1).setNumberFormat('0.0%');c.getRange('A9').setValue('Share among included entries with known colors; DDM represents recorded finishers. C is colorless notation.');
 c.getRange('A11:D11').setValues([['Color combination','Entries','Matches','Win rate']]);c.getRange('A12').setFormula('=IFERROR(SORT(UNIQUE(FILTER(Results!F2:F,Results!P2:P="Yes",Results!F2:F<>""))),"")');
 for(let i=12;i<=75;i++){c.getRange(i,2,1,3).setFormulas([[`=IF(A${i}="","",COUNTIFS(Results!F2:F,A${i},Results!P2:P,"Yes"))`,`=IF(A${i}="","",SUMIFS(Results!T2:T,Results!F2:F,A${i},Results!P2:P,"Yes"))`,`=IFERROR(SUMIFS(Results!U2:U,Results!F2:F,A${i},Results!P2:P,"Yes")/C${i},"")`]]);}c.getRange('D12:D75').setNumberFormat('0.0%');SpreadsheetApp.flush();get('Overview').autoResizeRows(4,4);if(a.getRange('E1').getValue()==='Chart color')applyArchetypeColorsRC2_();try{refreshQpStandingsRC23_();}catch(e){console.error('QP refresh: '+e.message);const q=ss.getSheetByName('QP Standings');if(q)q.getRange(1,q.getLastColumn()+2).setValue('QP refresh failed: '+e.message+' — use Canlander > Refresh QP standings.');}onOpen();}
function eventForm_(){const e=db_()('Event Entry');return {meta:e.getRange('B2:B7').getValues().flat(),records:e.getRange('A10:J109').getValues().filter(row=>row.some(x=>x!==''))};}
function playerIndex_(players,aliases){const index=new Map(),active=new Set(players.map(x=>x[0]));const add=(name,id)=>{const k=key_(name);if(!k)return;if(!index.has(k))index.set(k,new Set());index.get(k).add(id);};players.forEach(x=>add(x[1],x[0]));aliases.forEach(x=>{if(x[2]&&active.has(x[2]))add(x[1],x[2]);});return index;}
function resolvePlayer_(raw,index,players){const text=String(raw??'').trim(), label=text.match(/\((P\d+)\)$/);if(label||/^P\d+$/.test(text)){const pid=label?label[1]:text;const p=players.find(x=>x[0]===pid);if(!p)throw Error('Unknown player ID: '+pid);if(label&&key_(text.slice(0,label.index))!==key_(p[1]))throw Error('Player label does not match ID: '+pid);return pid;}const k=key_(text),ids=index.get(k);if(!k)throw Error('Every entry needs a player name.');if(ids&&ids.size>1)throw Error('Ambiguous player '+text+': '+[...ids].join(', ')+'. Enter the canonical player ID explicitly.');return ids?[...ids][0]:null;}
function buildSubmission_(form){const g=db_(),events=rows_(g('Events'),8),players=rows_(g('Players'),2),results=rows_(g('Results'),16),aliases=rows_(g('Player Aliases'),3);let [series,date,name,attendance,coverage,notes]=form.meta;const records=form.records;
 const rule=seriesRules_().get(series);if(!rule||!rule.active||!(date instanceof Date)||isNaN(date)||!COVERAGE_RC23_.includes(coverage))throw Error('Choose an active series, valid date and coverage.');if(attendance!==''&&(!Number.isInteger(attendance)||attendance<records.length||attendance<0))throw Error('Attendance must be an integer at least as large as recorded entries.');if((coverage==='No results')!==(!records.length))throw Error('Coverage must agree with whether results exist.');if(!rule.coverage.includes(coverage))throw Error(series+' allows coverage: '+rule.coverage.join(', ')+'.');
 const tz=SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone(),day=d=>Utilities.formatDate(d,tz,'yyyy-MM-dd');if(events.some(x=>x[1]===series&&x[2] instanceof Date&&day(x[2])===day(date)))throw Error('Event already exists for this series and date.');const prefix=rule.prefix,eid=id_(prefix,next_(events.map(x=>x[0]),prefix),3),index=playerIndex_(players,aliases),seen=new Set(),newPlayers=[],output=[];let pn=Math.max(next_(players.map(x=>x[0]),'P'),next_(aliases.map(x=>x[0]),'P')),rn=next_(results.map(x=>x[0]),'R');const ctx=validationContext_();
 for(const row of records){const [raw,...fields]=row;let pid=resolvePlayer_(raw,index,players.concat(newPlayers));const player=cleanName_(raw);if(!pid){pid=id_('P',pn++,3);newPlayers.push([pid,player]);index.set(key_(player),new Set([pid]));}if(seen.has(pid))throw Error('Duplicate player: '+raw+' ('+pid+')');seen.add(pid);const z=validateParticipant_([pid,...fields,'Yes'],series,null,ctx);const m=z.slice(4,7);output.push([id_('R',rn++,4),eid,...z.slice(0,10),m.every(x=>x!=='')?m.join('-'):'','Event Entry','','Yes']);}
 return {event:[eid,series,date,String(name).trim()||eid,coverage,attendance,notes,'Event Entry'],newPlayers,output};}
function submitCanlanderEvent(){submitEventRC_(null);}
function confirmRegistrationAndSubmit(){let plan,form;try{requireAuditRC_();form=eventForm_();plan=buildSubmission_(form);}catch(e){rejectAuditRC_('Submit event','','',e.message,'');SpreadsheetApp.getUi().alert('Submission stopped: '+e.message);return;}if(!plan.newPlayers.length){submitEventRC_(null);return;}const ui=SpreadsheetApp.getUi();const response=ui.alert('Confirm new player registration','Register '+plan.newPlayers.map(x=>x[1]+' ('+x[0]+')').join(', ')+' and submit this event? Check spellings first.',ui.ButtonSet.YES_NO);if(response!==ui.Button.YES)return;submitEventRC_(fingerprint_({form,plan}));}
function submitEventRC_(confirmation){const lock=LockService.getDocumentLock();lock.waitLock(30000);let committed=false,eid='',message='';try{requireAuditRC_();const g=db_(),e=g('Event Entry'),ev=g('Events'),p=g('Players'),r=g('Results'),form=eventForm_(),plan=buildSubmission_(form);eid=plan.event[0];if(plan.newPlayers.length&&confirmation!==fingerprint_({form,plan}))throw Error('New players require confirmation. Use Canlander > Register new players and submit. If the form changed, review again.');const er=ev.getLastRow()+1,pr=p.getLastRow()+1,rr=lastIdRow_(r)+1;const {event,newPlayers,output}=plan;auditJsonRC_({event,players:newPlayers,results:output.map(x=>x[0])});
 try{append_(ev,[event],er);append_(p,newPlayers,pr);if(output.length){space_(r,rr+output.length-1);r.getRange(rr,13,output.length,1).setNumberFormat('@');}append_(r,output,rr);SpreadsheetApp.flush();auditRC_('Submit event','Applied',eid,'',pluralRC2_(output.length,'result')+'; '+pluralRC2_(newPlayers.length,'new player'),null,{event,players:newPlayers,results:output.map(x=>x[0])},'','Event Entry');committed=true;}catch(err){ev.getRange(er,1,1,8).clearContent();if(newPlayers.length)p.getRange(pr,1,newPlayers.length,2).clearContent();if(output.length)r.getRange(rr,1,output.length,16).clearContent();throw err;}
 e.getRange('A10:J109').clearContent();e.getRange('B3:B5').clearContent();e.getRange('B7').clearContent();setupCanlander();message='Saved '+eid+' with '+pluralRC2_(output.length,'entry','entries')+'.';
 }catch(err){if(!committed){let ref=eid;try{const meta=eventForm_().meta;ref=ref||[meta[0],meta[2],meta[1] instanceof Date?meta[1].toISOString().slice(0,10):meta[1]].filter(Boolean).join(' · ');}catch(ignore){}rejectAuditRC_('Submit event',ref,'',err.message,'');}message=committed?'Event '+eid+' saved; refresh or check form manually: '+err.message:'Submission stopped: '+err.message;}finally{lock.releaseLock();}SpreadsheetApp.getUi().alert(message);}

function consolidation_(apply){const lock=LockService.getDocumentLock();lock.waitLock(30000);let rejected='';try{if(apply)requireAuditRC_();const get=db_(), a=get('Administration'), p=get('Players'), r=get('Results'), pa=get('Player Aliases'), da=get('Deck Aliases');let [op,source,target]=a.getRange('B2:B4').getDisplayValues().flat().map(x=>x.trim());if(op==='Merge players'){source=extractId_(source);target=extractId_(target);}if(!source||!target||source===target)throw Error('Choose two distinct values.');const players=rows_(p,2), raw=r.getRange(2,1,r.getLastRow()-1,16).getValues(), changed=[];let oldName='';if(op==='Merge players'){const old=players.find(x=>x[0]===source), keep=players.find(x=>x[0]===target);if(!old||!keep)throw Error('Both IDs must be active players.');oldName=old[1];const seen=new Set();raw.forEach((x,i)=>{if(!x[0])return;const pid=x[2]===source?target:x[2];const k=x[1]+'|'+pid;if(seen.has(k))throw Error('Conflicting records for '+k);seen.add(k);if(x[2]===source)changed.push(i+2);});}else if(op==='Merge decks'){const aliases=rows_(da,2);if(aliases.some(x=>String(x[0]).toLowerCase()===target.toLowerCase()))throw Error('Target must be a canonical deck name, not an alias.');raw.forEach((x,i)=>{if(x[0]&&x[3]===source)changed.push(i+2);});if(!changed.length)throw Error('Source deck not found.');if(!raw.some(x=>x[0]&&x[3]===target))throw Error('Target deck not found.');}else throw Error('Choose Merge players or Merge decks.');const msg=pluralRC2_(changed.length,'result row')+' reassigned; '+source+' → '+target;const field=op==='Merge players'?2:3;const aliasSheet=op==='Merge players'?pa:da,aliasWidth=op==='Merge players'?3:2;const aliasesBefore=rows_(aliasSheet,aliasWidth);const before={records:changed.map(i=>[raw[i-2][0],raw[i-2][field]]),source,target,aliases:aliasesBefore,player:op==='Merge players'?[source,oldName]:null};const aliasesAfter=aliasesBefore.map(x=>x.map((v,i)=>i===aliasWidth-1&&v===source?target:v)).concat([op==='Merge players'?[source,oldName,target]:[source,target]]);const after={records:changed.map(i=>[raw[i-2][0],target]),source,target,aliases:aliasesAfter};if(!previewToken_(a,'B5',msg,{op,before,after},apply))return;auditJsonRC_(before);auditJsonRC_(after);const aliasRecords=records_(aliasSheet,aliasWidth),aliasRow=aliasSheet.getLastRow()+1,playerGrid=op==='Merge players'?p.getRange(2,1,p.getLastRow()-1,2).getValues():null;try{changed.forEach(i=>r.getRange(i,field+1).setValue(target));aliasRecords.forEach(o=>{if(o.v[aliasWidth-1]===source)aliasSheet.getRange(o.row,aliasWidth).setValue(target);});append_(aliasSheet,[op==='Merge players'?[source,oldName,target]:[source,target]],aliasRow);if(playerGrid){const kept=playerGrid.filter(x=>x[0]!==source);kept.push(['','']);p.getRange(2,1,playerGrid.length,2).setValues(kept);}SpreadsheetApp.flush();audit41_(op,source,target,msg,before,after,'');}catch(e){changed.forEach(i=>r.getRange(i,field+1).setValue(raw[i-2][field]));aliasRecords.forEach(o=>aliasSheet.getRange(o.row,1,1,aliasWidth).setValues([o.v]));if(aliasRow<=aliasSheet.getMaxRows())aliasSheet.getRange(aliasRow,1,1,aliasWidth).clearContent();if(playerGrid)p.getRange(2,1,playerGrid.length,2).setValues(playerGrid);SpreadsheetApp.flush();throw e;}a.getRange('B5').setValue('Applied: '+msg);refreshAfterCommitRC_(a,'B5');}catch(e){const a=db_()('Administration');a.getRange('B5').setValue('Rejected: '+e.message);if(apply){const f=a.getRange('B2:B4').getDisplayValues().flat();rejectAuditRC_(f[0]||'Consolidation',f[1],f[2],e.message,'');}rejected=e.message;}finally{lock.releaseLock();}if(rejected)SpreadsheetApp.getUi().alert(rejected);}
function previewConsolidation(){consolidation_(false);}function applyConsolidation(){consolidation_(true);}

// v4.1 maintenance. The tested storage layout remains unchanged; never rewrite dashboard spills.
function lastIdRow_(s){const n=s.getLastRow();if(n<2)return 1;const a=s.getRange(2,1,n-1,1).getValues();for(let i=a.length-1;i>=0;i--)if(a[i][0]!=='' )return i+2;return 1;}
function activeArches_(){return rows_(db_()('Archetypes'),4).filter(r=>!r[1]||r[1]==='Active').map(r=>r[0]);}
// RC2.4: an entry's archetype is one name or two separated by " / ". Each counts half toward archetype
// shares (Results X:Z hold the parts and weight); match records count fully toward both for win %.
const ARCH_SEP_RC24_=' / ';
function archPartsRC24_(v){return String(v??'').split('/').map(x=>x.trim()).filter(Boolean);}
function archJoinRC24_(parts){return [...new Set(parts)].sort((a,b)=>a.localeCompare(b)).join(ARCH_SEP_RC24_);}
function archOptionsRC24_(singles){const s=[...singles].sort((a,b)=>a.localeCompare(b)),out=s.slice();for(let i=0;i<s.length;i++)for(let j=i+1;j<s.length;j++)out.push(s[i]+ARCH_SEP_RC24_+s[j]);return out;}
function extractId_(s){return String(s).match(/\(([A-Z]+-?\d+)\)$/)?.[1]||String(s).trim();}
function records_(s,n){if(s.getLastRow()<2)return [];return s.getRange(2,1,s.getLastRow()-1,n).getValues().map((v,i)=>({row:i+2,v})).filter(o=>o.v[0]!=='');}
function findId_(s,n,id){const x=records_(s,n).filter(o=>String(o.v[0])===id);if(x.length!==1)throw Error('Expected one record for '+id);return x[0];}
function list41_(range,items,strict){if(!items.length){range.clearDataValidations();return;}range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(items,true).setAllowInvalid(!strict).build());}
function refreshMaintenanceLists_(){const g=db_(),p=rows_(g('Players'),2),r=rows_(g('Results'),16),a=g('Administration'),op=a.getRange('B2').getValue();const names=p.map(x=>x[1]+' ('+x[0]+')').sort(),decks=[...new Set(r.map(x=>x[3]).filter(Boolean))].sort();list41_(a.getRange('B3:B4'),op==='Merge decks'?decks:names,false);list41_(g('Edit Records').getRange('B2'),['Result','Event','Add participant','Void event','Restore event'],true);list41_(g('Edit Records').getRange('B5'),p.map(x=>x[0]),true);list41_(g('Edit Records').getRange('B7'),archOptionsRC24_(activeArches_()),false);list41_(g('Archetype Manager').getRange('B3'),rows_(g('Archetypes'),4).map(x=>x[0]),true);list41_(g('Archetype Manager').getRange('B4'),activeArches_(),false);}
function onEdit(e){if(!e||!e.range)return;const s=e.range.getSheet(),n=s.getName(),a=e.range;if(['Player Dashboard','Event Dashboard'].includes(n)&&a.getRow()<=2&&a.getLastRow()>=2&&a.getColumn()<=4&&a.getLastColumn()>=4){try{syncSelectedArchetypeChartRC22_(n);}catch(err){console.error('Chart palette refresh: '+err.message);try{e.source.toast('Chart colors could not synchronize. Use Canlander > Apply chart palettes.','Canlander',5);}catch(ignore){}}return;}if(n==='Administration'&&a.getColumn()<=2&&a.getLastColumn()>=2&&a.getRow()<=4&&a.getLastRow()>=2){s.getRange('B5').clearContent();if(a.getRow()===2){s.getRange('B3:B4').clearContent();refreshMaintenanceLists_();}}if(n==='Edit Records'&&a.getColumn()<=2&&a.getLastColumn()>=2&&a.getRow()<=21&&a.getLastRow()>=2){s.getRange('B22').clearContent();if(a.getRow()<=3)s.getRange('B4:B20').clearContent();}if(n==='Archetype Manager'&&a.getColumn()<=2&&a.getLastColumn()>=2&&a.getRow()<=6&&a.getLastRow()>=2)s.getRange('B7').clearContent();}
const PUBLIC41_=['Start Here','Overview','QP Standings','Player Dashboard','Event Dashboard','Color Analytics','Player Lookup','Event Lookup','Results Lookup'];
function showMaintenance(){const ss=SpreadsheetApp.getActive();ss.getSheets().forEach(s=>{if(!PUBLIC41_.includes(s.getName())&&!['Display Data','Chart Data','Audit Log v4.1 backup'].includes(s.getName()))s.showSheet();});}
function hideMaintenance(){const ss=SpreadsheetApp.getActive();ss.getSheetByName('Start Here').showSheet().activate();ss.getSheets().forEach(s=>{if(!PUBLIC41_.includes(s.getName()))s.hideSheet();});}
function openEditorGuide(){const s=db_()('Editor Guide');s.showSheet().activate();}

function fingerprint_(o){return Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,JSON.stringify(o)));}
function locked41_(sheet,cell,fn,writeOp){const lock=LockService.getDocumentLock();lock.waitLock(30000);let message='';try{if(writeOp)requireAuditRC_();fn();}catch(e){const s=db_()(sheet);s.getRange(cell).setValue('Rejected: '+e.message);if(writeOp){const fields=s.getRange(sheet==='Edit Records'?'B2:B21':'B2:B6').getDisplayValues().flat();rejectAuditRC_(String(fields[0]||writeOp),fields[1]||'',sheet==='Archetype Manager'?fields[2]:'',e.message,fields[fields.length-1]||'');}message=e.message;}finally{lock.releaseLock();}if(message)SpreadsheetApp.getUi().alert(message);}
function refreshAfterCommitRC_(s,cell){try{setupCanlander();}catch(e){s.getRange(cell).setValue(String(s.getRange(cell).getValue())+'; refresh required: '+e.message);}}

function previewToken_(s,cell,msg,obj,apply){const token=fingerprint_(obj);const props=PropertiesService.getDocumentProperties();const k='preview:'+s.getName();if(!apply){props.setProperty(k,token);s.getRange(cell).setValue('Preview: '+msg);return false;}if(props.getProperty(k)!==token||!String(s.getRange(cell).getValue()).startsWith('Preview:'))throw Error('Preview the current operation before applying.');props.deleteProperty(k);return true;}
function loadRecord(){locked41_('Edit Records','B22',()=>loadRecordFieldsRC2_());}
function loadRecordFieldsRC2_(){const g=db_(),s=g('Edit Records'),[op,ref]=s.getRange('B2:B3').getDisplayValues().flat();const id=extractId_(ref);s.getRange('B4:B20').clearContent();s.getRange('B22').clearContent();if(op==='Result'){const x=findId_(g('Results'),16,id).v;s.getRange('B4:B15').setValues([[id],...[x[2],x[3],x[4],x[5],x[6],x[7],x[8],x[9],x[10],x[11],x[15]].map(v=>[v])]);}else if(['Event','Void event','Restore event','Add participant'].includes(op)){const x=findId_(g('Events'),8,id).v;s.getRange('B4').setValue(id);s.getRange('B16:B20').setValues([[x[2]],[x[3]],[x[5]],[x[4]],[x[6]]]);if(op==='Add participant')s.getRange('B15').setValue('Yes');}else throw Error('Choose an operation.');s.getRange('B16').setNumberFormat('yyyy-mm-dd');s.getRange('B22').setValue('Loaded '+id);}
// RC2.3: series rules live on the Series sheet, so a new series is a data change rather than a code change.
// Existing series keep their RC2.2 behaviour, except that DDM may now use Recorded field (full Swiss records).
const SERIES_HEADERS_RC23_=['Series ID','Name','Reporting','ID prefix','Status','Match record','Placement','Allowed coverage'];
const SERIES_DEFAULTS_RC23_=Object.freeze({
 ALTF4:['ALT-','Active','Required','Optional','Recorded field, Recorded finishers, Partial'],
 DDM:['DDM-','Active','Optional','Required','Recorded field, Recorded finishers, Partial'],
 SG:['SG-','Active','Optional','Optional','Recorded field, Recorded finishers, Partial, No results'],
 YE:['YE-','Active','Required','Required','Recorded field, Partial']});
const SERIES_NEW_RC23_=[['YE','Year End Championship','Swiss + top 8; annual']];
const COVERAGE_RC23_=['Recorded field','Recorded finishers','Partial','No results'];
function parseSeriesRulesRC23_(rows){
 const map=new Map(),prefixes=new Set();
 for(const r of rows){
  const id=String(r[0]).trim(),prefix=String(r[3]).trim(),status=String(r[4]).trim()||'Active',coverage=String(r[7]).split(',').map(x=>x.trim()).filter(Boolean);
  if(!/^[A-Z0-9]+$/.test(id))throw Error('Series ID must be capital letters/digits: '+id);
  if(map.has(id))throw Error('Duplicate series '+id);
  if(!/^[A-Z]+-$/.test(prefix)||prefixes.has(prefix))throw Error('Series '+id+' needs a unique ID prefix such as YE-.');
  if(!['Active','Retired'].includes(status))throw Error('Series '+id+' status must be Active or Retired.');
  if(!['Required','Optional'].includes(r[5])||!['Required','Optional'].includes(r[6]))throw Error('Series '+id+': Match record and Placement must be Required or Optional.');
  if(!coverage.length||coverage.some(c=>!COVERAGE_RC23_.includes(c)))throw Error('Series '+id+': Allowed coverage must list values from '+COVERAGE_RC23_.join(', ')+'.');
  prefixes.add(prefix);map.set(id,{id,name:String(r[1]).trim()||id,prefix,active:status==='Active',match:r[5],placement:r[6],coverage});
 }
 if(!map.size)throw Error('No series are defined.');
 return map;
}
function seriesRules_(){const s=db_()('Series');if(JSON.stringify(s.getRange(1,1,1,8).getValues()[0])!==JSON.stringify(SERIES_HEADERS_RC23_))throw Error('Series rules are not set up. Run Canlander > Initialize RC2.');return parseSeriesRulesRC23_(rows_(s,8));}
function seriesRule_(rules,id){const r=rules&&rules.get(id);if(!r)throw Error('Unknown series: '+id);return r;}
function activeSeries_(){return [...seriesRules_().values()].filter(r=>r.active).map(r=>r.id);}
function initializeSeriesRC23_(){
 const s=db_()('Series'),header=s.getRange(1,1,1,8).getValues()[0];
 if(JSON.stringify(header)===JSON.stringify(SERIES_HEADERS_RC23_)){seriesRules_();return false;}
 if(JSON.stringify(header.slice(0,3))!==JSON.stringify(SERIES_HEADERS_RC23_.slice(0,3))||header.slice(3).some(v=>v!==''))throw Error('Unexpected Series headers; review before initialization.');
 if(s.getRange(1,4,s.getMaxRows(),5).getValues().some(r=>r.some(v=>v!=='')))throw Error('Series columns D:H already hold data; review before initialization.');
 const existing=records_(s,3);
 for(const o of existing)if(!SERIES_DEFAULTS_RC23_[String(o.v[0]).trim()])throw Error('Series '+o.v[0]+' has no default rules; add columns D:H by hand.');
 const additions=SERIES_NEW_RC23_.filter(n=>!existing.some(o=>String(o.v[0]).trim()===n[0]));
 const planned=existing.map(o=>[...o.v,...SERIES_DEFAULTS_RC23_[String(o.v[0]).trim()]]).concat(additions.map(n=>[...n,...SERIES_DEFAULTS_RC23_[n[0]]]));
 parseSeriesRulesRC23_(planned);
 const before=existing.map(o=>o.v),firstNew=s.getLastRow()+1;
 try{
  s.getRange(1,1,1,8).setValues([SERIES_HEADERS_RC23_]);s.getRange('A1').copyFormatToRange(s,4,8,1,1);
  existing.forEach(o=>s.getRange(o.row,4,1,5).setValues([SERIES_DEFAULTS_RC23_[String(o.v[0]).trim()]]));
  append_(s,additions.map(n=>[...n,...SERIES_DEFAULTS_RC23_[n[0]]]),firstNew);
  const n=s.getMaxRows()-1,pick=items=>SpreadsheetApp.newDataValidation().requireValueInList(items,true).setAllowInvalid(false).build();
  s.getRange(2,5,n,1).setDataValidation(pick(['Active','Retired']));s.getRange(2,6,n,2).setDataValidation(pick(['Required','Optional']));
  s.getRange('H1').setNote('Comma-separated list from: '+COVERAGE_RC23_.join(', ')+'. Historical coverage values on existing events are kept.');
  SpreadsheetApp.flush();seriesRules_();
  audit41_('Initialize series rules','Series','',pluralRC2_(existing.length,'series','series')+' given rules; added '+(additions.map(x=>x[0]).join(', ')||'none'),before,planned,'RC2.3 installation');
 }catch(e){s.getRange(1,4,s.getMaxRows(),5).clearContent();if(additions.length)s.getRange(firstNew,1,additions.length,3).clearContent();SpreadsheetApp.flush();throw e;}
 return true;
}
function validationContext_(){const g=db_();return {series:seriesRules_(),active:new Set(activeArches_()),registered:new Set(rows_(g('Archetypes'),4).map(x=>x[0])),deckAliases:new Map(rows_(g('Deck Aliases'),2).map(x=>[String(x[0]).trim().toLowerCase(),x[1]]))};}

function validateParticipant_(fields,series,old,ctx){
  let [pid,deck,arch,colors,w,l,d,lo,hi,url,include]=fields;
  const rule=seriesRule_(ctx.series,series);

  deck=String(deck??'').trim();
  deck=deck?ctx.deckAliases.get(deck.toLowerCase())||deck:'';
  if(deck.startsWith('='))throw Error('Deck must be plain text.');

  arch=String(arch??'').trim();
  if(arch){
    const parts=archPartsRC24_(arch),oldParts=old?archPartsRC24_(old[4]):[];
    if(parts.length>2||new Set(parts).size!==parts.length)
      throw Error('Use one archetype, or two different archetypes separated by " / ".');
    for(const p of parts)
      if(!ctx.active.has(p)&&!(oldParts.includes(p)&&ctx.registered.has(p)))
        throw Error('Choose an active archetype ('+p+' is not one).');
    arch=archJoinRC24_(parts);
  }

  const t=String(colors??'').toUpperCase().replace(/[\s,]/g,'');
  if(!/^[WUBRGC]*$/.test(t))throw Error('Invalid colors.');
  colors=[...'WUBRGC'].filter(x=>t.includes(x)).join(', ');

  const m=[w,l,d],pl=[lo,hi];
  const ints=(a,min)=>a.every(x=>Number.isInteger(x)&&x>=min);

  if(!['Yes','No'].includes(include))
    throw Error('Choose Yes or No for Include?.');

  // Match statistics and placement must be complete when supplied. Whether
  // each is mandatory comes from the Series sheet, and applies to included
  // entries only (excluded historical rows may be incomplete).
  if(include==='Yes'&&rule.match==='Required'&&m.every(x=>x===''))
    throw Error(rule.id+' requires W/L/D for every included entry.');

  if(m.some(x=>x!== '')&&!ints(m,0))
    throw Error('Enter complete nonnegative W/L/D, or leave all three blank.');

  const hasPlacement=pl.some(x=>x!=='');

  if(include==='Yes'&&rule.placement==='Required'&&!hasPlacement)
    throw Error(rule.id+' requires a placement range.');

  if(hasPlacement&&(!ints(pl,1)||hi<lo))
    throw Error('Enter a valid complete placement range, or leave both blank.');

  if(url&&(!old||url!==old[11])&&!/^https?:\/\/[^\s]+$/i.test(String(url)))
    throw Error('Decklist must be a valid HTTP(S) URL.');

  return [pid,deck,arch,colors,w,l,d,lo,hi,url,include];
}

function resultValues41_(fields,series,old){const g=db_();fields=fields.slice();fields[0]=extractId_(fields[0]);findId_(g('Players'),2,fields[0]);return validateParticipant_(fields,series,old,validationContext_());}

function correction_(apply){locked41_('Edit Records','B22',()=>{const g=db_(),s=g('Edit Records'),r=g('Results'),ev=g('Events');const f=s.getRange('B2:B21').getValues().flat();const [op,ref,loaded]=f;const id=extractId_(ref),reason=String(f[19]).trim();if(id!==loaded||!id)throw Error('Load the selected record first.');if(!reason)throw Error('A reason is required.');let before,after,run,undo,msg;const all=records_(r,16);
if(op==='Result'||op==='Add participant'){const existing=op==='Result'?findId_(r,16,id):null;const eid=existing?existing.v[1]:id;const event=findId_(ev,8,eid).v;if(op==='Add participant'&&['No results','Voided','Incomplete — excluded'].includes(event[4]))throw Error('Change event coverage before adding a participant.');const z=resultValues41_(f.slice(3,14),event[1],existing&&existing.v);if(z[10]==='Yes'&&['Voided','No results','Incomplete — excluded'].includes(event[4]))throw Error('Cannot include results for a voided, no-results or incomplete-excluded event.');if(all.some(o=>o.v[1]===eid&&o.v[2]===z[0]&&(!existing||o.row!==existing.row)))throw Error('Player already has a result for this event.');if(!existing&&event[5]!==''&&all.filter(o=>o.v[1]===eid).length>=event[5])throw Error('Increase event attendance before adding a participant.');before=existing?existing.v:null;after=existing?existing.v.slice():[id_('R',next_(all.map(o=>o.v[0]),'R'),4),eid,'','','','','','','','','','','','Historical correction','','Yes'];after.splice(2,10,...z.slice(0,10));after[15]=z[10];if(!existing)after[12]=z.slice(4,7).every(v=>v!=='')?z.slice(4,7).join('-'):'';msg=(existing?'Correct '+id:'Add '+after[0]+' to '+eid);const row=existing?existing.row:lastIdRow_(r)+1;run=()=>{space_(r,row);r.getRange(row,13).setNumberFormat('@');r.getRange(row,1,1,16).setValues([after]);};undo=()=>{if(existing)r.getRange(row,1,1,16).setValues([before]);else if(row<=r.getMaxRows())r.getRange(row,1,1,16).clearContent();};}
else if(op==='Restore event'){const x=findId_(ev,8,id),participants=all.filter(o=>o.v[1]===id);before={event:x.v,results:participants.map(o=>[o.v[0],o.v[15]])};after=restorePlanRC_(id,before,participants.map(o=>o.v));msg='Restore '+id+' ('+pluralRC2_(after.results.filter(z=>z[1]==='Yes').length,'included result')+')';run=()=>writeEventSnapshotRC_(ev,r,x,participants,after,before);undo=()=>writeEventSnapshotRC_(ev,r,x,participants,before,after);}
else if(op==='Event'||op==='Void event'){const x=findId_(ev,8,id);const participants=all.filter(o=>o.v[1]===id);before={event:x.v,results:participants.map(o=>[o.v[0],o.v[15]])};const y=x.v.slice();if(x.v[4]==='Voided')throw Error('Event is voided. Use Restore event.');if(op==='Event'){const [date,name,attendance,coverage,notes]=f.slice(14,19);if(!(date instanceof Date)||isNaN(date))throw Error('Valid event date required.');if(attendance!==''&&(!Number.isInteger(attendance)||attendance<participants.length))throw Error('Attendance cannot be below recorded entries.');if(!['Recorded field','Recorded finishers','Partial','No results'].includes(coverage)&&!(coverage===x.v[4]&&['Unknown','Incomplete — excluded'].includes(coverage)))throw Error('Invalid coverage. Historical coverage may be retained but not newly assigned.');if(['No results','Incomplete — excluded'].includes(coverage)&&participants.some(o=>o.v[15]==='Yes'))throw Error('Included results exist.');const seriesRule=seriesRule_(seriesRules_(),y[1]);if(coverage!==x.v[4]&&!seriesRule.coverage.includes(coverage))throw Error(y[1]+' allows coverage: '+seriesRule.coverage.join(', ')+'.');const tz=SpreadsheetApp.getActive().getSpreadsheetTimeZone();const day=d=>Utilities.formatDate(d,tz,'yyyy-MM-dd');if(rows_(ev,8).some(a=>a[0]!==id&&a[1]===y[1]&&a[2] instanceof Date&&day(a[2])===day(date)))throw Error('Series/date already exists.');y[2]=date;y[3]=String(name).trim()||id;y[4]=coverage;y[5]=attendance;y[6]=notes;}else{y[4]='Voided';y[6]=[y[6],reason].filter(Boolean).join(' | ');}after={event:y,results:participants.map(o=>[o.v[0],op==='Void event'?'No':o.v[15]])};msg=op+' '+id+' ('+pluralRC2_(participants.length,'linked result')+')';run=()=>writeEventSnapshotRC_(ev,r,x,participants,after,before);undo=()=>writeEventSnapshotRC_(ev,r,x,participants,before,after);}else throw Error('Invalid operation.');if(!previewToken_(s,'B22',msg,{op,id,before,after,reason},apply))return;auditJsonRC_(before);auditJsonRC_(after);try{run();SpreadsheetApp.flush();audit41_(op,id,'',msg,before,after,reason);}catch(e){try{undo();SpreadsheetApp.flush();}catch(rollback){throw Error('Recovery required: '+e.message+'; rollback failed: '+rollback.message);}throw e;}const appliedStatus='Applied: '+msg;try{if(op==='Add participant'){s.getRange('B2').setValue('Result');s.getRange('B3').setValue(after[0]);}loadRecordFieldsRC2_();s.getRange('B21').clearContent();s.getRange('B22').setValue(appliedStatus);}catch(e){s.getRange('B22').setValue(appliedStatus+'; reload required: '+e.message);}SpreadsheetApp.flush();refreshAfterCommitRC_(s,'B22');},apply?'Correction':null);}
function previewCorrection(){correction_(false);}function applyCorrection(){correction_(true);}
function archetype_(apply){locked41_('Archetype Manager','B7',()=>{const g=db_(),s=g('Archetype Manager'),a=g('Archetypes'),r=g('Results');let [op,source,target,description,reason]=s.getRange('B2:B6').getDisplayValues().flat().map(x=>x.trim());if(!reason)throw Error('A reason is required.');const registry=records_(a,5),old=registry.find(o=>o.v[0]===source),dest=registry.find(o=>String(o.v[0]).toLowerCase()===target.toLowerCase());const active=o=>o&&(!o.v[1]||o.v[1]==='Active');if(['Add','Rename'].includes(op)&&registry.length>=99)throw Error('Archetype chart capacity is 99 registry rows; expand chart source ranges before adding more.');if(op==='Add'){if(!target||dest)throw Error('Enter a unique new archetype.');}else{if(!active(old))throw Error('Choose an active source.');if(op==='Rename'&&(!target||dest))throw Error('Enter a unique new name.');if(op==='Merge'&&(!active(dest)||dest.row===old.row))throw Error('Choose a distinct active target.');if(!['Rename','Merge','Retire'].includes(op))throw Error('Invalid operation.');}const affected=records_(r,16).filter(o=>op!=='Add'&&archPartsRC24_(o.v[4]).includes(source)),renamed=o=>archJoinRC24_(archPartsRC24_(o.v[4]).map(a=>a===source?target:a));const msg=op+' '+(op==='Add'?target:source)+(op==='Rename'||op==='Merge'?' → '+target:'')+'; '+pluralRC2_(op==='Retire'?0:affected.length,'record')+' reclassified';const before={registry:old?old.v:null,records:affected.map(o=>o.v[0])};const newColor=op==='Rename'?(old.v[4]||archetypeColorRC2_(source)):archetypeColorRC2_(target);const after={operation:op,target,description,chartColor:op==='Add'||op==='Rename'?newColor:null,sourceStatus:op==='Add'?null:'Retired',canonical:op==='Rename'||op==='Merge'?target:null,records:affected.map(o=>[o.v[0],op==='Retire'?o.v[4]:renamed(o)])};if(!previewToken_(s,'B7',msg,{before,after,reason},apply))return;auditJsonRC_(before);auditJsonRC_(after);const added=op==='Add'||op==='Rename',addedRow=a.getLastRow()+1;try{if(added)append_(a,[[target,'Active',description,'',newColor]],addedRow);if(op!=='Add'){a.getRange(old.row,2).setValue('Retired');if(op!=='Retire'){a.getRange(old.row,4).setValue(target);affected.forEach(o=>r.getRange(o.row,5).setValue(renamed(o)));}}SpreadsheetApp.flush();audit41_('Archetype '+op,source,target,msg,before,after,reason);}catch(e){if(added&&addedRow<=a.getMaxRows())a.getRange(addedRow,1,1,5).clearContent();if(old&&op!=='Add')a.getRange(old.row,1,1,5).setValues([old.v]);affected.forEach(o=>r.getRange(o.row,5).setValue(o.v[4]));SpreadsheetApp.flush();throw e;}s.getRange('B7').setValue('Applied: '+msg);refreshAfterCommitRC_(s,'B7');},apply?'Archetype change':null);}
function previewArchetype(){archetype_(false);}function applyArchetype(){archetype_(true);}
// RC1: audit schema, migration, validation, and recovery. Original database columns are unchanged.
const AUDIT_RC_HEADERS_=['Timestamp','Operation','Outcome','Affected record','Change summary','Reason','Editor (if available)','Source ID','Target ID','Before snapshot','After snapshot','Technical details'];
const AUDIT_LEGACY_HEADERS_=['Timestamp','Operation','Source','Target','Details','Before','After','Reason'];
function requireAuditRC_(){const s=db_()('Audit Log');if(JSON.stringify(s.getRange(1,1,1,12).getValues()[0])!==JSON.stringify(AUDIT_RC_HEADERS_))throw Error('Run Canlander > Initialize RC2 before committing changes.');return s;}
function auditTextRC_(v){const s=String(v??'');return s.startsWith('=')?"'"+s:s;}
function auditJsonRC_(v){const s=JSON.stringify(v===undefined?null:v);if(s.length>49000)throw Error('Audit snapshot exceeds cell capacity; split the operation.');return s;}
function auditDescriptionRC_(op,source,target,fallback,before,after){const label=[source,target].filter(Boolean).join(' → '),text=v=>v===''||v===null||v===undefined?'(blank)':v instanceof Date?v.toISOString().slice(0,10):String(v),diff=(a,b,fields)=>fields.filter(([i])=>JSON.stringify(a[i])!==JSON.stringify(b[i])).map(([i,name])=>name+': '+text(a[i])+' → '+text(b[i]));let affected=label,summary=fallback;const result=Array.isArray(after)&&after.length===16?after:Array.isArray(before)&&before.length===16?before:null;if(result&&['Result','Add participant'].includes(op)){affected=[result[0],result[1],result[3]].filter(Boolean).join(' · ');if(Array.isArray(before)&&Array.isArray(after)){const changes=diff(before,after,[[2,'Player ID'],[3,'Deck'],[4,'Archetype'],[5,'Colors'],[11,'Decklist'],[15,'Include']]);if(JSON.stringify(before.slice(6,9))!==JSON.stringify(after.slice(6,9)))changes.push('W-L-D: '+before.slice(6,9).join('-')+' → '+after.slice(6,9).join('-'));if(JSON.stringify(before.slice(9,11))!==JSON.stringify(after.slice(9,11)))changes.push('Placement: '+before.slice(9,11).join('–')+' → '+after.slice(9,11).join('–'));if(changes.length)summary=changes.join('; ');}else if(op==='Add participant')summary='Added '+result[3]+' ('+result[2]+') to '+result[1];}
 if(after?.event&&Array.isArray(after.event)){affected=[after.event[0],after.event[3]].filter(Boolean).join(' · ');if(before?.event&&Array.isArray(before.event)){const changes=diff(before.event,after.event,[[2,'Date'],[3,'Event name'],[4,'Coverage'],[5,'Attendance'],[6,'Notes']]);const old=new Map(before.results||[]),count=(after.results||[]).filter(x=>old.get(x[0])!==x[1]).length;if(count)changes.push(pluralRC2_(count,'inclusion flag')+' changed');if(changes.length)summary=changes.join('; ');}}
 return {affected,summary};}
function auditRC_(op,outcome,source,target,summary,before,after,reason,details){const s=requireAuditRC_();let editor='';try{editor=Session.getActiveUser().getEmail()||'';}catch(e){}const view=outcome==='Applied'?auditDescriptionRC_(op,source,target,summary,before,after):{affected:[source,target].filter(Boolean).join(' → '),summary};const row=[new Date(),op,outcome,view.affected,view.summary,reason,editor,source,target,auditJsonRC_(before),auditJsonRC_(after),[details,view.summary!==summary?'Original summary: '+summary:''].filter(Boolean).join(' | ')];s.appendRow(row.map((x,i)=>i===0?x:auditTextRC_(x)));}
function audit41_(op,source,target,details,before,after,reason){auditRC_(op,'Applied',source,target,details,before,after,reason,'');}
function rejectAuditRC_(op,source,target,message,reason){try{auditRC_(op,'Rejected',source,target,message,null,null,reason,'Attempted write; no intended commit');}catch(e){console.error('Unable to record rejected operation: '+e.message);}}
function legacyAuditRowRC_(r){const parse=v=>{try{return JSON.parse(v);}catch(e){return null;}};const view=auditDescriptionRC_(r[1],r[2],r[3],r[4],parse(r[5]),parse(r[6]));return [r[0],r[1],'Applied',view.affected,view.summary,r[7],'',r[2],r[3],r[5],r[6],['Migrated from v4.1; historical outcome inferred',view.summary!==r[4]?'Original summary: '+r[4]:''].filter(Boolean).join(' | ')];}
// Legacy logs contain a mixture of native dates and ISO date-only text. Compare
// calendar-equivalent timestamps, but require exact values in every other column.
const AUDIT_DATE_ONLY_NOTE_='Original timestamp was date-only; time unknown.';
function auditDateOnlyRC_(v){return typeof v==='string'&&/^\d{4}-\d{2}-\d{2}$/.test(v);}
function auditStampRC_(v,tz){
 if(v instanceof Date&&!isNaN(v.getTime()))return new Date(v.getTime());
 if(auditDateOnlyRC_(v)){const d=Utilities.parseDate(v,tz,'yyyy-MM-dd');if(d instanceof Date&&!isNaN(d.getTime())&&Utilities.formatDate(d,tz,'yyyy-MM-dd')===v)return d;}
 throw Error('Invalid audit timestamp. Inspect the legacy log before migration.');
}
function auditGridMismatchRC_(expected,actual,tz){
 if(expected.length!==actual.length)return 'row count differs';
 for(let i=0;i<expected.length;i++){
  if(expected[i].length!==actual[i].length)return 'row '+(i+1)+' column count differs';
  for(let j=0;j<expected[i].length;j++){
   const a=expected[i][j],b=actual[i][j];
   if(i>0&&j===0){try{if(Math.abs(auditStampRC_(a,tz).getTime()-auditStampRC_(b,tz).getTime())<=1)continue;}catch(e){return 'row '+(i+1)+' column A has an invalid timestamp';}}
   else if(JSON.stringify(a)===JSON.stringify(b))continue;
   return 'row '+(i+1)+' column '+String.fromCharCode(65+j)+' differs';
  }
 }
 return '';
}
function prepareAuditMigrationRC_(legacy,tz){
 if(!legacy.length||JSON.stringify(legacy[0])!==JSON.stringify(AUDIT_LEGACY_HEADERS_))throw Error('Unexpected legacy Audit Log headers. Nothing migrated.');
 return [AUDIT_RC_HEADERS_,...legacy.slice(1).map(r=>{
  if(r.length!==8)throw Error('Unexpected legacy Audit Log row width.');
  if(r.slice(1).some(v=>typeof v!=='string'))throw Error('Unexpected non-text legacy audit field. Review the backup before migration.');
  const row=legacyAuditRowRC_(r);row[0]=auditStampRC_(r[0],tz);
  if(auditDateOnlyRC_(r[0]))row[11]+=' | '+AUDIT_DATE_ONLY_NOTE_;
  return row;
 })];
}
function initializeReleaseCandidate(){
 const ss=SpreadsheetApp.getActiveSpreadsheet(),s=db_()('Audit Log'),lock=LockService.getDocumentLock();lock.waitLock(30000);let msg='';
 try{
  const tz=ss.getSpreadsheetTimeZone(),header=s.getRange(1,1,1,12).getValues()[0];
  if(JSON.stringify(header)!==JSON.stringify(AUDIT_RC_HEADERS_)){
   if(JSON.stringify(header.slice(0,8))!==JSON.stringify(AUDIT_LEGACY_HEADERS_))throw Error('Unexpected Audit Log headers. Nothing migrated.');
   const n=s.getLastRow(),live=s.getRange(1,1,n,12).getValues();
   if(live.some(r=>r.slice(8).some(v=>v!=='')))throw Error('Unexpected extra Audit Log columns. Nothing migrated.');
   const original=live.map(r=>r.slice(0,8)),backupName='Audit Log v4.1 backup';let backup=ss.getSheetByName(backupName);
   if(!backup){backup=s.copyTo(ss).setName(backupName);backup.hideSheet();}
   if(backup.getLastRow()!==n)throw Error('Existing audit backup row count differs from the legacy log. Review manually.');
   const saved=backup.getRange(1,1,n,8).getValues(),difference=auditGridMismatchRC_(saved,original,tz);
   if(difference)throw Error('Existing audit backup differs from current legacy log: '+difference+'. Review manually.');
   // The existing backup retains the original text dates even after an RC1 rollback.
   const migrated=prepareAuditMigrationRC_(saved,tz);
   try{
    if(n>1){s.getRange(2,1,n-1,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');s.getRange(2,2,n-1,11).setNumberFormat('@');}
    s.getRange(1,1,n,12).setValues(migrated.map((r,i)=>i===0?r:r.map((v,j)=>j===0?v:auditTextRC_(v))));
    SpreadsheetApp.flush();
    const mismatch=auditGridMismatchRC_(migrated,s.getRange(1,1,n,12).getValues(),tz);
    if(mismatch)throw Error('Audit migration readback mismatch: '+mismatch+'.');
   }catch(e){
    // Copy native values and formats from the untouched backup, avoiding a second coercion.
    try{backup.getRange(1,1,n,12).copyTo(s.getRange(1,1,n,12));SpreadsheetApp.flush();const mismatch=auditGridMismatchRC_(saved,s.getRange(1,1,n,8).getValues(),tz);if(mismatch)throw Error(mismatch);if(s.getRange(1,9,n,4).getValues().some(r=>r.some(v=>v!=='')))throw Error('Unexpected data in legacy technical columns');}catch(rollback){throw Error('Migration stopped; backup retained. Rollback requires review: '+rollback.message+'. Original error: '+e.message);}
    throw e;
   }
  }
  formatAuditRC_(s);const seriesAdded=initializeSeriesRC23_();initializeChartRegistryRC2_();setupCanlander();applyMTGChartColorsRC2_();msg='RC2.3 initialized. '+(seriesAdded?'Series rules added to the Series sheet (including Year End). ':'Series rules already present. ')+'Original audit history retained; backup preserved. Refresh the browser if the menu is not visible.';
 }catch(e){msg='Initialization stopped: '+e.message;}finally{lock.releaseLock();}SpreadsheetApp.getUi().alert(msg);
}
function formatAuditRC_(s){const n=s.getMaxRows();s.setFrozenRows(1);s.getRange('A1:L1').setBackground('#3F4656').setFontColor('#FFFFFF').setFontWeight('bold').setWrap(true);s.getRange(2,1,n-1,1).setNumberFormat('yyyy-mm-dd hh:mm:ss');s.getRange(2,2,n-1,11).setNumberFormat('@');const last=s.getLastRow();if(last>1)s.getRange(2,12,last-1,1).getValues().forEach((row,i)=>{if(String(row[0]).includes(AUDIT_DATE_ONLY_NOTE_))s.getRange(i+2,1).setNumberFormat('yyyy-mm-dd');});s.getRange(2,4,n-1,4).setWrap(true);[175,175,110,190,350,330,190,125,125,400,400,300].forEach((w,i)=>s.setColumnWidth(i+1,w));if(s.getColumnGroupDepth(8)===0)s.getRange('H:L').shiftColumnGroupDepth(1);const group=s.getColumnGroup(8,1);if(group)group.collapse();const statuses=[['Applied','#E3EFE5','#315B3C'],['Passed','#E3EFE5','#315B3C'],['Rejected','#F5E3DF','#933D30'],['Failed','#F5E3DF','#933D30'],['Warnings','#FFF0D9','#805819']];const old=s.getConditionalFormatRules().filter(r=>!r.getRanges().some(a=>a.getColumn()===3&&a.getNumColumns()===1));s.setConditionalFormatRules(old.concat(statuses.map(([value,bg,fg])=>SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(value).setBackground(bg).setFontColor(fg).setRanges([s.getRange(2,3,n-1,1)]).build())));}

function ensureEntryChecks_(){
  const s=db_()('Event Entry');
  const fs=[];

  for(let i=10;i<=109;i++){
    fs.push([`=IF(COUNTA(A${i}:J${i})=0,"",IF(A${i}="","Need player",IF(AND(COUNT(E${i}:G${i})>0,COUNT(E${i}:G${i})<>3),"Complete W-L-D",IF(AND(COUNT(H${i}:I${i})>0,COUNT(H${i}:I${i})<>2),"Complete placement",IF(COUNTIF($A$10:$A$109,A${i})>1,"Duplicate player","Check on submit"))))))`]);
  }

  s.getRange('K10:K109').setFormulas(fs);
}

function restorePlanRC_(id,current,participants){if(current.event[4]!=='Voided')throw Error('Only voided events can be restored.');const logs=rows_(requireAuditRC_(),12).filter(x=>x[1]==='Void event'&&x[2]==='Applied'&&x[7]===id);if(!logs.length)throw Error('No pre-void audit snapshot found; restore manually after review.');const log=logs[logs.length-1];let before,after;try{before=JSON.parse(log[9]);after=JSON.parse(log[10]);}catch(e){throw Error('Void audit snapshot is unreadable.');}return restoreFromSnapshotRC_(id,current,participants,before,after,validationContext_(),rows_(db_()('Players'),2));}
function restoreFromSnapshotRC_(id,current,participants,before,after,ctx,players){if(!before||!after||!Array.isArray(before.event)||!Array.isArray(after.event)||!Array.isArray(before.results)||!Array.isArray(after.results)||before.event[0]!==id||after.event[0]!==id||after.event[4]!=='Voided'||before.event[4]==='Voided')throw Error('Invalid pre-void snapshot.');if(JSON.stringify(current.event)!==JSON.stringify(after.event))throw Error('Voided event metadata has changed since voiding; review before recovery.');const flags=new Map(before.results),expected=new Map(after.results);if(flags.size!==before.results.length||expected.size!==after.results.length||flags.size!==current.results.length||expected.size!==current.results.length||current.results.some(([rid,f])=>!flags.has(rid)||expected.get(rid)!==f||f!=='No')||participants.length!==flags.size)throw Error('Linked results changed since voiding; review before recovery.');const seen=new Set(),pmap=new Map(players.map(x=>[x[0],x[1]]));for(const x of participants){if(!flags.has(x[0])||!['Yes','No'].includes(flags.get(x[0])))throw Error('Invalid inclusion snapshot.');if(flags.get(x[0])==='Yes'){if(['Voided','No results','Incomplete — excluded'].includes(before.event[4]))throw Error('Prior coverage disallows included results.');if(!pmap.has(x[2]))throw Error('Missing player '+x[2]);const k=key_(pmap.get(x[2]));if(seen.has(k))throw Error('Potential duplicate player in restored event: '+pmap.get(x[2]));seen.add(k);validateParticipant_([...x.slice(2,12),'Yes'],before.event[1],x,ctx);}}const y=before.event.slice();y[2]=new Date(y[2]);if(isNaN(y[2]))throw Error('Invalid prior date.');return {event:y,results:current.results.map(([rid])=>[rid,flags.get(rid)])};}
function writeEventSnapshotRC_(ev,r,x,participants,after,before){const flags=new Map(after.results),prior=new Map(before.results);try{ev.getRange(x.row,1,1,8).setValues([after.event]);participants.forEach(o=>r.getRange(o.row,16).setValue(flags.get(o.v[0])));SpreadsheetApp.flush();}catch(e){ev.getRange(x.row,1,1,8).setValues([before.event]);participants.forEach(o=>r.getRange(o.row,16).setValue(prior.get(o.v[0])));throw e;}}
function validationReportRC_(p,e,r,arches,aliases,seriesMap){const errors=[],warnings=[],info=[];const unique=(a,label)=>{const s=new Set();a.forEach(v=>{if(!v||s.has(v))errors.push('Missing or duplicate '+label+': '+v);s.add(v);});return s;};const ps=unique(p.map(x=>x[0]),'player ID'),es=unique(e.map(x=>x[0]),'event ID');unique(r.map(x=>x[0]),'result ID');unique(r.map(x=>x[1]+' / '+x[2]),'event/player');const emap=new Map(e.map(x=>[x[0],x])),registry=new Map(arches.map(x=>[x[0],x[1]])),keys=playerIndex_(p,aliases);for(const [k,ids] of keys)if(ids.size>1)warnings.push('Potential duplicate identity '+k+': '+[...ids].join(', '));for(const a of aliases)if(a[2]&&!ps.has(a[2]))errors.push('Orphan player alias '+a[0]);let retired=0,excluded=0;const ints=(a,min)=>a.every(x=>Number.isInteger(x)&&x>=min);const linked=new Map();for(const x of r){const id=x[0],event=emap.get(x[1]),included=x[15]==='Yes';if(!ps.has(x[2])||!es.has(x[1]))errors.push('Orphan '+id);if(!['Yes','No'].includes(x[15]))errors.push('Invalid inclusion '+id);if(!included)excluded++;if(event){linked.set(event[0],(linked.get(event[0])||0)+1);if(included&&['Voided','No results','Incomplete — excluded'].includes(event[4]))errors.push('Included result in '+event[4]+' event: '+id);}if(!String(x[3]??'').trim())(included?errors:warnings).push('Missing deck '+id);const ap=archPartsRC24_(x[4]);if(!ap.length||ap.length>2||ap.some(a=>!registry.has(a)))(included?errors:warnings).push('Missing/unknown archetype '+id);else if(included&&ap.some(a=>registry.get(a)==='Retired'))retired++;const t=String(x[5]).replace(/[ ,]/g,'');if([...'WUBRGC'].filter(c=>t.includes(c)).join('')!==t)(included?errors:warnings).push('Noncanonical colors '+id);const m=x.slice(6,9),pl=x.slice(9,11),series=event?.[1];
const hasMatch=m.some(v=>String(v??'').trim()!==''),rule=seriesMap.get(series);
if((rule?.match==='Required'||hasMatch)&&!ints(m,0))
  (included?errors:event?.[4]==='Incomplete — excluded'&&x[15]==='No'?info:warnings).push('Invalid/incomplete match record '+id);if((rule?.placement==='Required'||pl.some(v=>v!==''))&&(!ints(pl,1)||pl[1]<pl[0]))(included?errors:warnings).push('Invalid placement '+id);if(x[11]&&!/^https?:\/\/[^\s]+$/i.test(String(x[11])))warnings.push('Legacy/non-URL decklist '+id);}
 const seriesDates=new Set();for(const x of e){if(!seriesMap.has(x[1]))errors.push('Invalid series '+x[0]);if(!(x[2] instanceof Date)||isNaN(x[2]))errors.push('Invalid date '+x[0]);else{const k=x[1]+'|'+x[2].toISOString();if(seriesDates.has(k))errors.push('Duplicate series/date '+x[0]);seriesDates.add(k);}if(!['Recorded field','Recorded finishers','Partial','No results','Voided','Unknown','Incomplete — excluded'].includes(x[4]))errors.push('Invalid coverage '+x[0]);if(x[4]==='Unknown')warnings.push('Historical coverage unknown '+x[0]);if(x[4]==='Incomplete — excluded'&&!r.some(z=>z[1]===x[0]&&z[15]!=='No'))info.push('Historical incomplete event excluded '+x[0]);if(x[4]==='Partial')warnings.push('Partial coverage '+x[0]);if(x[5]!==''&&(!Number.isInteger(x[5])||x[5]<0||x[5]<(linked.get(x[0])||0)))warnings.push('Attendance below stored entries or invalid: '+x[0]);}info.push(excluded+' excluded results',e.filter(x=>x[4]==='Voided').length+' voided events',retired+' included retired-archetype results',r.filter(x=>emap.get(x[1])?.[1]==='DDM').length+' stored DDM results');return {counts:{players:p.length,events:e.length,results:r.length,included:r.filter(x=>x[15]==='Yes').length},errors,warnings,info};}
function validationRowsRC_(s,n){return s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,n).getValues().filter(r=>r.some(v=>v!==''));}
function validateDatabase(){const lock=LockService.getDocumentLock();lock.waitLock(30000);let msg='';try{requireAuditRC_();const g=db_(),report=validationReportRC_(validationRowsRC_(g('Players'),2),validationRowsRC_(g('Events'),8),validationRowsRC_(g('Results'),16),rows_(g('Archetypes'),4),rows_(g('Player Aliases'),3),seriesRules_()),{counts,errors,warnings,info}=report,outcome=errors.length?'Failed':warnings.length?'Warnings':'Passed';const summary=counts.players+' players, '+counts.events+' events, '+counts.results+' stored results; '+errors.length+' errors, '+warnings.length+' warnings';auditRC_('Validate database',outcome,'','',summary,null,report,'','Read-only validation of source records');msg=outcome+': '+summary+'\n\n'+['Errors: '+(errors.slice(0,20).join('\n')||'None'),'Warnings: '+(warnings.slice(0,20).join('\n')||'None'),'Information: '+info.join('; ')].join('\n\n')+'\nFull findings are recorded in Audit Log.';}catch(e){msg='Validation stopped: '+e.message;rejectAuditRC_('Validate database','','',e.message,'');}finally{lock.releaseLock();}SpreadsheetApp.getUi().alert(msg);}

function applyMTGChartColorsRC2_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const palette = [
    '#F0E8D0', // White
    '#2878B8', // Blue
    '#29272F', // Black
    '#C83D32', // Red
    '#31834B', // Green
    '#A6ADB5'  // Colorless
  ];

  const sheets = [
    'Overview',
    'Player Dashboard',
    'Event Dashboard',
    'Color Analytics'
  ];

  let updated = 0;

  sheets.forEach(name => {
    const sheet = ss.getSheetByName(name);
    sheet.getCharts().forEach(chart => {
      const title = String(
        chart.getOptions().get('title') || ''
      );

      if (!/color frequency/i.test(title)) return;

      const revised = chart.modify()
        .setOption('colors', palette)
        .setOption('pieSliceBorderColor', '#FFFFFF')
        .setOption('sliceVisibilityThreshold', 0)
        .build();

      sheet.updateChart(revised);
      updated++;
    });
  });

  return updated;
}


function applyMTGChartColors(){SpreadsheetApp.getUi().alert('MTG palette applied to '+applyMTGChartColorsRC2_()+' charts.');}
function pluralRC2_(n,s,p){return n+' '+(n===1?s:(p||s+'s'));}
const ARCH_COLORS_RC2_=Object.freeze({'Aggro':'#E07A32','Midrange':'#B89B45','Combo':'#8654B3','Control':'#287F83','Tempo':'#C65B91','Other':'#8798AD','Test Mana Engine':'#8E6650'});
const ARCH_EXTRA_RC2_=['#8E6650','#577B9A','#A76D47','#7171A5','#A47A91','#697D58','#8C9147','#9B5268'];
function archetypeColorRC2_(name){if(Object.prototype.hasOwnProperty.call(ARCH_COLORS_RC2_,name))return ARCH_COLORS_RC2_[name];let hash=0;for(const c of String(name))hash=(Math.imul(hash,31)+c.codePointAt(0))>>>0;return ARCH_EXTRA_RC2_[hash%ARCH_EXTRA_RC2_.length];}
function chartRegistryRC2_(){const a=db_()('Archetypes'),reg=rows_(a,5);if(reg.length>99)throw Error('Archetype chart capacity exceeded (99 registry rows). Expand chart sources before continuing.');return reg;}
function initializeChartRegistryRC2_(){
 const g=db_(),a=g('Archetypes'),h=a.getRange('E1'),reg=chartRegistryRC2_();
 if(h.getValue()!==''&&h.getValue()!=='Chart color')throw Error('Archetypes E1 is occupied; review before initialization.');
 const records=records_(a,5);for(const o of records){if(o.v[4]!==''&&!/^#[0-9a-f]{6}$/i.test(String(o.v[4])))throw Error('Invalid chart color for '+o.v[0]);}
 const c=g('Chart Data'),plans=['A1','E1','I1'].map(addr=>{const cell=c.getRange(addr),original=cell.getFormula();if(original.includes('RC2 stable registry order'))return null;if(!original.startsWith('=IFERROR(QUERY('))throw Error('Unexpected chart source formula at Chart Data!'+addr);return {cell,formula:stableChartFormulaRC2_(original)};}).filter(Boolean);
 h.setValue('Chart color').setBackground('#3F4656').setFontColor('#FFFFFF').setFontWeight('bold').setNote('Edit a #RRGGBB hex color, then use Canlander > Apply chart palettes. Registry order drives stable chart slice positions.');a.setColumnWidth(5,125);
 const rule=SpreadsheetApp.newDataValidation().requireFormulaSatisfied('=OR(E2="",REGEXMATCH(TO_TEXT(E2),"^#[0-9A-Fa-f]{6}$"))').setAllowInvalid(false).build();
 a.getRange(2,5,a.getMaxRows()-1,1).setDataValidation(rule).setNumberFormat('@');
 records.forEach(o=>{const color=o.v[4]||archetypeColorRC2_(o.v[0]);const cell=a.getRange(o.row,5);if(o.v[4]==='')cell.setValue(color);paintArchetypeSwatchRC2_(cell,color);});
 // Retain original queries and their exact statistical scope. Reorder only the output
 // to the registry order, including zero-frequency categories for stable slice indexes.
 plans.forEach(({cell,formula})=>cell.setFormula(formula));
 SpreadsheetApp.flush();
}
function stableChartFormulaRC2_(original){return '=LET(marker,N("RC2 stable registry order"),registry,FILTER(Archetypes!A2:A,Archetypes!A2:A<>""),summary,'+original.slice(1)+',VSTACK({"Archetype","Share weight"},HSTACK(registry,MAP(registry,LAMBDA(category,IFERROR(SUM(FILTER(CHOOSECOLS(summary,2),CHOOSECOLS(summary,1)=category,SEQUENCE(ROWS(summary))>1)),0))))))';}
function paintArchetypeSwatchRC2_(cell,color){const fg=(parseInt(color.slice(1,3),16)*0.299+parseInt(color.slice(3,5),16)*0.587+parseInt(color.slice(5,7),16)*0.114>145?'#202020':'#FFFFFF');if(cell.getBackground().toUpperCase()!==color.toUpperCase())cell.setBackground(color);if(cell.getFontColor().toUpperCase()!==fg.toUpperCase())cell.setFontColor(fg);}
// RC2.1: map the palette to positive-frequency categories in displayed order.
function visibleArchetypePaletteRC21_(data, colors){
 return data.filter(row=>row[0] && typeof row[1]==='number' && row[1]>0).map(row=>colors.get(row[0])||archetypeColorRC2_(row[0]));
}
function applyArchetypeColorsRC2_(onlySheet, verifiedData){
 const g=db_(),reg=chartRegistryRC2_(),colors=new Map(reg.map(x=>[x[0],/^#[0-9a-f]{6}$/i.test(String(x[4]))?String(x[4]):archetypeColorRC2_(x[0])]));let updated=0;
 if(!onlySheet)records_(g('Archetypes'),5).forEach(o=>paintArchetypeSwatchRC2_(g('Archetypes').getRange(o.row,5),colors.get(o.v[0])));
 SpreadsheetApp.flush();
 const sources={'Overview':'I2:J100','Player Dashboard':'A2:B100','Event Dashboard':'E2:F100'};
 for(const name of Object.keys(sources)){
  if(onlySheet&&name!==onlySheet)continue;
  const data=verifiedData&&onlySheet===name?verifiedData:g('Chart Data').getRange(sources[name]).getValues();
  const palette=visibleArchetypePaletteRC21_(data,colors);
  if(!palette.length)continue;
  const s=g(name);for(const chart of s.getCharts()){
   const title=String(chart.getOptions().get('title')||'');if(!/archetype/i.test(title))continue;
   const slices={};palette.forEach((color,i)=>slices[i]={color});
   s.updateChart(chart.modify().setNumHeaders(1).setOption('colors',palette).setOption('slices',slices).setOption('pieSliceBorderColor','#FFFFFF').setOption('sliceVisibilityThreshold',0).build());updated++;
  }
 }return updated;
}
// RC2.2: do not color a selector-driven chart using stale helper values.
// Derive expected counts independently from the included source records. The
// player chart uses Jan 2026 onward; the event chart uses the selected event.
function expectedArchetypeCountsRC22_(name,id,registry,results,events,tz){
 const counts=new Map(registry.map(x=>[x[0],0]));
 const eventDates=new Map(events.map(x=>[x[0],x[2]]));
 for(const x of results){
  const parts=archPartsRC24_(x[4]).filter(a=>counts.has(a));
  if(x[15]!=='Yes'||!parts.length)continue;
  if(name==='Player Dashboard'){
   if(x[2]!==id)continue;
   const d=eventDates.get(x[1]);
   if(!(d instanceof Date)||isNaN(d)||Utilities.formatDate(d,tz,'yyyy-MM-dd')<'2026-01-01')continue;
  }else if(name==='Event Dashboard'){if(x[1]!==id)continue;}
  else throw Error('Unsupported dashboard: '+name);
  const w=1/archPartsRC24_(x[4]).length;parts.forEach(a=>counts.set(a,counts.get(a)+w));
 }
 return Array.from(counts.entries());
}
function chartCountsMatchRC22_(actual,expected){
 const populated=actual.filter(x=>x[0]!==''&&x[0]!=null);
 return populated.length===expected.length&&populated.every((x,i)=>x[0]===expected[i][0]&&typeof x[1]==='number'&&Math.abs(x[1]-expected[i][1])<1e-9);
}
function syncSelectedArchetypeChartRC22_(name){
 const lock=LockService.getDocumentLock();
 if(!lock.tryLock(5000))throw Error('Workbook is busy; retry palette refresh.');
 try{
  const g=db_(),s=g(name),selector=s.getRange('D2'),label=selector.getDisplayValue(),id=extractId_(label);
  if(!id)return 0;
  const registry=chartRegistryRC2_(),expected=expectedArchetypeCountsRC22_(name,id,registry,rows_(g('Results'),16),rows_(g('Events'),8),SpreadsheetApp.getActiveSpreadsheet().getSpreadsheetTimeZone());
  const source=g('Chart Data').getRange(name==='Player Dashboard'?'A2:B100':'E2:F100');
  // A stable expected count check is stronger than merely sleeping or testing
  // the selected ID cell, which may update before the dependent query.
  for(let attempt=0;attempt<12;attempt++){
   SpreadsheetApp.flush();
   if(selector.getDisplayValue()!==label)return 0; // newer edit takes precedence
   const actual=source.getValues();
   if(chartCountsMatchRC22_(actual,expected)){
    if(selector.getDisplayValue()!==label)return 0;
    return applyArchetypeColorsRC2_(name,actual);
   }
   if(attempt<11)Utilities.sleep(250);
  }
  // Never apply a palette calculated from an unverified previous selection.
  throw Error('Chart data did not finish recalculating; use Apply chart palettes.');
 }finally{lock.releaseLock();}
}
function applyChartPalettesRC2(){const lock=LockService.getDocumentLock();lock.waitLock(30000);let msg;try{requireAuditRC_();initializeChartRegistryRC2_();const a=applyArchetypeColorsRC2_(),m=applyMTGChartColorsRC2_();msg='Chart palettes refreshed. Archetype charts changed: '+a+'; MTG charts updated: '+m+'.';}catch(e){msg='Chart palette update stopped: '+e.message;}finally{lock.releaseLock();}SpreadsheetApp.getUi().alert(msg);}

// RC2.3: Year End qualifying points (QP). Seasons are calendar years from 2026.
// ALTF4: 1 QP to the best match record of each event (3 per win, 1 per draw). If several players share
// an undefeated record (no losses or draws, e.g. two 3-0s), each scores. If the shared best record is not
// undefeated, only the player recorded as 1st (companion-app tiebreakers) scores; if none is, it is flagged.
// DDM: 1st = 3, 2nd = 2, 3rd = 1. A shared 3rd-4th finish (semifinal loss) scores as 3rd.
// Any series: no QP at events with fewer than 8 participants (QP_MIN_PLAYERS_RC23_).
// 2026 tiebreakers: (1) higher average GW% across the events where the player earned QP,
// using the companion-app GW% entered on the QP Tiebreak sheet; (2) most recent QP, then the
// next most recent, and so on. If anyone tied on QP lacks a GW%, that tie falls back to recency
// and is flagged. To add a series later (e.g. SG), add one line to QP_RULES_RC23_.
const QP_RULES_RC23_=Object.freeze({
 ALTF4:{type:'bestRecord',points:1,label:'win'},
 DDM:{type:'placement',points:{1:3,2:2,3:1}}});
const QP_FIRST_SEASON_RC23_=2026,QP_SEEDS_RC23_=8;
// QP are only awarded at events with at least this many participants. Uses Total attendance when entered;
// otherwise the included entries count, but only for full-field coverage (a partial record can't prove the size).
const QP_MIN_PLAYERS_RC23_=8;
// One "<series> QP" column per series in QP_RULES_RC23_, in that order, so adding SG adds a column.
function qpHeadersRC23_(){return ['Season','Rank','Status','Player ID','Player',...Object.keys(QP_RULES_RC23_).map(id=>id+' QP'),'Total QP','Avg GW%','Most recent QP','QP events','QP history'];}
const QP_GW_SHEET_RC23_='QP Tiebreak';
const QP_GW_HEADERS_RC23_=['Season','Event date','Series','Event ID','Event','Result ID','Player ID','Player','QP','GW% (companion app)'];
const QP_GW_RID_COL_RC23_=6,QP_GW_VALUE_COL_RC23_=10,QP_GW_WIDTH_RC23_=10; // 1-based columns
function ordinalRC23_(n){const s=['th','st','nd','rd'],v=n%100;return n+(s[(v-20)%10]||s[v]||s[0]);}
// Accepts 0.625, 62.5 or "62.5%" (Sheets stores typed percentages as fractions).
function normalizeGwRC23_(v){if(v===''||v===null||v===undefined)return {value:undefined};let n=typeof v==='number'?v:Number(String(v).replace('%','').trim());if(typeof v==='string'&&String(v).includes('%'))n=n/100;else if(n>1)n=n/100;return isFinite(n)&&n>=0&&n<=1?{value:n}:{value:undefined,invalid:true};}
function computeQpStandingsRC23_(events,results,players,dayOf,gw){
 gw=gw||new Map();
 const warnings=[],names=new Map(players.map(p=>[p[0],p[1]])),byEvent=new Map();
 const excluded=['Voided','No results','Incomplete — excluded'],isInt=v=>Number.isInteger(v);
 for(const r of results){if(r[15]==='Yes'){if(!byEvent.has(r[1]))byEvent.set(r[1],[]);byEvent.get(r[1]).push(r);}}
 const awards=[];
 for(const e of events){
  const rule=QP_RULES_RC23_[e[1]];if(!rule||excluded.includes(e[4])||!(e[2] instanceof Date)||isNaN(e[2]))continue;
  const day=dayOf(e[2]),season=Number(day.slice(0,4));if(season<QP_FIRST_SEASON_RC23_)continue;
  const rs=byEvent.get(e[0])||[],name=String(e[3]||e[0]);if(!rs.length)continue;
  const fullField=['Recorded field','Recorded finishers'].includes(e[4]),size=isInt(e[5])&&e[5]>0?e[5]:(fullField?rs.length:null);
  if(size===null){warnings.push(e[0]+': attendance unknown ('+e[4]+' coverage, '+rs.length+' recorded), so no QP awarded. Enter Total attendance to award QP if '+QP_MIN_PLAYERS_RC23_+' or more played.');continue;}
  if(size<QP_MIN_PLAYERS_RC23_)continue;
  const award=(r,points,text)=>awards.push({season,series:e[1],pid:r[2],rid:r[0],points,day,eid:e[0],eventName:name,text});
  if(rule.type==='bestRecord'){
   const scored=rs.filter(r=>[6,7,8].every(i=>isInt(r[i]))).map(r=>({r,mp:3*r[6]+r[8]}));
   if(!scored.length){warnings.push(e[0]+': no complete W-L-D, so no QP awarded.');continue;}
   if(scored.length<rs.length)warnings.push(e[0]+': '+(rs.length-scored.length)+' entries lack W-L-D and were not considered for the win.');
   const best=Math.max(...scored.map(x=>x.mp)),top=scored.filter(x=>x.mp===best).map(x=>x.r);
   let winners=top;
   if(top.length>1&&!top.every(r=>r[7]===0&&r[8]===0)){
    winners=top.filter(r=>r[9]===1&&r[10]===1);
    if(winners.length!==1){warnings.push(e[0]+': '+top.map(r=>names.get(r[2])||r[2]).join(', ')+' share the best record ('+top[0][6]+'-'+top[0][7]+'-'+top[0][8]+') without a 3-0. Enter 1st place (placement 1 to 1) on the companion-app winner to award the QP.');winners=[];}
   }
   winners.forEach(r=>award(r,rule.points,name+' '+rule.label+' '+r[6]+'-'+r[7]+'-'+r[8]));
  }else if(rule.type==='placement'){
   for(const r of rs){const lo=r[9],hi=r[10];if(!isInt(lo))continue;
    if(hi!==lo&&lo<3){warnings.push(e[0]+': '+(names.get(r[2])||r[2])+' has a shared '+ordinalRC23_(lo)+'-'+ordinalRC23_(hi)+' finish; enter the exact placing to award QP.');continue;}
    const pts=rule.points[lo]||0;if(pts)award(r,pts,name+' '+ordinalRC23_(lo));}
  }
 }
 const rows=[];let missingGw=0;
 for(const season of [...new Set(awards.map(a=>a.season))].sort()){
  const per=new Map();
  for(const a of awards.filter(a=>a.season===season)){if(!per.has(a.pid))per.set(a.pid,{pid:a.pid,qp:0,list:[]});const p=per.get(a.pid);p.qp+=a.points;p.list.push(a);}
  const ps=[...per.values()];
  for(const p of ps){
   p.list.sort((a,b)=>a.day<b.day?1:a.day>b.day?-1:0);
   const vals=p.list.map(a=>gw.get(a.rid));p.gwComplete=vals.every(v=>typeof v==='number');
   p.gw=p.gwComplete?vals.reduce((t,v)=>t+v,0)/vals.length:null;missingGw+=vals.filter(v=>typeof v!=='number').length;
  }
  const groups=new Map();ps.forEach(p=>{if(!groups.has(p.qp))groups.set(p.qp,[]);groups.get(p.qp).push(p);});
  const useGw=new Map([...groups].map(([qp,m])=>[qp,m.every(p=>p.gwComplete)]));
  const recency=(a,b)=>{for(let i=0;i<Math.max(a.list.length,b.list.length);i++){const x=a.list[i]?.day||'',y=b.list[i]?.day||'';if(x!==y)return x<y?1:-1;}return 0;};
  const cmp=(a,b)=>{if(a.qp!==b.qp)return b.qp-a.qp;if(useGw.get(a.qp)&&Math.abs(a.gw-b.gw)>1e-9)return b.gw-a.gw;return recency(a,b);};
  ps.sort((a,b)=>cmp(a,b)||String(a.pid).localeCompare(String(b.pid)));
  let rank=0;ps.forEach((p,i)=>{if(i===0||cmp(ps[i-1],p)!==0)rank=i+1;p.rank=rank;p.tied=ps.some(q=>q!==p&&cmp(q,p)===0);});
  for(const p of ps){
   const shared=groups.get(p.qp).length>1;
   let status=p.rank<=QP_SEEDS_RC23_?(p.tied&&ps.filter(q=>q.rank===p.rank).length+p.rank-1>QP_SEEDS_RC23_?'Tied at cut — decide manually':'Qualified'+(p.tied?' (tie — seed manually)':'')):'';
   if(shared&&!useGw.get(p.qp))status=[status,'GW% missing in this tie — ranked by recency'].filter(Boolean).join('; ');
   const bySeries=Object.keys(QP_RULES_RC23_).map(id=>p.list.filter(a=>a.series===id).reduce((t,a)=>t+a.points,0));
   rows.push([season,p.rank,status,p.pid,names.get(p.pid)||p.pid,...bySeries,p.qp,p.gwComplete?p.gw:'',p.list[0].day,new Set(p.list.map(a=>a.eid)).size,p.list.map(a=>a.text+' ('+a.points+')').join(' · ')]);
  }
 }
 if(missingGw)warnings.push(missingGw+' QP results have no GW% yet. Fill them in on the '+QP_GW_SHEET_RC23_+' sheet; ties only need them for the players involved.');
 rows.sort((a,b)=>b[0]-a[0]||a[1]-b[1]);
 return {rows,warnings,awards};
}
// GW% entries are kept by Result ID, so refreshing never loses what an editor typed.
function readQpGwRC23_(s,warnings){
 const gw=new Map(),raw=new Map();if(!s||s.getLastRow()<2)return {gw,raw};
 s.getRange(2,1,s.getLastRow()-1,QP_GW_WIDTH_RC23_).getValues().forEach(r=>{const rid=String(r[QP_GW_RID_COL_RC23_-1]).trim(),v=r[QP_GW_VALUE_COL_RC23_-1];if(!rid||v==='')return;raw.set(rid,{row:r,value:v});const n=normalizeGwRC23_(v);if(n.invalid)warnings.push(QP_GW_SHEET_RC23_+': GW% for '+rid+' ('+v+') is not a percentage between 0 and 100.');else gw.set(rid,n.value);});
 return {gw,raw};
}
function qpTiebreakRowsRC23_(awards,raw,names){
 const live=new Set(awards.map(a=>a.rid));
 const rows=awards.slice().sort((a,b)=>b.season-a.season||(a.day<b.day?1:a.day>b.day?-1:0)||String(a.rid).localeCompare(String(b.rid)))
  .map(a=>[a.season,a.day,a.series,a.eid,a.eventName,a.rid,a.pid,names.get(a.pid)||a.pid,a.points,raw.has(a.rid)?raw.get(a.rid).value:'']);
 for(const [rid,o] of raw)if(!live.has(rid)){const r=o.row.slice();r[4]=String(r[4]).replace(/ \(no longer earns QP\)$/,'')+' (no longer earns QP)';r[8]=0;rows.push(r);}
 return rows;
}
function refreshQpStandingsRC23_(){
 const ss=SpreadsheetApp.getActiveSpreadsheet(),g=db_(),tz=ss.getSpreadsheetTimeZone(),pre=[];
 const t=ss.getSheetByName(QP_GW_SHEET_RC23_)||ss.insertSheet(QP_GW_SHEET_RC23_);
 if(t.getRange(1,1).getValue()!==''&&JSON.stringify(t.getRange(1,1,1,QP_GW_WIDTH_RC23_).getValues()[0])!==JSON.stringify(QP_GW_HEADERS_RC23_))throw Error(QP_GW_SHEET_RC23_+' headers changed; restore them before refreshing.');
 const {gw,raw}=readQpGwRC23_(t,pre),players=rows_(g('Players'),2);
 const {rows,warnings,awards}=computeQpStandingsRC23_(rows_(g('Events'),8),rows_(g('Results'),16),players,d=>Utilities.formatDate(d,tz,'yyyy-MM-dd'),gw);
 const all=pre.concat(warnings),headers=qpHeadersRC23_(),w=headers.length,col=h=>headers.indexOf(h)+1;
 const tb=qpTiebreakRowsRC23_(awards,raw,new Map(players.map(p=>[p[0],p[1]])));
 // Everything is computed before either sheet is cleared, so a failure cannot lose typed GW% values.
 const s=ss.getSheetByName('QP Standings')||ss.insertSheet('QP Standings');
 s.clearContents();if(s.getMaxColumns()<w)s.insertColumnsAfter(s.getMaxColumns(),w-s.getMaxColumns());
 s.getRange(1,1,1,w).setValues([headers]).setFontWeight('bold');s.setFrozenRows(1);
 if(rows.length){space_(s,rows.length+1);s.getRange(2,1,rows.length,w).setValues(rows);s.getRange(2,col('Most recent QP'),rows.length,1).setNumberFormat('@');s.getRange(2,col('Avg GW%'),rows.length,1).setNumberFormat('0.0%');}
 t.clearContents();
 t.getRange(1,1,1,QP_GW_WIDTH_RC23_).setValues([QP_GW_HEADERS_RC23_]).setFontWeight('bold');t.setFrozenRows(1);
 t.getRange(1,QP_GW_VALUE_COL_RC23_).setNote('Enter each player\'s GW% from the companion app results screen (e.g. 62.5%). For DDM top 8, enter the manually calculated figure. Other columns refresh automatically.');
 if(tb.length){space_(t,tb.length+1);t.getRange(2,2,tb.length,1).setNumberFormat('@');t.getRange(2,1,tb.length,QP_GW_WIDTH_RC23_).setValues(tb);t.getRange(2,QP_GW_VALUE_COL_RC23_,tb.length,1).setNumberFormat('0.0%');}
 const wc=QP_GW_WIDTH_RC23_+2,notes=all.length?all:['None'];space_(t,notes.length+1);
 t.getRange(1,wc).setValue('QP data warnings').setFontWeight('bold');t.getRange(2,wc,notes.length,1).setValues(notes.map(x=>[x]));
 return {count:rows.length,warnings:all};
}
function refreshQpStandings(){const lock=LockService.getDocumentLock();lock.waitLock(30000);let msg;try{const r=refreshQpStandingsRC23_();msg='QP standings refreshed: '+pluralRC2_(r.count,'player row')+'. '+(r.warnings.length?'Warnings:\n'+r.warnings.join('\n'):'No data warnings.');}catch(e){msg='QP refresh stopped: '+e.message;}finally{lock.releaseLock();}SpreadsheetApp.getUi().alert(msg);}
