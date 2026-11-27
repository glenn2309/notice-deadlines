/* Contract notice deadline calculator: Outlook add-in task pane.
   Runs inside Outlook (Office.js), or in a plain browser (Outlook web links),
   or inside the demo shell (window.NP_HOST supplied). */
(function(){
"use strict";
var root=document.getElementById('np');
var DN=['Sun','Mon','Tue','Wed','Thu','Fri','Sat'],MN=['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
function esc(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})}
function pad(n){return String(n).padStart(2,'0')}
function iso(d){return d.getFullYear()+'-'+pad(d.getMonth()+1)+'-'+pad(d.getDate())}
function parse(s){var a=s.split('-').map(Number);return new Date(a[0],a[1]-1,a[2])}
function nice(d){return DN[d.getDay()]+' '+d.getDate()+' '+MN[d.getMonth()]+' '+d.getFullYear()}
var store={get:function(k,f){try{var v=localStorage.getItem(k);return v?JSON.parse(v):f}catch(e){return f}},set:function(k,v){try{localStorage.setItem(k,JSON.stringify(v))}catch(e){}}};

/* ---------- host adapters ---------- */
function outlookHost(){
  var mb=Office.context.mailbox;
  return {mode:'outlook',
    getItem:function(){var it=mb.item;if(!it)return null;var d=it.dateTimeCreated||it.dateTimeModified;return{date:d?new Date(d):null,subject:typeof it.subject==='string'?it.subject:''}},
    onItemChange:function(cb){try{mb.addHandlerAsync(Office.EventType.ItemChanged,cb)}catch(e){}},
    addEvent:function(e){mb.displayNewAppointmentForm({requiredAttendees:[],optionalAttendees:[],start:e.start,end:e.end,location:'',resources:[],subject:e.subject,body:e.body});return Promise.resolve('opened')},
    newEmail:function(m){
      if(mb.displayNewMessageForm){mb.displayNewMessageForm({toRecipients:[m.to],subject:m.subject,htmlBody:m.html});return Promise.resolve('opened')}
      return webHost().newEmail(m)}
  };
}
function webHost(){
  return {mode:'web',getItem:function(){return null},onItemChange:function(){},
    addEvent:function(e){var s=iso(e.start);var n=new Date(e.start);n.setDate(n.getDate()+1);
      window.open('https://outlook.office.com/calendar/0/deeplink/compose?path=%2Fcalendar%2Faction%2Fcompose&rru=addevent&allday=true&startdt='+s+'&enddt='+iso(n)+'&subject='+encodeURIComponent(e.subject)+'&body='+encodeURIComponent(e.body),'_blank');return Promise.resolve('opened')},
    newEmail:function(m){window.open('https://outlook.office.com/mail/deeplink/compose?to='+encodeURIComponent(m.to)+'&subject='+encodeURIComponent(m.subject)+'&body='+encodeURIComponent(m.text),'_blank');return Promise.resolve('opened')}};
}

/* ---------- data ---------- */
function getJSON(p){return fetch(p,{cache:'no-cache'}).then(function(r){if(!r.ok)throw new Error(p+' '+r.status);return r.json()})}
var IDX,HOL,C={},cur=null,host=null,rows=[],added={};
function loadContract(id){
  if(C[id])return Promise.resolve(C[id]);
  var e=IDX.contracts.filter(function(x){return x.id===id})[0];
  if(window.NP_DATA&&window.NP_DATA.contracts[id]){C[id]=window.NP_DATA.contracts[id];return Promise.resolve(C[id])}
  return getJSON('data/'+e.file).then(function(j){C[id]=j;return j});
}

/* ---------- business days ---------- */
function isBD(d){var w=d.getDay();if(w===0||w===6)return false;var s=iso(d);
  if(HOL.dates.indexOf(s)>=0)return false;
  if($('#np-loc').checked&&cur.localHolidays&&cur.localHolidays.some(function(h){return h.date===s}))return false;
  if($('#np-xmas').checked&&d.getMonth()===11&&d.getDate()>=27)return false;return true}
function addBD(d,n){var x=new Date(d),k=0;while(k<n){x.setDate(x.getDate()+1);if(isBD(x))k++}return x}
function subBD(d,n){var x=new Date(d),k=0;while(k<n){x.setDate(x.getDate()-1);if(isBD(x))k++}return x}
function $(s){return root.querySelector(s)}

/* ---------- UI ---------- */
function shell(){
  root.className='np';
  root.innerHTML=
  '<div class="np-top"><b>Notice deadlines</b>'+(window.NP_LOGO?'<img alt="Terranovus Civil" src="'+window.NP_LOGO+'">':'')+'</div>'+
  '<div class="np-body">'+
  '<section id="np-main">'+
   '<label class="l" for="np-con">Contract</label><select id="np-con"></select><p class="cinfo" id="np-cinfo"></p>'+
   '<label class="l" for="np-ev">What happened?</label><select id="np-ev"></select>'+
   '<label class="l" for="np-d0" id="np-d0l">Date you became aware</label><input type="date" id="np-d0"><p class="hint" id="np-d0h"></p>'+
   '<div id="np-mw" hidden><label class="l" for="np-dm">Response date stated in the notice</label><input type="date" id="np-dm"></div>'+
   '<label class="l" for="np-ref">Short description</label><input type="text" id="np-ref" maxlength="120" placeholder="e.g. Rock at outlet apron">'+
   '<details><summary>Counting settings</summary>'+
    '<div class="row2"><div><label class="l" for="np-prom">"Promptly" target</label><select id="np-prom"><option value="1">1 business day</option><option value="2" selected>2 business days</option><option value="3">3 business days</option></select></div>'+
    '<div><label class="l" for="np-warn">Early warning</label><select id="np-warn"><option value="1">1 BD before</option><option value="2" selected>2 BD before</option><option value="3">3 BD before</option><option value="5">5 BD before</option></select></div></div>'+
    '<label class="chk"><input type="checkbox" id="np-loc"><span id="np-locl"></span></label>'+
    '<label class="chk"><input type="checkbox" id="np-xmas"><span>Skip 27–31 December (BIF Act business-day rule). Off gives the earlier, safer date.</span></label>'+
   '</details>'+
   '<div class="np-res"><div class="np-rh"><b id="np-rt"></b><span id="np-rs"></span></div><div id="np-out"></div></div>'+
   '<p class="msg" id="np-msg" role="status"></p>'+
   '<p class="foot" id="np-foot"></p>'+
  '</section>'+
  '<section id="np-add" hidden>'+
   '<h3>Add a new contract</h3>'+
   '<p class="hint" style="font-size:13.5px">New contracts are set up by <span id="np-admin"></span>. Fill this in and an email opens addressed to them. Attach the signed contract before you send it.</p>'+
   '<form id="np-form" novalidate>'+
   '<label class="l" for="f-no">Contract number</label><input id="f-no" required maxlength="40" placeholder="e.g. T00312">'+
   '<label class="l" for="f-name">Project name</label><input id="f-name" required maxlength="120">'+
   '<label class="l" for="f-pri">Principal (client)</label><input id="f-pri" maxlength="120">'+
   '<label class="l" for="f-form">Form of contract</label><select id="f-form"><option>AS 4000-1997</option><option>AS 2124-1992</option><option>AS 4902-2000 (design and construct)</option><option>AS 4300-1995</option><option>AS 11000-2015</option><option>Local Government (LGA / LGT) contract</option><option>Main Roads / TMR (MRTS) contract</option><option>Subcontract</option><option>Other or not sure</option></select>'+
   '<div class="row2"><div><label class="l" for="f-date">Date of contract</label><input id="f-date" type="date"></div><div><label class="l" for="f-loc">Site location</label><input id="f-loc" maxlength="80" placeholder="Town / region"></div></div>'+
   '<label class="l" for="f-who">Your name</label><input id="f-who" maxlength="80">'+
   '<label class="l" for="f-notes">Anything else (special conditions, deadlines you know of)</label><textarea id="f-notes" maxlength="1500"></textarea>'+
   '<div class="box"><b>Attach to the email:</b> the signed formal instrument of agreement, Annexure Part A and B (or the contract particulars), any special conditions, and the specification if it changes notice times.</div>'+
   '<p class="msg err" id="f-err"></p>'+
   '<div class="acts"><button class="btn blk" type="submit">Create email</button><button class="btn" type="button" id="f-cancel">Cancel</button></div>'+
   '</form>'+
  '</section></div>';
}
function fillContracts(sel){
  var pend=store.get('np_pending',[]);
  var h=IDX.contracts.map(function(c){return '<option value="'+esc(c.id)+'">'+esc(c.label)+'</option>'}).join('');
  if(pend.length)h+='<optgroup label="Requested, awaiting set-up">'+pend.map(function(p){return '<option disabled>'+esc(p.no+' '+p.name)+' (sent '+esc(p.sent)+')</option>'}).join('')+'</optgroup>';
  h+='<option value="__add">+ Add a new contract…</option>';
  $('#np-con').innerHTML=h;
  if(sel)$('#np-con').value=sel;
}
function fillEvents(){
  var h='',open=false;
  cur.events.forEach(function(e){
    if(e.g){if(open)h+='</optgroup>';h+='<optgroup label="'+esc(e.g)+'">';open=true}
    else h+='<option value="'+esc(e.id)+'">'+esc(e.name)+'</option>'});
  if(open)h+='</optgroup>';
  $('#np-ev').innerHTML=h;
  var last=store.get('np_ev_'+cur.id,null);if(last&&cur.events.some(function(e){return e.id===last}))$('#np-ev').value=last;
  $('#np-cinfo').textContent=cur.principal+' · '+cur.form;
  var lh=cur.localHolidays||[];
  $('#np-loc').parentNode.hidden=!lh.length;
  $('#np-locl').textContent='Count the local show holiday ('+lh.map(function(h){return h.name+' '+nice(parse(h.date))}).join(', ')+') as a holiday. '+(cur.localHolidayNote||'')+' Off gives the earlier, safer date.';
  $('#np-foot').textContent='Business days: '+(cur.businessDay||'Mon–Fri excluding Qld public holidays')+'. "Promptly" is an internal target, not a contract number. '+(cur.footer||'A guide only, not legal advice.');
}
function rule(r){return r.t==='prompt'?'Promptly (target '+$('#np-prom').value+' BD)':r.t==='bd'?r.n+' business days':r.t==='cd'?r.n+' calendar days':'Date in the notice'}
function subj(r){return (r.exp?'Expect: ':'DUE: ')+(r.c?r.c+' ':'')+r.t+' ('+r.cl+') - '+cur.id+(r.ref?' - '+r.ref:'')}
function body(r,warn){return [warn?'EARLY WARNING: due '+nice(r.dobj)+'.':'',
  'Contract '+cur.id+' '+cur.name,'Event: '+r.ev+(r.ref?' - '+r.ref:''),'Day 0: '+nice(parse(r.d0)),'Due: '+nice(r.dobj)+' ('+r.rule+')',
  r.exp?r.to:'To: '+r.to,'Clause: '+r.cl,r.note||'',r.miss?'If missed: '+r.miss:'','','Calculated with the Terranovus notice deadline add-in. A guide only, not legal advice.'].filter(function(x,i,a){return x!==''||i===a.length-2}).join('\n')}
function calc(){
  var e=cur.events.filter(function(x){return x.id===$('#np-ev').value})[0];if(!e)return;
  store.set('np_ev_'+cur.id,e.id);
  $('#np-d0l').textContent=e.d0;$('#np-mw').hidden=!e.manual;
  rows=[];var v=$('#np-d0').value;
  $('#np-rt').textContent=e.name;
  if(!v){$('#np-rs').textContent='';$('#np-out').innerHTML='<div class="np-it">Enter a date.</div>';return}
  var d0=parse(v);$('#np-rs').textContent='Day 0: '+nice(d0);
  e.steps.forEach(function(s){
    var d;
    if(s.r.t==='prompt')d=addBD(d0,+$('#np-prom').value);
    else if(s.r.t==='bd')d=addBD(d0,s.r.n);
    else if(s.r.t==='cd'){d=new Date(d0);d.setDate(d.getDate()+s.r.n)}
    else{if(!$('#np-dm').value)return;d=parse($('#np-dm').value)}
    var ex=(s.r.t!=='bd'&&!isBD(d))?' This date is a weekend or public holiday: serve it the business day before.':'';
    rows.push(Object.assign({},s,{note:(s.note||'')+ex,dobj:d,rule:rule(s.r),ev:e.name,d0:v,ref:$('#np-ref').value.trim()}));
  });
  if(!rows.length){$('#np-out').innerHTML='<div class="np-it">Enter the response date stated in the notice.</div>';return}
  var today=new Date();today.setHours(0,0,0,0);
  $('#np-out').innerHTML=rows.map(function(r,i){
    var days=Math.round((r.dobj-today)/864e5);
    var rel=days<0?'<span class="past">'+(-days)+' days ago</span>':days===0?'<span class="past">Today</span>':'in '+days+' day'+(days>1?'s':'');
    var k=subj(r)+iso(r.dobj);
    return '<div class="np-it"><div class="np-dt"><span class="d">'+r.dobj.getDate()+'</span><span class="m">'+DN[r.dobj.getDay()]+' '+MN[r.dobj.getMonth()]+' '+r.dobj.getFullYear()+'</span><span class="c">'+rel+'</span></div>'+
    '<h4>'+(r.c?'<span class="tag">'+esc(r.c)+'</span>':'<span class="tag exp">'+(r.exp?'Expect':'Do')+'</span>')+esc(r.t)+'</h4>'+
    '<p class="meta">'+esc(r.exp?r.to:'To: '+r.to)+' · '+esc(r.cl)+' · '+esc(r.rule)+'</p>'+
    (r.note?'<p class="meta">'+esc(r.note)+'</p>':'')+(r.miss?'<p class="miss">If missed: '+esc(r.miss)+'</p>':'')+
    '<div class="acts"><button type="button" class="btn '+(added[k]?'done':'pri')+'" data-a="cal" data-i="'+i+'">'+(added[k]?'Added to calendar':'Add to calendar')+'</button>'+
    (r.exp?'':'<button type="button" class="btn'+(added['w'+k]?' done':'')+'" data-a="warn" data-i="'+i+'">'+(added['w'+k]?'Warning added':'Add early warning')+'</button>')+'</div></div>';
  }).join('');
}
function msg(t,k){var m=$('#np-msg');m.textContent=t;m.className='msg '+(k||'')}
function at8(d){var x=new Date(d);x.setHours(8,0,0,0);return x}
function addCal(i,warn){
  var r=rows[i];var w=+$('#np-warn').value;var day=warn?subBD(r.dobj,w):r.dobj;
  var s=at8(day),e=new Date(s.getTime()+30*6e4);
  var k=(warn?'w':'')+subj(r)+iso(r.dobj);
  host.addEvent({start:s,end:e,subject:(warn?w+' BD to go - ':'')+subj(r),body:body(r,warn),date:iso(day)}).then(function(res){
    if(res==='saved'){added[k]=1;calc();msg('Saved to the calendar.','ok')}
    else if(res==='opened'){added[k]=1;calc();msg('A new calendar entry has opened for '+nice(day)+'. Check it and click Save.','ok')}
  }).catch(function(){msg('Could not open a calendar entry.','err')});
}
function showAdd(on){$('#np-main').hidden=on;$('#np-add').hidden=!on;if(on){$('#f-err').textContent='';$('#f-no').focus()}}
function sendRequest(ev){
  ev.preventDefault();
  var g=function(id){return root.querySelector('#'+id).value.trim()};
  if(!g('f-no')||!g('f-name')){$('#f-err').textContent='Enter the contract number and project name.';return}
  var f=[['Contract number',g('f-no')],['Project',g('f-name')],['Principal',g('f-pri')],['Form of contract',g('f-form')],['Date of contract',g('f-date')?nice(parse(g('f-date'))):''],['Site location',g('f-loc')],['Requested by',g('f-who')],['Notes',g('f-notes')]].filter(function(x){return x[1]});
  var subject='New contract for notice deadlines: '+g('f-no')+' '+g('f-name');
  var text='Hi '+IDX.adminName.split(' ')[0]+',\n\nPlease set up this contract in the notice deadline add-in. The contract documents are attached.\n\n'+f.map(function(x){return x[0]+': '+x[1]}).join('\n')+'\n\nAttached: signed agreement, Annexure Part A and B (or contract particulars), special conditions, and specification.\n\nThanks';
  var html='<p>Hi '+esc(IDX.adminName.split(' ')[0])+',</p><p>Please set up this contract in the notice deadline add-in. The contract documents are attached.</p><table cellpadding="4" style="border-collapse:collapse">'+f.map(function(x){return '<tr><td><b>'+esc(x[0])+'</b></td><td>'+esc(x[1]).replace(/\n/g,'<br>')+'</td></tr>'}).join('')+'</table><p><b>Attached:</b> signed agreement, Annexure Part A and B (or contract particulars), special conditions, and specification.</p><p>Thanks</p>';
  host.newEmail({to:IDX.adminEmail,subject:subject,text:text,html:html}).then(function(res){
    if(res==='cancelled')return;
    var p=store.get('np_pending',[]);var t=new Date();p.push({no:g('f-no'),name:g('f-name'),sent:t.getDate()+' '+MN[t.getMonth()]});store.set('np_pending',p);
    root.querySelector('#np-form').reset();showAdd(false);fillContracts(cur.id);
    msg(res==='sent'?'Request sent to '+IDX.adminEmail+'. The contract will appear in the list once it is set up.':'An email to '+IDX.adminEmail+' has opened. Attach the contract and send it.','ok');
  });
}
function setFromItem(){
  var it=host.getItem&&host.getItem();
  if(it&&it.date){$('#np-d0').value=iso(it.date);$('#np-d0h').textContent='Taken from the open email (received '+nice(it.date)+'). Change it if you became aware on another day.'}
  else{if(!$('#np-d0').value){var t=new Date();$('#np-d0').value=iso(t)}$('#np-d0h').textContent=''}
  if(it&&it.subject)$('#np-ref').value=it.subject.slice(0,120);
  added={};if(cur){calc();msg('')}
}
function bind(){
  $('#np-con').addEventListener('change',function(){
    var v=this.value;if(v==='__add'){this.value=cur.id;showAdd(true);return}
    loadContract(v).then(function(c){cur=c;store.set('np_con',c.id);fillEvents();calc()});
  });
  ['#np-ev','#np-d0','#np-dm','#np-ref','#np-prom','#np-loc','#np-xmas'].forEach(function(s){$(s).addEventListener('input',calc);$(s).addEventListener('change',calc)});
  $('#np-out').addEventListener('click',function(e){var b=e.target.closest('button[data-a]');if(!b)return;addCal(+b.dataset.i,b.dataset.a==='warn')});
  root.querySelector('#np-form').addEventListener('submit',sendRequest);
  $('#f-cancel').addEventListener('click',function(){showAdd(false)});
  host.onItemChange(setFromItem);
}
function start(h){
  host=h;shell();
  var D=window.NP_DATA;
  var p=D?Promise.resolve([D.index,D.holidays]):Promise.all([getJSON('data/contracts.json'),getJSON('data/holidays.json')]);
  p.then(function(a){IDX=a[0];HOL=a[1];
    $('#np-admin').textContent=IDX.adminName+' ('+IDX.adminEmail+')';
    var want=store.get('np_con',IDX.contracts[0].id);if(!IDX.contracts.some(function(c){return c.id===want}))want=IDX.contracts[0].id;
    return loadContract(want)}).then(function(c){cur=c;fillContracts(c.id);fillEvents();bind();setFromItem()})
  .catch(function(e){root.innerHTML='<div class="np-body"><p class="msg err">Could not load the contract list ('+esc(e.message)+').</p></div>'});
}
window.NP_START=start;
if(window.NP_HOST){start(window.NP_HOST)}
else if(window.Office&&Office.onReady){Office.onReady(function(info){start(info&&info.host===Office.HostType.Outlook?outlookHost():webHost())})}
else start(webHost());
})();
