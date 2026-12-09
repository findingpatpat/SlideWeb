'use strict';
const $=id=>document.getElementById(id);let settings=null,current='';
function status(s){$('status').textContent=s;}
function persist(){if(!settings){status('Browser preview: changes are not saved in PowerPoint.');return;}settings.set('slideweb.url',current);settings.saveAsync(r=>status(r.status===Office.AsyncResultStatus.Succeeded?'URL saved. Website must permit embedding.':'Could not save URL: '+r.error.message));}
function load(value,save=true){try{const u=new URL(value);if(u.protocol!=='https:'||u.username||u.password)throw Error();current=u.href;$('url').value=current;$('viewer').src=current;$('viewer').style.display='block';$('empty').hidden=true;status('Website requested. If blank, the site may prohibit embedding.');if(save)persist();}catch{status('Enter a valid HTTPS URL without embedded credentials.');}}
function present(on){$('bar').hidden=on;$('status').hidden=on;$('edit').hidden=!on;}
$('load').onclick=()=>load($('url').value.trim());$('url').onkeydown=e=>{if(e.key==='Enter')$('load').click();};$('refresh').onclick=()=>{if(current) $('viewer').src=current;};$('hide').onclick=()=>present(true);$('edit').onclick=()=>present(false);$('reset').onclick=()=>{current='';$('url').value='';$('viewer').src='about:blank';$('viewer').style.display='none';$('empty').hidden=false;persist();};
if(window.Office){Office.onReady(()=>{settings=Office.context?.document?.settings||null;status(settings?'Ready.':'Browser preview.');const saved=settings?.get('slideweb.url');if(saved)load(saved,false);});}else status('Browser preview.');
