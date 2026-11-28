const pad=n=>String(n).padStart(2,'0');function now(){let d=new Date();return `${pad(d.getDate())}-${pad(d.getMonth()+1)}-${d.getFullYear()} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`}function clock(id){let e=document.getElementById(id);if(!e)return;let t=()=>e.value=now();t();setInterval(t,1000)}document.addEventListener('DOMContentLoaded',()=>{clock('regclock');clock('rvclock');let r=document.getElementById('reg');if(r)r.addEventListener('submit',()=>{let b=r.querySelector('button[type=submit]')||r.querySelector('.primary');b.disabled=true;b.textContent='Saving...'});let rv=document.getElementById('rv');if(rv)rv.addEventListener('submit',()=>{let b=rv.querySelector('.primary');b.disabled=true;b.textContent='Saving...'});let c=document.getElementById('clear');if(c)c.addEventListener('click',()=>setTimeout(()=>fetch('/api/next-uhid').then(x=>x.json()).then(x=>document.getElementById('uhid').value=x.uhid),0));});
function updateBillRow(el){const row=el.closest('.bill-row');if(!row)return;const sel=row.querySelector('.bill-item');const rate=sel&&sel.selectedOptions[0]?parseFloat(sel.selectedOptions[0].dataset.rate||'0'):0;const qty=parseFloat(row.querySelector('.bill-qty')?.value||'0');row.querySelector('.bill-rate').value=rate.toFixed(2);row.querySelector('.bill-amount').value=(rate*qty).toFixed(2);updateBillTotal();}
function updateBillTotal(){let total=0;document.querySelectorAll('.bill-amount').forEach(e=>total+=parseFloat(e.value||'0'));const t=document.getElementById('billTotal');if(t)t.textContent=total.toFixed(2);}
function addBillRow(){const box=document.getElementById('billRows');const first=box?.querySelector('.bill-row');if(!box||!first)return;const row=first.cloneNode(true);row.querySelector('.bill-item').selectedIndex=0;row.querySelector('.bill-rate').value='';row.querySelector('.bill-qty').value='1';row.querySelector('.bill-amount').value='0.00';box.appendChild(row);updateBillTotal();}
function removeBillRow(btn){const rows=document.querySelectorAll('.bill-row');if(rows.length<=1){const row=btn.closest('.bill-row');row.querySelector('.bill-item').selectedIndex=0;row.querySelector('.bill-rate').value='';row.querySelector('.bill-qty').value='1';row.querySelector('.bill-amount').value='0.00';}else btn.closest('.bill-row').remove();updateBillTotal();}
document.addEventListener('DOMContentLoaded',()=>{updateBillTotal();const bf=document.getElementById('billForm');if(bf)bf.addEventListener('submit',()=>{const b=bf.querySelector('button[type=submit]');if(b){b.disabled=true;b.textContent='Saving Bill...';}});});


// Cancel Bill: validate the entered bill number once when the field loses focus.
document.addEventListener('DOMContentLoaded',()=>{
  const field=document.getElementById('cancelBillNumber');
  const message=document.getElementById('cancelBillCheckMessage');
  const form=field?.form;
  if(!field||!message||!form)return;
  let checkedValue=null;
  let validForCancellation=false;
  field.addEventListener('blur',async()=>{
    const billNo=field.value.trim().toUpperCase();
    if(!billNo){message.textContent='';message.className='cancel-bill-check-message';checkedValue=null;validForCancellation=false;return;}
    if(checkedValue===billNo)return;
    checkedValue=billNo;validForCancellation=false;message.textContent='Checking bill date...';message.className='cancel-bill-check-message';
    try{
      const response=await fetch('/api/cancel-bill-check/'+encodeURIComponent(billNo));
      const result=await response.json();
      if(field.value.trim().toUpperCase()!==billNo)return;
      validForCancellation=!!result.ok;
      message.textContent=result.message||'';
      message.className='cancel-bill-check-message '+(result.ok?'success':'error');
    }catch(e){checkedValue=null;message.textContent='Unable to validate this bill. Please try again.';message.className='cancel-bill-check-message error';}
  });
  field.addEventListener('input',()=>{checkedValue=null;validForCancellation=false;message.textContent='';message.className='cancel-bill-check-message';});
  form.addEventListener('submit',e=>{
    const billNo=field.value.trim().toUpperCase();
    if(checkedValue!==billNo||!validForCancellation){e.preventDefault();field.focus();field.dispatchEvent(new Event('blur'));}
  });
});


// Billing Summary: validate the patient type on blur; only current Inpatients are allowed.
document.addEventListener('DOMContentLoaded',()=>{
  const form=document.getElementById('billingSummarySearchForm');
  const message=document.getElementById('summaryPatientCheckMessage');
  if(!form||!message)return;
  const fields=[document.getElementById('summarySearchUhid'),document.getElementById('summarySearchPatient'),document.getElementById('summarySearchMobile')];
  let checkedKey='', valid=false, pending=false;
  const currentKey=()=>fields.map(f=>(f?.value||'').trim()).join('|');
  async function validate(sourceField){
    const key=currentKey();
    if(!fields.some(f=>(f?.value||'').trim())){checkedKey='';valid=false;message.textContent='';message.className='cancel-bill-check-message';if(sourceField)window.clearInlineError(sourceField);return false;}
    if(checkedKey===key&&!pending)return valid;
    checkedKey=key;valid=false;pending=true;message.textContent='Checking patient type...';message.className='cancel-bill-check-message';
    const params=new URLSearchParams({mode:'summary',uhid:fields[0].value.trim(),patient_name:fields[1].value.trim(),mobile:fields[2].value.trim()});
    try{
      const response=await fetch('/api/billing-patient-check?'+params.toString());
      const result=await response.json();
      if(currentKey()!==key)return false;
      valid=!!result.ok;message.textContent='';message.className='cancel-bill-check-message';if(valid){if(sourceField)window.clearInlineError(sourceField);}else{window.showInlineError(sourceField||fields.find(f=>(f.value||'').trim())||fields[0],result.message||'Only current inpatients are allowed in Billing Summary.');}
    }catch(e){checkedKey='';valid=false;message.textContent='';message.className='cancel-bill-check-message';window.showInlineError(sourceField||fields[0],'Unable to validate patient details. Please try again.');}
    finally{pending=false;}
    return valid;
  }
  fields.forEach(field=>{field.addEventListener('blur',()=>{validate(field);});field.addEventListener('input',()=>{checkedKey='';valid=false;message.textContent='';message.className='cancel-bill-check-message';window.clearInlineError(field);});});
  form.addEventListener('submit',async e=>{
    if(valid&&checkedKey===currentKey()&&!pending)return;
    e.preventDefault();
    const source=fields.find(f=>(f.value||'').trim())||fields[0];const ok=await validate(source);
    if(ok)form.requestSubmit();
    else {const first=fields.find(f=>(f.value||'').trim())||fields[0];if(first){first.focus();window.showInlineError(first,'Only current inpatients are allowed in Billing Summary.');}}
  });
});

// Unified inline validation: errors use one style and appear directly beneath the relevant control.
(function(){
  function fieldContainer(field){
    if(!field)return null;
    return field.closest('.field,.form-field,.form-group') || field.parentElement;
  }
  window.clearInlineError=function(field){
    if(!field)return;
    const box=fieldContainer(field);
    box?.querySelectorAll(':scope > .field-error').forEach(n=>n.remove());
    field.removeAttribute('aria-invalid');
    field.classList.remove('input-error');
  };
  window.showInlineError=function(field,message){
    if(!field){field=document.activeElement;}
    if(!field || !field.matches || !field.matches('input,select,textarea,button,a')){
      field=document.querySelector('form input:not([type=hidden]),form select,form textarea,form button[type=submit]');
    }
    if(!field)return;
    window.clearInlineError(field);
    const box=fieldContainer(field);
    if(!box)return;
    const error=document.createElement('div');
    error.className='field-error';error.setAttribute('role','alert');error.textContent=String(message||'Please check this field.');
    // Insert immediately after the control, keeping the message attached to that field.
    field.insertAdjacentElement('afterend',error);
    field.setAttribute('aria-invalid','true');field.classList.add('input-error');
  };
  // Replace browser-style JavaScript alerts with the same inline field message.
  window.alert=function(message){
    let field=document.activeElement;
    if(!field || !field.matches || !field.matches('input,select,textarea,button,a'))field=null;
    const msg=String(message||'Please check the entered information.');
    if(!field){
      const terms=[['uhid','uhid'],['mobile','mobile'],['patient name','patient_name'],['doctor','billDoctor'],['item','billItem'],['quantity','billQty'],['payment type','paymentType'],['payment method','paymentMethod'],['paid amount','paidAmount'],['discount','discount'],['ward','ward'],['room','room']];
      const lower=msg.toLowerCase();
      for(const [term,id] of terms){if(lower.includes(term)){const candidate=document.getElementById(id)||document.querySelector(`[name="${id}"]`);if(candidate){field=candidate;break;}}}
    }
    window.showInlineError(field,msg);
    if(field)field.focus({preventScroll:false});
  };
  document.addEventListener('input',e=>{if(e.target.matches('input,select,textarea'))window.clearInlineError(e.target);});
  document.addEventListener('change',e=>{if(e.target.matches('input,select,textarea'))window.clearInlineError(e.target);});
  document.addEventListener('invalid',e=>{
    e.preventDefault();
    const field=e.target;
    const message=field.validationMessage || 'Please complete this field correctly.';
    window.showInlineError(field,message);
    field.focus({preventScroll:false});
  },true);
  document.addEventListener('DOMContentLoaded',()=>{
    // Put server-side validation errors beside a related form field rather than in a page-wide banner.
    document.querySelectorAll('main > .alert.error, main .alert.error').forEach(node=>{
      const msg=(node.textContent||'').trim();
      let target=null;const lower=msg.toLowerCase();
      const mapping=[['uhid','uhid'],['mobile','mobile'],['patient name','patient_name'],['doctor','doctor'],['category','category'],['ward','ward'],['room','room'],['payment type','paymentType'],['payment method','paymentMethod'],['item','billItem'],['quantity','billQty']];
      for(const [term,id] of mapping){if(lower.includes(term)){target=document.getElementById(id)||document.querySelector(`[name="${id}"]`);if(target)break;}}
      if(!target)target=document.querySelector('form input:not([type=hidden]),form select,form textarea');
      if(target){window.showInlineError(target,msg);node.remove();}
    });
  });
})();
