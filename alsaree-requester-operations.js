/* منفذ العمليات: ربط صاحب الطلب بالمستفيد مع حفظ التكلفة منفصلة عن البيع */
(function(){
 const $=id=>document.getElementById(id), esc=s=>typeof escapeHtml==='function'?escapeHtml(s):String(s??'');
 const digits=s=>String(s??'').replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/\D/g,'');
 const beneficiaryFor=phone=>{const p=digits(phone),matches=(db.customers||[]).filter(x=>typeof customerPhones==='function'?customerPhones(x).includes(p):[digits(x.phone),...(String(x.extra||'').split(/[,،;\\s]+/).map(digits))].includes(p));return matches.length===1?matches[0]:null;};
 const fmtMoney=n=>typeof fmt==='function'?fmt(n):String(n||0);
 function ownerTools(){
  const host=$('accountingDashboard'); if(!host||!window.db)return;
  let panel=$('requesterOperationsPanel');
  if(!panel){panel=document.createElement('div');panel.id='requesterOperationsPanel';panel.className='entry';host.appendChild(panel);}
  const customers=db.customers||[], open=(db.weeks||[]).slice().reverse().find(w=>w.status!=='مقفل');
  const pending=(db.operations||[]).filter(o=>o.executed&&(o.needsReview||!o.customerId));
  panel.innerHTML='<b>منفذ العمليات — صاحب الطلب والمستفيد</b>'+
   '<p class="hint">اختر العميل الذي أرسل الطلب، ثم رقم المستفيد ومبلغ التكلفة. تُسجل العملية على حساب صاحب الطلب، ولا يُعامل رقم المستفيد كصاحب الحساب. تكلفة العملية منفصلة عن سعر البيع.</p>'+
   '<div class="grid" style="margin-top:10px">'+
   '<div><label>العميل المرسل (صاحب الطلب)</label><select id="requesterCustomer" class="field"><option value="">اختر العميل المرسل</option>'+customers.map(c=>'<option value="'+esc(c.id)+'">'+esc(c.name)+'</option>').join('')+'</select></div>'+
   '<div><label>رقم الجوال المستفيد</label><input id="requesterBeneficiary" class="field" inputmode="numeric" placeholder="رقم المستفيد"></div>'+
   '<div><label>مبلغ العملية / التكلفة</label><input id="requesterAmount" class="field" type="number" min="0" step="0.01" inputmode="decimal" placeholder="المبلغ"></div>'+
   '<div><label>نوع التعبئة / البيان</label><input id="requesterService" class="field" placeholder="مثال: سداد يمن موبايل"></div>'+
   '<div><label>تاريخ ووقت الطلب</label><input id="requesterDate" class="field" type="datetime-local" value="'+new Date(Date.now()-new Date().getTimezoneOffset()*60000).toISOString().slice(0,16)+'"></div>'+
   '<div style="display:flex;align-items:end"><button class="btn green" style="width:100%" onclick="saveRequesterOperation()">حفظ العملية على حساب المرسل</button></div></div>'+
   '<p class="hint">سعر البيع غير محدد عند الحفظ؛ سيظهر لاحقاً في قائمة التسعير. لا تُضاف التكلفة إلى مديونية العميل.</p>'+
   '<div style="margin-top:14px"><b>العمليات المستوردة التي تنتظر تحديد صاحب الطلب ('+pending.length+')</b>'+
   (pending.length?'<div class="table"><table><thead><tr><th>التاريخ</th><th>البيان</th><th>رقم المستفيد</th><th>التكلفة</th><th>صاحب الطلب</th><th>حفظ الرقم</th><th>ربط</th></tr></thead><tbody>'+
   pending.map(o=>'<tr><td>'+esc(String(o.date||'').replace('T',' ').slice(0,16))+'</td><td>'+esc(o.packageName||'')+'</td><td>'+esc(o.phone||'')+'</td><td>'+fmtMoney(o.cost)+'</td><td><select id="requester-'+esc(o.id)+'" class="field"><option value="">اختر المرسل</option>'+customers.map(c=>'<option value="'+esc(c.id)+'">'+esc(c.name)+'</option>').join('')+'</select></td><td><input id="savephone-'+esc(o.id)+'" type="checkbox" checked aria-label="إضافة رقم المستفيد لقائمة العميل"></td><td><button class="btn light" onclick="linkToRequester(\''+esc(o.id)+'\')">ربط</button></td></tr>').join('')+
   '</tbody></table></div>':'<p class="hint">لا توجد عمليات غير مرتبطة حالياً.</p>')+'</div>';
 }
 window.linkToRequester=async function(id){
  const o=(db.operations||[]).find(x=>String(x.id)===String(id));if(!o)return;
  const cid=$('requester-'+id)?.value,c=(db.customers||[]).find(x=>String(x.id)===String(cid));
  if(!c){alert('اختر العميل الذي أرسل الطلب.');return;}
  o.customerId=c.id;o.customerName=c.name;o.requesterCustomerId=c.id;o.needsReview=false;o.reviewReason='';
  const beneficiary=beneficiaryFor(o.phone);o.beneficiaryCustomerId=beneficiary?beneficiary.id:null;o.beneficiaryName=beneficiary?beneficiary.name:'';o.beneficiaryKind=beneficiary?beneficiary.kind:'';
  if($('savephone-'+id)?.checked&&o.phone){
   const all=[...(c.extra||'').split(/[,،;\s]+/),digits(o.phone)].map(digits).filter(Boolean);
   c.extra=[...new Set(all.filter(p=>p!==digits(c.phone)))].join(',');
  }
  await save();renderAccountingDashboard();if(typeof refresh==='function')refresh();if(typeof renderCustomers==='function')renderCustomers();if(typeof selected!=='undefined'&&selected&&typeof choose==='function')choose(selected.id);
  alert('تم ربط العملية بحساب '+c.name+( $('savephone-'+id)?.checked?' وحفظ رقم المستفيد ضمن أرقامه التابعة.':'.'));
 };
 window.saveRequesterOperation=async function(){
  const c=(db.customers||[]).find(x=>String(x.id)===String($('requesterCustomer')?.value));
  const beneficiary=digits($('requesterBeneficiary')?.value),amountRaw=String($('requesterAmount')?.value??'').replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d)).replace(/[,٬]/g,'').replace(/٫/g,'.'),amount=Number(amountRaw);
  const service=$('requesterService')?.value.trim(),date=$('requesterDate')?.value;
  if(!c){alert('اختر العميل المرسل صاحب الطلب.');return;}
  if(!beneficiary){alert('أدخل رقم الجوال المستفيد.');return;}
  if(!Number.isFinite(amount)||amount<0||!service||!date){alert('أكمل المبلغ والبيان وتاريخ ووقت الطلب.');return;}
  const dt=new Date(date);if(Number.isNaN(dt.getTime())){alert('تاريخ ووقت الطلب غير صحيح.');return;}
  const week=(db.weeks||[]).slice().reverse().find(w=>w.status!=='مقفل');
  if(!week){alert('ابدأ أسبوعاً وارفع ملف المبيعات أولاً قبل تسجيل العملية.');return;}
  const beneficiaryCustomer=beneficiaryFor(beneficiary);
  db.operations.push({id:'op-request-'+Date.now(),weekId:week.id,date:dt.toISOString(),packageName:service,cost:amount,costPrice:amount,salePrice:null,phone:beneficiary,status:'منفذ',executed:true,customerId:c.id,customerName:c.name,requesterCustomerId:c.id,beneficiaryCustomerId:beneficiaryCustomer?beneficiaryCustomer.id:null,beneficiaryName:beneficiaryCustomer?beneficiaryCustomer.name:'',beneficiaryKind:beneficiaryCustomer?beneficiaryCustomer.kind:'',needsReview:false,needsPrice:true,priceApproved:false,saleMode:'credit',source:'منفذ العمليات'});
  const all=[...(c.extra||'').split(/[,،;\s]+/),beneficiary].map(digits).filter(Boolean);
  c.extra=[...new Set(all.filter(p=>p!==digits(c.phone)))].join(',');
  await save();$('requesterBeneficiary').value='';$('requesterAmount').value='';$('requesterService').value='';
  renderAccountingDashboard();if(typeof renderCustomers==='function')renderCustomers();alert('تم حفظ العملية على حساب '+c.name+'، وحفظ رقم المستفيد ضمن أرقامه التابعة. التكلفة محفوظة منفصلة وسعر البيع ينتظر التسعير.');
 };
 const old=window.renderAccountingDashboard;
 if(typeof old==='function')window.renderAccountingDashboard=function(){old();ownerTools();};
 document.addEventListener('DOMContentLoaded',()=>setTimeout(ownerTools,800));
 setTimeout(ownerTools,1200);
})();