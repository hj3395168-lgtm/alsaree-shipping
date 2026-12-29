/* السريع للاتصالات — محرك استيراد التكلفة والجرد الأسبوعي */
(function(){
  const $a=id=>document.getElementById(id);
  const clean=v=>String(v??'').trim();
  const digits=v=>clean(v).replace(/[٠-٩]/g,d=>'٠١٢٣٤٥٦٧٨٩'.indexOf(d)).replace(/[۰-۹]/g,d=>'۰۱۲۳۴۵۶۷۸۹'.indexOf(d));
  const money=v=>{const n=Number(digits(v).replace(/[,٬]/g,'').replace(/٫/g,'.'));return Number.isFinite(n)?n:0};
  const phone=v=>digits(v).replace(/\D/g,'');
  const esc=v=>typeof escapeHtml==='function'?escapeHtml(v):String(v??'');
  const dateOnly=v=>{const s=clean(v);const m=s.match(/^(\d{4}-\d{2}-\d{2})/);if(m)return m[1];const d=new Date(s);return Number.isNaN(d.getTime())?'':d.toISOString().slice(0,10)};
  function parseSalesAoA(aoa){
    return (aoa||[]).slice(1).map((r,i)=>{
      r=r||[];
      const d=clean(r[0]),name=clean(r[1]),cost=money(r[2]),beneficiary=phone(r[3]),status=clean(r[4]),tx=clean(r[5]),operator=clean(r[6]);
      return {row:i+2,date:d,day:dateOnly(d),packageName:name,cost,phone:beneficiary,status,transactionId:tx,operator};
    }).filter(x=>x.day&&(x.packageName||x.phone||x.cost||x.transactionId));
  }
  function matchOwner(p){
    const found=(db.customers||[]).filter(c=>customerPhones(c).includes(p));
    return {customer:found.length===1?found[0]:null,count:found.length};
  }
  function weekRange(rows){
    const dates=rows.map(x=>x.day).filter(Boolean).sort();
    if(!dates.length)return {start:'',end:''};
    const saturdayStart=value=>{const d=new Date(value+'T12:00:00');const shift=(d.getDay()-6+7)%7;d.setDate(d.getDate()-shift);return d.toISOString().slice(0,10);};
    const fridayEnd=value=>{const d=new Date(saturdayStart(value)+'T12:00:00');d.setDate(d.getDate()+6);return d.toISOString().slice(0,10);};
    return {start:saturdayStart(dates[0]),end:fridayEnd(dates[dates.length-1])};
  }
  function showSalesPreview(rows,fileName){
    pendingImport={rows,fileName,balances:[],customers:[],catalog:[],sourceType:'sales-cost'};
    const range=weekRange(rows);
    if($a('ws'))$a('ws').value=range.start;
    if($a('we'))$a('we').value=range.end;
    const done=rows.filter(x=>/منفذ|نجاح|completed|success/i.test(x.status)).length;
    const matched=rows.filter(x=>matchOwner(x.phone).count===1).length;
    const duplicateIds=rows.filter(x=>x.transactionId&&db.operations.some(o=>String(o.transactionId||'')===x.transactionId)).length;
    const box=$a('importPreview'); if(!box)return;
    box.classList.remove('hidden');
    box.innerHTML='<b>معاينة عمليات البيع — العمود C تكلفة</b><p class="hint">الملف: '+esc(fileName)+' · العمليات: '+rows.length+' · المنفذة: '+done+' · أرقام مستفيدة مرتبطة: '+matched+' · أرقام تحتاج مراجعة: '+(rows.length-matched)+' · أرقام عمليات موجودة مسبقاً: '+duplicateIds+'</p><p class="hint">لن تُعامل التكلفة كسعر بيع. سعر البيع يضاف من قائمة مراجعة التسعير بعد الاستيراد، ولا تُحتسب المديونية قبل اعتماده.</p><div class="table"><table><thead><tr><th>التاريخ</th><th>الخدمة</th><th>التكلفة</th><th>رقم المستفيد</th><th>الحالة</th><th>رقم العملية</th></tr></thead><tbody>'+rows.slice(0,12).map(x=>'<tr><td>'+esc(x.day)+'</td><td>'+esc(x.packageName)+'</td><td>'+fmt(x.cost)+'</td><td>'+esc(x.phone)+'</td><td>'+esc(x.status)+'</td><td>'+esc(x.transactionId||'—')+'</td></tr>').join('')+'</tbody></table></div><button class="btn green" onclick="confirmImport()">اعتماد ودمج عمليات التكلفة</button> <button class="btn light" onclick="cancelImport()">إلغاء</button>';
  }
  window.importReport=async function(inp){
    const f=inp.files&&inp.files[0];if(!f)return;
    try{
      $a('fileStatus').textContent='جارٍ قراءة ملف عمليات البيع A:E أو A:G...';
      if(!window.XLSX)throw new Error('قارئ Excel غير جاهز. أعد فتح التطبيق وحاول مرة أخرى.');
      let aoa;
      if(/\.csv$/i.test(f.name)){const txt=await f.text();aoa=txt.split(/\r?\n/).map(line=>line.split('\t').length>1?line.split('\t'):line.split(','));}
      else {const wb=XLSX.read(await f.arrayBuffer(),{type:'array',cellDates:false});const sheet=wb.Sheets[wb.SheetNames[0]];aoa=XLSX.utils.sheet_to_json(sheet,{header:1,raw:false,defval:''});}
      const header=(aoa[0]||[]).map(x=>clean(x));
      const hasDate=header.some(x=>/التاريخ|date/i.test(x));
      const hasCost=header.some(x=>/التكلفة|تكلفة|السعر|المبلغ|cost|price/i.test(x));
      const hasPhone=header.some(x=>/الجوال|الهاتف|رقم المستفيد|رقم التعبئة|رقم الهاتف|phone|mobile/i.test(x));
      if(header.length<5||!hasDate||!hasCost||!hasPhone)throw new Error('تعذر تمييز عناوين الملف. المطلوب خمسة أعمدة على الأقل: A التاريخ، B البيان، C التكلفة/السعر، D رقم المستفيد، E الحالة. ويمكن إضافة F رقم العملية وG المستخدم.');
      const rows=parseSalesAoA(aoa);if(!rows.length)throw new Error('لم نعثر على عمليات بتاريخ صحيح.');
      showSalesPreview(rows,f.name);$a('fileStatus').textContent='تمت قراءة الأعمدة A:E (ويمكن وجود F:G). راجع المعاينة قبل الاعتماد.';
    }catch(e){$a('fileStatus').textContent='تعذر الاستيراد: '+e.message;alert(e.message);}
  };
  window.confirmImport=async function(){
    if(!pendingImport||pendingImport.sourceType!=='sales-cost')return;
    const start=$a('ws').value,end=$a('we').value;
    if(!start||!end||end<start){alert('حدد بداية الأسبوع ونهايته بصورة صحيحة.');return;}
    let week=latestOpenWeek();
    if(week&&(String(week.start)!==String(start)||String(week.end)!==String(end))){alert('يوجد أسبوع مفتوح من '+week.start+' إلى '+week.end+'. أغلقه أولاً قبل بدء أسبوع جديد.');return;}
    const weekId=week?week.id:'week-'+Date.now();
    const existing=new Set((db.operations||[]).map(o=>o.transactionId?'ID:'+o.transactionId:(o.importKey||[o.date,o.packageName,o.cost,o.phone,o.status].join('|'))));
    let added=0,duplicates=0,unlinked=0,failed=0;
    for(const x of pendingImport.rows){
      const key=x.transactionId?'ID:'+x.transactionId:'FILE:'+pendingImport.fileName+'|ROW:'+x.row+'|'+[x.date,x.packageName,x.cost,x.phone,x.status].join('|');
      if(existing.has(key)){duplicates++;continue;}
      const beneficiaryMatch=matchOwner(x.phone),executed=/منفذ|نجاح|completed|success/i.test(x.status);
      if(!executed)failed++;
      // رقم التعبئة يعرّف المستفيد ومجموعة تسعيره فقط؛ لا يحدد صاحب الحساب.
      // كل عملية مستوردة تنتظر تحديد صاحب الطلب صراحةً.
      unlinked++;
      db.operations.push({id:'op-'+Date.now()+'-'+added,transactionId:x.transactionId||'',importKey:key,sourceFile:pendingImport.fileName,sourceRow:x.row,weekId,date:x.date,packageName:x.packageName,cost:x.cost,costPrice:x.cost,salePrice:null,phone:x.phone,status:x.status,operator:x.operator||'',customerId:null,customerName:'',requesterCustomerId:null,beneficiaryCustomerId:beneficiaryMatch.customer?beneficiaryMatch.customer.id:null,beneficiaryName:beneficiaryMatch.customer?beneficiaryMatch.customer.name:'',beneficiaryKind:beneficiaryMatch.customer?beneficiaryMatch.customer.kind:'',needsReview:executed,reviewReason:executed?'يلزم تحديد صاحب الطلب؛ رقم التعبئة يحدد المستفيد فقط':'',needsPrice:executed,saleMode:'credit',executed});
      existing.add(key);added++;
    }
    if(week){week.file=[week.file,pendingImport.fileName].filter(Boolean).join(' + ');week.operationCount=weekOps(week).length;week.status='بانتظار التسعير والمراجعة';}
    else {week={id:weekId,name:'الأسبوع '+((db.weeks||[]).length+1),start,end,file:pendingImport.fileName,createdAt:new Date().toISOString(),status:'بانتظار التسعير والمراجعة',operationCount:added,sourceType:'sales-cost'};db.weeks.push(week);}
    await save();pendingImport=null;$a('importPreview').classList.add('hidden');$a('fileStatus').textContent='تم استيراد '+added+' عملية تكلفة. لم تُحتسب التكلفة كسعر بيع.';
    renderWeeks();refresh();renderCustomers();renderAccountingDashboard();
    alert('تم الدمج: '+added+' عملية جديدة، '+duplicates+' مكررة، '+unlinked+' تحتاج ربط صاحب الرقم، '+failed+' غير منفذة. أدخل سعر البيع للعمليات المنفذة قبل اعتماد مديونياتها.');
  };
  window.previewPasted=function(){
    const txt=$a('pasteOps')?.value.trim();if(!txt){alert('الصق بيانات ملف العمليات أولاً.');return;}
    const aoa=txt.split(/\r?\n/).map(x=>x.split('\t'));
    const rows=parseSalesAoA(aoa);if(!rows.length){alert('لم يتم التعرف على صفوف A:G.');return;}
    showSalesPreview(rows,'بيانات عمليات ملصقة A:G');
  };
  window.linkOperationOwner=async function(id){
    const o=db.operations.find(x=>String(x.id)===String(id));if(!o)return;
    const cid=$a('owner-'+id)?.value,c=db.customers.find(x=>String(x.id)===String(cid));
    if(!c){alert('اختر العميل الذي أرسل الطلب (صاحب الحساب).');return;}
    o.customerId=c.id;o.customerName=c.name;o.requesterCustomerId=c.id;o.needsReview=false;o.reviewReason='';
    const beneficiaryMatch=matchOwner(o.phone);
    o.beneficiaryCustomerId=beneficiaryMatch.customer?beneficiaryMatch.customer.id:null;
    o.beneficiaryName=beneficiaryMatch.customer?beneficiaryMatch.customer.name:'';
    o.beneficiaryKind=beneficiaryMatch.customer?beneficiaryMatch.customer.kind:'';
    if(c.creditBlocked)o.saleMode='cash';
    await save();renderAccountingDashboard();
  };
  window.saveOperationReview=async function(id){
    const o=db.operations.find(x=>String(x.id)===String(id));if(!o)return;
    const price=$a('sp-'+id)?.value,mode=$a('sm-'+id)?.value||'credit';
    if(price===''||price==null||!Number.isFinite(Number(digits(price)))||Number(digits(price))<0){alert('أدخل سعر بيع صحيحاً.');return;}
    const customer=db.customers.find(c=>String(c.id)===String(o.customerId)),w=latestOpenWeek(),sale=Number(digits(price));
    if(mode==='credit'&&customer&&w){
      const current=outstandingFor(customer,w).balance,limit=Number(customer.creditLimit||3000);
      if(customer.creditBlocked&&current>0){alert('هذا العميل موقوف عنه البيع الآجل بسبب مديونية سابقة. يمكنك تسجيل العملية نقداً.');return;}
      if(current+sale>limit){alert('العملية ستتجاوز السقف الائتماني ('+fmt(limit)+'). اختر البيع النقدي أو راجع التحصيل.');return;}
    }
    o.salePrice=sale;o.saleMode=mode;o.needsPrice=false;o.priceApproved=true;
    await save();renderAccountingDashboard();if(selected)choose(selected.id);
  };
  window.setOperationSalePrice=async function(id,value){
    const o=db.operations.find(x=>String(x.id)===String(id));if(!o)return;
    const v=digits(value).replace(/[,٬]/g,'');
    if(v===''||!Number.isFinite(Number(v))||Number(v)<0){alert('أدخل سعر بيع صحيحاً.');return;}
    o.salePrice=Number(v);o.needsPrice=false;o.priceApproved=true;
    await save();renderAccountingDashboard();if(selected)choose(selected.id);
  };
  function weekOps(w){return (db.operations||[]).filter(o=>String(o.weekId)===String(w.id));}
  function outstandingFor(c,w){
    const ops=weekOps(w).filter(o=>String(o.customerId)===String(c.id)&&o.executed&&!o.needsReview);
    const sales=ops.filter(o=>o.saleMode!=='cash').reduce((n,o)=>n+Number(o.salePrice||0),0);
    const paid=(db.settlements||[]).filter(p=>String(p.weekId)===String(w.id)&&String(p.customerId)===String(c.id)).reduce((n,p)=>n+Number(p.amount||0),0);
    return {sales,paid,opening:Number(c.previous||0),balance:Number(c.previous||0)+sales-paid};
  }
  function latestOpenWeek(){return [...(db.weeks||[])].reverse().find(w=>w.status!=='مقفل')||null;}
  window.recordWeeklyPayment=async function(){
    const cid=$a('settleCustomer')?.value,amount=money($a('settleAmount')?.value),method=$a('settleMethod')?.value||'نقدي';
    const w=latestOpenWeek();
    const c=db.customers.find(x=>String(x.id)===String(cid));
    if(!c||amount<=0){alert('اختر العميل وأدخل مبلغ التحصيل.');return;}
    db.settlements=db.settlements||[];
    if(w){
      db.settlements.push({id:'pay-'+Date.now(),weekId:w.id,customerId:c.id,amount,method,date:new Date().toISOString()});
      if(c.creditBlocked&&outstandingFor(c,w).balance<=0)c.creditBlocked=false;
    }else{
      if(Number(c.previous||0)<=0){alert('لا يوجد على هذا العميل رصيد سابق للتحصيل.');return;}
      c.previous=Number(c.previous||0)-amount;c.creditBlocked=c.previous>0;
      db.settlements.push({id:'pay-opening-'+Date.now(),weekId:'opening',customerId:c.id,amount,method,date:new Date().toISOString()});
    }
    await save();$a('settleAmount').value='';renderAccountingDashboard();renderCustomers();alert('تم تسجيل التحصيل على حساب '+c.name+'.');
  };
  window.closeCurrentWeek=async function(){
    const w=latestOpenWeek();if(!w){alert('لا يوجد أسبوع مفتوح للإقفال.');return;}
    const ops=weekOps(w),unpriced=ops.filter(o=>o.executed&&!o.needsReview&&(o.salePrice===null||o.salePrice===undefined||o.needsPrice));
    const unlinked=ops.filter(o=>o.executed&&o.needsReview);
    if(unpriced.length||unlinked.length){alert('لا يمكن إقفال الأسبوع قبل المراجعة. أسعار بيع ناقصة: '+unpriced.length+'، أرقام مستفيدة غير مربوطة: '+unlinked.length+'.');return;}
    const entries=[];
    for(const c of db.customers){
      const v=outstandingFor(c,w);if(v.opening||v.sales||v.paid){
        const balance=v.balance;
        c.previous=balance;c.creditBlocked=balance>0;c.paid=0;c.lastClosedWeek=w.id;
        entries.push({customerId:c.id,name:c.name,opening:v.opening,sales:v.sales,paid:v.paid,closing:balance,creditBlocked:c.creditBlocked,creditLimit:Number(c.creditLimit||3000)});
      }
    }
    w.status='مقفل';w.closedAt=new Date().toISOString();w.closingCount=entries.length;
    db.closings=db.closings||[];db.closings.push({id:'close-'+w.id,weekId:w.id,start:w.start,end:w.end,closedAt:w.closedAt,entries});
    await save();renderWeeks();renderAccountingDashboard();renderCustomers();
    alert('تم إقفال الأسبوع. رُحّلت الأرصدة غير المسددة كما هي، وأُوقف البيع الآجل للمدينين مع استمرار البيع النقدي.');
  };
  window.renderAccountingDashboard=function(){
    const box=$a('accountingDashboard');if(!box)return;
    const w=latestOpenWeek();
    if(!w){
      const debtors=(db.customers||[]).filter(c=>Number(c.previous||0)>0);
      box.innerHTML='<div class="entry"><b>الأرصدة القديمة الموقوف عنها الآجل</b><p class="hint">الديون القديمة لا يسمح لها بالشراء الآجل. يمكن التحصيل منها، والشراء النقدي يبقى مسموحاً.</p><div class="table"><table><thead><tr><th>العميل</th><th>الرصيد القديم</th><th>السقف</th><th>الحالة</th></tr></thead><tbody>'+debtors.map(c=>'<tr><td>'+esc(c.name)+'</td><td>'+fmt(c.previous)+'</td><td>'+fmt(c.creditLimit||3000)+'</td><td>آجل موقوف</td></tr>').join('')+'</tbody></table></div></div>'+
      '<div class="entry"><b>تسجيل تحصيل رصيد سابق</b><div class="grid" style="margin-top:8px"><div><label>العميل</label><select id="settleCustomer" class="field"><option value="">اختر العميل</option>'+db.customers.map(c=>'<option value="'+esc(c.id)+'">'+esc(c.name)+'</option>').join('')+'</select></div><div><label>المبلغ</label><input id="settleAmount" class="field" type="number" min="1" inputmode="decimal" placeholder="المبلغ المحصل"></div><div><label>طريقة التحصيل</label><select id="settleMethod" class="field"><option>نقدي</option><option>تحويل</option></select></div><div style="display:flex;align-items:end"><button class="btn green" style="width:100%" onclick="recordWeeklyPayment()">تسجيل التحصيل</button></div></div></div>'+
      '<div class="entry"><b>بدء جرد جديد</b><p class="hint">ارفع ملف عمليات A:E أو A:G لبدء الأسبوع. يبدأ الأسبوع السبت وينتهي الجمعة.</p></div>';return;
    }
    const ops=weekOps(w),done=ops.filter(o=>o.executed),cost=done.reduce((n,o)=>n+Number(o.cost||0),0),sale=done.reduce((n,o)=>n+Number(o.salePrice||0),0),unpriced=done.filter(o=>!o.needsReview&&(o.salePrice==null||o.needsPrice)).length,unlinked=done.filter(o=>o.needsReview).length;
    const customers=db.customers.map(c=>{const v=outstandingFor(c,w);return {...c,...v,limit:Number(c.creditLimit||3000)}}).filter(c=>c.balance>0||c.sales>0).sort((a,b)=>b.balance-a.balance);
    const totalPaid=(db.settlements||[]).filter(p=>String(p.weekId)===String(w.id)).reduce((n,p)=>n+Number(p.amount||0),0),cashSales=done.filter(o=>o.saleMode==='cash'&&o.salePrice!=null).reduce((n,o)=>n+Number(o.salePrice||0),0);
    const over=customers.filter(c=>c.balance>c.limit).length,blocked=customers.filter(c=>c.creditBlocked).length,today=new Date(Date.now()-new Date().getTimezoneOffset()*60000).toISOString().slice(0,10),todayOps=done.filter(o=>String(o.date).slice(0,10)===today),todayCost=todayOps.reduce((n,o)=>n+Number(o.cost||0),0),todaySale=todayOps.reduce((n,o)=>n+Number(o.salePrice||0),0);
    box.innerHTML='<div class="entry"><div class="row"><b>الجرد الحالي</b><span class="hint">'+esc(w.start)+' إلى '+esc(w.end)+'</span></div><div class="summary"><div class="sum"><small>عمليات منفذة</small><b>'+done.length+'</b></div><div class="sum"><small>إجمالي التكلفة</small><b>'+fmt(cost)+'</b></div><div class="sum"><small>سعر البيع المسجل</small><b>'+fmt(sale)+'</b></div><div class="sum"><small>التحصيلات</small><b>'+fmt(totalPaid)+'</b></div><div class="sum"><small>تحتاج تسعير</small><b>'+unpriced+'</b></div><div class="sum"><small>تحتاج ربط</small><b>'+unlinked+'</b></div></div><p class="hint">عملاء موقوف عنهم الآجل: '+blocked+' · متجاوزون السقف: '+over+' · السقف الافتراضي لكل عميل: 3,000 ريال.</p></div>'+
      '<div class="entry"><b>ملخص الجرد اليومي · '+esc(today)+'</b><div class="summary"><div class="sum"><small>عمليات اليوم</small><b>'+todayOps.length+'</b></div><div class="sum"><small>تكلفة اليوم</small><b>'+fmt(todayCost)+'</b></div><div class="sum"><small>بيع اليوم المسجل</small><b>'+fmt(todaySale)+'</b></div></div></div>'+
      '<div class="entry"><b>تسجيل تحصيل أسبوعي</b><div class="grid" style="margin-top:8px"><div><label>العميل</label><select id="settleCustomer" class="field"><option value="">اختر العميل</option>'+db.customers.map(c=>'<option value="'+esc(c.id)+'">'+esc(c.name)+'</option>').join('')+'</select></div><div><label>المبلغ</label><input id="settleAmount" class="field" type="number" min="1" inputmode="decimal" placeholder="المبلغ المحصل"></div><div><label>طريقة التحصيل</label><select id="settleMethod" class="field"><option>نقدي</option><option>تحويل</option><option>جزئي</option></select></div><div style="display:flex;align-items:end"><button class="btn green" style="width:100%" onclick="recordWeeklyPayment()">تسجيل التحصيل</button></div></div></div>'+
      '<div class="entry"><b>تحديد صاحب الطلب للعمليات المستوردة</b><p class="hint">رقم التعبئة يعرض اسم المستفيد المعتمد إن وجد، لكن اختر هنا العميل الذي أرسل الطلب؛ العملية والمديونية ستُسجل على حسابه.</p><div class="table"><table><thead><tr><th>التاريخ</th><th>الخدمة</th><th>رقم المستفيد</th><th>المستفيد المعتمد</th><th>صاحب الطلب</th><th>حفظ</th></tr></thead><tbody>'+done.filter(o=>o.needsReview).slice(0,100).map(o=>'<tr><td>'+esc(String(o.date).slice(0,10))+'</td><td>'+esc(o.packageName)+'</td><td>'+esc(o.phone)+'</td><td>'+esc(o.beneficiaryName||'غير معروف')+'</td><td><select id="owner-'+esc(o.id)+'" class="field"><option value="">اختر العميل</option>'+db.customers.map(c=>'<option value="'+esc(c.id)+'">'+esc(c.name)+'</option>').join('')+'</select></td><td><button class="btn light" data-id="'+esc(o.id)+'" onclick="linkOperationOwner(this.dataset.id)">ربط</button></td></tr>').join('')+'</tbody></table></div></div>'+
      '<div class="entry"><b>مراجعة أسعار البيع</b><p class="hint">التكلفة من العمود C. أدخل سعر البيع الفعلي المعتمد لكل عملية منفذة؛ لا يضع التطبيق هامش ربح تلقائياً.</p><div class="table"><table><thead><tr><th>التاريخ</th><th>صاحب الطلب</th><th>رقم التعبئة / المستفيد</th><th>الخدمة</th><th>التكلفة</th><th>سعر البيع</th><th>طريقة البيع</th><th>حفظ</th></tr></thead><tbody>'+done.filter(o=>!o.needsReview&&(o.salePrice==null||o.needsPrice)).slice(0,100).map(o=>'<tr><td>'+esc(String(o.date).slice(0,10))+'</td><td>'+esc(o.customerName||'—')+'</td><td>'+esc(o.phone||'')+' · '+esc(o.beneficiaryName||'اسم غير معتمد')+'</td><td>'+esc(o.packageName)+'</td><td>'+fmt(o.cost)+'</td><td><input id="sp-'+esc(o.id)+'" class="field" type="number" min="0" inputmode="decimal" placeholder="البيع" style="min-width:90px"></td><td><select id="sm-'+esc(o.id)+'" class="field"><option value="credit" '+(o.saleMode!=='cash'?'selected':'')+'>آجل</option><option value="cash" '+(o.saleMode==='cash'?'selected':'')+'>نقدي</option></select></td><td><button class="btn light" onclick="saveOperationReview(\''+esc(o.id)+'\')">حفظ</button></td></tr>').join('')+'</tbody></table></div></div>'+
      '<div class="entry"><b>متابعة السقوف والديون</b><div class="table"><table><thead><tr><th>العميل</th><th>الرصيد السابق</th><th>مبيعات الأسبوع</th><th>المحصل</th><th>المتبقي</th><th>السقف</th><th>الحالة</th></tr></thead><tbody>'+customers.map(c=>'<tr><td>'+esc(c.name)+'</td><td>'+fmt(c.opening)+'</td><td>'+fmt(c.sales)+'</td><td>'+fmt(c.paid)+'</td><td>'+fmt(c.balance)+'</td><td>'+fmt(c.limit)+'</td><td>'+((c.creditBlocked&&c.balance>0)?'<b style="color:#b42318">آجل موقوف</b>':c.balance>=c.limit?'<b style="color:#b45309">السقف مستنفد</b>':'<b style="color:#16804d">آجل متاح</b>')+'</td></tr>').join('')+'</tbody></table></div></div>'+
      '<div class="entry"><b>إقفال الأسبوع</b><p class="hint">لا يُقفل الأسبوع قبل تسعير كل العمليات المنفذة وربط أرقام المستفيدين. المديونية غير المسددة تنتقل للأسبوع التالي، ويُوقف البيع الآجل ويظل النقدي مسموحاً.</p><button class="btn red" onclick="closeCurrentWeek()">إقفال الأسبوع وترحيل المتبقي</button></div>';
  };
  const oldRenderWeeks=window.renderWeeks;
  window.renderWeeks=function(){if(typeof oldRenderWeeks==='function')oldRenderWeeks();renderAccountingDashboard();};
  const oldShow=window.show;
  window.show=function(id,el){if(typeof oldShow==='function')oldShow(id,el);if(id==='operations')renderAccountingDashboard();};
  const oldChoose=window.choose;
  window.choose=function(id){if(typeof oldChoose==='function')oldChoose(id);};
  // Keep default credit policy visible on customer records; cash purchases are never blocked here.
  window.customerCreditStatus=function(c){return c.creditBlocked?'البيع الآجل موقوف — النقدي مسموح':'البيع الآجل متاح ضمن سقف 3,000 ريال';};
  window.balanceOf=function(c){const w=latestOpenWeek();if(!w)return Number(c.previous||0);return outstandingFor(c,w).balance;};
  document.addEventListener('DOMContentLoaded',()=>renderAccountingDashboard());
  setTimeout(()=>renderAccountingDashboard(),700);
})();