// static/app.js — نسخه‌ی پایدار

// ابزارک‌ها
function setNote(sel, text){ const el = document.querySelector(sel); if(el) el.textContent = text || ''; }
function showLink(sel, show){ const el = document.querySelector(sel); if(el) el.style.display = show ? 'inline-block' : 'none'; }

async function api(path, opts = {}){
  // اگر بدنه FormData باشد، نباید Content-Type را خودمان ست کنیم
  const isForm = (opts.body instanceof FormData);
  const baseHeaders = { 'Accept': 'application/json' };
  const headers = isForm ? baseHeaders : { ...baseHeaders, 'Content-Type': 'application/json' };

  const res = await fetch(path, { ...opts, headers: { ...headers, ...(opts.headers||{}) } });
  let data = null;
  try { data = await res.json(); } catch { data = { ok:false, error:'پاسخ نامعتبر از سرور' }; }
  if(!res.ok) throw new Error(data?.error || `HTTP ${res.status}`);
  return data;
}

async function refreshStatus(){
  setNote('#statusBox', 'در حال دریافت وضعیت…');
  try{
    const d = await api('/api/status');
    if(d.ok){
      setNote('#statusBox', `اتصال برقرار ✅\nتعداد ردیف‌های دیتابیس: ${Number(d.rows_in_db||0).toLocaleString('fa-IR')}`);
    }else{
      setNote('#statusBox', `❗️ ${d.error || d.message || 'خطا در وضعیت'}`);
    }
  }catch(err){
    setNote('#statusBox', `❌ خطا در ارتباط: ${err.message}`);
  }
}

function hookButtons(){
  const btnIngest = document.querySelector('#btnIngest');
  const btnReset  = document.querySelector('#btnReset');
  const btnTrain  = document.querySelector('#btnTrain');
  const btnPromo  = document.querySelector('#btnUploadPromo');

  // Ingest
  btnIngest?.addEventListener('click', async ()=>{
    setNote('#ingestResult', 'در حال درج از اکسل…');
    showLink('#downloadReport', false);
    try{
      const d = await api('/api/ingest', { method:'POST' });
      if(d.ok){
        const s = d.stats || {};
        const lines = [
          '✅ درج انجام شد',
          `کل ردیف‌های اکسل: ${Number(s.total_rows_excel||0).toLocaleString('fa-IR')}`,
          `ردیف‌های یکتای کلید: ${Number(s.unique_rows_excel||0).toLocaleString('fa-IR')}`,
          `تکراری داخل خود اکسل: ${Number(s.self_dups_in_excel||0).toLocaleString('fa-IR')}`,
          `تکراری نسبت به DB: ${Number(s.dup_vs_db||0).toLocaleString('fa-IR')}`,
          `انتظار برای درج: ${Number(s.expected_to_insert||0).toLocaleString('fa-IR')}`,
          `واقعاً درج شد: ${Number(s.actually_inserted||0).toLocaleString('fa-IR')}`,
        ].join('\n');
        setNote('#ingestResult', lines);
        showLink('#downloadReport', !!d.report_available);
      }else{
        setNote('#ingestResult', `⚠️ ${d.error || d.message || 'عملیات ناموفق'}`);
      }
    }catch(err){
      setNote('#ingestResult', `❌ خطا: ${err.message}`);
    }finally{
      refreshStatus();
    }
  });

  // Reset
  btnReset?.addEventListener('click', async ()=>{
    const dropFile    = !!document.querySelector('#dropFile')?.checked;
    const ingestAfter = !!document.querySelector('#ingestAfter')?.checked;
    setNote('#resetResult', 'در حال ریست دیتابیس…');
    try{
      const d = await api('/api/reset', {
        method:'POST',
        body: JSON.stringify({ drop_file: dropFile, ingest_after: ingestAfter })
      });
      if(d.ok){
        const lines = [
          '✅ ریست انجام شد',
          dropFile ? 'فایل DB حذف شد.' : 'ساختار DB ریست شد.',
        ];
        if(d.ingested){
          const s = d.stats || {};
          lines.push('— سپس درج از اکسل انجام شد:');
          lines.push(`  درج واقعی: ${Number(s.actually_inserted||0).toLocaleString('fa-IR')}`);
        }
        setNote('#resetResult', lines.join('\n'));
      }else{
        setNote('#resetResult', `⚠️ ${d.error || 'ریست ناموفق'}`);
      }
    }catch(err){
      setNote('#resetResult', `❌ خطا: ${err.message}`);
    }finally{
      showLink('#downloadReport', false);
      showLink('#downloadPreds', false);
      refreshStatus();
    }
  });

  // Train
  btnTrain?.addEventListener('click', async ()=>{
    setNote('#trainResult', 'در حال آموزش مدل‌ها…');
    showLink('#downloadPreds', false);
    try{
      const d = await api('/api/train');
      if(d.ok){
        const m = d.metrics || {};
        const lines = [
          '✅ آموزش به پایان رسید',
          `بهترین مدل: ${m.best_model || '—'}`,
          `R²: ${typeof m.r2 === 'number' ? m.r2.toLocaleString('fa-IR') : '—'}`,
          `نمونهٔ پیش‌نمایش ردیف‌ها: ${Array.isArray(d.preview) ? d.preview.length.toLocaleString('fa-IR') : '—'}`,
        ].join('\n');
        setNote('#trainResult', lines);
        showLink('#downloadPreds', !!d.download_ready);
      }else{
        setNote('#trainResult', `⚠️ ${d.error || 'آموزش ناموفق'}`);
      }
    }catch(err){
      setNote('#trainResult', `❌ خطا: ${err.message}`);
    }
  });

  // Upload Promo
  btnPromo?.addEventListener('click', async ()=>{
    const f = document.querySelector('#promoFile')?.files?.[0];
    const note = (t)=> setNote('#promoNote', t);
    if(!f){ note('هیچ فایلی انتخاب نشده.'); return; }

    const fd = new FormData();
    fd.append('file', f);

    note('در حال آپلود…');
    try{
      // اینجا مستقیم fetch می‌زنیم تا Content-Type خودکار تنظیم شود
      const res = await fetch('/api/promo/upload', { method:'POST', body: fd });
      const d = await res.json();
      if(res.ok && d.ok){
        note(`✅ ذخیره شد. بازه‌ها: ${d.result?.promo_ranges ?? 0} — ردیف‌های به‌روزشده: ${d.result?.updated_rows ?? 0}`);
      }else{
        note('❌ خطا: ' + (d.error || `HTTP ${res.status}`));
      }
    }catch(err){
      note('❌ خطا: ' + err.message);
    }
  });
}

// یک‌بار برای همه
window.addEventListener('DOMContentLoaded', ()=>{
  refreshStatus();
  hookButtons();
});
