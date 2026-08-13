/*
 * Lumi — application logic
 * Extracted from the single-file build into one module for readability.
 * Loaded at end of <body>; depends on js/vendor/chart.min.js (loaded first).
 */

/* Demo build: export/upload libraries (screenshot->PDF, jsPDF, PptxGenJS, PDF parsing)
   are intentionally omitted so this stays a single self-contained file with no network
   dependency. These no-op guards keep the UI intact and show a friendly notice if an
   export or file-upload action is triggered. */
(function(){
  function notice(){ try{ alert('Export and file-upload features are disabled in this self-contained demo build.'); }catch(e){} }
  window.__lumiDemoNotice = notice;
  if(typeof window.html2canvas==='undefined'){
    window.html2canvas=function(){ notice(); var c=document.createElement('canvas'); c.width=c.height=1; return Promise.resolve(c); };
  }
  if(typeof window.jspdf==='undefined'){
    var pdfObj={ addImage:function(){}, addPage:function(){}, save:function(){ notice(); }, output:function(){ return ''; },
      text:function(){}, setFontSize:function(){}, setFont:function(){}, setTextColor:function(){}, setFillColor:function(){},
      rect:function(){}, line:function(){}, addFont:function(){}, splitTextToSize:function(){ return ['']; },
      internal:{ pageSize:{ getWidth:function(){return 210;}, getHeight:function(){return 297;}, width:210, height:297 } } };
    window.jspdf={ jsPDF:function(){ notice(); return pdfObj; } };
  }
  if(typeof window.PptxGenJS==='undefined'){
    window.PptxGenJS=function(){ notice(); var slide={ addText:function(){return slide;}, addImage:function(){return slide;},
      addShape:function(){return slide;}, addTable:function(){return slide;}, background:{} };
      return { addSlide:function(){ return slide; }, writeFile:function(){ return Promise.resolve(); },
        defineSlideMaster:function(){}, defineLayout:function(){}, layout:'', author:'', company:'', subject:'', title:'' }; };
  }
  if(typeof window.pdfjsLib==='undefined'){
    window.pdfjsLib={ GlobalWorkerOptions:{ workerSrc:'' },
      getDocument:function(){ notice(); return { promise: Promise.reject(new Error('PDF parsing disabled in demo build')) }; } };
  }
  if(typeof window.docx==='undefined'){
    window.docx=new Proxy(function(){}, {
      get:function(t,p){ if(p==='Packer') return {toBlob:function(){notice();return Promise.resolve(new Blob());},toBuffer:function(){notice();return Promise.resolve(new ArrayBuffer(0));}}; return window.docx; },
      construct:function(){ return {}; }, apply:function(){ return {}; } });
  }
})();

/* ── section break ── */

(function(){
  const now = new Date();
  const y = now.getFullYear(), m = String(now.getMonth()+1).padStart(2,'0'), d = String(now.getDate()).padStart(2,'0');
  const dtEl = document.getElementById('ss-survey-date');
  if(dtEl) dtEl.textContent = d+'/'+m+'/'+y;
})();

// ── Unified Formatting Helpers ─────────────────────────────────
function fmt(n, dp = 2) {
  if (n === null || isNaN(n)) return "—";
  return n.toLocaleString("en-MY", { minimumFractionDigits: dp, maximumFractionDigits: dp });
}

function fmtInt(n) {
  if (n === null || isNaN(n)) return "—";
  return Math.round(n).toLocaleString("en-MY");
}

// fmtRM formats as integer string without prepending "RM " (used in capex calculations)
function fmtRM(n) {
  return fmtInt(n);
}

// fmtRMWithSymbol formats as integer string and prepends "RM " (used in proposal slides)
function fmtRMWithSymbol(n) {
  if (n === null || isNaN(n)) return "—";
  return "RM " + fmtInt(n);
}

function pbFmt(n, dec = 0) {
  return fmt(n, dec);
}

function pbFmtRM(n, dec = 0) {
  if (n === null || isNaN(n)) return "—";
  return "RM " + pbFmt(n, dec);
}

function ssPill(el, name){
  document.querySelectorAll('#pane-survey .ss-pill input[name="'+name+'"]').forEach(r=>{
    r.closest('.ss-pill').classList.remove('active');
  });
  el.classList.add('active');
}

function ssHandleFiles(files){
  const grid = document.getElementById('ss-preview-grid');
  const allowed = 10 - grid.children.length;
  Array.from(files).slice(0, allowed).forEach(file=>{
    const item = document.createElement('div');
    item.className = 'ss-preview-item';
    if(file.type.startsWith('image/')){
      const img = document.createElement('img');
      const reader = new FileReader();
      reader.onload = e => img.src = e.target.result;
      reader.readAsDataURL(file);
      item.appendChild(img);
    } else {
      item.innerHTML = '<div style="height:100%;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:8px;text-align:center;gap:4px"><svg width="22" height="22" viewBox="0 0 24 24" fill="none" stroke="var(--accent)" stroke-width="1.5"><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/></svg><span style="font-size:9px;color:var(--ink-mute);word-break:break-all;">'+file.name.substring(0,18)+'</span></div>';
    }
    const del = document.createElement('button');
    del.className = 'ss-preview-del';
    del.textContent = '×';
    del.onclick = () => item.remove();
    item.appendChild(del);
    grid.appendChild(item);
  });
}

/* ── section break ── */

(function(){
  // ── Mode switch (Preliminary Site Survey ⇄ Site Info) ──
  window.ssSetMode = function(mode){
    var isSurvey = mode === 'survey';
    var sv = document.getElementById('ss-mode-survey');
    var si = document.getElementById('ss-mode-siteinfo');
    if(sv) sv.style.display = isSurvey ? '' : 'none';
    if(si) si.style.display = isSurvey ? 'none' : '';
    var bS = document.getElementById('ss-msbtn-survey'), bI = document.getElementById('ss-msbtn-siteinfo');
    if(bS) bS.classList.toggle('active', isSurvey);
    if(bI) bI.classList.toggle('active', !isSurvey);
    if(!isSurvey){ if(!_siInited) siInit(); siRender(); }
  };

  // ── Storage / request numbering ──
  var SI_KEY  = 'lumi_siteinfo_log_v1';
  var SI_BASE = { 2026: 90 };        // R-2026-0090 already issued → next 0091
  var siAerial = null;               // dataURL of uploaded aerial
  var siBill = null;                 // { type, dataURL|arrayBuffer, name, pages } — appended to exports
  var _siInited = false;

  function siLoadLog(){ try{ return JSON.parse(localStorage.getItem(SI_KEY) || '[]'); }catch(e){ return []; } }
  function siSaveLog(a){ localStorage.setItem(SI_KEY, JSON.stringify(a)); }
  function siNextNo(y){
    var mx = SI_BASE[y] || 0;
    siLoadLog().forEach(function(r){ var m = /^R-(\d{4})-(\d+)$/.exec(r.id || ''); if(m && +m[1] === y) mx = Math.max(mx, +m[2]); });
    return mx + 1;
  }
  function siNextId(){ var y = new Date().getFullYear(); return 'R-' + y + '-' + String(siNextNo(y)).padStart(4, '0'); }

  var MONTHS = ['January','February','March','April','May','June','July','August','September','October','November','December'];
  function siFmtDate(iso){
    if(!iso) return '—';
    var p = iso.split('-'); if(p.length !== 3) return iso;
    return String(+p[2]) + ' ' + MONTHS[+p[1]-1] + ', ' + p[0];
  }
  function siToday(){ return new Date().toISOString().slice(0,10); }
  function siEsc(s){ return String(s==null?'':s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
  function V(id){ var el = document.getElementById(id); return el ? el.value.trim() : ''; }

  function siGpsUrl(gps){
    var g = (gps||'').trim(); if(!g) return '';
    return 'https://www.google.com/maps?q=' + encodeURIComponent(g);
  }

  // ── Init ──
  window.siInit = function(){
    var idEl = document.getElementById('si-reqid'), dtEl = document.getElementById('si-reqdate');
    if(idEl && !idEl.value) idEl.value = siNextId();
    if(dtEl && !dtEl.value) dtEl.value = siToday();
    siUpdateTracker();
    _siInited = true;
  };
  function siUpdateTracker(){
    var c = document.getElementById('si-tk-count'), n = document.getElementById('si-tk-current');
    if(c) c.textContent = siLoadLog().length;
    if(n) n.textContent = siNextId();
  }

  // ── Copy field to clipboard ──
  window.siCopy = function(id, btn){
    var el = document.getElementById(id); if(!el) return;
    var txt = el.value || '';
    var done = function(){ if(btn){ var o = btn.textContent; btn.textContent = '✓'; btn.style.color = '#16A34A'; setTimeout(function(){ btn.textContent = o; btn.style.color=''; }, 900); } };
    if(navigator.clipboard && navigator.clipboard.writeText){ navigator.clipboard.writeText(txt).then(done, function(){ el.select(); document.execCommand('copy'); done(); }); }
    else { el.select(); document.execCommand('copy'); done(); }
  };

  // ── Image upload ──
  window.siLoadImg = function(file){
    if(!file || !/^image\//.test(file.type)){ alert('Please choose an image file (PNG or JPG).'); return; }
    var r = new FileReader();
    r.onload = function(e){
      siAerial = e.target.result;
      var t = document.getElementById('si-img-thumb'); if(t) t.src = siAerial;
      document.getElementById('si-drop-empty').style.display = 'none';
      document.getElementById('si-drop-filled').style.display = '';
      siRender();
    };
    r.readAsDataURL(file);
  };
  window.siRemoveImg = function(evt){
    if(evt) evt.stopPropagation();
    siAerial = null;
    document.getElementById('si-img-input').value = '';
    document.getElementById('si-drop-empty').style.display = '';
    document.getElementById('si-drop-filled').style.display = 'none';
    siRender();
  };

  // ── TNB bill attachment (PDF or image) — appended to exports ──
  function siShowBill(label){
    document.getElementById('si-bill-name').textContent = label;
    document.getElementById('si-bill-empty').style.display = 'none';
    document.getElementById('si-bill-filled').style.display = '';
  }
  window.siLoadBill = function(file){
    if(!file) return;
    var isPdf = /pdf$/i.test(file.type) || /\.pdf$/i.test(file.name);
    var isImg = /^image\//.test(file.type);
    if(!isPdf && !isImg){ alert('Please upload a PDF or image of the TNB bill.'); return; }
    var r = new FileReader();
    r.onload = function(e){
      if(isImg){
        siBill = { type: 'image', dataURL: e.target.result, name: file.name, pages: 1 };
        siShowBill(file.name + '  ·  image');
      } else {
        var ab = e.target.result;
        siBill = { type: 'pdf', arrayBuffer: ab, name: file.name, pages: null };
        siShowBill(file.name);
        if(typeof pdfjsLib !== 'undefined'){
          pdfjsLib.getDocument({ data: ab.slice(0) }).promise.then(function(pd){
            siBill.pages = pd.numPages; siShowBill(file.name + '  ·  ' + pd.numPages + ' page' + (pd.numPages===1?'':'s'));
          }).catch(function(){});
        }
      }
    };
    if(isImg) r.readAsDataURL(file); else r.readAsArrayBuffer(file);
  };
  window.siRemoveBill = function(evt){
    if(evt) evt.stopPropagation();
    siBill = null;
    document.getElementById('si-bill-input').value = '';
    document.getElementById('si-bill-empty').style.display = '';
    document.getElementById('si-bill-filled').style.display = 'none';
  };
  // Rasterise the bill into page images (1 per PDF page, or the single image)
  function siBillToImages(scale){
    scale = scale || 2;
    if(!siBill) return Promise.resolve([]);
    if(siBill.type === 'image'){
      return new Promise(function(res){
        var im = new Image();
        im.onload = function(){ res([{ dataURL: siBill.dataURL, w: im.naturalWidth, h: im.naturalHeight, png: /image\/png/i.test(siBill.dataURL) }]); };
        im.onerror = function(){ res([]); };
        im.src = siBill.dataURL;
      });
    }
    if(typeof pdfjsLib === 'undefined') return Promise.reject(new Error('PDF.js renderer not loaded — check internet.'));
    return pdfjsLib.getDocument({ data: siBill.arrayBuffer.slice(0) }).promise.then(function(pd){
      var out = [], chain = Promise.resolve();
      var n = pd.numPages;
      for(var i = 1; i <= n; i++){ (function(pageNum){
        chain = chain.then(function(){ return pd.getPage(pageNum); }).then(function(page){
          var vp = page.getViewport({ scale: scale });
          var c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height;
          return page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise.then(function(){
            out.push({ dataURL: c.toDataURL('image/jpeg', 0.92), w: vp.width, h: vp.height, png: false });
          });
        });
      })(i); }
      return chain.then(function(){ return out; });
    });
  }
  // Add one A4 page to a jsPDF with the image fitted (aspect-preserved, centred)
  function siAddImgPage(pdf, im){
    pdf.addPage('a4', 'portrait');
    var PW = 210, PH = 297, M = 8, maxW = PW - 2*M, maxH = PH - 2*M;
    var arImg = im.w / im.h, arBox = maxW / maxH, dW, dH;
    if(arImg > arBox){ dW = maxW; dH = maxW / arImg; } else { dH = maxH; dW = maxH * arImg; }
    pdf.addImage(im.dataURL, im.png ? 'PNG' : 'JPEG', (PW - dW)/2, (PH - dH)/2, dW, dH, undefined, 'FAST');
  }

  // ── Company letterhead (shared by preview) ──
  var CO = {
    name: 'Solar Sdn Bhd (123456789012 (1234567-A))',
    addr: 'Unit 8-2, Menara Impian, Jalan Perdana 5, 47810 Petaling Jaya, Selangor, Malaysia',
    tel:  '+60 3-0000 0000', email: 'hello@solar.example', web: 'www.solar.example'
  };

  // ── Live preview render ──
  window.siRender = function(){
    var doc = document.getElementById('si-doc'); if(!doc) return;
    var client  = V('si-client'), ptype = V('si-ptype'), pcat = V('si-pcat');
    var address = V('si-address'), contact = V('si-contact'), tnb = V('si-tnb');
    var phase   = V('si-phase'), roof = V('si-roof'), storeys = V('si-storeys');
    var gps     = V('si-gps'), figcap = V('si-figcap'), notes = V('si-notes');
    var reqid   = V('si-reqid'), reqdate = V('si-reqdate'), status = V('si-status');
    var propStr = ptype ? (ptype + (pcat ? ' (' + pcat + ')' : '')) : '—';
    var addrHtml = address ? siEsc(address).replace(/\n/g,'<br>') : '—';
    var gpsUrl = siGpsUrl(gps);

    var hint = document.getElementById('si-gps-hint');
    if(hint) hint.innerHTML = gps ? ('→ <a href="'+siEsc(gpsUrl)+'" target="_blank" rel="noopener" style="color:var(--accent);">'+siEsc(gpsUrl)+'</a>') : 'Paste “lat, lng” — a Google Maps link is generated automatically.';

    var logo = (typeof QG_LOGO !== 'undefined') ? QG_LOGO : '';
    function kv(k,v){ return '<tr><td class="k">'+k+'</td><td class="v">'+v+'</td></tr>'; }

    var figHtml = siAerial
      ? '<div class="d-fig"><img src="'+siAerial+'"></div><p class="d-figcap">Figure 2.1 — '+siEsc(figcap||'')+'</p>'
      : '<div class="d-fig-empty">Aerial image not attached — upload a satellite screenshot above.</div>';

    doc.innerHTML =
      (logo ? '<div class="d-lh"><img src="'+logo+'" alt="Solar"><div class="d-co"><b>'+siEsc(CO.name)+'</b><br>'+siEsc(CO.addr)+'<br><b>T</b> '+siEsc(CO.tel)+' &nbsp; <b>E</b> '+siEsc(CO.email)+' &nbsp; '+siEsc(CO.web)+'</div></div>' : '') +
      '<h1 class="d-title">TECHNICAL PROPOSAL ASSESSMENT</h1>' +
      '<p class="d-sub">Solar Proposal Intake &amp; Site Specifications</p>' +
      '<div class="d-track"><span>Request Date: <b>'+siFmtDate(reqdate)+'</b></span><span>Request ID: <b>'+siEsc(reqid||'—')+'</b></span><span>Status: <b>'+siEsc(status||'—')+'</b></span></div>' +
      '<div class="d-h"><span>01</span> Client &amp; Property Overview</div>' +
      '<table class="d-tbl">' +
        kv('Client Name', siEsc(client||'—')) +
        kv('Property Type', siEsc(propStr)) +
        kv('Installation Address', addrHtml) +
        kv('Contact Number', siEsc(contact||'N/A')) +
        kv('TNB Account No.', siEsc(tnb||'—')) +
        kv('Supply Phase', siEsc(phase||'—')) +
        kv('Roof Structure Type', siEsc(roof||'—')) +
        kv('Storeys', siEsc(storeys||'—')) +
      '</table>' +
      '<div class="d-h"><span>02</span> Site Location &amp; Aerial Analysis</div>' +
      '<p class="d-gps">GPS Coordinates: '+(gps ? siEsc(gps)+' &nbsp; <a href="'+siEsc(gpsUrl)+'">(View on Google Maps)</a>' : '—')+'</p>' +
      figHtml +
      '<div class="d-h"><span>03</span> Notes</div>' +
      '<div class="d-notes">'+(notes ? siEsc(notes) : '—')+'</div>' +
      '<div class="d-foot">Confidential &nbsp;|&nbsp; Solar Operations Team</div>';

    siFitPreview();
  };

  // Scale the 794px document down to fit its column on narrow screens
  function siFitPreview(){
    var wrap = document.getElementById('si-preview-wrap'), doc = document.getElementById('si-doc');
    if(!wrap || !doc) return;
    var avail = wrap.clientWidth - 44; // minus padding
    var scale = Math.min(1, avail / 794);
    doc.style.transform = scale < 1 ? 'scale('+scale+')' : 'none';
    doc.style.marginBottom = scale < 1 ? (-(1123 * (1 - scale))) + 'px' : '0';
  }
  window.addEventListener('resize', function(){ if(_siInited) siFitPreview(); });

  // ── Log a request on export ──
  function siLogRequest(){
    var log = siLoadLog();
    var id = V('si-reqid') || siNextId();
    var entry = { id: id, client: V('si-client'), type: V('si-ptype')+' / '+V('si-pcat'), date: V('si-reqdate'), status: V('si-status'), logged: new Date().toISOString() };
    // de-dupe by id: replace if same id already logged, else push
    var i = log.findIndex(function(r){ return r.id === id; });
    if(i >= 0) log[i] = entry; else log.push(entry);
    siSaveLog(log);
    // advance the visible Request ID to the next number
    var idEl = document.getElementById('si-reqid'); if(idEl) idEl.value = siNextId();
    siUpdateTracker(); siRender();
  }

  function siFileBase(){
    var c = V('si-client').replace(/[^\w\s-]/g,'').trim().replace(/\s+/g,'_');
    var id = V('si-reqid').replace(/[^\w-]/g,'');
    return (c ? c + '_' : '') + (id || 'Site_Info');
  }

  // ── Export PDF (html2canvas → jsPDF, multi-page safe) ──
  window.siExportPDF = function(btn){
    if(typeof window.jspdf === 'undefined' || typeof html2canvas === 'undefined'){ alert('PDF libraries not loaded.'); return; }
    var doc = document.getElementById('si-doc');
    var prevT = doc.style.transform, prevM = doc.style.marginBottom;
    doc.style.transform = 'none'; doc.style.marginBottom = '0';   // capture at full size
    var orig = btn.textContent; btn.disabled = true; btn.textContent = '⏳ Generating PDF…';
    var restore = function(){ doc.style.transform = prevT; doc.style.marginBottom = prevM; btn.disabled = false; btn.textContent = orig; };
    html2canvas(doc, { scale: 3, backgroundColor: '#ffffff', useCORS: true, logging: false }).then(function(canvas){
      var pdf = new window.jspdf.jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4', compress: true });
      var imgW = 210, imgH = canvas.height * imgW / canvas.width;
      var img = canvas.toDataURL('image/png');
      var pos = 0, left = imgH;
      pdf.addImage(img, 'PNG', 0, pos, imgW, imgH, undefined, 'SLOW'); left -= 297;
      while(left > 0.5){ pos -= 297; pdf.addPage('a4','portrait'); pdf.addImage(img, 'PNG', 0, pos, imgW, imgH, undefined, 'SLOW'); left -= 297; }
      // Append the TNB bill (page 2+) if attached
      if(siBill){ btn.textContent = '⏳ Adding TNB bill…'; }
      return siBillToImages(2).then(function(imgs){
        imgs.forEach(function(im){ siAddImgPage(pdf, im); });
        pdf.save(siFileBase() + '_Site_Info.pdf');
        restore(); siLogRequest();
      });
    }).catch(function(e){
      restore(); alert('PDF export failed: ' + (e && e.message ? e.message : e));
    });
  };

  // ── Export editable Word (.docx) via the docx UMD lib (reuses QG helpers) ──
  window.siExportDOCX = function(btn){
    if(typeof qgLoadDocxLib !== 'function'){ alert('Word library helper unavailable.'); return; }
    var orig = btn.textContent; btn.disabled = true; btn.textContent = '⏳ Building Word…';
    var d;
    qgLoadDocxLib().then(function(lib){
      d = lib;
      var jobs = [];
      var logoJob = (typeof QG_LOGO !== 'undefined' && QG_LOGO) ? qgDataUrlToPng(QG_LOGO) : Promise.resolve(null);
      var aerialJob = siAerial ? qgDataUrlToPng(siAerial) : Promise.resolve(null);
      return Promise.all([logoJob, aerialJob]);
    }).then(function(imgs){
      var logo = imgs[0], aerial = imgs[1];
      var F = 'Arial';
      var PCT = d.WidthType.PERCENTAGE;
      function T(t,o){ return new d.TextRun(Object.assign({ text: t, font: F, size: 20 }, o||{})); }
      function P(kids,o){ return new d.Paragraph(Object.assign({ children: Array.isArray(kids)?kids:[kids] }, o||{})); }
      var NB = { style: d.BorderStyle.NONE, size: 0, color: 'FFFFFF' };
      var LN = { style: d.BorderStyle.SINGLE, size: 4, color: 'E3DDD0' };

      // Letterhead header (repeats each page)
      var headerKids = [];
      var coParas = [
        [T(CO.name, { bold: true, size: 15 })],
        [T(CO.addr, { size: 14 })],
        [T('T ', { bold: true, size: 14, color: 'F37021' }), T(CO.tel + '    ', { size: 14 }), T('E ', { bold: true, size: 14, color: 'F37021' }), T(CO.email + '    ', { size: 14 }), T(CO.web, { size: 14 })]
      ].map(function(runs){ return new d.Paragraph({ children: runs, spacing: { after: 20 } }); });
      if(logo){
        var lw = 130, lh = Math.round(130 * logo.h / logo.w);
        headerKids.push(new d.Table({ width: { size: 100, type: PCT },
          borders: { top: NB, bottom: NB, left: NB, right: NB, insideHorizontal: NB, insideVertical: NB },
          rows: [ new d.TableRow({ children: [
            new d.TableCell({ children: [P(new d.ImageRun({ data: logo.bytes, transformation: { width: lw, height: lh } }))], borders: { top:NB,bottom:NB,left:NB,right:NB }, width: { size: 42, type: PCT } }),
            new d.TableCell({ children: coParas, borders: { top:NB,bottom:NB,left:NB,right:NB }, width: { size: 58, type: PCT } })
          ]}) ] }));
      } else { headerKids = coParas; }
      headerKids.push(new d.Paragraph({ children: [], spacing: { after: 40 }, border: { bottom: { style: d.BorderStyle.SINGLE, size: 12, color: 'F37021' } } }));
      var header = new d.Header({ children: headerKids });
      var footer = new d.Footer({ children: [ new d.Paragraph({ alignment: d.AlignmentType.CENTER, children: [ T('CONFIDENTIAL   |   Solar Operations Team', { size: 14, color: '999999' }) ] }) ] });

      function sectionHead(txt){
        return new d.Paragraph({ shading: { type: d.ShadingType.CLEAR, color: 'auto', fill: '0F1521' },
          spacing: { before: 240, after: 100 }, children: [ T(txt, { bold: true, color: 'FFFFFF', size: 19 }) ] });
      }
      function kvRow(k, vParas){
        return new d.TableRow({ children: [
          new d.TableCell({ width: { size: 34, type: PCT }, shading: { fill: 'F8F5EF' }, margins: { top: 60, bottom: 60, left: 120, right: 120 }, children: [ P([ T(k, { bold: true, size: 16, color: '555555' }) ]) ] }),
          new d.TableCell({ width: { size: 66, type: PCT }, margins: { top: 60, bottom: 60, left: 120, right: 120 }, children: vParas }) ] });
      }
      function vp(text){ return [ P([ T(text || '—', { size: 20 }) ]) ]; }
      function addrParas(){
        var a = V('si-address'); if(!a) return vp('—');
        return a.split('\n').map(function(l){ return P([ T(l, { size: 20 }) ]); });
      }

      var ptype = V('si-ptype'), pcat = V('si-pcat');
      var propStr = ptype ? (ptype + (pcat ? ' (' + pcat + ')' : '')) : '—';
      var gps = V('si-gps'), gpsUrl = siGpsUrl(gps);

      var body = [
        new d.Paragraph({ spacing: { after: 20 }, children: [ T('TECHNICAL PROPOSAL ASSESSMENT', { bold: true, size: 40 }) ] }),
        new d.Paragraph({ spacing: { after: 140 }, children: [ T('Solar Proposal Intake & Site Specifications', { size: 20, color: 'F37021' }) ] }),
        new d.Paragraph({ spacing: { after: 120 }, shading: { type: d.ShadingType.CLEAR, color: 'auto', fill: 'FAF6F0' },
          children: [ T('Request Date: ', { bold: true, size: 18 }), T(siFmtDate(V('si-reqdate')) + '     ', { size: 18 }),
                      T('Request ID: ', { bold: true, size: 18 }), T((V('si-reqid')||'—') + '     ', { size: 18 }),
                      T('Status: ', { bold: true, size: 18 }), T(V('si-status')||'—', { size: 18 }) ] }),
        sectionHead('01   CLIENT & PROPERTY OVERVIEW'),
        new d.Table({ width: { size: 100, type: PCT },
          borders: { top: LN, bottom: LN, left: LN, right: LN, insideHorizontal: LN, insideVertical: LN },
          rows: [
            kvRow('Client Name', vp(V('si-client'))),
            kvRow('Property Type', vp(propStr)),
            kvRow('Installation Address', addrParas()),
            kvRow('Contact Number', vp(V('si-contact') || 'N/A')),
            kvRow('TNB Account No.', vp(V('si-tnb'))),
            kvRow('Supply Phase', vp(V('si-phase'))),
            kvRow('Roof Structure Type', vp(V('si-roof'))),
            kvRow('Storeys', vp(V('si-storeys')))
          ] }),
        sectionHead('02   SITE LOCATION & AERIAL ANALYSIS'),
        new d.Paragraph({ spacing: { after: 80 }, children: gps ? [
            T('GPS Coordinates: ', { bold: true, size: 20 }), T(gps + '   ', { size: 20 }),
            new d.ExternalHyperlink({ link: gpsUrl, children: [ new d.TextRun({ text: '(View on Google Maps)', font: F, size: 20, color: '0563C1', underline: { type: d.UnderlineType.SINGLE } }) ] })
          ] : [ T('GPS Coordinates: —', { bold: true, size: 20 }) ] })
      ];
      if(aerial){
        var cw = 470, ch = Math.round(470 * aerial.h / aerial.w);
        body.push(new d.Paragraph({ spacing: { before: 60, after: 40 }, children: [ new d.ImageRun({ data: aerial.bytes, transformation: { width: cw, height: ch } }) ] }));
        body.push(new d.Paragraph({ alignment: d.AlignmentType.CENTER, spacing: { after: 80 }, children: [ T('Figure 2.1 — ' + (V('si-figcap')||''), { italics: true, size: 16, color: '777777' }) ] }));
      } else {
        body.push(new d.Paragraph({ spacing: { after: 80 }, children: [ T('[ Aerial image not attached ]', { italics: true, size: 18, color: 'AAAAAA' }) ] }));
      }
      body.push(sectionHead('03   NOTES'));
      var notes = V('si-notes');
      (notes ? notes.split('\n') : ['—']).forEach(function(l){ body.push(new d.Paragraph({ spacing: { after: 40 }, children: [ T(l, { size: 20 }) ] })); });

      // Append the TNB bill (each page on its own sheet) if attached
      return (siBill ? siBillToImages(2) : Promise.resolve([])).then(function(billImgs){
        return Promise.all(billImgs.map(function(im){ return qgDataUrlToPng(im.dataURL); })).then(function(pngs){
          pngs.forEach(function(png, idx){
            var maxW = 470, maxH = 690, ar = png.w / png.h, dW, dH;
            if(ar > maxW/maxH){ dW = maxW; dH = Math.round(maxW/ar); } else { dH = maxH; dW = Math.round(maxH*ar); }
            if(idx === 0){
              body.push(new d.Paragraph({ pageBreakBefore: true, shading: { type: d.ShadingType.CLEAR, color: 'auto', fill: '0F1521' }, spacing: { after: 100 }, children: [ T('TNB ELECTRICITY BILL', { bold: true, color: 'FFFFFF', size: 19 }) ] }));
              body.push(new d.Paragraph({ spacing: { after: 40 }, children: [ new d.ImageRun({ data: png.bytes, transformation: { width: dW, height: dH } }) ] }));
            } else {
              body.push(new d.Paragraph({ pageBreakBefore: true, spacing: { after: 40 }, children: [ new d.ImageRun({ data: png.bytes, transformation: { width: dW, height: dH } }) ] }));
            }
          });
          var docx = new d.Document({ sections: [ { headers: { default: header }, footers: { default: footer },
            properties: { page: { margin: { top: 900, bottom: 720, left: 900, right: 900 } } }, children: body } ] });
          return d.Packer.toBlob(docx);
        });
      });
    }).then(function(blob){
      var a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = siFileBase() + '_Site_Info.docx';
      a.click(); URL.revokeObjectURL(a.href);
      btn.disabled = false; btn.textContent = orig;
      siLogRequest();
    }).catch(function(e){
      alert('Word export failed: ' + (e && e.message ? e.message : e));
      btn.disabled = false; btn.textContent = orig;
    });
  };

  // ── Request history modal ──
  window.siOpenHistory = function(){
    var m = document.getElementById('si-history-modal'); if(!m) return;
    siRenderHistory(); m.style.display = 'flex';
  };
  function siRenderHistory(){
    var host = document.getElementById('si-history-list'); if(!host) return;
    var log = siLoadLog().slice().reverse();
    if(!log.length){ host.innerHTML = '<div style="text-align:center;color:var(--ink-faint);font-size:12px;padding:24px 0;">No requests logged yet. Export a Site Info doc to log one.</div>'; return; }
    host.innerHTML = log.map(function(r){
      return '<div style="display:flex;justify-content:space-between;gap:12px;padding:9px 2px;border-bottom:1px solid var(--divider);">'
        + '<div><div style="font-family:var(--f-num);font-weight:800;font-size:12px;color:var(--accent);">'+siEsc(r.id)+'</div>'
        + '<div style="font-size:11.5px;color:var(--ink);">'+siEsc(r.client||'(no name)')+'</div>'
        + '<div style="font-size:9.5px;color:var(--ink-mute);">'+siEsc(r.type||'')+'</div></div>'
        + '<div style="text-align:right;"><div style="font-size:10px;color:var(--ink-mute);">'+siFmtDate(r.date)+'</div>'
        + '<div style="font-size:9.5px;color:var(--ink-faint);margin-top:3px;">'+siEsc(r.status||'')+'</div></div></div>';
    }).join('');
  }
  window.siExportLogCSV = function(){
    var log = siLoadLog();
    var rows = [['Request ID','Client','Type','Request Date','Status','Logged At']].concat(log.map(function(r){
      return [r.id, r.client, r.type, r.date, r.status, r.logged];
    }));
    var csv = rows.map(function(row){ return row.map(function(c){ return '"'+String(c==null?'':c).replace(/"/g,'""')+'"'; }).join(','); }).join('\n');
    var a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv' }));
    a.download = 'solar_siteinfo_requests_' + siToday() + '.csv';
    a.click(); URL.revokeObjectURL(a.href);
  };
})();

/* ── section break ── */

window.crmExternalOpen = function(edit){
  var KEY = 'lumi_crm_ext_url';
  var DEFAULT = 'https://your-crm.example.com/';
  var url = '';
  try { url = localStorage.getItem(KEY) || ''; } catch(e){}
  if(!url) url = DEFAULT;                          // ships with the team CRM link
  if(edit){
    var msg = 'Update the team CRM link:';
    var input = window.prompt(msg, url);
    if(input === null) return;                     // cancelled
    input = input.trim();
    if(input && !/^https?:\/\//i.test(input)) input = 'https://' + input;
    if(!/^https?:\/\/.{3,}/i.test(input)){ if(input) alert("That doesn't look like a valid link."); return; }
    url = input;
    try { localStorage.setItem(KEY, url); } catch(e){}
    if(edit && !window.confirm('Saved. Open the CRM now?')) return;
  }
  if(url) window.open(url, '_blank', 'noopener');
};

/* ── section break ── */

// ─── Quotation Ledger — mirrors "LIST OF QUOTATION FOR SOLAR" Excel ─────────
var CRMQ_KEY='lumi_crm_quotes_v1';
var CRMQ_STATUS=[
  {k:'preparing', l:'Preparing',  c:'#E0A426'},
  {k:'sent',      l:'Sent',       c:'#2E6DAD'},
  {k:'revised',   l:'Revised',    c:'#7C5CBF'},
  {k:'signed',    l:'Signed',     c:'#16A34A'},
  {k:'cancelled', l:'Cancelled',  c:'#5C6470'}
];
var CRMQ_INITIALS={'Aisyah binti Omar':'AO','Faris Idris':'FI','Danial Hakim':'DH','Michelle Tan':'MT','Nadia Salleh':'NA','Kelvin Ong':'KO'};

function crmqLoad(){ try{ return JSON.parse(localStorage.getItem(CRMQ_KEY)||'[]'); }catch(e){ return []; } }
function crmqSaveList(l){ localStorage.setItem(CRMQ_KEY, JSON.stringify(l)); }
function crmqStatus(k){ return CRMQ_STATUS.find(function(s){return s.k===k;})||CRMQ_STATUS[0]; }
function crmqNextNo(year){
  var mx=0;
  crmqLoad().forEach(function(q){
    var m=/\/(\d{4})\/(\d+)\s*$/.exec(q.ref||'');
    if(m && +m[1]===+year) mx=Math.max(mx,+m[2]);
  });
  return mx+1;
}
function crmqBuildRef(){
  var code=document.getElementById('crmq-m-refcode').value;
  var rep=document.getElementById('crmq-m-refrep').value;
  var init=CRMQ_INITIALS[rep]||'X';
  var yr=document.getElementById('crmq-m-refyear').value||new Date().getFullYear();
  var no=document.getElementById('crmq-m-refno').value||'?';
  var ref='SSSB/SMD/'+code+'/Q/'+init+'/'+yr+'/'+no;
  document.getElementById('crmq-m-refpreview').textContent=ref;
  return ref;
}
function crmqRender(){
  var list=crmqLoad().slice().sort(function(a,b){ return (b.date||'').localeCompare(a.date||''); });
  var nextEl=document.getElementById('crmq-next');
  if(nextEl) nextEl.textContent='Next №: '+crmqNextNo(new Date().getFullYear())+' ('+new Date().getFullYear()+')';
  var stats=document.getElementById('crmq-stats');
  stats.innerHTML=CRMQ_STATUS.map(function(s){
    var n=list.filter(function(q){return q.status===s.k;}).length;
    if(!n) return '';
    return '<span style="font-size:10.5px;font-weight:700;padding:4px 9px;background:'+s.c+'18;color:'+s.c+';border:1px solid '+s.c+'44;border-radius:20px;">'+s.l+' · '+n+'</span>';
  }).join('');
  document.getElementById('crmq-empty').style.display=list.length?'none':'block';
  document.getElementById('crmq-tbody').innerHTML=list.map(function(q){
    var s=crmqStatus(q.status);
    return '<tr>'
     +'<td style="font-family:var(--f-num);font-size:10.5px;">'+crmEsc((q.ref||'').split('/').pop()||'—')+'</td>'
     +'<td style="text-align:left;font-family:var(--f-num);font-size:10px;white-space:nowrap;">'+crmEsc(q.ref||'—')+'</td>'
     +'<td style="text-align:left;"><strong style="font-size:11px;">'+crmEsc(q.client)+'</strong><br><span style="font-size:9.5px;color:var(--ink-mute);">'+crmEsc(q.date||'')+'</span></td>'
     +'<td style="text-align:center;font-size:10.5px;">'+crmEsc(q.type||'')+'</td>'
     +'<td style="text-align:center;font-family:var(--f-num);font-size:11px;">'+(q.kwp||'—')+'</td>'
     +'<td style="text-align:center;font-size:10.5px;">'+crmEsc(q.batt||'—')+'</td>'
     +'<td style="text-align:right;font-family:var(--f-num);font-size:11px;">'+(q.cost? Number(q.cost).toLocaleString('en-MY'):'—')+'</td>'
     +'<td style="text-align:center;font-size:10px;">'+crmEsc([q.bank,q.pay].filter(Boolean).join(' · ')||'—')+'</td>'
     +'<td style="text-align:center;font-size:10px;">'+(q.depPct? q.depPct+'%':'—')+(q.depDate?'<br><span style="font-size:9px;color:var(--ink-mute);">'+q.depDate+'</span>':'')+'</td>'
     +'<td style="text-align:center;"><span style="font-size:9.5px;font-weight:700;padding:3px 8px;background:'+s.c+'18;color:'+s.c+';border-radius:12px;">'+s.l+'</span></td>'
     +'<td style="text-align:center;font-size:9.5px;font-family:var(--f-num);">'+crmEsc(q.receipt||'—')+'</td>'
     +'<td style="text-align:center;white-space:nowrap;">'
       +'<button onclick="crmqOpenModal(\''+q.id+'\')" style="border:none;background:#F3702118;color:var(--accent);font-weight:800;font-size:10px;padding:4px 8px;border-radius:4px;cursor:pointer;">Edit</button>'
     +'</td></tr>';
  }).join('');
}
function crmqOpenModal(id){
  var m=document.getElementById('crmq-modal'); m.style.display='flex';
  var q=id? crmqLoad().find(function(x){return x.id===id;}) : null;
  document.getElementById('crmq-m-title').textContent=q? 'Edit Quotation':'Log Quotation';
  document.getElementById('crmq-m-id').value=q? q.id:'';
  function v(i,val){ document.getElementById(i).value=val==null?'':val; }
  v('crmq-m-client',q&&q.client); v('crmq-m-phone',q&&q.phone); v('crmq-m-address',q&&q.address);
  v('crmq-m-date', q? q.date:crmToday()); v('crmq-m-kwp',q&&q.kwp); v('crmq-m-cost',q&&q.cost);
  v('crmq-m-bank',q&&q.bank); v('crmq-m-deppct',q&&q.depPct); v('crmq-m-depdate',q&&q.depDate); v('crmq-m-receipt',q&&q.receipt);
  document.getElementById('crmq-m-type').value=q? q.type:'R';
  document.getElementById('crmq-m-batt').value=q? (q.batt||'N'):'N';
  document.getElementById('crmq-m-pay').value=q? (q.pay||''):'';
  document.getElementById('crmq-m-status').value=q? q.status:'preparing';
  // ref decompose or defaults
  var yr=new Date().getFullYear();
  var mref=q&&q.ref? /SSSB\/SMD\/([A-Z]+)\/Q\/([A-Z]+)\/(\d{4})\/(\d+)/.exec(q.ref):null;
  document.getElementById('crmq-m-refcode').value=mref? mref[1]:'DC';
  if(mref){ var nm=Object.keys(CRMQ_INITIALS).find(function(k){return CRMQ_INITIALS[k]===mref[2];}); if(nm) document.getElementById('crmq-m-refrep').value=nm; }
  v('crmq-m-refyear', mref? mref[3]:yr);
  v('crmq-m-refno', mref? mref[4]:crmqNextNo(yr));
  crmqBuildRef();
}
function crmqCloseModal(){ document.getElementById('crmq-modal').style.display='none'; }
function crmqSaveModal(){
  var list=crmqLoad(); var id=document.getElementById('crmq-m-id').value;
  var q=id? list.find(function(x){return x.id===id;}):null;
  if(!q){ q={id:'Q-'+Date.now(), createdAt:new Date().toISOString()}; list.push(q); }
  function g(i){ return document.getElementById(i).value.trim(); }
  q.client=g('crmq-m-client'); q.phone=g('crmq-m-phone'); q.address=g('crmq-m-address');
  q.date=g('crmq-m-date'); q.type=g('crmq-m-type'); q.kwp=parseFloat(g('crmq-m-kwp'))||null;
  q.batt=g('crmq-m-batt'); q.cost=parseFloat(g('crmq-m-cost'))||null; q.bank=g('crmq-m-bank');
  q.pay=g('crmq-m-pay'); q.status=g('crmq-m-status');
  q.depPct=parseFloat(g('crmq-m-deppct'))||null; q.depDate=g('crmq-m-depdate')||null; q.receipt=g('crmq-m-receipt');
  q.ref=crmqBuildRef();
  q.updatedAt=new Date().toISOString();
  if(!q.client){ alert('Client name is required.'); return; }
  crmqSaveList(list); crmqCloseModal(); crmqRender();
}

// ── Called from the Quotation Generator: assign next ref + log entry ──
function crmqLogFromQG(){
  var yr=(document.getElementById('qg-ref-year')||{}).value||new Date().getFullYear();
  var no=crmqNextNo(yr);
  var refNoEl=document.getElementById('qg-ref-no'); if(refNoEl){ refNoEl.value=no; }
  if(typeof qgRender==='function') qgRender();
  var code=(document.getElementById('qg-ref-client')||{}).value||'DC';
  var init=(typeof qgGetInitials==='function')? qgGetInitials():'X';
  var ref='SSSB/SMD/'+code+'/Q/'+init+'/'+yr+'/'+no;
  var list=crmqLoad();
  var q={ id:'Q-'+Date.now(), createdAt:new Date().toISOString(), updatedAt:new Date().toISOString(),
    client:(document.getElementById('qg-client')||{}).value||'', phone:'',
    address:(document.getElementById('qg-address')||{}).value||'',
    date:crmToday(), type:((document.getElementById('qg-usage')||{}).value==='Commercial')?'C':'R',
    kwp:parseFloat((document.getElementById('qg-kwp')||{}).value)||null,
    batt:(document.getElementById('qg-bess-on')||{}).checked?'Y':'N',
    cost:parseFloat((document.getElementById('qg-price')||{}).value)||null,
    bank:(window.QG_PAYMODE==='loan')?((document.getElementById('qg-finbank')||{}).value||'a participating financing partner'):'',
    pay:(window.QG_PAYMODE==='loan')?'Loan':'Cash', status:'sent',
    depPct:null, depDate:null, receipt:'', ref:ref };
  list.push(q); crmqSaveList(list); crmqRender();
  alert('Logged to Quotation Ledger:\n'+ref+'\n\nClient: '+q.client);
}

document.addEventListener('DOMContentLoaded', function(){
  var st=document.getElementById('crmq-m-status'); CRMQ_STATUS.forEach(function(s){ st.add(new Option(s.l,s.k)); });
  var rp=document.getElementById('crmq-m-refrep'); Object.keys(CRMQ_INITIALS).forEach(function(n){ rp.add(new Option(n+' ('+CRMQ_INITIALS[n]+')',n)); });
  ['crmq-m-refcode','crmq-m-refrep','crmq-m-refyear','crmq-m-refno'].forEach(function(i){
    document.getElementById(i).addEventListener('input',crmqBuildRef);
    document.getElementById(i).addEventListener('change',crmqBuildRef);
  });
  crmqRender();
});

/* ── section break ── */

      var QG_LOGO = "data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA2NDAgMjQwIiBmb250LWZhbWlseT0iJ0hlbHZldGljYSBOZXVlJyxBcmlhbCxzYW5zLXNlcmlmIj4KICA8ZyB0cmFuc2Zvcm09InRyYW5zbGF0ZSgxMjAsMTIwKSI+CiAgICA8Y2lyY2xlIHI9IjM2IiBmaWxsPSIjRjM3MDIxIi8+CiAgICA8ZyBzdHJva2U9IiNGMzcwMjEiIHN0cm9rZS13aWR0aD0iNyIgc3Ryb2tlLWxpbmVjYXA9InJvdW5kIj4KICAgICAgPGxpbmUgeDE9IjAiIHkxPSItNTQiIHgyPSIwIiB5Mj0iLTc0Ii8+CiAgICAgIDxsaW5lIHgxPSIzOCIgeTE9Ii0zOCIgeDI9IjUyIiB5Mj0iLTUyIi8+CiAgICAgIDxsaW5lIHgxPSI1NCIgeTE9IjAiIHgyPSI3NCIgeTI9IjAiLz4KICAgICAgPGxpbmUgeDE9IjM4IiB5MT0iMzgiIHgyPSI1MiIgeTI9IjUyIi8+CiAgICAgIDxsaW5lIHgxPSIwIiB5MT0iNTQiIHgyPSIwIiB5Mj0iNzQiLz4KICAgICAgPGxpbmUgeDE9Ii0zOCIgeTE9IjM4IiB4Mj0iLTUyIiB5Mj0iNTIiLz4KICAgICAgPGxpbmUgeDE9Ii01NCIgeTE9IjAiIHgyPSItNzQiIHkyPSIwIi8+CiAgICAgIDxsaW5lIHgxPSItMzgiIHkxPSItMzgiIHgyPSItNTIiIHkyPSItNTIiLz4KICAgIDwvZz4KICA8L2c+CiAgPHRleHQgeD0iMjEyIiB5PSIxMjYiIGZvbnQtc2l6ZT0iOTAiIGZvbnQtd2VpZ2h0PSI4MDAiIGxldHRlci1zcGFjaW5nPSItMiIgZmlsbD0iIzFGMjAyMCI+U09MPHRzcGFuIGZpbGw9IiNGMzcwMjEiPkFSPC90c3Bhbj48L3RleHQ+CiAgPHRleHQgeD0iMjE1IiB5PSIxNzYiIGZvbnQtc2l6ZT0iMjQiIGZvbnQtd2VpZ2h0PSI2MDAiIGxldHRlci1zcGFjaW5nPSI1IiBmaWxsPSIjOEM5NUEyIj5DTEVBTiBFTkVSR1ksIFNJTVBMWTwvdGV4dD4KPC9zdmc+Cg==";
      var QG_SIG = { prep: "", app: "" };
      var QG_PAYMODE = "cash";  // 'cash' | 'loan'

      function qgSetPayMode(mode){
        QG_PAYMODE = (mode==='loan') ? 'loan' : 'cash';
        var seg=document.getElementById('qg-paymode-seg');
        if(seg) [].forEach.call(seg.querySelectorAll('button'),function(b){ b.classList.toggle('active', b.getAttribute('data-mode')===QG_PAYMODE); });
        var cf=document.getElementById('qg-cash-fields'); if(cf) cf.style.display=(QG_PAYMODE==='loan')?'none':'';
        var lf=document.getElementById('qg-loan-fields'); if(lf) lf.style.display=(QG_PAYMODE==='loan')?'':'none';
        qgRender();
      }

      function qgVal(id){ var e=document.getElementById(id); return e?e.value:''; }
      function qgSet(id,v){ var e=document.getElementById(id); if(e) e.textContent=v; }
      function qgEsc(s){ return (s||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;'); }
      function qgMoney(n){ return 'RM ' + (isFinite(n)?n:0).toLocaleString('en-MY',{minimumFractionDigits:2,maximumFractionDigits:2}); }
      function qgNum(n){ return (isFinite(n)?n:0).toLocaleString('en-MY',{minimumFractionDigits:2,maximumFractionDigits:2}); }
      function qgKwp(v){ var n=parseFloat(v)||0; return n.toFixed(2); }

      function qgLetterhead(){
        return '<div class="qg-lh-logo"><img src="'+QG_LOGO+'" alt="Solar"></div>'+
          '<div class="qg-lh-addr">'+
            '<div class="co">Solar Sdn Bhd (123456789012 (1234567-A))</div>'+
            '<div class="sp">Unit 8-2, Menara Impian, Jalan Perdana 5, 47810 Petaling Jaya, Selangor, Malaysia</div>'+
            '<div class="h">Telephone</div><div>+60 3-0000 0000</div>'+
            '<div class="h">Fax</div><div>+60 3-0000 0001</div>'+
            '<div class="h">Email</div><div>hello@solar.example</div>'+
            '<div class="h">Website</div><div>www.solar.example</div>'+
          '</div>';
      }

      function qgAutoQty(){
        var q=document.getElementById('qg-qty');
        if(!q) return;
        if(q.dataset.manual==='1' && q.value.trim()!=='') return;
        var kwp=parseFloat(qgVal('qg-kwp'))||0, wp=parseFloat(qgVal('qg-pvwp'))||0;
        if(kwp>0 && wp>0){ q.value=Math.round(kwp*1000/wp); }
      }

      function qgLoadSig(ev,who){
        var f=ev.target.files && ev.target.files[0]; if(!f) return;
        var r=new FileReader();
        r.onload=function(){ QG_SIG[who]=r.result; qgRender(); };
        r.readAsDataURL(f);
      }
      function qgClearSig(who){
        QG_SIG[who]='';
        var inp=document.getElementById(who==='prep'?'qg-prepsig':'qg-appsig'); if(inp) inp.value='';
        qgRender();
      }

      function qgPrepNameChange(){
        var sel=document.getElementById('qg-prepname-sel');
        var inp=document.getElementById('qg-prepname');
        if(!sel||!inp) return;
        if(sel.value==='__custom__'){
          inp.style.display=''; inp.focus();
        } else {
          inp.style.display='none'; inp.value=sel.value;
          var t=sel.options[sel.selectedIndex].getAttribute('data-title');
          if(t){ var tt=document.getElementById('qg-preptitle'); if(tt) tt.value=t; }
        }
        qgRender();
      }

      // Reference initials, tied to the Prepared By name (preset overrides win; else derive from first two words)
      function qgGetInitials(){
        var sel=document.getElementById('qg-prepname-sel');
        if(sel && sel.value!=='__custom__'){
          var di=sel.options[sel.selectedIndex].getAttribute('data-initials');
          if(di) return di;
        }
        var nm=(qgVal('qg-prepname')||'').trim();
        if(!nm) return '';
        var parts=nm.split(/\s+/).filter(Boolean);
        if(parts.length===1) return parts[0].charAt(0).toUpperCase();
        return (parts[0].charAt(0)+parts[1].charAt(0)).toUpperCase();
      }

      function qgPullFromFPT(){
        var hint=document.getElementById('qg-pull-hint');
        var s=window._lastSummary;
        if(!s){
          if(hint){ hint.textContent='⚠ Run Calculate in the FPT Projection tab first.'; hint.className='qg-pull-hint warn'; }
          return;
        }
        function set(id,v){ var e=document.getElementById(id); if(e!=null && v!=null && v!=='') e.value=v; }
        if(s.kwp)  set('qg-kwp', (+s.kwp).toFixed(2));
        var pw=parseFloat((document.getElementById('panelWattage')||{}).value)||0;
        if(pw)     set('qg-pvwp', pw);
        if(s.numPanels2){ var q=document.getElementById('qg-qty'); if(q){ q.dataset.manual='1'; q.value=s.numPanels2; } }
        if(s.kwac) set('qg-invcap', (+s.kwac).toFixed(1));
        if(s.sysCost) set('qg-price', Math.round(s.sysCost));
        var cn=(document.getElementById('pb-clientName')||{}).value;
        if(cn) set('qg-client', cn);
        var ad=(document.getElementById('pb-address')||{}).value;
        if(ad) set('qg-address', ad);
        if(typeof pbState!=='undefined' && pbState.type){
          var u=document.getElementById('qg-usage');
          if(u){ u.value=(pbState.type.indexOf('com')>=0)?'Commercial':'Residential'; }
        }
        if(hint){ hint.textContent='✓ Pulled from FPT'+(cn?' · '+cn:'')+'.'; hint.className='qg-pull-hint ok'; }
        qgRender();
      }

      function qgRender(){
        // letterhead on every page
        document.querySelectorAll('#pane-quotation [data-lh]').forEach(function(el){ el.innerHTML=qgLetterhead(); });

        var kwp=qgKwp(qgVal('qg-kwp'));
        var scheme=qgVal('qg-scheme'), schemeFull=qgVal('qg-schemefull');
        var usage=qgVal('qg-usage');
        var addr=qgVal('qg-address').replace(/\s+$/,'');

        // Assemble reference: SSSB/SMD/{DC|FA|FB}/Q/{initials}/{year}/{no}
        var refClient=qgVal('qg-ref-client')||'DC';
        var refInit=qgGetInitials();
        var initEl=document.getElementById('qg-ref-initials'); if(initEl) initEl.value=refInit;
        var refYear=qgVal('qg-ref-year')||'';
        var refNo=qgVal('qg-ref-no')||'';
        var refTail=refClient+'/Q/'+refInit+'/'+refYear+'/'+refNo;
        var refPrev=document.getElementById('qg-ref-preview'); if(refPrev) refPrev.textContent='SSSB/SMD/'+refTail;
        qgSet('o-ref', refTail);
        qgSet('o-date', qgVal('qg-date'));
        qgSet('o-client', qgVal('qg-client'));
        qgSet('o-address', addr);

        // title (caps)
        var addrCaps=addr.replace(/\.\s*$/,'').toUpperCase();
        var title='TO DESIGN, SUPPLY, DELIVER, INSTALL, TEST AND COMMISSION '+kwp+'kWp ON GRID SYSTEM UNDER '+
          (scheme+' ('+schemeFull+')').toUpperCase()+' SCHEME (FOR '+usage.toUpperCase()+' USAGE) '+addrCaps+'.';
        document.getElementById('o-title').textContent=title;

        // intro
        document.getElementById('o-intro').innerHTML='Please find our Quotation <b>to design, supply, deliver, install, test and commission '+
          qgEsc(kwp)+'kWp on grid system under '+qgEsc(scheme)+' ('+qgEsc(schemeFull)+') Scheme</b> at <b>'+qgEsc(addr.replace(/\.\s*$/,''))+'</b> as following: -';

        // scope rows
        qgAutoQty();
        qgSet('o-pvbrand', qgVal('qg-pvbrand'));
        qgSet('o-kwp1', kwp);
        qgSet('o-pvwp', qgVal('qg-pvwp'));
        qgSet('o-qty', qgVal('qg-qty'));
        qgSet('o-pvwar', qgVal('qg-pvwar'));
        qgSet('o-pvguar', qgVal('qg-pvguar'));
        qgSet('o-invtype', qgVal('qg-invtype'));
        qgSet('o-invbrand', qgVal('qg-invbrand'));
        qgSet('o-invcap', qgVal('qg-invcap'));
        qgSet('o-invqty', qgVal('qg-invqty'));
        qgSet('o-invwar', qgVal('qg-invwar'));
        qgSet('o-scheme5', scheme);
        qgSet('o-scheme6', scheme);
        qgSet('o-dlp', qgVal('qg-dlp'));
        qgSet('o-maint', qgVal('qg-maint'));
        qgSet('o-prot', qgVal('qg-prot'));

        // BESS toggle
        var bessOn=document.getElementById('qg-bess-on').checked;
        document.getElementById('qg-bess-fields').style.display=bessOn?'':'none';
        document.getElementById('qg-row-bess').style.display=bessOn?'':'none';
        if(bessOn){
          qgSet('o-bessbrand', qgVal('qg-bessbrand'));
          qgSet('o-besscap', qgVal('qg-besscap'));
          qgSet('o-bessqty', qgVal('qg-bessqty'));
          qgSet('o-besswar', qgVal('qg-besswar'));
        }

        // Solar Protection toggle
        var protOn=document.getElementById('qg-prot-on').checked;
        document.getElementById('qg-row-prot').style.display=protOn?'':'none';
        document.getElementById('qg-prot').style.display=protOn?'':'none';

        // Renumber visible scope rows + set price-cell rowspan
        var visRows=[].filter.call(document.querySelectorAll('#qg-page-1 tr.qg-srow'), function(tr){ return tr.style.display!=='none'; });
        visRows.forEach(function(tr,idx){ var c=tr.querySelector('td.no'); if(c) c.textContent=(idx+1); });
        var priceCell=document.getElementById('o-price-cell');
        if(priceCell) priceCell.rowSpan=visRows.length;

        // pricing
        var price=parseFloat(qgVal('qg-price'))||0;
        qgSet('o-price-cell', qgMoney(price));
        qgSet('o-price-total', qgMoney(price));

        var payBody=document.getElementById('qg-pay-body');
        if(QG_PAYMODE==='loan'){
          var financing=parseFloat(qgVal('qg-financing'))||0;
          var diff=price-financing;
          var bank=qgEsc(qgVal('qg-finbank')||'a participating financing partner');
          var da=document.getElementById('qg-diffamt'); if(da) da.value=qgNum(diff);
          payBody.innerHTML=
            '<tr><td>Differential Sum <span style="font-weight:400">(being the difference between the Contract Price and the total amount represented by the Financing)</span></td>'+
              '<td>Within 7 days from (a) the acceptance by the Customer of the Quotation and (b) the approval of the Financing from '+bank+'</td>'+
              '<td class="amt">'+qgNum(diff)+'<br>(System size: '+qgEsc(kwp)+' kWp)</td></tr>'+
            '<tr><td>Financing</td><td>Within 7 days from the Completion.</td><td class="amt">'+qgNum(financing)+'</td></tr>';
        } else {
          var pct=parseFloat(qgVal('qg-depositpct')); if(!isFinite(pct)) pct=0;
          var deposit=price*pct/100, balance=price-deposit;
          var dep=document.getElementById('qg-depositamt'); if(dep) dep.value=qgNum(deposit);
          var bal=document.getElementById('qg-balanceamt'); if(bal) bal.value=qgNum(balance);
          payBody.innerHTML=
            '<tr><td>Deposit</td><td>Within seven (7) days from the date of acceptance of the quotation by the customer.</td><td class="amt">'+qgNum(deposit)+'</td></tr>'+
            '<tr><td>Balance Contract Price</td><td>Within seven (7) days from completion of works and issuance of work completion form.</td><td class="amt">'+qgNum(balance)+'<br>(System size: '+qgEsc(kwp)+' kWp)</td></tr>';
        }

        // signatures
        ['prep','app'].forEach(function(w){
          var img=document.getElementById('o-'+w+'sig');
          if(img){ if(QG_SIG[w]){ img.src=QG_SIG[w]; img.style.display='block'; } else { img.removeAttribute('src'); img.style.display='none'; } }
        });
        qgSet('o-prepname', qgVal('qg-prepname'));
        qgSet('o-preptitle', qgVal('qg-preptitle'));
        qgSet('o-appname', 'Michelle Tan Hui Ling');
        qgSet('o-apptitle', 'Regional Head of Sales & Marketing');
      }

      function qgExportPDF(btn){
        if(typeof window.jspdf==='undefined' || typeof html2canvas==='undefined'){ alert('PDF libraries not loaded.'); return; }
        var orig=btn.textContent; btn.disabled=true; btn.textContent='⏳ Generating PDF…';
        var pages=[document.getElementById('qg-page-1'),document.getElementById('qg-page-2'),document.getElementById('qg-page-3')];
        var pdf=new window.jspdf.jsPDF({orientation:'portrait',unit:'mm',format:'a4',compress:true});
        var PW=210, PH=297;
        var i=0;
        function next(){
          if(i>=pages.length){
            var client=(qgVal('qg-client')||'').replace(/[^\w\s-]/g,'').trim().replace(/\s+/g,'_');
            pdf.save((client?client+'_':'')+'Solar_Quotation.pdf');
            btn.disabled=false; btn.textContent=orig; return;
          }
          // scale 3 on 794px element yields 2382px wide canvas (exact 300 DPI print grade for A4)
          html2canvas(pages[i],{scale:3,backgroundColor:'#ffffff',useCORS:true,logging:false}).then(function(canvas){
            if(i>0) pdf.addPage('a4','portrait');
            // Use PNG (lossless) to avoid lossy JPEG compression artifacts/halos around text
            var imgData=canvas.toDataURL('image/png');
            pdf.addImage(imgData,'PNG',0,0,PW,PH,undefined,'SLOW');
            i++; next();
          }).catch(function(e){ alert('Export failed: '+e.message); btn.disabled=false; btn.textContent=orig; });
        }
        next();
      }

      // ── Editable Word (.docx) export — real text the boss can edit, mirrors the PDF content ──
      function qgLoadDocxLib(){
        return new Promise(function(res,rej){
          if(window.docx) return res(window.docx);
          var s=document.createElement('script');
          s.src='data:text/javascript,';
          s.onload=function(){ window.docx?res(window.docx):rej(new Error('docx library failed to initialise')); };
          s.onerror=function(){ rej(new Error('Could not load the Word library — check internet connection.')); };
          document.head.appendChild(s);
        });
      }
      function qgDataUrlToPng(dataUrl){
        // Word cannot embed WebP — normalise any raster image to PNG bytes via canvas
        return new Promise(function(res,rej){
          var im=new Image();
          im.onload=function(){
            var c=document.createElement('canvas'); c.width=im.naturalWidth; c.height=im.naturalHeight;
            c.getContext('2d').drawImage(im,0,0);
            var b64=c.toDataURL('image/png').split(',')[1];
            var bin=atob(b64), u8=new Uint8Array(bin.length);
            for(var i=0;i<bin.length;i++) u8[i]=bin.charCodeAt(i);
            res({bytes:u8, w:im.naturalWidth, h:im.naturalHeight});
          };
          im.onerror=function(){ rej(new Error('image decode failed')); };
          im.src=dataUrl;
        });
      }
      async function qgExportDOCX(btn){
        var orig=btn.textContent; btn.disabled=true; btn.textContent='⏳ Building Word…';
        try{
          var d=await qgLoadDocxLib();
          // same source values as qgRender()
          var kwp=qgKwp(qgVal('qg-kwp'));
          var scheme=qgVal('qg-scheme'), schemeFull=qgVal('qg-schemefull'), usage=qgVal('qg-usage');
          var addr=qgVal('qg-address').replace(/\s+$/,'');
          var addrNoDot=addr.replace(/\.\s*$/,'');
          var refTail=(qgVal('qg-ref-client')||'DC')+'/Q/'+qgGetInitials()+'/'+(qgVal('qg-ref-year')||'')+'/'+(qgVal('qg-ref-no')||'');
          var price=parseFloat(qgVal('qg-price'))||0;
          var bessOn=document.getElementById('qg-bess-on').checked;
          var protOn=document.getElementById('qg-prot-on').checked;
          var logo=await qgDataUrlToPng(QG_LOGO);
          var sigPrep=QG_SIG.prep?await qgDataUrlToPng(QG_SIG.prep):null;
          var sigApp=QG_SIG.app?await qgDataUrlToPng(QG_SIG.app):null;

          var FONT='Arial';
          function T(t,o){ return new d.TextRun(Object.assign({text:t,font:FONT,size:22},o||{})); }
          function P(kids,o){ return new d.Paragraph(Object.assign({children:Array.isArray(kids)?kids:[kids]},o||{})); }
          var UL={type:d.UnderlineType.SINGLE};
          var NB={style:d.BorderStyle.NONE,size:0,color:'FFFFFF'};
          var noBorders={top:NB,bottom:NB,left:NB,right:NB};
          var BLK={style:d.BorderStyle.SINGLE,size:4,color:'000000'};

          // letterhead as Word page header (auto-repeats on every page)
          var lhW=150, lhH=Math.round(150*logo.h/logo.w);
          var lhAddr=[
            [T('Solar Sdn Bhd (123456789012 (1234567-A))',{bold:true,size:17})],
            [T('Unit 8-2, Menara Impian, Jalan Perdana 5, 47810 Petaling Jaya, Selangor, Malaysia',{size:16})],
            [T('Telephone   ',{bold:true,size:16,color:'E8772A'}),T('+60 3-0000 0000',{size:16})],
            [T('Fax             ',{bold:true,size:16,color:'E8772A'}),T('+60 3-0000 0001',{size:16})],
            [T('Email          ',{bold:true,size:16,color:'E8772A'}),T('hello@solar.example',{size:16})],
            [T('Website      ',{bold:true,size:16,color:'E8772A'}),T('www.solar.example',{size:16})]
          ].map(function(runs){ return new d.Paragraph({children:runs,spacing:{after:20}}); });
          var header=new d.Header({children:[
            new d.Table({width:{size:100,type:d.WidthType.PERCENTAGE},
              borders:{top:NB,bottom:NB,left:NB,right:NB,insideHorizontal:NB,insideVertical:NB},
              rows:[new d.TableRow({children:[
                new d.TableCell({children:[P(new d.ImageRun({data:logo.bytes,transformation:{width:lhW,height:lhH}}))],borders:noBorders,width:{size:48,type:d.WidthType.PERCENTAGE}}),
                new d.TableCell({children:lhAddr,borders:noBorders,width:{size:52,type:d.WidthType.PERCENTAGE}})
              ]})]}),
            new d.Paragraph({children:[],spacing:{after:60}})
          ]});

          // ref block
          function refLine(k,v){ return new d.Paragraph({tabStops:[{type:d.TabStopType.LEFT,position:2400}],
            children:[T(k,{bold:true}),T('\t: '+v,{bold:true})],spacing:{after:30}}); }

          // scope table rows
          function scopeParas(head,lines,plain){
            var out=[];
            if(head) out.push(new d.Paragraph({children:[T(head,{bold:true,underline:UL,size:18})],spacing:{after:20}}));
            (lines||[]).forEach(function(l){ out.push(new d.Paragraph({children:[T(l,{italics:true,size:18})],spacing:{after:10}})); });
            if(plain) out.push(new d.Paragraph({children:[T(plain,{size:18})]}));
            return out;
          }
          var scopeItems=[
            scopeParas('PV Module',['Brand: '+qgVal('qg-pvbrand'),'Total Capacity: '+kwp+'kWp','PV Capacity: '+qgVal('qg-pvwp')+'Wp','Quantity: '+qgVal('qg-qty')+' pcs','Product Warranty: '+qgVal('qg-pvwar'),'Power Guarantee: '+qgVal('qg-pvguar')]),
            scopeParas(qgVal('qg-invtype'),['Brand: '+qgVal('qg-invbrand'),'Grid Inverter Capacity: '+qgVal('qg-invcap')+'kWac','Quantity: '+qgVal('qg-invqty')+' unit','Product Warranty: '+qgVal('qg-invwar')])
          ];
          if(bessOn) scopeItems.push(scopeParas('Solar Battery Storage (BESS)',['Brand: '+qgVal('qg-bessbrand'),'Battery Size Capacity: '+qgVal('qg-besscap')+'kWh','Quantity: '+qgVal('qg-bessqty')+' unit','Product Warranty: '+qgVal('qg-besswar')]));
          scopeItems.push(
            scopeParas('Solar Mounting Structures',['Mounting Structures & necessary mounting clips & supports & inclusive of intermodule cable connection, & earthing system.']),
            scopeParas('Electrical Works',['Balance of System (BOS) comprises - DC / AC Cabling, Junction Box c/w necessary protection, & cable termination works.']),
            scopeParas(null,null,scheme+' Project Testing & Commissioning'),
            scopeParas(null,null,'Engineering Design, Project Management, Operation Manual, Handover & relevant fees & charges related to '+scheme+'.'),
            scopeParas('Solar Care · Defect Liabilities Period (DLP)',[qgVal('qg-dlp')]),
            scopeParas('Solar Care · Maintenance (O&M)',['Free '+qgVal('qg-maint')])
          );
          if(protOn) scopeItems.push(scopeParas('Solar Care · Solar Protection',['Free '+qgVal('qg-prot')]));

          var scopeRows=scopeItems.map(function(paras,idx){
            var cells=[
              new d.TableCell({children:[new d.Paragraph({children:[T(String(idx+1),{size:18})],alignment:d.AlignmentType.CENTER})]}),
              new d.TableCell({children:paras})
            ];
            if(idx===0){ cells.push(new d.TableCell({verticalMerge:d.VerticalMergeType.RESTART,verticalAlign:d.VerticalAlign.CENTER,
              children:[new d.Paragraph({children:[T(qgMoney(price),{bold:true,size:18})],alignment:d.AlignmentType.RIGHT})]})); }
            else { cells.push(new d.TableCell({verticalMerge:d.VerticalMergeType.CONTINUE,children:[]})); }
            return new d.TableRow({children:cells});
          });
          var scopeTable=new d.Table({
            width:{size:100,type:d.WidthType.PERCENTAGE}, columnWidths:[600,7700,1900],
            borders:{top:BLK,bottom:BLK,left:BLK,right:BLK,insideHorizontal:BLK,insideVertical:BLK},
            rows:[ new d.TableRow({tableHeader:true,children:[
                new d.TableCell({children:[new d.Paragraph({children:[T('No',{bold:true,size:18})],alignment:d.AlignmentType.CENTER})]}),
                new d.TableCell({children:[new d.Paragraph({children:[T('Scopes of Work',{bold:true,size:18})]})]}),
                new d.TableCell({children:[new d.Paragraph({children:[T('Total (RM)',{bold:true,size:18})],alignment:d.AlignmentType.CENTER})]})
              ]}) ].concat(scopeRows, [ new d.TableRow({children:[
                new d.TableCell({columnSpan:2,children:[new d.Paragraph({children:[T('Contract Price',{bold:true,size:18})],alignment:d.AlignmentType.RIGHT})]}),
                new d.TableCell({children:[new d.Paragraph({children:[T(qgMoney(price),{bold:true,size:18})],alignment:d.AlignmentType.RIGHT})]})
              ]}) ])
          });

          // payment terms table
          function payCell(txt,o){ return new d.TableCell({children:[new d.Paragraph({children:Array.isArray(txt)?txt:[T(txt,Object.assign({size:18},o))]})]}); }
          var payRows;
          if(QG_PAYMODE==='loan'){
            var financing=parseFloat(qgVal('qg-financing'))||0, diff=price-financing, bank=qgVal('qg-finbank')||'a participating financing partner';
            payRows=[
              new d.TableRow({children:[payCell([T('Differential Sum ',{size:18}),T('(being the difference between the Contract Price and the total amount represented by the Financing)',{size:18})]),
                payCell('Within 7 days from (a) the acceptance by the Customer of the Quotation and (b) the approval of the Financing from '+bank),
                payCell([T(qgNum(diff)+' ',{bold:true,size:18}),T('(System size: '+kwp+' kWp)',{size:16})])]}),
              new d.TableRow({children:[payCell('Financing'),payCell('Within 7 days from the Completion.'),payCell(qgNum(financing),{bold:true})]})
            ];
          } else {
            var pct=parseFloat(qgVal('qg-depositpct')); if(!isFinite(pct)) pct=0;
            var deposit=price*pct/100, balance=price-deposit;
            payRows=[
              new d.TableRow({children:[payCell('Deposit'),payCell('Within seven (7) days from the date of acceptance of the quotation by the customer.'),payCell(qgNum(deposit),{bold:true})]}),
              new d.TableRow({children:[payCell('Balance Contract Price'),payCell('Within seven (7) days from completion of works and issuance of work completion form.'),
                payCell([T(qgNum(balance)+'  ',{bold:true,size:18}),T('(System size: '+kwp+' kWp)',{size:16})])]})
            ];
          }
          var payTable=new d.Table({width:{size:100,type:d.WidthType.PERCENTAGE},columnWidths:[2600,5300,2300],
            borders:{top:BLK,bottom:BLK,left:BLK,right:BLK,insideHorizontal:BLK,insideVertical:BLK},
            rows:[new d.TableRow({tableHeader:true,children:[payCell('Payment',{bold:true}),payCell('Time payable',{bold:true}),payCell('Amount (RM)',{bold:true})]})].concat(payRows)});

          // signature block
          function signCol(lbl,sig,name,title){
            var kids=[new d.Paragraph({children:[T(lbl,{size:18})],spacing:{after:sig?60:600}})];
            if(sig){ var w=110,h=Math.round(110*sig.h/sig.w); kids.push(P(new d.ImageRun({data:sig.bytes,transformation:{width:w,height:h}}))); }
            kids.push(new d.Paragraph({children:[],border:{bottom:{style:d.BorderStyle.SINGLE,size:6,color:'000000'}},spacing:{after:60}}));
            kids.push(new d.Paragraph({children:[T(name,{bold:true,size:18})]}));
            kids.push(new d.Paragraph({children:[T(title,{size:18})]}));
            return new d.TableCell({children:kids,borders:noBorders,width:{size:50,type:d.WidthType.PERCENTAGE}});
          }
          var signTable=new d.Table({width:{size:100,type:d.WidthType.PERCENTAGE},
            borders:{top:NB,bottom:NB,left:NB,right:NB,insideHorizontal:NB,insideVertical:NB},
            rows:[new d.TableRow({children:[
              signCol('Prepared by,',sigPrep,qgVal('qg-prepname'),qgVal('qg-preptitle')),
              signCol('Approved by,',sigApp,'Michelle Tan Hui Ling','Regional Head of Sales & Marketing')
            ]})]});

          function bankGrid(bankName){
            return [
              new d.Paragraph({tabStops:[{type:d.TabStopType.LEFT,position:2400}],children:[T('Account Name'),T('\t: '),T('SOLAR SDN BHD (1234567-A)',{bold:true})],spacing:{after:20}}),
              new d.Paragraph({tabStops:[{type:d.TabStopType.LEFT,position:2400}],children:[T('Bank'),T('\t: '),T(bankName,{bold:true})],spacing:{after:20}}),
              new d.Paragraph({tabStops:[{type:d.TabStopType.LEFT,position:2400}],children:[T('Account No.'),T('\t: '),T(bankName.indexOf('PARTNER')===0?'0000 0000 0000':'0000 0000 000',{bold:true})],spacing:{after:20}})
            ];
          }
          var pgBreak=function(){ return new d.Paragraph({children:[new d.PageBreak()]}); };

          var doc=new d.Document({sections:[{
            properties:{page:{size:{width:11906,height:16838},margin:{top:850,right:850,bottom:720,left:850}}},
            headers:{default:header},
            children:[
              refLine('Our Ref','SSSB/SMD/'+refTail),
              refLine('Date',qgVal('qg-date')),
              refLine('Client Name',qgVal('qg-client')),
              refLine('Address',addr),
              new d.Paragraph({children:[T('Dear Sir/Madam,')],spacing:{before:120,after:120}}),
              new d.Paragraph({children:[T('TO DESIGN, SUPPLY, DELIVER, INSTALL, TEST AND COMMISSION '+kwp+'kWp ON GRID SYSTEM UNDER '+(scheme+' ('+schemeFull+')').toUpperCase()+' SCHEME (FOR '+usage.toUpperCase()+' USAGE) '+addrNoDot.toUpperCase()+'.',{bold:true,underline:UL})],spacing:{after:120}}),
              new d.Paragraph({children:[T('Thank you for your inquiry.')],spacing:{after:80}}),
              new d.Paragraph({alignment:d.AlignmentType.JUSTIFIED,spacing:{after:120},children:[
                T('Please find our Quotation '),T('to design, supply, deliver, install, test and commission '+kwp+'kWp on grid system under '+scheme+' ('+schemeFull+') Scheme',{bold:true}),
                T(' at '),T(addrNoDot,{bold:true}),T(' as following: -')]}),
              scopeTable,
              pgBreak(),
              new d.Paragraph({children:[T('Delivery Date and Completion:',{bold:true})],spacing:{after:80}}),
              new d.Paragraph({alignment:d.AlignmentType.JUSTIFIED,spacing:{after:160},children:[T('1.  Within 3 months from the Sustainable Energy Development Authority (SEDA) MALAYSIA approval and Tenaga Nasional Berhad (TNB) approval, subject to TNB’s availability to change the existing meter to a bidirectional meter.')]}),
              new d.Paragraph({children:[T('Payment Terms:',{bold:true})],spacing:{after:80}}),
              payTable,
              new d.Paragraph({alignment:d.AlignmentType.JUSTIFIED,spacing:{before:160,after:80},children:[T('This Quotation is subject to the terms and conditions of the Contract of Sale and Installation of Solar System – General Terms and Conditions (“GT&C”). A copy of the GT&C is attached herein.')]}),
              new d.Paragraph({alignment:d.AlignmentType.JUSTIFIED,spacing:{after:80},children:[T('All terms used herein unless separately defined here shall have the meanings ascribed to it in the GT&C.')]}),
              new d.Paragraph({alignment:d.AlignmentType.JUSTIFIED,spacing:{after:80},children:[T('Please do not hesitate to contact us if you need further information. We look forward to your valued order.')]}),
              new d.Paragraph({children:[T('Thank you.')],spacing:{after:80}}),
              new d.Paragraph({children:[T('Yours Sincerely,')],spacing:{after:200}}),
              signTable,
              pgBreak(),
              new d.Paragraph({children:[T('Memorandum of Acceptance',{bold:true,size:26})],spacing:{after:120}}),
              new d.Paragraph({children:[T('I/we, hereby agree and accept the terms and conditions as stipulated above and the GT&C.')],spacing:{after:400}}),
              new d.Paragraph({children:[],border:{bottom:{style:d.BorderStyle.SINGLE,size:6,color:'000000'}},spacing:{after:160}}),
              refLine('Name',''), refLine('NRIC No',''), refLine('Contact No',''), refLine('Date',''),
              new d.Paragraph({children:[],border:{bottom:{style:d.BorderStyle.SINGLE,size:4,color:'999999'}},spacing:{before:200,after:200}}),
              new d.Paragraph({children:[T('Payment Details',{bold:true,underline:UL})],spacing:{after:80}}),
              new d.Paragraph({children:[T('Kindly make payment via Cheque, Bank Transfer (TT), or Credit Card.')],spacing:{after:160}}),
              new d.Paragraph({children:[T('To:')],spacing:{after:60}})
            ].concat(bankGrid('PARTICIPATING FINANCING PARTNER'),
              [new d.Paragraph({children:[T('OR')],spacing:{before:100,after:100}})],
              bankGrid('PARTICIPATING FINANCING PARTNER'),
              [new d.Paragraph({spacing:{before:240},alignment:d.AlignmentType.JUSTIFIED,children:[T('Upon successful payment, kindly submit the payment slip to your Sales Representative or email it to sales@solar.example for payment verification.')]})])
          }]});

          var blob=await d.Packer.toBlob(doc);
          var client=(qgVal('qg-client')||'').replace(/[^\w\s-]/g,'').trim().replace(/\s+/g,'_');
          var a=document.createElement('a');
          a.href=URL.createObjectURL(blob);
          a.download=(client?client+'_':'')+'Solar_Quotation.docx';
          a.click();
          URL.revokeObjectURL(a.href);
        }catch(e){ alert('Word export failed: '+e.message); }
        btn.disabled=false; btn.textContent=orig;
      }

      // Default the quotation date to today (ordinal format, e.g. "2nd July 2026"); stays editable.
      document.addEventListener('DOMContentLoaded', function(){
        var el=document.getElementById('qg-date');
        if(!el || el.value.trim()!=='') return;
        var d=new Date(), n=d.getDate();
        var suf=(n%100>=11 && n%100<=13)?'th':({1:'st',2:'nd',3:'rd'}[n%10]||'th');
        el.value = n+suf+' '+d.toLocaleDateString('en-GB',{month:'long'})+' '+d.getFullYear();
      });
    

/* ── section break ── */

const monthLabels = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];

function buildBillsGrid() {
  const wrap = document.getElementById("billsGrid");
  wrap.innerHTML = "";
  monthLabels.forEach((m, i) => {
    const cell = document.createElement("div");
    cell.className = "bill-cell";
    cell.innerHTML = `
      <label style="display:flex;flex-direction:column;align-items:flex-start;gap:2px;min-height:28px;margin-bottom:2px;">
        <span style="font-family:var(--f-body);font-size:9.5px;font-weight:600;letter-spacing:0.12em;text-transform:uppercase;color:var(--ink-mute);">${m} (RM)</span>
        <span id="kwh_est_${i}" style="font-size:8.5px;font-weight:600;color:var(--ink-mute);font-family:var(--f-num);font-variant-numeric:tabular-nums;white-space:nowrap;height:11px;line-height:1;"></span>
      </label>
      <input type="number" step="0.01" id="bill_${i}" oninput="updateAverages()" placeholder="0">
    `;
    wrap.appendChild(cell);
  });
}

function getBills() {
  const vals = [];
  for (let i = 0; i < 12; i++) {
    const v = parseFloat(document.getElementById("bill_"+i).value);
    if (!isNaN(v) && v > 0) vals.push(v);
  }
  return vals;
}

// Real kWh for a month if imported from the bill and still matching the RM value
// shown (a manual RM edit invalidates it); otherwise null.
function getMonthRealKwh(i) {
  const el = document.getElementById("bill_"+i);
  if (!el) return null;
  const kwh = parseFloat(el.dataset.kwh);
  const forVal = parseFloat(el.dataset.kwhFor);
  const cur = parseFloat(el.value);
  if (!isNaN(kwh) && kwh > 0 && !isNaN(forVal) && !isNaN(cur) && Math.abs(forVal - cur) < 0.005) return kwh;
  return null;
}

// Average monthly kWh across entered months — uses each month's actual kWh when the
// bill was imported (accurate), else falls back to RM ÷ effective tariff (estimate).
// Returns { kwh, anyReal, allReal, months }.
function getAvgMonthlyKwh(tariff) {
  let sum = 0, count = 0, real = 0;
  for (let i = 0; i < 12; i++) {
    const bill = parseFloat(document.getElementById("bill_"+i)?.value) || 0;
    if (bill <= 0) continue;
    const rk = getMonthRealKwh(i);
    const k = (rk != null) ? rk : (tariff > 0 ? bill / tariff : 0);
    if (k > 0) { sum += k; count++; if (rk != null) real++; }
  }
  return { kwh: count ? sum / count : 0, anyReal: real > 0, allReal: count > 0 && real === count, months: count };
}

function updateAverages() {
  const bills = getBills();
  const tariff = parseFloat(document.getElementById("tariff").value) || 0;
  const psh = parseFloat(document.getElementById("psh").value) || 3.90;
  const mdVal = parseFloat(document.getElementById("maxDemand")?.value) || 0;

  // Task 3: per-month kWh inline in each label — actual (from imported bill) or estimate
  for (let i = 0; i < 12; i++) {
    const span = document.getElementById("kwh_est_" + i);
    if (!span) continue;
    const billVal = parseFloat(document.getElementById("bill_" + i)?.value) || 0;
    const rk = getMonthRealKwh(i);
    if (rk != null) {
      span.textContent = "✓ " + fmtInt(rk) + " kWh";
      span.style.color = "var(--green,#16A34A)";
    } else {
      span.textContent = (tariff > 0 && billVal > 0) ? "≈ " + fmtInt(billVal / tariff) + " kWh" : "";
      span.style.color = "var(--ink-mute)";
    }
  }

  const legend = document.getElementById("formulaLegend");
  if (bills.length === 0) {
    document.getElementById("averagesRow").innerHTML =
      `<span>Enter at least one month's bill to see averages.</span>`;
    if (legend) legend.style.display = "none";
    return;
  }
  const avgBill = bills.reduce((a,b)=>a+b,0) / bills.length;
  const kwhInfo = getAvgMonthlyKwh(tariff);
  const monthlyKwh = kwhInfo.kwh || (tariff > 0 ? avgBill / tariff : 0);
  const dailyKwh = monthlyKwh / 30;
  const suggestedKwp = psh > 0 ? Math.ceil(dailyKwh) / psh : 0;
  const mdStr = mdVal > 0 ? `<span><strong>Max Demand (MD):</strong> ${fmt(mdVal, 1)} kW</span>` : "";
  const kwhSrc = kwhInfo.allReal ? ' <span style="color:var(--green,#16A34A);font-weight:700;">(actual)</span>'
              : kwhInfo.anyReal ? ' <span style="color:var(--green,#16A34A);font-weight:700;">(part actual)</span>'
              : ' <span style="color:var(--ink-faint);">(est.)</span>';
  document.getElementById("averagesRow").innerHTML = `
    <span><strong>Months entered:</strong> ${bills.length}</span>
    <span><strong>Avg Bill:</strong> RM ${fmt(avgBill)}</span>
    <span><strong>Avg Monthly kWh:</strong> ${fmt(monthlyKwh, 0)}${kwhSrc}</span>
    <span><strong>kWh / day:</strong> ${fmt(dailyKwh, 1)}</span>
    <span><strong>Suggested kWp (kWh/day ÷ PSH):</strong> <span style="color:var(--accent);font-weight:700;font-family:var(--f-num);">${fmt(suggestedKwp, 2)}</span></span>
    ${mdStr}
  `;
  if (legend) legend.style.display = "block";
}

function rmCell(value, opts) {
  opts = opts || {};
  const negative = value < 0;
  const abs = Math.abs(value);
  const text = (opts.dp !== undefined) ? fmt(abs, opts.dp) : fmtInt(abs);
  const cls = [negative ? "neg" : "", opts.cls || ""].join(" ").trim();
  const display = negative ? `(${text})` : text;
  return `<td class="${cls}"><div class="rm-pair"><span>RM</span><span>${display}</span></div></td>`;
}

function calculate() {
  // ---- inputs ----
  const bills = getBills();
  const tariff0 = parseFloat(document.getElementById("tariff").value) || 0.365;
  const kwp = parseFloat(document.getElementById("systemKwp").value) || 0;
  const kwac = parseFloat(document.getElementById("systemKwac").value) || 0;
  const sysCost = parseFloat(document.getElementById("systemCost").value) || 0;
  const psh = parseFloat(document.getElementById("psh").value) || 3.90;
  const degRate = (parseFloat(document.getElementById("degradation").value) || 0) / 100;
  const tariffInc = (parseFloat(document.getElementById("tariffIncrease").value) || 0) / 100;
  const tariffStep = Math.max(1, parseInt(document.getElementById("tariffStep").value) || 3);
  const selfCons = (parseFloat(document.getElementById("selfConsumption").value) || 100) / 100;
  const panelW = parseFloat(document.getElementById("panelWattage").value) || 720;
  const omPerPanel = parseFloat(document.getElementById("omPerPanel").value) || 50;
  const omInc = (parseFloat(document.getElementById("omIncrease").value) || 0) / 100;
  const omFreeYears = parseInt(document.getElementById("omFreeYears").value) || 1;

  // Use manually entered panel count if provided, otherwise back-calculate from kWp
  const panelOverride = parseInt(document.getElementById("numPanelsOverride")?.value);
  const numPanels = (panelOverride > 0) ? panelOverride : (panelW > 0 ? Math.ceil(kwp * 1000 / panelW) : 0);
  const omBase = numPanels * omPerPanel;

  // ---- core calcs ----
  const avgBill = bills.length ? bills.reduce((a,b)=>a+b,0) / bills.length : 0;
  // Prefer actual kWh imported from the bills; fall back to RM ÷ effective tariff.
  const kwhInfo = getAvgMonthlyKwh(tariff0);
  const monthlyConsumptionKwh = kwhInfo.kwh || (tariff0 > 0 ? avgBill / tariff0 : 0);
  const annualBillKwh = monthlyConsumptionKwh * 12;

  const year1Generation = psh * kwp * 365;
  const monthlyYield = year1Generation / 12; // kWh

  // NEM Consumer Type — from the Solar ATAP Guidelines §13:
  // - Domestic:     export credit = Energy Charge rate (= tariffY, the retail effective rate)
  // - Non-Domestic: export credit = Average SMP (much lower, typically ~15–20 sen/kWh)
  const nemType = (document.getElementById('nemType')?.value) || 'residential';
  const smpRate = parseFloat(document.getElementById('smpRate')?.value) || 0.1881;

  // Build 25-year rows
  const rows = [];
  let generation = year1Generation;
  let cumulative = -sysCost; // year 0 starting balance
  let totalEnergySaving = 0;
  let totalNemExportCredit = 0;
  let totalNetSaving = 0;
  let totalGeneration = 0;
  let totalOM = 0;

  // NEM: Maximum Allowable Quantity (annual) = kWac × PSH × 365
  // Years 1–10: NEM active — exported energy (up to MAQ) earns a 1:1 bill-offset credit.
  // Years 11–25: NEM period expires — only on-site self-consumption saves money.
  const annualMAQ = kwac * psh * 365;

  for (let y = 1; y <= 25; y++) {
    const tariffY = tariff0 * Math.pow(1 + tariffInc, Math.floor((y - 1) / tariffStep));
    const selfConsSaving = generation * tariffY * selfCons;

    // NEM export credit (Years 1–10 only)
    // Domestic: credited at Energy Charge (tariffY) — 1:1 with retail rate (§13 Solar ATAP)
    // Non-Domestic/Commercial: credited at Average SMP — significantly lower than retail (§13)
    // AFA does NOT apply to export credit (§3.6.1(d))
    const exportedKwh = generation * (1 - selfCons);
    const nemCreditRateY = nemType === 'commercial' ? smpRate : tariffY;
    const nemExportCredit = y <= 10 ? Math.min(exportedKwh, annualMAQ) * nemCreditRateY : 0;

    const energySaving = selfConsSaving + nemExportCredit;

    let om = 0;
    if (y > omFreeYears) {
      const yearsSinceStart = y - omFreeYears - 1; // 0-indexed
      om = omBase * Math.pow(1 + omInc, yearsSinceStart);
    }
    const netSaving = energySaving - om;
    cumulative += netSaving;

    rows.push({
      year: y,
      generation,
      tariff: tariffY,
      selfConsSaving,
      nemExportCredit,
      energySaving,
      totalSaving: netSaving,   // Net of O&M (was incorrectly = energySaving)
      om,
      netSaving,
      cumulative
    });

    totalGeneration += generation;
    totalEnergySaving += energySaving;
    totalNemExportCredit += nemExportCredit;
    totalNetSaving += netSaving;
    totalOM += om;

    // degrade for next year
    generation = generation * (1 - degRate);
  }

  // Build chart data from rows (annSaving = energySaving per year, cumSaving = running cumulative)
  const yearDataForCharts = rows.map(r => ({
    year: r.year,
    annSaving: r.netSaving,
    cumSaving: r.cumulative + sysCost // relative to zero
  }));
  window._lastYearData = yearDataForCharts; // store globally for slide export
  if (typeof renderCharts === 'function') renderCharts(yearDataForCharts);

  // Summary metrics
  const cumulativeYield = totalNetSaving; // net of O&M, matches the payback chart year-25 value
  const annualSavingY1 = rows[0].energySaving;
  const monthlySavingY1 = annualSavingY1 / 12;
  const coverage = avgBill > 0 ? (monthlySavingY1 / avgBill) : 0;

  // Payback period (years) — first year cumulative >= 0
  let paybackYears = null;
  for (let i = 0; i < rows.length; i++) {
    if (rows[i].cumulative >= 0) {
      // linear interp between year i and i-1
      const prev = i === 0 ? -sysCost : rows[i-1].cumulative;
      const curr = rows[i].cumulative;
      const fraction = (0 - prev) / (curr - prev);
      paybackYears = (rows[i].year - 1) + fraction;
      break;
    }
  }

  // Roof area and CO2 offset
  const roofAreaPerPanel = 2.70; // m² per panel (standard ~1.65m × 1.0m + spacing)
  const totalRoofArea    = numPanels * roofAreaPerPanel;
  const gef2             = parseFloat(document.getElementById('gef')?.value) || 0.000740;
  const co2PerYear       = year1Generation * gef2;  // physical kWh × GEF — correct for both residential and commercial

  // IRR (Newton's method on annual net cashflows: -sysCost at y0, netSaving at y1..25)
  const cashflows = [-sysCost, ...rows.map(r => r.netSaving)];
  const irr = computeIRR(cashflows);

  // Render
  const monthlySelfConsY1  = rows[0].selfConsSaving / 12;
  const monthlyExportCrY1  = rows[0].nemExportCredit / 12;
  const _summaryData = {
    kwp, kwac, sysCost, paybackYears, irr, cumulativeYield,
    monthlyYield, year1Generation, psh, monthlySavingY1, annualSavingY1, coverage,
    roofAreaPerPanel, totalRoofArea, numPanels, numPanels2: numPanels, co2PerYear, totalGeneration,
    monthlySelfConsY1, monthlyExportCrY1,
    nemType
  };
  window._lastSummary = _summaryData; // store globally for slide export

  // ── Invalidate cached slide captures — the projection just changed ──────────
  // Audit Table (pb-s4) and Lifetime Value (pb-s10) slides are html2canvas
  // snapshots. The export path reuses any existing snapshot, so without this a
  // template apply or input edit would export STALE numbers (old system size,
  // old savings) even though the FPT recalculated. Clearing them forces a fresh
  // capture on the next view or export.
  ['pb-s4-capture','pb-s10-capture'].forEach(function(cid){
    var cimg = document.getElementById(cid);
    if (cimg) { cimg.src = ''; cimg.style.display = 'none'; }
  });
  var _s4ph = document.getElementById('pb-s4-placeholder');  if (_s4ph)  _s4ph.style.display  = 'flex';
  var _s10ph = document.getElementById('pb-s10-placeholder'); if (_s10ph) _s10ph.style.display = 'flex';
  // NOTE: no live re-capture here. When the user opens the Audit Table / Lifetime
  // slide, pbShowSlide() already re-captures fresh; the export path regenerates
  // because the snapshot is now empty. Firing a capture from calculate() could
  // overlap with an in-flight export capture and hang/deform the output.
  renderSummary(_summaryData);
  renderYearsTable(rows, { totalGeneration, totalEnergySaving, totalNemExportCredit, totalNetSaving, totalOM, sysCost, paybackYears, nemType, smpRate });
  renderRemarks();
  updateSubtitle();
  if (typeof pbSyncFromTool === 'function') {
    pbSyncFromTool();
  }
}

function renderSummary(s) {
  const t = document.getElementById("summaryTable");
  t.innerHTML = `
    <tr class="head"><td>System Size</td><td>${fmt(s.kwp,2)} kWp${s.kwac > 0 ? ' / ' + fmt(s.kwac,0) + ' kWac' : ''}</td></tr>
    <tr><td class="label">System Cost</td><td class="value">RM ${fmt(s.sysCost, 2)}</td></tr>
    <tr><td class="label">Return of Investment</td><td class="value">${s.paybackYears !== null ? fmt(s.paybackYears, 2) + " years" : "&gt; 25 years"}</td></tr>
    <tr><td class="label">Cumulative Yield in RM<br>over 25 years</td><td class="value">RM ${fmt(s.cumulativeYield, 2)}</td></tr>
    <tr class="netprofit"><td class="label">Net Profit<br>After Investment</td><td class="value">RM ${fmt(s.cumulativeYield - s.sysCost, 2)}</td></tr>
    <tr><td class="label">Monthly Energy Yield</td><td class="value">${fmt(s.monthlyYield/1000, 2)} MWh</td></tr>
    <tr><td class="label">Annual Energy Yield</td><td class="value">${fmt(s.year1Generation/1000, 0)} MWh</td></tr>
    <tr><td class="label">Peak Sun hours per day</td><td class="value">${fmt(s.psh, 2)} hrs</td></tr>
    <tr><td class="label">Net Monthly Saving (Yr 1)</td><td class="value">RM ${fmt(s.monthlySavingY1, 2)}</td></tr>
    <tr><td class="label">Net Annual Saving (Yr 1)</td><td class="value">RM ${fmt(s.annualSavingY1, 2)}</td></tr>
    <tr><td class="label">Roof Area Required</td><td class="value">${fmt(s.roofAreaPerPanel, 2)} m² per panel<br><span style="font-size:11px;font-weight:500;color:var(--ink-mute);">≈ ${fmt(s.totalRoofArea, 0)} m² total (${s.numPanels2} panels)</span></td></tr>
    <tr><td class="label">CO₂ Offset / Year</td><td class="value">~${fmt(s.co2PerYear, 2)} tonnes CO₂/yr</td></tr>
    <tr class="coverage"><td class="label">Annual Consumption<br>Covered by Solar</td><td class="value">${fmt(s.coverage*100, 1)}%</td></tr>
  `;
  updateInfographic(s);
}

function updateInfographic(s) {
  const fmtRM  = fmtRMWithSymbol;
  const fmtRMn = v => v != null ? (v < 0 ? '−RM ' : 'RM ') + fmtInt(Math.abs(v)) : '—';

  // Get actual avg bill from inputs
  const bills = [];
  for(let i=0;i<12;i++){const el=document.getElementById('bill_'+i);if(el&&el.value)bills.push(parseFloat(el.value)||0);}
  const realAvgBill = bills.length ? bills.reduce((a,b)=>a+b,0)/bills.length : 0;
  const noB = realAvgBill || (s.monthlySavingY1 > 0 ? s.monthlySavingY1 / Math.max(0.01, s.coverage||0.33) : 0);

  // Split savings into self-consumption and NEM export credit
  const selfConsSave   = s.monthlySelfConsY1  || 0;  // grid avoided — reduces bill directly
  const exportCredit   = s.monthlyExportCrY1  || 0;  // export earns back credit on bill

  // Residual bill after self-consumption offsets grid draw
  const residualBill   = Math.max(0, noB - selfConsSave);

  // After export credit is applied to residual bill
  const netBillYesB    = Math.max(0, residualBill - exportCredit);

  // Export income = credit that exceeds the residual bill (earns more than the bill)
  const exportIncome   = Math.max(0, exportCredit - residualBill);

  // "With Solar" display bill: residual after both savings
  const yesB           = netBillYesB;

  // Monthly Bill Reduction % = total saving (selfCons + export) / original bill
  const totalMonthlySave = selfConsSave + exportCredit;
  const billReductionPct = noB > 0 ? Math.min(100, (totalMonthlySave / noB) * 100) : 0;

  const payback = s.paybackYears;
  const co2 = s.co2PerYear;
  const cov = s.coverage*100;

  const el = id => document.getElementById(id);
  if(el('inf-no-bill'))    el('inf-no-bill').textContent    = fmtRM(noB);
  if(el('inf-yes-bill'))   el('inf-yes-bill').textContent   = exportIncome > 0 ? '+' + fmtRM(exportIncome) + ' earned' : fmtRM(yesB);
  if(el('inf-yes-bill-label')) el('inf-yes-bill-label').textContent = exportIncome > 0 ? 'Export credit earned' : 'Estimated monthly utility bill';
  if(el('inf-no-annual'))  el('inf-no-annual').textContent  = fmtRM(noB*12);
  if(el('inf-yes-annual')) el('inf-yes-annual').textContent = exportIncome > 0 ? '+' + fmtRM(exportIncome*12) + '/yr' : fmtRM(yesB*12);
  if(el('inf-export-monthly')) el('inf-export-monthly').textContent = exportCredit > 0 ? fmtRM(exportCredit) : '—';
  if(el('inf-export-label'))   el('inf-export-label').textContent   = s.nemType === 'commercial' ? 'Export (SMP rate)' : 'Export credit (1:1)';
  if(el('inf-no-25yr'))    el('inf-no-25yr').textContent    = fmtRM(noB*12*25);
  if(el('inf-yes-25yr'))   el('inf-yes-25yr').textContent   = fmtRM(yesB*12*25);
  if(el('inf-yes-dep'))    el('inf-yes-dep').textContent    = cov > 0 ? '~'+(100-cov).toFixed(0)+'%' : '—';
  if(el('inf-save-monthly')) el('inf-save-monthly').textContent = fmtRM(s.monthlySavingY1);
  if(el('inf-save-25yr'))  el('inf-save-25yr').textContent  = fmtRM(s.cumulativeYield);
  if(el('inf-stat-payback')) el('inf-stat-payback').textContent = payback != null ? payback.toFixed(1)+' yrs' : '—';
  if(el('inf-stat-yr1'))   el('inf-stat-yr1').textContent   = fmtRM(s.annualSavingY1);
  if(el('inf-stat-co2'))   el('inf-stat-co2').textContent   = co2 > 0 ? co2.toFixed(2)+' t' : '—';
  if(el('inf-stat-cov'))   el('inf-stat-cov').textContent   = cov > 0 ? cov.toFixed(1)+'%' : '—';

  // Headline KPI boxes (graphics export zone)
  const paybackRng = payback != null ? Math.floor(payback)+'–'+Math.ceil(payback)+' Yrs' : '—';
  const billPct    = s.coverage > 0 ? s.coverage.toFixed(1) : '—';

  if(el('gkpi-kwp'))          el('gkpi-kwp').textContent          = s.kwp ? s.kwp.toFixed(2)+' kWp' : '—';
  if(el('gkpi-kwp-sub'))      el('gkpi-kwp-sub').textContent      = s.numPanels2 ? s.numPanels2+' panels installed' : '— panels installed';
  if(el('gkpi-billpct'))      el('gkpi-billpct').textContent      = billReductionPct > 0 ? billReductionPct.toFixed(1)+'%' : (billPct !== '—' ? billPct+'%' : '—%');
  if(el('gkpi-billpct-breakdown')) {
    const scRM  = selfConsSave > 0 ? 'RM '+Math.round(selfConsSave).toLocaleString('en-MY')+' self-use' : '';
    const expRM = exportCredit > 0 ? 'RM '+Math.round(exportCredit).toLocaleString('en-MY')+' export' : '';
    el('gkpi-billpct-breakdown').textContent = scRM && expRM ? scRM+' · '+expRM : (scRM || expRM);
  }
  if(el('gkpi-panels'))       el('gkpi-panels').textContent       = s.numPanels2 ? s.numPanels2+' units' : '—';
  if(el('gkpi-syssize'))      el('gkpi-syssize').textContent      = s.kwp ? s.kwp.toFixed(2)+' kWp' : '—';
  if(el('gkpi-syssize-panels')) el('gkpi-syssize-panels').textContent = s.numPanels2 ? s.numPanels2+' panels' : '—';
  if(el('gkpi-genkwh'))       el('gkpi-genkwh').textContent       = s.year1Generation ? Math.round(s.year1Generation).toLocaleString()+' kWh/yr' : '—';
  if(el('gkpi-roofarea'))     el('gkpi-roofarea').textContent     = s.totalRoofArea ? Math.round(s.totalRoofArea)+' m²' : '—';
  if(el('gkpi-lifetime-gen')) {
    const tg = s.totalGeneration ? (s.totalGeneration / 1000).toFixed(1) : '—';
    el('gkpi-lifetime-gen').textContent = tg !== '—' ? tg+' MWh' : '— MWh';
  }

  // Subtitle line
  const tariffInc = document.getElementById('tariffIncrease')?.value || '5';
  if(el('gfx-subtitle')) el('gfx-subtitle').innerHTML =
    `Savings projections based on prevailing TNB tariff with ${tariffInc}% p.a. escalation.<br>Actual performance subject to site conditions. Solar · SEDA-registered provider.`;

  // Environmental impact stats (Year 1)
  const gef      = 0.000740; // tCO₂/kWh — Malaysia GEF
  const treeKg   = 21.77;    // kg CO₂ absorbed per tree per year (USDA Forest Service)
  const carCo2   = 2.4;      // tCO₂/yr per average car (JPJ/MyHijau)
  const coalFact = 2.42;     // tCO₂/t bituminous coal (EPA)
  const yr1Gen   = s.year1Generation || 0;
  const co2yr1   = yr1Gen * gef;
  const trees    = co2yr1 > 0 ? Math.round(co2yr1 * 1000 / treeKg).toLocaleString() : '—';
  const cars     = co2yr1 > 0 ? Math.round(co2yr1 / carCo2) : '—';
  const coal     = co2yr1 > 0 ? (co2yr1 / coalFact).toFixed(1)+' t' : '—';
  if(el('inf-env-trees')) el('inf-env-trees').textContent = trees;
  if(el('inf-env-cars'))  el('inf-env-cars').textContent  = cars;
  if(el('inf-env-coal'))  el('inf-env-coal').textContent  = coal;

  // ── New redesigned layout IDs ──────────────────────────────
  if(el('inf-with-bill'))   el('inf-with-bill').textContent   = exportIncome > 0 ? '+ ' + fmtRM(exportIncome) : fmtRM(yesB);
  if(el('inf-with-bill-note')) el('inf-with-bill-note').textContent = exportIncome > 0 ? 'Export credit earned monthly' : 'Estimated monthly utility bill';
  if(el('inf-export-credit')) el('inf-export-credit').textContent  = exportCredit > 0 ? fmtRM(exportCredit)+'/mo' : '—';
  if(el('inf-export-pct'))    el('inf-export-pct').textContent     = noB > 0 && exportCredit > 0 ? ((exportCredit/noB)*100).toFixed(0)+'% of bill' : '';
  // Show/hide the export credit row in the With Solar panel
  const expRow = el('inf-export-row');
  if (expRow) expRow.style.display = exportCredit > 0 ? 'flex' : 'none';
  if(el('inf-with-annual')) el('inf-with-annual').textContent = fmtRM(yesB*12);
  if(el('inf-with-25yr'))   el('inf-with-25yr').textContent   = fmtRM(yesB*12*25);
  if(el('inf-with-grid'))   el('inf-with-grid').textContent   = cov > 0 ? '~'+(100-cov).toFixed(0)+'%' : '—%';
  if(el('inf-monthly-save'))el('inf-monthly-save').textContent= fmtRM(s.monthlySavingY1);
  if(el('inf-25yr-save'))   el('inf-25yr-save').textContent   = fmtRM(s.cumulativeYield);
  if(el('inf-payback'))     el('inf-payback').textContent     = payback != null ? payback.toFixed(1)+' yrs' : '—';
  if(el('inf-annual-save')) el('inf-annual-save').textContent = fmtRM(s.annualSavingY1);
  if(el('inf-co2-yr'))      el('inf-co2-yr').textContent      = co2 > 0 ? co2.toFixed(2)+' t' : '—';
  if(el('inf-solar-cover')) el('inf-solar-cover').textContent = cov > 0 ? cov.toFixed(1)+'%' : '—';

  // (live #paybackChart render removed with the Graphics panel — the curve
  //  now lives in renderHeroVerdict / renderVerdictZone)

  // Sync proposal cover with latest FPT data
  if (typeof pbUpdate === "function") pbUpdate();

  if (typeof renderHeroVerdict === 'function') renderHeroVerdict(s);
  if (typeof renderVerdictZone === 'function') renderVerdictZone(s);

}

// ── "The Verdict" export zone (Projected Savings slide, page 1 of financial pair) ──
// Same derivations as updateInfographic so both surfaces always agree.
function renderVerdictZone(s) {
  const zone = document.getElementById('verdict-export-zone');
  if (!zone || !s) return;
  const yd = window._lastYearData || [];
  const fmtRM = fmtRMWithSymbol;
  const set = (id, txt) => { const el = document.getElementById(id); if (el) el.textContent = txt; };

  const bills = [];
  for (let i = 1; i <= 12; i++) { const el = document.getElementById('bill-' + i); if (el && el.value) bills.push(parseFloat(el.value) || 0); }
  const realAvgBill  = bills.length ? bills.reduce((a, b) => a + b, 0) / bills.length : 0;
  const noB          = realAvgBill || (s.monthlySavingY1 > 0 ? s.monthlySavingY1 / Math.max(0.01, s.coverage || 0.33) : 0);
  const selfConsSave = s.monthlySelfConsY1 || 0;
  const exportCredit = s.monthlyExportCrY1 || 0;
  const residualBill = Math.max(0, noB - selfConsSave);
  const yesB         = Math.max(0, residualBill - exportCredit);
  const exportIncome = Math.max(0, exportCredit - residualBill);
  const keep         = noB - yesB + exportIncome;

  set('vz-bill-now', fmtRM(noB));
  const vzBillSolarEl = document.getElementById('vz-bill-solar');
  if (vzBillSolarEl) vzBillSolarEl.innerHTML = (yesB > 0 ? fmtRM(yesB) : 'RM 0') + '<sup style="font-size:0.45em;font-weight:700;vertical-align:super;color:rgba(255,255,255,0.85);">*</sup>';
  set('vz-bill-solar-sub', exportCredit > 0
    ? 'after solar + ' + fmtRM(exportCredit) + ' export credit'
    : 'estimated per month');
  const keepEl = document.getElementById('vz-keep');
  if (keepEl) keepEl.innerHTML = fmtRM(keep) + '<span style="font-size:13px;font-weight:700;color:rgba(255,255,255,0.85);"> /mo</span>';
  const keepPct = noB > 0 ? Math.min(100, (keep / noB) * 100) : 0;
  set('vz-keep-sub', exportIncome > 0
    ? 'incl. ' + fmtRM(exportIncome) + ' export income / month'
    : (keepPct > 0
        ? '≈ ' + keepPct.toFixed(0) + '% off your bill · ' + fmtRM(s.annualSavingY1) + ' a year'
        : 'every month, from day one'));
  set('vz-chip-payback', s.paybackYears != null ? s.paybackYears.toFixed(1) + ' years' : '> 25 years');
  set('vz-stat-yr1', fmtRM(s.annualSavingY1) + ' / yr');
  set('vz-stat-25yr', fmtRM(s.cumulativeYield));
  set('vz-stat-capex', fmtRM(s.sysCost));
  set('vz-stat-netprofit', fmtRM(s.cumulativeYield - s.sysCost));

  // Savings milestones (same derivation as the audit table / LVA mini-table)
  const vzT = document.getElementById('vz-milestones');
  if (vzT && yd.length > 0) {
    const capexM = s.sysCost || 0;
    vzT.innerHTML = [1, 5, 10, 15, 20, 25].map(yr => {
      const r = yd[yr - 1];
      if (!r) return '';
      const prof = r.cumSaving >= capexM;
      return '<tr>' +
        '<td style="font-size:9px;font-weight:700;color:#1F2020;padding:3px 0;border-bottom:1px solid #F5F6F8;">Yr ' + yr + (prof ? ' <span style="color:#16A34A;font-size:7.5px;">●</span>' : '') + '</td>' +
        '<td style="font-size:9px;color:#1F2020;text-align:right;padding:3px 0;border-bottom:1px solid #F5F6F8;font-variant-numeric:tabular-nums;">' + fmtRM(r.annSaving) + '</td>' +
        '<td style="font-size:9px;font-weight:700;color:' + (prof ? '#16A34A' : '#1F2020') + ';text-align:right;padding:3px 0;border-bottom:1px solid #F5F6F8;font-variant-numeric:tabular-nums;">' + fmtRM(r.cumSaving) + '</td>' +
        '</tr>';
    }).join('');
    const note = document.getElementById('vz-milestones-note');
    if (note) note.textContent = '● green marks the years after your ' + fmtRM(capexM) + ' investment has fully paid for itself';
  }

  // Environmental one-liner in the trust strip
  const envEl = document.getElementById('vz-env');
  if (envEl) {
    const gefV = 0.000740, treeKgV = 21.77;
    const co2V = (s.year1Generation || 0) * gefV;
    envEl.textContent = co2V > 0
      ? co2V.toFixed(1) + ' t CO₂ offset / year ≈ ' + Math.round(co2V * 1000 / treeKgV).toLocaleString('en-MY') + ' trees planted'
      : '';
  }

  const tariffInc = document.getElementById('tariffIncrease')?.value || '5';
  const subEl = document.getElementById('vz-subtitle');
  if (subEl) subEl.textContent = 'Based on your last ' + (bills.length || 12) + ' months of bills · TNB tariff with ' + tariffInc + '% p.a. escalation.';

  // ── Curve (fixed 2× pixels — zone is off-screen with real layout) ──
  const canvas = document.getElementById('vz-payback');
  if (!canvas || typeof Chart === 'undefined' || yd.length === 0) return;
  const box = canvas.parentElement.getBoundingClientRect();
  canvas.width  = Math.max(600, Math.round(box.width)) * 2;
  canvas.height = Math.max(120, Math.round(box.height)) * 2;
  if (canvas._chartInst) { canvas._chartInst.destroy(); canvas._chartInst = null; }

  const capex      = s.sysCost || 0;
  const labels     = yd.map(r => 'Yr ' + r.year);
  const cumSavings = yd.map(r => Math.round(r.cumSaving));
  const breakevenIdx = cumSavings.findIndex(v => v >= capex);
  const pointRadii  = cumSavings.map((_, i) => i === breakevenIdx ? 9 : 0);
  const pointColors = cumSavings.map((_, i) => i === breakevenIdx ? '#F37021' : 'transparent');

  const vzAnnot = {
    id: 'vz-annot',
    afterDraw(chart) {
      if (breakevenIdx < 0) return;
      const ctx2 = chart.ctx;
      const meta = chart.getDatasetMeta(0);
      if (!meta?.data[breakevenIdx]) return;
      const pt = meta.data[breakevenIdx];
      const ca = chart.chartArea;
      ctx2.save();
      ctx2.setLineDash([4, 4]);
      ctx2.strokeStyle = '#F37021'; ctx2.lineWidth = 2; ctx2.globalAlpha = 0.6;
      ctx2.beginPath(); ctx2.moveTo(pt.x, ca.top); ctx2.lineTo(pt.x, ca.bottom); ctx2.stroke();
      ctx2.restore();
      const txt = '✓ Solar paid for itself · ' + labels[breakevenIdx];
      ctx2.save();
      ctx2.font = 'bold 19px Inter, sans-serif';
      const lw = ctx2.measureText(txt).width + 36;
      const lh = 40;
      const lx = Math.min(Math.max(pt.x - lw / 2, ca.left + 6), ca.right - lw - 6);
      const ly = Math.max(pt.y - lh - 18, ca.top + 6);
      ctx2.fillStyle = '#2B313A';
      ctx2.beginPath();
      const r = 7;
      ctx2.moveTo(lx + r, ly); ctx2.lineTo(lx + lw - r, ly); ctx2.quadraticCurveTo(lx + lw, ly, lx + lw, ly + r);
      ctx2.lineTo(lx + lw, ly + lh - r); ctx2.quadraticCurveTo(lx + lw, ly + lh, lx + lw - r, ly + lh);
      ctx2.lineTo(lx + r, ly + lh); ctx2.quadraticCurveTo(lx, ly + lh, lx, ly + lh - r);
      ctx2.lineTo(lx, ly + r); ctx2.quadraticCurveTo(lx, ly, lx + r, ly); ctx2.closePath(); ctx2.fill();
      ctx2.textAlign = 'center'; ctx2.textBaseline = 'middle';
      ctx2.fillStyle = '#F37021';
      ctx2.fillText(txt, lx + lw / 2, ly + lh / 2 + 1);
      ctx2.restore();
    }
  };

  canvas._chartInst = new Chart(canvas, {
    type: 'line',
    plugins: [vzAnnot],
    data: {
      labels,
      datasets: [
        { label: 'Cumulative Savings', data: cumSavings, borderColor: '#F37021',
          backgroundColor: 'rgba(243,112,33,0.08)', fill: true, tension: 0.4,
          pointRadius: pointRadii, pointBackgroundColor: pointColors, pointBorderWidth: 0, borderWidth: 4 },
        { label: 'Your Investment', data: Array(yd.length).fill(Math.round(capex)),
          borderColor: '#5C6470', borderDash: [8, 6], borderWidth: 3, pointRadius: 0, fill: false }
      ]
    },
    options: {
      responsive: false,
      animation: false,
      devicePixelRatio: 1,
      plugins: {
        legend: { display: true, position: 'bottom', labels: { boxWidth: 20, boxHeight: 3, font: { size: 15 }, color: '#8C95A2' } },
        tooltip: { enabled: false }
      },
      scales: {
        x: { grid: { display: false }, ticks: { font: { size: 14 }, maxTicksLimit: 13, color: '#8C95A2' } },
        y: { grid: { color: '#ECEEF1' }, ticks: { font: { size: 14 }, color: '#8C95A2',
             callback: v => 'RM ' + (Math.abs(v) >= 1000 ? (v / 1000).toLocaleString('en-MY') + 'k' : v) } }
      }
    }
  });
}

// ── Verdict Hero — headline payback statement + full-width curve ──────────────
function renderHeroVerdict(s) {
  const panel = document.getElementById('panel-verdict');
  if (!panel || !s) return;
  const yd = window._lastYearData || [];
  if (yd.length === 0) return;
  panel.style.display = 'block';

  const fmtRM = fmtRMWithSymbol;
  const set = (id, txt) => { const el = document.getElementById(id); if (el) el.textContent = txt; };

  const payback = s.paybackYears;
  set('vh-payback', payback != null ? payback.toFixed(1) + ' years' : 'over 25 years');
  set('vh-annual', fmtRM(s.annualSavingY1));
  set('vh-monthly', fmtRM(s.monthlySavingY1));
  set('vh-25yr', fmtRM(s.cumulativeYield));
  set('vh-coverage', (s.coverage * 100).toFixed(1) + '%');
  set('vh-capex', fmtRM(s.sysCost));

  // Savings mechanism: self-consumption vs export credit (salvaged from the LVA chip)
  {
    const sc = s.monthlySelfConsY1 || 0;
    const ex = s.monthlyExportCrY1 || 0;
    const parts = [];
    if (sc > 0) parts.push(fmtRM(sc) + ' self-use');
    if (ex > 0) parts.push(fmtRM(ex) + ' export credit');
    set('vh-mech', parts.join(' + '));
  }

  const canvas = document.getElementById('heroPaybackChart');
  if (!canvas || typeof Chart === 'undefined') return;
  if (canvas._chartInst) { canvas._chartInst.destroy(); canvas._chartInst = null; }

  const capex      = s.sysCost || parseFloat(document.getElementById('systemCost')?.value) || 0;
  const labels     = yd.map(r => 'Yr ' + r.year);
  const cumSavings = yd.map(r => Math.round(r.cumSaving));
  const breakevenIdx = cumSavings.findIndex(v => v >= capex);
  const pointRadii  = cumSavings.map((_, i) => i === breakevenIdx ? 7 : 0);
  const pointColors = cumSavings.map((_, i) => i === breakevenIdx ? '#F37021' : 'transparent');

  const vhAnnot = {
    id: 'vh-annot',
    afterDraw(chart) {
      if (breakevenIdx < 0) return;
      const ctx2 = chart.ctx;
      const meta = chart.getDatasetMeta(0);
      if (!meta?.data[breakevenIdx]) return;
      const pt = meta.data[breakevenIdx];
      const ca = chart.chartArea;
      ctx2.save();
      ctx2.setLineDash([3, 3]);
      ctx2.strokeStyle = '#F37021';
      ctx2.lineWidth = 1.5;
      ctx2.globalAlpha = 0.6;
      ctx2.beginPath(); ctx2.moveTo(pt.x, ca.top); ctx2.lineTo(pt.x, ca.bottom); ctx2.stroke();
      ctx2.restore();
      const txt = '✓ Profitable · ' + labels[breakevenIdx];
      ctx2.save();
      ctx2.font = 'bold 12px Inter, sans-serif';
      const lw = ctx2.measureText(txt).width + 24;
      const lh = 26;
      const lx = Math.min(Math.max(pt.x - lw / 2, ca.left + 4), ca.right - lw - 4);
      const ly = Math.max(pt.y - lh - 14, ca.top + 4);
      ctx2.fillStyle = '#2B313A';
      ctx2.beginPath();
      const r = 5;
      ctx2.moveTo(lx + r, ly); ctx2.lineTo(lx + lw - r, ly); ctx2.quadraticCurveTo(lx + lw, ly, lx + lw, ly + r);
      ctx2.lineTo(lx + lw, ly + lh - r); ctx2.quadraticCurveTo(lx + lw, ly + lh, lx + lw - r, ly + lh);
      ctx2.lineTo(lx + r, ly + lh); ctx2.quadraticCurveTo(lx, ly + lh, lx, ly + lh - r);
      ctx2.lineTo(lx, ly + r); ctx2.quadraticCurveTo(lx, ly, lx + r, ly); ctx2.closePath(); ctx2.fill();
      ctx2.textAlign = 'center'; ctx2.textBaseline = 'middle';
      ctx2.fillStyle = '#F37021';
      ctx2.fillText(txt, lx + lw / 2, ly + lh / 2 + 1);
      ctx2.restore();
    }
  };

  canvas._chartInst = new Chart(canvas, {
    type: 'line',
    plugins: [vhAnnot],
    data: {
      labels,
      datasets: [
        {
          label: 'Cumulative Savings',
          data: cumSavings,
          borderColor: '#F37021',
          backgroundColor: 'rgba(243,112,33,0.08)',
          fill: true, tension: 0.4,
          pointRadius: pointRadii,
          pointBackgroundColor: pointColors,
          pointBorderWidth: 0,
          borderWidth: 2.5,
        },
        {
          label: 'Initial Investment',
          data: Array(yd.length).fill(Math.round(capex)),
          borderColor: '#5C6470',
          borderDash: [6, 4],
          borderWidth: 2.5,
          pointRadius: 0,
          fill: false,
        }
      ]
    },
    options: {
      responsive: true,
      maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: { display: true, position: 'bottom', labels: { boxWidth: 14, boxHeight: 2, font: { size: 10 } } },
        tooltip: {
          callbacks: {
            label: ctx => ctx.dataset.label + ': RM ' + Math.round(ctx.parsed.y).toLocaleString('en-MY')
          }
        }
      },
      scales: {
        x: { grid: { display: false }, ticks: { font: { size: 9.5 }, maxTicksLimit: 13 } },
        y: {
          grid: { color: '#ECEEF1' },
          ticks: {
            font: { size: 9.5 },
            callback: v => 'RM ' + (Math.abs(v) >= 1000 ? (v / 1000).toLocaleString('en-MY') + 'k' : v)
          }
        }
      }
    }
  });
}

function renderYearsTable(rows, totals) {
  const t = document.getElementById("yearsTable");
  const roiYear = totals.paybackYears != null ? Math.ceil(totals.paybackYears) : null;

  // Build NEM column header label with the rate being used
  const nemType = totals.nemType || 'residential';
  const smpRate = totals.smpRate || 0.1881;
  const nemRateLabel = nemType === 'commercial'
    ? `SMP @ ${(smpRate * 100).toFixed(1)} sen/kWh`
    : `Energy Charge rate`;
  const nemTypeLabel = nemType === 'commercial' ? '🏢 Non-Domestic (SMP)' : '🏠 Domestic (Energy Charge)';

  let html = `
    <thead>
      <tr>
        <th>Year</th>
        <th>PV Energy<br>Generation<br>(kWh/year)</th>
        <th>Electricity<br>Tariff<br>Assumption<br>(RM/kWh)</th>
        <th>Self-Consumption<br>Saving (RM)</th>
        <th>ATAP Solar<br>Export Credit (RM)<br><span style="font-size:9px;font-weight:400;opacity:0.7;">Yr 1–10 · ${nemRateLabel}</span></th>
        <th>Total Saving<br>(RM)</th>
        <th>O&amp;M<br>(RM)</th>
        <th>Accumulated<br>Saving (RM)</th>
      </tr>
      <tr>
        <td colspan="8" style="padding:4px 8px;font-size:9.5px;font-family:var(--f-body);color:var(--ink-mute);background:var(--row-alt);text-align:left;border-bottom:1px solid var(--table-border);">
          <span style="font-weight:700;color:${nemType === 'commercial' ? '#c0392b' : '#27ae60'};">${nemTypeLabel}</span>
          ${nemType === 'commercial'
            ? ` — Export credit valued at Average SMP (${(smpRate * 100).toFixed(1)} sen/kWh). <em>Non-domestic consumers do not receive retail-rate credit for exports (Solar ATAP Guidelines §13).</em>`
            : ` — Export credit valued at Energy Charge rate (retail tariff). <em>Domestic consumers receive full tariff-rate credit for exports up to MAQ (Solar ATAP Guidelines §13).</em>`
          }
        </td>
      </tr>
    </thead>
    <tbody>
  `;
  const lastYear = rows.length ? rows[rows.length - 1].year : null;
  rows.forEach(r => {
    const isRoi = roiYear !== null && r.year === roiYear;
    const roiBadge = isRoi ? ' <span style="display:inline-block;font-size:8px;font-weight:700;letter-spacing:0.08em;text-transform:uppercase;background:var(--accent);color:#fff;padding:2px 6px;vertical-align:middle;margin-left:4px;border-radius:0;line-height:1.4;">ROI</span>' : '';
    const isBattery = r.year === 11;
    const batteryBadge = isBattery ? ' <span title="Typical inverter / battery check year" style="display:inline-block;font-size:8px;font-weight:700;letter-spacing:0.08em;text-transform:uppercase;background:#8C95A2;color:#fff;padding:2px 6px;vertical-align:middle;margin-left:4px;border-radius:0;line-height:1.4;">Service yr</span>' : '';
    const nemLabel = r.year === 11 ? ' <span title="ATAP export credit period ended" style="font-size:10px;opacity:0.5;margin-left:2px;">ATAP ended</span>' : '';
    // phase-end: ATAP export credit period closes after year 10
    const rowClasses = [isRoi ? 'roi-row' : '', (!isRoi && isBattery) ? 'battery-row' : '', r.year === 10 ? 'phase-end' : '', r.year === lastYear ? 'final-row' : ''].filter(Boolean).join(' ');
    html += `
      <tr${rowClasses ? ' class="' + rowClasses + '"' : ''}>
        <td class="year-col">${r.year}${r.cumulative >= 0 ? ' <span style="color:#16A34A;font-size:9px;vertical-align:middle;">●</span>' : ''}${roiBadge}${batteryBadge}</td>
        <td>${fmtInt(r.generation)}</td>
        <td>${fmt(r.tariff, 4)}</td>
        ${rmCell(r.selfConsSaving)}
        ${r.nemExportCredit > 0 ? rmCell(r.nemExportCredit) : '<td style="color:var(--ink-faint);text-align:center;font-size:11px;">' + (r.year > 10 ? '—' : '—') + nemLabel + '</td>'}
        ${rmCell(r.totalSaving)}
        ${r.om > 0 ? rmCell(-r.om) : '<td></td>'}
        ${rmCell(r.cumulative, { cls: r.cumulative >= 0 ? 'cum-pos' : '' })}
      </tr>
    `;
  });
  // bottom totals row
  html += `
    </tbody>
    <tfoot>
      <tr>
        <td class="year-col">25-yr total</td>
        <td>${fmtInt(totals.totalGeneration/1000)} MWh</td>
        <td></td>
        ${rmCell(totals.totalEnergySaving - (totals.totalNemExportCredit||0))}
        ${rmCell(totals.totalNemExportCredit||0)}
        ${rmCell(totals.totalNetSaving)}
        ${rmCell(-totals.totalOM)}
        ${rmCell(totals.totalNetSaving)}
      </tr>
    </tfoot>
  `;
  t.innerHTML = html;

  const legend = document.getElementById('yearsTableLegend');
  if (legend) {
    const capexLeg = parseFloat(document.getElementById('systemCost')?.value) || 0;
    const txt = document.getElementById('yearsLegendText');
    if (txt) txt.textContent = 'green figures mark the years after your RM ' + Math.round(capexLeg).toLocaleString('en-MY') + ' investment has fully paid for itself';
    legend.style.display = 'block';
  }
}

function renderRemarks() {
  document.getElementById("rmkIncrease").textContent = document.getElementById("tariffIncrease").value + "%";
  document.getElementById("rmkStep").textContent = document.getElementById("tariffStep").value;
  document.getElementById("rmkTariff").textContent = document.getElementById("tariff").value;
  const rmkDegEl = document.getElementById("rmkDeg");
  if (rmkDegEl) rmkDegEl.textContent = document.getElementById("degradation")?.value || "0.55";

  // Auto-recompute effective rate when bills change (non-TOU categories only)
  const selCat = document.getElementById("tariffCategory") ? document.getElementById("tariffCategory").value : "";
  const tData = selCat ? TNB_TARIFFS[selCat] : null;
  if (tData && !tData.isTou && tData.effective !== null && selCat !== "custom") {
    const ab = getAvgBill();
    if (ab > 0) {
      const solved = solveEffectiveRate(selCat, ab);
      if (solved) {
        document.getElementById("tariff").value = solved.effectiveRate.toFixed(4);
        const detail = document.getElementById("tariffAppliedDetail");
        if (detail) {
          detail.innerHTML = `Effective rate <strong>${(solved.effectiveRate*100).toFixed(2)} sen/kWh</strong> — computed from bill components (energy + AFA + C&N + taxes) at ~${Math.round(solved.estimatedKwh)} kWh/mo.`;
        }
      }
    }
  }
  document.getElementById("rmkSelfCons").textContent = document.getElementById("selfConsumption").value + "%";
}

function updateSubtitle() {
  const name = document.getElementById("customerName").value || "";
  const ref = document.getElementById("projectRef").value || "";
  const today = new Date().toLocaleDateString("en-MY", { year:"numeric", month:"long", day:"numeric" });
  const parts = [];
  if (name) parts.push(name);
  if (ref) parts.push(ref);
  parts.push("Prepared " + today);
  document.getElementById("reportSubtitle").textContent = parts.join("  •  ");
}

// IRR via Newton-Raphson
function computeIRR(cashflows, guess) {
  guess = guess !== undefined ? guess : 0.1;
  const maxIter = 200;
  const tol = 1e-7;
  let r = guess;
  for (let i = 0; i < maxIter; i++) {
    let npv = 0, dnpv = 0;
    for (let t = 0; t < cashflows.length; t++) {
      const denom = Math.pow(1 + r, t);
      npv += cashflows[t] / denom;
      if (t > 0) dnpv -= t * cashflows[t] / Math.pow(1 + r, t + 1);
    }
    if (Math.abs(dnpv) < 1e-12) return null;
    const newR = r - npv / dnpv;
    if (Math.abs(newR - r) < tol) return newR;
    r = newR;
    if (r < -0.999) r = -0.999;
  }
  return null;
}


// ── Export Projected Savings as exact 16:9 (1920×1080) PNG ──
async function exportReportPNG(btn) {
  const node = document.getElementById('panel-report');
  if (!node) return;
  const origText = btn ? btn.innerHTML : '';
  if (btn) { btn.disabled = true; btn.innerHTML = '⏳ Generating…'; }
  try {
    // Capture the report panel at 2× for sharpness
    const srcCanvas = await html2canvas(node, {
      scale: 2,
      backgroundColor: '#ffffff',
      useCORS: true,
      logging: false
    });

    // Stamp onto exact 1920×1080 (16:9) canvas
    const W = 1920, H = 1080;
    const out = document.createElement('canvas');
    out.width  = W;
    out.height = H;
    const ctx = out.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, W, H);

    // Scale content to fit within 1920×1080, letterboxed with white padding
    const scale = Math.min(W / srcCanvas.width, H / srcCanvas.height);
    const dw = Math.round(srcCanvas.width  * scale);
    const dh = Math.round(srcCanvas.height * scale);
    const dx = Math.round((W - dw) / 2);
    const dy = Math.round((H - dh) / 2);
    ctx.drawImage(srcCanvas, dx, dy, dw, dh);

    const customer = (document.getElementById('customerName')?.value || '').replace(/[^a-zA-Z0-9]/g, '_');
    const link = document.createElement('a');
    link.download = (customer ? customer + '_' : '') + 'projected_savings_16x9.png';
    link.href = out.toDataURL('image/png');
    link.click();
  } catch(e) {
    alert('Export failed. Please try again.');
  }
  if (btn) { btn.disabled = false; btn.innerHTML = origText; }
}

// ── Export Full 16:9 Proposal Slide ──────────────────────────────────────
// Builds a self-contained 1920×1080 slide combining all infographic sections
// and the payback curve chart into a single presentation-ready PNG.
async function exportFullSlide(btn) {
  const s   = window._lastSummary;
  const yd  = window._lastYearData;
  if (!s || !yd) { alert('Please calculate first before exporting.'); return; }

  const origText = btn ? btn.innerHTML : '';
  if (btn) { btn.disabled = true; btn.innerHTML = '⏳ Building slide…'; }

  // ── helpers ──
  const fmtRM = fmtRMWithSymbol;
  const getT  = id => { const e = document.getElementById(id); return e ? e.textContent.trim() : '—'; };

  const client   = (document.getElementById('customerName')?.value || 'Client').trim();
  const ref      = (document.getElementById('projectRef')?.value   || '').trim();
  const kwp      = (document.getElementById('systemKwp')?.value    || '');
  const dateStr  = new Date().toLocaleDateString('en-MY', { day:'2-digit', month:'short', year:'numeric' });
  const tariffInc = document.getElementById('tariffIncrease')?.value || '5';
  const capex    = parseFloat(document.getElementById('systemCost')?.value) || 0;

  // Values from infographic DOM (already populated by calculate())
  const noBill     = getT('inf-no-bill');
  const yesBill    = getT('inf-yes-bill');
  const noAnnual   = getT('inf-no-annual');
  const yesAnnual  = getT('inf-yes-annual');
  const no25yr     = getT('inf-no-25yr');
  const yes25yr    = getT('inf-yes-25yr');
  const yesDep     = getT('inf-yes-dep');
  const saveMonthly= getT('inf-save-monthly');
  const save25yr   = getT('inf-save-25yr');
  const payback    = getT('inf-stat-payback');
  const co2        = getT('inf-stat-co2');
  const cov        = getT('inf-stat-cov');
  const yr1Annual  = fmtRM(s.annualSavingY1);
  const totalGross = fmtRM(s.cumulativeYield);
  const paybackRng = s.paybackYears != null ? Math.floor(s.paybackYears) + '–' + Math.ceil(s.paybackYears) : '—';

  // Bar widths
  const noB  = s.monthlySavingY1 > 0 ? s.monthlySavingY1 / Math.max(0.01, s.coverage || 0.33) : 0;
  const yesB = Math.max(0, noB - s.monthlySavingY1);
  const maxB = Math.max(noB, yesB, 1);
  const barNoPct  = (noB  / maxB * 100).toFixed(1);
  const barYesPct = Math.max(0.5, yesB / maxB * 100).toFixed(1);

  // ROI timeline
  const roiPct = s.paybackYears ? ((Math.min(s.paybackYears, 25) - 1) / 24 * 100).toFixed(1) : '50';
  const roiYr  = s.paybackYears ? Math.ceil(s.paybackYears) : '—';

  // ── Build slide DOM ──
  const W = 1920, H = 1080;
  const slide = document.createElement('div');
  slide.style.cssText = `position:fixed;left:-9999px;top:0;width:${W}px;height:${H}px;overflow:hidden;background:#FFFFFF;font-family:'Inter',system-ui,sans-serif;box-sizing:border-box;`;

  // SVG icons for headline KPI boxes
  const ICON_DOLLAR   = `<svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="#F37021" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="10"/><path d="M12 6v12M9 9.5c0-1.1.9-2 2-2h2a2 2 0 010 4h-2a2 2 0 000 4h2a2 2 0 002-2"/></svg>`;
  const ICON_CALENDAR = `<svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="#5C6470" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>`;
  const ICON_HAND     = `<svg width="28" height="28" viewBox="0 0 24 24" fill="none" stroke="#5C6470" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 2a4 4 0 014 4v4l2 1a3 3 0 010 6H6a3 3 0 010-6l2-1V6a4 4 0 014-4z"/></svg>`;
  // KPI tile icons
  const ICON_KPI_CAL  = `<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#8C95A2" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="3" y="4" width="18" height="18" rx="2"/><line x1="16" y1="2" x2="16" y2="6"/><line x1="8" y1="2" x2="8" y2="6"/><line x1="3" y1="10" x2="21" y2="10"/></svg>`;
  const ICON_KPI_PCT  = `<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#8C95A2" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="9" cy="9" r="3"/><circle cx="15" cy="15" r="3"/><line x1="6" y1="18" x2="18" y2="6"/></svg>`;
  const ICON_KPI_CO2  = `<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#8C95A2" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M18 10h-1.26A8 8 0 109 20h9a5 5 0 000-10z"/></svg>`;
  const ICON_KPI_SUN  = `<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#8C95A2" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><circle cx="12" cy="12" r="5"/><line x1="12" y1="1" x2="12" y2="3"/><line x1="12" y1="21" x2="12" y2="23"/><line x1="4.22" y1="4.22" x2="5.64" y2="5.64"/><line x1="18.36" y1="18.36" x2="19.78" y2="19.78"/><line x1="1" y1="12" x2="3" y2="12"/><line x1="21" y1="12" x2="23" y2="12"/><line x1="4.22" y1="19.78" x2="5.64" y2="18.36"/><line x1="18.36" y1="5.64" x2="19.78" y2="4.22"/></svg>`;

  slide.innerHTML = `
  <div style="width:${W}px;height:${H}px;background:#fff;font-family:'Inter',system-ui,sans-serif;display:flex;flex-direction:column;overflow:hidden;">

    <!-- Orange top accent bar -->
    <div style="height:5px;background:#F37021;flex-shrink:0;"></div>

    <!-- ── HEADER ── -->
    <div style="padding:20px 48px 12px;display:flex;align-items:flex-start;justify-content:space-between;flex-shrink:0;">
      <div>
        <div style="font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:52px;font-weight:800;color:#1F2020;line-height:1.05;letter-spacing:-0.03em;margin-bottom:6px;">
          Lifetime <em style="font-style:italic;color:#F37021;">Value</em> Analysis.
        </div>
        <div style="font-size:13px;color:#8C95A2;line-height:1.55;">
          Savings projections based on prevailing TNB tariff with ${tariffInc}% p.a. escalation.<br>
          Actual performance subject to site conditions and market dynamics.
        </div>
      </div>
      <div style="text-align:right;padding-top:8px;">
        <div style="font-size:14px;font-weight:700;color:#1F2020;">${client}${ref ? ' — ' + ref : ''}</div>
        <div style="font-size:12px;color:#8C95A2;margin-top:3px;">${kwp} kWp · ${dateStr}</div>
      </div>
    </div>

    <!-- ── 4 HEADLINE KPI BOXES ── -->
    <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:10px;padding:0 48px;flex-shrink:0;">

      <!-- Box 1: Total 25yr gross savings -->
      <div style="border:1px solid #ECEEF1;border-bottom:3px solid #F37021;padding:16px 20px;display:flex;align-items:flex-start;gap:14px;">
        <div style="width:44px;height:44px;border-radius:50%;background:#FFF0E6;display:flex;align-items:center;justify-content:center;flex-shrink:0;">${ICON_DOLLAR}</div>
        <div>
          <div style="font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:28px;font-weight:800;color:#F37021;line-height:1;letter-spacing:-0.025em;margin-bottom:5px;">${totalGross}</div>
          <div style="font-size:9px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:#8C95A2;margin-bottom:4px;">Total 25-Yr Gross Savings</div>
          <div style="font-size:11px;color:#8C95A2;line-height:1.4;">Cumulative offset of grid expense over the system's modelled lifetime.</div>
        </div>
      </div>

      <!-- Box 2: Payback -->
      <div style="border:1px solid #ECEEF1;border-bottom:3px solid #ECEEF1;padding:16px 20px;display:flex;align-items:flex-start;gap:14px;">
        <div style="width:44px;height:44px;border-radius:50%;background:#F6F7F8;display:flex;align-items:center;justify-content:center;flex-shrink:0;">${ICON_CALENDAR}</div>
        <div>
          <div style="font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:28px;font-weight:800;color:#1F2020;line-height:1;letter-spacing:-0.025em;margin-bottom:5px;">${paybackRng} Yrs</div>
          <div style="font-size:9px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:#8C95A2;margin-bottom:4px;">Estimated Payback</div>
          <div style="font-size:11px;color:#8C95A2;line-height:1.4;">CAPEX recovered under base-case tariff escalation.</div>
        </div>
      </div>

      <!-- Box 3: Solar Coverage -->
      <div style="border:1px solid #ECEEF1;border-bottom:3px solid #16A34A;padding:16px 20px;display:flex;align-items:flex-start;gap:14px;">
        <div style="width:44px;height:44px;border-radius:50%;background:#F0FDF4;display:flex;align-items:center;justify-content:center;flex-shrink:0;">${ICON_KPI_SUN}</div>
        <div>
          <div style="font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:28px;font-weight:800;color:#16A34A;line-height:1;letter-spacing:-0.025em;margin-bottom:5px;">${cov}</div>
          <div style="font-size:9px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:#8C95A2;margin-bottom:4px;">Annual Solar Coverage</div>
          <div style="font-size:11px;color:#8C95A2;line-height:1.4;">Portion of your electricity consumption powered by solar.</div>
        </div>
      </div>

      <!-- Box 4: Year 1 savings -->
      <div style="border:1px solid #ECEEF1;border-bottom:3px solid #ECEEF1;padding:16px 20px;display:flex;align-items:flex-start;gap:14px;">
        <div style="width:44px;height:44px;border-radius:50%;background:#F6F7F8;display:flex;align-items:center;justify-content:center;flex-shrink:0;">${ICON_HAND}</div>
        <div>
          <div style="font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:28px;font-weight:800;color:#1F2020;line-height:1;letter-spacing:-0.025em;margin-bottom:5px;">${yr1Annual}</div>
          <div style="font-size:9px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:#8C95A2;margin-bottom:4px;">Year 1 Annual Savings</div>
          <div style="font-size:11px;color:#8C95A2;line-height:1.4;">First-year operational cash flow — grows annually with tariff.</div>
        </div>
      </div>
    </div>

    <!-- ── MAIN 2-COLUMN BODY ── -->
    <div style="display:grid;grid-template-columns:820px 1fr;gap:10px;padding:10px 48px 0;flex:1;min-height:0;overflow:hidden;">

      <!-- ═══ LEFT COLUMN ═══ -->
      <div style="display:flex;flex-direction:column;gap:8px;overflow:hidden;">

        <!-- Solar vs Without Solar -->
        <div style="border:1px solid #ECEEF1;overflow:hidden;flex-shrink:0;">
          <div style="font-size:10px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:#8C95A2;padding:9px 14px;background:#fff;border-bottom:1px solid #ECEEF1;">Solar vs Without Solar — Comparison</div>
          <div style="display:grid;grid-template-columns:1fr 1fr;">
            <!-- Without solar -->
            <div style="background:#F6F7F8;padding:16px 18px;border-right:1px solid #ECEEF1;">
              <div style="font-size:9px;font-weight:700;letter-spacing:0.14em;text-transform:uppercase;color:#8C95A2;margin-bottom:8px;display:flex;align-items:center;gap:5px;">⚡ Without solar</div>
              <div style="font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:36px;font-weight:800;color:#1F2020;line-height:1;letter-spacing:-0.025em;margin-bottom:3px;">${noBill}</div>
              <div style="font-size:11px;color:#8C95A2;margin-bottom:12px;">Average monthly utility bill</div>
              <div style="border-top:1px solid #ECEEF1;padding-top:8px;display:flex;flex-direction:column;gap:5px;">
                <div style="display:flex;justify-content:space-between;font-size:11px;color:#8C95A2;"><span>Annual cost</span><strong style="color:#1F2020;">${noAnnual}</strong></div>
                <div style="display:flex;justify-content:space-between;font-size:11px;color:#8C95A2;"><span>25-year total</span><strong style="color:#1F2020;">${no25yr}</strong></div>
                <div style="display:flex;justify-content:space-between;font-size:11px;color:#8C95A2;"><span>Grid dependency</span><strong style="color:#1F2020;">100%</strong></div>
              </div>
            </div>
            <!-- With solar -->
            <div style="background:#F37021;padding:16px 18px;">
              <div style="font-size:9px;font-weight:700;letter-spacing:0.14em;text-transform:uppercase;color:rgba(255,255,255,0.7);margin-bottom:8px;display:flex;align-items:center;gap:5px;">☀ With solar</div>
              <div style="font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:36px;font-weight:800;color:#fff;line-height:1;letter-spacing:-0.025em;margin-bottom:3px;">${yesBill}</div>
              <div style="font-size:11px;color:rgba(255,255,255,0.75);margin-bottom:12px;">Estimated monthly utility bill</div>
              <div style="border-top:1px solid rgba(255,255,255,0.25);padding-top:8px;display:flex;flex-direction:column;gap:5px;">
                <div style="display:flex;justify-content:space-between;font-size:11px;color:rgba(255,255,255,0.7);"><span>Annual cost</span><strong style="color:#fff;">${yesAnnual}</strong></div>
                <div style="display:flex;justify-content:space-between;font-size:11px;color:rgba(255,255,255,0.7);"><span>25-year total</span><strong style="color:#fff;">${yes25yr}</strong></div>
                <div style="display:flex;justify-content:space-between;font-size:11px;color:rgba(255,255,255,0.7);"><span>Grid dependency</span><strong style="color:#fff;">${yesDep}</strong></div>
              </div>
            </div>
          </div>
        </div>

        <!-- Monthly bill bars -->
        <div style="background:#F6F7F8;border:1px solid #ECEEF1;padding:11px 14px;flex-shrink:0;">
          <div style="font-size:9px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:#8C95A2;margin-bottom:9px;">Monthly Bill Comparison</div>
          <div style="display:flex;flex-direction:column;gap:7px;">
            <div style="display:flex;align-items:center;gap:10px;">
              <span style="width:80px;font-size:11px;color:#8C95A2;flex-shrink:0;">Without solar</span>
              <div style="flex:1;background:#ECEEF1;height:24px;overflow:hidden;"><div style="width:${barNoPct}%;height:100%;background:#888780;display:flex;align-items:center;padding:0 10px;font-size:10px;font-weight:700;color:#fff;white-space:nowrap;">${noBill}</div></div>
            </div>
            <div style="display:flex;align-items:center;gap:10px;">
              <span style="width:80px;font-size:11px;color:#8C95A2;flex-shrink:0;">With solar</span>
              <div style="flex:1;background:#ECEEF1;height:24px;overflow:hidden;"><div style="width:${barYesPct}%;height:100%;background:#F37021;display:flex;align-items:center;padding:0 10px;font-size:10px;font-weight:700;color:#fff;white-space:nowrap;">${yesBill}</div></div>
            </div>
          </div>
        </div>

        <!-- 25-yr payback timeline -->
        <div style="background:#F6F7F8;border:1px solid #ECEEF1;padding:11px 14px;flex-shrink:0;">
          <div style="font-size:9px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:#8C95A2;margin-bottom:11px;">25-Year Savings Progress — Payback Timeline</div>
          <div style="position:relative;height:10px;background:#ECEEF1;margin-bottom:6px;overflow:visible;">
            <div style="position:absolute;left:0;top:0;bottom:0;width:100%;background:linear-gradient(90deg,#F37021,#16A34A);"></div>
            <div style="position:absolute;top:-6px;left:${roiPct}%;transform:translateX(-50%);width:2px;height:22px;background:#F37021;"></div>
          </div>
          <div style="position:relative;height:20px;">
            <div style="position:absolute;left:0;font-size:10px;color:#8C95A2;">Yr 1</div>
            <div style="position:absolute;left:${roiPct}%;transform:translateX(-50%);font-size:10px;color:#F37021;font-weight:700;">Yr ${roiYr} ROI</div>
            <div style="position:absolute;right:0;font-size:10px;color:#8C95A2;">Yr 25</div>
          </div>
          <div style="display:flex;gap:16px;margin-top:4px;">
            <div style="display:flex;align-items:center;gap:5px;font-size:10px;color:#8C95A2;"><span style="width:8px;height:8px;border-radius:2px;background:#F37021;display:inline-block;"></span>Payback year (ROI)</div>
            <div style="display:flex;align-items:center;gap:5px;font-size:10px;color:#8C95A2;"><span style="width:8px;height:8px;border-radius:2px;background:#16A34A;display:inline-block;"></span>Year 25</div>
          </div>
        </div>

      </div><!-- end LEFT col -->

      <!-- ═══ RIGHT COLUMN ═══ -->
      <div style="display:flex;flex-direction:column;gap:8px;overflow:hidden;">

        <!-- Monthly + 25yr saving banner -->
        <div style="display:grid;grid-template-columns:1fr 48px 1fr;border:1px solid #ECEEF1;overflow:hidden;flex-shrink:0;">
          <div style="padding:16px 20px;background:#F6F7F8;">
            <div style="font-size:9px;font-weight:700;letter-spacing:0.14em;text-transform:uppercase;color:#8C95A2;margin-bottom:6px;">Monthly Saving</div>
            <div style="font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:34px;font-weight:800;color:#F37021;line-height:1;letter-spacing:-0.025em;">${saveMonthly}</div>
          </div>
          <div style="background:#fff;display:flex;align-items:center;justify-content:center;border-left:1px solid #ECEEF1;border-right:1px solid #ECEEF1;">
            <div style="width:32px;height:32px;border-radius:50%;background:#1F2020;display:flex;align-items:center;justify-content:center;color:#fff;font-size:18px;font-weight:700;">→</div>
          </div>
          <div style="padding:16px 20px;background:#F6F7F8;text-align:right;">
            <div style="font-size:9px;font-weight:700;letter-spacing:0.14em;text-transform:uppercase;color:#8C95A2;margin-bottom:6px;">25-Year Savings</div>
            <div style="font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:34px;font-weight:800;color:#16A34A;line-height:1;letter-spacing:-0.025em;">${save25yr}</div>
          </div>
        </div>

        <!-- 4 KPI tiles with icons -->
        <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:1px;background:#ECEEF1;border:1px solid #ECEEF1;flex-shrink:0;">
          ${[
            { icon:ICON_KPI_CAL, lbl:'Payback Period',         val:payback, sub:'years to ROI',    col:'#F37021' },
            { icon:ICON_KPI_SUN, lbl:'Annual Solar Coverage',  val:cov,     sub:'of usage',        col:'#16A34A' },
            { icon:ICON_KPI_CO2, lbl:'CO₂ Offset / Year',      val:co2,     sub:'tonnes avoided',  col:'#0F766E' },
            { icon:ICON_KPI_SUN, lbl:'Year 1 Annual Savings',  val:yr1Annual, sub:'grows with tariff', col:'#2E6DAD' },
          ].map(k => `
            <div style="background:#fff;padding:14px 16px;">
              <div style="display:flex;align-items:center;gap:8px;margin-bottom:8px;">
                ${k.icon}
                <div style="font-size:9px;font-weight:700;letter-spacing:0.10em;text-transform:uppercase;color:#8C95A2;line-height:1.3;">${k.lbl}</div>
              </div>
              <div style="font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:26px;font-weight:800;color:${k.col};line-height:1;letter-spacing:-0.02em;margin-bottom:3px;">${k.val}</div>
              <div style="font-size:10px;color:#C4CAD2;">${k.sub}</div>
            </div>`).join('')}
        </div>

        <!-- Payback curve chart — fills remaining height -->
        <div style="flex:1;background:#fff;border:1px solid #ECEEF1;padding:12px 16px 10px;min-height:0;display:flex;flex-direction:column;">
          <div style="font-size:9px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:#8C95A2;margin-bottom:8px;">Cumulative Savings vs. Initial Investment — Payback Curve</div>
          <div style="flex:1;position:relative;min-height:0;">
            <canvas id="slide-chart-payback" style="display:block;"></canvas>
          </div>
        </div>

      </div><!-- end RIGHT col -->
    </div><!-- end main body -->

    <!-- ── FOOTER ── -->
    <div style="display:flex;align-items:center;justify-content:space-between;padding:7px 48px;border-top:1px solid #ECEEF1;flex-shrink:0;">
      <div style="font-size:10px;color:#C4CAD2;">Solar generation modelled over 25 years with annual panel degradation and tariff escalation.</div>
      <div style="display:flex;align-items:center;gap:8px;">
        <span style="display:flex;align-items:center;gap:5px;font-family:'Plus Jakarta Sans','Inter',sans-serif;font-size:11px;font-weight:800;letter-spacing:0.10em;text-transform:uppercase;color:#1F2020;">
          <span style="width:8px;height:8px;border-radius:50%;background:#F37021;display:inline-block;"></span>${client}
        </span>
        <span style="font-size:11px;color:#8C95A2;">(${dateStr})</span>
      </div>
    </div>

  </div>
  `;

  document.body.appendChild(slide);

  // ── Render payback chart into slide canvas ──
  try {
    const slideCtx = slide.querySelector('#slide-chart-payback')?.getContext('2d');
    if (slideCtx && yd.length) {
      const labels    = yd.map(r => 'Yr ' + r.year);
      const cumSavings = yd.map(r => r.cumSaving);
      const breakevenIdx = cumSavings.findIndex(v => v >= capex);
      const pointRadii  = cumSavings.map((_, i) => i === breakevenIdx ? 7 : 2);
      const pointColors = cumSavings.map((_, i) => i === breakevenIdx ? '#F37021' : 'transparent');

      new Chart(slideCtx, {
        type: 'line',
        data: {
          labels,
          datasets: [
            { label: 'Cumulative Savings', data: cumSavings.map(v => +v.toFixed(0)),
              borderColor:'#F37021', backgroundColor:'rgba(243,112,33,0.07)', fill:true,
              tension:0.4, pointRadius:pointRadii, pointBackgroundColor:pointColors,
              pointBorderColor:'#F37021', pointBorderWidth:2, borderWidth:2 },
            { label: 'Initial Investment', data: Array(yd.length).fill(+capex.toFixed(0)),
              borderColor:'#1F2020', borderWidth:1.5, borderDash:[6,4], pointRadius:0, fill:false }
          ]
        },
        options: {
          responsive:true, maintainAspectRatio:false, animation:false,
          plugins: {
            legend: { display:true, labels:{ font:{ size:11 }, boxWidth:12 } },
            tooltip: { callbacks:{ label: c => c.dataset.label + ': RM ' + c.parsed.y.toLocaleString() } }
          },
          scales: {
            x: { grid:{ color:'#ECEEF1' }, ticks:{ maxTicksLimit:10, font:{ size:10 } } },
            y: { grid:{ color:'#ECEEF1' }, ticks:{ callback: v => 'RM'+(v>=1000000?(v/1000000).toFixed(1)+'M':(v/1000).toFixed(0)+'K'), font:{ size:10 } } }
          }
        }
      });
    }
  } catch(e) { /* chart optional */ }

  // Wait for chart to render
  await new Promise(r => setTimeout(r, 600));

  try {
    const canvas = await html2canvas(slide, {
      scale: 2,
      width: W, height: H,
      backgroundColor: '#ffffff',
      useCORS: true,
      logging: false
    });
    const customer = (document.getElementById('customerName')?.value || '').replace(/[^a-zA-Z0-9]/g, '_');
    const link = document.createElement('a');
    link.download = (customer ? customer + '_' : '') + 'savings_slide_16x9.png';
    link.href = canvas.toDataURL('image/png');
    link.click();
  } catch(e) {
    alert('Export failed: ' + e.message);
  }

  document.body.removeChild(slide);
  if (btn) { btn.disabled = false; btn.innerHTML = origText; }
}
function syncDiscBase() {
  const base = document.getElementById('disc-base');
  const cost = parseFloat(document.getElementById('systemCost')?.value) || 0;
  if (base && !base.value && cost > 0) { base.value = cost; calcDiscount(); }
}

function toggleFormulaLegend() {
  const body = document.getElementById('formula-legend-body');
  const chev = document.getElementById('formula-legend-chev');
  if (!body) return;
  const open = body.style.display !== 'none';
  body.style.display = open ? 'none' : 'block';
  if (chev) chev.style.transform = open ? '' : 'rotate(180deg)';
}

function togglePriceRef() {
  const body = document.getElementById('price-ref-body');
  const chev = document.getElementById('price-ref-chev');
  const open = body.style.display === 'none';
  body.style.display = open ? 'block' : 'none';
  chev.style.transform = open ? 'rotate(180deg)' : 'rotate(0deg)';
}

function toggleDiscount() {
  const body = document.getElementById('disc-body');
  const chev = document.getElementById('disc-chev');
  const open = body.style.display === 'none';
  body.style.display = open ? 'block' : 'none';
  chev.style.transform = open ? 'rotate(180deg)' : 'rotate(0deg)';
}

// ── Discount Calculator ──
function calcDiscount() {
  const base = parseFloat(document.getElementById('disc-base')?.value) || 0;
  const pct  = parseFloat(document.getElementById('disc-pct')?.value)  || 0;
  if (!base) return;
  const amt   = base * pct / 100;
  const final = base - amt;
  const amtEl = document.getElementById('disc-amt');
  if (amtEl && document.activeElement !== amtEl) amtEl.value = amt > 0 ? Math.round(amt) : '';
  renderDiscountResult(base, amt, final);
}

function calcDiscountFromAmt() {
  const base = parseFloat(document.getElementById('disc-base')?.value) || 0;
  const amt  = parseFloat(document.getElementById('disc-amt')?.value)  || 0;
  if (!base) return;
  const pct   = (amt / base) * 100;
  const final = base - amt;
  const pctEl = document.getElementById('disc-pct');
  if (pctEl && document.activeElement !== pctEl) pctEl.value = pct > 0 ? pct.toFixed(2) : '';
  renderDiscountResult(base, amt, final);
}

function renderDiscountResult(base, amt, final) {
  const res = document.getElementById('disc-result');
  if (res) res.style.display = 'grid';
  const fmtRM = fmtRMWithSymbol;
  const el = id => document.getElementById(id);
  if (el('disc-r-original')) el('disc-r-original').textContent = fmtRM(base);
  if (el('disc-r-saving'))   el('disc-r-saving').textContent   = amt > 0 ? '− ' + fmtRM(amt) : '—';
  if (el('disc-r-final'))    el('disc-r-final').textContent    = fmtRM(final);
}

function applyDiscountToModel() {
  const finalEl = document.getElementById('disc-r-final');
  if (!finalEl || finalEl.textContent === '—') return;
  const val = finalEl.textContent.replace(/[^0-9]/g,'');
  if (!val) return;
  const costEl = document.getElementById('systemCost');
  if (costEl) {
    costEl.value = val;
    costEl.dispatchEvent(new Event('input'));
    suggestSystemCost();
    calculate();
  }
}

// ── Internal price reference: highlight active tier + show RM/kWp ──
const PRICE_TIERS = [
  { min: 25,  max: 72,   rate: 3000 },
  { min: 72,  max: 180,  rate: 2800 },
  { min: 180, max: 425,  rate: 2600 },
  { min: 425, max: 1000, rate: 2400 },
];
function suggestSystemCost() {
  const kwp  = parseFloat(document.getElementById('systemKwp')?.value) || 0;
  const cost = parseFloat(document.getElementById('systemCost')?.value) || 0;
  const hint = document.getElementById('costPerKwpHint');

  // Highlight matching tier card
  PRICE_TIERS.forEach((t, i) => {
    const el = document.getElementById('pref-' + i);
    if (!el) return;
    const active = kwp >= t.min && kwp < t.max;
    el.style.borderColor = active ? 'var(--accent)' : 'var(--dark-border)';
    el.style.background  = active ? 'rgba(243,112,33,0.10)' : 'var(--dark-card-deep)';
  });

  // Show RM/kWp breakdown in the system cost hint
  if (hint && kwp > 0 && cost > 0) {
    const perKwp = cost / kwp;
    hint.textContent = 'RM ' + Math.round(perKwp).toLocaleString() + ' / kWp';
  } else if (hint) {
    hint.textContent = '';
  }
}

// Sync auto panel count when wattage changes (only if no manual override entered)
function syncPanelCount() {
  const override = document.getElementById('numPanelsOverride');
  if (override && !override.value) {
    // no override — just recalculate projection so hint stays accurate
    calculate();
  }
}


// ── Building type → self-consumption auto-estimate ──
const BUILDING_PRESETS = {
  factory:          { sc: 85, psh: 3.90, label: 'Factory / Warehouse (day shift)',    hint: '~85% — industrial loads align well with solar peak hours (8am–5pm). Source: SEDA Malaysia NEM guidelines; IRENA Solar & Storage for Industry (2020).' },
  factory_2shift:   { sc: 75, psh: 3.90, label: 'Factory (double shift)',             hint: '~75% — night shift reduces daytime self-consumption proportion. Source: IRENA Industrial Solar (2020).' },
  office:           { sc: 80, psh: 3.90, label: 'Office Building',                   hint: '~80% — HVAC, lighting and equipment peak during business hours. Source: SEDA NEM case studies; IEA Energy Efficiency in Buildings (2022).' },
  retail:           { sc: 90, psh: 3.90, label: 'Retail / Shopping Mall',            hint: '~90% — high continuous load (air-conditioning, lighting, escalators) closely matches solar generation window. Source: CETREE/UTM Malaysia retail energy benchmarks.' },
  hotel:            { sc: 82, psh: 3.90, label: 'Hotel / Hospitality',               hint: '~82% — daytime housekeeping, kitchen, and HVAC loads are high. Source: MGBC Green Hotel Guide (2021); JKR Malaysia building efficiency data.' },
  hospital:         { sc: 95, psh: 3.90, label: 'Hospital / Clinic (24hr)',          hint: '~95% — near-continuous critical load virtually guarantees all generated solar is consumed. Source: WHO Health Facility Energy guidelines; SEDA pilot data.' },
  residential:      { sc: 60, psh: 3.90, label: 'Residential (occupied daytime)',    hint: '~60% — moderate daytime occupancy (WFH, homemaker). Source: SEDA NEM residential data; MyRENews residential solar analysis (2023).' },
  residential_low:  { sc: 35, psh: 3.90, label: 'Residential (low daytime occ.)',   hint: '~35% — occupants away during peak solar hours; most generation exported. Source: SEDA NEM export statistics; SolarQuotes AU residential benchmark (adjusted for MY).' },
  coldroom:         { sc: 98, psh: 3.90, label: 'Cold Storage / Cold Room',          hint: '~98% — compressor load runs continuously; virtually all solar absorbed immediately. Source: IIR (Intl Institute of Refrigeration) energy intensity data.' },
  school:           { sc: 70, psh: 3.90, label: 'School (daytime classes)',          hint: '~70% — classroom fans/AC, labs and offices load through school hours (7am–3pm), overlapping solar well; annual figure trimmed by weekends and long school holidays. Occupancy-profile estimate.' },
  school_asrama:    { sc: 82, psh: 3.90, label: 'School with Boarding (Asrama)',      hint: '~82% — boarding adds evening/night residential load (dorms, kitchen, water heating) on top of daytime classes, giving a more continuous profile than a day school. Occupancy-profile estimate.' },
  apartment:        { sc: 85, psh: 3.90, label: 'Residential Apartment / Condo (common area)', hint: '~85% — system serves the common-area meter (lifts, water pumps, corridor & car-park lighting) which runs near-continuously; typical JMB/MC non-domestic profile. Occupancy-profile estimate.' },
  mosque:           { sc: 55, psh: 3.90, label: 'Mosque / Surau',                    hint: '~55% — AC/fan load peaks at the five daily prayers and the Friday midday congregation (strong solar overlap) but baseload between prayers and at night is low, so a share of midday generation exports. Occupancy-profile estimate.' },
  church:           { sc: 50, psh: 3.90, label: 'Church',                            hint: '~50% — load concentrated on Sunday services and some weekday activities; low weekday baseload means much midday generation exports on quiet days. Occupancy-profile estimate.' },
  temple:           { sc: 55, psh: 3.90, label: 'Temple',                            hint: '~55% — daily prayers and modest continuous load (lamps, fans, kitchen) with intermittent event peaks; moderate daytime self-use. Occupancy-profile estimate.' },
  custom:           { sc: null, psh: null, label: 'Custom', hint: 'Enter your own self-consumption estimate.' },
};

function applyBuildingPreset() {
  const key = document.getElementById('buildingType')?.value;
  const preset = BUILDING_PRESETS[key];
  if (!preset || key === 'custom') {
    document.getElementById('selfConsHint').textContent = '% of generation utilised on-site';
    document.getElementById('buildingTypeHint').textContent = 'Select a building type to auto-fill estimates.';
    return;
  }
  document.getElementById('selfConsumption').value = preset.sc;
  document.getElementById('buildingTypeHint').innerHTML =
    `<strong style="color:var(--ink-mute);">Source & basis:</strong> ${preset.hint}`;
  document.getElementById('selfConsHint').textContent =
    `Auto-set to ${preset.sc}% for ${preset.label}`;

  // Auto-set NEM consumer type based on building preset
  const residentialTypes = ['residential', 'residential_low'];
  setNemType(residentialTypes.includes(key) ? 'residential' : 'commercial');

  calculate();
}

// ── NEM Consumer Type toggle ─────────────────────────────────────────
// Solar ATAP Guidelines §13:
//   Domestic   → export credit at Energy Charge (retail tariff rate)
//   Non-Domestic → export credit at Average SMP (~15–20 sen/kWh, well below retail)
// ── State PSH selector ───────────────────────────────────────────────
// Annual average PSH by state (Global Solar Atlas + SEDA irradiation maps)
// Note: seasonal peaks (Apr–Jun) are 15–30% higher but annual averages used
// for accurate 25-year yield projection.

function applyStatePSH() {
  const sel = document.getElementById('stateSelector');
  if (!sel || !sel.value) return;
  const opt = sel.options[sel.selectedIndex];
  const psh = parseFloat(opt.getAttribute('data-psh'));
  const stateName = opt.text.split(' (')[0];

  if (psh) {
    document.getElementById('psh').value = psh;
    document.getElementById('psh-hint').innerHTML =
      `<strong>\${psh} PSH/day</strong> — annual average for \${stateName}. Source: Global Solar Atlas / SEDA irradiation map.`;
  }

  calculate();
}const NEM_HINTS = {
  residential: '<strong>Residential / Domestic:</strong> Export credit valued at <strong>Energy Charge rate</strong> (same as retail tariff). Per Solar ATAP Guidelines §13 — domestic consumers receive full tariff value per kWh exported.',
  commercial:  '<strong>Non-Domestic / Commercial:</strong> Export credit valued at <strong>Average SMP</strong> (System Marginal Price). Per Solar ATAP Guidelines §13 — commercial/industrial consumers receive only the wholesale market rate for exports, which is significantly lower than retail tariff. Typical SMP: 15–20 sen/kWh vs retail ~27–43 sen/kWh.'
};

// Hidden input to track state (avoids DOM query coupling)
(function injectNemTypeInput() {
  if (document.getElementById('nemType')) return;
  const inp = document.createElement('input');
  inp.type = 'hidden';
  inp.id   = 'nemType';
  inp.value = 'residential';
  document.body.appendChild(inp);
})();

function setNemType(type) {
  // Update hidden input
  const inp = document.getElementById('nemType');
  if (inp) inp.value = type;

  // Update button styles
  const btnRes = document.getElementById('nem-btn-residential');
  const btnCom = document.getElementById('nem-btn-commercial');
  if (btnRes && btnCom) {
    if (type === 'residential') {
      btnRes.style.background = '#F37021'; btnRes.style.color = '#fff';
      btnCom.style.background = '#f4f4f2'; btnCom.style.color = '#888';
    } else {
      btnCom.style.background = '#F37021'; btnCom.style.color = '#fff';
      btnRes.style.background = '#f4f4f2'; btnRes.style.color = '#888';
    }
  }

  // Show/hide SMP input
  const smpField = document.getElementById('smp-field');
  if (smpField) smpField.style.display = type === 'commercial' ? '' : 'none';

  // Update hint text
  const hint = document.getElementById('nem-type-hint');
  if (hint) hint.innerHTML = NEM_HINTS[type] || '';

  calculate();
}


// ── Scale proposalA4 to always fit the preview container ──
function scaleProposalCard() {
  const card = document.getElementById('proposalA4');
  const preview = card?.closest('.proposal-preview');
  if (!card || !preview) return;
  const availW = preview.clientWidth - 32;
  const scale = Math.min(1, availW / 760);
  card.style.transform = `scale(${scale})`;
  card.style.transformOrigin = 'top center';
  card.style.marginBottom = scale < 1 ? `${Math.round(card.offsetHeight * (scale - 1))}px` : '0';
}

document.addEventListener('DOMContentLoaded', () => {
  scaleProposalCard();
  const preview = document.querySelector('.proposal-preview');
  if (preview && window.ResizeObserver) {
    let rafId;
    new ResizeObserver(() => {
      cancelAnimationFrame(rafId);
      rafId = requestAnimationFrame(scaleProposalCard);
    }).observe(preview);
  } else {
    window.addEventListener('resize', scaleProposalCard);
  }
});

// ─── Quick Savings Estimate (sales-facing ballpark from bill only) ───────────
var _qcMode = 'residential';
function qcSetMode(m){
  _qcMode = (m==='commercial') ? 'commercial' : 'residential';
  var res=document.getElementById('qc-mode-res'), com=document.getElementById('qc-mode-com');
  function on(b){ b.style.background='var(--accent)'; b.style.borderColor='var(--accent)'; b.style.color='#fff'; }
  function off(b){ b.style.background='var(--white)'; b.style.borderColor='var(--card-border)'; b.style.color='var(--ink-mute)'; }
  if(res&&com){ if(_qcMode==='residential'){on(res);off(com);} else {on(com);off(res);} }
  qcalc();
}
function qcComRate(kwp){
  // Internal commercial tier pricing (PRICE_TIERS); below the 25 kWp floor use the top tier rate
  if (typeof PRICE_TIERS !== 'undefined') {
    for (var i=0;i<PRICE_TIERS.length;i++){ var t=PRICE_TIERS[i]; if (kwp>=t.min && kwp<t.max) return t.rate; }
    if (kwp < PRICE_TIERS[0].min) return PRICE_TIERS[0].rate;
    return PRICE_TIERS[PRICE_TIERS.length-1].rate;
  }
  return 2800;
}
function qcalc() {
  const bill = parseFloat(document.getElementById('qc-bill').value) || 0;
  const out = document.getElementById('qc-out');
  if (bill <= 0) { out.style.display = 'none'; return; }
  // Conservative rule-of-thumb assumptions (full tool refines per project)
  const isCom = _qcMode === 'commercial';
  const T     = isCom ? 0.55 : 0.44;  // effective all-in rate (energy + C&N + taxes): ND-LV vs domestic
  const PSH   = 3.90;                 // national avg peak sun hours
  const RATIO = isCom ? 0.75 : 0.85;  // bill offset: commercial exports earn only SMP, so more conservative
  const kwhMonth = bill / T;
  const kwpRaw   = kwhMonth / (PSH * 30);
  const kwp      = Math.round(kwpRaw * 10) / 10; // Round system size to nearest 0.1 kWp for consistent pricing
  const RATE     = isCom ? qcComRate(kwp) : 3650; // RM/kWp: internal commercial tiers vs residential all-in
  const save     = bill * RATIO;
  const cost     = kwp * RATE;
  const payback  = save > 0 ? cost / (save * 12) : 0;
  document.getElementById('qc-save').textContent = 'RM ' + Math.round(save).toLocaleString('en-MY');
  document.getElementById('qc-detail').innerHTML =
    '&#8776; <strong>' + kwp.toFixed(1) + ' kWp</strong> system  &middot;  est. <strong>RM ' + Math.round(cost).toLocaleString('en-MY') + '</strong>' +
    '  &middot;  payback ~<strong>' + payback.toFixed(1) + ' yrs</strong>  &middot;  offsets up to ~' + Math.round(RATIO*100) + '% of your bill' + (isCom ? '  &middot;  <em>commercial tier rate RM ' + RATE.toLocaleString('en-MY') + '/kWp</em>' : '');
  out.style.display = 'block';
  window._qcVals = { bill: Math.round(bill), kwp: +kwp.toFixed(2), cost: Math.round(cost), mode: _qcMode };
}
function qcPrefill() {
  let v = window._qcVals; if (!v) { qcalc(); v = window._qcVals; } if (!v) return;
  for (let i = 0; i < 12; i++) { const b = document.getElementById('bill_'+i); if (b) b.value = v.bill; }
  const k = document.getElementById('systemKwp'); if (k) k.value = v.kwp;
  const c = document.getElementById('systemCost'); if (c) c.value = v.cost;
  const nt = document.getElementById('nemType'); if (nt) nt.value = (_qcMode==='commercial') ? 'commercial' : 'residential';
  if (typeof updateAverages === 'function') updateAverages();
  if (typeof suggestSystemCost === 'function') suggestSystemCost();
  if (typeof calculate === 'function') calculate();
}

// ── Collapsible panels ──
function togglePanel(id) {
  const panel = document.getElementById(id);
  if (!panel) return;
  panel.classList.toggle('collapsed');
}

function loadSample() {
  // Sample bills — average ~RM 32,619 (matches screenshot example bill size)
  const sample = [27255.10, 27613.05, 32237.15, 33500, 34200, 35100, 35800, 34900, 33200, 32800, 31500, 33420.10];
  sample.forEach((v, i) => { document.getElementById("bill_"+i).value = v; });
  document.getElementById("systemKwp").value = 97.96;
  document.getElementById("systemKwac").value = 80;
  document.getElementById("systemCost").value = 266100;
  document.getElementById("tariff").value = 0.365;
  document.getElementById("psh").value = 3.90;
  document.getElementById("degradation").value = 0.55;
  document.getElementById("tariffIncrease").value = 5;
  document.getElementById("tariffStep").value = 3;
  document.getElementById("afaRate").value = 0.0380;
  document.getElementById("selfConsumption").value = 80;
  document.getElementById("panelWattage").value = 720;
  document.getElementById("omPerPanel").value = 50;
  document.getElementById("omIncrease").value = 5;
  document.getElementById("omFreeYears").value = 1;
  updateAverages();
  calculate();
}

function fptClearParams() {
  if (!confirm('Clear System & Financial Parameters?\n\nSystem size, cost, tariff and state will be emptied; modelling assumptions (PSH, degradation, tariff increase/step) reset to defaults. Your electricity bills and the AFA rate are NOT affected.')) return;
  const setV = (id, v) => { const e = document.getElementById(id); if (e) e.value = v; };
  // Project-specific inputs → empty (agent fills per project)
  ['systemKwp','systemKwac','systemCost','tariff','fptBatteryKwh','fptBatteryQty','fptPhase'].forEach(id => setV(id, ''));
  const st = document.getElementById('stateSelector'); if (st) st.value = '';
  // Modelling assumptions → sensible national defaults (never empty — needed for calc)
  setV('psh','3.90'); setV('degradation','0.55'); setV('tariffIncrease','5'); setV('tariffStep','3');
  // AFA rate is a maintained tariff parameter, not per-project → left untouched
  if (typeof suggestSystemCost === 'function') suggestSystemCost(); // refresh RM/kWp hint
  const kwp = document.getElementById('systemKwp'); if (kwp) kwp.focus();
}

function clearBills() {
  for (let i = 0; i < 12; i++) {
    const el = document.getElementById("bill_"+i);
    if (el) { el.value = ""; delete el.dataset.kwh; delete el.dataset.kwhFor; }
  }
  updateAverages();
}

function fillAllBillsFromJan() {
  const janVal = parseFloat(document.getElementById("bill_0").value);
  if (isNaN(janVal) || janVal <= 0) {
    alert("Please enter a valid bill amount in January first.");
    return;
  }
  
  // Fill all other months with the January value
  for (let i = 1; i < 12; i++) {
    const input = document.getElementById("bill_" + i);
    if (input) {
      input.value = janVal;
    }
  }
  
  // Trigger updates
  updateAverages();
  if (typeof calculate === 'function') calculate();
}

// ─── TNB RP4 Tariff Data (effective 1 July 2025) ──────────────────────────
// Energy charges are the per-kWh figures used for solar savings calculations.
// Capacity + Network charges are listed for reference; they appear in bills
// but are fixed infrastructure costs NOT offset by solar generation.
// Source: TNB / Energy Commission (ST), Regulatory Period 4 2025-2027.
const TNB_TARIFFS = {
  "dom-gen": {
    label: "Domestic — General Tariff",
    voltage: "LV",
    isTou: false,
    energy: 0.2703,       // ≤1,500 kWh/mo (27.03 sen) — representative rate
    energyHigh: 0.3703,   // >1,500 kWh/mo (37.03 sen)
    capacity: 0.0455,     // 4.55 sen/kWh
    network: 0.1285,      // 12.85 sen/kWh
    retail: 10,           // RM10/mo (waived ≤600 kWh)
    effective: 0.2703,    // set to lower tier as default
    note: "Two-tier energy rate: 27.03 sen/kWh (≤1,500 kWh/mo) or 37.03 sen/kWh (>1,500 kWh/mo). Retail charge of RM10/mo waived for ≤600 kWh. Energy Efficiency Incentive applies for ≤1,000 kWh.",
    badge: "badge-lv",
    badgeText: "Low Voltage",
    rateDisplay: [
      { label: "Energy (≤1,500 kWh)", value: "27.03", unit: "sen/kWh" },
      { label: "Energy (>1,500 kWh)", value: "37.03", unit: "sen/kWh" },
      { label: "Capacity + Network", value: "17.40", unit: "sen/kWh" },
      { label: "Retail Charge", value: "RM 10", unit: "/month", highlight: true },
    ]
  },
  "dom-tou": {
    label: "Domestic — Time-of-Use (ToU)",
    voltage: "LV",
    isTou: true,
    energy: 0.2443,       // off-peak rate, ≤1,500 kWh — most representative for solar savings (daytime = mostly off-peak)
    energyPeak: 0.2852,   // peak (2 PM–10 PM weekdays), ≤1,500 kWh
    energyOffpeak: 0.2443,
    energyPeakHigh: 0.3852,
    energyOffpeakHigh: 0.3443,
    capacity: 0.0455,
    network: 0.1285,
    retail: 10,
    effective: 0.2643,    // blended estimate (approx 55% off-peak for commercial load)
    note: "ToU: Peak 2 PM–10 PM weekdays (28.52/38.52 sen/kWh). Off-Peak: 10 PM–2 PM weekdays + all day Sat/Sun (24.43/34.43 sen/kWh). Solar generation is primarily off-peak — blended effective tariff used.",
    badge: "badge-tou",
    badgeText: "ToU · Low Voltage",
    rateDisplay: [
      { label: "Peak (≤1,500 kWh)", value: "28.52", unit: "sen/kWh" },
      { label: "Off-Peak (≤1,500 kWh)", value: "24.43", unit: "sen/kWh", highlight: true },
      { label: "Peak (>1,500 kWh)", value: "38.52", unit: "sen/kWh" },
      { label: "Off-Peak (>1,500 kWh)", value: "34.43", unit: "sen/kWh" },
    ]
  },
  "nd-lv-gen": {
    label: "Non-Domestic LV — General (Tariff B/D)",
    voltage: "LV",
    isTou: false,
    energy: 0.2703,       // 27.03 sen/kWh flat
    capacity: 0.0883,     // 8.83 sen/kWh
    network: 0.1482,      // 14.82 sen/kWh
    retail: 10,
    effective: 0.2703,
    note: "Replaces old Tariff B (commercial) and Tariff D (industrial). Energy rate is a flat 27.03 sen/kWh. Capacity + Network charges (RM 0.2365/kWh combined) now apply at LV — a new addition under RP4.",
    badge: "badge-lv",
    badgeText: "Low Voltage",
    rateDisplay: [
      { label: "Energy Charge", value: "27.03", unit: "sen/kWh", highlight: true },
      { label: "Capacity Charge", value: "8.83", unit: "sen/kWh" },
      { label: "Network Charge", value: "14.82", unit: "sen/kWh" },
      { label: "C+N Combined", value: "23.65", unit: "sen/kWh" },
    ]
  },
  "nd-lv-disc": {
    label: "Non-Domestic LV — Discount (Bukan Domestik Am Voltan Rendah Diskaun)",
    voltage: "LV",
    isTou: false,
    energy: 0.2703,       // 27.03 sen/kWh — same base energy rate as standard LV general
    capacity: 0.0883,     // 8.83 sen/kWh
    network: 0.1482,      // 14.82 sen/kWh
    retail: 20,           // RM20/month retail (Caj Peruncitan) — confirmed from live LPC2 bill
    rebate: 0.10,         // "Diskaun" = flat 10% rebate on the pre-tax usage subtotal
    effective: 0.4561,    // (0.2703+0.0883+0.1482) × 0.90 ≈ 45.61 sen/kWh before AFA/tax
    note: "The <em>Diskaun</em> category applies a flat <strong>10% rebate</strong> on the pre-tax usage subtotal (Energy + AFA + Capacity + Network + Retail). Base component rates match the standard LV General tariff; Retail Charge is RM20/month. Eligibility is category-based (e.g. schools, religious &amp; welfare institutions), not consumption-based. Confirmed against a live TNB LPC2 bill. Verify eligibility at the official TNB tariff page.",
    badge: "badge-lv",
    badgeText: "Low Voltage · 10% Rebate",
    rateDisplay: [
      { label: "Energy Charge", value: "27.03", unit: "sen/kWh" },
      { label: "Capacity Charge", value: "8.83", unit: "sen/kWh" },
      { label: "Network Charge", value: "14.82", unit: "sen/kWh" },
      { label: "Diskaun Rebate", value: "10", unit: "% off subtotal", highlight: true },
    ]
  },
  "nd-lv-tou": {
    label: "Non-Domestic LV — Time-of-Use (ToU)",
    voltage: "LV",
    isTou: true,
    energy: 0.2443,       // off-peak representative
    energyPeak: 0.2852,
    energyOffpeak: 0.2443,
    effective: 0.2643,
    note: "ToU available for LV customers with smart meters from 1 July 2025. Peak: 2 PM–10 PM Mon–Fri. Off-peak includes all weekends and public holidays. Blended effective rate applied to tariff field.",
    badge: "badge-tou",
    badgeText: "ToU · Low Voltage",
    rateDisplay: [
      { label: "Peak", value: "28.52", unit: "sen/kWh" },
      { label: "Off-Peak", value: "24.43", unit: "sen/kWh", highlight: true },
      { label: "Capacity Charge", value: "8.83", unit: "sen/kWh" },
      { label: "Network Charge", value: "14.82", unit: "sen/kWh" },
    ]
  },
  "nd-mv-gen": {
    label: "Non-Domestic MV — General (Tariff C1/E1)",
    voltage: "MV",
    isTou: false,
    energy: 0.2983,       // 29.83 sen/kWh
    capacityKw: 29.43,    // RM/kW
    networkKw: 59.84,     // RM/kW
    totalMdKw: 89.27,
    retail: 0,
    effective: 0.2983,
    note: "Energy charge 29.83 sen/kWh. Maximum Demand replaced by Capacity (RM29.43/kW) + Network (RM59.84/kW) = RM89.27/kW total — a 195% increase vs old MD charge. Significant for peak-demand businesses.",
    badge: "badge-mv",
    badgeText: "Medium Voltage",
    rateDisplay: [
      { label: "Energy Charge", value: "29.83", unit: "sen/kWh", highlight: true },
      { label: "Capacity Charge", value: "29.43", unit: "RM/kW" },
      { label: "Network Charge", value: "59.84", unit: "RM/kW" },
      { label: "Total Cap+Net", value: "89.27", unit: "RM/kW" },
    ]
  },
  "nd-mv-tou": {
    label: "Non-Domestic MV — Time-of-Use (Tariff C2/E2)",
    voltage: "MV",
    isTou: true,
    energy: 0.2723,       // off-peak (lower) as primary representative
    energyPeak: 0.3132,
    energyOffpeak: 0.2723,
    capacityKw: 30.19,
    networkKw: 66.87,
    totalMdKw: 97.06,
    retail: 0,
    effective: 0.2928,    // blended estimate
    note: "Peak energy 31.32 sen/kWh, Off-Peak 27.23 sen/kWh. Off-Peak MD not charged — strong incentive to shift load. Total C+N: RM97.06/kW for peak demand only. ToU is highly recommended for MV users with flexible operations.",
    badge: "badge-tou",
    badgeText: "ToU · Medium Voltage",
    rateDisplay: [
      { label: "Energy Peak", value: "31.32", unit: "sen/kWh" },
      { label: "Energy Off-Peak", value: "27.23", unit: "sen/kWh", highlight: true },
      { label: "Capacity Charge", value: "30.19", unit: "RM/kW" },
      { label: "Network Charge", value: "66.87", unit: "RM/kW" },
    ]
  },
  "nd-hv-gen": {
    label: "Non-Domestic HV — General (Tariff C3)",
    voltage: "HV",
    isTou: false,
    energy: 0.4303,       // 43.03 sen/kWh — significant increase from 34.5 sen
    capacityKw: 16.68,
    networkKw: 14.53,
    totalMdKw: 31.21,
    retail: 0,
    effective: 0.4303,
    note: "Energy charge increased from 34.5 to 43.03 sen/kWh (+24.7%) under RP4. MD now split into Capacity (RM16.68/kW) + Network (RM14.53/kW) = RM31.21/kW (+6.9%). HV users face significant energy cost uplift.",
    badge: "badge-hv",
    badgeText: "High Voltage",
    rateDisplay: [
      { label: "Energy Charge", value: "43.03", unit: "sen/kWh", highlight: true },
      { label: "Capacity Charge", value: "16.68", unit: "RM/kW" },
      { label: "Network Charge", value: "14.53", unit: "RM/kW" },
      { label: "Total Cap+Net", value: "31.21", unit: "RM/kW" },
    ]
  },
  "nd-hv-tou": {
    label: "Non-Domestic HV — Time-of-Use (Tariff C4/E3)",
    voltage: "HV",
    isTou: true,
    energy: 0.4043,       // off-peak (lower)
    energyPeak: 0.4452,
    energyOffpeak: 0.4043,
    capacityKw: 21.76,
    networkKw: 23.06,
    totalMdKw: 44.82,
    retail: 0,
    effective: 0.4248,    // blended estimate
    note: "Peak energy 44.52 sen/kWh, Off-Peak 40.43 sen/kWh. Off-Peak MD not charged. Massive increase from old Off-Peak of 20.7 sen/kWh — HV ToU off-peak rate nearly doubled under RP4. Solar offsets peak consumption directly.",
    badge: "badge-tou",
    badgeText: "ToU · High Voltage",
    rateDisplay: [
      { label: "Energy Peak", value: "44.52", unit: "sen/kWh" },
      { label: "Energy Off-Peak", value: "40.43", unit: "sen/kWh", highlight: true },
      { label: "Capacity Charge", value: "21.76", unit: "RM/kW" },
      { label: "Network Charge", value: "23.06", unit: "RM/kW" },
    ]
  },
  "agri-lv-gen": {
    label: "Specific Agriculture LV — General",
    voltage: "LV",
    isTou: false,
    energy: 0.2703,
    capacity: 0.0883,
    network: 0.1482,
    retail: 10,
    effective: 0.2703,
    note: "Agriculture Low Voltage General Tariff (replaces old Tariff H). Energy rate aligned with Non-Domestic LV General at 27.03 sen/kWh.",
    badge: "badge-lv",
    badgeText: "Agriculture · LV",
    rateDisplay: [
      { label: "Energy Charge", value: "27.03", unit: "sen/kWh", highlight: true },
      { label: "Capacity+Network", value: "23.65", unit: "sen/kWh" },
    ]
  },
  "agri-lv-tou": {
    label: "Specific Agriculture LV — Time-of-Use",
    voltage: "LV",
    isTou: true,
    energy: 0.2443,
    energyPeak: 0.2852,
    energyOffpeak: 0.2443,
    effective: 0.2643,
    note: "Agriculture LV ToU. Same peak/off-peak structure as Non-Domestic LV ToU. Suitable for irrigation and processing operations that can shift load.",
    badge: "badge-tou",
    badgeText: "Agriculture · LV ToU",
    rateDisplay: [
      { label: "Energy Peak", value: "28.52", unit: "sen/kWh" },
      { label: "Energy Off-Peak", value: "24.43", unit: "sen/kWh", highlight: true },
    ]
  },
  "agri-mv-gen": {
    label: "Specific Agriculture MV — General",
    voltage: "MV",
    isTou: false,
    energy: 0.2983,
    effective: 0.2983,
    note: "Agriculture Medium Voltage General (replaces old Tariff H1). Energy at 29.83 sen/kWh. Capacity + Network charges apply per kW of demand.",
    badge: "badge-mv",
    badgeText: "Agriculture · MV",
    rateDisplay: [
      { label: "Energy Charge", value: "29.83", unit: "sen/kWh", highlight: true },
      { label: "Total Cap+Net", value: "89.27", unit: "RM/kW" },
    ]
  },
  "agri-mv-tou": {
    label: "Specific Agriculture MV — Time-of-Use",
    voltage: "MV",
    isTou: true,
    energy: 0.2723,
    energyPeak: 0.3132,
    energyOffpeak: 0.2723,
    effective: 0.2928,
    note: "Agriculture MV ToU (replaces old Tariff H2). Off-Peak MD not charged — major saving for farms with flexible pumping/processing schedules.",
    badge: "badge-tou",
    badgeText: "Agriculture · MV ToU",
    rateDisplay: [
      { label: "Energy Peak", value: "31.32", unit: "sen/kWh" },
      { label: "Energy Off-Peak", value: "27.23", unit: "sen/kWh", highlight: true },
      { label: "Total Cap+Net", value: "97.06", unit: "RM/kW" },
    ]
  },
  "custom": {
    label: "Custom / Manual Entry",
    voltage: null,
    isTou: false,
    effective: null,
    note: "No tariff auto-applied. Enter the effective RM/kWh tariff manually in the System & Financial Parameters section below.",
    badge: null,
    badgeText: null,
    rateDisplay: []
  }
};

// ═══════════════════════════════════════════════════════════════════════
// EFFECTIVE RATE CALCULATOR
// Formula: Total Monthly Bill (RM) ÷ Monthly Consumption (kWh)
// Derived from TNB RP4 tariff structure + Excel model TNB_VS_SOLAR_BILL_LV_r01
// Validated: Domestic 760 kWh → eff. rate 0.3698 RM/kWh (matches Excel)
// ═══════════════════════════════════════════════════════════════════════
// ── Shared RP4 policy constants (single source; per-kWh rates live in TNB_TARIFFS) ──
const RP4_ST = 0.08;              // Service Tax
const RP4_KWTBB = 0.016;          // KWTBB renewable-energy levy
const RP4_DOM_TIER_KWH = 1500;    // domestic energy tier break
const RP4_DOM_FREE_KWH = 600;     // retail waived / ST-exempt at or below
const RP4_EE_KWH = 1000;          // Energy Efficiency Incentive threshold
const RP4_EE_RATE = -0.04;        // EE Incentive (RM/kWh)

// ── AFA staleness guard: warn when the calendar has moved past the AFA's as-of month ──
const AFA_AS_OF = '2026-08';      // year-month the afaRate value corresponds to (update alongside the rate)
function checkAfaStale(){
  const el = document.getElementById('afa-stale-warn');
  if(!el) return;
  const parts = AFA_AS_OF.split('-'); const y=+parts[0], m=+parts[1];
  const now = new Date();
  const monthsBehind = (now.getFullYear()-y)*12 + (now.getMonth()+1 - m);
  if(monthsBehind >= 1){
    const asOf = new Date(y, m-1, 1).toLocaleDateString('en-MY',{month:'long',year:'numeric'});
    const cur  = now.toLocaleDateString('en-MY',{month:'long',year:'numeric'});
    el.innerHTML = '⚠ AFA is set for <strong>'+asOf+'</strong> — '+monthsBehind+' month'+(monthsBehind>1?'s':'')+' behind (now '+cur+'). Verify the latest gazetted AFA before finalising a proposal.';
    el.style.display = '';
  } else { el.style.display = 'none'; }
}

// ── AFA history (RP4, gazetted by ST) — sen/kWh; − = rebate, + = surcharge ──
// To update each month: add the new entry here, and update afaRate + AFA_AS_OF above.
const AFA_HISTORY = [
  {ym:'2025-07', v: 0.00}, {ym:'2025-08', v:-1.45}, {ym:'2025-09', v:-1.10},
  {ym:'2025-10', v:-6.50}, {ym:'2025-11', v:-8.91}, {ym:'2025-12', v:-6.42},
  {ym:'2026-01', v:-4.99}, {ym:'2026-02', v:-2.77}, {ym:'2026-03', v:-2.15},
  {ym:'2026-04', v:-0.47}, {ym:'2026-05', v: 1.38}, {ym:'2026-06', v: 2.59},
  {ym:'2026-07', v: 3.59}, {ym:'2026-08', v: 3.80}
];
function renderAfaHistory(){
  const host = document.getElementById('afa-history'); if(!host) return;
  const MON = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const byYm = {}; AFA_HISTORY.forEach(r => byYm[r.ym] = r.v);
  const years = [...new Set(AFA_HISTORY.map(r => r.ym.slice(0,4)))].sort();
  const cur = (typeof AFA_AS_OF !== 'undefined') ? AFA_AS_OF : '';
  let html = '<div class="afa-hc afa-hh"></div>';
  MON.forEach(m => html += '<div class="afa-hc afa-hh">' + m + '</div>');
  years.forEach(y => {
    html += '<div class="afa-hc afa-hy">' + y + '</div>';
    for (let i = 1; i <= 12; i++){
      const ym = y + '-' + String(i).padStart(2,'0');
      const v = byYm[ym];
      if (v === undefined){ html += '<div class="afa-hc afa-hc-empty">·</div>'; continue; }
      const sign = v > 0 ? '+' : (v < 0 ? '−' : '');
      const tone = v > 0 ? 'pos' : (v < 0 ? 'neg' : 'zero');
      const isCur = ym === cur;
      const label = sign + Math.abs(v).toFixed(2);
      html += '<div class="afa-hc ' + tone + (isCur ? ' cur' : '') + '" style="cursor:pointer;"'
            + ' title="' + ym + ' · ' + sign + Math.abs(v).toFixed(2) + ' sen/kWh — click to load into the AFA field"'
            + ' onclick="afaApplyHistory(' + v + ')">' + label + '</div>';
    }
  });
  host.innerHTML = html;
  // Collapsed one-line summary (current month) + apply saved collapse state
  const curSpan = document.getElementById('afa-hist-current');
  if (curSpan){
    const c = AFA_HISTORY.find(r => r.ym === cur) || AFA_HISTORY[AFA_HISTORY.length-1];
    if (c){
      const s = c.v > 0 ? '+' : (c.v < 0 ? '−' : '');
      const d = new Date(+c.ym.slice(0,4), +c.ym.slice(5,7)-1, 1).toLocaleDateString('en-MY',{month:'short',year:'numeric'});
      curSpan.textContent = '·  ' + d + '  ' + s + Math.abs(c.v).toFixed(2) + ' sen';
    }
  }
  afaToggleHistory('__apply');
}
// Clicking a month loads its value into the AFA input (RM/kWh) and recalculates
function afaApplyHistory(senPerKwh){
  const inp = document.getElementById('afaRate'); if(!inp) return;
  inp.value = (senPerKwh / 100).toFixed(4);
  if (typeof calculate === 'function') calculate();
}
// Minimise / expand the AFA history calendar (default: open; remembers choice)
function afaToggleHistory(mode){
  const host = document.getElementById('afa-history');
  const btn  = document.getElementById('afa-hist-toggle');
  const legend = document.getElementById('afa-hist-legend');
  const curSpan = document.getElementById('afa-hist-current');
  if (!host || !btn) return;
  let collapsed;
  if (mode === '__apply'){
    collapsed = localStorage.getItem('lumi_afa_hist_collapsed') === '1';   // default open
  } else {
    collapsed = host.style.display !== 'none';                              // toggle from current
    try { localStorage.setItem('lumi_afa_hist_collapsed', collapsed ? '1' : '0'); } catch(e){}
  }
  host.style.display    = collapsed ? 'none' : '';
  btn.classList.toggle('collapsed', collapsed);
  btn.setAttribute('aria-expanded', collapsed ? 'false' : 'true');
  if (legend)  legend.style.display  = collapsed ? 'none' : '';
  if (curSpan) curSpan.style.display = collapsed ? '' : 'none';
}
document.addEventListener('DOMContentLoaded', function(){ checkAfaStale(); renderAfaHistory(); });

function calcEffectiveRate(tariffKey, monthlyKwh) {
  const X = parseFloat(monthlyKwh);
  if (!X || X <= 0) return null;

  const afaInput = document.getElementById('afaRate');
  const AFA   = afaInput ? (parseFloat(afaInput.value) || 0.0380) : 0.0380; // AFA — manual input (Aug 2026: +3.80 sen/kWh)
  const ST    = RP4_ST;
  const KWTBB = RP4_KWTBB;
  const t     = TNB_TARIFFS[tariffKey];   // single source of truth for per-kWh rates
  if (!t) return null;

  let bill = 0;

  if (tariffKey === 'dom-gen') {
    // ─── Domestic General — two-tier energy ─────────────────────────────
    // Validated against Excel: 760 kWh → RM 281.05 → 0.3698 RM/kWh ✓
    const energy = Math.min(X, RP4_DOM_TIER_KWH) * t.energy + Math.max(0, X - RP4_DOM_TIER_KWH) * t.energyHigh;
    const afa      = X * AFA;
    const capacity = X * t.capacity;
    const network  = X * t.network;
    const retail   = X > RP4_DOM_FREE_KWH ? t.retail : 0;
    const insentif = X <= RP4_EE_KWH ? X * RP4_EE_RATE : 0; // Energy Efficiency Incentive ≤1,000 kWh

    const preTax = energy + afa + capacity + network + retail + insentif;

    // ST: only on charges for consumption ABOVE 600 kWh (domestic exemption)
    const kwh_st  = Math.max(0, X - RP4_DOM_FREE_KWH);
    const rate_st = (X <= RP4_DOM_TIER_KWH ? t.energy : t.energyHigh) + AFA + t.capacity + t.network;
    const base_st = kwh_st * rate_st + retail + (X <= RP4_EE_KWH ? kwh_st * RP4_EE_RATE : 0);
    const st_amt  = Math.max(0, base_st) * ST;

    // KWTBB: 1.6% on regulated charges (energy+AFA+C+N+retail), excl. incentives
    const kwtbb_amt = (energy + afa + capacity + network + retail) * KWTBB;

    bill = preTax + st_amt + kwtbb_amt;

  } else if (tariffKey === 'nd-lv-gen' || tariffKey === 'agri-lv-gen') {
    // ─── Non-Domestic / Agriculture LV General ──────────────────────────
    // All C&N charges are per-kWh at LV → all offset by solar
    // No domestic exemptions: ST applies to full amount
    const energy   = X * t.energy;
    const afa      = X * AFA;
    const capacity = X * t.capacity;
    const network  = X * t.network;
    const retail   = t.retail;

    const preTax    = energy + afa + capacity + network + retail;
    const st_amt    = preTax * ST;
    const kwtbb_amt = preTax * KWTBB;

    bill = preTax + st_amt + kwtbb_amt;

  } else if (tariffKey === 'nd-lv-disc') {
    // ─── Non-Domestic LV Discount (Bukan Domestik Am Voltan Rendah Diskaun) ──
    // Same LV components, then a flat 10% rebate on the pre-tax subtotal.
    const energy   = X * t.energy;
    const afa      = X * AFA;
    const capacity = X * t.capacity;
    const network  = X * t.network;
    const retail   = t.retail;
    const subtotal = energy + afa + capacity + network + retail;
    const rebate   = subtotal * (t.rebate || 0);   // "Diskaun" = 10% off subtotal
    const preTax   = subtotal - rebate;

    const st_amt    = preTax * ST;
    const kwtbb_amt = preTax * KWTBB;

    bill = preTax + st_amt + kwtbb_amt;

  } else if (tariffKey === 'nd-mv-gen' || tariffKey === 'agri-mv-gen') {
    // ─── Non-Domestic / Agriculture MV General ──────────────────────────
    // Capacity & Network are RM/kW demand charges — NOT offset by solar
    // Effective rate for solar savings = energy-only effective rate
    const energy    = X * t.energy;
    const afa       = X * AFA;
    const preTax    = energy + afa;
    const st_amt    = preTax * ST;
    const kwtbb_amt = preTax * KWTBB;

    bill = preTax + st_amt + kwtbb_amt;

  } else if (tariffKey === 'nd-hv-gen') {
    // ─── Non-Domestic HV General ────────────────────────────────────────
    // Same reasoning as MV: demand charges excluded
    const energy    = X * t.energy;
    const afa       = X * AFA;
    const preTax    = energy + afa;
    const st_amt    = preTax * ST;
    const kwtbb_amt = preTax * KWTBB;

    bill = preTax + st_amt + kwtbb_amt;

  } else if (tariffKey === 'sesb-dm' || tariffKey === 'sesb-cm1' || tariffKey === 'sesb-id1') {
    // ─── SESB Tiered LV — simple tiered energy + 6% Service Tax ────────────
    // No AFA, no separate Capacity/Network per-kWh charges unlike TNB RP4
    const t = TNB_TARIFFS[tariffKey];
    if (!t || !t.tiers) return null;

    // Compute tiered energy charge
    let energyCost = 0;
    let remaining = X;
    let prevLimit = 0;
    for (const tier of t.tiers) {
      const block = Math.min(remaining, tier.upTo - prevLimit);
      if (block <= 0) break;
      energyCost += block * tier.rate;
      remaining -= block;
      prevLimit = tier.upTo;
      if (remaining <= 0) break;
    }

    const grossBill = Math.max(energyCost, t.minMonthly || 0);
    // 6% Service Tax — SESB applies ST when bill exceeds approximately RM50
    const st_amt = grossBill > 50 ? grossBill * (t.serviceTax || 0.06) : 0;
    bill = grossBill + st_amt;

  } else if (tariffKey === 'sesb-cm2' || tariffKey === 'sesb-id2') {
    // ─── SESB MV General — energy-only effective rate (demand excluded) ─────
    const t = TNB_TARIFFS[tariffKey];
    if (!t) return null;
    const energyCost = X * (t.energy || 0.345);
    const grossBill  = Math.max(energyCost, t.minMonthly || 0);
    const st_amt     = grossBill * (t.serviceTax || 0.06);
    bill = grossBill + st_amt;

  } else {
    return null; // TOU or custom/unknown — caller handles
  }

  return bill > 0 ? bill / X : null;
}

// Iterative solver: given avg monthly bill (RM), estimate monthly kWh and
// converge on the correct effective rate (they depend on each other)
function solveEffectiveRate(tariffKey, avgBill) {
  const t = TNB_TARIFFS[tariffKey];
  if (!t || !avgBill || avgBill <= 0) return null;

  // Seed: for SESB tiered use middle tier; for others use energy rate
  const seedRate = t.tiers ? t.tiers[1].rate : (t.energy || 0.2703);
  let kwhEst = avgBill / seedRate;

  // Converge in ≤5 iterations (typically 2–3 are enough)
  for (let i = 0; i < 5; i++) {
    const eff = calcEffectiveRate(tariffKey, kwhEst);
    if (!eff || eff <= 0) break;
    const newKwh = avgBill / eff;
    if (Math.abs(newKwh - kwhEst) < 0.01) break; // converged
    kwhEst = newKwh;
  }

  const finalEff = calcEffectiveRate(tariffKey, kwhEst);
  return finalEff ? { effectiveRate: finalEff, estimatedKwh: kwhEst } : null;
}

function applyTariffCategory() {
  const sel = document.getElementById("tariffCategory").value;
  const card = document.getElementById("tariffInfoCard");
  const appliedMsg = document.getElementById("tariffAppliedMsg");
  const appliedDetail = document.getElementById("tariffAppliedDetail");

  if (!sel || sel === "custom") {
    card.classList.remove("visible");
    card.innerHTML = "";
    appliedMsg.style.display = "none";
    if (sel === "custom") {
      card.innerHTML = `
        <div class="tariff-card-header">
          <p class="tariff-card-title">Manual Entry Mode</p>
        </div>
        <div class="tariff-note">No tariff auto-applied. Set your effective RM/kWh in <strong>System &amp; Financial Parameters</strong> below.</div>
      `;
      card.classList.add("visible");
    }
    return;
  }

  const t = TNB_TARIFFS[sel];
  if (!t) return;

  // Build rate cells HTML
  const rateCells = t.rateDisplay.map(r => `
    <div class="tariff-rate-cell${r.highlight ? ' highlight' : ''}">
      <div class="rate-label">${r.label}</div>
      <div class="rate-value">${r.value}<span class="rate-unit">${r.unit}</span></div>
    </div>
  `).join("");

  const badgeHtml = t.badge ? `<span class="tariff-badge ${t.badge}">${t.badgeText}</span>` : "";
  const touBadge = t.isTou ? `<span class="tariff-badge badge-tou" style="margin-left:6px;">Time-of-Use</span>` : "";

  card.innerHTML = `
    <div class="tariff-card-header">
      <p class="tariff-card-title">${t.label}</p>
      <div style="display:flex;gap:6px;flex-wrap:wrap;align-items:center;flex-shrink:0;">${badgeHtml}${touBadge}</div>
    </div>
    ${t.rateDisplay.length ? `<div class="tariff-rates-grid">${rateCells}</div>` : ""}
    <div class="tariff-note">
      ${sel.startsWith('sesb-') 
        ? `<strong style="color:var(--ink);font-style:normal;">SESB RP2 (Feb 2026 – 2027)</strong>` 
        : `<strong style="color:var(--data-text-soft);font-style:normal;">RP4 (July 2025 – Dec 2027)</strong>`} 
      &nbsp;·&nbsp; ${t.note}
      <br>
      ${sel.startsWith('sesb-') 
        ? `<span style="display:inline-flex;align-items:center;gap:5px;margin-top:6px;padding:4px 10px;background:#FFF8E6;border:1px solid #F5C842;border-radius:0;font-size:9.5px;font-weight:700;color:#B8860B;">⚠ RP2 rates are estimates — verify exact tiers at <a href="https://www.sesb.com.my/Services/Tariff-Rates" target="_blank" rel="noopener" style="color:#C07000;">sesb.com.my ↗</a></span>` 
        : `<a href="https://www.mytnb.com.my/tariff" target="_blank" rel="noopener">View official TNB tariff page ↗</a>`}
    </div>
  `;
  card.classList.add("visible");

  // ── Apply effective tariff ────────────────────────────────────────────
  const tariffInput = document.getElementById("tariff");

  if (t.isTou) {
    // TOU: use blended estimate from tariff data (unchanged)
    if (t.effective !== null) {
      tariffInput.value = t.effective.toFixed(4);
      const effSen = (t.effective * 100).toFixed(2);
      appliedDetail.innerHTML = `Effective rate set to <strong>${effSen} sen/kWh</strong> (blended peak/off-peak estimate) — review &amp; adjust as needed.`;
      appliedMsg.style.display = "block";
    }
  } else if (t.effective === null) {
    // Custom: don't touch the tariff field
    appliedMsg.style.display = "none";
  } else {
    // Non-TOU: compute effective rate from bill components using RP4 formula
    updateAverages(); // ensure avg bill is fresh
    const avgBill = getAvgBill();

    if (avgBill > 0) {
      const solved = solveEffectiveRate(sel, avgBill);
      if (solved) {
        tariffInput.value = solved.effectiveRate.toFixed(4);
        const effSen = (solved.effectiveRate * 100).toFixed(2);
        const kwhRounded = Math.round(solved.estimatedKwh);
        appliedDetail.innerHTML =
          `Effective rate <strong>${effSen} sen/kWh</strong> — computed from bill components ` +
          `(energy + AFA + C&amp;N + taxes) at ~${kwhRounded} kWh/mo. Review &amp; adjust as needed.`;
        appliedMsg.style.display = "block";
        // Append breakdown note to tariff card
        appendEffRateBreakdown(sel, solved.estimatedKwh, card);
      } else {
        // Fallback to static effective rate
        tariffInput.value = t.effective.toFixed(4);
        const effSen = (t.effective * 100).toFixed(2);
        appliedDetail.innerHTML = `Effective rate set to <strong>${effSen} sen/kWh</strong> (enter bills above for a computed rate).`;
        appliedMsg.style.display = "block";
      }
    } else {
      // No bills yet — use static effective as placeholder
      tariffInput.value = t.effective.toFixed(4);
      const effSen = (t.effective * 100).toFixed(2);
      appliedDetail.innerHTML = `Effective rate set to <strong>${effSen} sen/kWh</strong> (enter monthly bills above to auto-compute from bill components).`;
      appliedMsg.style.display = "block";
    }
  }

  updateAverages();
  // Auto-detect NEM consumer type from tariff selection
  const isDomestic = sel.startsWith('dom-') || sel === 'sesb-dm';
  setNemType(isDomestic ? 'residential' : 'commercial');

  if (document.getElementById("bill_0").value) calculate();
}

// Helper: pull average monthly bill from current bill inputs
function getAvgBill() {
  const bills = getBills();
  if (!bills || bills.length === 0) return 0;
  return bills.reduce((a, b) => a + b, 0) / bills.length;
}

// Helper: append effective rate breakdown to the tariff card
function appendEffRateBreakdown(tariffKey, kwhEst, card) {
  const X = kwhEst;
  const afaInput2 = document.getElementById('afaRate');
  const AFA   = afaInput2 ? (parseFloat(afaInput2.value) || 0.0380) : 0.0380;
  const ST    = RP4_ST;
  const KWTBB = RP4_KWTBB;
  const t     = TNB_TARIFFS[tariffKey];

  let rows = [];

  if (tariffKey === 'dom-gen') {
    const energy   = (Math.min(X,RP4_DOM_TIER_KWH)*t.energy + Math.max(0,X-RP4_DOM_TIER_KWH)*t.energyHigh);
    const afa      = X * AFA;
    const cap      = X * t.capacity;
    const net      = X * t.network;
    const retail   = X > RP4_DOM_FREE_KWH ? t.retail : 0;
    const ins      = X <= RP4_EE_KWH ? X * RP4_EE_RATE : 0;
    const preTax   = energy + afa + cap + net + retail + ins;
    const kwh_st   = Math.max(0, X - RP4_DOM_FREE_KWH);
    const rate_st  = (X<=RP4_DOM_TIER_KWH?t.energy:t.energyHigh) + AFA + t.capacity + t.network;
    const base_st  = kwh_st*rate_st + retail + (X<=RP4_EE_KWH?kwh_st*RP4_EE_RATE:0);
    const st_amt   = Math.max(0, base_st) * ST;
    const kwtbb_amt = (energy+afa+cap+net+retail) * KWTBB;
    const total    = preTax + st_amt + kwtbb_amt;
    rows = [
      ["Energy (tiered)", `RM ${energy.toFixed(2)}`],
      ["AFA", `RM ${afa.toFixed(2)}`],
      ["Capacity Charge", `RM ${cap.toFixed(2)}`],
      ["Network Charge", `RM ${net.toFixed(2)}`],
      ["Retail Charge", `RM ${retail.toFixed(2)}`],
      ins !== 0 ? ["Insentif Cekap Tenaga", `RM ${ins.toFixed(2)}`] : null,
      ["Service Tax (8%)", `RM ${st_amt.toFixed(2)}`],
      ["KWTBB (1.6%)", `RM ${kwtbb_amt.toFixed(2)}`],
      ["<strong>Total Estimated Bill</strong>", `<strong>RM ${total.toFixed(2)}</strong>`],
    ].filter(Boolean);
  } else if (tariffKey === 'nd-lv-gen' || tariffKey === 'agri-lv-gen') {
    const energy   = X * t.energy;
    const afa      = X * AFA;
    const cap      = X * t.capacity;
    const net      = X * t.network;
    const retail   = t.retail;
    const preTax   = energy + afa + cap + net + retail;
    const st_amt   = preTax * ST;
    const kwtbb_amt = preTax * KWTBB;
    const total    = preTax + st_amt + kwtbb_amt;
    rows = [
      ["Energy", `RM ${energy.toFixed(2)}`],
      ["AFA", `RM ${afa.toFixed(2)}`],
      ["Capacity Charge", `RM ${cap.toFixed(2)}`],
      ["Network Charge", `RM ${net.toFixed(2)}`],
      ["Retail Charge", `RM ${retail.toFixed(2)}`],
      ["Service Tax (8%)", `RM ${st_amt.toFixed(2)}`],
      ["KWTBB (1.6%)", `RM ${kwtbb_amt.toFixed(2)}`],
      ["<strong>Total Estimated Bill</strong>", `<strong>RM ${total.toFixed(2)}</strong>`],
    ];
  } else if (tariffKey === 'nd-lv-disc') {
    const energy   = X * t.energy;
    const afa      = X * AFA;
    const cap      = X * t.capacity;
    const net      = X * t.network;
    const retail   = t.retail;
    const subtotal = energy + afa + cap + net + retail;
    const rebate   = subtotal * (t.rebate || 0);
    const preTax   = subtotal - rebate;
    const st_amt   = preTax * ST;
    const kwtbb_amt = preTax * KWTBB;
    const total    = preTax + st_amt + kwtbb_amt;
    rows = [
      ["Energy", `RM ${energy.toFixed(2)}`],
      ["AFA", `RM ${afa.toFixed(2)}`],
      ["Capacity Charge", `RM ${cap.toFixed(2)}`],
      ["Network Charge", `RM ${net.toFixed(2)}`],
      ["Retail Charge", `RM ${retail.toFixed(2)}`],
      [`Diskaun (${((t.rebate||0)*100).toFixed(0)}% rebate)`, `− RM ${rebate.toFixed(2)}`],
      ["Service Tax (8%)", `RM ${st_amt.toFixed(2)}`],
      ["KWTBB (1.6%)", `RM ${kwtbb_amt.toFixed(2)}`],
      ["<strong>Total Estimated Bill</strong>", `<strong>RM ${total.toFixed(2)}</strong>`],
    ];
  } else if (tariffKey === 'nd-mv-gen' || tariffKey === 'agri-mv-gen') {
    const energy   = X * t.energy;
    const afa      = X * AFA;
    const preTax   = energy + afa;
    const st_amt   = preTax * ST;
    const kwtbb_amt = preTax * KWTBB;
    const total    = preTax + st_amt + kwtbb_amt;
    rows = [
      ["Energy", `RM ${energy.toFixed(2)}`],
      ["AFA", `RM ${afa.toFixed(2)}`],
      ["Service Tax (8%)", `RM ${st_amt.toFixed(2)}`],
      ["KWTBB (1.6%)", `RM ${kwtbb_amt.toFixed(2)}`],
      ["<em style=\"font-style:normal;font-size:9.5px;color:var(--ink-mute)\">Demand charges (RM/kW) excluded — solar does not reduce peak demand</em>", ""],
      ["<strong>Effective Bill for Solar Savings</strong>", `<strong>RM ${total.toFixed(2)}</strong>`],
    ];
  } else if (tariffKey === 'nd-hv-gen') {
    const energy   = X * t.energy;
    const afa      = X * AFA;
    const preTax   = energy + afa;
    const st_amt   = preTax * ST;
    const kwtbb_amt = preTax * KWTBB;
    const total    = preTax + st_amt + kwtbb_amt;
    rows = [
      ["Energy", `RM ${energy.toFixed(2)}`],
      ["AFA", `RM ${afa.toFixed(2)}`],
      ["Service Tax (8%)", `RM ${st_amt.toFixed(2)}`],
      ["KWTBB (1.6%)", `RM ${kwtbb_amt.toFixed(2)}`],
      ["<em style=\"font-style:normal;font-size:9.5px;color:var(--ink-mute)\">Demand charges (RM/kW) excluded — solar does not reduce peak demand</em>", ""],
      ["<strong>Effective Bill for Solar Savings</strong>", `<strong>RM ${total.toFixed(2)}</strong>`],
    ];
  }

  // SESB tiered billing breakdown
  if (!rows.length) {
    const t2 = TNB_TARIFFS[tariffKey];
    if (t2 && t2.tiers) {
      let energyCost = 0, remaining = X, prevLimit = 0;
      for (const tier of t2.tiers) {
        const block = Math.min(remaining, tier.upTo - prevLimit);
        if (block <= 0) break;
        energyCost += block * tier.rate;
        remaining -= block;
        prevLimit = tier.upTo;
        if (remaining <= 0) break;
      }
      const gross   = Math.max(energyCost, t2.minMonthly || 0);
      const st_amt  = gross > 50 ? gross * (t2.serviceTax || 0.06) : 0;
      const total   = gross + st_amt;
      rows = [
        ["Tiered Energy Charge", `RM ${energyCost.toFixed(2)}`],
        ["Service Tax (6%)", `RM ${st_amt.toFixed(2)}`],
        ["<strong>Total Estimated Bill</strong>", `<strong>RM ${total.toFixed(2)}</strong>`],
        ["<em style=\"font-size:9px;color:#e69500;\">⚠ Verify 2026 RP2 rates at sesb.com.my</em>", ""],
      ];
    }
  }
  if (!rows.length) return;

  const kwhDisp = Math.round(kwhEst);
  const collapsed = localStorage.getItem('lumi_billbreakdown_collapsed') !== '0'; // default CLOSED
  const tableHtml = `
    <div style="margin-top:14px;padding-top:12px;border-top:1px solid var(--divider);">
      <button type="button" id="billBreakdownToggle" onclick="toggleBillBreakdown()" aria-expanded="${collapsed ? 'false' : 'true'}"
        style="display:inline-flex;align-items:center;gap:8px;background:var(--accent-tint,#FEF3EB);border:1px solid var(--accent-tint2,#F8CFA8);border-radius:5px;padding:6px 12px;margin:0 0 8px;cursor:pointer;font-family:var(--f-body);transition:background .12s;"
        onmouseover="this.style.background='#FCE7D4';" onmouseout="this.style.background='var(--accent-tint,#FEF3EB)';">
        <span id="billBreakdownChev" style="font-size:13px;color:var(--accent);font-weight:800;display:inline-block;line-height:1;transition:transform .15s;${collapsed ? '' : 'transform:rotate(90deg);'}">&#9656;</span>
        <span style="font-size:9.5px;font-weight:700;letter-spacing:0.1em;text-transform:uppercase;color:var(--accent-deep,#C2410C);">Bill Breakdown at ~${kwhDisp} kWh/mo</span>
        <span id="billBreakdownHint" style="font-size:9.5px;color:var(--ink-mute);font-weight:600;">${collapsed ? '· click to view' : ''}</span>
      </button>
      <div id="billBreakdownBody" style="${collapsed ? 'display:none;' : ''}">
        <table style="width:100%;border-collapse:collapse;font-size:11px;font-family:var(--f-body);">
          ${rows.map(([label, value]) => `
            <tr>
              <td style="padding:3px 0;color:var(--ink-mute);width:70%;">${label}</td>
              <td style="padding:3px 0;text-align:right;font-family:var(--f-num);color:var(--ink);white-space:nowrap;">${value}</td>
            </tr>`).join('')}
        </table>
      </div>
    </div>`;

  card.innerHTML += tableHtml;
}
// Minimise / expand the bill breakdown (default closed; choice remembered)
function toggleBillBreakdown(){
  const body = document.getElementById('billBreakdownBody');
  const chev = document.getElementById('billBreakdownChev');
  const btn  = document.getElementById('billBreakdownToggle');
  const hint = document.getElementById('billBreakdownHint');
  if(!body) return;
  const nowCollapsed = body.style.display !== 'none';
  body.style.display = nowCollapsed ? 'none' : '';
  if(chev) chev.style.transform = nowCollapsed ? '' : 'rotate(90deg)';
  if(hint) hint.textContent = nowCollapsed ? '· click to view' : '';
  if(btn)  btn.setAttribute('aria-expanded', nowCollapsed ? 'false' : 'true');
  try { localStorage.setItem('lumi_billbreakdown_collapsed', nowCollapsed ? '1' : '0'); } catch(e){}
}

// ═══════════════════════════════════════════════════════════════
// CAPEX / OUTRIGHT PURCHASE CALCULATOR
// Logic based on standard capital-allowance schedule (illustrative)
// Example basis: CA schedule (20%→14%→10%), ITA 100%, 24% corporate tax
// ═══════════════════════════════════════════════════════════════

function getSystemCost() {
  return parseFloat(document.getElementById("systemCost").value) || 0;
}

function getAnnualSaving() {
  // Prefer the Year-1 saving from the main projection (self-consumption + NEM export credit),
  // so the CAPEX tab stays consistent with the FPT & proposal builder. Fall back to the
  // simplified estimate only when no projection has been run yet.
  const s = window._lastSummary;
  if (s && s.annualSavingY1 > 0) return s.annualSavingY1;

  const bills = getBills();
  const tariff = parseFloat(document.getElementById("tariff").value) || 0;
  const kwp    = parseFloat(document.getElementById("systemKwp").value) || 0;
  const psh    = parseFloat(document.getElementById("psh").value) || 3.90;
  const sc     = (parseFloat(document.getElementById("selfConsumption").value) || 80) / 100;
  const deg    = (parseFloat(document.getElementById("degradation").value) || 0.55) / 100;

  if (kwp > 0 && psh > 0 && tariff > 0) {
    const annualGen = kwp * psh * 365 * (1 - deg);
    return annualGen * sc * tariff;
  }
  if (bills.length > 0) {
    return bills.reduce((a,b)=>a+b,0) / bills.length * 12;
  }
  return 0;
}

function calculateCapex() {
  const capex    = getSystemCost();
  const taxRate  = (parseFloat(document.getElementById("corpTaxRate").value) || 24) / 100;
  const gitaPct  = parseFloat(document.getElementById("gitaTier").value) / 100;   // 0.60 or 1.00
  const acaPct   = parseFloat(document.getElementById("acaTier").value) / 100;    // 0, 0.60, or 1.00
  const mode     = document.getElementById("financeMode").value;
  const annSave  = getAnnualSaving();

  // Show/hide loan fields
  document.getElementById("loanRateField").style.display = (mode === "loan") ? "" : "none";
  document.getElementById("loanTermField").style.display = (mode === "loan") ? "" : "none";

  if (capex <= 0) {
    // Clear outputs
    ["capex-cost","capex-net","capex-benefit","capex-payback","capex-y1cash","capex-monthly",
     "ms-down","ms-equip","ms-install","ms-comms"].forEach(id => {
      const el = document.getElementById(id);
      if (el) el.textContent = "—";
    });
    document.getElementById("capexBreakdownBody").innerHTML = "";
    return;
  }

  // ── CA schedule (20% Y1+2, 14% Y3-6, 10% Y7) ──
  // Simplified to cumulative tax shields for the calculator
  // GITA: Capital allowance equivalent — up to gitaPct × capex, taxed at corpTax
  const gitaBase   = capex * gitaPct;
  const gitaSaving = gitaBase * taxRate;

  // ACA: First-year 100% write-off of full capex value, taxed at corpTax
  // When claimed with GITA it's a "double deduction" on the same asset
  // Reference: ITA 100% capital allowance at prevailing corporate tax rate.
  const acaBase    = capex * acaPct;
  const acaSaving  = acaBase * taxRate;

  // Combined — cap at CAPEX (can't exceed the investment)
  const totalShield = Math.min(gitaSaving + acaSaving, capex);
  const netCapex    = capex - totalShield;
  const benefitPct  = capex > 0 ? (totalShield / capex) * 100 : 0;

  // Payback based on net cost vs annual saving
  const payback = annSave > 0 ? netCapex / annSave : null;

  // Year-1 cash outflow depends on mode
  let y1cash = 0, y1cashSub = "", monthly = 0, monthlySub = "";
  if (mode === "outright") {
    y1cash    = capex * 0.30 + capex * 0.50;  // 30% down + 50% on equipment (typical first year)
    y1cashSub = "30% down-payment + 50% on equipment delivery";
    monthly   = netCapex / (Math.max(payback || 5, 1) * 12);
    monthlySub = "Annualised effective CAPEX ÷ months";
  } else if (mode === "loan") {
    const r    = (parseFloat(document.getElementById("loanRate").value) || 4.5) / 100 / 12;
    const n    = (parseFloat(document.getElementById("loanTerm").value) || 7) * 12;
    monthly    = r > 0 ? netCapex * r / (1 - Math.pow(1+r, -n)) : netCapex / n;
    monthlySub = `${document.getElementById("loanRate").value}%/yr, ${document.getElementById("loanTerm").value}-yr tenure`;
    y1cash    = monthly * 12;
    y1cashSub = "Annual loan repayment (post-incentive principal)";
  } else {
    // Lease — approximate monthly as % of original capex
    monthly    = capex * 0.008;   // ~0.8%/mo typical operating lease
    monthlySub = "~0.8% of capex/month — confirm with leasing partner";
    y1cash    = monthly * 12;
    y1cashSub = "Annual lease payments";
  }

  // ── Update KPI cards ──
  document.getElementById("capex-cost").textContent    = "RM " + fmtRM(capex);
  document.getElementById("capex-net").textContent     = "RM " + fmtRM(netCapex);
  document.getElementById("capex-benefit").textContent = benefitPct.toFixed(1) + "%";
  document.getElementById("capex-payback").textContent = payback ? payback.toFixed(1) + " yrs" : "— yrs";
  document.getElementById("capex-y1cash").textContent  = "RM " + fmtRM(y1cash);
  document.getElementById("capex-monthly").textContent = "RM " + fmtRM(monthly);
  document.getElementById("capex-y1cash-sub").textContent  = y1cashSub;
  document.getElementById("capex-monthly-sub").textContent = monthlySub;

  // ── Payment milestones ──
  document.getElementById("ms-down").textContent    = "RM " + fmtRM(capex * 0.30);
  document.getElementById("ms-equip").textContent   = "RM " + fmtRM(capex * 0.50);
  document.getElementById("ms-install").textContent = "RM " + fmtRM(capex * 0.15);
  document.getElementById("ms-comms").textContent   = "RM " + fmtRM(capex * 0.05);

  // ── Breakdown table ──
  const gitaTierLabel = gitaPct === 1 ? "Tier 1 — 100% (Solar + BESS)" : "Tier 2 — 60% (Solar only)";
  const acaTierLabel  = acaPct  === 1 ? "100% First-year write-off" : acaPct === 0.6 ? "60% Standard rate" : "Not claimed";

  let rows = "";
  rows += `<tr>
    <td class="item-name">GITA<br><small>Green Investment Tax Allowance</small></td>
    <td>${gitaTierLabel}</td>
    <td>${(gitaPct*100).toFixed(0)}% × ${(taxRate*100).toFixed(0)}% tax</td>
    <td>RM ${fmtRM(gitaBase)}</td>
    <td class="item-value positive">RM ${fmtRM(gitaSaving)}</td>
  </tr>`;
  rows += `<tr>
    <td class="item-name">ACA<br><small>Accelerated Capital Allowance</small></td>
    <td>${acaTierLabel}</td>
    <td>${(acaPct*100).toFixed(0)}% × ${(taxRate*100).toFixed(0)}% tax</td>
    <td>RM ${fmtRM(acaBase)}</td>
    <td class="item-value positive">RM ${fmtRM(acaSaving)}</td>
  </tr>`;
  if (acaPct > 0 && gitaPct > 0) {
    rows += `<tr style="background:rgba(243,112,33,0.04);">
      <td class="item-name" colspan="2" style="font-style:italic;color:var(--ink-mute);">Double deduction note</td>
      <td colspan="2" style="color:var(--ink-mute);font-size:11px;">GITA and ACA can be claimed simultaneously on the same asset, dramatically accelerating your net payback.</td>
      <td class="item-value" style="color:var(--ink-mute);">Combined</td>
    </tr>`;
  }
  rows += `<tr class="total-row">
    <td class="item-name" colspan="3">Total Tax Shield</td>
    <td>RM ${fmtRM(capex)}</td>
    <td class="item-value positive">RM ${fmtRM(totalShield)}</td>
  </tr>`;
  rows += `<tr class="total-row" style="background:var(--accent);">
    <td class="item-name" colspan="3" style="color:#fff;">Net Client CAPEX (after incentives)</td>
    <td style="color:rgba(255,255,255,0.75);">Effective ${benefitPct.toFixed(1)}% reduction</td>
    <td class="item-value" style="color:#fff;font-size:16px;">RM ${fmtRM(netCapex)}</td>
  </tr>`;

  document.getElementById("capexBreakdownBody").innerHTML = rows;
}

// ═══════════════════════════════════════════════════════════════
// ENVIRONMENTAL BENEFIT CALCULATOR
// Formulae based on standard environmental-benefit factors.
// Malaysia GEF: 0.740 kgCO₂/kWh (ST, 23 Feb 2026 provisional)
// ═══════════════════════════════════════════════════════════════

function calculateEnv() {
  const kwp         = parseFloat(document.getElementById("systemKwp").value)     || 0;
  const psh         = parseFloat(document.getElementById("psh").value)           || 3.90;
  const deg         = (parseFloat(document.getElementById("degradation").value)  || 0.55)  / 100;
  const gef         = parseFloat(document.getElementById("gef").value)           || 0.000740; // tCO₂/kWh
  const treeKg      = parseFloat(document.getElementById("treeKg").value)        || 21.77;    // kg/tree/yr
  const carGco2     = parseFloat(document.getElementById("carGco2").value)       || 192;      // gCO₂/km
  const coalFactor  = parseFloat(document.getElementById("coalFactor").value)    || 820;      // kgCO₂/MWh
  const hhKwh       = parseFloat(document.getElementById("householdKwh").value)  || 6000;     // kWh/yr per household
  const years       = Math.min(Math.max(parseInt(document.getElementById("envYears").value) || 25, 1), 30);
  const sc          = (parseFloat(document.getElementById("selfConsumption").value) || 80) / 100;

  if (kwp <= 0 || psh <= 0) {
    document.getElementById("env-annual-co2").innerHTML = "—<small> tCO₂/yr</small>";
    document.getElementById("env-lifetime-co2").innerHTML = "—<small> tCO₂</small>";
    document.getElementById("env-co2-per-kwp").innerHTML = "—<small> tCO₂/kWp</small>";
    document.getElementById("env-coal").innerHTML = "—<small> t coal/yr</small>";
    document.getElementById("envEquivGrid").innerHTML = "";
    document.getElementById("envYearBody").innerHTML = "";
    return;
  }

  // Year-1 generation (without degradation for base stats)
  const annGenY1   = kwp * psh * 365;                      // kWh/yr at Year 1

  // CO₂ avoided — using Malaysia 2024 GEF (0.740 kgCO₂/kWh = 0.000740 tCO₂/kWh)
  // Formula: CO₂ Cut Effect = Annual_kWh × GEF (in kg)
  const annCo2Kg   = annGenY1 * gef * 1000;                // kg/yr (GEF given in tCO₂/kWh so ×1000)
  const annCo2t    = annGenY1 * gef;                        // tCO₂/yr

  // Coal displacement: Annual_kWh ÷ 1000 (MWh) × coalFactor → kg → ÷1000 → t
  const coalTyr    = (annGenY1 / 1000) * coalFactor / 1000; // t coal equivalent/yr

  // Tree equivalents: CO₂(kg) ÷ treeKg per tree
  const treesAnnual = annCo2Kg / treeKg;

  // Car km equivalents: CO₂(g) ÷ gCO₂/km
  const carKmAnnual = (annCo2Kg * 1000) / carGco2;         // km driven

  // Households powered: annGenY1 × sc ÷ hhKwh
  const householdsAnnual = (annGenY1 * sc) / hhKwh;

  // Petrol saved: 1L petrol ≈ 2.31 kgCO₂; annCo2Kg ÷ 2.31
  const petrolLitres = annCo2Kg / 2.31;

  // Barrels of oil: 1 barrel = 159L; rough energy proxy
  const barrels = petrolLitres / 159;

  // Flights offset: average flight ≈ 255 kgCO₂ (KL-SIN return)
  const flightsKLSIN = annCo2Kg / 255;

  // ── Header KPIs ──
  document.getElementById("env-annual-co2").innerHTML   = `${annCo2t.toFixed(2)}<small> tCO₂/yr</small>`;
  document.getElementById("env-co2-per-kwp").innerHTML  = `${(annCo2t/kwp).toFixed(4)}<small> tCO₂/kWp</small>`;
  document.getElementById("env-coal").innerHTML         = `${coalTyr.toFixed(1)}<small> t/yr</small>`;

  // Lifetime with degradation
  let lifetimeCo2 = 0, lifetimeGen = 0;
  const yearData = [];
  let cumCo2 = 0;
  for (let y = 1; y <= years; y++) {
    const gen  = kwp * psh * 365 * Math.pow(1 - deg, y - 1);
    const co2t = gen * gef;
    lifetimeCo2 += co2t;
    lifetimeGen += gen;
    cumCo2 += co2t;
    yearData.push({ year: y, gen, co2t, cumCo2, trees: (gen * gef * 1000) / treeKg, carKm: (gen * gef * 1000000) / carGco2 });
  }
  document.getElementById("env-lifetime-co2").innerHTML = `${lifetimeCo2.toFixed(0)}<small> tCO₂</small>`;

  // ── Equivalents grid ──
  const equivs = [
    { icon: "🌳", label: "Trees Planted (Annual)", value: Math.round(treesAnnual).toLocaleString(), unit: "mature trees/yr", note: `Offsetting ${annCo2Kg.toFixed(0)} kgCO₂/yr at 21.77 kg/tree` },
    { icon: "🌳", label: "Trees Planted (Lifetime)", value: Math.round(lifetimeCo2*1000/treeKg).toLocaleString(), unit: `tree-years (${years} yr)`, note: `${lifetimeCo2.toFixed(0)} tCO₂ total at ${treeKg} kg/tree/yr` },
    { icon: "🚗", label: "Car Trips Avoided", value: Math.round(carKmAnnual/1000).toLocaleString(), unit: "thousand km/yr", note: `At 192 gCO₂/km fleet average — ${Math.round(carKmAnnual).toLocaleString()} km` },
    { icon: "🏠", label: "Households Powered", value: householdsAnnual.toFixed(1), unit: "homes/yr", note: `At ${hhKwh.toLocaleString()} kWh/yr per household (self-consumed)` },
    { icon: "⛽", label: "Petrol Saved", value: Math.round(petrolLitres).toLocaleString(), unit: "litres/yr", note: `2.31 kgCO₂/L petrol burned (DEFRA basis)` },
    { icon: "✈️", label: "KL–SIN Flights Offset", value: Math.round(flightsKLSIN).toLocaleString(), unit: "return flights/yr", note: `~255 kgCO₂/return flight (Radiative Forcing ×2.7)` },
    { icon: "🏭", label: "Coal Displaced", value: coalTyr.toFixed(1), unit: "tonnes/yr", note: `820 kgCO₂/MWh — IPCC AR6 coal thermal baseline` },
    { icon: "📊", label: "Lifetime CO₂ Avoided", value: lifetimeCo2.toFixed(0), unit: `tCO₂ (${years} yrs)`, note: `${(lifetimeCo2*1000/kwp).toFixed(0)} kgCO₂/kWp over system lifetime` },
  ];

  document.getElementById("envEquivGrid").innerHTML = equivs.map(e => `
    <div class="env-eq-card">
      <div class="env-eq-icon">${e.icon}</div>
      <div class="env-eq-label">${e.label}</div>
      <div class="env-eq-value"><em>${e.value}</em> ${e.unit}</div>
      <div class="env-eq-sub">${e.note}</div>
    </div>
  `).join("");

  // ── CO₂ Visual Infographic ──
  const carsEquiv  = Math.round(annCo2t / 2.4);       // avg MY car 2.4 tCO₂/yr
  const treesDisp  = Math.round(treesAnnual);
  const flightsDisp = Math.round(flightsKLSIN);

  // Trees: show up to 50 icons, then show count
  const treeShow = Math.min(treesDisp, 60);
  const treeEl = document.getElementById('vis-trees-icons');
  if (treeEl) treeEl.innerHTML = Array.from({length: treeShow}, () =>
    `<span style="font-size:18px;line-height:1;">🌳</span>`).join('') +
    (treesDisp > 60 ? `<span style="font-size:11px;color:var(--ink-mute);margin-left:6px;font-weight:600;">+${(treesDisp-60).toLocaleString()} more</span>` : '');
  const visTreesEl = document.getElementById('vis-trees');
  if (visTreesEl) visTreesEl.textContent = treesDisp.toLocaleString();
  const visTreesPctEl = document.getElementById('vis-trees-pct');
  if (visTreesPctEl) visTreesPctEl.textContent = (treesDisp / 400 * 100).toFixed(1); // ~400 trees/football field

  // Cars: show up to 30 icons
  const carShow = Math.min(carsEquiv, 30);
  const carEl = document.getElementById('vis-cars-icons');
  if (carEl) carEl.innerHTML = Array.from({length: Math.max(0,carShow)}, () =>
    `<span style="font-size:18px;line-height:1;">🚗</span>`).join('') +
    (carsEquiv > 30 ? `<span style="font-size:11px;color:var(--ink-mute);margin-left:6px;font-weight:600;">+${(carsEquiv-30).toLocaleString()} more</span>` : '');
  const visCarsEl = document.getElementById('vis-cars');
  if (visCarsEl) visCarsEl.textContent = carsEquiv.toLocaleString();
  const visCarsKmEl = document.getElementById('vis-cars-km');
  if (visCarsKmEl) visCarsKmEl.textContent = Math.round(carKmAnnual/1000).toLocaleString() + 'K';

  // Flights: show up to 40 icons
  const flightShow = Math.min(flightsDisp, 40);
  const flightEl = document.getElementById('vis-flights-icons');
  if (flightEl) flightEl.innerHTML = Array.from({length: Math.max(0,flightShow)}, () =>
    `<span style="font-size:16px;line-height:1;">✈️</span>`).join('') +
    (flightsDisp > 40 ? `<span style="font-size:11px;color:var(--ink-mute);margin-left:6px;font-weight:600;">+${(flightsDisp-40).toLocaleString()} more</span>` : '');
  const visFlightsEl = document.getElementById('vis-flights');
  if (visFlightsEl) visFlightsEl.textContent = flightsDisp.toLocaleString();

  // Coal bar: relative to 1MW plant monthly output ~360 t/month
  const visCoalEl = document.getElementById('vis-coal');
  if (visCoalEl) visCoalEl.textContent = coalTyr.toFixed(1);
  const coalBarEl = document.getElementById('vis-coal-bar');
  if (coalBarEl) coalBarEl.style.width = Math.min(100, (coalTyr / (360*12) * 100)).toFixed(1) + '%';

  // ── Year-by-year table ──
  document.getElementById("envYearBody").innerHTML = yearData.map(d => `
    <tr>
      <td class="year-col" style="background:var(--accent-tint);color:var(--accent);font-weight:700;">Y${d.year}</td>
      <td>${Math.round(d.gen).toLocaleString()}</td>
      <td>${d.co2t.toFixed(2)}</td>
      <td>${d.cumCo2.toFixed(2)}</td>
      <td>${Math.round(d.trees).toLocaleString()}</td>
      <td>${Math.round(d.carKm/1000).toLocaleString()}K</td>
    </tr>
  `).join("");
}

// ── Wire up on DOM ready ──

// ═══════════════════════════════════════════════════════════════════
// CURRENCY SYSTEM
// ═══════════════════════════════════════════════════════════════════
const CURRENCIES = {
  MYR: { symbol: 'RM',  code: 'MYR', locale: 'en-MY',  rate: 1      },
  USD: { symbol: '$',   code: 'USD', locale: 'en-US',  rate: 0.2174 },
  SGD: { symbol: 'S$',  code: 'SGD', locale: 'en-SG',  rate: 0.2933 },
  GBP: { symbol: '£',   code: 'GBP', locale: 'en-GB',  rate: 0.1715 },
  EUR: { symbol: '€',   code: 'EUR', locale: 'de-DE',  rate: 0.1993 },
  KZT: { symbol: '₸',   code: 'KZT', locale: 'kk-KZ',  rate: 100.2  },
  JPY: { symbol: '¥',   code: 'JPY', locale: 'ja-JP',  rate: 33.41  },
  IDR: { symbol: 'Rp',  code: 'IDR', locale: 'id-ID',  rate: 3420   },
};

let activeCurrency = 'MYR';

function fmtCur(valueInMYR, opts = {}) {
  const cur = CURRENCIES[activeCurrency];
  const converted = valueInMYR * cur.rate;
  const decimals = opts.decimals !== undefined ? opts.decimals : 0;
  const num = Number(converted).toLocaleString(cur.locale, {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  });
  return cur.symbol + ' ' + num;
}

// Override pFmt to use live currency (used in proposal + cni cards)
function pFmt(n) {
  return fmtCur(n);
}
function pFmtDec(n, d=1) {
  const cur = CURRENCIES[activeCurrency];
  const converted = n * cur.rate;
  return Number(converted).toLocaleString(cur.locale, {
    minimumFractionDigits: d, maximumFractionDigits: d
  });
}

// ═══════════════════════════════════════════════════════════════════
// LOCAL STORAGE — AUTO-SAVE & RESTORE
// ═══════════════════════════════════════════════════════════════════
const LS_KEY = 'solar_project_v1';

// All persistent input IDs — bills are handled separately
const PERSIST_IDS = [
  'customerName','projectRef',
  'systemKwp','systemKwac','systemCost','tariff','psh','degradation','tariffIncrease','tariffStep',
  'selfConsumption','panelWattage','numPanelsOverride',
  'fptBatteryKwh','fptBatteryQty','fptPhase',
  'corpTaxRate','gitaTier','acaTier','financeMode','loanRate','loanTerm',
  'gef','treeKg','carGco2','coalFactor','householdKwh','envYears',
  'p-billBefore','p-billAfterSolar','p-systemSize','p-panelWatt','p-systemCost',
  'ci-billBefore','ci-billAfterSolar','ci-systemSize','ci-panelWatt','ci-systemCost','ci-clientName',
  'tariffCategory',
];

function getProjectData() {
  const data = { version: 1, savedAt: new Date().toISOString(), currency: activeCurrency };
  // Named inputs
  PERSIST_IDS.forEach(id => {
    const el = document.getElementById(id);
    if (el) data[id] = el.value;
  });
  // Monthly bills (dynamic grid)
  const bills = {};
  for (let i = 0; i < 12; i++) {
    const el = document.getElementById('bill_' + i);
    if (el) bills[i] = el.value;
  }
  data.bills = bills;
  return data;
}

function applyProjectData(data) {
  if (!data) return;
  // Currency
  if (data.currency && CURRENCIES[data.currency]) {
    activeCurrency = data.currency;
  }
  // Named inputs
  PERSIST_IDS.forEach(id => {
    if (data[id] !== undefined) {
      const el = document.getElementById(id);
      if (el) el.value = data[id];
    }
  });
  // Bills
  if (data.bills) {
    Object.entries(data.bills).forEach(([i, v]) => {
      const el = document.getElementById('bill_' + i);
      if (el) el.value = v;
    });
  }
  // Re-fire tariff category card if set
  if (data['tariffCategory']) {
    const sel = document.getElementById('tariffCategory');
    if (sel) { sel.value = data['tariffCategory']; applyTariffCategory(); }
  }
  // Recalculate everything
  updateAverages();
  calculate();
  calculateCapex();
  calculateEnv();
  proposalUpdate();
}

let autoSaveTimer = null;
function scheduleAutoSave() {
  clearTimeout(autoSaveTimer);
  autoSaveTimer = setTimeout(() => {
    localStorage.setItem(LS_KEY, JSON.stringify(getProjectData()));
    const lbl = document.getElementById('autosave-label');
    if (lbl) {
      lbl.textContent = '● Auto-saved ' + new Date().toLocaleTimeString('en-MY', {hour:'2-digit',minute:'2-digit'});
    }
  }, 800); // 800ms debounce
}

function attachAutoSave() {
  // All named inputs
  PERSIST_IDS.forEach(id => {
    const el = document.getElementById(id);
    if (el) el.addEventListener('input',  scheduleAutoSave);
    if (el) el.addEventListener('change', scheduleAutoSave);
  });
  // Bill inputs (dynamic)
  for (let i = 0; i < 12; i++) {
    const el = document.getElementById('bill_' + i);
    if (el) el.addEventListener('input', scheduleAutoSave);
  }
}

function restoreFromLocalStorage() {
  try {
    const raw = localStorage.getItem(LS_KEY);
    if (raw) {
      const data = JSON.parse(raw);
      applyProjectData(data);
      const lbl = document.getElementById('autosave-label');
      if (lbl && data.savedAt) {
        const d = new Date(data.savedAt);
        lbl.textContent = '● Restored ' + d.toLocaleDateString('en-MY',{day:'2-digit',month:'short'}) + ' ' + d.toLocaleTimeString('en-MY',{hour:'2-digit',minute:'2-digit'});
      }
      return true;
    }
  } catch(e) { console.warn('LocalStorage restore failed:', e); }
  return false;
}

// ═══════════════════════════════════════════════════════════════════
// PROJECT SAVE / LOAD (JSON FILE)
// ═══════════════════════════════════════════════════════════════════
function saveProject() {
  const data = getProjectData();
  const name = (document.getElementById('customerName')?.value || 'solar_project')
    .replace(/[^a-zA-Z0-9]/g, '_').toLowerCase();
  const blob = new Blob([JSON.stringify(data, null, 2)], { type: 'application/json' });
  const url  = URL.createObjectURL(blob);
  const a    = document.createElement('a');
  a.href     = url;
  a.download = name + '_' + new Date().toISOString().slice(0,10) + '.json';
  a.click();
  URL.revokeObjectURL(url);
  // Flash status
  const st = document.getElementById('projectStatus');
  if (st) { st.textContent = '✓ Downloaded!'; st.classList.add('show'); setTimeout(() => st.classList.remove('show'), 2500); }
}

function loadProject(event) {
  const file = event.target.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = e => {
    try {
      const data = JSON.parse(e.target.result);
      applyProjectData(data);
      localStorage.setItem(LS_KEY, JSON.stringify(data));
      const st = document.getElementById('projectStatus');
      if (st) { st.textContent = '✓ Loaded: ' + file.name; st.classList.add('show'); setTimeout(() => st.classList.remove('show'), 3000); }
    } catch(err) {
      alert('Could not parse project file. Make sure it is a valid Solar .json project.');
    }
  };
  reader.readAsText(file);
  event.target.value = ''; // reset so same file can be loaded again
}

// ═══════════════════════════════════════════════════════════════════
// INTERACTIVE CHARTS (Chart.js)
// ═══════════════════════════════════════════════════════════════════
let chartPaybackInst  = null;

const CHART_ORANGE = '#F37021';
const CHART_DARK   = '#1F2020';
const CHART_GREY   = '#ECEEF1';
const CHART_MUTED  = '#8C95A2';

Chart.defaults.font.family = "'Inter', system-ui, sans-serif";
Chart.defaults.color        = CHART_MUTED;

function renderCharts(yearRows) {
  // yearRows: array of { year, annSaving, cumSaving }
  const panel = document.getElementById('chartsPanel');
  if (!panel || !yearRows || yearRows.length === 0) return;
  panel.style.display = 'block';

  const labels    = yearRows.map(r => 'Yr ' + r.year);
  const annSavings = yearRows.map(r => r.annSaving);
  const cumSavings = yearRows.map(r => r.cumSaving);
  const capex     = parseFloat(document.getElementById('systemCost')?.value) || 0;
  const sc        = (parseFloat(document.getElementById('selfConsumption')?.value) || 80);
  const cur       = CURRENCIES[activeCurrency];

  // ── Line chart: payback / breakeven ──
  const ctxP = document.getElementById('chartPayback')?.getContext('2d');
  if (ctxP) {
    const capexConverted = capex * cur.rate;
    // Find the breakeven index (where cumSavings first crosses capex)
    let breakevenIdx = -1;
    for (let i = 0; i < cumSavings.length; i++) {
      if (cumSavings[i] * cur.rate >= capexConverted) { breakevenIdx = i; break; }
    }

    // Build per-point radii and colours — large orange dot at breakeven
    const pointRadii  = cumSavings.map((_, i) => i === breakevenIdx ? 8 : 2);
    const pointColors = cumSavings.map((_, i) => i === breakevenIdx ? CHART_ORANGE : 'transparent');
    const pointBorder = cumSavings.map((_, i) => i === breakevenIdx ? '#fff' : CHART_ORANGE);

    const paybackData = {
      labels,
      datasets: [
        {
          label: 'Cumulative Savings',
          data: cumSavings.map(v => +(v * cur.rate).toFixed(0)),
          borderColor: CHART_ORANGE,
          backgroundColor: 'rgba(243,112,33,0.08)',
          fill: true,
          tension: 0.4,
          pointRadius: pointRadii,
          pointBackgroundColor: pointColors,
          pointBorderColor: pointBorder,
          pointBorderWidth: 2,
          borderWidth: 2,
        },
        {
          label: 'Initial Investment',
          data: Array(yearRows.length).fill(+capexConverted.toFixed(0)),
          borderColor: CHART_DARK,
          borderWidth: 1.5,
          borderDash: [6, 4],
          pointRadius: 0,
          fill: false,
        }
      ]
    };

    const paybackOptions = {
      responsive: true, maintainAspectRatio: false,
      interaction: { mode: 'index', intersect: false },
      plugins: {
        legend: { display: true, labels: { font: { size: 10 }, boxWidth: 12 } },
        tooltip: { callbacks: { label: ctx => ctx.dataset.label + ': ' + cur.symbol + ' ' + ctx.parsed.y.toLocaleString() } }
      },
      scales: {
        x: { grid: { color: CHART_GREY }, ticks: { maxTicksLimit: 10, font: { size: 9 } } },
        y: { grid: { color: CHART_GREY }, ticks: { callback: v => cur.symbol + (v >= 1000000 ? (v/1000000).toFixed(1)+'M' : (v/1000).toFixed(0)+'K'), font: { size: 9 } } }
      }
    };

    const breakevenAnnotationPlugin = {
      id: 'breakevenAnnotation',
      afterDraw(chart) {
        const data = chart.$breakevenData;
        if (!data || data.breakevenIdx < 0) return;
        const ctx2 = chart.ctx;
        const meta = chart.getDatasetMeta(0);
        if (!meta || !meta.data[data.breakevenIdx]) return;
        const pt   = meta.data[data.breakevenIdx];
        const x    = pt.x, y2 = pt.y;
        const ca   = chart.chartArea;

        // Vertical dashed line
        ctx2.save();
        ctx2.setLineDash([4, 4]);
        ctx2.strokeStyle = CHART_ORANGE;
        ctx2.lineWidth   = 1.5;
        ctx2.globalAlpha = 0.7;
        ctx2.beginPath();
        ctx2.moveTo(x, ca.top);
        ctx2.lineTo(x, ca.bottom);
        ctx2.stroke();
        ctx2.restore();

        // Label pill above the dot
        const yearText  = '✓ Profitable · ' + data.labels[data.breakevenIdx];
        const cumText   = 'Cumulative: ' + data.curSymbol + ' ' + (data.cumSavings[data.breakevenIdx] * data.curRate).toLocaleString(undefined, {maximumFractionDigits:0});
        const invText   = 'Investment: ' + data.curSymbol + ' ' + (data.capexConverted).toLocaleString(undefined, {maximumFractionDigits:0});
        ctx2.save();
        ctx2.font = 'bold 9.5px Inter, system-ui, sans-serif';
        const lineH = 16;
        const lw = Math.max(
          ctx2.measureText(yearText).width,
          ctx2.measureText(cumText).width,
          ctx2.measureText(invText).width
        ) + 20;
        const lh = lineH * 3 + 10;
        const lx = Math.min(Math.max(x - lw/2, ca.left + 4), ca.right - lw - 4);
        const ly = Math.max(y2 - lh - 12, ca.top + 4);

        // Pill background
        const PILL_BG = '#2B313A';
        const r = 5;
        ctx2.fillStyle = PILL_BG;
        ctx2.beginPath();
        ctx2.moveTo(lx + r, ly); ctx2.lineTo(lx + lw - r, ly);
        ctx2.quadraticCurveTo(lx + lw, ly, lx + lw, ly + r);
        ctx2.lineTo(lx + lw, ly + lh - r);
        ctx2.quadraticCurveTo(lx + lw, ly + lh, lx + lw - r, ly + lh);
        ctx2.lineTo(lx + r, ly + lh);
        ctx2.quadraticCurveTo(lx, ly + lh, lx, ly + lh - r);
        ctx2.lineTo(lx, ly + r);
        ctx2.quadraticCurveTo(lx, ly, lx + r, ly);
        ctx2.closePath();
        ctx2.fill();

        // Orange left accent bar
        ctx2.fillStyle = CHART_ORANGE;
        ctx2.fillRect(lx, ly + r, 3, lh - r * 2);

        // Divider line between header and data rows
        ctx2.fillStyle = 'rgba(255,255,255,0.12)';
        ctx2.fillRect(lx + 8, ly + lineH + 7, lw - 16, 1);

        // Text
        ctx2.textAlign = 'center';
        ctx2.textBaseline = 'middle';
        ctx2.font = 'bold 9.5px Inter, system-ui, sans-serif';
        ctx2.fillStyle = CHART_ORANGE;
        ctx2.fillText(yearText, lx + lw/2, ly + 13 + lineH * 0);
        ctx2.font = '8.5px Inter, system-ui, sans-serif';
        ctx2.fillStyle = '#ffffff';
        ctx2.fillText(cumText, lx + lw/2, ly + 10 + lineH * 1 + 4);
        ctx2.fillStyle = '#C4CAD2';
        ctx2.fillText(invText, lx + lw/2, ly + 10 + lineH * 2 + 4);
        ctx2.restore();
      }
    };

    if (chartPaybackInst) {
      chartPaybackInst.$breakevenData = {
        breakevenIdx,
        labels,
        cumSavings,
        curSymbol: cur.symbol,
        curRate: cur.rate,
        capexConverted
      };
      chartPaybackInst.data = paybackData;
      chartPaybackInst.options = paybackOptions;
      chartPaybackInst.update();
    } else {
      chartPaybackInst = new Chart(ctxP, {
        type: 'line',
        plugins: [breakevenAnnotationPlugin],
        data: paybackData,
        options: paybackOptions
      });
      chartPaybackInst.$breakevenData = {
        breakevenIdx,
        labels,
        cumSavings,
        curSymbol: cur.symbol,
        curRate: cur.rate,
        capexConverted
      };
      chartPaybackInst.update();
    }
  }
}

window.addEventListener("DOMContentLoaded", () => {
  buildBillsGrid();
  // Restore localStorage first, then loadSample only if nothing saved
  const hadSaved = restoreFromLocalStorage();
  if (!hadSaved) loadSample();
  const savedCur = localStorage.getItem('solar_currency');
  if (savedCur && CURRENCIES[savedCur]) {
    activeCurrency = savedCur;
  }
  // Attach autosave listeners AFTER grid is built
  attachAutoSave();
  // Initial calculations
  updateAverages();
  suggestSystemCost();
  calculate();
  calculateCapex();
  calculateEnv();
  proposalUpdate();
});

// Also recalculate both sections whenever the main system inputs change
["systemCost","systemKwp","psh","degradation","afaRate","selfConsumption","tariff"].forEach(id => {
  const el = document.getElementById(id);
  if (el) el.addEventListener("input", () => { calculateCapex(); calculateEnv(); });
});

// ═══════════════════════════════════════════════════════════════
// CLIENT PROPOSAL CALCULATOR
// ═══════════════════════════════════════════════════════════════

function proposalUpdate() {
  // Guard: only run when CRM proposal inputs exist in DOM
  if (!document.getElementById('p-billBefore')) return;
  const before      = parseFloat(document.getElementById('p-billBefore').value)     || 0;
  const rawAfter    = parseFloat(document.getElementById('p-billAfterSolar').value) || 0;
  const afterSolar  = Math.max(0, rawAfter); // bill can't go below RM 0 — solar covers remainder

  // If user typed a negative, show a positive confirmation hint
  const hint = document.getElementById('p-billAfterSolar-hint');
  if (rawAfter < 0) {
    if (hint) { hint.textContent = '☀ Excess solar — grid export credit will be shown on card.'; hint.style.color = '#16a34a'; }
  } else {
    if (hint) { hint.textContent = 'Residual grid bill — enter negative value if solar exports to grid'; hint.style.color = ''; }
  }

  const systemSize = parseFloat(document.getElementById('p-systemSize').value)     || 0;
  const panelWatt  = parseFloat(document.getElementById('p-panelWatt').value)      || 720;
  const systemCost = parseFloat(document.getElementById('p-systemCost').value)     || 0;

  const monthly    = before - afterSolar;
  const annual     = monthly * 12;
  const yr25       = annual * 25;
  const pct        = before > 0 ? ((before - afterSolar) / before * 100) : 0;
  const payback    = annual > 0 ? (systemCost / annual) : 0;
  const panels     = panelWatt > 0 ? Math.round(systemSize / (panelWatt / 1000)) : 0;
  const unitPrice  = systemSize > 0 ? (systemCost / systemSize) : 0;

  // Sidebar readonly fields
  document.getElementById('pc-monthly').value   = pFmt(monthly);
  document.getElementById('pc-annual').value    = pFmt(annual);
  document.getElementById('pc-25yr').value      = pFmt(yr25);
  document.getElementById('pc-pct').value       = pFmtDec(pct, 1) + '%';
  document.getElementById('pc-payback').value   = pFmtDec(payback, 1) + ' yrs';
  document.getElementById('pc-panels').value    = panels + ' panels';
  document.getElementById('pc-unitprice').value = 'RM ' + pFmtDec(unitPrice, 0) + '/kWp';

  // Hero personalisation
  const clientNameEl = document.getElementById('pd-client-name');
  const heroMetaEl   = document.getElementById('pd-hero-meta');
  const heroDateEl   = document.getElementById('pd-hero-date');
  const clientName   = document.getElementById('p-clientName')?.value?.trim() ||
                       document.getElementById('customerName')?.value?.trim() || '';
  if (clientNameEl) clientNameEl.textContent = clientName || 'Your Client';
  if (heroMetaEl)   heroMetaEl.textContent   = systemSize > 0
    ? `${systemSize.toFixed(2)} kWp Rooftop Solar System`
    : 'Residential Solar Savings';
  if (heroDateEl)   heroDateEl.textContent   = 'Prepared ' + new Date().toLocaleDateString('en-MY', {day:'numeric',month:'long',year:'numeric'});

  // A4 preview card
  document.getElementById('pd-before').textContent = pFmt(before);

  // After solar: show RM 0 if excess, plus export credit row
  const exportCredit = rawAfter < 0 ? Math.abs(rawAfter) : 0;
  document.getElementById('pd-after').textContent = pFmt(afterSolar); // already clamped to 0
  const exportRow = document.getElementById('pd-export-row');
  const exportAmt = document.getElementById('pd-export-credit');
  if (exportRow) exportRow.style.display = exportCredit > 0 ? 'flex' : 'none';
  if (exportAmt && exportCredit > 0) exportAmt.textContent = pFmt(exportCredit);

  const breakdownEl = document.getElementById('pd-breakdown');
  if (breakdownEl) breakdownEl.innerHTML = `${pFmt(before)} before &nbsp;→&nbsp; ${pFmt(afterSolar)} after solar`;
  document.getElementById('pd-savings').textContent   = pFmt(monthly);
  document.getElementById('pd-25yr').textContent      = pFmt(yr25);
  const covDisplay = pct >= 99.95 ? '100%' : pFmtDec(pct, 1) + '%';
  document.getElementById('pd-coverage').textContent  = covDisplay;
  document.getElementById('pd-payback').textContent   = pFmtDec(payback, 1) + ' yrs';
  document.getElementById('pd-cov-pct').textContent   = covDisplay;

  // Donut arc (r=36, circumference = 2π×36 ≈ 226.19)
  const arc = document.getElementById('pd-donut-arc');
  if (arc) {
    const circ = 226.19;
    const covered = Math.min(100, Math.max(0, pct));
    arc.setAttribute('stroke-dashoffset', (circ * (1 - covered / 100)).toFixed(2));
  }

  // Orange fill bar (left-to-right, not overlay)
  const barFill = document.getElementById('pd-bar-overlay-fill');
  if (barFill) barFill.style.width = Math.min(100, Math.max(0, pct)).toFixed(1) + '%';

  // Legacy overlay (may not exist in new design — safe no-op)
  const barOverlay = document.getElementById('pd-bar-overlay');
  if (barOverlay) barOverlay.style.width = Math.max(0, 100 - Math.min(100, pct)) + '%';

  // ── CO₂ eco equivalences ──
  const gef       = 0.000740;  // tCO₂/kWh Malaysia GEF
  const annKwh    = (systemSize * (parseFloat(document.getElementById('psh')?.value) || 3.90) * 365) || 0;  // Year 1 generation estimate
  const annCo2t   = annKwh * gef;
  const trees     = Math.round(annCo2t * 1000 / 21.77);
  const cars      = Math.round(annCo2t / 2.4);
  const coal      = (annCo2t / 2.42).toFixed(1);
  const eEl = id => document.getElementById(id);
  if (eEl('pd-eco-trees')) eEl('pd-eco-trees').textContent = annKwh > 0 ? trees.toLocaleString('en-MY') : '—';
  if (eEl('pd-eco-cars'))  eEl('pd-eco-cars').textContent  = annKwh > 0 ? cars.toLocaleString('en-MY')  : '—';
  if (eEl('pd-eco-coal'))  eEl('pd-eco-coal').textContent  = annKwh > 0 ? coal + ' t'                   : '—';
}

// ═══════════════════════════════════════════════════════════════
// FOLDER TAB NAVIGATION
// ═══════════════════════════════════════════════════════════════

// Track which tabs have been initialised this session
const _tabInited = {};

function switchTab(name) {
  document.querySelectorAll('.folder-tab').forEach(t => t.classList.remove('active'));
  document.querySelectorAll('.tab-pane').forEach(p => p.classList.remove('active'));
  const tab  = document.getElementById('tab-' + name);
  const pane = document.getElementById('pane-' + name);
  if (tab)  tab.classList.add('active');
  if (pane) pane.classList.add('active');

  // Formula legend: only visible on FPT tab
  const fl = document.getElementById('internal-formula-legend');
  if (fl) fl.style.display = name === 'projection' ? '' : 'none';

  // Lazy-init: run heavy inits only on first visit to each tab
  if (name === 'capex' && !_tabInited.capex) {
    calculateCapex();
    _tabInited.capex = true;
  }
  if (name === 'environment' && !_tabInited.environment) {
    calculateEnv();
    _tabInited.environment = true;
  }
  if (name === 'vppa' && !_tabInited.vppa) {
    if (typeof vppaInit === 'function') { vppaInit(); _tabInited.vppa = true; }
  }
  if (name === 'quotation' && typeof qgRender === 'function') {
    qgRender();
    if (typeof crmqRender === 'function') crmqRender();
  }
  // Proposal always refreshes (user may have updated FPT inputs)
  if (name === 'proposal') {
    pbUpdate();
    setTimeout(scaleProposalSlide, 50);
    if (typeof pbUpdateStripFade === 'function') setTimeout(pbUpdateStripFade, 60);
  }

}

// ═══════════════════════════════════════════════════════════════
// PROPOSAL BUILDER — pbState, helpers, sync, export
// ═══════════════════════════════════════════════════════════════

const pbState = { type: 'residential', currentSlide: 'cover', currentCtrlTab: 'client' };

// Slide → control tab one-way mapping
const SLIDE_TO_CTRL = {
  cover:       'client',
  aboutus:     null,
  incentives:  null,
  rooflayout:  'images',
  exsummary:   'client',
  roofplan:    'images',
  equipment:   'system',
  investment:  'financials',
  milestone:   null,
  lifetime:    null,
  govincentives: null,
  scope:       null,
  timeline:    null,
  warranty:    'system',
  financing:   'client',
  documents:   'client',
  faq:         null,
  finalcover:  'client'};

// ── Guided step flow: number the Content tabs, add Next buttons, jargon hints ──
const PB_STEPS = [
  { key: 'client',     label: 'Client' },
  { key: 'system',     label: 'System' },
  { key: 'financials', label: 'Financial' },
  { key: 'images',     label: 'Images' },
  { key: 'templates',  label: 'Templates' },
  { key: 'export',     label: 'Export' },
];

const PB_FIELD_HINTS = {
  'systemKwac': 'kWac = inverter output capacity — the figure TNB approves',
  'smpRate':    'SMP = System Marginal Price — what C&I exports earn per kWh',
  'pb-war-om':  'O&M = free Operations & Maintenance, in years',
  'pb-war-dlp': 'DLP = Defect Liability Period, in years',
  'pb-war-sp':  'Surge protection warranty, in years',
};

document.addEventListener('DOMContentLoaded', function() {
  // 1. Step numbers on the Content tabs
  PB_STEPS.slice(0, 5).forEach((st, i) => {
    const tab = document.getElementById('pbctrl-tab-' + st.key);
    if (tab && !tab.querySelector('.pb-step-num')) {
      tab.innerHTML = '<span class="pb-step-num">' + (i + 1) + '</span>' + tab.innerHTML;
    }
  });

  // 2. "Next step" footer in each Content pane
  PB_STEPS.slice(0, 5).forEach((st, i) => {
    const pane = document.getElementById('pbctrl-pane-' + st.key);
    if (!pane) return;
    const next = PB_STEPS[i + 1];
    const nav = document.createElement('div');
    nav.style.cssText = 'display:flex;align-items:center;justify-content:space-between;margin-top:auto;padding-top:14px;border-top:1px solid var(--divider);';
    nav.innerHTML =
      '<span style="font-size:9px;font-weight:700;letter-spacing:0.10em;text-transform:uppercase;color:var(--ink-faint);">Step ' + (i + 1) + ' of 5</span>' +
      '<button onclick="pbSwitchCtrlTab(\'' + next.key + '\')" style="display:inline-flex;align-items:center;gap:6px;padding:7px 16px;background:var(--ink);color:#fff;border:none;font-family:var(--f-body);font-size:10px;font-weight:700;letter-spacing:0.08em;text-transform:uppercase;cursor:pointer;">Next: ' + next.label + ' →</button>';
    pane.appendChild(nav);
  });

  // 3. Image zones: destination captions, drag-and-drop, done-state
  const PB_IMG_ZONES = [
    { zone: 'pb-img-roofplan-zone', input: 'pb-img-roofplan-input', img: 'pb-img-roofplan',
      caption: '→ appears on the Roof Layout slide', slide: 'rooflayout' },
    { zone: 'pb-img-gps-zone', input: 'pb-img-gps-input', img: 'pb-img-gps',
      caption: '→ appears on the Roof Plan slide (C&I)', slide: 'roofplan' },
  ];
  PB_IMG_ZONES.forEach(z => {
    const zone = document.getElementById(z.zone);
    const input = document.getElementById(z.input);
    if (!zone || !input) return;

    // destination caption + view link
    const field = zone.closest('.pb-ctrl-field');
    if (field && !field.querySelector('.pb-img-dest')) {
      const cap = document.createElement('div');
      cap.className = 'pb-img-dest';
      cap.style.cssText = 'display:flex;align-items:center;justify-content:space-between;font-size:9px;color:var(--ink-faint);margin-top:3px;';
      cap.innerHTML = '<span>' + z.caption + '</span>' +
        '<a href="javascript:void(0)" onclick="pbShowSlide(\'' + z.slide + '\')" style="color:var(--accent);font-weight:700;text-decoration:none;">view slide</a>';
      field.appendChild(cap);
    }

    // done-state sync
    const syncState = () => {
      const im = document.getElementById(z.img);
      zone.classList.toggle('has-img', !!im && (im.getAttribute('src') || '').indexOf('data:') === 0);
    };
    input.addEventListener('change', () => setTimeout(() => { syncState(); if (typeof pbScheduleReadiness === 'function') pbScheduleReadiness(); }, 150));
    zone.addEventListener('click', () => setTimeout(syncState, 300)); // covers Remove
    syncState();

    // drag & drop -> reuse the existing change-handler chain
    ['dragover', 'dragenter'].forEach(ev => zone.addEventListener(ev, e => {
      e.preventDefault(); zone.classList.add('drag-over');
    }));
    ['dragleave', 'drop'].forEach(ev => zone.addEventListener(ev, e => {
      e.preventDefault(); zone.classList.remove('drag-over');
    }));
    zone.addEventListener('drop', e => {
      const file = e.dataTransfer?.files?.[0];
      if (!file || file.type.indexOf('image/') !== 0) return;
      const dt = new DataTransfer();
      dt.items.add(file);
      input.files = dt.files;
      input.dispatchEvent(new Event('change', { bubbles: false }));
    });
  });


  // 4. Keyboard: arrow keys walk slides, Esc closes the Manage drawer
  document.addEventListener('keydown', e => {
    const pane = document.getElementById('pane-proposal');
    if (!pane || !pane.classList.contains('active')) return;
    const t = e.target;
    if (t && (t.tagName === 'INPUT' || t.tagName === 'TEXTAREA' || t.tagName === 'SELECT' || t.isContentEditable)) return;

    if (e.key === 'Escape') {
      const drawer = document.getElementById('pb-manager-drawer');
      if (drawer && drawer.style.display !== 'none' && typeof pbToggleManager === 'function') {
        pbToggleManager();
        e.preventDefault();
      }
      return;
    }
    if (e.key !== 'ArrowLeft' && e.key !== 'ArrowRight') return;
    const slides = (typeof pbGetEnabledSlides === 'function') ? pbGetEnabledSlides() : [];
    if (!slides.length) return;
    let i = slides.indexOf(pbState.currentSlide);
    if (i === -1) i = 0;
    else i = e.key === 'ArrowRight' ? Math.min(slides.length - 1, i + 1) : Math.max(0, i - 1);
    pbShowSlide(slides[i]);
    e.preventDefault();
  });

  // 3. Plain-language hints on jargon fields
  Object.keys(PB_FIELD_HINTS).forEach(id => {
    const el = document.getElementById(id);
    if (!el) return;
    const field = el.closest('.pb-ctrl-field') || el.closest('.field');
    if (!field || field.querySelector('.pb-jargon-hint')) return;
    const hint = document.createElement('div');
    hint.className = 'pb-jargon-hint';
    hint.style.cssText = 'font-size:9px;color:var(--ink-faint);line-height:1.4;margin-top:3px;';
    hint.textContent = PB_FIELD_HINTS[id];
    field.appendChild(hint);
  });
});

let _pbReadyT = null;
function pbScheduleReadiness() {
  clearTimeout(_pbReadyT);
  _pbReadyT = setTimeout(() => { try { pbUpdateReadiness(); } catch(e) {} }, 200);
}

function pbSwitchCtrlTab(name) {
  if (name === 'export') pbScheduleReadiness();
  pbState.currentCtrlTab = name;
  document.querySelectorAll('#pane-proposal .pb-ctrl-tab').forEach(t => t.classList.remove('active'));
  document.querySelectorAll('#pane-proposal .pb-ctrl-pane').forEach(p => p.classList.remove('active'));
  const tab  = document.getElementById('pbctrl-tab-' + name);
  const pane = document.getElementById('pbctrl-pane-' + name);
  if (tab)  tab.classList.add('active');
  if (pane) pane.classList.add('active');
}

// ── Utility ──────────────────────────────────────────────────
// ── Equipment slide updater ──────────────────────────────────────────────────

// ── Sync panel wattage when model dropdown changes ──────────────────────────
function pbPanelModelChange() {
  const sel = document.getElementById('pb-panelBrand');
  if (!sel) return;
  const opt = sel.options[sel.selectedIndex];
  const w   = opt?.getAttribute('data-w');
  if (w) {
    const panelWEl = document.getElementById('pb-panelW');
    if (panelWEl) panelWEl.value = w;
  }
  pbUpdate();
}

function pbBessStep(d){
  const e = document.getElementById('pb-eq-bess-extra'); if (!e) return;
  e.value = Math.max(0, (parseInt(e.value) || 0) + d);
  pbUpdateEquipment();
}

function pbUpdateEquipment() {
  const v = id => document.getElementById(id);
  const type = pbState.type;
  const isCom = type === 'commercial';
  const set    = (id,val) => { const el=document.getElementById(id); if(el) el.textContent=val; };

  const pbS11Res = document.getElementById('pb-s11');
  const pbS11Com = document.getElementById('pb-s11-commercial');

  // Auto-pick the inverter closest to the FPT kWac unless the user chose manually
  (function() {
    const sel = document.getElementById('pb-inverterBrand');
    if (!sel || localStorage.getItem('lumi_pb-invManual') === '1') return;
    const fptKwac = parseFloat(document.getElementById('systemKwac')?.value) || 0;
    if (!(fptKwac > 0)) return;
    let best = null, bestD = Infinity;
    [...sel.options].forEach(o => {
      const m = o.textContent.match(/\(([\d.]+)\s*kWac\)/i);
      if (!m) return;
      const kw = parseFloat(m[1]);
      const d = Math.abs(kw - fptKwac);
      if (d < bestD - 1e-9) { bestD = d; best = o.value; }
    });
    if (best && sel.value !== best) sel.value = best;
  })();


  if (isCom) {
    if (pbS11Res) pbS11Res.style.display = 'none';
    if (pbS11Com) pbS11Com.style.display = 'flex';

    // Update Commercial Card fields
    const _s = window._lastSummary;
    const coverKwp    = _s?.kwp    || parseFloat(document.getElementById('pb-kwp')?.value) || 0;
    const coverKwac   = _s?.kwac   || (coverKwp * 0.97);
    const coverPanels = _s?.numPanels2 || parseInt(document.getElementById('pb-panels')?.value) || 0;
    const coverPanelW = _s?.panelWattage || parseFloat(document.getElementById('pb-panelW')?.value) || 720;

    const selectedInverter = document.getElementById('pb-inverterBrand')?.value || '';
    let selectedInverterCapacity = 80;
    const invMatch = selectedInverter.match(/\((.*?)\s*kWac\)/);
    if (invMatch && invMatch[1]) {
      selectedInverterCapacity = parseFloat(invMatch[1]) || 80;
    } else {
      const capMatch = selectedInverter.match(/(\d+(?:\.\d+)?)\s*KTL|(\d+(?:\.\d+)?)\s*kW/i);
      if (capMatch) {
        selectedInverterCapacity = parseFloat(capMatch[1] || capMatch[2]) || 80;
      }
    }
    // Quantity: Custom mode uses its own Units field; otherwise manual Inv Qty
    // override wins, else auto from kWac ÷ inverter size.
    const _isCustomInv = document.getElementById('pb-inverterBrand')?.value === 'Custom';
    const _invQtyEl = document.getElementById('pb-eq-prem-invqty-in');
    const _invQtyManual = _invQtyEl && _invQtyEl.dataset.manual === '1' ? parseInt(_invQtyEl.value) || 0 : 0;
    const _customQty = parseInt(document.getElementById('pb-inverterCustomQty')?.value) || 0;
    const inverterQty = _isCustomInv
      ? Math.max(1, _customQty)
      : (_invQtyManual > 0 ? _invQtyManual : Math.max(1, Math.ceil(coverKwac / selectedInverterCapacity)));
    if (_invQtyEl && _invQtyManual === 0) _invQtyEl.value = inverterQty; // reflect auto value in the control

    set('pb-s11-com-p-brand', document.getElementById('pb-panelBrand')?.value || 'N-type Bifacial Mono 720W');
    set('pb-s11-com-p-qty', (coverPanels || '—') + ' pcs');
    set('pb-s11-com-p-cap', (coverKwp > 0 ? coverKwp.toFixed(2) : '—') + ' kWp');
    set('pb-s11-com-p-out', (coverPanelW || '—') + ' Watts');
    
    // Custom / mixed inverter: description + user-typed TOTAL kWac drive the slide;
    // per-unit sizing is meaningless for mixed configs, so show the total.
    const _invIsCustom = (document.getElementById('pb-inverterBrand')?.value === 'Custom');
    const _invCustomDesc = (document.getElementById('pb-inverterCustom')?.value || '').trim();
    const _invCustomKwac = parseFloat(document.getElementById('pb-inverterCustomKwac')?.value) || 0;
    const _invBrandOut = _invIsCustom ? (_invCustomDesc || 'Tier-1 String Inverter Equivalent') : (selectedInverter || 'Tier-1 String Inverter');
    const _invCapOut   = _invIsCustom
      ? (_invCustomKwac > 0 ? _invCustomKwac + ' kWac total' : (coverKwac ? coverKwac.toFixed(1) + ' kWac total' : '— kWac'))
      : (selectedInverterCapacity + ' kWac');
    set('pb-s11-com-i-brand', _invBrandOut);
    set('pb-s11-com-i-qty', inverterQty);
    set('pb-s11-com-i-cap', _invCapOut);

    // Optional C&I battery — spec strip only (pricing treatment TBD)
    const comBessOn = !!document.getElementById('pb-com-bess-on')?.checked;
    const comStrip = document.getElementById('pb-s11-com-bess-strip');
    if (comStrip) comStrip.style.display = comBessOn ? 'block' : 'none';
    if (comBessOn) {
      const bKwh = parseFloat(document.getElementById('pb-com-bess-kwh')?.value) || 16;
      const bQty = parseInt(document.getElementById('pb-com-bess-qty')?.value) || 1;
      set('pb-s11-com-b-brand', document.getElementById('pb-com-bess-brand')?.value || 'Tier-1 Hybrid');
      set('pb-s11-com-b-kwh', bKwh);
      set('pb-s11-com-b-qty', bQty);
      set('pb-s11-com-b-total', bKwh * bQty);
    }
  } else {
    if (pbS11Res) pbS11Res.style.display = 'flex';
    if (pbS11Com) pbS11Com.style.display = 'none';

    // kWac: always from FPT _lastSummary — never from manual input
    const _fptKwacEq = window._lastSummary?.kwac || 0;
    // Auto-price: kWp × RM 4,000 (hybrid, illustrative demo rate), unless the agent typed a manual value.
    // (Residential only — C&I is quoted per project. String inverters are no longer offered.
    //  Single package: Signature = Hybrid + Battery (base hybrid + battery modules). Battery is also
    //  shown as an optional add-on to scale storage.)
    const PB_RATE_HYBRID = 4000;
    const autoPrice = (inputId, kwpForPkg, rate) => {
      const inp = v(inputId);
      if (!inp) return;
      if (inp.dataset.manual === '1' && inp.value.trim() === '') inp.dataset.manual = ''; // cleared -> back to auto
      if (inp.dataset.manual !== '1' && kwpForPkg > 0) inp.value = Math.round(kwpForPkg * rate);
    };
    const fptKwpAuto = window._lastSummary?.kwp || 0;
    // kWp & panels follow the FPT unless the rep typed an override (clear the field to return to auto)
    const _autoField = (fid, val, dec) => {
      const inp = v(fid); if (!inp) return;
      if (inp.dataset.manual === '1' && inp.value.trim() === '') inp.dataset.manual = '';
      if (inp.dataset.manual !== '1' && val > 0) inp.value = dec != null ? +val.toFixed(dec) : val;
    };
    _autoField('pb-eq-prem-kwp', parseFloat(v('pb-kwp')?.value) || fptKwpAuto, 2);
    _autoField('pb-eq-prem-panels-in', parseInt(v('pb-panels')?.value) || window._lastSummary?.numPanels2 || 0, null);

    // Base hybrid system (drives the Signature package + battery add-on)
    const baseKwp   = parseFloat(v('pb-eq-prem-kwp')?.value)     || 0;
    // Pkg Price auto-follows the FPT System Cost so the proposal price always matches the
    // projection the customer's payback is built on. Falls back to kWp × RM3,650 only if the
    // FPT hasn't produced a cost yet. Typing a value overrides; clear the field to return to auto.
    (() => {
      const inp = v('pb-eq-prem-price-in');
      if (!inp) return;
      if (inp.dataset.manual === '1' && inp.value.trim() === '') inp.dataset.manual = '';
      if (inp.dataset.manual !== '1') {
        const fptCost = window._lastSummary?.sysCost || 0;
        const auto = fptCost > 0 ? Math.round(fptCost) : Math.round((baseKwp || fptKwpAuto) * PB_RATE_HYBRID);
        if (auto > 0) inp.value = auto;
      }
    })();
    const basePan   = parseInt(v('pb-eq-prem-panels-in')?.value) || 0;
    const baseInvQ  = parseInt(v('pb-eq-prem-invqty-in')?.value) || 1;
    // kWac follows the selected inverter: per-unit AC capacity (from the dropdown) x inverter qty.
    const _invSelEl = document.getElementById('pb-inverterBrand');
    const _invTxt   = (_invSelEl && _invSelEl.selectedIndex >= 0) ? (_invSelEl.options[_invSelEl.selectedIndex].text || '') : '';
    const _mLbl     = _invTxt.match(/\(([\d.]+)\s*kWac\)/i);            // e.g. "(20.0 kWac)"
    const _mVal     = (v('pb-inverterBrand')?.value || '').match(/([\d.]+)\s*KTL/i); // e.g. "tier-1 inverter 20KTL-X1"
    const invKwacEach = _mLbl ? parseFloat(_mLbl[1]) : (_mVal ? parseFloat(_mVal[1]) : 0);
    const baseKwac  = invKwacEach > 0 ? invKwacEach * baseInvQ
                    : (_fptKwacEq > 0 ? _fptKwacEq : baseKwp * 0.97);
    const _kwacEl   = v('pb-eq-prem-kwac');
    if (_kwacEl) _kwacEl.value = +baseKwac.toFixed(2);
    const basePrice = parseFloat(v('pb-eq-prem-price-in')?.value)|| 0;
    const bessKwh   = parseFloat(v('pb-eq-bess-kwh-in')?.value)  || 16;
    // Progressive battery: 1st block included in the kWp rate; extra blocks priced per block.
    // Add-today RM 8,500 / retrofit RM 11,000 (auto); manual override allowed.
    // Retrofit checked = an existing-system quote (11,000 is that customer's real price). On a
    // NEW-system quote the 11,000 "add later" price stays VERBAL — the slide only shows 8,500.
    const SOLAR_ONLY_DISCOUNT = 6000; // flat discount applied when battery is toggled OFF
    const bessExtra = Math.max(0, parseInt(v('pb-eq-bess-extra')?.value) || 0);
    const bessRetro = !!document.getElementById('pb-eq-bess-retrofit')?.checked;
    const bessAuto  = bessRetro ? 12000 : 9000;
    const bessPriceInp = v('pb-eq-bess-price-in');
    if (bessPriceInp) {
      if (bessPriceInp.dataset.manual === '1' && bessPriceInp.value.trim() === '') bessPriceInp.dataset.manual = '';
      if (bessPriceInp.dataset.manual !== '1') bessPriceInp.value = bessAuto;
    }
    const bessPrice = parseFloat(bessPriceInp?.value) || bessAuto;
    // Battery can be excluded entirely (solar-only Signature): bundled 1st
    // block is deducted from the base price and battery UI morphs to upsell.
    const bessInclude = document.getElementById('pb-eq-bess-include') ? document.getElementById('pb-eq-bess-include').checked : true;
    const bessUnits = bessInclude ? 1 + bessExtra : 0; // total blocks on the slide
    const unitsMirror = v('pb-eq-bess-units-in'); if (unitsMirror) unitsMirror.value = bessUnits;
    // Signature = Hybrid + 1st battery block (included in the RM/kWp rate).
    // Additional blocks are progressive add-ons: slide total = base + extra blocks x price/block.
    const bessAddOnTotal = bessInclude ? bessExtra * bessPrice : 0;
    const sigPrice = basePrice > 0 ? (bessInclude ? basePrice + bessAddOnTotal : Math.max(0, basePrice - SOLAR_ONLY_DISCOUNT)) : 0;
    const panelBrand = v('pb-panelBrand')?.value || 'N-type Bifacial Mono 720W';
    const invRaw     = v('pb-inverterBrand')?.value || 'Tier-1 String Inverter';
    const invBrand   = invRaw.split(' ').slice(0,2).join(' ');
    const fmtSz  = (kp,ka) => kp>0 ? kp.toFixed(2)+' kWp / '+ka.toFixed(2)+' kWac' : '—';
    const fmtRM  = val => val>0 ? 'RM '+val.toLocaleString('en-MY') : 'RM —';
    // ── Signature (Hybrid Solar + Battery) ──
    set('pb-eq-sig-size',       fmtSz(baseKwp,baseKwac));
    set('pb-eq-sig-panels',     basePan||'—');
    set('pb-eq-sig-invqty',     baseInvQ);
    set('pb-eq-inv-brand-s1',   invBrand+' Hybrid');
    set('pb-eq-panel-brand-s1', panelBrand);
    set('pb-eq-bess-units',     bessUnits);
    set('pb-eq-bess-kwh',       bessKwh);
    // ── Card-inclusive list price + cash discount ──────────────────────────
    // Surcharging is prohibited, so the FPT price is shown +5% as the standard
    // (card / 0% instalment) price, with a legal CASH DISCOUNT bringing it back
    // to the FPT figure for cash / bank-transfer payers. Display only — does not
    // touch sigPrice used in the FPT payback maths or the quotation.
    const PB_CC_UPLIFT = 0.05; // 5% — change here (or wire to a control input) to adjust
    const sigListPrice = sigPrice > 0 ? Math.round(sigPrice * (1 + PB_CC_UPLIFT)) : 0;
    set('pb-eq-sig-price',      fmtRM(sigListPrice));
    set('pb-eq-cash-price',     fmtRM(sigPrice));
    set('pb-eq-cash-save',      fmtRM(sigListPrice - sigPrice));
    const _cashBox = document.getElementById('pb-eq-cash-box');
    if (_cashBox) _cashBox.style.display = sigPrice > 0 ? 'block' : 'none';
    // ── Battery Add-On (per module) ──
    set('pb-eq-bess-kwh2',      bessKwh);
    set('pb-eq-bess-price',     fmtRM(bessPrice));
    set('pb-eq-bess-ratenote',  bessRetro ? 'retrofit rate' : 'add-today rate');
    set('pb-bess-inc-kwh',      bessKwh);
    const bessSummary = document.getElementById('pb-eq-bess-summary');
    if (bessSummary) bessSummary.innerHTML = !bessInclude
      ? 'Battery <strong>excluded</strong> — solar-only Signature &middot; Slide package total: <strong>' + fmtRM(sigPrice) + '</strong> = base ' + fmtRM(basePrice) + ' &minus; ' + fmtRM(SOLAR_ONLY_DISCOUNT) + ' solar-only discount'
      : 'Total storage: <strong>' + (bessKwh * bessUnits) + ' kWh</strong> (' + bessUnits + ' block' + (bessUnits>1?'s':'') + ')'
      + (bessExtra > 0
          ? ' &middot; Slide package total: <strong>' + fmtRM(sigPrice) + '</strong> = base ' + fmtRM(basePrice) + ' + ' + bessExtra + ' &times; ' + fmtRM(bessPrice)
          : ' &middot; Slide package total: <strong>' + fmtRM(sigPrice) + '</strong> (1st block included)');

    // ── Slide morphing: battery included vs solar-only ──
    const _specRow = document.getElementById('pb-eq-bess-specrow');
    if (_specRow) _specRow.style.display = bessInclude ? '' : 'none';
    const _heroPlus  = document.getElementById('pb-eq-hero-plus');
    const _heroBatt  = document.getElementById('pb-eq-hero-batt');
    const _heroBadge = document.getElementById('pb-eq-hero-badge');
    if (_heroPlus)  _heroPlus.style.display  = bessInclude ? '' : 'none';
    if (_heroBatt)  _heroBatt.style.display  = bessInclude ? '' : 'none';
    if (_heroBadge) _heroBadge.style.display = bessInclude ? '' : 'none';
    const _pillState = document.getElementById('pb-eq-bess-pill-state');
    const _pillHint  = document.getElementById('pb-eq-bess-pill-hint');
    if (_pillState) { _pillState.textContent = bessInclude ? 'ON' : 'OFF'; _pillState.style.color = bessInclude ? 'var(--accent)' : 'var(--ink-mute)'; }
    if (_pillHint)  _pillHint.textContent = bessInclude ? '— included in package' : '— solar-only Signature';
    const _sigSub = document.getElementById('pb-eq-sig-sub');
    if (_sigSub) _sigSub.innerHTML = bessInclude ? '<em>Hybrid Solar + Battery</em>' : '<em>Hybrid Solar</em> &middot; battery-ready';
    const _xBadge = document.getElementById('pb-eq-expand-badge');
    const _xEyebrow = document.getElementById('pb-eq-expand-eyebrow');
    const _xTitle = document.getElementById('pb-eq-expand-title');
    const _xLead = document.getElementById('pb-eq-expand-lead');
    const _xFootLbl = document.getElementById('pb-eq-expand-footlbl');
    if (_xBadge)   _xBadge.textContent = bessInclude ? 'Optional' : 'Battery-Ready';
    if (_xEyebrow) _xEyebrow.textContent = bessInclude ? 'Battery Expansion' : 'Add Storage Later';
    if (_xTitle)   _xTitle.innerHTML = bessInclude ? 'Expand Your<br>Storage' : 'Battery-Ready<br>By Design';
    if (_xLead)    _xLead.textContent = bessInclude
      ? 'Every Solar system already includes battery storage. Add more modules anytime to grow your capacity and energy independence.'
      : 'Your hybrid inverter is battery-ready — add storage modules anytime after installation, with no rewiring required.';
    if (_xFootLbl) _xFootLbl.textContent = bessInclude ? 'Additional Battery Module' : 'Battery Module — when you\'re ready';
  }
}

// ── Projected Savings: capture FPT report panel into pb-s4 ──────────────────
// Projected Savings slide = the 25-year audit table, for both Res and C&I.
// (The Verdict layout now lives on the Lifetime Value slide.)
async function pbCaptureProjectedSavings() {
  return pbCaptureProjectedSavingsTable();
}


async function pbCaptureProjectedSavingsTable() {
  const s   = window._lastSummary;
  const yd  = window._lastYearData;
  const capImg = document.getElementById('pb-s4-capture');
  const capPH  = document.getElementById('pb-s4-placeholder');

  if (!s || !yd) { alert('Please run Calculate in the FPT tab first, then return here.'); return; }
  if (capPH) capPH.innerHTML = '<div style="font-size:11px;color:var(--ink-mute);letter-spacing:0.10em;text-transform:uppercase;padding:20px;">⏳ Rendering…</div>';

  try {
    const fmtN = (v,d=2) => v != null ? Number(v).toLocaleString('en-MY', { minimumFractionDigits: d, maximumFractionDigits: d }) : '—';
    const fmtI = v => v != null ? Math.round(v).toLocaleString('en-MY') : '—';

    // ── NEM setup ────────────────────────────────────────────────────────
    const nemType      = document.getElementById('nemType')?.value || 'residential';
    const smpRate      = parseFloat(document.getElementById('smpRate')?.value) || 0.1881;
    const nemRateLabel = nemType === 'commercial'
      ? `SMP @ ${(smpRate*100).toFixed(1)} sen/kWh`
      : `Energy Charge rate`;

    // ── Read live yearsTable rows (full fidelity, 8 columns, correct HTML) ─
    const liveTable = document.getElementById('yearsTable');
    const liveRows  = liveTable ? Array.from(liveTable.querySelectorAll('tbody tr')) : [];

    // Exact FPT colors
    const C = {
      dark:     '#2B313A',  darkDeep: '#3F4651',
      accent:   '#F37021',  accentDeep: '#C95E08',
      acctTint: '#FFF1E6',  acctTint2: '#FFD9BD',
      rowAlt:   '#F6F7F8',  border: '#DEE2E7',
      green:    '#15803d',  greenTint: '#f0fdf4', greenTint2: '#bbf7d0',
      ink:      '#1F2020',  inkMute: '#8C95A2',
      darkMute: '#8C95A2',  darkSoft: '#C4CAD2',
    };

    // ── Build tbody rows ──────────────────────────────────────────────────
    let rowsHTML = '';
    liveRows.forEach((tr, idx) => {
      const isRoi  = tr.classList.contains('roi-row');
      const isBatt = tr.classList.contains('battery-row');
      const tds    = Array.from(tr.querySelectorAll('td'));

      // Light theme: white rows, hairline separators; soft tint only on the ROI
      // year; milestone vocabulary matches the on-screen audit table.
      const isFinal = tr.classList.contains('final-row');
      const rowBg   = isRoi ? C.acctTint : isBatt ? C.greenTint : '#ffffff';

      let cellsHTML = '';
      tds.forEach((td, ci) => {
        const isYearCol = ci === 0;
        const isCumPos  = (td.className || '').indexOf('cum-pos') !== -1;
        const cellColor = isCumPos ? C.green : C.ink;
        const fw   = isYearCol || isCumPos || isFinal ? '700' : '400';
        const al   = isYearCol ? 'left' : 'right';
        const topRule = isFinal ? `border-top:2px solid ${C.ink};` : '';
        const phaseRule = tr.classList.contains('phase-end') ? `border-bottom:2px solid ${C.border};` : `border-bottom:1px solid #F5F6F8;`;
        // Strip hover/tooltip spans; convert ATAP marker to readable label
        let txt = td.innerHTML
          .replace(/<span[^>]*title="ATAP export credit period[^"]*"[^>]*>.*?<\/span>/gi,
            ci === 4 ? '<span style="font-size:14px;font-weight:600;color:#8C95A2;font-style:italic;">ATAP ended</span>' : '')
          .replace(/title="[^"]*"/gi, '');

        cellsHTML += `<td style="text-align:${al};font-weight:${fw};color:${cellColor};background:${rowBg};${topRule}${phaseRule}padding:5px 9px;font-size:17px;white-space:nowrap;vertical-align:middle;font-variant-numeric:tabular-nums;">${txt}</td>`;
      });
      rowsHTML += `<tr>${cellsHTML}</tr>`;
    });

    // ── tfoot ─────────────────────────────────────────────────────────────
    let totalsHTML = '';
    const liveTfoot = liveTable?.querySelector('tfoot');
    if (liveTfoot) {
      const ftds = Array.from(liveTfoot.querySelectorAll('td'));
      let ftCells = '';
      ftds.forEach((td, ci) => {
        const isYearCol = ci === 0;
        const al  = isYearCol ? 'left' : 'right';
        const fs  = isYearCol ? 'font-size:11px;letter-spacing:0.08em;text-transform:uppercase;color:' + C.inkMute : 'font-size:17px;color:' + C.ink;
        ftCells += `<td style="text-align:${al};padding:7px 9px;${fs};font-weight:800;background:#fff;border-top:3px double ${C.ink};white-space:nowrap;font-variant-numeric:tabular-nums;">${td.innerHTML}</td>`;
      });
      totalsHTML = `<tr>${ftCells}</tr>`;
    }

    // ── Summary panel rows ─────────────────────────────────────────────────
    const summRows = [
      ['System Cost',              `RM ${fmtN(s.sysCost, 2)}`],
      ['Return of Investment',     s.paybackYears !== null ? `${fmtN(s.paybackYears,2)} years` : '> 25 years'],
      ['Internal Rate of Return',  s.irr !== undefined ? `${fmtN(s.irr*100,2)} %` : '—'],
      ['Cumulative Yield in RM<br>over 25 years', `RM ${fmtN(s.cumulativeYield, 2)}`],
      ['Monthly Energy Yield',     `${fmtN(s.monthlyYield/1000, 2)} MWh`],
      ['Annual Energy Yield',      `${fmtN(s.year1Generation/1000, 0)} MWh`],
      ['Peak Sun Hours per Day',   `${fmtN(s.psh,2)} hrs`],
      ['Estimated Monthly Savings',`RM ${fmtN(s.monthlySavingY1, 2)}`],
      ['Estimated Yearly Savings', `RM ${fmtN(s.annualSavingY1, 2)}`],
      ['Roof Area Required',       `${fmtN(s.roofAreaPerPanel,2)} m²/panel<br><span style="font-size:13px;color:${C.inkMute};">≈ ${fmtN(s.totalRoofArea,0)} m² total (${s.numPanels2} panels)</span>`],
      ['CO₂ Offset / Year',        `~${fmtN(s.co2PerYear,2)} t CO₂/yr`],
    ];
    summRows.push(['Net Profit<br>After Investment', `<span style="color:${C.green};">RM ${fmtN(s.cumulativeYield - s.sysCost, 2)}</span>`]);
    const summRowsHTML = summRows.map(([lbl,val],i) => `
      <tr style="border-bottom:1px solid #FBE6D6;background:${C.acctTint};${lbl.indexOf('Net Profit')===0 ? 'border-top:2px solid '+C.ink+';' : ''}">
        <td style="padding:6px 12px;font-size:13px;color:${C.inkMute};line-height:1.35;width:46%;text-transform:uppercase;font-weight:700;letter-spacing:0.05em;">${lbl}</td>
        <td style="padding:6px 12px;font-size:16px;font-weight:700;color:${C.ink};white-space:nowrap;font-variant-numeric:tabular-nums;text-align:right;">${val}</td>
      </tr>`).join('') + `
      <tr style="background:${C.acctTint};border-top:2px solid ${C.ink};">
        <td style="padding:6px 12px;font-size:13px;color:${C.ink};text-transform:uppercase;font-weight:700;letter-spacing:0.05em;line-height:1.35;">Annual Consumption<br>Covered by Solar</td>
        <td style="padding:6px 12px;font-size:26px;font-weight:800;color:${C.accent};font-family:'Plus Jakarta Sans',system-ui,sans-serif;letter-spacing:-0.02em;text-align:right;">${fmtN(s.coverage*100,1)}%</td>
      </tr>`;

    // ── Remarks ────────────────────────────────────────────────────────────
    const rmkInc    = document.getElementById('rmkIncrease')?.textContent || '10';
    const rmkStep   = document.getElementById('rmkStep')?.textContent    || '3';
    const rmkTariff = document.getElementById('rmkTariff')?.textContent  || '0.365';
    const rmkSC     = document.getElementById('rmkSelfCons')?.textContent || '80';
    const org       = document.getElementById('orgName')?.value    || '';
    const projName  = document.getElementById('projectName')?.value || '';
    const prepared  = document.getElementById('preparedBy')?.value  || '';

    // ── Build 1920×1080 zone ───────────────────────────────────────────────
    const zone = document.createElement('div');
    zone.style.cssText = [
      'position:fixed','left:-9999px','top:0',
      'width:1920px','height:1080px',
      'background:#fff',
      "font-family:'Inter',system-ui,sans-serif",
      'overflow:hidden',
      'display:flex','flex-direction:row',   // ← full-width 2-col, no separate header
      `padding:28px 36px 22px`,
      'box-sizing:border-box',
      'gap:24px',
      'z-index:-1',
    ].join(';');

    zone.innerHTML = `
      <!-- ══════ LEFT PANEL ══════ -->
      <div style="width:430px;flex-shrink:0;display:flex;flex-direction:column;gap:0;overflow:hidden;">

        <!-- Title block -->
        <div style="flex-shrink:0;padding-bottom:14px;border-bottom:1px solid ${C.border};">
          <div style="font-family:'Plus Jakarta Sans',system-ui,sans-serif;font-size:30px;font-weight:800;color:${C.ink};line-height:1;letter-spacing:-0.025em;">The <em style="color:${C.accent};font-style:italic;">Numbers</em> &mdash;</div>
          <div style="font-family:'Plus Jakarta Sans',system-ui,sans-serif;font-size:30px;font-weight:800;color:${C.ink};line-height:1.05;letter-spacing:-0.025em;margin-bottom:8px;">25-Year Audit Table</div>
          ${org||projName ? `<div style="font-size:12px;color:${C.inkMute};letter-spacing:0.05em;text-transform:uppercase;margin-bottom:4px;">${[org,projName].filter(Boolean).join(' · ')}</div>` : ''}
          ${prepared ? `<div style="font-size:11px;color:${C.inkMute};">Prepared ${prepared}</div>` : ''}
        </div>

        <!-- System size -->
        <div style="padding:10px 0;flex-shrink:0;margin-top:4px;margin-bottom:8px;border-bottom:1px solid ${C.border};">
          <div style="font-size:11px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:${C.inkMute};margin-bottom:3px;">System Size</div>
          <div style="font-family:'Plus Jakarta Sans',system-ui,sans-serif;font-size:22px;font-weight:800;color:${C.ink};line-height:1;letter-spacing:-0.01em;">${fmtN(s.kwp,2)} kWp${s.kwac > 0 ? ` <span style="color:${C.inkMute};font-weight:600;font-size:16px;">/ ${fmtN(s.kwac,0)} kWac</span>` : ''}</div>
        </div>

        <!-- Summary table -->
        <div style="flex:1;min-height:0;overflow:hidden;display:flex;flex-direction:column;">
          <table style="width:100%;border-collapse:collapse;font-size:15px;flex-shrink:0;">
            <thead>
              <tr style="background:#fff;">
                <th colspan="2" style="padding:8px 12px;font-size:11px;font-weight:700;letter-spacing:0.14em;text-transform:uppercase;color:${C.inkMute};text-align:left;border-bottom:2px solid ${C.accent};"><span style="color:#C4CAD2;font-weight:400;">&mdash;</span> Summary</th>
              </tr>
            </thead>
            <tbody>${summRowsHTML}</tbody>
          </table>
          <!-- Projection methodology -->
          <div style="margin-top:12px;flex-shrink:0;">
            <div style="font-size:11px;font-weight:700;letter-spacing:0.10em;text-transform:uppercase;color:${C.inkMute};padding-bottom:5px;border-bottom:1px solid ${C.border};margin-bottom:6px;">Projection Methodology</div>
            <div style="font-size:12.5px;color:${C.inkMute};line-height:1.7;">
              Tariff escalation: <strong style="color:${C.ink};font-weight:600;">${rmkInc} every ${rmkStep} years</strong><br>
              Base electricity tariff: <strong style="color:${C.ink};font-weight:600;">RM ${rmkTariff}/kWh (Year 1)</strong><br>
              Solar self-consumption: <strong style="color:${C.ink};font-weight:600;">${rmkSC}</strong><br>
              Panel degradation: <strong style="color:${C.ink};font-weight:600;">${document.getElementById('rmkDeg')?.textContent || '0.55'}% per year</strong><br>
              Export credit: <strong style="color:${C.ink};font-weight:600;">Solar ATAP, years 1&ndash;10 (&sect;13)</strong>
            </div>
          </div>
        </div>
      </div>

      <!-- ══════ RIGHT PANEL: Years table ══════ -->
      <div style="flex:1;min-width:0;overflow:hidden;display:flex;flex-direction:column;border-left:1px solid ${C.border};padding-left:24px;">
        <div style="font-size:11px;font-weight:700;letter-spacing:0.14em;text-transform:uppercase;color:${C.inkMute};margin-bottom:8px;flex-shrink:0;"><span style="color:#C4CAD2;font-weight:400;">&mdash;</span> Year-by-Year Projection</div>
        <table style="width:100%;border-collapse:collapse;font-size:17px;font-variant-numeric:tabular-nums;table-layout:fixed;flex:1;">
          <colgroup>
            <col style="width:6%">
            <col style="width:13%">
            <col style="width:10.5%">
            <col style="width:13.5%">
            <col style="width:15%">
            <col style="width:13%">
            <col style="width:10%">
            <col style="width:14%">
          </colgroup>
          <thead>
            <tr style="background:#fff;">
              <th style="padding:7px 8px;color:${C.inkMute};font-size:11px;font-weight:700;letter-spacing:0.08em;text-transform:uppercase;text-align:left;border-bottom:2px solid ${C.accent};line-height:1.3;">Year</th>
              <th style="padding:7px 8px;color:${C.inkMute};font-size:11px;font-weight:700;letter-spacing:0.06em;text-transform:uppercase;text-align:right;border-bottom:2px solid ${C.accent};line-height:1.3;">PV Energy<br>Generation<br>(kWh/year)</th>
              <th style="padding:7px 8px;color:${C.inkMute};font-size:11px;font-weight:700;letter-spacing:0.06em;text-transform:uppercase;text-align:right;border-bottom:2px solid ${C.accent};line-height:1.3;">Electricity<br>Tariff<br>(RM/kWh)</th>
              <th style="padding:7px 8px;color:${C.inkMute};font-size:11px;font-weight:700;letter-spacing:0.06em;text-transform:uppercase;text-align:right;border-bottom:2px solid ${C.accent};line-height:1.3;">Self-Consumption<br>Saving (RM)</th>
              <th style="padding:7px 8px;color:${C.inkMute};font-size:11px;font-weight:700;letter-spacing:0.06em;text-transform:uppercase;text-align:right;border-bottom:2px solid ${C.accent};line-height:1.3;">ATAP Solar<br>Export Credit (RM)<br><span style="font-size:9px;font-weight:400;opacity:0.8;">${nemRateLabel}</span></th>
              <th style="padding:7px 8px;color:${C.inkMute};font-size:11px;font-weight:700;letter-spacing:0.06em;text-transform:uppercase;text-align:right;border-bottom:2px solid ${C.accent};line-height:1.3;">Total Saving<br>(RM)</th>
              <th style="padding:7px 8px;color:${C.inkMute};font-size:11px;font-weight:700;letter-spacing:0.06em;text-transform:uppercase;text-align:right;border-bottom:2px solid ${C.accent};line-height:1.3;">O&M<br>(RM)</th>
              <th style="padding:7px 8px;color:${C.inkMute};font-size:11px;font-weight:700;letter-spacing:0.06em;text-transform:uppercase;text-align:right;border-bottom:2px solid ${C.accent};line-height:1.3;">Accumulated<br>Saving (RM)</th>
            </tr>
          </thead>
          <tbody>${rowsHTML}</tbody>
          <tfoot>${totalsHTML}</tfoot>
        </table>
        <div style="font-size:12px;color:${C.inkMute};margin-top:8px;flex-shrink:0;"><span style="color:${C.green};">&#9679;</span> green figures mark the years after your RM ${fmtI(s.sysCost)} investment has fully paid for itself</div>
      </div>`;

    document.body.appendChild(zone);
    await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(() => setTimeout(r, 250))));

    const canvas = await html2canvas(zone, {
      scale: 3, useCORS: true, allowTaint: false,
      backgroundColor: '#ffffff', logging: false,
      width: 1920, height: 1080,
      windowWidth: 1920, windowHeight: 1080,
    });
    document.body.removeChild(zone);

    if (canvas.width === 0 || canvas.height === 0) throw new Error('html2canvas returned empty canvas');

    const dataUrl = canvas.toDataURL('image/png');
    if (capImg) { capImg.src = dataUrl; capImg.style.display = 'block'; }
    if (capPH)  capPH.style.display = 'none';

  } catch(e) {
    console.error('pbCaptureProjectedSavingsTable:', e);
    if (capPH) capPH.innerHTML = '<div style="display:flex;flex-direction:column;align-items:center;gap:10px;padding:20px;"><div style="font-size:11px;color:var(--ink-mute);text-transform:uppercase;letter-spacing:0.08em;">Capture failed — try again</div><button onclick="pbCaptureProjectedSavings()" style="padding:8px 18px;background:var(--accent);color:#fff;border:none;font-family:var(--f-body);font-size:10px;font-weight:700;letter-spacing:0.08em;text-transform:uppercase;cursor:pointer;">↻ Try Again</button></div>';
  }
}

async function pbCaptureLifetimeValue() {
  const s      = window._lastSummary;
  const capImg = document.getElementById('pb-s10-capture');
  const capPH  = document.getElementById('pb-s10-placeholder');

  if (!s) {
    alert('Please run Calculate in the FPT tab first, then return here.');
    return;
  }
  if (capPH) capPH.innerHTML = '<div style="font-size:11px;color:var(--ink-mute);letter-spacing:0.10em;text-transform:uppercase;padding:20px;">⏳ Rendering…</div>';

  try {
    // Lifetime Value slide = the merged Value zone (off-screen at body level)
    if (typeof renderVerdictZone === 'function') renderVerdictZone(s);
    await new Promise(r => setTimeout(r, 400));

    const zone = document.getElementById('verdict-export-zone');
    if (!zone) throw new Error('verdict-export-zone not found');

    const canvas = await html2canvas(zone, {
      scale: 3, useCORS: false, allowTaint: true,
      backgroundColor: '#ffffff', logging: false,
      width: 960, height: 425, windowWidth: 960, windowHeight: 425,
    });
    if (!canvas || canvas.width === 0) throw new Error('html2canvas returned empty canvas');

    const dataUrl = canvas.toDataURL('image/png');
    if (capImg) { capImg.src = dataUrl; capImg.style.display = 'block'; }
    if (capPH)  capPH.style.display = 'none';

  } catch(e) {
    console.error('pbCaptureLifetimeValue:', e);
    if (capPH) capPH.innerHTML = '<div style="display:flex;flex-direction:column;align-items:center;gap:10px;padding:20px;color:var(--ink-mute);"><div style="font-size:11px;text-transform:uppercase;letter-spacing:0.08em;">Capture failed — try again</div><button onclick="pbCaptureLifetimeValue()" style="padding:8px 18px;background:var(--accent);color:#fff;border:none;font-family:var(--f-body);font-size:10px;font-weight:700;letter-spacing:0.08em;text-transform:uppercase;cursor:pointer;">↻ Try Again</button></div>';
  }
}
function pbSet(id, val) {
  const el = document.getElementById(id);
  if (el) el.textContent = val;
}
function pbSetInput(id, val) {
  const el = document.getElementById(id);
  if (el) el.value = val;
}

// ── Type Toggle ───────────────────────────────────────────────
// Timeline week labels differ by segment — C&I approvals take longer
function pbUpdateTimelineLabels() {
  const isCom = pbState.type === 'commercial';
  const labels = isCom
    ? ['Week 1', 'Week 2', 'Week 3–12', 'Week 13–25', 'Week 26', 'Ongoing']
    : ['Week 1', 'Week 2', 'Week 3–6', 'Week 7–10', 'Week 11', 'Week 12'];
  labels.forEach((w, i) => { const el = document.getElementById('pb-tl-w' + (i + 1)); if (el) el.textContent = w; });
  const sub = document.getElementById('pb-tl-sub');
  if (sub) sub.textContent = isCom
    ? 'Indicative milestones — typical commercial duration 13 to 26 weeks. Subject to SEDA / TNB approval timelines and site conditions.'
    : 'Indicative milestones — typical residential duration up to 12 weeks. Subject to SEDA / TNB approval timelines and site conditions.';
}

function pbSetType(type) {
  const wasCom = pbState.type === 'commercial';
  pbState.type = type;
  const nowCom = type === 'commercial';
  if (wasCom !== nowCom) {
    const s4img = document.getElementById('pb-s4-capture');
    const s4ph  = document.getElementById('pb-s4-placeholder');
    if (s4img) { s4img.src = ''; s4img.style.display = 'none'; }
    if (s4ph)  s4ph.style.display = 'flex';
  }
  pbUpdateTimelineLabels();
  if (typeof pbFinApplyMode === 'function') pbFinApplyMode(); // financing slide: 3 boxes (res) vs 2 (com)
  const isRes = type === 'residential';
  const isCom = type === 'commercial';
  // Highlight active button
  document.getElementById('pb-btn-res').className     = 'pb-type-btn res' + (isRes      ? ' active' : '');
  document.getElementById('pb-btn-com').className     = 'pb-type-btn com' + (isCom      ? ' active' : '');
  // Show/hide commercial-only fields
  const comFields = document.getElementById('pb-com-fields');
  if (comFields) comFields.style.display = isCom ? 'flex' : 'none';
  // Show Solar Incentives tab for residential types only
  const incTab = document.getElementById('pbtab-incentives');
  if (incTab) incTab.style.display = isRes ? '' : 'none';

  // Show Roof Layout tab for residential types only
  const rlTab = document.getElementById('pbtab-rooflayout');
  if (rlTab) rlTab.style.display = isRes ? '' : 'none';

  if (!isRes && ['incentives','rooflayout'].includes(pbState.currentSlide)) {
    pbShowSlide('cover');
  }

  // System tab hosts both: residential package controls vs commercial BESS toggle
  const pkgWrap = document.getElementById('pb-syspkg-res');
  if (pkgWrap) pkgWrap.style.display = isRes ? 'flex' : 'none';
  const comBessWrap = document.getElementById('pb-syspkg-com');
  if (comBessWrap) comBessWrap.style.display = isRes ? 'none' : 'flex';
  const sizingExtras = document.getElementById('pb-sizing-res-extras');
  if (sizingExtras) sizingExtras.style.display = isRes ? 'contents' : 'none';
  const sizingPkgLbl = document.getElementById('pb-sizing-pkg-label');
  if (sizingPkgLbl) sizingPkgLbl.style.display = isRes ? '' : 'none';

  // Show commercial-only tabs and mgr rows
  document.querySelectorAll('.pb-com-only').forEach(el => {
    el.style.display = isCom ? '' : 'none';
  });
  // …and hide residential-only content in commercial mode (doc lists etc.)
  document.querySelectorAll('.pb-res-only').forEach(el => {
    el.style.display = isRes ? 'flex' : 'none';
  });
  // FAQ header wording follows the audience
  const faqWho = document.getElementById('pb-faq-title-who');
  if (faqWho) faqWho.textContent = isCom
    ? 'Things businesses commonly ask before making the switch'
    : 'Things homeowners commonly ask before making the switch';
  // Hide the residential incentives row in manager when commercial is active
  const incMgr = document.getElementById('pbmgr-incentives');
  if (incMgr) incMgr.style.display = isRes ? '' : 'none';

  // Hide the residential roof layout row in manager when commercial is active
  const rlMgr = document.getElementById('pbmgr-rooflayout');
  if (rlMgr) rlMgr.style.display = isRes ? '' : 'none';

  // If switching away from commercial and current slide is commercial-only, go to cover
  if (!isCom && ['exsummary','roofplan','govincentives'].includes(pbState.currentSlide)) {
    pbShowSlide('cover');
  }
  if (typeof pbRenumberTabs === 'function') pbRenumberTabs();
  pbUpdate();
}

// ── Slide selector ────────────────────────────────────────────
const SLIDE_LABELS = {
  cover: 'Cover Page',
  aboutus: 'About Us',
  incentives: 'Solar Incentives',
  rooflayout: 'Roof Layout',
  exsummary: 'Executive Summary',
  roofplan: 'Roof Plan',
  equipment: 'Equipment Packages',
  investment: '25-Year Audit Table',
  milestone: '10-Year Strategic Milestone',
  lifetime: 'Lifetime Value Analysis',
  govincentives: 'Government Incentives',
  scope: 'Scope of Work',
  timeline: 'Project Timeline',
  warranty: 'Warranty & Service',
  financing: 'Financing Options',
  documents: 'Supporting Documents',
  faq: 'FAQ',
  finalcover: 'Final Cover'
};
// ── Scale proposal slide to always fit the preview container ──
function scaleProposalSlide() {
  // Size the shell to the real space below it (the static calc(100vh-120px)
  // predates the workflow stepper and now overshoots the viewport bottom).
  const shell = document.querySelector('#pane-proposal .pb-shell');
  if (shell) {
    const top = shell.getBoundingClientRect().top;
    if (top > 0) shell.style.height = Math.max(420, window.innerHeight - top - 14) + 'px';
  }

  const activePane = document.querySelector('#pane-proposal .pb-slide-pane.active');
  if (!activePane) return;

  // Directly select the card using the active proposal state
  let card = null;
  if (activePane.id === 'pbpane-equipment') {
    const isCom = pbState.type === 'commercial';
    card = document.getElementById(isCom ? 'pb-s11-commercial' : 'pb-s11');
  }
  if (!card) {
    card = activePane.querySelector('.pb-card') || activePane;
  }

  const wrapper = card.closest('.pb-slide-wrapper');
  if (!wrapper) return;

  // ── Use CSS zoom, NOT transform:scale ────────────────────────────────────
  // transform:scale leaves the 960 px layout box unchanged → wrapper.overflow:hidden
  // clips the card content at the edges. CSS zoom shrinks BOTH the visual AND the
  // layout box, so the card can never overflow the wrapper.
  const breathe = 20;  // px gap between card visual edge and pane boundary
  const pad     = 40;  // total extra space consumed from available area

  const availW = wrapper.clientWidth  - pad - breathe * 2;
  const availH = wrapper.clientHeight - pad - breathe * 2;

  if (availW <= 0 || availH <= 0) return;

  const isLand = card.classList.contains('pb-card-land');
  const nativeW = isLand ? 960 : 560;
  const nativeH = isLand ? 540 : 792;

  // Contain-fit, never upscale past 1
  const scale = Math.min(1.0, Math.min(availW / nativeW, availH / nativeH));

  // Apply zoom (shrinks layout box + visual together)
  // Clear any lingering transform from previous code or global CSS,
  // and any capture-time overrides that an interrupted export left behind
  card.style.zoom            = scale;
  card.style.transform       = 'none';
  card.style.transformOrigin = '';
  card.style.flexShrink      = '';
  wrapper.style.overflow     = '';
  const paneOf = card.closest('.pb-slide-pane');
  if (paneOf) paneOf.style.overflow = '';

  // Pane = card layout footprint + breathing room on each side
  // Because zoom already shrank the layout box to nativeW*scale,
  // the card NEVER overflows its pane.
  activePane.style.width  = `${nativeW * scale + breathe * 2}px`;
  activePane.style.height = `${nativeH * scale + breathe * 2}px`;
}
// Hide the right-edge fade when the slide strip is scrolled to the end
function pbUpdateStripFade() {
  const strip = document.getElementById('pb-slide-strip');
  const wrap  = strip ? strip.parentElement : null;
  if (!strip || !wrap) return;
  const atEnd = strip.scrollLeft + strip.clientWidth >= strip.scrollWidth - 4;
  wrap.classList.toggle('at-end', atEnd);
}
document.addEventListener('DOMContentLoaded', function() {
  const strip = document.getElementById('pb-slide-strip');
  if (strip) {
    strip.addEventListener('scroll', pbUpdateStripFade, { passive: true });
    pbUpdateStripFade();
  }
});

function pbShowSlide(name) {
  pbState.currentSlide = name;
  document.querySelectorAll('#pane-proposal .pb-slide-tab').forEach(t => t.classList.remove('active'));
  document.querySelectorAll('#pane-proposal .pb-slide-pane').forEach(p => p.classList.remove('active'));
  const tab  = document.getElementById('pbtab-' + name);
  const pane = document.getElementById('pbpane-' + name);
  if (tab)  tab.classList.add('active');
  if (pane) pane.classList.add('active');
  if (tab && tab.scrollIntoView) tab.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  if (typeof pbUpdateStripFade === 'function') pbUpdateStripFade();
  const lbl = document.getElementById('pb-slide-label');
  if (lbl) {
    const tabNumEl = tab ? tab.querySelector('.pb-tab-num') : null;
    const tabNum = tabNumEl ? tabNumEl.textContent.trim() : '';
    const cleanLabel = SLIDE_LABELS[name] || name;
    if (tabNum !== '') {
      lbl.textContent = `Slide ${tabNum} — ${cleanLabel}`;
    } else {
      lbl.textContent = cleanLabel;
    }
  }

  // Dynamically scale slide on activation
  scaleProposalSlide();

  // One-way link: slide change → suggest relevant control tab
  const ctrlTarget = SLIDE_TO_CTRL[name];
  if (ctrlTarget) pbSwitchCtrlTab(ctrlTarget);
  // Auto-capture when navigating to Projected Savings
  if (name === 'investment' && window._lastSummary) {
    setTimeout(pbCaptureProjectedSavings, 200);
  }
  if (name === 'lifetime' && window._lastSummary) {
    setTimeout(pbCaptureLifetimeValue, 200);
  }
}

// ── Image uploads ─────────────────────────────────────────────
// ── Baked-in assets (logo + cover hardcoded — no upload needed) ──
const PB_BAKED_LOGO  = 'data:image/svg+xml;base64,PHN2ZyB4bWxucz0iaHR0cDovL3d3dy53My5vcmcvMjAwMC9zdmciIHZpZXdCb3g9IjAgMCA2NDAgMjQwIiBmb250LWZhbWlseT0iJ0hlbHZldGljYSBOZXVlJyxBcmlhbCxzYW5zLXNlcmlmIj4KICA8ZyB0cmFuc2Zvcm09InRyYW5zbGF0ZSgxMjAsMTIwKSI+CiAgICA8Y2lyY2xlIHI9IjM2IiBmaWxsPSIjRjM3MDIxIi8+CiAgICA8ZyBzdHJva2U9IiNGMzcwMjEiIHN0cm9rZS13aWR0aD0iNyIgc3Ryb2tlLWxpbmVjYXA9InJvdW5kIj4KICAgICAgPGxpbmUgeDE9IjAiIHkxPSItNTQiIHgyPSIwIiB5Mj0iLTc0Ii8+CiAgICAgIDxsaW5lIHgxPSIzOCIgeTE9Ii0zOCIgeDI9IjUyIiB5Mj0iLTUyIi8+CiAgICAgIDxsaW5lIHgxPSI1NCIgeTE9IjAiIHgyPSI3NCIgeTI9IjAiLz4KICAgICAgPGxpbmUgeDE9IjM4IiB5MT0iMzgiIHgyPSI1MiIgeTI9IjUyIi8+CiAgICAgIDxsaW5lIHgxPSIwIiB5MT0iNTQiIHgyPSIwIiB5Mj0iNzQiLz4KICAgICAgPGxpbmUgeDE9Ii0zOCIgeTE9IjM4IiB4Mj0iLTUyIiB5Mj0iNTIiLz4KICAgICAgPGxpbmUgeDE9Ii01NCIgeTE9IjAiIHgyPSItNzQiIHkyPSIwIi8+CiAgICAgIDxsaW5lIHgxPSItMzgiIHkxPSItMzgiIHgyPSItNTIiIHkyPSItNTIiLz4KICAgIDwvZz4KICA8L2c+CiAgPHRleHQgeD0iMjEyIiB5PSIxMjYiIGZvbnQtc2l6ZT0iOTAiIGZvbnQtd2VpZ2h0PSI4MDAiIGxldHRlci1zcGFjaW5nPSItMiIgZmlsbD0iI0ZGRkZGRiI+U09MPHRzcGFuIGZpbGw9IiNGMzcwMjEiPkFSPC90c3Bhbj48L3RleHQ+CiAgPHRleHQgeD0iMjE1IiB5PSIxNzYiIGZvbnQtc2l6ZT0iMjQiIGZvbnQtd2VpZ2h0PSI2MDAiIGxldHRlci1zcGFjaW5nPSI1IiBmaWxsPSJyZ2JhKDI1NSwyNTUsMjU1LDAuNzIpIj5DTEVBTiBFTkVSR1ksIFNJTVBMWTwvdGV4dD4KPC9zdmc+Cg==';
const PB_BAKED_COVER = 'data:image/webp;base64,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';
const PB_BAKED_COVER_COM = 'data:image/webp;base64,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';
const PB_PERSIST_KEYS = {}; // logo+cover are baked; only site/roof/building use localStorage

// ── Persist inputs to localStorage ──
function pbPersistInputs() {
    try { const v=document.getElementById('pb-clientName'); if(v && v.value) localStorage.setItem('lumi_pb-clientName',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-address'); if(v && v.value) localStorage.setItem('lumi_pb-address',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-preparedBy'); if(v && v.value) localStorage.setItem('lumi_pb-preparedBy',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-date'); if(v && v.value) localStorage.setItem('lumi_pb-date',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-kwp'); if(v && v.value) localStorage.setItem('lumi_pb-kwp',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-panels'); if(v && v.value) localStorage.setItem('lumi_pb-panels',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-panelW'); if(v && v.value) localStorage.setItem('lumi_pb-panelW',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-billBefore'); if(v && v.value) localStorage.setItem('lumi_pb-billBefore',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-billAfter'); if(v && v.value) localStorage.setItem('lumi_pb-billAfter',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-sysCost'); if(v && v.value) localStorage.setItem('lumi_pb-sysCost',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-taxBenefit'); if(v && v.value) localStorage.setItem('lumi_pb-taxBenefit',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-netCost'); if(v && v.value) localStorage.setItem('lumi_pb-netCost',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-roofArea'); if(v && v.value) localStorage.setItem('lumi_pb-roofArea',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-eq-prem-kwp'); if(v && v.value) localStorage.setItem('lumi_pb-eq-prem-kwp',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-eq-prem-panels-in'); if(v && v.value) localStorage.setItem('lumi_pb-eq-prem-panels-in',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-eq-prem-invqty-in'); if(v && v.value) localStorage.setItem('lumi_pb-eq-prem-invqty-in',v.value); } catch(e) {}
    try {
      const v = document.getElementById('pb-eq-prem-price-in');
      if (v) {
        if (v.value) localStorage.setItem('lumi_pb-eq-prem-price-in', v.value);
        localStorage.setItem('lumi_pb-eq-prem-price-in_manual', v.dataset.manual || '');
      }
    } catch(e) {}
    try { const v=document.getElementById('pb-eq-bess-kwh-in'); if(v && v.value) localStorage.setItem('lumi_pb-eq-bess-kwh-in',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-eq-bess-units-in'); if(v && v.value) localStorage.setItem('lumi_pb-eq-bess-units-in',v.value); } catch(e) {}
    try { const b=document.getElementById('pb-eq-bess-include'); if(b) localStorage.setItem('lumi_pb-eq-bess-include', b.checked ? '1' : '0'); } catch(e) {}
    try {
      const v = document.getElementById('pb-eq-bess-price-in');
      if (v) {
        if (v.value) localStorage.setItem('lumi_pb-eq-bess-price-in', v.value);
        localStorage.setItem('lumi_pb-eq-bess-price-in_manual', v.dataset.manual || '');
      }
    } catch(e) {}
    try { const v=document.getElementById('pb-inverterBrand'); if(v && v.value) localStorage.setItem('lumi_pb-inverterBrand',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-inverterCustom'); if(v) localStorage.setItem('lumi_pb-inverterCustom',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-inverterCustomKwac'); if(v) localStorage.setItem('lumi_pb-inverterCustomKwac',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-inverterCustomQty'); if(v) localStorage.setItem('lumi_pb-inverterCustomQty',v.value); } catch(e) {}
    try { const v=document.getElementById('pb-mountType'); if(v && v.value) localStorage.setItem('lumi_pb-mountType',v.value); } catch(e) {}
}

// ── Restore persisted inputs from localStorage ──
function pbRestoreInputs() {
    // ── Schema migration: drop saved input-defaults that changed between releases so the new
    //    markup default applies. Never touches saved projects ('solar_proposals_history'). ──
    try {
      const LUMI_SCHEMA_VER = 3;
      const stored = parseInt(localStorage.getItem('lumi_schema_ver') || '1', 10);
      if (stored < 3) {
        // BESS add-on default changed (10,500 → 7,600 at-cost → 8,500 customer-facing) — clear stale saved value
        localStorage.removeItem('lumi_pb-eq-bess-price-in');
      }
      localStorage.setItem('lumi_schema_ver', String(LUMI_SCHEMA_VER));
    } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-clientName'); if(sv !== null) { const el=document.getElementById('pb-clientName'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-address'); if(sv !== null) { const el=document.getElementById('pb-address'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-preparedBy'); if(sv !== null) { const el=document.getElementById('pb-preparedBy'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-date'); if(sv !== null) { const el=document.getElementById('pb-date'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-kwp'); if(sv !== null) { const el=document.getElementById('pb-kwp'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-panels'); if(sv !== null) { const el=document.getElementById('pb-panels'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-panelW'); if(sv !== null) { const el=document.getElementById('pb-panelW'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-billBefore'); if(sv !== null) { const el=document.getElementById('pb-billBefore'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-billAfter'); if(sv !== null) { const el=document.getElementById('pb-billAfter'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-sysCost'); if(sv !== null) { const el=document.getElementById('pb-sysCost'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-taxBenefit'); if(sv !== null) { const el=document.getElementById('pb-taxBenefit'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-netCost'); if(sv !== null) { const el=document.getElementById('pb-netCost'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-roofArea'); if(sv !== null) { const el=document.getElementById('pb-roofArea'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-eq-prem-kwp'); if(sv !== null) { const el=document.getElementById('pb-eq-prem-kwp'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-eq-prem-panels-in'); if(sv !== null) { const el=document.getElementById('pb-eq-prem-panels-in'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-eq-prem-invqty-in'); if(sv !== null) { const el=document.getElementById('pb-eq-prem-invqty-in'); if(el) el.value=sv; } } catch(e) {}
    try {
      const sv = localStorage.getItem('lumi_pb-eq-prem-price-in');
      if (sv !== null) {
        const el = document.getElementById('pb-eq-prem-price-in');
        if (el) {
          el.value = sv;
          el.dataset.manual = localStorage.getItem('lumi_pb-eq-prem-price-in_manual') || '';
        }
      }
    } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-eq-bess-kwh-in'); if(sv !== null) { const el=document.getElementById('pb-eq-bess-kwh-in'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-eq-bess-units-in'); if(sv !== null) { const el=document.getElementById('pb-eq-bess-units-in'); if(el) el.value=sv; } } catch(e) {}
    try { const bv=localStorage.getItem('lumi_pb-eq-bess-include'); if(bv !== null) { const el=document.getElementById('pb-eq-bess-include'); if(el) el.checked = bv === '1'; } } catch(e) {}
    try {
      const sv = localStorage.getItem('lumi_pb-eq-bess-price-in');
      if (sv !== null) {
        const el = document.getElementById('pb-eq-bess-price-in');
        if (el) {
          el.value = sv;
          el.dataset.manual = localStorage.getItem('lumi_pb-eq-bess-price-in_manual') || '';
        }
      }
    } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-inverterBrand'); if(sv !== null) { const el=document.getElementById('pb-inverterBrand'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-inverterCustom'); if(sv !== null) { const el=document.getElementById('pb-inverterCustom'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-inverterCustomKwac'); if(sv !== null) { const el=document.getElementById('pb-inverterCustomKwac'); if(el) el.value=sv; } } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-inverterCustomQty'); if(sv !== null) { const el=document.getElementById('pb-inverterCustomQty'); if(el) el.value=sv; } } catch(e) {}
    try { const bs=document.getElementById('pb-inverterBrand'); const cf=document.getElementById('pb-inverterCustomField'); if(bs && cf) cf.style.display = bs.value==='Custom' ? '' : 'none'; } catch(e) {}
    try { const sv=localStorage.getItem('lumi_pb-mountType'); if(sv !== null) { const el=document.getElementById('pb-mountType'); if(el) el.value=sv; } } catch(e) {}
}

function pbTriggerUpload(inputId, zoneId, imgId) {
  const img = document.getElementById(imgId);
  // Only block re-opening when a REAL image is loaded (a data: URI in the src
  // attribute). Note: img.src property resolves ''/removed to the page URL, so
  // we must test the attribute, not the property.
  if (img && (img.getAttribute('src') || '').indexOf('data:') === 0) return;
  const input = document.getElementById(inputId);
  if (input) { input.value = ''; input.click(); } // reset so re-picking the same file still fires onchange
}

function pbLoadImg(input, zoneId, imgId) {
  const file = input.files[0];
  if (!file) return;
  const reader = new FileReader();
  reader.onload = e => {
    const src = e.target.result;
    const img = document.getElementById(imgId);
    if (!img) return;
    img.src = src;
    img.style.display = 'block';
    // Persist logo and cover permanently in this browser
    if (PB_PERSIST_KEYS[imgId]) {
      try { localStorage.setItem(PB_PERSIST_KEYS[imgId], src); } catch(e) {}
    }
    pbUpdate();
  };
  reader.readAsDataURL(file);
}

function pbRemoveImg(evt, zoneId, imgId) {
  evt.stopPropagation();
  const img = document.getElementById(imgId);
  if (img) { img.removeAttribute('src'); img.style.display = 'none'; } // removeAttribute, not src='' (which resolves to the page URL and re-locks the uploader)
  // Clear from localStorage if persistent
  if (PB_PERSIST_KEYS[imgId]) {
    try { localStorage.removeItem(PB_PERSIST_KEYS[imgId]); } catch(e) {}
  }
  // Show zone placeholder content again
  const zone = document.getElementById(zoneId);
  if (zone) {
    zone.querySelectorAll('.puz-icon,.puz-label,.puz-hint').forEach(el => el.style.display = '');
  }
  // Restore slide placeholder if any
  const ph = document.getElementById(imgId + '-ph') || document.getElementById(imgId.replace('-slide', '-ph')) || document.getElementById(imgId.replace('-slide', '') + '-ph');
  if (ph) ph.style.display = '';
  pbUpdate();
}

// ── Panel brand custom field + auto-restore persistent images ──
document.addEventListener('DOMContentLoaded', () => {
  const sel = document.getElementById('pb-panelBrand');
  if (sel) sel.addEventListener('change', () => {
    const cf = document.getElementById('pb-panelBrandCustomField');
    if (cf) cf.style.display = sel.value === 'Custom' ? '' : 'none';
    pbUpdate();
  });
  const inv = document.getElementById('pb-inverterBrand');
  if (inv) inv.addEventListener('change', () => {
    localStorage.setItem('lumi_pb-invManual', '1'); // user chose — stop auto-picking
    const cf = document.getElementById('pb-inverterCustomField');
    if (cf) cf.style.display = inv.value === 'Custom' ? '' : 'none';
    pbUpdate();
  });
  pbRestoreInputs();
  // Sync FPT systemCost to CRM pb-sysCost
  const sysCost = document.getElementById('systemCost');
  const pbSysCost = document.getElementById('pb-sysCost');
  if (sysCost && pbSysCost) {
    if (sysCost.value) pbSysCost.value = sysCost.value; // sync initially
    sysCost.addEventListener('input', () => { pbSysCost.value = sysCost.value; pbUpdate(); });
    sysCost.addEventListener('change', () => { pbSysCost.value = sysCost.value; pbUpdate(); });
  }
  const dateEl = document.getElementById('pb-date');
  if (dateEl) {
    const d = new Date();
    dateEl.value = d.toLocaleDateString('en-MY', { day:'numeric', month:'long', year:'numeric' });
  }
  setTimeout(pbUpdate, 0);

  // Observe slide preview container resize for dynamic, high-performance slide scaling
  setTimeout(scaleProposalSlide, 50); // slight delay to let layout settle
  const slideWrapper = document.querySelector('#pane-proposal .pb-slide-wrapper');
  if (slideWrapper && window.ResizeObserver) {
    let slideRafId;
    new ResizeObserver(() => {
      cancelAnimationFrame(slideRafId);
      slideRafId = requestAnimationFrame(scaleProposalSlide);
    }).observe(slideWrapper);
  } else {
    window.addEventListener('resize', scaleProposalSlide);
  }
});

// ── Sync from Financial Projection ───────────────────────────
function pbSyncFromTool() {
  const s = window._lastSummary;
  const yd = window._lastYearData;

  // Pull raw inputs
  const kwp    = parseFloat(document.getElementById('systemKwp')?.value)  || 0;
  const cost   = parseFloat(document.getElementById('systemCost')?.value) || 0;
  const watt   = parseFloat(document.getElementById('panelWattage')?.value) || 720;

  if (s) {
    pbSetInput('pb-kwp',     s.kwp?.toFixed(2) || 0);
    pbSetInput('pb-panels',  s.numPanels2 || 0);
    pbSetInput('pb-sysCost', Math.round(s.sysCost) || 0);
    pbSetInput('pb-panelW',  watt || 720);
  } else if (kwp > 0) {
    pbSetInput('pb-kwp',  kwp.toFixed(2));
    if (cost > 0) pbSetInput('pb-sysCost', Math.round(cost));
    if (watt > 0) pbSetInput('pb-panelW',  Math.round(watt));
    const nPanels = watt > 0 ? Math.ceil(kwp * 1000 / watt) : 0;
    pbSetInput('pb-panels', nPanels);
  }

  // Bills
  const bills = typeof getBills === 'function' ? getBills() : [];
  const avgBill = bills.length > 0 ? bills.reduce((a,b)=>a+b,0)/bills.length : 0;
  if (s && avgBill > 0) {
    const afterBill = Math.max(0, avgBill - (s.monthlySavingY1 || 0));
    pbSetInput('pb-billBefore', Math.round(avgBill));
    pbSetInput('pb-billAfter',  Math.round(afterBill));
  } else if (avgBill > 0) {
    pbSetInput('pb-billBefore', Math.round(avgBill));
  }

  // CAPEX tax — try to pull from capex section
  if (typeof calculateCapex === 'function') {
    calculateCapex(); // Force calculation of CAPEX values first so we have the latest tax benefit
  }
  const capexCostEl = document.getElementById('capex-cost');
  const capexNetEl  = document.getElementById('capex-net');
  if (capexNetEl && capexNetEl.textContent && capexNetEl.textContent !== 'RM —') {
    const netStr = capexNetEl.textContent.replace(/[^0-9.]/g, '');
    const grossStr = capexCostEl?.textContent.replace(/[^0-9.]/g, '') || '0';
    const net   = parseFloat(netStr) || 0;
    const gross = parseFloat(grossStr) || 0;
    if (net > 0 && gross > 0) {
      pbSetInput('pb-taxBenefit', Math.round(gross - net));
      pbSetInput('pb-netCost',    Math.round(net));
    }
  }

  pbUpdate();

  // Flash feedback
  const btn = document.querySelector('#pane-proposal .pb-ctrl-sync-btn');
  if (btn) {
    const orig = btn.textContent;
    btn.textContent = '✓ Synced!';
    btn.style.background = '#16A34A';
    setTimeout(() => { btn.textContent = orig; btn.style.background = ''; }, 1800);
  }
  // Auto-capture projected savings slide if currently visible
  if (pbState.currentSlide === 'investment') {
    setTimeout(pbCaptureProjectedSavings, 400);
  }
}

// ── Main update function ──────────────────────────────────────
// ── Proposal readiness checklist ─────────────────────────────────────────────
function pbReadinessItems() {
  const val = id => (document.getElementById(id)?.value || '').trim();
  const imgSet = id => { const el = document.getElementById(id); return !!el && (el.getAttribute('src') || '').indexOf('data:') === 0; };
  const isCom = pbState.type === 'commercial';
  const stale = document.getElementById('syncBadge')?.className.includes('sync-stale');

  const items = [
    { ok: !!window._lastSummary, critical: true,
      label: window._lastSummary ? 'FPT calculated' : 'Run Calculate in the FPT tab',
      go: () => switchTab('projection') },
    { ok: !!window._lastSummary && !stale, critical: false,
      label: (!window._lastSummary || !stale) ? 'Numbers in sync with FPT' : 'FPT changed — recalculate',
      go: () => { if (window._lastSummary) { calculate(); pbUpdate(); } else switchTab('projection'); } },
    { ok: !!val('pb-clientName'), critical: true,
      label: val('pb-clientName') ? 'Client name' : 'Client name missing',
      go: () => { pbSwitchCtrlTab('client'); document.getElementById('pb-clientName')?.focus(); } },
    { ok: !!val('pb-address'), critical: false,
      label: val('pb-address') ? 'Site address' : 'Site address missing',
      go: () => { pbSwitchCtrlTab('client'); document.getElementById('pb-address')?.focus(); } },
    { ok: imgSet('pb-img-roofplan'), critical: false,
      label: imgSet('pb-img-roofplan') ? 'Roof plan drawing' : 'Roof plan drawing not uploaded',
      go: () => pbSwitchCtrlTab('images') },
  ];
  if (isCom) {
    items.push({ ok: imgSet('pb-img-gps'), critical: false,
      label: imgSet('pb-img-gps') ? 'GPS / location map (C&I)' : 'GPS / location map not uploaded (C&I)',
      go: () => pbSwitchCtrlTab('images') });
  }
  return items;
}

function pbUpdateReadiness() {
  const list = document.getElementById('pb-ready-list');
  const count = document.getElementById('pb-ready-count');
  if (!list) return;
  const items = pbReadinessItems();
  const done = items.filter(i => i.ok).length;
  if (count) {
    count.textContent = done + ' of ' + items.length + ' ready';
    count.style.color = done === items.length ? '#16A34A' : 'var(--ink-mute)';
  }
  window._pbReadyItems = items;
  list.innerHTML = items.map((it, i) =>
    '<div onclick="window._pbReadyItems[' + i + '].go()" style="display:flex;align-items:center;gap:8px;padding:5px 6px;cursor:' + (it.ok ? 'default' : 'pointer') + ';border-radius:4px;font-size:11px;line-height:1.3;' + (it.ok ? 'color:var(--ink-mute);' : 'color:var(--ink);background:#fff;border:1px solid #ECEEF1;') + '"' + (it.ok ? '' : ' onmouseover="this.style.borderColor=\'var(--accent)\'" onmouseout="this.style.borderColor=\'#ECEEF1\'"') + '>' +
    '<span style="flex-shrink:0;font-size:11px;color:' + (it.ok ? '#16A34A' : (it.critical ? 'var(--accent)' : 'var(--ink-faint)')) + ';">' + (it.ok ? '✓' : '○') + '</span>' +
    '<span style="flex:1;">' + it.label + '</span>' +
    (it.ok ? '' : '<span style="flex-shrink:0;font-size:9px;color:var(--ink-faint);">fix →</span>') +
    '</div>'
  ).join('');
}

// Soft guard: warn (don't block) when exporting with missing items
function pbExportGuard(kind) {
  const items = pbReadinessItems();
  const missing = items.filter(i => !i.ok);
  if (missing.length) {
    const crit = missing.some(i => i.critical);
    const msg = (crit ? 'This proposal is missing required information:\n\n' : 'Heads up — a few items are incomplete:\n\n')
      + missing.map(i => ' • ' + i.label).join('\n')
      + '\n\nExport anyway?';
    if (!confirm(msg)) { pbSwitchCtrlTab('export'); pbUpdateReadiness(); return; }
  }
  return kind === 'pptx' ? exportAllSlidesPPTX() : exportAllSlidesPDF();
}

function pbUpdate() {
  pbPersistInputs();
  const type = pbState.type;
  const isCom      = type === 'commercial';
  
  // Read inputs
  const clientName = document.getElementById('pb-clientName')?.value || 'Client Name';
  const address    = document.getElementById('pb-address')?.value || '—';
  const preparedBy = document.getElementById('pb-preparedBy')?.value || '';
  const date       = document.getElementById('pb-date')?.value || '';
  const kwp        = parseFloat(document.getElementById('pb-kwp')?.value) || 0;
  const panels     = parseInt(document.getElementById('pb-panels')?.value)  || 0;
  const panelW     = parseFloat(document.getElementById('pb-panelW')?.value) || 720;
  // Auto-fill bill before/after from FPT if available
  const _s2 = window._lastSummary;
  if (_s2) {
    const _bills2 = [];
    for (let _i = 1; _i <= 12; _i++) {
      const _el = document.getElementById('bill-' + _i);
      if (_el && _el.value) _bills2.push(parseFloat(_el.value) || 0);
    }
    const _avgBill = _bills2.length ? _bills2.reduce((a,b)=>a+b,0)/_bills2.length : 0;
    const _noB = _avgBill || (_s2.monthlySavingY1 > 0 ? _s2.monthlySavingY1 / Math.max(0.01, _s2.coverage||0.33) : 0);
    const _yesB = Math.max(0, _noB - (_s2.monthlySavingY1 || 0));
    const bbEl = document.getElementById('pb-billBefore');
    const baEl = document.getElementById('pb-billAfter');
    if (bbEl && _noB > 0)  bbEl.value = 'RM ' + Math.round(_noB).toLocaleString('en-MY');
    if (baEl && _yesB > 0) baEl.value = 'RM ' + Math.round(_yesB).toLocaleString('en-MY');
  }
  const billBefore = (() => {
    const _s2 = window._lastSummary;
    if (!_s2) return 0;
    const _bills2 = [];
    for (let _i = 1; _i <= 12; _i++) { const _el = document.getElementById('bill-' + _i); if (_el && _el.value) _bills2.push(parseFloat(_el.value)||0); }
    const _avg = _bills2.length ? _bills2.reduce((a,b)=>a+b,0)/_bills2.length : 0;
    return _avg || (_s2.monthlySavingY1 > 0 ? _s2.monthlySavingY1 / Math.max(0.01, _s2.coverage||0.33) : 0);
  })();
  const billAfter = Math.max(0, billBefore - (window._lastSummary?.monthlySavingY1 || 0));
  const fptSysCostEl = document.getElementById('systemCost');
  const pbSysCostEl = document.getElementById('pb-sysCost');
  if (fptSysCostEl && pbSysCostEl && fptSysCostEl.value) {
    pbSysCostEl.value = fptSysCostEl.value;
  }
  const sysCost    = parseFloat(document.getElementById('pb-sysCost')?.value)    || 0;
  const taxBenefit = parseFloat(document.getElementById('pb-taxBenefit')?.value) || 0;
  const netCost    = parseFloat(document.getElementById('pb-netCost')?.value)    || 0;

  const panelBrandSel = document.getElementById('pb-panelBrand')?.value || '';
  const panelBrand = panelBrandSel === 'Custom'
    ? (document.getElementById('pb-panelBrandCustom')?.value || 'Custom Panel')
    : panelBrandSel;
  const inverterSel = document.getElementById('pb-inverterBrand')?.value || '';
  const inverter = inverterSel === 'Custom'
    ? (document.getElementById('pb-inverterCustom')?.value || 'Custom Inverter')
    : inverterSel;
  const mountType = document.getElementById('pb-mountType')?.value || '—';

  // Pull from _lastSummary if available
  const s = window._lastSummary;
  let monthlySave = billBefore - billAfter;
  let annualSave  = monthlySave * 12;
  let paybackYrs  = sysCost > 0 && annualSave > 0 ? sysCost / annualSave : null;
  let cumulYield  = 0;
  let co2yr       = 0;
  let year1Gen    = 0;

  if (s && s.monthlySavingY1 > 0) {
    monthlySave = s.monthlySavingY1;
    annualSave  = s.annualSavingY1;
    paybackYrs  = s.paybackYears;
    cumulYield  = s.cumulativeYield;
    co2yr       = s.co2PerYear;
    year1Gen    = s.year1Generation;
  } else {
    // Estimate from inputs
    const tariff = parseFloat(document.getElementById('tariff')?.value) || 0.571;
    const psh    = parseFloat(document.getElementById('psh')?.value)    || 3.90;
    const sc     = (parseFloat(document.getElementById('selfConsumption')?.value) || 80) / 100;
    const deg    = (parseFloat(document.getElementById('degradation')?.value) || 0.55) / 100;
    year1Gen     = kwp * psh * 365 * (1 - deg);
    const gef    = parseFloat(document.getElementById('gef')?.value) || 0.000740;
    co2yr        = year1Gen * gef;
    // 25-year rough estimate (5% tariff escalation, 0.55% degradation)
    let cum = -sysCost;
    for (let y = 1; y <= 25; y++) {
      const tariffY = tariff * Math.pow(1.05, Math.floor((y-1)/3));
      const genY    = year1Gen * Math.pow(1 - deg, y - 1);
      cum += genY * sc * tariffY;
    }
    cumulYield = cum;
    if (monthlySave <= 0 && billBefore > 0 && billAfter >= 0) {
      monthlySave = billBefore - billAfter;
      annualSave  = monthlySave * 12;
    }
    if (sysCost > 0 && annualSave > 0) paybackYrs = sysCost / annualSave;
  }

  const save25yr  = cumulYield;
  const billPct   = billBefore > 0 ? Math.round((monthlySave / billBefore) * 100) : 0;
  const trees     = Math.round(co2yr / 0.021);  // ~21kg CO2 per tree/year
  const cars      = (co2yr / 2.4).toFixed(1);    // avg car 2.4 tCO2/yr
  const coalT     = (co2yr / 2.42).toFixed(1);   // EPA bituminous coal
  const co225yr   = (co2yr * 22).toFixed(1);      // rough 25yr with degradation
  const genMWh    = year1Gen > 0 ? (year1Gen / 1000).toFixed(1) : '—';

  const nemType = type === 'commercial' ? 'Non-Domestic (SMP)' : 'Residential (NEM)';
  const typeBadge = type === 'commercial' ? '🏢 COMMERCIAL SOLAR' : '🏠 RESIDENTIAL SOLAR';
  const prepByStr = preparedBy ? 'Prepared by: ' + preparedBy : '';
  const dateStr   = date ? '• ' + date : '';

  // ── Sidebar auto-computed ────────────────────────────────
  pbSetInput('pb-monthlySave', monthlySave > 0 ? 'RM ' + pbFmt(monthlySave, 0) : '—');
  pbSetInput('pb-payback',     paybackYrs !== null ? paybackYrs.toFixed(1) + ' yrs' : '—');
  pbSetInput('pb-save25yr',    save25yr !== 0 ? pbFmtRM(save25yr, 0) : '—');
  pbSetInput('pb-co2yr',       co2yr > 0 ? co2yr.toFixed(2) + ' t' : '—');
  pbSetInput('pb-trees',       trees > 0 ? trees.toString() : '—');

  // ── Cover slide data ─────────────────────────────────────
  const typeMap = {
    residential: { code:'RES', eyebrow:'RESIDENTIAL PROPOSAL', t1:'Residential', t2:'Solar', t3:'Proposal' },
    commercial:  { code:'COM', eyebrow:'COMMERCIAL PROPOSAL',  t1:'Commercial',  t2:'Solar', t3:'Proposal' },
  };
  const tm = typeMap[type] || typeMap.residential;
  const yr = new Date().getFullYear();
  pbSet('pb-s0-type-code', tm.code);
  pbSet('pb-s0-year',      yr);
  pbSet('pb-s0-eyebrow',   tm.eyebrow + ' • ' + yr);
  pbSet('pb-s0-title1',    tm.t1);
  pbSet('pb-s0-title2',    tm.t2);
  pbSet('pb-s0-title3',    tm.t3);
  pbSet('pb-s0-client',    clientName || '—');
  pbSet('pb-s0-prepby',    preparedBy || '—');
  pbSet('pb-s0-date',      date || '—');
  pbSet('pb-s0-address',   address || '—');
  // Cover summary box — pull from _lastSummary if calculated, else fall back to pb-inputs
  const _s = window._lastSummary;
  const coverKwp    = _s?.kwp    || kwp    || 0;
  const coverKwac   = _s?.kwac   || 0;
  const fmtNum = n => n > 0 ? Number(n).toFixed(n % 1 === 0 ? 0 : 2) : '—';
  pbSet('pb-s0-kwp',    fmtNum(coverKwp));
  pbSet('pb-s0-kwac',   fmtNum(coverKwac));
  // Cover background — use baked constant (localStorage can override)
  // Cover image — switch based on all 4 proposal types
  const _t = pbState.type || 'residential';
  const _coverMap = {
    'residential': PB_BAKED_COVER,
    'commercial':  PB_BAKED_COVER_COM,
  };
  let coverSrc = (_coverMap[_t] || PB_BAKED_COVER) || '';
  try {
    const lsCoverKey = 'solar_pb_cover_' + _t;
    const lsCover = localStorage.getItem(lsCoverKey);
    if (lsCover) coverSrc = lsCover;
  } catch(e) {}
  const s0Bg  = document.getElementById('pb-s0-bg');
  const s0BgPH = document.getElementById('pb-s0-bg-placeholder');
  if (s0Bg) {
    if (coverSrc) { s0Bg.src = coverSrc; s0Bg.style.display = 'block'; if (s0BgPH) s0BgPH.style.display = 'none'; }
    else          { s0Bg.src = '';        s0Bg.style.display = 'none';  if (s0BgPH) s0BgPH.style.display = ''; }
  }

  // Logo — large on cover, small on slides 1–4
  // Logo src comes from baked constant; localStorage can still override if present
  let logoSrc = PB_BAKED_LOGO || '';
  try { const lsLogo = localStorage.getItem('solar_pb_logo'); if (lsLogo) logoSrc = lsLogo; } catch(e) {}
  // Cover: large slot
  const s0Logo   = document.getElementById('pb-s0-logo');
  const s0LogoPH = document.getElementById('pb-s0-logo-ph');
  if (s0Logo) {
    if (logoSrc) { s0Logo.src = logoSrc; s0Logo.style.display = 'block'; if (s0LogoPH) s0LogoPH.style.display = 'none'; }
    else         { s0Logo.style.display = 'none';                         if (s0LogoPH) s0LogoPH.style.display = ''; }
  }
  // Milestone slide logo
  var s15Logo = document.getElementById('pb-s15-logo');
  var s15LogoPH = document.getElementById('pb-s15-logo-ph');
  if (s15Logo) {
    if (logoSrc) { s15Logo.src = logoSrc; s15Logo.style.display = 'block'; if (s15LogoPH) s15LogoPH.style.display = 'none'; }
    else         { s15Logo.style.display = 'none';                          if (s15LogoPH) s15LogoPH.style.display = ''; }
  }
  // Slides 1–4 & 13: small slot — show logo, hide fallback text when logo present
  const slideLogoIds = [
    { imgId: 'pb-sincentives-logo', phId: 'pb-sincentives-logo-ph', badgeId: null },
    { imgId: 'pb-s-es-logo', phId: 'pb-s-es-logo-ph', badgeId: null },
    { imgId: 'pb-s7b-logo', phId: 'pb-s7b-logo-ph', badgeId: null },
    { imgId: 'pb-sgovincentives-logo', phId: 'pb-sgovincentives-logo-ph', badgeId: 'pb-sgovincentives-logo-badge' },
    { imgId: 'pb-s13-logo', phId: 'pb-s13-logo-ph', badgeId: 'pb-s13-logo-badge' },
    { imgId: 'pb-s18-logo', phId: 'pb-s18-logo-ph', badgeId: null }
  ];
  slideLogoIds.forEach(logo => {
    const img   = document.getElementById(logo.imgId);
    const ph    = document.getElementById(logo.phId);
    const badge = logo.badgeId ? document.getElementById(logo.badgeId) : null;
    if (!img) return;
    if (logoSrc) {
      img.src = logoSrc;
      if (badge) { badge.style.display = ''; }          // light-bg: show badge wrapper
      else        { img.style.display = 'block'; }      // dark-bg: show img directly
      if (ph) ph.style.display = 'none';
    } else {
      if (badge) { badge.style.display = 'none'; }
      else        { img.style.display = 'none'; }
      if (ph) ph.style.display = '';
    }
  });

  // ── Slide 3: Roof Layout ────────────────────────────────────
  const kwpVal     = parseFloat(document.getElementById('pb-kwp')?.value) || (window._lastSummary?.kwp || 0);
  // System Capacity (AC): pull from FPT _lastSummary.kwac, fallback to kwp × 0.97
  const _fptKwac   = window._lastSummary?.kwac || 0;
  const _fptKwp    = window._lastSummary?.kwp  || kwpVal;
  const kwpAC      = _fptKwac > 0
    ? _fptKwac.toFixed(2) + ' kWac'
    : (kwpVal > 0 ? (kwpVal * 0.97).toFixed(2) + ' kWac' : '—');
  // Roof area: auto-calc from FPT (2.70 m²/panel × numPanels), fallback to static label
  const _fptPanels      = window._lastSummary?.numPanels2 || 0;
  const _fptRoofPerPanel = window._lastSummary?.roofAreaPerPanel || 2.70;
  const roofAreaVal = _fptPanels > 0
    ? _fptRoofPerPanel.toFixed(2) + ' m²/panel · ~' + Math.round(_fptPanels * _fptRoofPerPanel) + ' m² total (' + _fptPanels + ' panels)'
    : '2.70 m² / panel';
  const progFrameMap = { residential: '12 weeks', commercial: '26 weeks' };
  const progFrame   = progFrameMap[type] || '—';
  const nemTypeRL   = 'Grid-Tied PV';
  const yieldVal    = s?.year1Generation ? pbFmt(Math.round(s.year1Generation)) + ' kWh/yr' : '—';
  const co2Val      = s?.co2PerYear ? s.co2PerYear.toFixed(2) + ' tonnes' : (co2yr > 0 ? co2yr.toFixed(2) + ' tonnes' : '—');
  const paybackVal  = paybackYrs !== null ? paybackYrs.toFixed(1) + ' years' : '—';
  pbSet('pb-s7-kwp',      kwpVal > 0 ? kwpVal.toFixed(2) + ' kWp' : '—');
  pbSet('pb-s7-kwpac',    kwpAC);
  // Keep equipment kWac inputs in sync with FPT
  const _kwacRaw = _fptKwac > 0 ? _fptKwac : (kwpVal * 0.97);
  const _kwacDisp = parseFloat(_kwacRaw.toFixed ? _kwacRaw.toFixed(2) : _kwacRaw);
  const _premKwacEl = document.getElementById('pb-eq-prem-kwac');
  if (_premKwacEl && _kwacDisp > 0) _premKwacEl.value = _kwacDisp;
  pbSet('pb-s7-nemtype',  nemTypeRL);
  pbSet('pb-s7-roofarea', roofAreaVal);
  pbSet('pb-s7-yield',    yieldVal);
  pbSet('pb-s7-co2',      co2Val);
  pbSet('pb-s7-payback',  paybackVal);
  pbSet('pb-s7-progframe',progFrame);

  // ── Government Incentives slide: client-specific RM pills ────────────────
  // Falls back to the generic wording when nothing is modelled yet.
  {
    const _incS    = window._lastSummary;
    const _incCost = parseFloat(document.getElementById('systemCost')?.value) || 0;
    const _incRate = (parseFloat(document.getElementById('corpTaxRate')?.value) || 24) / 100;
    const _incFmt  = v => 'RM ' + Math.round(v).toLocaleString('en-MY');
    const _incExp  = (_incS?.monthlyExportCrY1 || 0) * 12;
    pbSet('pb-inc-atap', _incExp  > 0 ? '≈ ' + _incFmt(_incExp) + ' /yr Export'   : '100% MD · SMP Export');
    pbSet('pb-inc-gita', _incCost > 0 ? '≈ ' + _incFmt(_incCost * _incRate) + ' Tax Relief' : 'Up to 100% ITA');
    pbSet('pb-inc-aca',  _incCost > 0 ? _incFmt(_incCost) + ' Yr-1 Claim'         : 'Year 1 Write-Off');
  }

  // ── Executive Summary slide (commercial only) ───────────────────────────
  if (isCom) {
    pbSet('pb-es-kwp-h',      kwpVal > 0 ? kwpVal.toFixed(2) + ' kWp' : '—');
    pbSet('pb-es-kwp',        kwpVal > 0 ? kwpVal.toFixed(2) + 'kWp' : '—');
    const esS = window._lastSummary;
    pbSet('pb-es-capex',   esS?.sysCost ? 'RM ' + Math.round(esS.sysCost).toLocaleString('en-MY') : '—');
    pbSet('pb-es-payback', esS?.paybackYears != null ? esS.paybackYears.toFixed(1) + ' yrs' : '—');
    pbSet('pb-es-25yr',    esS?.cumulativeYield ? 'RM ' + Math.round(esS.cumulativeYield).toLocaleString('en-MY') : '—');
    // Long RM values must shrink, not wrap — wrapping pushes the TLDR strip open.
    // Length-based so it also works while the slide is hidden (export capture).
    ['pb-es-capex','pb-es-payback','pb-es-25yr'].forEach(id => {
      const el = document.getElementById(id); if (!el) return;
      const n = el.textContent.length;
      el.style.whiteSpace = 'nowrap';
      el.style.fontSize = (n > 14 ? '15px' : n > 11 ? '17.5px' : '21px');
    });
    pbSet('pb-es-kwac',       kwpAC);
    const _esLoc     = document.getElementById('pb-es-location-in')?.value?.trim()
                    || document.getElementById('pb-address')?.value?.trim()
                    || 'your facility';
    const _esManCov  = parseFloat(document.getElementById('pb-es-coverage-in')?.value);
    const _esCov     = !isNaN(_esManCov) && _esManCov > 0 ? _esManCov : (billPct > 0 ? billPct : Math.round(sc * 100));
    const _esClient  = document.getElementById('pb-clientName')?.value?.trim() || 'your organisation';
    const _esYield   = s?.year1Generation ? pbFmt(Math.round(s.year1Generation)) + ' kWh' : (yieldVal !== '—' ? yieldVal.replace('/yr','').trim() : '—');
    const _esCo2Raw  = s?.co2PerYear ?? (co2yr > 0 ? co2yr : 0);
    const _esCo2     = _esCo2Raw > 0 ? _esCo2Raw.toFixed(2) + ' tonnes' : co2Val;
    pbSet('pb-es-location',   _esLoc);
    pbSet('pb-es-coverage',   _esCov > 0 ? String(_esCov) : '—');
    pbSet('pb-es-clientname', _esClient);
    pbSet('pb-es-yield',      _esYield);
    pbSet('pb-es-co2',        _esCo2);
    pbSet('pb-es-commence',   document.getElementById('pb-es-commence-in')?.value?.trim() || 'upon commercial agreement');
    pbSet('pb-es-weeks',      document.getElementById('pb-es-weeks-in')?.value?.trim() || '26');
    // Stat grid on exec summary (mirrors rooflayout values)
    pbSet('pb-es-s-kwp',      kwpVal > 0 ? kwpVal.toFixed(2) + ' kWp' : '—');
    pbSet('pb-es-s-kwpac',    kwpAC);
    pbSet('pb-es-s-nemtype',  nemTypeRL);
    pbSet('pb-es-s-roofarea', roofAreaVal);
    pbSet('pb-es-s-yield',    yieldVal);
    pbSet('pb-es-s-co2',      co2Val);
    pbSet('pb-es-s-offset',  _esCov > 0 ? _esCov + '%' : '—');
    pbSet('pb-es-s-progframe',progFrame);
  }

  // Roof photo
  const roofImgEl = document.getElementById('pb-img-roofplan');
  const s7RoofImg = document.getElementById('pb-s7-roof');
  const s7RoofPH  = document.getElementById('pb-s7-roof-ph');
  if (s7RoofImg && roofImgEl) {
    if (roofImgEl.src && roofImgEl.style.display !== 'none') {
      s7RoofImg.src = roofImgEl.src; s7RoofImg.style.display = 'block';
      if (s7RoofPH) s7RoofPH.style.display = 'none';
    } else {
      s7RoofImg.src = ''; s7RoofImg.style.display = 'none';
      if (s7RoofPH) s7RoofPH.style.display = '';
    }
  }
  // Logo
  const s7Logo   = document.getElementById('pb-s7-logo');
  const s7LogoPH = document.getElementById('pb-s7-logo-ph');
  if (s7Logo) {
    if (logoSrc) { s7Logo.src = logoSrc; s7Logo.style.display = 'block'; if (s7LogoPH) s7LogoPH.style.display = 'none'; }
    else         { s7Logo.style.display = 'none'; if (s7LogoPH) s7LogoPH.style.display = ''; }
  }

  // ── Slide 1: Comparison ─────────────────────────────────
  pbSet('pb-s1-client',       clientName);
  pbSet('pb-s1-address',      address);
  pbSet('pb-s1-type-badge',   typeBadge);
  pbSet('pb-s1-before',       billBefore > 0 ? pbFmtRM(billBefore) : '—');
  pbSet('pb-s1-after',        billAfter >= 0 && billBefore > 0 ? pbFmtRM(billAfter) : '—');
  pbSet('pb-s1-monthly-save', monthlySave > 0 ? pbFmtRM(monthlySave) : '—');
  pbSet('pb-s1-payback',      paybackYrs !== null ? paybackYrs.toFixed(1) : '—');
  pbSet('pb-s1-billpct',      billPct > 0 ? billPct + '%' : '—');
  pbSet('pb-s1-25yr',         save25yr !== 0 ? pbFmtRM(save25yr, 0) : '—');
  pbSet('pb-s1-kwp',          kwp > 0 ? kwp.toFixed(2) + ' kWp' : '—');
  pbSet('pb-s1-panels-sub',   panels > 0 ? panels + ' panels' : '—');
  pbSet('pb-s1-co2',          co2yr > 0 ? co2yr.toFixed(2) + ' t' : '—');
  pbSet('pb-s1-prepby',       [prepByStr, dateStr].filter(Boolean).join(' '));
  pbSet('pb-s1-date',         [prepByStr, dateStr].filter(Boolean).join(' ') || '—');
  // Commercial extra box
  const comExtra = document.getElementById('pb-s1-com-extra');
  if (comExtra) comExtra.style.display = type === 'commercial' ? '' : 'none';
  pbSet('pb-s1-netcost', netCost > 0 ? pbFmtRM(netCost, 0) : '—');

  // ── Slide 2: System ──────────────────────────────────────
  pbSet('pb-s2-client',     clientName);
  pbSet('pb-s2-address',    address);
  pbSet('pb-s2-kwp',        kwp > 0 ? kwp.toFixed(2) + ' kWp' : '— kWp');
  pbSet('pb-s2-panels',     panels > 0 ? panels.toString() : '—');
  pbSet('pb-s2-panelbrand', panelBrand);
  pbSet('pb-s2-inverter',   inverter);
  pbSet('pb-s2-mount',      mountType);
  pbSet('pb-s2-panelw',     panelW > 0 ? panelW + ' W' : '— W');
  pbSet('pb-s2-nemtype',    nemType);
  pbSet('pb-s2-prepby',     prepByStr);
  // Propagate roof image to slide 2
  const roofImg  = document.getElementById('pb-img-roofplan');
  const s2Roof   = document.getElementById('pb-s2-roof-img');
  const s2RoofPH = document.getElementById('pb-s2-roof-placeholder');
  if (s2Roof && roofImg) {
    if (roofImg.src && roofImg.style.display !== 'none') {
      s2Roof.src = roofImg.src; s2Roof.style.display = 'block';
      if (s2RoofPH) s2RoofPH.style.display = 'none';
    } else {
      s2Roof.src = ''; s2Roof.style.display = 'none';
      if (s2RoofPH) s2RoofPH.style.display = '';
    }
  }
  // Site image in slide 2 overlay strip
  const siteImg   = document.getElementById('pb-img-site');
  const s2Strip   = document.getElementById('pb-s2-site-strip');
  const s2SiteImg = document.getElementById('pb-s2-site-img');
  if (s2Strip && s2SiteImg && siteImg) {
    if (siteImg.src && siteImg.style.display !== 'none') {
      s2SiteImg.src = siteImg.src;
      s2Strip.style.display = 'block';
    } else {
      s2Strip.style.display = 'none';
    }
  }

  // ── Slide 3: Environmental ───────────────────────────────
  pbSet('pb-s3-client',  clientName);
  pbSet('pb-s3-co2yr',   co2yr > 0 ? co2yr.toFixed(2) : '—');
  pbSet('pb-s3-co225yr', co2yr > 0 ? co225yr + ' t' : '—');
  pbSet('pb-s3-trees',   trees > 0 ? trees.toString() : '—');
  pbSet('pb-s3-cars',    parseFloat(cars) > 0 ? cars : '—');
  pbSet('pb-s3-gen',     genMWh !== '—' ? genMWh : '—');
  pbSet('pb-s3-coal',    parseFloat(coalT) > 0 ? coalT : '—');

  // ── Slide 4: Investment ──────────────────────────────────
  pbSet('pb-s4-client',  clientName);
  pbSet('pb-s4-cost',    sysCost > 0 ? pbFmtRM(sysCost, 0) : '—');
  pbSet('pb-s4-payback', paybackYrs !== null ? paybackYrs.toFixed(1) : '—');
  pbSet('pb-s4-25yr',    save25yr !== 0 ? pbFmtRM(save25yr, 0) : '—');
  pbSet('pb-s4-monthly', monthlySave > 0 ? pbFmtRM(monthlySave, 0) : '—');
  pbSet('pb-s4-annual',  annualSave > 0 ? pbFmtRM(annualSave, 0) : '—');
  pbSet('pb-s4-prepby',  prepByStr);
  // Payment milestones
  if (sysCost > 0) {
    pbSet('pb-s4-ms1', pbFmtRM(sysCost * 0.30, 0));
    pbSet('pb-s4-ms2', pbFmtRM(sysCost * 0.50, 0));
    pbSet('pb-s4-ms3', pbFmtRM(sysCost * 0.15, 0));
    pbSet('pb-s4-ms4', pbFmtRM(sysCost * 0.05, 0));
  }
  // Tax section (commercial only)
  const taxSec = document.getElementById('pb-s4-tax-section');
  if (taxSec) taxSec.style.display = type === 'commercial' ? '' : 'none';
  pbSet('pb-s4-taxbenefit', taxBenefit > 0 ? pbFmtRM(taxBenefit, 0) : '—');
  pbSet('pb-s4-netcost',    netCost > 0 ? pbFmtRM(netCost, 0) : '—');
  // Site image in slide 4
  const s4SiteImg = document.getElementById('pb-s4-site-img');
  const s4SitePH  = document.getElementById('pb-s4-site-placeholder');
  if (s4SiteImg && siteImg) {
    if (siteImg.src && siteImg.style.display !== 'none') {
      s4SiteImg.src = siteImg.src; s4SiteImg.style.display = 'block';
      if (s4SitePH) s4SitePH.style.display = 'none';
    } else {
      s4SiteImg.src = ''; s4SiteImg.style.display = 'none';
      if (s4SitePH) s4SitePH.style.display = '';
    }
  }

  // ── Slide 5: About Us ────────────────────────────────────────
  const typeWordMap = { residential: 'residential', commercial: 'commercial' };
  pbSet('pb-s5-type-word', typeWordMap[type] || 'commercial');
  // Building photo
  const buildingImg = document.getElementById('pb-img-building');
  const s5Building  = document.getElementById('pb-s5-building');
  const s5BuildingPH= document.getElementById('pb-s5-building-ph');
  if (s5Building && buildingImg) {
    if (buildingImg.src && buildingImg.style.display !== 'none') {
      s5Building.src = buildingImg.src; s5Building.style.display = 'block';
      if (s5BuildingPH) s5BuildingPH.style.display = 'none';
    } else {
      s5Building.src = ''; s5Building.style.display = 'none';
      if (s5BuildingPH) s5BuildingPH.style.display = '';
    }
  }
  // Logo on About Us (white bg card — multiply blends black bg away)
  const s5Logo   = document.getElementById('pb-s5-logo');
  const s5LogoPH = document.getElementById('pb-s5-logo-ph');
  if (s5Logo) {
    if (logoSrc) {
      s5Logo.src = logoSrc; s5Logo.style.display = 'block';
      if (s5LogoPH) s5LogoPH.style.display = 'none';
    } else {
      s5Logo.style.display = 'none';
      if (s5LogoPH) s5LogoPH.style.display = '';
    }
  }
  // Equipment slide — call whenever any field updates
  pbUpdateEquipment();

  // ── Sync Warranty terms dynamically ─────────────────────────
  pbUpdateWarranty();

  // ── Sync Financing Slide Dynamic Highlighting ───────────────
  const activeMode = document.getElementById('financeMode')?.value || 'outright';
  const colOutright = document.getElementById('pb-fincolumn-outright');
  const colLoan = document.getElementById('pb-fincolumn-loan');
  
  if (activeMode === 'outright') {
    // Highlight Left column (Milestone-Based Billing)
    if (colOutright) {
      colOutright.style.background = 'rgba(243,112,33,0.015)';
      colOutright.style.boxShadow = 'inset 0 0 0 1.5px rgba(243,112,33,0.15), 0 4px 16px rgba(243,112,33,0.04)';
      colOutright.style.opacity = '1';
      colOutright.style.filter = 'none';
    }
    // Keep Right column fully visible and active (no dimming/grayscale)
    if (colLoan) {
      colLoan.style.background = '#FFFFFF';
      colLoan.style.boxShadow = 'none';
      colLoan.style.opacity = '1';
      colLoan.style.filter = 'none';
    }
  } else {
    // Highlight Right column (Financing Solution)
    if (colLoan) {
      colLoan.style.background = 'rgba(243,112,33,0.015)';
      colLoan.style.boxShadow = 'inset 0 0 0 1.5px rgba(243,112,33,0.15), 0 4px 16px rgba(243,112,33,0.04)';
      colLoan.style.opacity = '1';
      colLoan.style.filter = 'none';
    }
    // Keep Left column fully visible and active (no dimming/grayscale)
    if (colOutright) {
      colOutright.style.background = '#FFFFFF';
      colOutright.style.boxShadow = 'none';
      colOutright.style.opacity = '1';
      colOutright.style.filter = 'none';
    }
  }

  // Dynamically scale slide if proposal builder tab is active
  if (document.getElementById('pane-proposal')?.classList.contains('active')) {
    scaleProposalSlide();
  }
}

// ── Export current slide ──────────────────────────────────────

// ── Old proposalUpdate shim ───────────────────────────────────

/* ── section break ── */

// ════════════════════════════════════════════════════════════════
// TASK 1: FPT → Proposal Sync Indicator
// ════════════════════════════════════════════════════════════════
(function() {
  let _calcTime    = null;   // timestamp of last successful calculate
  let _inputsDirty = false;  // inputs changed since last calc
  const SLIDE_ORDER_KEY = 'pb_slide_order';
  const SLIDE_STATE_KEY = 'pb_slide_states';

  // Patch the calculate trigger — hook into renderSummary
  const _origRenderSummary = window.renderSummary;
  window.renderSummary = function(s) {
    if (_origRenderSummary) _origRenderSummary.call(this, s);
    _calcTime    = Date.now();
    _inputsDirty = false;
    pbUpdateSyncBadge();
    pbUpdateProgressDots();
  };

  // Watch FPT inputs for changes
  function watchFPTInputs() {
    const fptPane = document.getElementById('pane-projection');
    if (!fptPane) return;
    let _autoCalcT = null;
    fptPane.querySelectorAll('input:not([type="file"]),select,textarea').forEach(el => {
      el.addEventListener('input', (e) => {
        if (window.tnbIsApplying) return; // Ignore programmatic changes from bill parser
        // Live recalc (debounced) once a first calculation exists, so the
        // table, methodology and export zones never go stale against inputs.
        // Deliberately not gated on isTrusted: calculate() is idempotent and
        // never re-dispatches input events, so programmatic edits sync too.
        if (window._lastSummary) {
          clearTimeout(_autoCalcT);
          _autoCalcT = setTimeout(() => { try { calculate(); } catch (err) { console.warn('[Lumi] auto-recalc failed:', err.message); } }, 600);
        }
        if (e && e.isTrusted === false) return; // Badge: ignore programmatically dispatched events
        if (!_inputsDirty) {
          _inputsDirty = true;
          pbUpdateSyncBadge();
        }
      });
    });
  }

  window.pbUpdateSyncBadge = function() {
    const badge  = document.getElementById('syncBadge');
    const label  = document.getElementById('syncLabel');
    const group  = document.getElementById('syncIndicatorGroup');
    const divider= document.getElementById('syncDivider');
    const banner = document.getElementById('pb-stale-banner');
    const bannerMsg = document.getElementById('pb-stale-msg');

    if (!badge) return;

    if (!_calcTime) {
      // Never calculated
      badge.className  = 'sync-badge sync-never';
      label.textContent = 'FPT not run yet';
      badge.querySelector('.sync-icon').textContent = '○';
      if (group)  { group.style.display = 'flex'; }
      if (divider){ divider.style.display = 'block'; }
      if (banner) { banner.classList.remove('visible'); }
      return;
    }

    const mins = Math.round((Date.now() - _calcTime) / 60000);
    const timeStr = mins < 1 ? 'just now' : mins === 1 ? '1 min ago' : mins + ' mins ago';

    if (_inputsDirty) {
      badge.className  = 'sync-badge sync-stale';
      label.textContent = '⚠ Inputs changed — recalculate';
      badge.querySelector('.sync-icon').textContent = '!';
      if (banner) {
        banner.classList.add('visible');
        bannerMsg.textContent = `FPT inputs changed since last calculation (${timeStr}). Proposal data may be outdated.`;
      }
    } else {
      badge.className  = 'sync-badge sync-ok';
      label.textContent = 'Synced ' + timeStr;
      badge.querySelector('.sync-icon').textContent = '✓';
      if (banner) { banner.classList.remove('visible'); }
    }
    if (group)  { group.style.display = 'flex'; }
    if (divider){ divider.style.display = 'block'; }
    if (typeof pbScheduleReadiness === 'function') pbScheduleReadiness();
  };

  // Update badge every minute to keep "X mins ago" fresh
  setInterval(pbUpdateSyncBadge, 60000);

  // Init on load
  document.addEventListener('DOMContentLoaded', function() {
    watchFPTInputs();
    pbUpdateSyncBadge();
    document.querySelectorAll('#pane-proposal .pb-ctrl-field input[readonly]').forEach(el => {
      if (!el.title) el.title = 'Filled automatically from the FPT tab — to change it, edit the FPT inputs';
    });
  });
})();

// ════════════════════════════════════════════════════════════════
// TASK 2: Slide Progress / Completion Tracker
// ════════════════════════════════════════════════════════════════

// Slide definitions: id → { type, checks }
const PB_SLIDE_META = {
  cover: { type:'manual',  checks: () => document.getElementById('pb-s0-client-name')?.textContent?.trim().length > 0 || document.getElementById('customerName')?.value.trim().length > 0 },
  aboutus: { type:'static',  checks: () => true },
  exsummary: { type:'static',  checks: () => true },
  incentives: { type:'static',  checks: () => true },
  rooflayout: { type:'manual',  checks: () => { const img = document.getElementById('pb-s7-roof'); return img && img.src && img.src.length > 100; } },
  roofplan: { type:'manual',  checks: () => {
    const gps = document.getElementById('pb-img-gps-slide');
    const roof = document.getElementById('pb-img-roofplan-slide');
    return gps && gps.src && gps.src.length > 100 && roof && roof.src && roof.src.length > 100;
  } },
  equipment: { type:'static',  checks: () => true },
  investment: { type:'fpt',     checks: () => { const img = document.getElementById('pb-s4-capture'); return img && img.src && img.src.length > 100; } },
  milestone: { type:'static',  checks: () => true },
  lifetime: { type:'fpt',     checks: () => { const img = document.getElementById('pb-s10-capture'); return img && img.src && img.src.length > 100; } },
  govincentives: { type:'static',  checks: () => true },
  scope: { type:'static',  checks: () => true },
  timeline: { type:'static',  checks: () => true },
  warranty: { type:'static',  checks: () => true },
  financing: { type:'static',  checks: () => true },
  documents: { type:'static',  checks: () => true },
  faq: { type:'static',  checks: () => true },
  finalcover: { type:'static',  checks: () => true }
};

window.pbUpdateProgressDots = function() {
  Object.keys(PB_SLIDE_META).forEach(sid => {
    const pip  = document.getElementById('pbpip-' + sid);
    const dot  = document.getElementById('pbdot-' + sid);
    const meta = PB_SLIDE_META[sid];
    if (!pip || !meta) return;

    // Remove all state classes
    pip.className = 'pb-dot-pip';

    const enabled = !document.getElementById('pbmgr-check-' + sid) || document.getElementById('pbmgr-check-' + sid)?.checked;
    if (!enabled) { pip.classList.add('pip-empty'); return; }

    let done = false;
    try { done = meta.checks(); } catch(e) {}

    if (meta.type === 'static') {
      pip.classList.add('pip-done');
    } else if (done) {
      pip.classList.add('pip-fpt');
    } else if (meta.type === 'fpt' && window._lastSummary) {
      pip.classList.add('pip-partial');
    } else {
      pip.classList.add('pip-empty');
    }

    // Sync manager status
    const statusEl = document.getElementById('pbmgr-status-' + sid);
    if (statusEl) {
      if (meta.type === 'static') statusEl.textContent = '✓ Ready';
      else if (done) statusEl.textContent = '✓ Done';
      else if (meta.type === 'fpt' && window._lastSummary) statusEl.textContent = '~ Partial';
      else statusEl.textContent = '○ Pending';
      statusEl.style.color = meta.type === 'static' || done ? '#15803d' : (meta.type === 'fpt' && window._lastSummary ? '#FBBF24' : '#8C95A2');
    }
  });
};

// Hook into pbShowSlide to update active dot
const _origPbShowSlide = window.pbShowSlide;
window.pbShowSlide = function(id) {
  if (_origPbShowSlide) _origPbShowSlide.call(this, id);
  // Update active dot
  document.querySelectorAll('.pb-progress-dot').forEach(d => d.classList.remove('active-slide'));
  document.querySelectorAll('.pb-dot-pip').forEach(p => p.classList.remove('pip-active'));
  const dot = document.getElementById('pbdot-' + id);
  const pip = document.getElementById('pbpip-' + id);
  if (dot) dot.classList.add('active-slide');
  // Don't override color, just scale via CSS active-slide class
};

// Run on init
document.addEventListener('DOMContentLoaded', function() {
  setTimeout(pbUpdateProgressDots, 500);
  // Re-check dots every 5 seconds (catches image captures etc.)
  setInterval(pbUpdateProgressDots, 5000);
});

// ════════════════════════════════════════════════════════════════
// TASK 3: Slide Manager — Toggle & Drag-to-Reorder
// ════════════════════════════════════════════════════════════════

window.pbToggleManager = function() {
  const drawer = document.getElementById('pb-manager-drawer');
  const btn    = document.getElementById('pb-manage-btn');
  if (!drawer) return;
  const open = drawer.style.display === 'none';
  drawer.style.display = open ? 'block' : 'none';
  if (btn) btn.style.background = open ? 'rgba(243,112,33,0.10)' : 'transparent';
  if (btn) btn.style.color      = open ? 'var(--accent)'         : 'var(--ink-mute)';
  if (open) pbUpdateProgressDots();
};

window.pbUpdateSlideState = function(slideId, included) {
  // Toggle visibility of the slide tab
  const tab = document.getElementById('pbtab-' + slideId);
  if (tab) tab.dataset.excluded = included ? '' : 'true';

  // Visual feedback on manager row
  const row = document.getElementById('pbmgr-' + slideId);
  if (row) row.classList.toggle('excluded', !included);

  // Update progress dot
  const pip = document.getElementById('pbpip-' + slideId);
  if (pip && !included) { pip.className = 'pb-dot-pip pip-empty'; }
  else { pbUpdateProgressDots(); }

  // Update count and renumber
  pbUpdateManagerCount();
};

window.pbManagerSelectAll = function(state) {
  document.querySelectorAll('.pbmgr-check').forEach(cb => {
    cb.checked = state;
    pbUpdateSlideState(cb.dataset.slide, state);
  });
};

function pbUpdateManagerCount() {
  if (typeof pbRenumberTabs === 'function') {
    pbRenumberTabs();
  } else {
    const total = document.querySelectorAll('.pbmgr-check').length;
    const included = Array.from(document.querySelectorAll('.pbmgr-check')).filter(c => c.checked).length;
    const countEl  = document.getElementById('pbmgr-count');
    if (countEl) countEl.textContent = included + ' of ' + total + ' slides included';
  }
}

// ── Drag-to-reorder & Sequential Renumbering ────────────────────
(function() {
  let _dragSrc = null;

  window.pbRenumberTabs = function() {
    // 1. Renumber visible tabs sequentially
    const visibleTabs = Array.from(document.querySelectorAll('.pb-slide-tab')).filter(el => {
      return window.getComputedStyle(el).display !== 'none';
    });
    visibleTabs.forEach((tab, i) => {
      const numEl = tab.querySelector('.pb-tab-num');
      if (numEl) numEl.textContent = i;
    });

    // 2. Renumber visible manager rows sequentially
    const visibleRows = Array.from(document.querySelectorAll('#pbmgr-grid .pbmgr-row')).filter(el => {
      return window.getComputedStyle(el).display !== 'none';
    });
    visibleRows.forEach((row, i) => {
      const numEl = row.querySelector('.pbmgr-num');
      if (numEl) numEl.textContent = i;
    });

    // 3. Update the slide count text (number of visible rows that are checked)
    const checkedVisibleRows = visibleRows.filter(row => {
      return row.querySelector('.pbmgr-check')?.checked;
    });
    const countEl = document.getElementById('pbmgr-count');
    if (countEl) {
      countEl.textContent = `${checkedVisibleRows.length} of ${visibleRows.length} slides included`;
    }

    // 4. Update the active slide label at the top to reflect the new number
    const activeTab = document.querySelector('#pane-proposal .pb-slide-tab.active');
    if (activeTab) {
      const name = activeTab.id.replace('pbtab-', '');
      const lbl = document.getElementById('pb-slide-label');
      if (lbl) {
        const tabNum = visibleTabs.indexOf(activeTab);
        const cleanLabel = SLIDE_LABELS[name] || name;
        if (tabNum !== -1) {
          lbl.textContent = `Slide ${tabNum} — ${cleanLabel}`;
        } else {
          lbl.textContent = cleanLabel;
        }
      }
    }
  };

  document.addEventListener('DOMContentLoaded', function() {
    const grid = document.getElementById('pbmgr-grid');
    if (!grid) return;

    grid.addEventListener('dragstart', function(e) {
      const row = e.target.closest('.pbmgr-row');
      if (!row) return;
      _dragSrc = row;
      row.classList.add('dragging');
      e.dataTransfer.effectAllowed = 'move';
    });

    grid.addEventListener('dragend', function(e) {
      document.querySelectorAll('.pbmgr-row').forEach(r => {
        r.classList.remove('dragging', 'drag-over');
      });
      _dragSrc = null;
      // After reorder, re-number the rows
      pbRenumberManagerRows();
    });

    grid.addEventListener('dragover', function(e) {
      e.preventDefault();
      const row = e.target.closest('.pbmgr-row');
      if (!row || row === _dragSrc) return;
      document.querySelectorAll('.pbmgr-row').forEach(r => r.classList.remove('drag-over'));
      row.classList.add('drag-over');
    });

    grid.addEventListener('drop', function(e) {
      e.preventDefault();
      const row = e.target.closest('.pbmgr-row');
      if (!row || row === _dragSrc || !_dragSrc) return;
      // Move _dragSrc before row
      grid.insertBefore(_dragSrc, row);
      pbRenumberManagerRows();
      pbUpdateProgressDots();
    });

    // Renumber on page load
    setTimeout(pbRenumberManagerRows, 200);
  });

  window.pbRenumberManagerRows = function() {
    const rows = document.querySelectorAll('#pbmgr-grid .pbmgr-row');
    
    // Sync tab strip order
    const tabStrip = document.getElementById('pb-slide-strip');
    if (!tabStrip) return;
    rows.forEach(row => {
      const sid = row.dataset.slide;
      const tab = document.getElementById('pbtab-' + sid);
      if (tab) tabStrip.appendChild(tab); // move to end in new order
    });
    
    // Sync dot strip order
    if (typeof dotStrip !== 'undefined' && dotStrip) {
      rows.forEach(row => {
        const sid = row.dataset.slide;
        const dot = document.getElementById('pbdot-' + sid);
        if (dot) dotStrip.appendChild(dot);
      });
    }

    // Call renumbering to update sequential indices
    pbRenumberTabs();
  };
})();

/* ── section break ── */

(function() {
  function updateSysbarTime() {
    const el = document.getElementById('sysbar-time');
    if (!el) return;
    const now = new Date();
    const myt = new Date(now.getTime() + (8 * 60 * 60 * 1000));
    const pad = n => String(n).padStart(2,'0');
    el.textContent = pad(myt.getUTCHours()) + ':' + pad(myt.getUTCMinutes()) + ':' + pad(myt.getUTCSeconds()) + ' MYT';
  }
  updateSysbarTime();
  setInterval(updateSysbarTime, 1000);
})();

/* ── section break ── */

// ── Namespace aliases ──────────────────────────────────────────────────────────
const ProposalBuilder = {
  pbSwitchCtrlTab: typeof pbSwitchCtrlTab !== "undefined" ? pbSwitchCtrlTab : undefined,
  pbPanelModelChange: typeof pbPanelModelChange !== "undefined" ? pbPanelModelChange : undefined,
  pbUpdateEquipment: typeof pbUpdateEquipment !== "undefined" ? pbUpdateEquipment : undefined,
  pbFmt: typeof pbFmt !== "undefined" ? pbFmt : undefined,
  pbFmtRM: typeof pbFmtRM !== "undefined" ? pbFmtRM : undefined,
  pbSet: typeof pbSet !== "undefined" ? pbSet : undefined,
  pbSetType: typeof pbSetType !== "undefined" ? pbSetType : undefined,
  pbShowSlide: typeof pbShowSlide !== "undefined" ? pbShowSlide : undefined,
  pbPersistInputs: typeof pbPersistInputs !== "undefined" ? pbPersistInputs : undefined,
  pbRestoreInputs: typeof pbRestoreInputs !== "undefined" ? pbRestoreInputs : undefined,
  pbTriggerUpload: typeof pbTriggerUpload !== "undefined" ? pbTriggerUpload : undefined,
  pbLoadImg: typeof pbLoadImg !== "undefined" ? pbLoadImg : undefined,
  pbRemoveImg: typeof pbRemoveImg !== "undefined" ? pbRemoveImg : undefined,
  pbSyncFromTool: typeof pbSyncFromTool !== "undefined" ? pbSyncFromTool : undefined,
  pbUpdate: typeof pbUpdate !== "undefined" ? pbUpdate : undefined,
  pbUpdateManagerCount: typeof pbUpdateManagerCount !== "undefined" ? pbUpdateManagerCount : undefined,
  exportAllSlidesPPTX: typeof exportAllSlidesPPTX !== "undefined" ? exportAllSlidesPPTX : undefined,
  exportAllSlidesPDF: typeof exportAllSlidesPDF !== "undefined" ? exportAllSlidesPDF : undefined,
};

const SiteSurvey = {
  ssPill: typeof ssPill !== "undefined" ? ssPill : undefined,
  ssHandleFiles: typeof ssHandleFiles !== "undefined" ? ssHandleFiles : undefined,
};


// ── Roof Layout slide image sync helpers ──────────────────────────────────────
function pbSyncGpsToSlide(input) {
  var file = input.files[0];
  if (!file) return;
  var reader = new FileReader();
  reader.onload = function(e) {
    var slideImg = document.getElementById('pb-img-gps-slide');
    var slidePH  = document.getElementById('pb-img-gps-slide-ph');
    if (slideImg) { slideImg.src = e.target.result; slideImg.style.display = 'block'; }
    if (slidePH)  slidePH.style.display = 'none';
  };
  reader.readAsDataURL(file);
}

function pbSyncRoofplanToSlide(input) {
  var file = input.files[0];
  if (!file) return;
  var reader = new FileReader();
  reader.onload = function(e) {
    var slideImg = document.getElementById('pb-img-roofplan-slide');
    var slidePH  = document.getElementById('pb-img-roofplan-slide-ph');
    if (slideImg) { slideImg.src = e.target.result; slideImg.style.display = 'block'; }
    if (slidePH)  slidePH.style.display = 'none';
  };
  reader.readAsDataURL(file);
}

// ══════════════════════════════════════════════════════════════════════════════
// PROPOSAL EXPORT  –  PPTX + PDF  (print-ready, high-res)
// ══════════════════════════════════════════════════════════════════════════════

// ══════════════════════════════════════════════════════════════════════════════
// PROPOSAL EXPORT  –  PPTX + PDF  (print-ready, high-res)
// ══════════════════════════════════════════════════════════════════════════════

// Session cache — populated once via File System Access API
var _pbAssetCache = {};
var _pbAssetsFolderLoaded = false;

// Ask user to pick assets/ folder once; cache all files as data URIs
function pbEnsureAssets() {
  var needsLoad = [].slice.call(document.querySelectorAll('img[src]')).some(function(img) {
    var s = img.getAttribute('src') || '';
    return s && s.indexOf('data:') !== 0;
  });
  if (!needsLoad || _pbAssetsFolderLoaded) return Promise.resolve(true);

  if (!window.showDirectoryPicker) {
    alert('Export requires embedded images.\n\nRun bake.py to create Lumi_FPT_baked.html, then export from that file.');
    return Promise.resolve(false);
  }
  if (!confirm('Lumi needs to read your assets/ folder once to embed images for export.\n\nClick OK, then select the "assets" folder next to this HTML file.')) {
    return Promise.resolve(false);
  }

  return window.showDirectoryPicker({ mode: 'read' }).then(function(dirHandle) {
    // Collect all entries first, then read in parallel
    var entries = [];
    var iter = dirHandle.entries();
    function collectAll() {
      return iter.next().then(function(r) {
        if (r.done) return;
        entries.push(r.value);
        return collectAll();
      });
    }
    return collectAll().then(function() {
      var filePromises = entries
        .filter(function(e) { return e[1].kind === 'file'; })
        .map(function(e) {
          var name = e[0];
          return e[1].getFile().then(function(file) {
            return new Promise(function(res) {
              var reader = new FileReader();
              reader.onload = function(ev) {
                _pbAssetCache['assets/' + name] = ev.target.result;
                _pbAssetCache[name] = ev.target.result;
                res();
              };
              reader.onerror = res; // don't block on single file error
              reader.readAsDataURL(file);
            });
          });
        });
      return Promise.all(filePromises);
    }).then(function() {
      _pbAssetsFolderLoaded = true;
      console.log('[Lumi] Assets cached:', Object.keys(_pbAssetCache).length, 'files');
      return true;
    });
  }).catch(function(e) {
    if (e.name !== 'AbortError') console.warn('[Lumi] Asset folder error:', e);
    return false;
  });
}

// Replace img srcs with cached data URIs AND wait for them to load
// Returns a Promise that resolves with a restore function
function pbDetaintImages(el) {
  var imgs = [].slice.call(el.querySelectorAll('img[src]'));
  var origSrcs = imgs.map(function(img) { return img.getAttribute('src'); });

  var loadPromises = imgs.map(function(img, i) {
    var src = origSrcs[i] || '';
    if (!src || src.indexOf('data:') === 0) return Promise.resolve();
    var cached = _pbAssetCache[src] || _pbAssetCache[src.split('/').pop()];
    if (!cached) {
      console.warn('[Lumi] No cache entry for:', src);
      return Promise.resolve();
    }
    // Set src and wait for browser to load the data URI
    return new Promise(function(res) {
      img.onload  = res;
      img.onerror = res;
      img.src = cached;
      // If already loaded (data URIs can be synchronous), resolve immediately
      if (img.complete) res();
    });
  });

  return Promise.all(loadPromises).then(function() {
    // Restore function — called after html2canvas finishes
    return function() {
      imgs.forEach(function(img, i) {
        var orig = origSrcs[i];
        if (orig !== null && orig !== undefined) img.setAttribute('src', orig);
      });
    };
  });
}

// Capture one slide as a high-res canvas (scale 4 ≈ 384 dpi, prints at 300 dpi)
function pbCaptureSlide(sid) {
  var pane = document.getElementById('pbpane-' + sid);
  var card = pane;
  if (pane) {
    if (sid === 'equipment') {
      var isCom = pbState.type === 'commercial';
      card = document.getElementById(isCom ? 'pb-s11-commercial' : 'pb-s11') || pane;
    } else {
      card = pane.querySelector('.pb-card') || pane;
    }
  }
  if (!card) return Promise.resolve(null);

  // Helper: check whether a pre-rendered capture image has a valid data URI
  function hasCapture(imgId) {
    var el = document.getElementById(imgId);
    if (!el) return false;
    var src = el.getAttribute('src') || '';
    return src.length > 10 && src.indexOf('data:') === 0;
  }

  // For lifetime slide: render + capture the merged Value zone (already
  // off-screen at body level — no DOM moves or tab switching needed).
  function pbInlineCaptureLifetime() {
    var s = window._lastSummary;
    if (!s) return Promise.resolve();
    if (typeof renderVerdictZone === 'function') renderVerdictZone(s);
    var zone = document.getElementById('verdict-export-zone');
    if (!zone) return Promise.resolve();
    return new Promise(function(r) { setTimeout(r, 400); })
      .then(function() {
        return html2canvas(zone, {
          scale: 3, useCORS: false, allowTaint: true,
          backgroundColor: '#ffffff', logging: false,
          width: 960, height: 425, windowWidth: 960, windowHeight: 425,
        });
      })
      .then(function(canvas) {
        if (!canvas || canvas.width === 0) return;
        var capImg = document.getElementById('pb-s10-capture');
        var capPH  = document.getElementById('pb-s10-placeholder');
        if (capImg) { capImg.src = canvas.toDataURL('image/png'); capImg.style.display = 'block'; }
        if (capPH)  capPH.style.display = 'none';
      })
      .catch(function(e) {
        console.warn('[Lumi] Inline lifetime capture failed:', e.message);
      });
  }

  // Show the slide — this also auto-schedules pbCaptureProjectedSavings /
  // pbCaptureLifetimeValue via setTimeout(200). We handle these ourselves below
  // so we show the pane directly to avoid the race condition with those auto-triggers.
  document.querySelectorAll('#pane-proposal .pb-slide-pane').forEach(function(p) { p.classList.remove('active'); });
  document.querySelectorAll('#pane-proposal .pb-slide-tab').forEach(function(t) { t.classList.remove('active'); });
  var paneEl = document.getElementById('pbpane-' + sid);
  var tabEl  = document.getElementById('pbtab-' + sid);
  if (paneEl) paneEl.classList.add('active');
  if (tabEl)  tabEl.classList.add('active');
  pbState.currentSlide = sid;

  // Wait for layout, then handle special slides, then capture
  return new Promise(function(r) { setTimeout(r, 300); })
    .then(function() {
      // Investment: pbCaptureProjectedSavings builds its own off-screen div safely
      if (sid === 'investment' && !hasCapture('pb-s4-capture')) {
        if (typeof pbCaptureProjectedSavings === 'function') {
          return pbCaptureProjectedSavings();
        }
      }
      // Lifetime: use inline capture to avoid tab-switching race conditions
      if (sid === 'lifetime' && !hasCapture('pb-s10-capture')) {
        return pbInlineCaptureLifetime();
      }
    })
    .then(function() { return pbDetaintImages(card); })
    .then(function(restore) {
      // Temporarily remove transform AND zoom scaling (scaleProposalSlide uses
      // CSS zoom) — html2canvas renders zoomed content shrunken inside the full
      // 960x540 capture box, leaving white space right/bottom in exports.
      var oldTransform = card.style.transform;
      var oldTransformOrigin = card.style.transformOrigin;
      var oldZoom = card.style.zoom;
      var oldShrink = card.style.flexShrink;
      card.style.transform = 'none';
      card.style.transformOrigin = 'center center';
      card.style.zoom = '1';
      card.style.flexShrink = '0';

      // scaleProposalSlide also pins the pane to the zoomed footprint, which
      // clips the now-unzoomed card — relax it for the duration of the capture.
      var capPane = card.closest('.pb-slide-pane');
      var capWrap = card.closest('.pb-slide-wrapper');
      var oldPaneW = '', oldPaneH = '', oldPaneOv = '', oldWrapOv = '';
      if (capPane) {
        oldPaneW = capPane.style.width; oldPaneH = capPane.style.height; oldPaneOv = capPane.style.overflow;
        capPane.style.width = 'max-content'; capPane.style.height = 'max-content'; capPane.style.overflow = 'visible';
      }
      if (capWrap) { oldWrapOv = capWrap.style.overflow; capWrap.style.overflow = 'visible'; }
      function restorePane() {
        if (capPane) { capPane.style.width = oldPaneW; capPane.style.height = oldPaneH; capPane.style.overflow = oldPaneOv; }
        if (capWrap) { capWrap.style.overflow = oldWrapOv; }
        card.style.flexShrink = oldShrink;
      }

      return html2canvas(card, {
        scale: 4,
        useCORS: false,
        allowTaint: true,
        backgroundColor: '#ffffff',
        logging: false,
        width:  card.offsetWidth  || 960,
        height: card.offsetHeight || 540,
      }).then(function(canvas) {
        card.style.transform = oldTransform;
        card.style.transformOrigin = oldTransformOrigin;
        card.style.zoom = oldZoom;
        restorePane();
        restore();
        return canvas;
      }).catch(function(e) {
        card.style.transform = oldTransform;
        card.style.transformOrigin = oldTransformOrigin;
        card.style.zoom = oldZoom;
        restorePane();
        restore();
        console.error('[Lumi] Capture failed:', sid, e.message);
        return null;
      });
    });
}

// Get enabled slides in correct order
function pbGetEnabledSlides() {
  var isCom = pbState.type === 'commercial';
  var isRes = pbState.type === 'residential';
  var order  = ['cover', 'aboutus'];
  if (isRes) order.push('incentives', 'rooflayout');   // residential-only slides
  if (isCom) order.push('exsummary', 'roofplan');      // commercial-only slides
  order.push('equipment','investment','lifetime');
  if (isCom) order.push('govincentives');              // C&I incentives (ATAP/GITA/ACA)
  order.push('scope','warranty','financing',
             'documents','faq','finalcover');
  return order.filter(function(sid) {
    if (!document.getElementById('pbpane-' + sid)) return false; // skip ghost entries
    var cb = document.getElementById('pbmgr-check-' + sid);
    return !cb || cb.checked;
  });
}

// Build progress overlay — returns { setProgress, setError, destroy }
function pbBuildProgressOverlay(total, format) {
  var overlay = document.createElement('div');
  overlay.id = 'pb-export-overlay';
  overlay.style.cssText = 'position:fixed;inset:0;z-index:99999;background:rgba(17,19,24,0.86);backdrop-filter:blur(6px);display:flex;align-items:center;justify-content:center;font-family:Inter,system-ui,sans-serif;';
  overlay.innerHTML =
    '<div style="background:#1F2020;border:1px solid #2D3139;border-radius:2px;padding:36px 44px;min-width:400px;max-width:500px;text-align:center;">' +
    '<div style="width:44px;height:44px;margin:0 auto 18px;border-radius:6px;background:#F3702115;border:1px solid #F3702130;display:flex;align-items:center;justify-content:center;">' +
    '<svg width="20" height="20" viewBox="0 0 24 24" fill="none" stroke="#F37021" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 00-2 2v16a2 2 0 002 2h12a2 2 0 002-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="12" y1="18" x2="12" y2="12"/><line x1="9" y1="15" x2="15" y2="15"/></svg>' +
    '</div>' +
    '<div style="font-size:13px;font-weight:700;letter-spacing:0.10em;text-transform:uppercase;color:#E5E7EB;margin-bottom:4px;">Exporting ' + format + '</div>' +
    '<div id="pb-exp-label" style="font-size:11px;color:#6B7280;margin-bottom:22px;min-height:16px;letter-spacing:0.02em;">Initialising…</div>' +
    '<div style="background:#2D3139;border-radius:2px;height:6px;overflow:hidden;margin-bottom:10px;">' +
    '<div id="pb-exp-bar" style="height:100%;width:0%;background:linear-gradient(90deg,#C95E08,#F37021);border-radius:2px;transition:width 0.3s ease;"></div>' +
    '</div>' +
    '<div style="display:flex;justify-content:space-between;align-items:center;">' +
    '<div id="pb-exp-pct" style="font-size:11px;font-weight:700;color:#F37021;letter-spacing:0.06em;">0%</div>' +
    '<div id="pb-exp-count" style="font-size:10px;color:#4B5563;letter-spacing:0.04em;">0 / ' + total + ' slides</div>' +
    '</div></div>';
  document.body.appendChild(overlay);

  function setProgress(pct, label, done) {
    var bar   = document.getElementById('pb-exp-bar');
    var pctEl = document.getElementById('pb-exp-pct');
    var cnt   = document.getElementById('pb-exp-count');
    var lbl   = document.getElementById('pb-exp-label');
    if (bar)   bar.style.width   = Math.min(100, pct) + '%';
    if (pctEl) pctEl.textContent = Math.min(100, Math.round(pct)) + '%';
    if (cnt)   cnt.textContent   = done + ' / ' + total + ' slides';
    if (lbl)   lbl.textContent   = label;
  }
  function setError(msg) {
    var lbl = document.getElementById('pb-exp-label');
    if (lbl) { lbl.style.color = '#F87171'; lbl.textContent = msg; }
  }
  function destroy() {
    var el = document.getElementById('pb-export-overlay');
    if (el) document.body.removeChild(el);
  }
  return { setProgress: setProgress, setError: setError, destroy: destroy };
}

// ── Export canvas normalization ───────────────────────────────────────────────
// Slide cards can capture at slightly different dimensions; both PDF (fixed
// 254×142.875mm pages) and PPTX (LAYOUT_WIDE) place images at full bleed, so a
// non-16:9 canvas distorts or letterboxes inconsistently. Composite everything
// onto an exact 1920×1080 canvas (contain, centered, white fill).
function pbNormalizeCanvas16x9(canvas) {
  if (!canvas || canvas.width === 0 || canvas.height === 0) return canvas;
  var W = 1920, H = 1080;
  var ratio = canvas.width / canvas.height;
  if (Math.abs(ratio - W / H) < 0.01 && canvas.width >= W) return canvas;
  var out = document.createElement('canvas');
  out.width = W; out.height = H;
  var ctx = out.getContext('2d');
  ctx.fillStyle = '#ffffff';
  ctx.fillRect(0, 0, W, H);
  var s = Math.min(W / canvas.width, H / canvas.height);
  var dw = canvas.width * s, dh = canvas.height * s;
  ctx.imageSmoothingQuality = 'high';
  ctx.drawImage(canvas, (W - dw) / 2, (H - dh) / 2, dw, dh);
  return out;
}

// ── PPTX Export ───────────────────────────────────────────────────────────────
function exportAllSlidesPPTX() {
  var slides = pbGetEnabledSlides();
  if (!slides.length) { alert('No slides enabled.'); return; }

  var pptxBtn = document.getElementById('pb-export-pptx-btn');
  if (pptxBtn) { pptxBtn.disabled = true; pptxBtn.textContent = '⏳ Generating…'; }

  pbEnsureAssets().then(function(ready) {
    if (!ready) {
      if (pptxBtn) { pptxBtn.disabled = false; pptxBtn.textContent = '⬇ Export as PowerPoint'; }
      return;
    }

    var ov = pbBuildProgressOverlay(slides.length, 'PowerPoint');
    var pptx = new PptxGenJS();
    pptx.layout  = 'LAYOUT_WIDE';
    pptx.author  = 'Solar';
    pptx.subject = 'Solar Proposal';
    var client = ((document.getElementById('pb-clientName') || {}).value || '').trim();
    pptx.title = (client ? client + ' — ' : '') + 'Solar Proposal';

    var i = 0;
    function next() {
      if (i >= slides.length) {
        ov.setProgress(95, 'Compiling…', slides.length);
        return pptx.writeFile({ fileName: (client ? client + '_' : '') + 'Solar_Proposal.pptx' })
          .then(function() {
            if (typeof pbRecordProposalExport === 'function') { pbRecordProposalExport('PPTX'); }
            ov.setProgress(100, '✓ Done!', slides.length);
            return new Promise(function(r) { setTimeout(r, 1000); });
          }).then(function() { ov.destroy(); if (pptxBtn) { pptxBtn.disabled = false; pptxBtn.textContent = '⬇ Export as PowerPoint'; } });
      }
      var sid = slides[i];
      ov.setProgress((i / slides.length) * 90, 'Capturing slide ' + (i + 1) + ' of ' + slides.length + ': ' + sid, i);
      return pbCaptureSlide(sid).then(function(canvas) {
        if (canvas) {
          canvas = pbNormalizeCanvas16x9(canvas);
          var slide = pptx.addSlide();
          slide.addImage({ data: canvas.toDataURL('image/jpeg', 0.95), x: 0, y: 0, w: '100%', h: '100%' });
        }
        i++;
        return next();
      });
    }

    return next().catch(function(e) {
      ov.setError('Export failed: ' + e.message);
      return new Promise(function(r) { setTimeout(r, 4000); }).then(function() {
        ov.destroy();
        if (pptxBtn) { pptxBtn.disabled = false; pptxBtn.textContent = '⬇ Export as PowerPoint'; }
      });
    });
  });
}

// ── PDF Export ────────────────────────────────────────────────────────────────
function exportAllSlidesPDF() {
  var slides = pbGetEnabledSlides();
  if (!slides.length) { alert('No slides enabled.'); return; }

  var pdfBtn = document.getElementById('pb-export-pdf-btn');
  if (pdfBtn) { pdfBtn.disabled = true; pdfBtn.textContent = '⏳ Generating…'; }

  pbEnsureAssets().then(function(ready) {
    if (!ready) {
      if (pdfBtn) { pdfBtn.disabled = false; pdfBtn.textContent = '⬇ Export as PDF'; }
      return;
    }

    var ov = pbBuildProgressOverlay(slides.length, 'PDF');
    // 16:9 widescreen (254×142.875mm = 10"×5.625") matches the 960×540px slide canvas exactly
    var pdf = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'mm', format: [254, 142.875], compress: true });
    var PW = 254, PH = 142.875;
    var client = ((document.getElementById('pb-clientName') || {}).value || '').trim();

    var i = 0;
    function next() {
      if (i >= slides.length) {
        ov.setProgress(95, 'Compiling PDF…', slides.length);
        pdf.save((client ? client + '_' : '') + 'Solar_Proposal.pdf');
        if (typeof pbRecordProposalExport === 'function') { pbRecordProposalExport('PDF'); }
        ov.setProgress(100, '✓ Done!', slides.length);
        return new Promise(function(r) { setTimeout(r, 1000); }).then(function() {
          ov.destroy();
          if (pdfBtn) { pdfBtn.disabled = false; pdfBtn.textContent = '⬇ Export as PDF'; }
        });
      }
      var sid = slides[i];
      ov.setProgress((i / slides.length) * 90, 'Capturing slide ' + (i + 1) + ' of ' + slides.length + ': ' + sid, i);
      return pbCaptureSlide(sid).then(function(canvas) {
        if (canvas) {
          canvas = pbNormalizeCanvas16x9(canvas);
          if (i > 0) pdf.addPage([254, 142.875], 'landscape');
          pdf.addImage(canvas.toDataURL('image/jpeg', 0.97), 'JPEG', 0, 0, PW, PH, '', 'FAST');
        }
        i++;
        return next();
      });
    }

    return next().catch(function(e) {
      ov.setError('Export failed: ' + e.message);
      return new Promise(function(r) { setTimeout(r, 4000); }).then(function() {
        ov.destroy();
        if (pdfBtn) { pdfBtn.disabled = false; pdfBtn.textContent = '⬇ Export as PDF'; }
      });
    });
  });
}

// Reset date field to today
function pbResetDate() {
  var el = document.getElementById('pb-date');
  if (!el) return;
  var d = new Date();
  el.value = d.toLocaleDateString('en-MY', { day:'numeric', month:'long', year:'numeric' });
  pbUpdate();
}

// ── Warranty term updater ─────────────────────────────────────────────────────
function pbUpdateWarranty() {
  var om  = document.getElementById('pb-war-om')?.value  || '2';
  var dlp = document.getElementById('pb-war-dlp')?.value || '3';
  var sp  = document.getElementById('pb-war-sp')?.value  || '1';
  var omEl  = document.getElementById('pb-war-om-num');
  var dlpEl = document.getElementById('pb-war-dlp-num');
  var spEl  = document.getElementById('pb-war-sp-num');
  if (omEl)  omEl.textContent  = om;
  if (dlpEl) dlpEl.textContent = dlp;
  if (spEl)  spEl.textContent  = sp;
}

// ── Warranty O&M ⇄ FPT omFreeYears link ──────────────────────────────────────
// The proposal's O&M warranty years and the FPT's "O&M Free Years" are the same
// commercial promise — keep them in lockstep so the audit table O&M column
// always matches what the warranty slide advertises.
function pbPushOmToFpt(val) {
  const el = document.getElementById('omFreeYears');
  const v = parseInt(val);
  if (!el || !(v > 0)) return;
  if (parseInt(el.value) === v) return;
  el.value = v;
  if (typeof calculate === 'function') calculate(); // refresh audit table O&M costs
}
function pbPullOmFromFpt(val) {
  const el = document.getElementById('pb-war-om');
  const v = parseInt(val);
  if (!el || !(v > 0)) return;
  if (parseInt(el.value) === v) return;
  el.value = v;
  if (typeof pbUpdateWarranty === 'function') pbUpdateWarranty();
}
// Align on load: FPT value is the source of truth after restore
document.addEventListener('DOMContentLoaded', function() {
  setTimeout(function() {
    const f = document.getElementById('omFreeYears');
    if (f && f.value) pbPullOmFromFpt(f.value);
  }, 600);
});

function pbSyncMilestoneToSlide(input) {
  var file = input ? input.files[0] : null;
  if (!file) return;
  var reader = new FileReader();
  reader.onload = function(e) {
    var slideImg = document.getElementById('pb-img-milestone-slide');
    var slidePH  = document.getElementById('pb-img-milestone-ph');
    if (slideImg) { slideImg.src = e.target.result; slideImg.style.display = 'block'; }
    if (slidePH)  slidePH.style.display = 'none';
  };
  reader.readAsDataURL(file);
}
function pbSyncMilestoneToSlide2() {
  // trigger from mask click — delegate to hidden input
  var inp = document.getElementById('pb-img-milestone-input');
  if (inp) inp.click();
}

// Collapsible Sidebar Controller
function toggleSidebar() {
  const sidebar = document.querySelector('.sidebar');
  if (window.innerWidth <= 1024) {
    sidebar.classList.toggle('expanded');
  } else {
    sidebar.classList.toggle('collapsed');
  }
  // Smoothly trigger scaleProposalSlide during the CSS transition of the sidebar width (0.22s)
  if (typeof scaleProposalSlide === 'function') {
    scaleProposalSlide();
    setTimeout(scaleProposalSlide, 50);
    setTimeout(scaleProposalSlide, 100);
    setTimeout(scaleProposalSlide, 150);
    setTimeout(scaleProposalSlide, 200);
    setTimeout(scaleProposalSlide, 250);
    setTimeout(scaleProposalSlide, 300);
  }
}

function toggleSection(sectionId) {
  const nav = document.getElementById('section-nav-' + sectionId);
  const title = document.getElementById('section-title-' + sectionId);
  if (nav && title) {
    nav.classList.toggle('collapsed-section');
    title.classList.toggle('collapsed');
  }
}

// ── PROPOSALS HISTORY TRACKER (LocalStorage + 72 Baseline) ──────────────────
var BASELINE_PROPOSALS = 72;

function pbInitProposalTracker() {
  try {
    pbUpdateTrackerUI();
    // Initialize tracking on page load
    window.addEventListener('DOMContentLoaded', pbUpdateTrackerUI);
  } catch (e) {
    console.error("Error initializing proposal tracker:", e);
  }
}

function pbUpdateTrackerUI() {
  try {
    var history = JSON.parse(localStorage.getItem('solar_proposals_history') || '[]');
    var total = BASELINE_PROPOSALS + history.length;
    var el = document.getElementById('pb-tracker-count');
    if (el) el.textContent = total;
  } catch (e) {
    console.error("Error updating tracker count in UI:", e);
  }
}

function pbRecordProposalExport(exportType) {
  try {
    var history = JSON.parse(localStorage.getItem('solar_proposals_history') || '[]');
    
    // Grab customer / client name
    var clientInput = document.getElementById('pb-clientName') || document.getElementById('customerName');
    var client = (clientInput ? clientInput.value : 'Unnamed Client').trim() || 'Unnamed Client';
    
    // Grab system size (kWp)
    var sizeInput = document.getElementById('systemKwp');
    var size = sizeInput ? parseFloat(sizeInput.value) : 0;
    var sizeStr = size > 0 ? size.toFixed(2) + ' kWp' : '—';
    
    // Grab investment / system cost
    var costInput = document.getElementById('systemCost');
    var cost = costInput ? parseFloat(costInput.value) : 0;
    var cur = typeof activeCurrency !== 'undefined' ? activeCurrency : 'MYR';
    var curSymbol = cur === 'MYR' ? 'RM' : (cur === 'USD' ? '$' : cur);
    var costStr = cost > 0 ? curSymbol + ' ' + cost.toLocaleString(undefined, {minimumFractionDigits:0, maximumFractionDigits:0}) : '—';
    
    var record = {
      id: Date.now(),
      clientName: client,
      systemKwp: sizeStr,
      systemCost: costStr,
      currency: cur,
      date: new Date().toLocaleString(),
      type: exportType
    };
    
    history.push(record);
    localStorage.setItem('solar_proposals_history', JSON.stringify(history));
    pbUpdateTrackerUI();
  } catch (e) {
    console.error("Error recording proposal export:", e);
  }
}

function pbOpenHistoryModal() {
  try {
    var modal = document.getElementById('pb-history-modal');
    if (!modal) return;
    
    // Render list
    var history = JSON.parse(localStorage.getItem('solar_proposals_history') || '[]');
    var tableBody = document.getElementById('pb-history-table-body');
    var emptyState = document.getElementById('pb-history-empty');
    
    // Update Stats Card
    var totalEl = document.getElementById('modal-stat-total');
    var detailedEl = document.getElementById('modal-stat-detailed');
    if (totalEl) totalEl.textContent = BASELINE_PROPOSALS + history.length;
    if (detailedEl) detailedEl.textContent = history.length;
    
    if (tableBody) {
      tableBody.innerHTML = '';
      
      // Render baseline row at the top as an information row
      var baselineRow = document.createElement('tr');
      baselineRow.style.borderBottom = '1px solid #ECEEF1';
      baselineRow.style.background = 'rgba(15,21,33,0.01)';
      baselineRow.innerHTML = `
        <td style="padding:10px 12px; color:#9CA3AF; font-style:italic;">—</td>
        <td style="padding:10px 12px; font-weight:600; color:#4B5563;">Baseline Manual Proposals (Imported)</td>
        <td style="padding:10px 12px; color:#9CA3AF;">—</td>
        <td style="padding:10px 12px; color:#9CA3AF;">—</td>
        <td style="padding:10px 12px; text-align:center;"><span style="background:#E5E7EB; color:#4B5563; padding:2px 6px; border-radius:10px; font-size:7.5px; font-weight:700; letter-spacing:0.02em;">PDF/PPTX</span></td>
        <td style="padding:10px 12px; text-align:right; color:#F37021; font-weight:800; font-size:11px; font-family:var(--f-num); padding-right:16px;">72</td>
      `;
      tableBody.appendChild(baselineRow);
      
      if (history.length === 0) {
        if (emptyState) emptyState.style.display = 'block';
      } else {
        if (emptyState) emptyState.style.display = 'none';
        
        // Render detailed logs in reverse chronological order (newest first)
        for (var i = history.length - 1; i >= 0; i--) {
          (function() {
            var item = history[i];
            var row = document.createElement('tr');
            row.style.borderBottom = '1px solid #ECEEF1';
            row.style.transition = 'background 0.1s';
            row.onmouseover = function() { this.style.background = 'rgba(243,112,33,0.02)'; };
            row.onmouseout = function() { this.style.background = 'none'; };
            
            var typeBg = item.type === 'PDF' ? '#FEE2E2' : '#DBEAFE';
            var typeColor = item.type === 'PDF' ? '#B91C1C' : '#1E40AF';
            
            row.innerHTML = `
              <td style="padding:10px 12px; color:#6B7280; white-space:nowrap;">${item.date}</td>
              <td style="padding:10px 12px; font-weight:600; color:#0F1521; max-width:180px; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;">${item.clientName}</td>
              <td style="padding:10px 12px; color:#374151; font-family:var(--f-num);">${item.systemKwp}</td>
              <td style="padding:10px 12px; color:#374151; font-family:var(--f-num); font-weight:600;">${item.systemCost}</td>
              <td style="padding:10px 12px; text-align:center;">
                <span style="background:${typeBg}; color:${typeColor}; padding:2px 6px; border-radius:10px; font-size:7.5px; font-weight:700; letter-spacing:0.02em;">${item.type}</span>
              </td>
              <td style="padding:10px 12px; text-align:right; padding-right:16px;">
                <button onclick="pbDeleteHistoryItem(${item.id})" style="border:none; background:none; cursor:pointer; color:#9CA3AF; padding:2px; font-size:11px; transition:color 0.1s;" onmouseover="this.style.color='#ef4444'" onmouseout="this.style.color='#9CA3AF'">✕</button>
              </td>
            `;
            tableBody.appendChild(row);
          })();
        }
      }
    }
    
    modal.style.display = 'flex';
  } catch (e) {
    console.error("Error opening history modal:", e);
  }
}

function pbCloseHistoryModal() {
  try {
    var modal = document.getElementById('pb-history-modal');
    if (modal) modal.style.display = 'none';
  } catch (e) {}
}

function pbDeleteHistoryItem(id) {
  try {
    var history = JSON.parse(localStorage.getItem('solar_proposals_history') || '[]');
    var updated = history.filter(item => item.id !== id);
    localStorage.setItem('solar_proposals_history', JSON.stringify(updated));
    pbOpenHistoryModal();
    pbUpdateTrackerUI();
  } catch (e) {
    console.error("Error deleting history item:", e);
  }
}

function pbConfirmClearHistory() {
  if (confirm('Are you sure you want to clear all detailed proposal logs? (The baseline count of 72 will remain unchanged)')) {
    try {
      localStorage.setItem('solar_proposals_history', '[]');
      pbOpenHistoryModal();
      pbUpdateTrackerUI();
    } catch (e) {
      console.error("Error clearing history:", e);
    }
  }
}

function pbDownloadHistoryCSV() {
  try {
    var history = JSON.parse(localStorage.getItem('solar_proposals_history') || '[]');
    var csv = 'ID,Date,Client Name,System Size,Investment,Currency,Export Type\n';
    
    // Include baseline summary
    csv += 'baseline,N/A,Baseline Manual Proposals,72 proposals,N/A,N/A,PDF/PPTX\n';
    
    history.forEach(item => {
      // Escape values containing quotes
      var cleanClient = item.clientName.replace(/"/g, '""');
      var cleanCost = item.systemCost.replace(/"/g, '""');
      csv += `${item.id},"${item.date}","${cleanClient}","${item.systemKwp}","${cleanCost}",${item.currency},${item.type}\n`;
    });
    
    var blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
    var link = document.createElement("a");
    link.href = URL.createObjectURL(blob);
    link.setAttribute("download", "solar_proposals_tracker_log.csv");
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  } catch (e) {
    console.error("Error generating CSV download:", e);
  }
}

// Initialize on page script parse
pbInitProposalTracker();

/* ── section break ── */

(function() {
  // ── Pre-initialize PDF.js ──────────────────────────────────────────────────
  if (typeof pdfjsLib !== 'undefined') {
    pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
    console.log("[Lumi TNB Worker] PDF.js worker pre-initialized.");
  }
})();

// ── Dropzone Event Handlers ──────────────────────────────────────────────────
function tnbHandleDragOver(e) {
  e.preventDefault();
  const dz = document.getElementById('tnb-dropzone');
  if (dz) dz.classList.add('dragover');
}

function tnbHandleDragLeave(e) {
  e.preventDefault();
  const dz = document.getElementById('tnb-dropzone');
  if (dz) dz.classList.remove('dragover');
}

function tnbHandleDrop(e) {
  e.preventDefault();
  const dz = document.getElementById('tnb-dropzone');
  if (dz) dz.classList.remove('dragover');
  const files = e.dataTransfer.files;
  if (files && files.length) tnbProcessBatch(files);
}

function tnbHandleFileSelect(e) {
  const files = e.target.files;
  if (files && files.length) tnbProcessBatch(files);
  e.target.value = ''; // Reset file input
}

// ── Globals to hold extracted values ──
let tnbExtractedData = null;
let tnbExtrapolatedBills = [];

// Monthly weight factors based on regional temperature/aircon usage curves
const SEASONAL_WEIGHTS = {
  factory:     [0.96, 0.94, 1.04, 1.07, 1.09, 1.05, 1.02, 1.01, 0.98, 0.96, 0.94, 0.94], // factory load peaks in hot dry months
  office:      [0.93, 0.91, 1.06, 1.09, 1.12, 1.07, 1.03, 1.01, 0.97, 0.95, 0.93, 0.93], // HVAC peaks
  retail:      [0.97, 0.96, 1.03, 1.04, 1.06, 1.04, 1.02, 1.01, 0.98, 0.97, 0.96, 0.96], // Shopping malls
  residential: [0.94, 0.92, 1.06, 1.10, 1.12, 1.08, 1.02, 1.00, 0.96, 0.94, 0.93, 0.93], // Residential AC spikes
  coldroom:    [1.00, 1.00, 1.00, 1.00, 1.00, 1.00, 1.00, 1.00, 1.00, 1.00, 1.00, 1.00], // flat continuous load
};

// ── File Parsing Process ─────────────────────────────────────────────────────
async function tnbProcessFile(file) {
  if (!file) return;
  const ext = file.name ? file.name.split('.').pop().toLowerCase() : '';
  const allowedExts = ['pdf', 'jpg', 'jpeg', 'png', 'webp'];
  const allowedTypes = ['application/pdf', 'image/jpeg', 'image/png', 'image/jpg', 'image/webp'];
  if (!allowedExts.includes(ext) && !allowedTypes.includes(file.type)) {
    alert('Unsupported file type. Please upload a PDF, JPG, PNG, or WebP bill.');
    return;
  }

  // Open modal & enter processing state
  const modal = document.getElementById('tnb-parser-modal');
  if (modal) modal.style.display = 'flex';
  
  document.getElementById('tnb-modal-columns').style.display = 'none';
  document.getElementById('tnb-modal-processing').style.display = 'flex';
  document.getElementById('tnb-processing-status').textContent = 'Loading document...';
  
  tnbExtractedData = {
    customerName: '',
    accountNumber: '',
    tariffCategory: '',
    monthlyAmountRM: null,
    monthlyKwh: null,
    billMonth: '',
    history: [],
    afaRate: null
  };
  tnbExtrapolatedBills = [];

  try {
    if (ext === 'pdf' || file.type === 'application/pdf') {
      document.getElementById('tnb-processing-status').textContent = 'Reading PDF text vectors...';
      const arrayBuffer = await file.arrayBuffer();
      
      if (typeof pdfjsLib === 'undefined') {
        throw new Error('PDF.js renderer not loaded. Please ensure you are online.');
      }
      
      const pdfDoc = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
      let combinedLines = [];
      let allPageTexts = "";
      
      for (let pageNum = 1; pageNum <= pdfDoc.numPages; pageNum++) {
        try {
          const page = await pdfDoc.getPage(pageNum);
          const textContent = await page.getTextContent();
          
          if (textContent && textContent.items && textContent.items.length > 0) {
            const items = textContent.items.map(item => ({
              str: item.str || '',
              x: item.transform[4],
              y: item.transform[5],
              h: item.height || item.transform[3]
            }));
            
            // Sort items by Y coordinate descending (top of page to bottom)
            items.sort((a, b) => b.y - a.y);
            
            // Group items into rows using a tolerance threshold (e.g. 5 pixels)
            const rows = [];
            let currentRow = [];
            let lastY = null;
            const rowTolerance = 5;
            
            for (const item of items) {
              if (lastY === null || Math.abs(item.y - lastY) < rowTolerance) {
                currentRow.push(item);
              } else {
                currentRow.sort((a, b) => a.x - b.x);
                rows.push(currentRow);
                currentRow = [item];
              }
              lastY = item.y;
            }
            if (currentRow.length > 0) {
              currentRow.sort((a, b) => a.x - b.x);
              rows.push(currentRow);
            }
            
            const pageLines = rows.map(r => r.map(item => item.str).join(' '));
            combinedLines = combinedLines.concat(pageLines);
            allPageTexts += "\n" + pageLines.join("\n");
          }
        } catch (pageErr) {
          console.warn(`Error extracting text from page ${pageNum}:`, pageErr);
        }
      }
      
      const lines = combinedLines;
      const fullText = allPageTexts;

      // Technical Handover email? → route to the handover importer instead of the bill parser
      if (/#LUMI-HANDOVER/i.test(fullText) && typeof lhShowReview === 'function') {
        if (modal) modal.style.display = 'none';
        lhShowReview(lhParse(lines));
        return;
      }

      console.log("[Lumi TNB Coordinate Sort] Reconstructed text lines count:", lines.length);
      console.log("[Lumi TNB Coordinate Sort] First 15 lines:\n", lines.slice(0, 15).join('\n'));
      
      // If we have text content items, do coordinate-based layout sorting!
      if (lines.length > 5) {
        document.getElementById('tnb-processing-status').textContent = 'Sorting spatial coordinate lines...';
        
        // ── Rule-Based Anchor Extraction ──
        
        // 1. Account Number
        for (const line of lines) {
          const acctMatch = line.match(/\b(2\d{11}|1\d{11})\b/) ||
                            line.match(/\b(?:no\.?\s*akaun|akaun|acct|account)\s*:?\s*(\d{12})\b/i);
          if (acctMatch) {
            tnbExtractedData.accountNumber = acctMatch[1] || acctMatch[0];
            break;
          }
        }
        
        // 2. Tariff Category
        let tariffCategory = '';
        for (const line of lines) {
          if (/tarif/i.test(line)) {
            const m = line.match(/\b(Domestik|Komersial|Commercial|Industrial|Industri|Am|A|B|C1|C2|C3|D|E1|E2|E3|CM1|CM2|ID1|ID2|DM)\b/i);
            if (m) {
              tariffCategory = m[0].trim();
              const fullMatch = line.match(/tarif\s*:?\s*([a-z0-9\s\-\(\)\/]+)/i);
              if (fullMatch && fullMatch[1].toLowerCase().includes(m[0].toLowerCase())) {
                tariffCategory = fullMatch[1].trim();
              }
              break;
            }
          }
        }
        if (!tariffCategory) {
          for (const line of lines) {
            const m = line.match(/\b(Domestik|Komersial|Commercial|Industrial|Industri|Am|C1|C2|C3|CM1|CM2|ID1|ID2|DM)\b/i);
            if (m) {
              tariffCategory = m[0].trim();
              const descriptive = line.match(new RegExp('\\b' + m[0] + '\\s+[A-Za-z0-9\\-\\(\\)\\/]+', 'i'));
              if (descriptive) {
                tariffCategory = descriptive[0].trim();
              }
              break;
            }
          }
        }
        tnbExtractedData.tariffCategory = tariffCategory;
        
        // 3. Customer Name (look for uppercase line in top 25%, ignoring common boilerplate)
        const boilerplate = ['TENAGA', 'NASIONAL', 'BERHAD', 'AKAUN', 'INVOIS', 'MALAYSIA', 'TARIF', 'TEMPOH', 'JUMLAH', 'BAYARAN', 'KEDAI', 'STESEN', 'BIL', 'ELEKTRIK', 'ANDA'];
        let customerName = '';
        for (const line of lines.slice(0, 15)) {
          const m = line.match(/^[A-Z\s\-]{8,}/);
          if (m) {
            const candidate = m[0].trim();
            if (candidate.length > 6 && !boilerplate.some(word => candidate.includes(word))) {
              customerName = candidate;
              break;
            }
          }
        }
        tnbExtractedData.customerName = customerName;
        
        // 4. Current Month Bill Amount (RM)
        const chargeKeywords = ['jumlah perlu dibayar', 'jumlah bil', 'caj semasa', 'caj semasa rm', 'jumlah caj', 'total amount due', 'current charge'];
        for (const line of lines) {
          const lineL = line.toLowerCase();
          if (chargeKeywords.some(kw => lineL.includes(kw))) {
            const rmMatch = line.match(/RM\s*([\d,]+\.\d{2})/i) || line.match(/\b([\d,]+\.\d{2})\b/);
            if (rmMatch) {
              tnbExtractedData.monthlyAmountRM = parseFloat(rmMatch[1].replace(/,/g, ''));
              break;
            }
          }
        }
        // Fallback amount check: look for any RM value near the bottom of a block
        if (!tnbExtractedData.monthlyAmountRM) {
          for (const line of [...lines].reverse()) {
            const rmMatch = line.match(/RM\s*([\d,]+\.\d{2})/i);
            if (rmMatch) {
              tnbExtractedData.monthlyAmountRM = parseFloat(rmMatch[1].replace(/,/g, ''));
              break;
            }
          }
        }
        
        // 5. Current Month Consumption (kWh)
        let monthlyKwh = null;
        const kwhKeywords = ['jumlah penggunaan', 'total consumption'];
        for (const line of lines) {
          const lineL = line.toLowerCase();
          if (kwhKeywords.some(kw => lineL.includes(kw))) {
            const matches = line.match(/\b[\d,]+(?:\.\d+)?\b/g);
            if (matches && matches.length > 0) {
              const val = parseFloat(matches[matches.length - 1].replace(/,/g, ''));
              if (val > 0 && val < 100000) {
                monthlyKwh = val;
                break;
              }
            }
          }
        }
        if (!monthlyKwh) {
          for (const line of lines) {
            if (line.toLowerCase().includes("purata")) continue;
            const kwhMatch = line.match(/\b([\d,]+)\s*kWh\b/i);
            if (kwhMatch) {
              const val = parseFloat(kwhMatch[1].replace(/,/g, ''));
              if (val > 0 && val < 100000) {
                monthlyKwh = val;
                break;
              }
            }
          }
        }
        tnbExtractedData.monthlyKwh = monthlyKwh;
        
        // 6. Billing Month Date
        for (const line of lines) {
          const m = line.match(/\b(\d{2})[\.\-\/](\d{2})[\.\-\/](\d{4})\b/);
          if (m) {
            tnbExtractedData.billMonth = `${m[3]}-${m[2]}`;
            break;
          }
        }
        
        // 7. Historical Consumption Table (Index-Aligned Sequence Parser)
        const MONTH_MAP = {
          jan: '01', feb: '02', mac: '03', mar: '03', apr: '04', mei: '05', may: '05',
          jun: '06', jul: '07', ogos: '08', aug: '08', sep: '09', okt: '10', oct: '10',
          nov: '11', dis: '12', dec: '12'
        };

        const monthRegex = /\b(jan|feb|mac|mar|apr|mei|may|jun|jul|ogos|aug|sep|okt|oct|nov|dis|dec)[\-\/\'](\d{2,4})\b/gi;
        let extractedMonths = [];
        let maxMonthMatches = 0;
        let bestMonthLine = '';

        for (const line of lines) {
          monthRegex.lastIndex = 0;
          const matches = [...line.matchAll(monthRegex)];
          if (matches.length > maxMonthMatches) {
            maxMonthMatches = matches.length;
            bestMonthLine = line;
          }
        }

        if (maxMonthMatches >= 4) {
          monthRegex.lastIndex = 0;
          const matches = [...bestMonthLine.matchAll(monthRegex)];
          const finalMatches = matches.slice(-6);
          
          finalMatches.forEach(m => {
            const mName = m[1].toLowerCase();
            const mDigit = MONTH_MAP[mName];
            let yVal = m[2];
            if (yVal.length === 2) {
              yVal = '20' + yVal;
            }
            extractedMonths.push({
              month: mDigit,
              year: yVal,
              key: `${yVal}-${mDigit}`
            });
          });
          console.log("[Lumi TNB Parser] Extracted chronological months:", extractedMonths);
        }

        if (extractedMonths.length === 0) {
          const seenKeys = new Set();
          for (const line of lines) {
            if (line.toUpperCase().includes("MULAI") || line.toUpperCase().includes("TERDAPAT PERUBAHAN")) continue;
            monthRegex.lastIndex = 0;
            const matches = [...line.matchAll(monthRegex)];
            for (const m of matches) {
              const mName = m[1].toLowerCase();
              const mDigit = MONTH_MAP[mName];
              let yVal = m[2];
              if (yVal.length === 2) {
                yVal = '20' + yVal;
              }
              const key = `${yVal}-${mDigit}`;
              if (!seenKeys.has(key)) {
                seenKeys.add(key);
                extractedMonths.push({
                  month: mDigit,
                  year: yVal,
                  key: key
                });
              }
            }
          }
          extractedMonths = extractedMonths.slice(0, 6);
          extractedMonths.sort((a, b) => a.key.localeCompare(b.key));
          console.log("[Lumi TNB Parser] Fallback chronological months:", extractedMonths);
        }

        const extractedRMs = [];
        const rmPrefixRegex = /\((BS|AG)\)\s*RM\s*([\d,]+\.\d{2})/gi;
        for (const line of lines) {
          rmPrefixRegex.lastIndex = 0;
          const matches = [...line.matchAll(rmPrefixRegex)];
          for (const m of matches) {
            extractedRMs.push(parseFloat(m[2].replace(/,/g, '')));
          }
        }
        const finalRMs = extractedRMs.slice(0, 6);
        console.log("[Lumi TNB Parser] Extracted historical RMs:", finalRMs);

        let extractedKwhs = [];
        for (const line of lines) {
          if (line.toUpperCase().includes("KWH")) {
            const parts = line.split(/\s+/);
            const nums = [];
            for (const p of parts) {
              const pClean = p.replace(/,/g, '');
              if (/^\d+$/.test(pClean)) {
                const val = parseInt(pClean, 10);
                if (val >= 10 && val <= 100000) {
                  nums.push(val);
                }
              }
            }
            if (nums.length >= 4) {
              extractedKwhs = nums;
              console.log("[Lumi TNB Parser] Extracted kWh sequence line:", line, "->", nums);
              break;
            }
          }
        }

        const historyList = [];
        const nMonths = extractedMonths.length;
        for (let i = 0; i < nMonths; i++) {
          const m = extractedMonths[i];
          const rmVal = finalRMs[i] !== undefined ? finalRMs[i] : 0.0;
          const kwhVal = extractedKwhs[i] !== undefined ? extractedKwhs[i] : 0;
          historyList.push({
            month: m.month,
            year: m.year,
            rm: rmVal,
            kwh: kwhVal
          });
        }

        if (historyList.length > 0) {
          historyList.sort((a,b) => (a.year + a.month).localeCompare(b.year + b.month));
          tnbExtractedData.history = historyList;
          console.log("[Lumi TNB Parser] Final Refined History:", historyList);
        }

        // 8. Automated AFA Rate Extraction
        let totalAfaKwh = 0;
        let totalAfaVal = 0.0;
        const afaRegex = /AFA\s*\(\s*([\d,]+)\s*kWh\s*,\s*(-?RM\s*[\d\.]+)\s*\/\s*kWh\s*\)/gi;
        let afaMatch;
        while ((afaMatch = afaRegex.exec(fullText)) !== null) {
          const kwh = parseInt(afaMatch[1].replace(/,/g, ''), 10);
          const rate = parseFloat(afaMatch[2].replace(/RM/i, '').replace(/\s/g, ''));
          if (!isNaN(kwh) && !isNaN(rate)) {
            totalAfaKwh += kwh;
            totalAfaVal += kwh * rate;
            console.log(`[Lumi TNB Parser] Found AFA match: kwh=${kwh}, rate=${rate}`);
          }
        }
        if (totalAfaKwh > 0) {
          tnbExtractedData.afaRate = totalAfaVal / totalAfaKwh;
          console.log(`[Lumi TNB Parser] Calculated Weighted Average AFA Rate: ${tnbExtractedData.afaRate} RM/kWh`);
        } else {
          tnbExtractedData.afaRate = null;
        }
      }
    }
    
    // Check if we parsed any valid billing metric (amount or kWh or account)
    const isValid = tnbExtractedData.monthlyAmountRM || tnbExtractedData.monthlyKwh || tnbExtractedData.accountNumber;
    
    if (isValid) {
      // Show results layout
      document.getElementById('tnb-modal-processing').style.display = 'none';
      document.getElementById('tnb-modal-columns').style.display = 'grid';
      
      document.getElementById('tnb-extrap-panel').style.display = 'flex';
      document.getElementById('tnb-scanned-panel').style.display = 'none';
      
      // Update fields
      document.getElementById('tnb-res-name').value = tnbExtractedData.customerName || 'SOLAR CLIENT';
      document.getElementById('tnb-res-account').value = tnbExtractedData.accountNumber || '—';
      document.getElementById('tnb-res-month').value = tnbExtractedData.billMonth || new Date().toISOString().slice(0,7);
      
      document.getElementById('tnb-res-kpi-amount').textContent = tnbExtractedData.monthlyAmountRM ? 'RM ' + tnbExtractedData.monthlyAmountRM.toLocaleString('en-MY', {minimumFractionDigits:2}) : 'RM —';
      document.getElementById('tnb-res-kpi-kwh').textContent = tnbExtractedData.monthlyKwh ? tnbExtractedData.monthlyKwh.toLocaleString('en-MY') + ' kWh' : '— kWh';
      
      const afaEl = document.getElementById('tnb-res-kpi-afa');
      if (afaEl) {
        afaEl.textContent = tnbExtractedData.afaRate !== null ? tnbExtractedData.afaRate.toFixed(4) : '—';
      }
      
      // Map extracted tariff category to select element
      tnbMapTariffSelect(tnbExtractedData.tariffCategory);
      
      // Pre-fill extrapolation building preset from standard input selector if exists
      const dashboardPreset = document.getElementById('buildingType')?.value;
      if (dashboardPreset && SEASONAL_WEIGHTS[dashboardPreset]) {
        document.getElementById('tnb-extrap-building').value = dashboardPreset;
      }
      
      tnbUpdatePreviewGrid();
      tnbApplyBtnState(true);
      tnbToast('✓ Real PDF text vectors parsed successfully');
    } else {
      // Scanned fallback
      tnbShowScannedFallback();
    }
  } catch (err) {
    console.error("PDF Parsing failure:", err);
    tnbShowScannedFallback();
  }
}

// ── Map Extracted Tariff Name to Select Element ──────────────────────────────
function tnbMapTariffSelect(rawTariff) {
  if (!rawTariff) return;
  const t = rawTariff.toLowerCase();
  const sel = document.getElementById('tnb-res-tariff-select');
  
  if (t.includes('domestik') || t.includes('dom-gen') || t.match(/ a /) || t.match(/\x08a\x08/)) {
    sel.value = 'dom-gen';
  } else if (t.includes('tou') && t.includes('dom')) {
    sel.value = 'dom-tou';
  } else if (t.match(/ b /) || t.match(/ d /) || t.match(/\x08b\x08/) || t.match(/\x08d\x08/) || t.includes('low voltage') || t.includes('lv general') || t.includes('cm1') || t.includes('id1')) {
    sel.value = 'nd-lv-gen';
  } else if (t.includes('c1') || t.includes('e1') || t.includes('medium voltage') || t.includes('cm2') || t.includes('id2')) {
    sel.value = 'nd-mv-gen';
  } else if (t.includes('c2') || t.includes('e2') || t.includes('cm3') || t.includes('id3')) {
    sel.value = 'nd-mv-tou';
  } else if (t.includes('c3')) {
    sel.value = 'nd-hv-gen';
  } else {
    // Default fallback
    sel.value = 'nd-lv-gen';
  }
}

// ── Display Manual Entry Fallback for Scanned Bills ──────────────────────────
function tnbShowScannedFallback() {
  document.getElementById('tnb-modal-processing').style.display = 'none';
  document.getElementById('tnb-modal-columns').style.display = 'grid';
  
  document.getElementById('tnb-extrap-panel').style.display = 'none';
  document.getElementById('tnb-scanned-panel').style.display = 'flex';
  
  // Clear fields
  document.getElementById('tnb-res-name').value = 'SOLAR CLIENT';
  document.getElementById('tnb-res-account').value = '—';
  document.getElementById('tnb-res-month').value = new Date().toISOString().slice(0, 7);
  
  document.getElementById('tnb-res-kpi-amount').textContent = 'RM —';
  document.getElementById('tnb-res-kpi-kwh').textContent = '— kWh';
  
  const afaEl = document.getElementById('tnb-res-kpi-afa');
  if (afaEl) afaEl.textContent = '—';
  tnbExtractedData.afaRate = null;
  
  document.getElementById('tnb-wiz-amount').value = '';
  document.getElementById('tnb-wiz-kwh').value = '';
  
  tnbApplyBtnState(false); // Disable until inputs entered
  tnbToast('⚠️ Scanned layout: Manual helper activated');
}

// ── Enable / Disable Apply Button ──
function tnbApplyBtnState(enabled) {
  const btn = document.getElementById('tnb-apply-btn');
  if (btn) {
    btn.disabled = !enabled;
    btn.style.opacity = enabled ? '1' : '0.5';
    btn.style.cursor = enabled ? 'pointer' : 'not-allowed';
  }
}

// ── Update Wizard manual inputs ──
function tnbWizInputChanged() {
  const amt = parseFloat(document.getElementById('tnb-wiz-amount').value) || 0;
  const kwh = parseFloat(document.getElementById('tnb-wiz-kwh').value) || 0;
  
  document.getElementById('tnb-res-kpi-amount').textContent = amt > 0 ? 'RM ' + amt.toLocaleString('en-MY', {minimumFractionDigits:2}) : 'RM —';
  document.getElementById('tnb-res-kpi-kwh').textContent = kwh > 0 ? kwh.toLocaleString('en-MY') + ' kWh' : '— kWh';
  
  tnbExtractedData.monthlyAmountRM = amt > 0 ? amt : null;
  tnbExtractedData.monthlyKwh = kwh > 0 ? kwh : null;
  
  const isValid = amt > 0 || kwh > 0;
  tnbApplyBtnState(isValid);
  
  // Re-generate list items preview in the background (we will extrapolate flatly for manual fallback)
  tnbUpdatePreviewGrid();
}

// ── Update Extrapolated 12-Month Preview Grid ─────────────────────────────────
function tnbUpdatePreviewGrid() {
  const method = document.getElementById('tnb-extrap-method').value || 'curve';
  const buildPreset = document.getElementById('tnb-extrap-building').value || 'factory';
  const previewDiv = document.getElementById('tnb-preview-list');
  
  if (!previewDiv) return;
  previewDiv.innerHTML = '';
  
  const baseAmt = tnbExtractedData.monthlyAmountRM || parseFloat(document.getElementById('tnb-wiz-amount').value) || 0;
  const baseKwh = tnbExtractedData.monthlyKwh || parseFloat(document.getElementById('tnb-wiz-kwh').value) || 0;
  
  if (baseAmt <= 0) {
    previewDiv.innerHTML = '<div style="font-style:italic;text-align:center;padding:10px 0;">Enter bill values or upload PDF to see grid preview</div>';
    return;
  }
  
  // Determine Month index (0=Jan, 11=Dec) from billMonth
  const bMonthStr = document.getElementById('tnb-res-month').value || '';
  let mIndex = 0; // Default Jan
  if (bMonthStr && bMonthStr.includes('-')) {
    const parts = bMonthStr.split('-');
    mIndex = parseInt(parts[1]) - 1; // 0-indexed
    if (mIndex < 0 || mIndex > 11) mIndex = 0;
  }
  
  tnbExtrapolatedBills = Array(12).fill(0);
  const monthLabels = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sep","Oct","Nov","Dec"];
  
  // 1. If we have multiple historical months extracted, pre-populate them!
  if (tnbExtractedData.history && tnbExtractedData.history.length > 0 && method === 'curve') {
    // We map history items into our 12-month array
    tnbExtractedData.history.forEach(item => {
      const idx = parseInt(item.month) - 1;
      if (idx >= 0 && idx < 12) {
        tnbExtrapolatedBills[idx] = item.rm;
      }
    });
  }
  
  // 2. Extrapolate remaining empty slots
  const weights = SEASONAL_WEIGHTS[buildPreset] || SEASONAL_WEIGHTS.coldroom;
  const baseWeight = weights[mIndex];
  
  for (let i = 0; i < 12; i++) {
    // If we already have a historical month value, keep it. Else fill it.
    if (tnbExtrapolatedBills[i] === 0) {
      if (method === 'flat') {
        tnbExtrapolatedBills[i] = baseAmt;
      } else if (method === 'curve') {
        const weight = weights[i];
        tnbExtrapolatedBills[i] = (baseAmt / baseWeight) * weight;
      } else {
        // empty method: only keep current month
        tnbExtrapolatedBills[i] = (i === mIndex) ? baseAmt : 0;
      }
    }
  }
  
  // Render list in UI
  tnbExtrapolatedBills.forEach((val, i) => {
    const isBaseMonth = i === mIndex;
    const isHistory = tnbExtractedData.history && tnbExtractedData.history.some(item => (parseInt(item.month) - 1) === i);
    
    let bullet = '•';
    let labelColor = 'var(--ink-mute)';
    let valWeight = 'normal';
    
    if (isBaseMonth) {
      bullet = '⭐';
      labelColor = 'var(--ink)';
      valWeight = '700';
    } else if (isHistory) {
      bullet = '✓';
      labelColor = 'var(--ink)';
      valWeight = '600';
    }
    
    const valText = val > 0 ? 'RM ' + Math.round(val).toLocaleString('en-MY') : '—';
    
    const div = document.createElement('div');
    div.style.cssText = `display:flex;justify-content:space-between;align-items:center;color:${labelColor};font-weight:${valWeight};`;
    div.innerHTML = `<span>${bullet} ${monthLabels[i]}</span><span>${valText}</span>`;
    previewDiv.appendChild(div);
  });
}

// ── Apply Data to FPT Form Fields ───────────────────────────────────────────
function tnbApply() {
  window.tnbIsApplying = true; // Set applying flag to block FPT watcher
  const name = document.getElementById('tnb-res-name').value;
  const tariffCategory = document.getElementById('tnb-res-tariff-select').value;
  
  // 1. Map Name to customerName
  if (name) {
    const nameInp = document.getElementById('customerName');
    if (nameInp) {
      nameInp.value = name;
      nameInp.dispatchEvent(new Event('input', { bubbles: true }));
    }
  }
  
  // 2. Map Tariff dropdown
  if (tariffCategory) {
    const tariffSel = document.getElementById('tariffCategory');
    if (tariffSel) {
      tariffSel.value = tariffCategory;
      tariffSel.dispatchEvent(new Event('change', { bubbles: true }));
      tariffSel.dispatchEvent(new Event('input', { bubbles: true }));
      if (typeof applyTariffCategory === 'function') {
        applyTariffCategory();
      }
    }
  }

  // 2.5 Map AFA Rate
  if (tnbExtractedData.afaRate !== null) {
    const afaInp = document.getElementById('afaRate');
    if (afaInp) {
      afaInp.value = tnbExtractedData.afaRate.toFixed(4);
      afaInp.dispatchEvent(new Event('input', { bubbles: true }));
    }
  }
  
  // 3. Populate Monthly Bills Grid
  if (tnbExtrapolatedBills && tnbExtrapolatedBills.length === 12) {
    tnbExtrapolatedBills.forEach((val, i) => {
      // Find dynamically generated input elements: id="bill_0", id="bill_1", ..., id="bill_11"
      const inp = document.getElementById('bill_' + i);
      if (inp) {
        inp.value = val > 0 ? val.toFixed(2) : '';
        inp.dispatchEvent(new Event('input', { bubbles: true }));
      }
    });
    
    // Recalculate averages and FPT projections
    if (typeof updateAverages === 'function') {
      updateAverages();
    }
    
    // Defer calculate to ensure any microtask event loop triggers from programmatically setting inputs
    // are processed first, and the final calculate resets _inputsDirty to false last.
    setTimeout(() => {
      if (typeof calculate === 'function') {
        calculate();
        console.log("[Lumi TNB Parser] Deferred calculation executed. Inputs synced.");
      }
      window.tnbIsApplying = false; // Reset applying flag after calculate finishes
    }, 250);
  } else {
    window.tnbIsApplying = false; // Reset applying flag if grid empty
  }
  
  tnbClose();
  tnbToast('✓ Bill data successfully applied to FPT');
}

// ── Close Modal ──
function tnbClose() {
  const modal = document.getElementById('tnb-parser-modal');
  if (modal) modal.style.display = 'none';
  document.getElementById('tnb-file-input').value = '';
}

// ── Brief success toast ──
function tnbToast(msg) {
  const existing = document.getElementById('tnb-toast-el');
  if (existing) existing.remove();
  const t = document.createElement('div');
  t.id = 'tnb-toast-el';
  t.textContent = msg;
  t.style.cssText = 'position:fixed;bottom:22px;right:22px;background:#1F2937;border:1px solid #374151;border-left:3px solid var(--accent);padding:10px 16px;font-size:10.5px;font-weight:600;color:#fff;font-family:var(--f-body);z-index:99999;box-shadow:0 4px 20px rgba(0,0,0,.3);border-radius:4px;';
  document.body.appendChild(t);
  setTimeout(() => t.remove(), 3000);
}

/* ── section break ── */

// ═══ WORKFLOW STEPPER — completion checks + render ═══
function wfSteps() {
  const val = id => (document.getElementById(id)?.value || '').trim();
  let billsOk = false;
  for (let i = 0; i <= 12; i++) {
    const el = document.getElementById('bill_' + i) || document.getElementById('bill-' + i);
    if (el && el.value) { billsOk = true; break; }
  }
  const tariffOk = !!val('tariffCategory');
  const calcOk = !!window._lastSummary;
  const propOk = calcOk && !!val('pb-clientName');
  let quoteOk = false;
  try {
    const client = val('qg-client').toLowerCase();
    if (client && typeof crmqLoad === 'function') quoteOk = crmqLoad().some(q => (q.client || '').trim().toLowerCase() === client);
  } catch (e) {}
  const jump = (tab, sel) => { switchTab(tab); if (sel) setTimeout(() => document.querySelector(sel)?.scrollIntoView({ behavior: 'smooth', block: 'center' }), 100); };
  const steps = [
    { label: 'Client Bills',     ok: billsOk && !window._wfDemo, go: () => jump('projection', '#billsGrid') },
    { label: 'Tariff & System',  ok: tariffOk, go: () => jump('projection', '#tariffCategory') },
    { label: 'Calculate FPT',    ok: calcOk,   go: () => jump('projection', '#pane-projection .controls') },
    { label: 'Build Proposal',   ok: propOk,   go: () => jump('proposal') },
    { label: 'Quotation & Log',  ok: quoteOk,  go: () => jump('quotation') },
  ];
  // Progressive: a step only counts once every step before it is complete,
  // so Clear Bills (new client) resets the whole strip instead of leaving
  // stale ticks from the previous job's residual data.
  let prev = true;
  for (const s of steps) { s.ok = s.ok && prev; prev = s.ok; }
  return steps;
}

function wfUpdate() {
  const wrap = document.getElementById('workflowStepper');
  if (!wrap) return;
  const steps = wfSteps();
  window._wfSteps = steps;
  const firstOpen = steps.findIndex(s => !s.ok);
  wrap.innerHTML = steps.map((s, i) => {
    const state = s.ok ? 'done' : (i === firstOpen ? 'current' : '');
    return '<button type="button" class="wf-step ' + state + '" onclick="window._wfSteps[' + i + '].go()" title="' +
      (s.ok ? 'Done — click to revisit' : 'Step ' + (i + 1) + ' of ' + steps.length) + '">' +
      '<span class="wf-num">' + (s.ok ? '✓' : (i + 1)) + '</span>' +
      '<span class="wf-lbl">' + s.label + '</span></button>';
  }).join('');

  const pbar = document.getElementById('wfProgressBar');
  if (pbar) {
    const doneCount = steps.filter(s => s.ok).length;
    const pct = (doneCount / steps.length) * 100;
    pbar.style.width = pct + '%';
  }
}

(function () {
  // Sample data must not tick steps: flag any loadSample() call (auto-init or
  // button), clear it the moment the user actually edits an FPT input.
  if (typeof loadSample === 'function') {
    const _wfOrigLoadSample = loadSample;
    window.loadSample = function () { window._wfDemo = true; return _wfOrigLoadSample.apply(this, arguments); };
  }
  document.addEventListener('input', e => {
    if (e.target && e.target.closest && e.target.closest('#pane-projection')) window._wfDemo = false;
  }, true);

  // Single-phase supply caps the system — point at the built-in template
  document.addEventListener('change', e => {
    if (e.target && e.target.id === 'fptPhase' && e.target.value === 'single' && typeof tnbToast === 'function') {
      tnbToast('⚡ Single-phase supply — consider the built-in "Single-Phase Max 7.20 kWp / 5 kWac" template (Proposal → Templates)');
    }
  }, true);

  let wfTimer = null;
  const sched = () => { clearTimeout(wfTimer); wfTimer = setTimeout(wfUpdate, 250); };
  ['input', 'change', 'click'].forEach(ev => document.addEventListener(ev, sched, true));
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', wfUpdate);
  else wfUpdate();
  // loadSample()/restore run after DOMContentLoaded without firing events — refresh once they settle
  setTimeout(wfUpdate, 900);
})();

// ═══ FINANCING SLIDE — Loan option on/off (some sites can't take a loan) ═══
// Loan on/off toggle (for mosques/JMBs that can't take a bank loan) — just stores
// state; the actual show/hide + numbering is centralised in pbFinApplyMode().
function pbSetFinLoan(on){
  try{ localStorage.setItem('lumi_pb-fin-loan-on', on ? '1':'0'); }catch(e){}
  var cb=document.getElementById('pb-fin-loan-on'); if(cb) cb.checked=on;
  pbFinApplyMode();
}

// Single source of truth for the Financing slide's payment routes.
//  • Credit Card 0% box  → residential only (hidden for commercial)
//  • Bank Financing box  → follows the loan on/off toggle
//  • Bank tenure         → residential "up to 10 years", commercial "up to 15 years"
//  • Numerals (I/II/III) → assigned in the order boxes are actually visible
function pbFinApplyMode(){
  var isRes = !(typeof pbState !== 'undefined' && pbState.type === 'commercial');
  var loanOn = true;
  try{ var s = localStorage.getItem('lumi_pb-fin-loan-on'); loanOn = (s===null) ? true : (s==='1'); }catch(e){}
  var cb=document.getElementById('pb-fin-loan-on'); if(cb) cb.checked=loanOn;

  var showCC   = isRes;     // credit card = residential only
  var showLoan = loanOn;    // bank financing = loan toggle

  var boxOut  = document.getElementById('pb-fincolumn-outright');
  var boxCC   = document.getElementById('pb-fin-box-cc');
  var boxLoan = document.getElementById('pb-fincolumn-loan');
  if(boxCC)   boxCC.style.display   = showCC   ? 'flex' : 'none';
  if(boxLoan) boxLoan.style.display = showLoan ? 'flex' : 'none';

  // Numerals + titles in visible order
  var roman=['I','II','III','IV'], n=0;
  function num(){ return roman[n++]; }
  var mt=document.getElementById('pb-fin-milestone-title');
  if(mt) mt.textContent = num()+'. '+(isRes ? 'Outright Purchase' : 'Milestone-Based Billing');
  if(showCC){ var cct=document.getElementById('pb-fin-cc-title'); if(cct) cct.textContent = num()+'. Credit Card 0%'; }
  if(showLoan){ var lt=document.getElementById('pb-fin-loan-title'); if(lt) lt.textContent = num()+'. Bank Financing'; }

  // Hero highlight: Credit Card for residential, Milestone/Outright for commercial
  if(boxOut) boxOut.classList.toggle('pbf-primary', !isRes);
  if(boxCC)  boxCC.classList.toggle('pbf-primary', isRes);

  // Bank tenure copy — 10yr residential / 15yr commercial
  var tenY = isRes ? 10 : 15;
  var tl=document.getElementById('pb-fin-loan-tenure'); if(tl) tl.textContent = 'Tenure up to '+tenY+' years';

  // Bank partner logos only relevant when the bank route shows
  var partners=document.getElementById('pb-fin-partners'); if(partners) partners.style.display = showLoan ? 'flex' : 'none';

  // Header subtitle reflects how many routes are visible
  var count = 1 + (showCC?1:0) + (showLoan?1:0);
  var sub=document.getElementById('pb-fin-subtitle');
  if(sub) sub.textContent = count>=3 ? 'Three flexible ways to power your project forward.'
                          : count===2 ? 'Two smart ways to power your project forward.'
                          : 'A clear, milestone-based path to power your project forward.';

  // Bottom row: Financing Terms box + grid reflow + copy
  var finBox=document.getElementById('pb-fin-box-financing');
  if(finBox) finBox.style.display = (showLoan||showCC) ? 'flex' : 'none';
  var grid=document.getElementById('pb-fin-bottomgrid');
  if(grid) grid.style.gridTemplateColumns = (showLoan||showCC) ? '1.5fr 1fr 1.6fr' : '1.5fr 1.6fr';
  var ft=document.getElementById('pb-fin-terms-text');
  if(ft){
    var parts=[];
    if(showCC)   parts.push('Credit card 0% instalments: 36 or 48 months.');
    if(showLoan) parts.push('Bank financing tenure up to '+tenY+' years. Subject to approval.');
    ft.innerHTML = parts.join('<br>') || 'Milestone-based billing, payable within 14 days.';
  }
  var ct=document.getElementById('pb-fin-cta-title');
  if(ct) ct.textContent = (showLoan||showCC) ? "Let's Find the Right Payment Plan" : "Let's Power Your Project Forward";
  var cs=document.getElementById('pb-fin-cta-sub');
  if(cs) cs.textContent = (showLoan||showCC) ? 'Speak with our Solar Solutions Team to explore the payment option that fits your budget.'
                                             : 'Speak with our Solar Solutions Team to get your project moving.';

  // Control-panel pill label
  var st=document.getElementById('pb-fin-loan-state'); if(st){ st.textContent = loanOn?'ON':'OFF'; st.style.color = loanOn?'var(--accent)':'var(--ink-mute)'; }
  var hn=document.getElementById('pb-fin-loan-hint'); if(hn) hn.textContent = loanOn ? '— shows the bank financing option' : '— milestone billing only';
}
// Apply saved state on load
document.addEventListener('DOMContentLoaded', function(){
  setTimeout(function(){
    var saved=null; try{ saved=localStorage.getItem('lumi_pb-fin-loan-on'); }catch(e){}
    pbSetFinLoan(saved===null ? true : saved==='1');
  }, 700);
});

// ═══ PROPOSAL SYSTEM TEMPLATES — built-ins + user-saved, one-click apply ═══
// Built-ins: the "last system before the next SEDA/CAS threshold" ladder.
var PB_TPL_KEY='lumi_pb_templates_v1';
var PB_TPL_BUILTIN=[{
  id:'builtin-resmax', builtin:true, mode:'residential',
  name:'Residential Max — 18.72 kWp / 15 kWac',
  note:'Cap-off before a government (CAS) study is required. Offer as Option B for clients sizing 19 kWp+.',
  kwp:18.72, kwac:15, wattage:720, price:68328,
  inverter:'tier-1 inverter 15KTL-X1', invQty:1, bessKwh:16, bessUnits:1
},{
  id:'builtin-singlephase', builtin:true, mode:'residential',
  name:'Single-Phase Max — 7.20 kWp / 5 kWac',
  note:'Largest system on a single-phase supply. Use when Electrical Phase in the FPT is Single-Phase.',
  kwp:7.20, kwac:5, wattage:720, price:26280,
  inverter:'Tier-1 String Inverter (single-phase)', invQty:1, bessKwh:16, bessUnits:1
},{
  id:'builtin-commax', builtin:true, mode:'commercial',
  name:'Commercial Max — 90.00 kWp / 72 kWac',
  note:'Largest C&I system with no CAS required (SEDA: assessment starts >72 kW installed). Offer before committing clients to a CAS study (RM 1,000 + lead-time).',
  kwp:90.00, kwac:72, wattage:720, price:243000,
  inverter:'Tier-1 String Inverter (C&I)', invQty:2, bessKwh:0, bessUnits:0
}];
function pbTplLoad(){ try{ return JSON.parse(localStorage.getItem(PB_TPL_KEY)||'[]'); }catch(e){ return []; } }
function pbTplAll(){ return PB_TPL_BUILTIN.concat(pbTplLoad()); }
function pbTplRender(){
  var box=document.getElementById('pb-tpl-list'); if(!box) return;
  var esc = typeof crmEsc==='function' ? crmEsc : function(x){ return String(x); };
  box.innerHTML=pbTplAll().map(function(t){
    return '<div style="background:#fff;border:1px solid #ECEEF1;border-radius:8px;padding:10px 12px;">'
      +'<div style="display:flex;justify-content:space-between;align-items:flex-start;gap:8px;">'
        +'<div>'
          +'<div style="font-size:11px;font-weight:800;color:#1F2020;line-height:1.3;">'+esc(t.name)+(t.builtin?' <span style="font-size:8px;font-weight:700;color:var(--accent);border:1px solid var(--accent);border-radius:8px;padding:0 5px;vertical-align:1px;">BUILT-IN</span>':'')+'</div>'
          +'<div style="font-family:var(--f-num);font-size:9.5px;color:#8C95A2;margin-top:3px;">'
            +t.kwp+' kWp · '+t.kwac+' kWac · '+(t.bessUnits>0? (t.bessKwh*t.bessUnits)+' kWh battery · ':'')+'RM '+Number(t.price).toLocaleString('en-MY')
          +'</div>'
          +(t.note? '<div style="font-size:8.5px;color:#A6AEB8;line-height:1.4;margin-top:3px;">'+esc(t.note)+'</div>':'')
        +'</div>'
        +'<div style="display:flex;flex-direction:column;gap:4px;flex-shrink:0;">'
          +'<button onclick="pbTplApply(\''+t.id+'\')" style="border:none;background:var(--accent);color:#fff;font-weight:800;font-size:9.5px;padding:5px 12px;border-radius:4px;cursor:pointer;">Apply</button>'
          +(t.builtin?'':'<button onclick="pbTplDelete(\''+t.id+'\')" style="border:none;background:#ECEEF1;color:#5C6470;font-weight:700;font-size:9px;padding:4px 10px;border-radius:4px;cursor:pointer;">Delete</button>')
        +'</div>'
      +'</div></div>';
  }).join('');
}
function pbTplApply(id){
  var t=pbTplAll().find(function(x){return x.id===id;}); if(!t) return;
  if(t.mode && typeof pbState!=='undefined' && pbState.type!==t.mode && typeof pbSetType==='function') pbSetType(t.mode);
  var setv=function(fid,val){ var e=document.getElementById(fid); if(e){ e.value=val; if(e.dataset) e.dataset.manual=''; } };
  // FPT system definition (drives every downstream number)
  setv('systemKwp',t.kwp); setv('systemKwac',t.kwac); setv('panelWattage',t.wattage);
  setv('systemCost',t.price); setv('numPanelsOverride','');
  // Proposal package fields
  var pnl = t.wattage>0 ? Math.ceil(t.kwp*1000/t.wattage) : '';
  setv('pb-inverterBrand',t.inverter);
  setv('pb-kwp',t.kwp); setv('pb-panels',pnl);
  setv('pb-eq-prem-kwp',t.kwp); setv('pb-eq-prem-panels-in',pnl); setv('pb-eq-prem-invqty-in',t.invQty||1);
  var pr=document.getElementById('pb-eq-prem-price-in'); if(pr){ pr.value=t.price||''; if(pr.dataset) pr.dataset.manual = t.price ? '1' : ''; }
  // Residential battery fields only — a C&I template must not disturb them
  if((t.mode||'residential')!=='commercial'){
    setv('pb-eq-bess-kwh-in',t.bessKwh||0); 
    setv('pb-eq-bess-units-in',t.bessUnits||0);
    setv('pb-eq-bess-extra', Math.max(0, (t.bessUnits || 1) - 1));
  }
  if(typeof pbShowSlide==='function'){ try{ pbShowSlide('equipment'); }catch(e){} }
  if(typeof pbUpdateEquipment==='function') pbUpdateEquipment();
  if(typeof calculate==='function') calculate();
  if(typeof tnbToast==='function') tnbToast('✓ Template applied: '+t.name);
}
function pbTplSaveCurrent(){
  var name=prompt('Template name?','My Package'); if(!name) return;
  var g=function(id,d){ var e=document.getElementById(id); return e && e.value!=='' ? e.value : d; };
  var list=pbTplLoad();
  list.push({ id:'tpl-'+Date.now(), mode:(typeof pbState!=='undefined'? pbState.type:'residential'), name:name,
    kwp:parseFloat(g('systemKwp',0))||0, kwac:parseFloat(g('systemKwac',0))||0, wattage:parseFloat(g('panelWattage',720))||720,
    price:parseFloat(g('systemCost',0))||0, inverter:g('pb-inverterBrand','tier-1 inverter'), invQty:parseInt(g('pb-eq-prem-invqty-in',1))||1,
    bessKwh:parseFloat(g('pb-eq-bess-kwh-in',0))||0, bessUnits:parseInt(g('pb-eq-bess-units-in',0))||0 });
  localStorage.setItem(PB_TPL_KEY, JSON.stringify(list));
  pbTplRender();
  if(typeof tnbToast==='function') tnbToast('✓ Template saved: '+name);
}
function pbTplDelete(id){
  var l=pbTplLoad().filter(function(x){return x.id!==id;});
  localStorage.setItem(PB_TPL_KEY, JSON.stringify(l));
  pbTplRender();
}
if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', pbTplRender);
else pbTplRender();

// ═══ TECHNICAL HANDOVER IMPORTER — parses #LUMI-HANDOVER block from the
//     Google Form notification email PDF (routed here by tnbProcessFile) ═══

// Fields that auto-fill Lumi inputs; everything else shows as reference-only.
const LH_TARGETS = [
  { match: 'clientname',       label: 'Customer Name (FPT + Proposal)', ids: ['customerName', 'pb-clientName'] },
  { match: 'projectlocation',  label: 'Site Address (Proposal)',        ids: ['pb-address'] },
  { match: 'systemsizekwp',    label: 'System Size DC (kWp)',           ids: ['systemKwp'],         num: true },
  { match: 'panelquantity',    label: 'Number of Panels',               ids: ['numPanelsOverride'], num: true },
  { match: 'panelwattage',     label: 'Panel Wattage (W)',              ids: ['panelWattage'],      num: true },
  { match: 'invertersizekwac', label: 'System Size AC (kWac)',          ids: ['systemKwac'],        num: true },
  { match: 'batterysize',      label: 'Battery Size (kWh)',             ids: ['fptBatteryKwh'],     num: true },
  { match: 'recommendedbattery', label: 'Battery Quantity',             ids: ['fptBatteryQty'],     num: true },
  { match: 'projecttype',      label: 'NEM Consumer Type',              special: 'nemType' },
  { match: 'phase',            label: 'Electrical Phase',               special: 'phase' },
];

function lhParse(lines) {
  const fields = [];
  let inside = false;
  for (const raw of lines) {
    const line = String(raw).trim();
    if (/#LUMI-HANDOVER.*BEGIN/i.test(line)) { inside = true; continue; }
    if (/#LUMI-HANDOVER\s*END/i.test(line)) break;
    if (!inside || line.indexOf('::') === -1) continue;
    const idx = line.indexOf('::');
    const key = line.slice(0, idx).replace(/\s+/g, ' ').trim();
    let val = line.slice(idx + 2).replace(/\s+/g, ' ').trim();
    if (/^https?:\s*\/\//i.test(val)) val = val.replace(/\s+/g, ''); // pdf.js splits URLs with spaces
    if (!key) continue;
    const norm = key.toLowerCase().replace(/[^a-z0-9]/g, '');
    // prefix match: "Panel Wattage (W)" → panelwattage…, but "…name as ClientName" must NOT hit clientname
    const target = LH_TARGETS.find(t => norm.startsWith(t.match)) || null;
    const empty = !val || val === '-' || /^n\/?a$/i.test(val);
    fields.push({ key, val, norm, target, empty });
  }
  return fields;
}

function lhShowReview(fields) {
  let modal = document.getElementById('lh-review-modal');
  if (!modal) {
    modal = document.createElement('div');
    modal.id = 'lh-review-modal';
    modal.style.cssText = 'display:none;position:fixed;inset:0;z-index:10000;background:rgba(20,22,26,0.55);align-items:center;justify-content:center;padding:16px;';
    modal.innerHTML = '<div style="background:var(--white,#fff);border-top:3px solid var(--accent);max-width:560px;width:100%;max-height:85vh;display:flex;flex-direction:column;box-shadow:0 12px 40px rgba(0,0,0,0.3);">' +
      '<div style="padding:16px 20px 12px;border-bottom:1px solid var(--divider);"><div style="font-family:var(--f-body);font-size:9px;font-weight:700;letter-spacing:0.14em;text-transform:uppercase;color:var(--accent);">Technical Handover Detected</div>' +
      '<div style="font-family:var(--f-display);font-size:17px;font-weight:800;color:var(--ink);margin-top:2px;">Review &amp; Apply to Lumi</div></div>' +
      '<div id="lh-review-body" style="overflow-y:auto;padding:10px 20px;font-family:var(--f-body);font-size:11.5px;"></div>' +
      '<div style="padding:14px 20px;border-top:1px solid var(--divider);display:flex;gap:10px;justify-content:flex-end;">' +
      '<button onclick="document.getElementById(\'lh-review-modal\').style.display=\'none\'" style="background:none;border:1px solid var(--card-border);color:var(--ink-mute);font-family:var(--f-body);font-size:10px;font-weight:700;letter-spacing:0.08em;text-transform:uppercase;padding:9px 16px;cursor:pointer;">Cancel</button>' +
      '<button onclick="lhApply()" style="background:var(--accent);border:none;color:#fff;font-family:var(--f-body);font-size:10px;font-weight:700;letter-spacing:0.08em;text-transform:uppercase;padding:9px 18px;cursor:pointer;">Apply to Lumi</button>' +
      '</div></div>';
    document.body.appendChild(modal);
  }
  window._lhFields = fields;
  const esc = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const applied = fields.filter(f => f.target && !f.empty);
  const refs    = fields.filter(f => !f.target || f.empty);
  const row = (f, isApply) => {
    const valHtml = /^https?:\/\//i.test(f.val)
      ? '<a href="' + esc(f.val) + '" target="_blank" style="color:var(--accent);">Open link ↗</a>'
      : (f.val ? esc(f.val) : '<span style="color:var(--ink-faint);">—</span>');
    return '<div style="display:flex;gap:10px;padding:6px 0;border-bottom:1px solid var(--divider);align-items:baseline;">' +
      '<div style="flex:0 0 46%;color:' + (isApply ? 'var(--ink)' : 'var(--ink-mute)') + ';font-weight:' + (isApply ? '600' : '400') + ';">' + esc(f.key.replace(/:$/, '')) + '</div>' +
      '<div style="flex:1;font-family:var(--f-num);color:var(--ink);">' + valHtml + '</div>' +
      '<div style="flex:0 0 auto;font-size:8.5px;letter-spacing:0.06em;text-transform:uppercase;color:' + (isApply ? '#16A34A' : 'var(--ink-faint)') + ';">' + (isApply ? '→ ' + f.target.label : 'reference') + '</div></div>';
  };
  document.getElementById('lh-review-body').innerHTML =
    (applied.length ? '<div style="font-size:9px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:var(--ink-mute);margin:8px 0 2px;">Will be applied</div>' + applied.map(f => row(f, true)).join('') : '') +
    (refs.length ? '<div style="font-size:9px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:var(--ink-mute);margin:14px 0 2px;">Reference only</div>' + refs.map(f => row(f, false)).join('') : '') +
    (!applied.length ? '<div style="padding:12px 0;color:var(--ink-mute);">No mappable fields found — check that the email template still carries the #LUMI-HANDOVER block.</div>' : '');
  modal.style.display = 'flex';
}

function lhApply() {
  const fields = window._lhFields || [];
  let count = 0;
  for (const f of fields) {
    if (!f.target || f.empty) continue;
    if (f.target.special === 'nemType') {
      if (typeof setNemType === 'function') setNemType(/commer|c&i|nondom/i.test(f.val) ? 'commercial' : 'residential');
      count++; continue;
    }
    if (f.target.special === 'phase') {
      const ph = document.getElementById('fptPhase');
      if (ph) {
        ph.value = /single|\b1\b/i.test(f.val) ? 'single' : (/three|\b3\b/i.test(f.val) ? 'three' : '');
        ph.dispatchEvent(new Event('change', { bubbles: true }));
        count++;
      }
      continue;
    }
    const value = f.target.num ? String(parseFloat(f.val.replace(/,/g, '')) || '') : f.val;
    for (const id of f.target.ids) {
      const el = document.getElementById(id);
      if (el && value !== '') { el.value = value; el.dispatchEvent(new Event('input', { bubbles: true })); count++; }
    }
  }
  document.getElementById('lh-review-modal').style.display = 'none';
  window._wfDemo = false;
  if (typeof calculate === 'function') calculate();
  if (typeof wfUpdate === 'function') wfUpdate();
  if (typeof tnbToast === 'function') tnbToast('✓ Handover applied — ' + count + ' field' + (count === 1 ? '' : 's') + ' filled · projection recalculated');
}

// ═══ MULTI-FILE BATCH IMPORT — drop several TNB bills + the technical handover
//     together; each bill fills one editable month, handover fills system fields ═══
async function tnbPdfToText(arrayBuffer) {
  if (typeof pdfjsLib === 'undefined') throw new Error('PDF.js renderer not loaded.');
  const pdfDoc = await pdfjsLib.getDocument({ data: arrayBuffer }).promise;
  let lines = [];
  for (let pageNum = 1; pageNum <= pdfDoc.numPages; pageNum++) {
    try {
      const page = await pdfDoc.getPage(pageNum);
      const tc = await page.getTextContent();
      if (!tc || !tc.items || !tc.items.length) continue;
      const items = tc.items.map(it => ({ str: it.str || '', x: it.transform[4], y: it.transform[5] }));
      items.sort((a, b) => b.y - a.y);
      const rows = []; let cur = []; let lastY = null;
      for (const it of items) {
        if (lastY === null || Math.abs(it.y - lastY) < 5) cur.push(it);
        else { cur.sort((a, b) => a.x - b.x); rows.push(cur); cur = [it]; }
        lastY = it.y;
      }
      if (cur.length) { cur.sort((a, b) => a.x - b.x); rows.push(cur); }
      lines = lines.concat(rows.map(r => r.map(i => i.str).join(' ')));
    } catch (e) { /* skip bad page */ }
  }
  return { lines: lines, fullText: lines.join('\n') };
}

function tnbExtractBillAmount(lines) {
  const kws = ['jumlah perlu dibayar','jumlah dikenakan','jumlah bil','caj semasa','jumlah caj','total amount due','current charge','amount payable'];
  for (const line of lines) {
    const l = line.toLowerCase();
    if (kws.some(k => l.includes(k))) {
      const m = line.match(/RM\s*([\d,]+\.\d{2})/i) || line.match(/\b([\d,]+\.\d{2})\b/);
      if (m) return parseFloat(m[1].replace(/,/g, ''));
    }
  }
  // Fallback: the largest RM value on the bill (usually the total)
  let best = 0;
  for (const line of lines) {
    const m = line.match(/RM\s*([\d,]+\.\d{2})/i);
    if (m) { const v = parseFloat(m[1].replace(/,/g, '')); if (v > best) best = v; }
  }
  return best || null;
}

// Malay TNB month abbreviations → 0-based month index
const TNB_MONTHS = { JAN:0, FEB:1, MAC:2, APR:3, MEI:4, JUN:5, JUL:6, OGO:7, OGOS:7, SEP:8, SEPT:8, OKT:9, NOV:10, DIS:11 };

// Pull the 6-month consumption history off a TNB bill. The chart prints uppercase
// "MON-YY" labels and "(BS) RM x,xxx.xx" values; pdf.js interleaves the two but
// both stay in chronological order, so we zip them by index. Returns [{year,month,amount,label}].
function tnbExtractHistory(text) {
  const labels = [...text.matchAll(/\b([A-Z]{3,4})-(\d{2})\b/g)].filter(m => TNB_MONTHS[m[1]] !== undefined);
  const vals   = [...text.matchAll(/\(BS\)\s*RM\s*([\d,]+\.\d{2})/gi)].map(m => parseFloat(m[1].replace(/,/g, '')));
  const n = Math.min(labels.length, vals.length);
  const out = [];
  for (let i = 0; i < n; i++) {
    out.push({ month: TNB_MONTHS[labels[i][1]], year: 2000 + parseInt(labels[i][2], 10), amount: vals[i], label: labels[i][1] + '-' + labels[i][2] });
  }
  // Actual kWh from the "Penggunaan (kWh)" bar chart. Layout is:
  // axis labels (0…20,000) → month labels → the n data values → "Purata Penggunaan".
  // The n numbers immediately before "Purata Penggunaan" are the real monthly kWh, in
  // the same chronological order as the RM history above. Only present on real-reading bills.
  const kEnd = text.search(/Purata\s+Penggunaan/i);
  const kStart = text.search(/Penggunaan\s*\(\s*kWh\s*\)/i);
  if (out.length && kEnd > -1 && kStart > -1 && kStart < kEnd) {
    const region = text.slice(kStart, kEnd);
    const nums = [...region.matchAll(/\b(\d{1,3}(?:,\d{3})+|\d{4,})\b/g)].map(m => parseFloat(m[1].replace(/,/g, '')));
    if (nums.length >= out.length) {
      const kwh = nums.slice(nums.length - out.length); // last n = data values, not axis labels
      out.forEach((h, i) => { if (kwh[i] > 0) h.kwh = kwh[i]; });
    }
  }
  return out;
}

async function tnbProcessBatch(files) {
  files = Array.prototype.slice.call(files);
  if (files.length === 1) return tnbProcessFile(files[0]); // single-file → existing parser, unchanged

  tnbShowBatchReview([], null, [], true); // show modal in "reading…" state
  let handoverLines = null; const skipped = [];
  const monthMap = {};   // "year-month" → { year, month, amount, label }  (deduped across bills)
  const noHistory = [];  // bills where the history chart couldn't be read → single total, manual month
  for (const f of files) {
    const ext = f.name ? f.name.split('.').pop().toLowerCase() : '';
    const isPdf = ext === 'pdf' || f.type === 'application/pdf';
    if (!isPdf) { skipped.push(f.name); continue; } // images: no OCR → manual
    try {
      const buf = await f.arrayBuffer();
      const { lines, fullText } = await tnbPdfToText(buf);
      if (/#LUMI-HANDOVER/i.test(fullText)) { handoverLines = lines; continue; }
      const hist = tnbExtractHistory(fullText);
      if (hist.length) {
        // Merge; later-read bills (more recent) win on any overlap. But keep a known
        // kWh if a newer bill for the same month lacks the chart (don't lose it).
        hist.forEach(h => {
          const key = h.year + '-' + h.month;
          const prev = monthMap[key];
          if (prev && prev.kwh != null && h.kwh == null) h.kwh = prev.kwh;
          monthMap[key] = h;
        });
      } else {
        noHistory.push({ name: f.name, amount: tnbExtractBillAmount(lines) });
      }
    } catch (e) { skipped.push(f.name + ' (unreadable)'); }
  }
  // Most-recent 12 distinct months, newest first → map to their calendar slot.
  const merged = Object.values(monthMap)
    .sort((a, b) => (b.year - a.year) || (b.month - a.month))
    .slice(0, 12);
  const bills = merged.map(h => ({ name: h.label, amount: h.amount, month: h.month, kwh: h.kwh }))
    .concat(noHistory.map(b => ({ name: b.name, amount: b.amount, month: null })));
  tnbShowBatchReview(bills, handoverLines, skipped, false);
}

function tnbShowBatchReview(bills, handoverLines, skipped, loading) {
  let modal = document.getElementById('tnb-batch-modal');
  if (!modal) {
    modal = document.createElement('div');
    modal.id = 'tnb-batch-modal';
    modal.style.cssText = 'display:none;position:fixed;inset:0;z-index:10001;background:rgba(20,22,26,0.55);align-items:center;justify-content:center;padding:16px;';
    document.body.appendChild(modal);
  }
  window._tnbBatch = { bills: bills, handoverLines: handoverLines };
  const MONTHS = ['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec'];
  const esc = s => String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
  if (loading) {
    modal.innerHTML = '<div style="background:var(--white,#fff);border-top:3px solid var(--accent);max-width:560px;width:100%;padding:28px 24px;text-align:center;font-family:var(--f-body);">' +
      '<div style="font-size:11px;font-weight:700;letter-spacing:0.12em;text-transform:uppercase;color:var(--ink-mute);">Reading files…</div></div>';
    modal.style.display = 'flex';
    return;
  }
  const monthSel = (sel) => '<select data-role="month" style="font-family:var(--f-body);font-size:11px;padding:4px 6px;border:1px solid var(--divider);">' +
    MONTHS.map((m, mi) => '<option value="' + mi + '"' + (mi === sel ? ' selected' : '') + '>' + m + '</option>').join('') + '</select>';
  const billRows = bills.map((b, i) =>
    '<div style="display:flex;gap:10px;padding:7px 0;border-bottom:1px solid var(--divider);align-items:center;">' +
      '<div style="flex:1;min-width:0;font-size:10.5px;color:var(--ink-mute);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;" title="' + esc(b.name) + '">' + esc(b.name) + '</div>' +
      '<div style="flex:0 0 46px;font-size:9px;color:var(--ink-faint);text-align:right;">RM</div>' +
      '<input data-role="amt" data-kwh="' + (b.kwh != null ? b.kwh : '') + '" type="number" step="0.01" value="' + (b.amount != null ? b.amount : '') + '" placeholder="?" style="flex:0 0 96px;font-family:var(--f-num);font-size:12px;padding:5px 7px;border:1px solid ' + (b.amount != null ? 'var(--divider)' : '#E05252') + ';text-align:right;">' +
      '<div style="flex:0 0 78px;font-size:9px;color:' + (b.kwh != null ? 'var(--green,#16A34A)' : 'var(--ink-faint)') + ';text-align:right;font-family:var(--f-num);" title="Actual kWh read from bill">' + (b.kwh != null ? '✓ ' + b.kwh.toLocaleString() + ' kWh' : 'est. kWh') + '</div>' +
      monthSel(b.month != null ? b.month : i) +
    '</div>').join('');
  const handoverNote = handoverLines
    ? '<div style="margin-top:12px;padding:8px 12px;background:var(--accent-tint,#FEF3EB);border:1px solid var(--accent-tint2,#FCE3CF);font-size:10.5px;color:var(--ink);">✓ <strong>Technical handover</strong> detected — will fill system fields (kWp, panels, inverter, phase, battery…).</div>'
    : '';
  const skipNote = skipped.length
    ? '<div style="margin-top:8px;font-size:9.5px;color:#B0813A;line-height:1.5;">⚠ ' + skipped.length + ' file(s) skipped (image/scan — no text to read): ' + skipped.map(esc).join(', ') + '. Enter those months manually.</div>'
    : '';
  modal.innerHTML = '<div style="background:var(--white,#fff);border-top:3px solid var(--accent);max-width:600px;width:100%;max-height:85vh;display:flex;flex-direction:column;box-shadow:0 12px 40px rgba(0,0,0,0.3);">' +
    '<div style="padding:16px 20px 12px;border-bottom:1px solid var(--divider);"><div style="font-family:var(--f-body);font-size:9px;font-weight:700;letter-spacing:0.14em;text-transform:uppercase;color:var(--accent);">Batch Import</div>' +
    '<div style="font-family:var(--f-display);font-size:17px;font-weight:800;color:var(--ink);margin-top:2px;">' + bills.length + ' month' + (bills.length===1?'':'s') + (handoverLines?' + handover':'') + ' — review &amp; apply</div>' +
    '<div style="font-size:10px;color:var(--ink-mute);margin-top:3px;">Pulled from the bills&#39; 6-month history charts, merged &amp; deduplicated. Verify amounts and month slots.</div></div>' +
    '<div style="overflow-y:auto;padding:8px 20px 12px;">' +
      (bills.length ? billRows : '<div style="padding:10px 0;color:var(--ink-mute);font-size:11px;">No readable bills in this batch.</div>') +
      handoverNote + skipNote +
    '</div>' +
    '<div style="padding:14px 20px;border-top:1px solid var(--divider);display:flex;gap:10px;justify-content:flex-end;">' +
    '<button onclick="document.getElementById(\'tnb-batch-modal\').style.display=\'none\'" style="background:none;border:1px solid var(--card-border);color:var(--ink-mute);font-family:var(--f-body);font-size:10px;font-weight:700;letter-spacing:0.08em;text-transform:uppercase;padding:9px 16px;cursor:pointer;">Cancel</button>' +
    '<button onclick="tnbBatchApply()" style="background:var(--accent);border:none;color:#fff;font-family:var(--f-body);font-size:10px;font-weight:700;letter-spacing:0.08em;text-transform:uppercase;padding:9px 18px;cursor:pointer;">Apply to Lumi</button>' +
    '</div></div>';
  modal.style.display = 'flex';
}

function tnbBatchApply() {
  const modal = document.getElementById('tnb-batch-modal');
  const rows = modal.querySelectorAll('[data-role="amt"]');
  const sels = modal.querySelectorAll('[data-role="month"]');
  let filled = 0;
  // Clear all 12 month slots first so stale values from a previous import/demo
  // can't survive in months this batch doesn't fill (was: phantom leftover rows).
  for (let m = 0; m < 12; m++) {
    const el = document.getElementById('bill_' + m);
    if (el) { el.value = ''; delete el.dataset.kwh; delete el.dataset.kwhFor; el.dispatchEvent(new Event('input', { bubbles: true })); }
  }
  rows.forEach((amtEl, i) => {
    const amt = parseFloat(amtEl.value);
    const month = parseInt(sels[i] ? sels[i].value : i);
    if (!isNaN(amt) && amt > 0 && month >= 0 && month < 12) {
      const el = document.getElementById('bill_' + month);
      if (el) {
        const rounded = Math.round(amt * 100) / 100;
        el.value = rounded;
        const kwh = parseFloat(amtEl.dataset.kwh);
        // Tag the real kWh to this exact RM value; a later manual edit invalidates it.
        if (!isNaN(kwh) && kwh > 0) { el.dataset.kwh = kwh; el.dataset.kwhFor = String(rounded); }
        else { delete el.dataset.kwh; delete el.dataset.kwhFor; }
        el.dispatchEvent(new Event('input', { bubbles: true }));
        filled++;
      }
    }
  });
  // Handover: reuse the same classification (lhParse + LH_TARGETS), apply inline
  let hoCount = 0;
  const hl = (window._tnbBatch || {}).handoverLines;
  if (hl && typeof lhParse === 'function') {
    lhParse(hl).forEach(f => {
      if (!f.target || f.empty) return;
      if (f.target.special === 'nemType') { if (typeof setNemType === 'function') setNemType(/commer|c&i|nondom/i.test(f.val) ? 'commercial' : 'residential'); hoCount++; return; }
      if (f.target.special === 'phase') { const ph = document.getElementById('fptPhase'); if (ph) { ph.value = /single|\b1\b/i.test(f.val) ? 'single' : (/three|\b3\b/i.test(f.val) ? 'three' : ''); ph.dispatchEvent(new Event('change', { bubbles: true })); hoCount++; } return; }
      const value = f.target.num ? String(parseFloat(f.val.replace(/,/g, '')) || '') : f.val;
      f.target.ids.forEach(id => { const el = document.getElementById(id); if (el && value !== '') { el.value = value; el.dispatchEvent(new Event('input', { bubbles: true })); hoCount++; } });
    });
  }
  if (modal) modal.style.display = 'none';
  window._wfDemo = false;
  if (typeof calculate === 'function') calculate();
  if (typeof wfUpdate === 'function') wfUpdate();
  if (typeof tnbToast === 'function') tnbToast('✓ Batch applied — ' + filled + ' month' + (filled===1?'':'s') + ' filled' + (hoCount ? ' + handover (' + hoCount + ' fields)' : '') + ' · recalculated');
}
