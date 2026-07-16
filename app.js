/* ============================================================
   StatViz — app.js  v2 (Enhanced with Excel data + More Viz)
   ============================================================ */

// ── Global State ───────────────────────────────────────────
let globalData1 = [], globalData2 = [], globalAlpha = 0.05;
let globalLabel1 = 'Kelompok A', globalLabel2 = 'Kelompok B';
let globalNorm1 = null, globalNorm2 = null;
let activeDataset = 'pngthn_pre_post';

// ── Init ───────────────────────────────────────────────────
window.addEventListener('load', () => {
  selectDataset('pngthn_pre_post');
  // Show guide on first load
  showGuide();
});

// ── Panduan / Guide ────────────────────────────────────────
function showGuide() {
  // Create modal overlay
  const overlay = document.createElement('div');
  overlay.id = 'guide-overlay';
  overlay.style.cssText = `
    position:fixed;inset:0;z-index:9999;
    background:rgba(8,12,24,0.92);
    backdrop-filter:blur(8px);
    display:flex;align-items:center;justify-content:center;
    padding:1rem;
  `;
  overlay.innerHTML = `
    <div style="
      background:#1a2240;border:1px solid rgba(99,130,255,0.35);
      border-radius:20px;padding:2rem;max-width:600px;width:95%;
      max-height:90vh;overflow-y:auto;position:relative;
      box-shadow:0 20px 60px rgba(0,0,0,0.7);
      animation:card-in .4s ease;
    ">
      <button onclick="document.getElementById('guide-overlay').remove()" style="
        position:absolute;top:1.2rem;right:1.2rem;
        background:rgba(244,63,94,0.15);border:1px solid rgba(244,63,94,0.3);
        color:var(--rose-l);width:32px;height:32px;border-radius:50%;
        cursor:pointer;display:grid;place-items:center;font-weight:bold;
        transition:all .2s;
      " onmouseover="this.style.background='rgba(244,63,94,0.3)'" onmouseout="this.style.background='rgba(244,63,94,0.15)'">✕</button>

      <div style="display:flex;align-items:center;gap:1rem;margin-bottom:1.5rem;padding-right:2rem;">
        <div style="width:48px;height:48px;border-radius:14px;background:linear-gradient(135deg,#3b82f6,#8b5cf6);display:grid;place-items:center;font-size:1.5rem;flex-shrink:0">📖</div>
        <div>
          <h2 style="font-size:1.3rem;font-weight:800;margin-bottom:.2rem">Cara Menggunakan StatViz</h2>
          <p style="color:#94a3bc;font-size:.85rem">Panduan singkat analisis statistik penelitian</p>
        </div>
      </div>

      <div style="display:flex;flex-direction:column;gap:.85rem;margin-bottom:1.5rem">

        <div style="display:flex;gap:.9rem;align-items:flex-start;background:#0e1428;border:1px solid rgba(99,130,255,.15);border-radius:10px;padding:.9rem">
          <div style="min-width:32px;height:32px;border-radius:50%;background:linear-gradient(135deg,#3b82f6,#8b5cf6);display:grid;place-items:center;font-weight:800;font-size:.85rem;flex-shrink:0">1</div>
          <div>
            <div style="font-weight:700;margin-bottom:.25rem;font-size:.9rem">Pilih Variabel yang Mau Diuji</div>
            <div style="color:#94a3bc;font-size:.82rem;line-height:1.6">Klik salah satu tombol dataset: <strong>📚 Pengetahuan</strong> (pretest vs posttest), <strong>🏃 Perilaku</strong> (pretest vs posttest), atau perbandingan lainnya. Data Excel sudah otomatis termuat.</div>
          </div>
        </div>

        <div style="display:flex;gap:.9rem;align-items:flex-start;background:#0e1428;border:1px solid rgba(99,130,255,.15);border-radius:10px;padding:.9rem">
          <div style="min-width:32px;height:32px;border-radius:50%;background:linear-gradient(135deg,#3b82f6,#8b5cf6);display:grid;place-items:center;font-weight:800;font-size:.85rem;flex-shrink:0">2</div>
          <div>
            <div style="font-weight:700;margin-bottom:.25rem;font-size:.9rem">Cek Tabel Preview Data</div>
            <div style="color:#94a3bc;font-size:.82rem;line-height:1.6">Pastikan data sudah benar. Kolom <span style="color:#60a5fa">biru = Kelompok A</span>, <span style="color:#a78bfa">ungu = Kelompok B</span>. Selisih hijau = naik, merah = turun.</div>
          </div>
        </div>

        <div style="display:flex;gap:.9rem;align-items:flex-start;background:#0e1428;border:1px solid rgba(99,130,255,.15);border-radius:10px;padding:.9rem">
          <div style="min-width:32px;height:32px;border-radius:50%;background:linear-gradient(135deg,#10b981,#06b6d4);display:grid;place-items:center;font-weight:800;font-size:.85rem;flex-shrink:0">3</div>
          <div>
            <div style="font-weight:700;margin-bottom:.25rem;font-size:.9rem">Pilih Alpha (α) & Klik Mulai Analisis ▶</div>
            <div style="color:#94a3bc;font-size:.82rem;line-height:1.6">Default α = <strong>0.05</strong> (standar penelitian). Klik tombol biru <strong>▶ Mulai Analisis</strong>. Proses akan berjalan otomatis step-by-step dengan animasi.</div>
          </div>
        </div>

        <div style="display:flex;gap:.9rem;align-items:flex-start;background:#0e1428;border:1px solid rgba(99,130,255,.15);border-radius:10px;padding:.9rem">
          <div style="min-width:32px;height:32px;border-radius:50%;background:linear-gradient(135deg,#f59e0b,#f97316);display:grid;place-items:center;font-weight:800;font-size:.85rem;flex-shrink:0">4</div>
          <div>
            <div style="font-weight:700;margin-bottom:.25rem;font-size:.9rem">Baca Hasil Otomatis</div>
            <div style="color:#94a3bc;font-size:.82rem;line-height:1.6">
              Aplikasi otomatis: <br>
              → Uji normalitas <strong>(Shapiro-Wilk)</strong><br>
              → Kalau Normal → pakai <strong>T-Test</strong><br>
              → Kalau Tidak Normal → pakai <strong>Wilcoxon</strong><br>
              → Tampilkan grafik + kesimpulan lengkap
            </div>
          </div>
        </div>

      </div>

      <div style="background:rgba(245,158,11,.1);border:1px solid rgba(245,158,11,.3);border-radius:10px;padding:.85rem;margin-bottom:1.5rem;font-size:.82rem;color:#fcd34d;line-height:1.6">
        ⚠️ <strong>Catatan Data Penelitian:</strong> Pengetahuan Posttest semua bernilai 10 (skor sempurna). Untuk data konstan seperti ini, Wilcoxon Signed-Rank lebih tepat daripada T-Test standar karena varians = 0.
      </div>

      <button onclick="document.getElementById('guide-overlay').remove()" style="
        width:100%;padding:.9rem;border:none;border-radius:10px;
        background:linear-gradient(135deg,#3b82f6,#8b5cf6);
        color:#fff;font-size:1rem;font-weight:700;cursor:pointer;
        transition:transform .2s;
      " onmouseover="this.style.transform='translateY(-2px)'" onmouseout="this.style.transform='translateY(0)'">
        ✅ Mengerti, Mulai Analisis!
      </button>
    </div>
  `;
  document.body.appendChild(overlay);
  overlay.addEventListener('click', e => { if(e.target===overlay) overlay.remove(); });
}

// ── Dataset Selection ──────────────────────────────────────
function selectDataset(key) {
  // Toggle active button
  document.querySelectorAll('.ds-btn').forEach(b => b.classList.remove('ds-btn-active'));
  document.getElementById('ds-' + key)?.classList.add('ds-btn-active');

  activeDataset = key;

  if (key === 'custom') {
    document.getElementById('data-preview-section').style.display = 'none';
    document.getElementById('custom-input-section').style.display = 'block';
    globalData1 = []; globalData2 = [];
    globalLabel1 = 'Kelompok A'; globalLabel2 = 'Kelompok B';
    return;
  }

  document.getElementById('custom-input-section').style.display = 'none';
  document.getElementById('data-preview-section').style.display = 'block';

  const ds = RESEARCH_DATA.datasets[key];
  globalData1 = [...RESEARCH_DATA[ds.key1]];
  globalData2 = [...RESEARCH_DATA[ds.key2]];
  globalLabel1 = ds.label1;
  globalLabel2 = ds.label2;

  renderDataPreview(key);
}

function renderDataPreview(key) {
  const ds = RESEARCH_DATA.datasets[key];
  const d1 = RESEARCH_DATA[ds.key1];
  const d2 = RESEARCH_DATA[ds.key2];
  const raw1 = ds.raw1 ? RESEARCH_DATA[ds.raw1] : null;
  const raw2 = ds.raw2 ? RESEARCH_DATA[ds.raw2] : null;
  const n  = RESEARCH_DATA.no;

  // Title
  document.getElementById('preview-title').textContent = `📋 Preview: ${ds.title}`;

  // Stats pills
  const m1 = mean(d1), m2 = mean(d2);
  const s1 = stddev(d1), s2 = stddev(d2);
  document.getElementById('preview-stats').innerHTML = `
    <div class="ps-stat">n = <span>${d1.length}</span></div>
    <div class="ps-stat">Mean A = <span>${m1.toFixed(2)}</span></div>
    <div class="ps-stat">Mean B = <span>${m2.toFixed(2)}</span></div>
    <div class="ps-stat">Δ Mean = <span>${(m2-m1).toFixed(2)}</span></div>
    <div class="ps-stat">SD A = <span>${s1.toFixed(2)}</span></div>
    <div class="ps-stat">SD B = <span>${s2.toFixed(2)}</span></div>
  `;

  // Table head
  let thead = `<tr><th rowspan="${raw1?'2':'1'}" style="vertical-align:middle">No</th>`;
  if (raw1) {
     thead += `<th colspan="${ds.num_items}">Detail ${ds.label1}</th><th>Total</th>`;
     thead += `<th colspan="${ds.num_items}">Detail ${ds.label2}</th><th>Total</th>`;
  } else {
     thead += `<th>${ds.col1}</th><th>${ds.col2}</th>`;
  }
  thead += `<th rowspan="${raw1?'2':'1'}" style="vertical-align:middle">Selisih (B-A)</th></tr>`;
  
  if (raw1) {
     thead += `<tr>`;
     for(let j=1; j<=ds.num_items; j++) thead += `<th style="font-size:0.65rem;color:var(--text3);padding:0.2rem">Q${j}</th>`;
     thead += `<th style="font-size:0.65rem;color:var(--text3);padding:0.2rem">Σ</th>`;
     for(let j=1; j<=ds.num_items; j++) thead += `<th style="font-size:0.65rem;color:var(--text3);padding:0.2rem">Q${j}</th>`;
     thead += `<th style="font-size:0.65rem;color:var(--text3);padding:0.2rem">Σ</th>`;
     thead += `</tr>`;
  }
  document.getElementById('data-table-head').innerHTML = thead;

  // Table body — gunakan min length untuk menghindari undefined
  let tbody = '';
  const rowCount = Math.min(d1.length, d2.length, n.length);
  for (let i = 0; i < rowCount; i++) {
    const diff = d2[i] - d1[i];
    const cls  = diff > 0 ? 'pos' : diff < 0 ? 'neg' : '';
    tbody += `<tr><td>${i + 1}</td>`;
    
    if (raw1) {
        for(let j=0; j<ds.num_items; j++) tbody += `<td style="color:var(--text3);font-size:0.7rem">${raw1[i][j]}</td>`;
        tbody += `<td class="td-a" style="font-weight:bold;background:rgba(59,130,246,0.05)">${d1[i]}</td>`;
        for(let j=0; j<ds.num_items; j++) tbody += `<td style="color:var(--text3);font-size:0.7rem">${raw2[i][j]}</td>`;
        tbody += `<td class="td-b" style="font-weight:bold;background:rgba(139,92,246,0.05)">${d2[i]}</td>`;
    } else {
        tbody += `<td class="td-a">${d1[i]}</td><td class="td-b">${d2[i]}</td>`;
    }
    
    tbody += `
      <td class="td-diff ${cls}">${diff > 0 ? '+'+diff : diff}</td>
    </tr>`;
  }
  document.getElementById('data-table-body').innerHTML = tbody;
}

// ── Custom input listeners ─────────────────────────────────
document.getElementById('data1')?.addEventListener('input', updateCustomMeta);
document.getElementById('data2')?.addEventListener('input', updateCustomMeta);
function updateCustomMeta() {
  ['data1','data2'].forEach((id,i) => {
    const arr = parseData(document.getElementById(id).value);
    const el  = document.getElementById(i===0?'meta1':'meta2');
    if (arr.length > 0) {
      el.textContent = `n=${arr.length} | mean=${mean(arr).toFixed(3)} | min=${Math.min(...arr)} | max=${Math.max(...arr)}`;
    } else {
      el.textContent = 'Belum ada data';
    }
  });
}

// ── Parse ──────────────────────────────────────────────────
function parseData(str) {
  return str.split(/[\s,;]+/).map(s => parseFloat(s.trim())).filter(v => !isNaN(v));
}

// ── Statistics ─────────────────────────────────────────────
function mean(arr) { return arr.reduce((a,b) => a+b, 0) / arr.length; }
function variance(arr) { const m=mean(arr); return arr.reduce((s,x) => s+(x-m)**2, 0) / (arr.length-1); }
function stddev(arr) { return Math.sqrt(variance(arr)); }
function sortAsc(arr) { return [...arr].sort((a,b) => a-b); }
function median(arr) { const s=sortAsc(arr),n=s.length; return n%2===0?(s[n/2-1]+s[n/2])/2:s[Math.floor(n/2)]; }

// ── Shapiro-Wilk approximation ─────────────────────────────
function shapiroWilk(x) {
  const n = x.length;
  if (n < 3) return { W:null, p:null, constant:false };

  // Handle data konstan (semua nilai sama) — varians = 0
  const sorted = sortAsc(x);
  const m = mean(sorted);
  const ss = sorted.reduce((s,xi) => s + (xi-m)**2, 0);
  if (ss === 0 || ss < 1e-10) {
    // Data konstan = W tidak terdefinisi. Ditandai sebagai tidak normal
    // karena distribusi konstan bukan distribusi normal sejati.
    return { W: null, p: 0, sorted, m, ss:0, a:[], k:0, constant:true,
             note:'Data konstan (semua nilai sama) — varians = 0, W tidak dapat dihitung.' };
  }

  const k = Math.floor(n/2);
  const a = shapiroCoeff(n);
  let num = 0;
  for (let i = 0; i < k; i++) num += a[i] * (sorted[n-1-i] - sorted[i]);
  const W = (num*num) / ss;
  const logW1 = Math.log(Math.max(1-W, 1e-10));
  const lnn = Math.log(n);
  const mu    = -1.2725 + 1.0521 * lnn;
  const sigma = Math.exp(1.0308 - 0.3071 * lnn);
  const z = (logW1 - mu) / sigma;
  const p = 1 - normalCDF(z);
  return { W: Math.max(0, Math.min(1, W)), p: Math.min(1, Math.max(0, p)), sorted, m, ss, a, k, constant:false };
}

function shapiroCoeff(n) {
  const tables = {
    3:[0.7071], 4:[0.6872,0.1677], 5:[0.6646,0.2413],
    6:[0.6431,0.2806,0.0875], 7:[0.6233,0.3031,0.1401],
    8:[0.6052,0.3164,0.1743,0.0561], 9:[0.5888,0.3244,0.1976,0.0947],
    10:[0.5739,0.3291,0.2141,0.1224,0.0399],
  };
  if (tables[n]) return tables[n];
  const k = Math.floor(n/2);
  const coef = [];
  for (let i = 1; i <= k; i++) coef.push(normalInvCDF((i-0.375)/(n+0.25)));
  const norm = Math.sqrt(coef.reduce((s,v) => s+v*v, 0));
  return coef.map(v => v/norm);
}

// ── Normal Distribution ─────────────────────────────────────
function normalCDF(x) {
  const t = 1/(1+0.2316419*Math.abs(x));
  const poly = t*(0.319381530+t*(-0.356563782+t*(1.781477937+t*(-1.821255978+t*1.330274429))));
  const pdf  = Math.exp(-x*x/2)/Math.sqrt(2*Math.PI);
  const cdf  = 1 - pdf*poly;
  return x >= 0 ? cdf : 1-cdf;
}
function normalInvCDF(p) {
  if (p<=0) return -Infinity; if (p>=1) return Infinity; if (p===.5) return 0;
  const a=[-3.969683028665376e+01,2.209460984245205e+02,-2.759285104469687e+02,1.383577518672690e+02,-3.066479806614716e+01,2.506628277459239e+00];
  const b=[-5.447609879822406e+01,1.615858368580409e+02,-1.556989798598866e+02,6.680131188771972e+01,-1.328068155288572e+01];
  const c=[-7.784894002430293e-03,-3.223964580411365e-01,-2.400758277161838e+00,-2.549732539343734e+00,4.374664141464968e+00,2.938163982698783e+00];
  const d=[7.784695709041462e-03,3.224671290700398e-01,2.445134137142996e+00,3.754408661907416e+00];
  const pLow=0.02425, pHigh=1-pLow;
  let q,r;
  if (p<pLow){ q=Math.sqrt(-2*Math.log(p)); return (((((c[0]*q+c[1])*q+c[2])*q+c[3])*q+c[4])*q+c[5])/((((d[0]*q+d[1])*q+d[2])*q+d[3])*q+1); }
  if (p<=pHigh){ q=p-.5; r=q*q; return (((((a[0]*r+a[1])*r+a[2])*r+a[3])*r+a[4])*r+a[5])*q/((((( b[0]*r+b[1])*r+b[2])*r+b[3])*r+b[4])*r+1); }
  q=Math.sqrt(-2*Math.log(1-p)); return -(((((c[0]*q+c[1])*q+c[2])*q+c[3])*q+c[4])*q+c[5])/((((d[0]*q+d[1])*q+d[2])*q+d[3])*q+1);
}

// ── T-Test ─────────────────────────────────────────────────
function tTest(d1, d2) {
  const n1=d1.length, n2=d2.length;
  const m1=mean(d1), m2=mean(d2);
  const s1=stddev(d1), s2=stddev(d2);
  const v1=variance(d1), v2=variance(d2);
  const df = n1+n2-2;
  const sp2 = ((n1-1)*v1+(n2-1)*v2)/df;
  const sp  = Math.sqrt(sp2);
  const se  = sp*Math.sqrt(1/n1+1/n2);
  const t   = (m1-m2)/se;
  const p   = 2*(1-tCDF(Math.abs(t),df));
  // Cohen's d
  const d_cohen = Math.abs(m1-m2)/sp;
  return { m1,m2,s1,s2,v1,v2,n1,n2,df,sp2,sp,se,t,p,d_cohen };
}

function tCDF(t, df) {
  const x = df/(df+t*t);
  return 1-0.5*incompleteBeta(x,df/2,0.5);
}
function incompleteBeta(x,a,b) {
  if (x<0||x>1) return NaN; if (x===0) return 0; if (x===1) return 1;
  const lbeta = logGamma(a)+logGamma(b)-logGamma(a+b);
  const front = Math.exp(a*Math.log(x)+b*Math.log(1-x)-lbeta)/a;
  return front*betaCF(x,a,b);
}
function betaCF(x,a,b) {
  const MAXIT=200,EPS=3e-7,FPMIN=1e-30;
  const qab=a+b,qap=a+1,qam=a-1;
  let c=1,d=1-(qab*x/qap); if(Math.abs(d)<FPMIN)d=FPMIN; d=1/d; let h=d;
  for(let m=1;m<=MAXIT;m++){
    const m2=2*m;
    let aa=m*(b-m)*x/((qam+m2)*(a+m2));
    d=1+aa*d; if(Math.abs(d)<FPMIN)d=FPMIN; c=1+aa/c; if(Math.abs(c)<FPMIN)c=FPMIN;
    d=1/d; h*=d*c;
    aa=-(a+m)*(qab+m)*x/((a+m2)*(qap+m2));
    d=1+aa*d; if(Math.abs(d)<FPMIN)d=FPMIN; c=1+aa/c; if(Math.abs(c)<FPMIN)c=FPMIN;
    d=1/d; const del=d*c; h*=del; if(Math.abs(del-1)<EPS)break;
  }
  return h;
}
function logGamma(z) {
  const c=[76.18009172947146,-86.50532032941677,24.01409824083091,-1.231739572450155,0.1208650973866179e-2,-0.5395239384953e-5];
  let x=z,y=z,tmp=x+5.5; tmp-=(x+0.5)*Math.log(tmp);
  let ser=1.000000000190015;
  for(let j=0;j<6;j++){y++;ser+=c[j]/y;}
  return -tmp+Math.log(2.5066282746310005*ser/x);
}

// ── Wilcoxon ───────────────────────────────────────────────
function wilcoxon(d1, d2) {
  const n1=d1.length, n2=d2.length;
  const pool = [...d1.map(v=>({v,g:1})),...d2.map(v=>({v,g:2}))].sort((a,b)=>a.v-b.v);
  const ranked=[]; let i=0;
  while(i<pool.length){
    let j=i;
    while(j<pool.length-1&&pool[j].v===pool[j+1].v)j++;
    const avg=(i+j+2)/2;
    for(let k=i;k<=j;k++)ranked.push({...pool[k],rank:avg});
    i=j+1;
  }
  const tieGroups={};
  ranked.forEach(r=>{tieGroups[r.v]=(tieGroups[r.v]||0)+1;});
  const tieCorr=Object.values(tieGroups).reduce((s,t)=>s+(t**3-t),0);
  const R1=ranked.filter(r=>r.g===1).reduce((s,r)=>s+r.rank,0);
  const R2=ranked.filter(r=>r.g===2).reduce((s,r)=>s+r.rank,0);
  const U1=R1-n1*(n1+1)/2, U2=R2-n2*(n2+1)/2;
  const U=Math.min(U1,U2);
  const N=n1+n2;
  const meanU=n1*n2/2;
  const varU=n1*n2/12*((N+1)-tieCorr/(N*(N-1)));
  const z=(U-meanU)/Math.sqrt(varU);
  const p=2*normalCDF(z);
  // Effect size r = z/√N
  const r_effect = Math.abs(z)/Math.sqrt(N);
  return {n1,n2,R1,R2,U1,U2,U,meanU,varU,z,p,ranked,tieCorr,r_effect};
}

// ── Cohen's d interpretation ───────────────────────────────
function interpretCohenD(d) {
  if (d < 0.2)  return { label:'Sangat Kecil', color:'var(--text3)' };
  if (d < 0.5)  return { label:'Kecil', color:'var(--blue-l)' };
  if (d < 0.8)  return { label:'Sedang', color:'var(--amber-l)' };
  return { label:'Besar', color:'var(--green-l)' };
}
function interpretR(r) {
  if (r < 0.1)  return { label:'Sangat Kecil', color:'var(--text3)' };
  if (r < 0.3)  return { label:'Kecil', color:'var(--blue-l)' };
  if (r < 0.5)  return { label:'Sedang', color:'var(--amber-l)' };
  return { label:'Besar', color:'var(--green-l)' };
}

// ── Animation ──────────────────────────────────────────────
function delay(ms) { return new Promise(res => setTimeout(res, ms)); }

async function animateSteps(containerId, steps) {
  const container = document.getElementById(containerId);
  container.innerHTML = '';
  for (let i = 0; i < steps.length; i++) {
    const item = createStepEl(i+1, steps[i]);
    container.appendChild(item);
    await delay(30);
    item.classList.add('visible');
    await delay(steps[i].delay || 600);
  }
}

function createStepEl(num, s) {
  const el = document.createElement('div');
  el.className = 'step-item';
  let inner = `<div class="step-num">${num}</div><div class="step-content">`;
  if (s.label)       inner += `<div class="step-label">${s.label}</div>`;
  if (s.formula)     inner += `<div class="step-formula">${s.formula}</div>`;
  if (s.explanation) inner += `<div class="step-explanation">${s.explanation}</div>`;
  if (s.table)       inner += s.table;
  inner += '</div>';
  el.innerHTML = inner;
  return el;
}

function showSection(id) {
  const el = document.getElementById(id);
  el.style.display = 'block';
  setTimeout(() => el.scrollIntoView({ behavior:'smooth', block:'start' }), 100);
}

function setDot(id, state) {
  const dot = document.querySelector(`#${id} .ps-dot`);
  dot.classList.remove('active','done');
  if (state) dot.classList.add(state);
}
function setLine(id, done) { if(done) document.getElementById(id).classList.add('done'); }

// ── CANVAS CHARTS ──────────────────────────────────────────

// Histogram
function drawHistogram(canvasId, data, color, label) {
  const canvas = document.getElementById(canvasId);
  if (!canvas) return;
  const ctx = canvas.getContext('2d');
  const W=canvas.width, H=canvas.height;
  ctx.clearRect(0,0,W,H);
  ctx.fillStyle='#0e1428'; ctx.fillRect(0,0,W,H);

  const bins=7, min=Math.min(...data), max=Math.max(...data);
  const bw=(max-min)/bins||1;
  const counts=Array(bins).fill(0);
  data.forEach(v=>{ let b=Math.floor((v-min)/bw); if(b>=bins)b=bins-1; counts[b]++; });
  const maxC=Math.max(...counts);
  const pad={t:20,r:15,b:38,l:38};
  const cW=W-pad.l-pad.r, cH=H-pad.t-pad.b;

  // Grid
  for(let g=0;g<=4;g++){
    const y=pad.t+cH-(g/4)*cH;
    ctx.strokeStyle='rgba(99,130,255,0.1)'; ctx.lineWidth=1;
    ctx.beginPath(); ctx.moveTo(pad.l,y); ctx.lineTo(pad.l+cW,y); ctx.stroke();
    ctx.fillStyle='rgba(148,163,188,.5)'; ctx.font='9px Inter'; ctx.textAlign='right';
    ctx.fillText(((g/4)*maxC).toFixed(0), pad.l-5, y+3);
  }

  // Bars
  counts.forEach((c,i)=>{
    const x=pad.l+i*(cW/bins)+2, barW=cW/bins-4;
    const bh=(c/(maxC||1))*cH, y=pad.t+cH-bh;
    const grad=ctx.createLinearGradient(0,y,0,y+bh);
    grad.addColorStop(0,color); grad.addColorStop(1,color+'44');
    ctx.fillStyle=grad;
    ctx.beginPath(); ctx.roundRect(x,y,barW,bh,[4,4,0,0]); ctx.fill();
    const binCenter=min+(i+0.5)*bw;
    ctx.fillStyle='rgba(148,163,188,.7)'; ctx.font='8px Inter'; ctx.textAlign='center';
    ctx.fillText(binCenter.toFixed(1), x+barW/2, H-pad.b+13);
    if (c>0) { ctx.fillStyle=color; ctx.font='bold 9px Inter'; ctx.fillText(c, x+barW/2, y-3); }
  });

  // Normal curve
  const m=mean(data), s=stddev(data);
  ctx.strokeStyle='#f59e0b'; ctx.lineWidth=2; ctx.setLineDash([4,3]);
  ctx.beginPath();
  for(let px=pad.l;px<=pad.l+cW;px++){
    const xi=min+(px-pad.l)/cW*(max-min);
    const density=Math.exp(-0.5*((xi-m)/s)**2)/(s*Math.sqrt(2*Math.PI));
    const normalH=density*data.length*bw*cH/maxC;
    const py=pad.t+cH-normalH;
    px===pad.l?ctx.moveTo(px,py):ctx.lineTo(px,py);
  }
  ctx.stroke(); ctx.setLineDash([]);

  // Axes
  ctx.strokeStyle='rgba(99,130,255,0.25)'; ctx.lineWidth=1.5;
  ctx.beginPath(); ctx.moveTo(pad.l,pad.t); ctx.lineTo(pad.l,pad.t+cH); ctx.stroke();
  ctx.beginPath(); ctx.moveTo(pad.l,pad.t+cH); ctx.lineTo(pad.l+cW,pad.t+cH); ctx.stroke();
}

// Boxplot
function drawBoxplot(canvasId, d1, d2, lbl1, lbl2) {
  const canvas=document.getElementById(canvasId);
  if (!canvas) return;
  const ctx=canvas.getContext('2d');
  const W=canvas.width, H=canvas.height;
  ctx.clearRect(0,0,W,H); ctx.fillStyle='#0e1428'; ctx.fillRect(0,0,W,H);

  function Q(arr,q) { const s=sortAsc(arr); return s[Math.floor(s.length*q)]; }
  function stats(arr) {
    const q1=Q(arr,.25),q2=Q(arr,.5),q3=Q(arr,.75),iqr=q3-q1;
    const lo=Math.max(Math.min(...arr),q1-1.5*iqr),hi=Math.min(Math.max(...arr),q3+1.5*iqr);
    return {q1,q2,q3,lo,hi,mn:Math.min(...arr),mx:Math.max(...arr),mean:mean(arr)};
  }
  const s1=stats(d1), s2=stats(d2);
  const allV=[s1.mn,s1.mx,s2.mn,s2.mx];
  const gMin=Math.min(...allV),gMax=Math.max(...allV);
  const range=gMax-gMin||1;
  const pad={t:25,r:20,b:35,l:20};
  const cH=H-pad.t-pad.b;
  const colors=['#3b82f6','#8b5cf6'];
  const labels=[lbl1,lbl2];
  const toY=v=>pad.t+(1-(v-gMin)/range)*cH;

  [s1,s2].forEach((st,idx)=>{
    const cx=pad.l+(idx+0.5)*(W-pad.l-pad.r)/2;
    const bw2=30, c=colors[idx];

    // Scatter jitter points
    const arr=idx===0?d1:d2;
    arr.forEach(v=>{
      const jx=cx+(Math.random()-.5)*14;
      ctx.beginPath(); ctx.arc(jx,toY(v),2.5,0,Math.PI*2);
      ctx.fillStyle=c+'50'; ctx.fill();
    });

    // Whiskers
    ctx.strokeStyle=c+'aa'; ctx.lineWidth=1.5;
    ctx.beginPath(); ctx.moveTo(cx,toY(st.lo)); ctx.lineTo(cx,toY(st.hi)); ctx.stroke();
    [-10,10].forEach(d=>{ ctx.beginPath(); ctx.moveTo(cx+d,toY(st.lo)); ctx.lineTo(cx+d,toY(st.lo)); });
    ctx.beginPath(); ctx.moveTo(cx-10,toY(st.lo)); ctx.lineTo(cx+10,toY(st.lo)); ctx.stroke();
    ctx.beginPath(); ctx.moveTo(cx-10,toY(st.hi)); ctx.lineTo(cx+10,toY(st.hi)); ctx.stroke();

    // Box
    const bTop=toY(st.q3),bBot=toY(st.q1);
    const grad=ctx.createLinearGradient(cx-bw2,bTop,cx+bw2,bBot);
    grad.addColorStop(0,c+'66'); grad.addColorStop(1,c+'22');
    ctx.fillStyle=grad; ctx.strokeStyle=c; ctx.lineWidth=2;
    ctx.beginPath(); ctx.roundRect(cx-bw2,bTop,bw2*2,bBot-bTop,4); ctx.fill(); ctx.stroke();

    // Median
    ctx.strokeStyle='#f59e0b'; ctx.lineWidth=2.5;
    ctx.beginPath(); ctx.moveTo(cx-bw2,toY(st.q2)); ctx.lineTo(cx+bw2,toY(st.q2)); ctx.stroke();

    // Mean dot
    ctx.beginPath(); ctx.arc(cx,toY(st.mean),4,0,Math.PI*2);
    ctx.fillStyle='#fcd34d'; ctx.fill();

    // Labels
    ctx.fillStyle='rgba(148,163,188,.8)'; ctx.font='10px Inter'; ctx.textAlign='center';
    ctx.fillText(labels[idx].split(' ')[0], cx, H-pad.b+14);
    ctx.fillStyle=c; ctx.font='bold 9px Inter';
    ctx.fillText('med='+st.q2.toFixed(1), cx, bTop-5);
  });

  // Y-axis ticks
  const step=(gMax-gMin)/4;
  for(let i=0;i<=4;i++){
    const v=gMin+i*step, y=toY(v);
    ctx.fillStyle='rgba(148,163,188,.4)'; ctx.font='8px Inter'; ctx.textAlign='left';
    ctx.fillText(v.toFixed(1), 2, y+3);
  }
}

// Line chart
function drawLineChart(canvasId, d1, d2, lbl1, lbl2) {
  const canvas=document.getElementById(canvasId);
  if (!canvas) return;
  const ctx=canvas.getContext('2d');
  const W=canvas.width, H=canvas.height;
  ctx.clearRect(0,0,W,H); ctx.fillStyle='#0e1428'; ctx.fillRect(0,0,W,H);

  const allV=[...d1,...d2];
  const gMin=Math.min(...allV),gMax=Math.max(...allV);
  const range=gMax-gMin||1;
  const pad={t:20,r:20,b:35,l:38};
  const cW=W-pad.l-pad.r, cH=H-pad.t-pad.b;
  const toX=i=>pad.l+(i/(d1.length-1||1))*cW;
  const toY=v=>pad.t+(1-(v-gMin)/range)*cH;

  // Grid
  for(let g=0;g<=4;g++){
    const y=pad.t+(g/4)*cH;
    ctx.strokeStyle='rgba(99,130,255,0.1)'; ctx.lineWidth=1;
    ctx.beginPath(); ctx.moveTo(pad.l,y); ctx.lineTo(pad.l+cW,y); ctx.stroke();
    const val=gMax-(g/4)*(gMax-gMin);
    ctx.fillStyle='rgba(148,163,188,.4)'; ctx.font='8px Inter'; ctx.textAlign='right';
    ctx.fillText(val.toFixed(1),pad.l-4,y+3);
  }

  // Draw lines
  const drawLine=(data,color,dash=[])=>{
    ctx.strokeStyle=color; ctx.lineWidth=2; ctx.setLineDash(dash);
    const areaGrad=ctx.createLinearGradient(0,pad.t,0,pad.t+cH);
    areaGrad.addColorStop(0,color+'30'); areaGrad.addColorStop(1,color+'00');
    ctx.beginPath();
    data.forEach((v,i)=>{ i===0?ctx.moveTo(toX(i),toY(v)):ctx.lineTo(toX(i),toY(v)); });
    ctx.stroke();
    // Area fill
    ctx.lineTo(toX(data.length-1),pad.t+cH); ctx.lineTo(toX(0),pad.t+cH); ctx.closePath();
    ctx.fillStyle=areaGrad; ctx.fill();
    ctx.setLineDash([]);
    // Dots
    data.forEach((v,i)=>{
      ctx.beginPath(); ctx.arc(toX(i),toY(v),3,0,Math.PI*2);
      ctx.fillStyle=color; ctx.fill();
    });
  };

  drawLine(d1,'#3b82f6');
  drawLine(d2,'#8b5cf6',[5,3]);

  // Legend
  [[lbl1,'#3b82f6',[]],[lbl2,'#8b5cf6',[4,3]]].forEach(([lbl,c,dash],i)=>{
    const lx=pad.l+10+i*100, ly=pad.t+10;
    ctx.strokeStyle=c; ctx.lineWidth=2; ctx.setLineDash(dash);
    ctx.beginPath(); ctx.moveTo(lx,ly); ctx.lineTo(lx+18,ly); ctx.stroke();
    ctx.setLineDash([]);
    ctx.fillStyle=c; ctx.font='bold 9px Inter'; ctx.textAlign='left';
    ctx.fillText(lbl.split(' ')[0], lx+22, ly+3);
  });

  // X labels
  const step=Math.ceil(d1.length/5);
  d1.forEach((_,i)=>{
    if(i%step===0||i===d1.length-1){
      ctx.fillStyle='rgba(148,163,188,.5)'; ctx.font='8px Inter'; ctx.textAlign='center';
      ctx.fillText('R'+(i+1), toX(i), H-pad.b+13);
    }
  });
}

// Bar chart
function drawBarChart(canvasId, d1, d2, lbl1, lbl2) {
  const canvas=document.getElementById(canvasId);
  if (!canvas) return;
  const ctx=canvas.getContext('2d');
  const W=canvas.width, H=canvas.height;
  ctx.clearRect(0,0,W,H); ctx.fillStyle='#0e1428'; ctx.fillRect(0,0,W,H);

  const n=d1.length;
  const allV=[...d1,...d2];
  const gMax=Math.max(...allV);
  const pad={t:25,r:15,b:40,l:42};
  const cW=W-pad.l-pad.r, cH=H-pad.t-pad.b;
  const groupW=cW/n, bw=groupW*.38;
  const toY=v=>pad.t+(1-v/gMax)*cH;

  for(let g=0;g<=4;g++){
    const y=pad.t+(g/4)*cH;
    ctx.strokeStyle='rgba(99,130,255,0.1)'; ctx.lineWidth=1;
    ctx.beginPath(); ctx.moveTo(pad.l,y); ctx.lineTo(pad.l+cW,y); ctx.stroke();
    ctx.fillStyle='rgba(148,163,188,.4)'; ctx.font='8px Inter'; ctx.textAlign='right';
    ctx.fillText(((1-g/4)*gMax).toFixed(0),pad.l-4,y+3);
  }

  for(let i=0;i<n;i++){
    const cx=pad.l+i*groupW+groupW/2;
    // Bar A
    const yA=toY(d1[i]), hA=pad.t+cH-yA;
    const gA=ctx.createLinearGradient(0,yA,0,yA+hA);
    gA.addColorStop(0,'#3b82f6'); gA.addColorStop(1,'#3b82f655');
    ctx.fillStyle=gA;
    ctx.beginPath(); ctx.roundRect(cx-bw-2,yA,bw,hA,[2,2,0,0]); ctx.fill();
    // Bar B
    const yB=toY(d2[i]), hB=pad.t+cH-yB;
    const gB=ctx.createLinearGradient(0,yB,0,yB+hB);
    gB.addColorStop(0,'#8b5cf6'); gB.addColorStop(1,'#8b5cf655');
    ctx.fillStyle=gB;
    ctx.beginPath(); ctx.roundRect(cx+2,yB,bw,hB,[2,2,0,0]); ctx.fill();
    // X label
    ctx.fillStyle='rgba(148,163,188,.5)'; ctx.font='7px Inter'; ctx.textAlign='center';
    ctx.fillText('R'+(i+1), cx, H-pad.b+12);
  }

  // Legend
  [[lbl1,'#3b82f6'],[lbl2,'#8b5cf6']].forEach(([lbl,c],i)=>{
    const lx=pad.l+10+i*130;
    ctx.fillStyle=c; ctx.fillRect(lx,10,12,8);
    ctx.fillStyle=c; ctx.font='bold 9px Inter'; ctx.textAlign='left';
    ctx.fillText(lbl.split(' ')[0], lx+16, 18);
  });
}

// QQ Plot
function drawQQPlot(canvasId, data, color) {
  const canvas=document.getElementById(canvasId);
  if (!canvas) return;
  const ctx=canvas.getContext('2d');
  const W=canvas.width, H=canvas.height;
  ctx.clearRect(0,0,W,H); ctx.fillStyle='#0e1428'; ctx.fillRect(0,0,W,H);

  const n=data.length;
  const sorted=sortAsc(data);
  const theoretical=[];
  for(let i=1;i<=n;i++) theoretical.push(normalInvCDF((i-0.375)/(n+0.25)));

  const tMin=Math.min(...theoretical),tMax=Math.max(...theoretical);
  const dMin=Math.min(...sorted),dMax=Math.max(...sorted);
  const pad={t:20,r:20,b:40,l:45};
  const cW=W-pad.l-pad.r, cH=H-pad.t-pad.b;
  const toX=v=>pad.l+(v-tMin)/(tMax-tMin)*cW;
  const toY=v=>pad.t+(1-(v-dMin)/(dMax-dMin))*cH;

  // Grid
  for(let g=0;g<=3;g++){
    const y=pad.t+(g/3)*cH;
    ctx.strokeStyle='rgba(99,130,255,0.1)'; ctx.lineWidth=1;
    ctx.beginPath(); ctx.moveTo(pad.l,y); ctx.lineTo(pad.l+cW,y); ctx.stroke();
  }

  // Reference line
  const refSlope=(dMax-dMin)/(tMax-tMin);
  const refIntercept=mean(sorted)-refSlope*mean(theoretical);
  const x1=tMin, y1=refSlope*x1+refIntercept;
  const x2=tMax, y2=refSlope*x2+refIntercept;
  ctx.strokeStyle='#f59e0b'; ctx.lineWidth=1.5; ctx.setLineDash([5,3]);
  ctx.beginPath(); ctx.moveTo(toX(x1),toY(y1)); ctx.lineTo(toX(x2),toY(y2)); ctx.stroke();
  ctx.setLineDash([]);

  // Points
  theoretical.forEach((t,i)=>{
    ctx.beginPath(); ctx.arc(toX(t),toY(sorted[i]),3.5,0,Math.PI*2);
    ctx.fillStyle=color; ctx.globalAlpha=0.8; ctx.fill(); ctx.globalAlpha=1;
  });

  // Axis labels
  ctx.fillStyle='rgba(148,163,188,.5)'; ctx.font='8px Inter'; ctx.textAlign='center';
  ctx.fillText('Theoretical Quantiles', pad.l+cW/2, H-5);
  ctx.save(); ctx.translate(10, pad.t+cH/2); ctx.rotate(-Math.PI/2);
  ctx.fillText('Sample Quantiles', 0, 0); ctx.restore();

  // Tick labels
  [-2,-1,0,1,2].forEach(v=>{
    if(v>=tMin&&v<=tMax){
      ctx.fillStyle='rgba(148,163,188,.4)'; ctx.font='7px JetBrains Mono'; ctx.textAlign='center';
      ctx.fillText(v, toX(v), H-pad.b+13);
    }
  });
}

// Z/t distribution curve
function drawZCurve(canvasId, z, alpha, label='z') {
  const canvas=document.getElementById(canvasId);
  if (!canvas) return;
  const ctx=canvas.getContext('2d');
  const W=canvas.width, H=canvas.height;
  ctx.clearRect(0,0,W,H); ctx.fillStyle='#0e1428'; ctx.fillRect(0,0,W,H);

  const pad={t:20,r:25,b:35,l:25};
  const cW=W-pad.l-pad.r, cH=H-pad.t-pad.b;
  const xMin=-4,xMax=4;
  const toX=v=>pad.l+(v-xMin)/(xMax-xMin)*cW;
  const phi=x=>Math.exp(-x*x/2)/Math.sqrt(2*Math.PI);
  const maxPhi=phi(0);
  const toY=v=>pad.t+cH-v/maxPhi*cH;
  const zCrit=Math.abs(normalInvCDF(alpha/2));

  function fillRegion(from,to,color){
    ctx.beginPath(); ctx.moveTo(toX(from),pad.t+cH);
    for(let x=from;x<=to;x+=0.05) ctx.lineTo(toX(x),toY(phi(x)));
    ctx.lineTo(toX(to),pad.t+cH); ctx.closePath();
    ctx.fillStyle=color; ctx.fill();
  }

  fillRegion(xMin,-zCrit,'rgba(244,63,94,0.2)');
  fillRegion(zCrit,xMax,'rgba(244,63,94,0.2)');
  const absZ=Math.min(Math.abs(z),4);
  if(z<0) fillRegion(xMin,Math.max(-4,-absZ),'rgba(59,130,246,0.35)');
  else fillRegion(Math.min(4,absZ),xMax,'rgba(59,130,246,0.35)');

  // Curve
  ctx.strokeStyle='#60a5fa'; ctx.lineWidth=2;
  ctx.beginPath();
  for(let x=xMin;x<=xMax;x+=0.04){
    const px=toX(x),py=toY(phi(x));
    x<=xMin+0.04?ctx.moveTo(px,py):ctx.lineTo(px,py);
  }
  ctx.stroke();

  // Critical lines
  [-zCrit,zCrit].forEach(xc=>{
    ctx.strokeStyle='rgba(244,63,94,0.7)'; ctx.lineWidth=1.5; ctx.setLineDash([4,3]);
    ctx.beginPath(); ctx.moveTo(toX(xc),pad.t); ctx.lineTo(toX(xc),pad.t+cH); ctx.stroke();
    ctx.setLineDash([]);
    ctx.fillStyle='rgba(244,63,94,.8)'; ctx.font='9px JetBrains Mono'; ctx.textAlign='center';
    ctx.fillText(label+'='+xc.toFixed(2), toX(xc), pad.t+10);
  });

  // Test statistic
  const clampZ=Math.max(-4,Math.min(4,z));
  ctx.strokeStyle='#f59e0b'; ctx.lineWidth=2; ctx.setLineDash([3,3]);
  ctx.beginPath(); ctx.moveTo(toX(clampZ),pad.t); ctx.lineTo(toX(clampZ),pad.t+cH); ctx.stroke();
  ctx.setLineDash([]);
  ctx.fillStyle='#fcd34d'; ctx.font='bold 9px JetBrains Mono'; ctx.textAlign='center';
  ctx.fillText(label+'='+z.toFixed(3), toX(clampZ), H-pad.b+14);

  // Axis
  [-3,-2,-1,0,1,2,3].forEach(v=>{
    ctx.fillStyle='rgba(148,163,188,.4)'; ctx.font='8px Inter'; ctx.textAlign='center';
    ctx.fillText(v, toX(v), H-pad.b+26);
  });
}

// ── Effect Size Bar ────────────────────────────────────────
function renderEffectSize(isNormal, testRes) {
  showSection('effect-section');
  const d = isNormal ? testRes.d_cohen : null;
  const r = isNormal ? null : testRes.r_effect;

  let cards = '';
  if (isNormal) {
    const interp = interpretCohenD(d);
    const pct = Math.min(d/1.5*100, 100);
    cards += `
      <div class="effect-card">
        <div class="effect-name">Cohen's d</div>
        <div class="effect-val" style="color:${interp.color}">${d.toFixed(4)}</div>
        <div class="effect-label">Ukuran Efek: <strong style="color:${interp.color}">${interp.label}</strong></div>
        <div class="effect-bar-wrap">
          <div class="effect-bar-bg"><div class="effect-bar-fill" style="width:${pct}%;background:${interp.color}"></div></div>
        </div>
      </div>
      <div class="effect-card">
        <div class="effect-name">Mean Difference</div>
        <div class="effect-val" style="color:var(--blue-l)">${(testRes.m1-testRes.m2).toFixed(4)}</div>
        <div class="effect-label">Selisih rata-rata A − B</div>
      </div>
      <div class="effect-card">
        <div class="effect-name">95% CI of Diff</div>
        <div class="effect-val" style="color:var(--cyan-l);font-size:1rem;">[${((testRes.m1-testRes.m2)-1.96*testRes.se).toFixed(2)}, ${((testRes.m1-testRes.m2)+1.96*testRes.se).toFixed(2)}]</div>
        <div class="effect-label">Confidence Interval perbedaan mean</div>
      </div>
    `;
  } else {
    const interp = interpretR(r);
    const pct = Math.min(r/0.7*100, 100);
    cards += `
      <div class="effect-card">
        <div class="effect-name">Effect Size r</div>
        <div class="effect-val" style="color:${interp.color}">${r.toFixed(4)}</div>
        <div class="effect-label">Ukuran Efek: <strong style="color:${interp.color}">${interp.label}</strong></div>
        <div class="effect-bar-wrap">
          <div class="effect-bar-bg"><div class="effect-bar-fill" style="width:${pct}%;background:${interp.color}"></div></div>
        </div>
      </div>
      <div class="effect-card">
        <div class="effect-name">U Statistic</div>
        <div class="effect-val" style="color:var(--blue-l)">${testRes.U.toFixed(0)}</div>
        <div class="effect-label">Mann-Whitney U (nilai lebih kecil = lebih berbeda)</div>
      </div>
      <div class="effect-card">
        <div class="effect-name">Z Score</div>
        <div class="effect-val" style="color:var(--purple-l)">${testRes.z.toFixed(4)}</div>
        <div class="effect-label">Statistik Z aproksimasi normal</div>
      </div>
    `;
  }

  const benchmarks = isNormal
    ? `<div class="interp-item"><div class="interp-dot" style="background:var(--text3)"></div><div class="interp-text"><strong>d &lt; 0.2</strong> → Sangat Kecil (trivial)</div></div>
       <div class="interp-item"><div class="interp-dot" style="background:var(--blue-l)"></div><div class="interp-text"><strong>d = 0.2–0.5</strong> → Kecil (small effect)</div></div>
       <div class="interp-item"><div class="interp-dot" style="background:var(--amber-l)"></div><div class="interp-text"><strong>d = 0.5–0.8</strong> → Sedang (medium effect)</div></div>
       <div class="interp-item"><div class="interp-dot" style="background:var(--green-l)"></div><div class="interp-text"><strong>d ≥ 0.8</strong> → Besar (large effect)</div></div>`
    : `<div class="interp-item"><div class="interp-dot" style="background:var(--text3)"></div><div class="interp-text"><strong>r &lt; 0.1</strong> → Sangat Kecil</div></div>
       <div class="interp-item"><div class="interp-dot" style="background:var(--blue-l)"></div><div class="interp-text"><strong>r = 0.1–0.3</strong> → Kecil</div></div>
       <div class="interp-item"><div class="interp-dot" style="background:var(--amber-l)"></div><div class="interp-text"><strong>r = 0.3–0.5</strong> → Sedang</div></div>
       <div class="interp-item"><div class="interp-dot" style="background:var(--green-l)"></div><div class="interp-text"><strong>r ≥ 0.5</strong> → Besar</div></div>`;

  document.getElementById('effect-content').innerHTML = `
    <div class="effect-grid">${cards}</div>
    <div class="interpretation-box">
      <h4>📏 Panduan Interpretasi Effect Size (${isNormal ? "Cohen's d" : "r = |z|/√N"})</h4>
      ${benchmarks}
    </div>`;
}

// ── MAIN ANALYSIS ──────────────────────────────────────────
async function startAnalysis() {
  if (activeDataset === 'custom') {
    globalData1 = parseData(document.getElementById('data1').value);
    globalData2 = parseData(document.getElementById('data2').value);
  }

  if (globalData1.length < 3 || globalData2.length < 3) {
    alert('Setiap kelompok harus memiliki minimal 3 data!');
    return;
  }

  globalAlpha = parseFloat(document.getElementById('alpha-select').value);

  // Reset sections
  ['desc-section','normality-section','test-section','effect-section','conclusion-section'].forEach(id=>{
    document.getElementById(id).style.display='none';
  });

  document.getElementById('progress-tracker').style.display='flex';
  ['pl-1','pl-2','pl-3'].forEach(id=>document.getElementById(id).classList.remove('done'));
  ['ps-norm','ps-viz','ps-test','ps-conc'].forEach(id=>{
    const dot=document.querySelector(`#${id} .ps-dot`);
    dot.classList.remove('active','done');
  });

  setDot('ps-norm','active');

  // ── Step 1: Descriptive + Charts ────────────────────────
  showSection('desc-section');
  renderDescStats();
  await delay(300);
  drawHistogram('chart-hist-a', globalData1, '#3b82f6', globalLabel1);
  drawHistogram('chart-hist-b', globalData2, '#8b5cf6', globalLabel2);
  drawBoxplot('chart-boxplot', globalData1, globalData2, globalLabel1, globalLabel2);
  drawLineChart('chart-line', globalData1, globalData2, globalLabel1, globalLabel2);
  drawBarChart('chart-bar', globalData1, globalData2, globalLabel1, globalLabel2);

  setDot('ps-viz','done');
  setLine('pl-1', true);
  await delay(600);

  // ── Step 2: Normality ────────────────────────────────────
  setDot('ps-norm','done');
  setDot('ps-viz','active');
  await runNormality();
}

function renderDescStats() {
  const d1=globalData1, d2=globalData2;
  const m1=mean(d1),m2=mean(d2);
  const s1=stddev(d1),s2=stddev(d2);
  const med1=median(d1),med2=median(d2);
  const n=d1.length;

  document.getElementById('desc-stats-grid').innerHTML = `
    <div class="ds-stat-card"><div class="dsc-label">n Responden</div><div class="dsc-value color-blue">${n}</div><div class="dsc-sub">per kelompok</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Mean A (${globalLabel1.split(' ')[0]})</div><div class="dsc-value color-blue">${m1.toFixed(3)}</div><div class="dsc-sub">± ${s1.toFixed(3)} SD</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Mean B (${globalLabel2.split(' ')[0]})</div><div class="dsc-value color-purple">${m2.toFixed(3)}</div><div class="dsc-sub">± ${s2.toFixed(3)} SD</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Median A</div><div class="dsc-value color-cyan">${med1.toFixed(1)}</div><div class="dsc-sub">nilai tengah</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Median B</div><div class="dsc-value color-purple">${med2.toFixed(1)}</div><div class="dsc-sub">nilai tengah</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Δ Mean (B−A)</div><div class="dsc-value ${m2-m1>=0?'color-green':'color-rose'}">${(m2-m1>=0?'+':'') + (m2-m1).toFixed(3)}</div><div class="dsc-sub">selisih rata-rata</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Min A</div><div class="dsc-value color-amber">${Math.min(...d1)}</div><div class="dsc-sub">nilai terkecil</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Max A</div><div class="dsc-value color-amber">${Math.max(...d1)}</div><div class="dsc-sub">nilai terbesar</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Range A</div><div class="dsc-value color-amber">${Math.max(...d1)-Math.min(...d1)}</div><div class="dsc-sub">jangkauan data</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Min B</div><div class="dsc-value color-amber">${Math.min(...d2)}</div><div class="dsc-sub">nilai terkecil</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Max B</div><div class="dsc-value color-amber">${Math.max(...d2)}</div><div class="dsc-sub">nilai terbesar</div></div>
    <div class="ds-stat-card"><div class="dsc-label">Range B</div><div class="dsc-value color-amber">${Math.max(...d2)-Math.min(...d2)}</div><div class="dsc-sub">jangkauan data</div></div>
  `;
}

async function runNormality() {
  showSection('normality-section');
  const sw1 = shapiroWilk(globalData1);
  const sw2 = shapiroWilk(globalData2);
  globalNorm1 = sw1; globalNorm2 = sw2;

  // Steps A
  await animateSteps('norm-steps-content-a', buildNormSteps(globalData1, sw1, globalLabel1));

  // QQ Plots
  drawQQPlot('chart-qq-a', globalData1, '#3b82f6');
  drawQQPlot('chart-qq-b', globalData2, '#8b5cf6');
  await delay(400);

  // Steps B
  await animateSteps('norm-steps-content-b', buildNormSteps(globalData2, sw2, globalLabel2));

  // Result table
  const makeRow=(label,d,sw)=>{
    const m=mean(d),s=stddev(d);
    // Data konstan tidak dapat diuji Shapiro-Wilk
    const isN = sw.constant ? false : (sw.p > globalAlpha);
    const wStr = sw.constant ? 'N/A (konstan)' : (sw.W?.toFixed(4) ?? '-');
    const pStr = sw.constant ? '< 0.001' : (sw.p?.toFixed(4) ?? '-');
    const badge = sw.constant
      ? `<span class="badge-abnormal">⚠️ Konstan (SD=0)</span>`
      : `<span class="${isN?'badge-normal':'badge-abnormal'}">${isN?'✓ Normal':'✗ Tidak Normal'}</span>`;
    return `<tr>
      <td>${label}</td><td>${d.length}</td>
      <td>${m.toFixed(4)}</td><td>${isNaN(s)||s===0?'0':s.toFixed(4)}</td>
      <td>${Math.min(...d)}</td><td>${Math.max(...d)}</td>
      <td>${wStr}</td><td>${pStr}</td>
      <td>${badge}</td>
    </tr>`;
  };
  document.getElementById('norm-table-body').innerHTML =
    makeRow(globalLabel1,globalData1,sw1) + makeRow(globalLabel2,globalData2,sw2);
  document.getElementById('norm-result-table').style.display='block';

  await delay(500);

  const bothNorm = sw1.p>globalAlpha && sw2.p>globalAlpha;
  const decBox = document.getElementById('norm-decision');
  decBox.style.display='block';
  if (bothNorm) {
    decBox.className='decision-box normal';
    decBox.innerHTML=`<strong>✅ Kedua kelompok berdistribusi NORMAL</strong><br>
      p-A=${sw1.p.toFixed(4)} > α=${globalAlpha} &nbsp;|&nbsp; p-B=${sw2.p.toFixed(4)} > α=${globalAlpha}<br>
      → Melanjutkan ke <strong>Independent Samples T-Test (Parametrik)</strong>`;
  } else {
    decBox.className='decision-box abnormal';
    decBox.innerHTML=`<strong>⚠️ Data TIDAK memenuhi asumsi normalitas</strong><br>
      p-A=${sw1.p.toFixed(4)} &nbsp;|&nbsp; p-B=${sw2.p.toFixed(4)} &nbsp;|&nbsp; α=${globalAlpha}<br>
      → Melanjutkan ke <strong>Wilcoxon Rank-Sum Test / Mann-Whitney U (Non-Parametrik)</strong>`;
  }

  setDot('ps-norm','done');
  setLine('pl-2',true);
  setDot('ps-test','active');
  await delay(1000);

  if (bothNorm) await runTTest();
  else          await runWilcoxon();
}

function buildNormSteps(data, sw, label) {
  const n=data.length;
  const m=mean(data).toFixed(4);
  const s=stddev(data);
  const sStr = isNaN(s) || s===0 ? '0 (konstan)' : s.toFixed(4);
  const sorted=sortAsc(data);
  const show=Math.min(n,8);
  let tableHTML=`<table class="step-table"><tr><th>i</th><th>x(i) terurut</th>${sw.a&&sw.a.length?'<th>aᵢ</th>':''}</tr>`;
  for(let i=0;i<show;i++) tableHTML+=`<tr><td>${i+1}</td><td>${sorted[i]}</td>${sw.a&&i<sw.a.length?`<td>${sw.a[i].toFixed(4)}</td>`:''}</tr>`;
  if(n>show) tableHTML+=`<tr><td colspan="3" style="color:var(--text3)">... ${n-show} data lainnya</td></tr>`;
  tableHTML+='</table>';

  // Data konstan: semua nilai sama
  if (sw.constant) {
    return [
      { label:'Hipotesis', formula:`H₀: Data ${label} berdistribusi Normal\nH₁: Data ${label} TIDAK berdistribusi Normal`, explanation:`Uji Shapiro-Wilk, α=${globalAlpha}`, delay:700 },
      { label:'Statistik Deskriptif', formula:`n=${n}  |  x̄=${m}  |  s=0 (konstan!)  |  min=${Math.min(...data)}  |  max=${Math.max(...data)}`, explanation:'Semua nilai identik → varians = 0.', table:tableHTML, delay:700 },
      { label:'⚠️ Data Konstan Terdeteksi!', formula:`SS = Σ(xᵢ − x̄)² = 0\nW = tidak dapat dihitung (SS = 0)`, explanation:`<span class="highlight-val red">Data ${label} KONSTAN — semua nilai sama (${data[0]}). Shapiro-Wilk tidak dapat dihitung. Data akan diperlakukan sebagai TIDAK NORMAL → lanjut ke Wilcoxon.</span>`, delay:900 }
    ];
  }

  const isN=sw.p>globalAlpha;
  return [
    { label:'Hipotesis', formula:`H₀: Data ${label} berdistribusi Normal\nH₁: Data ${label} TIDAK berdistribusi Normal`, explanation:`Uji Shapiro-Wilk, α=${globalAlpha}`, delay:700 },
    { label:'Statistik Deskriptif', formula:`n=${n}  |  x̄=${m}  |  s=${sStr}  |  min=${Math.min(...data)}  |  max=${Math.max(...data)}`, explanation:`Ringkasan data ${label}`, delay:700 },
    { label:'Urutkan Data & Koefisien aᵢ', explanation:'Data diurutkan dan koefisien aᵢ dihitung dari tabel Shapiro-Wilk (atau aproksimasi statistik order).', table:tableHTML, delay:900 },
    { label:'Hitung W Statistic', formula:`W = [Σ aᵢ(x(n+1-i) − x(i))]² / Σ(xᵢ − x̄)²\nW = ${sw.W?.toFixed(6)??'-'}`, explanation:`Nilai W=${sw.W?.toFixed(4)??'-'}. Semakin mendekati 1, semakin normal distribusinya.`, delay:800 },
    { label:'Kesimpulan Normalitas', formula:`p-value = ${sw.p?.toFixed(6)??'-'}  vs  α = ${globalAlpha}`, explanation: isN
        ? `p=${sw.p?.toFixed(4)} > α=${globalAlpha} → <span class="highlight-val">GAGAL TOLAK H₀ → Data Normal ✅</span>`
        : `p=${sw.p?.toFixed(4)} ≤ α=${globalAlpha} → <span class="highlight-val red">TOLAK H₀ → Data TIDAK Normal ⚠️</span>`, delay:800 }
  ];
}

async function runTTest() {
  showSection('test-section');
  document.getElementById('test-title-wrap').innerHTML=`
    <h2>Independent Samples T-Test <span class="method-tag">Parametrik</span></h2>
    <p>Kedua kelompok normal → uji parametrik digunakan</p>`;
  document.getElementById('test-concept').innerHTML=`
    <div class="concept-icon">💡</div>
    <div class="concept-text">
      <strong>Konsep T-Test:</strong> Membandingkan rata-rata dua kelompok independen. Asumsi: data normal & variansi homogen (pooled). Rumus: <em>t = (x̄₁ − x̄₂) / (Sp × √(1/n₁ + 1/n₂))</em>. Jika |t| > t_kritis ATAU p &lt; α → ada perbedaan signifikan.
    </div>`;

  const res = tTest(globalData1, globalData2);
  const steps = [
    { label:'Hipotesis', formula:`H₀: μ₁ = μ₂  (tidak ada perbedaan)\nH₁: μ₁ ≠ μ₂  (ada perbedaan) — two-tailed, α=${globalAlpha}`, explanation:'Uji dua arah.', delay:700 },
    { label:'Statistik Deskriptif', formula:`Kel.A: x̄₁=${res.m1.toFixed(4)}, s₁=${res.s1.toFixed(4)}, n₁=${res.n1}\nKel.B: x̄₂=${res.m2.toFixed(4)}, s₂=${res.s2.toFixed(4)}, n₂=${res.n2}`, delay:700 },
    { label:'Pooled Variance Sp²', formula:`Sp² = [(n₁−1)·s₁² + (n₂−1)·s₂²] / (n₁+n₂−2)\n    = [(${res.n1}-1)×${res.s1.toFixed(4)}² + (${res.n2}-1)×${res.s2.toFixed(4)}²] / ${res.df}\n    = ${res.sp2.toFixed(6)}\nSp  = ${res.sp.toFixed(6)}`, delay:800 },
    { label:'Standard Error (SE)', formula:`SE = Sp × √(1/n₁ + 1/n₂)\n   = ${res.sp.toFixed(4)} × √(1/${res.n1} + 1/${res.n2})\n   = ${res.se.toFixed(6)}`, delay:700 },
    { label:'Statistik t', formula:`t = (x̄₁ − x̄₂) / SE\n  = (${res.m1.toFixed(4)} − ${res.m2.toFixed(4)}) / ${res.se.toFixed(4)}\n  = ${res.t.toFixed(6)}  (df = ${res.df})`, delay:800 },
    { label:'p-value & Keputusan', formula:`p-value = 2 × P(T > |t|) = ${res.p.toFixed(6)}`, explanation: res.p<globalAlpha
        ? `p=${res.p.toFixed(4)} < α=${globalAlpha} → <span class="highlight-val red">TOLAK H₀ → Ada perbedaan signifikan ✅</span>`
        : `p=${res.p.toFixed(4)} ≥ α=${globalAlpha} → <span class="highlight-val">GAGAL TOLAK H₀ → Tidak ada perbedaan signifikan</span>`, delay:800 }
  ];

  await animateSteps('test-steps-content', steps);

  // Charts
  document.getElementById('test-charts-grid').innerHTML=`
    <div class="chart-wrap"><h4>📦 Boxplot + Jitter</h4><canvas id="chart-tp-box" width="320" height="220"></canvas></div>
    <div class="chart-wrap"><h4>📉 Distribusi t (t=${res.t.toFixed(3)}, df=${res.df})</h4><canvas id="chart-tp-t" width="320" height="220"></canvas></div>`;
  await delay(200);
  drawBoxplot('chart-tp-box', globalData1, globalData2, globalLabel1, globalLabel2);
  drawZCurve('chart-tp-t', res.t, globalAlpha, 't');

  // Result table
  const rt = document.getElementById('test-result-table');
  rt.style.display='block';
  rt.innerHTML=`<h3>📊 Tabel Hasil T-Test</h3>
    <table class="result-table">
      <thead><tr><th>Parameter</th><th>${globalLabel1}</th><th>${globalLabel2}</th><th>Hasil</th></tr></thead>
      <tbody>
        <tr><td>n</td><td>${res.n1}</td><td>${res.n2}</td><td>—</td></tr>
        <tr><td>Mean (x̄)</td><td>${res.m1.toFixed(4)}</td><td>${res.m2.toFixed(4)}</td><td>Δ=${(res.m1-res.m2).toFixed(4)}</td></tr>
        <tr><td>Std Dev</td><td>${res.s1.toFixed(4)}</td><td>${res.s2.toFixed(4)}</td><td>—</td></tr>
        <tr><td>Variance</td><td>${res.v1.toFixed(4)}</td><td>${res.v2.toFixed(4)}</td><td>—</td></tr>
        <tr><td>Pooled Sp</td><td colspan="2" style="text-align:center">${res.sp.toFixed(6)}</td><td>—</td></tr>
        <tr><td>SE</td><td colspan="2" style="text-align:center">${res.se.toFixed(6)}</td><td>—</td></tr>
        <tr><td>t-statistic</td><td colspan="2" style="text-align:center">${res.t.toFixed(6)}</td><td>df=${res.df}</td></tr>
        <tr><td>p-value</td><td colspan="2" style="text-align:center">${res.p.toFixed(6)}</td><td><span class="${res.p<globalAlpha?'badge-sig':'badge-nonsig'}">${res.p<globalAlpha?'Signifikan':'Tidak Signifikan'}</span></td></tr>
        <tr><td>Cohen's d</td><td colspan="2" style="text-align:center">${res.d_cohen.toFixed(4)}</td><td>${interpretCohenD(res.d_cohen).label}</td></tr>
      </tbody>
    </table>`;

  setDot('ps-test','done');
  setLine('pl-3',true);
  setDot('ps-conc','active');
  await delay(600);
  renderEffectSize(true, res);
  await delay(600);
  await runConclusion('ttest', res);
}

async function runWilcoxon() {
  showSection('test-section');
  document.getElementById('test-title-wrap').innerHTML=`
    <h2>Wilcoxon Rank-Sum Test <span class="method-tag">Non-Parametrik</span></h2>
    <p>Data tidak normal → uji non-parametrik (Mann-Whitney U)</p>`;
  document.getElementById('test-concept').innerHTML=`
    <div class="concept-icon">💡</div>
    <div class="concept-text">
      <strong>Konsep Wilcoxon Rank-Sum / Mann-Whitney U:</strong> Alternatif non-parametrik T-Test. Semua data <em>digabung dan dirangking</em>, lalu jumlah rank dibandingkan antar kelompok. Tidak mengasumsikan distribusi normal. Statistik U dikonversi ke Z untuk menghitung p-value.
    </div>`;

  const res = wilcoxon(globalData1, globalData2);

  // Ranked table (max 12)
  const showR=Math.min(res.ranked.length,12);
  let rankTable=`<table class="step-table"><tr><th>Nilai</th><th>Kelompok</th><th>Rank</th></tr>`;
  for(let i=0;i<showR;i++){
    const r=res.ranked[i];
    rankTable+=`<tr><td>${r.v}</td><td style="color:${r.g===1?'#60a5fa':'#a78bfa'}">${r.g===1?globalLabel1.split(' ')[0]:globalLabel2.split(' ')[0]}</td><td>${r.rank}</td></tr>`;
  }
  if(res.ranked.length>showR) rankTable+=`<tr><td colspan="3" style="color:var(--text3)">... ${res.ranked.length-showR} data lainnya</td></tr>`;
  rankTable+='</table>';

  const steps = [
    { label:'Hipotesis', formula:`H₀: Distribusi ${globalLabel1} = Distribusi ${globalLabel2}\nH₁: Distribusi berbeda — two-tailed, α=${globalAlpha}`, delay:700 },
    { label:'Gabung & Ranking', explanation:'Gabungkan semua data, urutkan dari terkecil, beri rank. Data sama (ties) → rank rata-rata.', table:rankTable, delay:900 },
    { label:'Jumlah Rank', formula:`R₁ (${globalLabel1.split(' ')[0]}) = ${res.R1.toFixed(2)}\nR₂ (${globalLabel2.split(' ')[0]}) = ${res.R2.toFixed(2)}\nVerifikasi: R₁+R₂ = ${(res.R1+res.R2).toFixed(0)} = N(N+1)/2 = ${(res.n1+res.n2)*(res.n1+res.n2+1)/2}`, delay:800 },
    { label:'Statistik U (Mann-Whitney)', formula:`U₁ = R₁ − n₁(n₁+1)/2 = ${res.U1.toFixed(2)}\nU₂ = R₂ − n₂(n₂+1)/2 = ${res.U2.toFixed(2)}\nU  = min(U₁,U₂) = ${res.U.toFixed(2)}`, delay:800 },
    { label:'Aproksimasi Normal Z', formula:`μU = n₁n₂/2 = ${res.meanU.toFixed(4)}\nσU = √[n₁n₂((N+1)−tieCorr)/(12)] = ${Math.sqrt(res.varU).toFixed(4)}\nz  = (U − μU) / σU = ${res.z.toFixed(6)}`, delay:900 },
    { label:'p-value & Keputusan', formula:`p-value = 2 × Φ(z) = ${res.p.toFixed(6)}`, explanation: res.p<globalAlpha
        ? `p=${res.p.toFixed(4)} < α=${globalAlpha} → <span class="highlight-val red">TOLAK H₀ → Ada perbedaan signifikan ✅</span>`
        : `p=${res.p.toFixed(4)} ≥ α=${globalAlpha} → <span class="highlight-val">GAGAL TOLAK H₀ → Tidak ada perbedaan signifikan</span>`, delay:800 }
  ];

  await animateSteps('test-steps-content', steps);

  // Charts
  document.getElementById('test-charts-grid').innerHTML=`
    <div class="chart-wrap"><h4>📦 Boxplot + Jitter</h4><canvas id="chart-wlc-box" width="320" height="220"></canvas></div>
    <div class="chart-wrap"><h4>📉 Distribusi Normal Z (z=${res.z.toFixed(3)})</h4><canvas id="chart-wlc-z" width="320" height="220"></canvas></div>`;
  await delay(200);
  drawBoxplot('chart-wlc-box', globalData1, globalData2, globalLabel1, globalLabel2);
  drawZCurve('chart-wlc-z', res.z, globalAlpha, 'z');

  // Result table
  const rt = document.getElementById('test-result-table');
  rt.style.display='block';
  rt.innerHTML=`<h3>📊 Tabel Hasil Wilcoxon Rank-Sum (Mann-Whitney U)</h3>
    <table class="result-table">
      <thead><tr><th>Parameter</th><th>Nilai</th></tr></thead>
      <tbody>
        <tr><td>n₁ (${globalLabel1})</td><td>${res.n1}</td></tr>
        <tr><td>n₂ (${globalLabel2})</td><td>${res.n2}</td></tr>
        <tr><td>R₁ (Jumlah Rank Kel.A)</td><td>${res.R1.toFixed(2)}</td></tr>
        <tr><td>R₂ (Jumlah Rank Kel.B)</td><td>${res.R2.toFixed(2)}</td></tr>
        <tr><td>U₁</td><td>${res.U1.toFixed(2)}</td></tr>
        <tr><td>U₂</td><td>${res.U2.toFixed(2)}</td></tr>
        <tr><td>U (min)</td><td>${res.U.toFixed(2)}</td></tr>
        <tr><td>μU (Mean U)</td><td>${res.meanU.toFixed(4)}</td></tr>
        <tr><td>σU (SD U)</td><td>${Math.sqrt(res.varU).toFixed(4)}</td></tr>
        <tr><td>z-statistic</td><td>${res.z.toFixed(6)}</td></tr>
        <tr><td>p-value</td><td>${res.p.toFixed(6)} → <span class="${res.p<globalAlpha?'badge-sig':'badge-nonsig'}">${res.p<globalAlpha?'Signifikan':'Tidak Signifikan'}</span></td></tr>
        <tr><td>Effect size r</td><td>${res.r_effect.toFixed(4)} (${interpretR(res.r_effect).label})</td></tr>
      </tbody>
    </table>`;

  setDot('ps-test','done');
  setLine('pl-3',true);
  setDot('ps-conc','active');
  await delay(600);
  renderEffectSize(false, res);
  await delay(600);
  await runConclusion('wilcoxon', res);
}

async function runConclusion(type, res) {
  showSection('conclusion-section');
  const isNorm1=globalNorm1.p>globalAlpha;
  const isNorm2=globalNorm2.p>globalAlpha;
  const bothNorm=isNorm1&&isNorm2;
  const isSig=res.p<globalAlpha;
  const m1=type==='ttest'?res.m1:mean(globalData1);
  const m2=type==='ttest'?res.m2:mean(globalData2);
  const stat=type==='ttest'?`t(${res.df}) = ${res.t.toFixed(4)}`:`z = ${res.z.toFixed(4)}`;
  const effSize=type==='ttest'?`d = ${res.d_cohen.toFixed(4)} (${interpretCohenD(res.d_cohen).label})`:`r = ${res.r_effect.toFixed(4)} (${interpretR(res.r_effect).label})`;

  document.getElementById('conclusion-content').innerHTML = `
    <div class="conclusion-verdict">
      <div class="verdict-icon">${isSig?'🎯':'🔵'}</div>
      <div class="verdict-text">
        <h3 class="${isSig?'color-rose':'color-green'}">${isSig?'Terdapat Perbedaan Signifikan!':'Tidak Terdapat Perbedaan Signifikan'}</h3>
        <p>Menggunakan <strong>${bothNorm?'Independent Samples T-Test':'Wilcoxon Rank-Sum Test (Mann-Whitney U)'}</strong> dengan α=${globalAlpha}.
        Statistik uji: ${stat}. p-value = ${res.p.toFixed(6)}.
        ${isSig
          ? `Karena p < α, H₀ ditolak — ada perbedaan bermakna secara statistik antara <em>${globalLabel1}</em> dan <em>${globalLabel2}</em>.`
          : `Karena p ≥ α, gagal tolak H₀ — tidak cukup bukti untuk menyatakan perbedaan bermakna.`}</p>
      </div>
    </div>

    <div class="conclusion-grid">
      <div class="conclusion-stat"><div class="cs-label">Normalitas</div><div class="cs-value ${bothNorm?'color-green':'color-rose'}">${bothNorm?'Normal':'Tdk Normal'}</div><div class="cs-sub">Shapiro-Wilk</div></div>
      <div class="conclusion-stat"><div class="cs-label">Metode Uji</div><div class="cs-value color-blue">${bothNorm?'T-Test':'Wilcoxon'}</div><div class="cs-sub">${bothNorm?'Parametrik':'Non-Parametrik'}</div></div>
      <div class="conclusion-stat"><div class="cs-label">Statistik Uji</div><div class="cs-value color-amber">${type==='ttest'?res.t.toFixed(4):res.z.toFixed(4)}</div><div class="cs-sub">${type==='ttest'?'df='+res.df:'Z-score'}</div></div>
      <div class="conclusion-stat"><div class="cs-label">p-value</div><div class="cs-value ${isSig?'color-rose':'color-green'}">${res.p.toFixed(4)}</div><div class="cs-sub">α = ${globalAlpha}</div></div>
      <div class="conclusion-stat"><div class="cs-label">Mean A</div><div class="cs-value color-blue">${m1.toFixed(4)}</div><div class="cs-sub">n = ${globalData1.length}</div></div>
      <div class="conclusion-stat"><div class="cs-label">Mean B</div><div class="cs-value color-purple">${m2.toFixed(4)}</div><div class="cs-sub">n = ${globalData2.length}</div></div>
      <div class="conclusion-stat"><div class="cs-label">Effect Size</div><div class="cs-value color-cyan" style="font-size:1rem">${type==='ttest'?res.d_cohen.toFixed(3):res.r_effect.toFixed(3)}</div><div class="cs-sub">${type==='ttest'?interpretCohenD(res.d_cohen).label:interpretR(res.r_effect).label}</div></div>
      <div class="conclusion-stat"><div class="cs-label">Keputusan</div><div class="cs-value ${isSig?'color-rose':'color-green'}" style="font-size:1.1rem">${isSig?'Tolak H₀':'Terima H₀'}</div><div class="cs-sub">${isSig?'Signifikan':'Tidak Signifikan'}</div></div>
    </div>

    <div class="interpretation-box">
      <h4>📝 Interpretasi Lengkap</h4>
      <div class="interp-item">
        <div class="interp-dot" style="background:var(--blue)"></div>
        <div class="interp-text">
          <strong>Uji Normalitas (Shapiro-Wilk):</strong><br>
          ${globalLabel1}: W=${globalNorm1.W?.toFixed(4)}, p=${globalNorm1.p?.toFixed(4)} → <strong>${isNorm1?'Normal ✅':'Tidak Normal ⚠️'}</strong><br>
          ${globalLabel2}: W=${globalNorm2.W?.toFixed(4)}, p=${globalNorm2.p?.toFixed(4)} → <strong>${isNorm2?'Normal ✅':'Tidak Normal ⚠️'}</strong>
        </div>
      </div>
      <div class="interp-item">
        <div class="interp-dot" style="background:var(--purple)"></div>
        <div class="interp-text">
          <strong>Pemilihan Metode Uji:</strong> ${bothNorm
            ?'Karena kedua kelompok berdistribusi normal, digunakan Independent Samples T-Test (uji parametrik yang lebih powerful).'
            :'Karena setidaknya satu kelompok tidak berdistribusi normal, digunakan Wilcoxon Rank-Sum Test / Mann-Whitney U (uji non-parametrik robust).'}
        </div>
      </div>
      <div class="interp-item">
        <div class="interp-dot" style="background:var(--amber)"></div>
        <div class="interp-text">
          <strong>Hasil Uji ${bothNorm?'T-Test':'Wilcoxon'}:</strong> ${stat}, p = ${res.p.toFixed(6)}.
          ${isSig?'Secara statistik, terdapat perbedaan yang bermakna.':'Secara statistik, tidak terdapat perbedaan yang bermakna.'}
          <br>Effect size: ${effSize}
        </div>
      </div>
      <div class="interp-item">
        <div class="interp-dot" style="background:${isSig?'var(--rose)':'var(--green)'}"></div>
        <div class="interp-text">
          <strong>Kesimpulan Akhir:</strong>
          ${isSig
            ?`Dengan tingkat kepercayaan ${(1-globalAlpha)*100}%, terdapat perbedaan yang signifikan secara statistik antara <em>${globalLabel1}</em> (mean=${m1.toFixed(3)}) dan <em>${globalLabel2}</em> (mean=${m2.toFixed(3)}). Perbedaan sebesar Δ=${(m2-m1).toFixed(3)} ini bukan karena faktor kebetulan semata.`
            :`Dengan tingkat kepercayaan ${(1-globalAlpha)*100}%, tidak ditemukan perbedaan yang signifikan secara statistik antara <em>${globalLabel1}</em> (mean=${m1.toFixed(3)}) dan <em>${globalLabel2}</em> (mean=${m2.toFixed(3)}). Data tidak memberikan bukti cukup untuk menolak hipotesis nol.`}
        </div>
      </div>
    </div>`;

  setDot('ps-conc','done');
}

// ── Reset ──────────────────────────────────────────────────
function resetAll() {
  ['desc-section','normality-section','test-section','effect-section','conclusion-section'].forEach(id=>{ document.getElementById(id).style.display='none'; });
  document.getElementById('progress-tracker').style.display='none';
  ['norm-result-table','norm-decision','test-result-table'].forEach(id=>{ const el=document.getElementById(id); if(el)el.style.display='none'; });
  ['norm-steps-content-a','norm-steps-content-b','test-steps-content'].forEach(id=>{ const el=document.getElementById(id); if(el)el.innerHTML=''; });
  const tg=document.getElementById('test-charts-grid'); if(tg)tg.innerHTML='';
  const ec=document.getElementById('effect-content'); if(ec)ec.innerHTML='';
  const cc=document.getElementById('conclusion-content'); if(cc)cc.innerHTML='';
  ['pl-1','pl-2','pl-3'].forEach(id=>document.getElementById(id).classList.remove('done'));
  ['ps-norm','ps-viz','ps-test','ps-conc'].forEach(id=>{ const d=document.querySelector(`#${id} .ps-dot`); if(d){d.classList.remove('active','done');} });
  globalNorm1=null; globalNorm2=null;
  window.scrollTo({top:0,behavior:'smooth'});
}
