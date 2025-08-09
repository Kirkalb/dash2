
// ===== Utilities =====
const monthOrder = ["Jan","Feb","Mar","Apr","May","Jun","Jul","Aug","Sept","Oct","Nov","Dec"];
function toMonthKey(m){
  if(!m) return "";
  const s = String(m).trim();
  // Normalize typical values (e.g., 'April' -> 'Apr', 'Sept' vs 'Sep')
  const map = {
    "January":"Jan","Jan":"Jan","1":"Jan","01":"Jan",
    "February":"Feb","Feb":"Feb","2":"Feb","02":"Feb",
    "March":"Mar","Mar":"Mar","3":"Mar","03":"Mar",
    "April":"Apr","Apr":"Apr","4":"Apr","04":"Apr",
    "May":"May","5":"May","05":"May",
    "June":"Jun","Jun":"Jun","6":"Jun","06":"Jun",
    "July":"Jul","Jul":"Jul","7":"Jul","07":"Jul",
    "August":"Aug","Aug":"Aug","8":"Aug","08":"Aug",
    "September":"Sept","Sep":"Sept","Sept":"Sept","9":"Sept","09":"Sept",
    "October":"Oct","Oct":"Oct","10":"Oct",
    "November":"Nov","Nov":"Nov","11":"Nov",
    "December":"Dec","Dec":"Dec","12":"Dec"
  };
  return map[s] || s;
}
function num(x){
  if(x===null||x===undefined||x==="") return 0;
  const n = Number(String(x).replace(/[, ]/g,''));
  return Number.isFinite(n) ? n : 0;
}
function groupBy(arr, keyFn){
  return arr.reduce((acc, it)=>{
    const k = keyFn(it);
    acc[k] = acc[k] || [];
    acc[k].push(it);
    return acc;
  },{});
}
function sum(arr, sel){return arr.reduce((s,it)=>s+num(sel?sel(it):it),0)}

// ===== Data Loading =====
async function loadWorkbook(){
  const resp = await fetch('data/dataset.xlsx');
  if(!resp.ok){
    throw new Error('Failed to load data/dataset.xlsx');
  }
  const buf = await resp.arrayBuffer();
  const wb = XLSX.read(buf, {type:'array'});
  // Try to find a sheet named like 'Data sheet' else fallback to first
  const sheetName = wb.SheetNames.find(n=>/data/i.test(n)) || wb.SheetNames[0];
  const sheet = wb.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(sheet, {defval:null});
  return rows;
}

// ===== State & Filters =====
const state = {
  raw: [],
  filtered: [],
  charts: {}
};

function applyFilters(){
  const m = document.getElementById('filter-month').value;
  const f = document.getElementById('filter-fellow').value;
  state.filtered = state.raw.filter(r=>{
    const month = toMonthKey(r["Month"]||r["Month(s)"]||r["Months"]);
    const fellow = (r["Fellows"] || r["Fellow"] || "").trim();
    return (m? month===m : true) && (f? fellow===f : true);
  });
  if(state.filtered.length===0){
    // fallback to all to avoid empty charts
    state.filtered = [...state.raw];
  }
}

// ===== KPIs =====
function renderKPIs(){
  const rows = state.filtered;
  const users = sum(rows, r=>r["Users"]);
  const aUsers = sum(rows, r=>r["Active Users"]||r["Active Us…"]||r["Active Users "]);
  const learners = sum(rows, r=>r["Learners"]);
  const aLearners = sum(rows, r=>r["Active Learners"]||r["Active Lea…"]);
  const outcomes = sum(rows, r=>r["Learner (Outcomes Achieved)"]||r["Learner (…"]);
  const institutions = sum(rows, r=>r["Learning Institution"]||r["Learning Institutions"]);
  const educators = sum(rows, r=>r["Number of Educators Train"]||r["Educators Trained"]);
  const partnerships = sum(rows, r=>r["Number of Partnerships"]||r["Partnerships"]);
  document.getElementById('kpi-users').textContent = users.toLocaleString();
  document.getElementById('kpi-active-users').textContent = aUsers.toLocaleString();
  document.getElementById('kpi-learners').textContent = learners.toLocaleString();
  document.getElementById('kpi-active-learners').textContent = aLearners.toLocaleString();
  document.getElementById('kpi-outcomes').textContent = outcomes.toLocaleString();
  document.getElementById('kpi-institutions').textContent = institutions.toLocaleString();
  document.getElementById('kpi-educators').textContent = educators.toLocaleString();
  document.getElementById('kpi-partnerships').textContent = partnerships.toLocaleString();
}

// ===== Chart helpers =====
function ensureChart(id, cfg){
  const prev = state.charts[id];
  if(prev){ prev.destroy(); }
  const ctx = document.getElementById(id);
  if(!ctx) return;
  state.charts[id] = new Chart(ctx, cfg);
}
function monthBuckets(rows){
  const withMonth = rows.map(r=>({...r, _m: toMonthKey(r["Month"]||r["Month(s)"]||r["Months"])}));
  const groups = groupBy(withMonth, r=>r._m);
  const months = Object.keys(groups).sort((a,b)=>monthOrder.indexOf(a)-monthOrder.indexOf(b));
  return {months, groups};
}

// ===== Charts =====
function renderUsersLearners(){
  const rows = state.filtered;
  const {months, groups} = monthBuckets(rows);
  const users = months.map(m=>sum(groups[m], r=>r["Users"]));
  const aUsers = months.map(m=>sum(groups[m], r=>r["Active Users"]||r["Active Us…"]));
  const learners = months.map(m=>sum(groups[m], r=>r["Learners"]));
  const aLearners = months.map(m=>sum(groups[m], r=>r["Active Learners"]||r["Active Lea…"]));
  ensureChart("chart-users-learners", {
    type: "line",
    data: { labels: months, datasets: [
      { label: "Users", data: users },
      { label: "Active Users", data: aUsers },
      { label: "Learners", data: learners },
      { label: "Active Learners", data: aLearners },
    ]},
    options: { responsive: true, interaction:{mode:'index', intersect:false}, plugins:{legend:{position:'bottom'} } }
  });
}

function renderSplitPercent(id, labelA, labelB, selA, selB){
  const rows = state.filtered;
  const {months, groups} = monthBuckets(rows);
  const a = months.map(m=>sum(groups[m], r=>num(selA(r))));
  const b = months.map(m=>sum(groups[m], r=>num(selB(r))));
  const total = months.map((_,i)=>a[i]+b[i] || 1);
  const aPct = a.map((v,i)=> (v/total[i])*100 );
  const bPct = b.map((v,i)=> (v/total[i])*100 );
  ensureChart(id, {
    type: "bar",
    data: {
      labels: months,
      datasets: [
        {label: labelA, data: aPct, stack: "s"},
        {label: labelB, data: bPct, stack: "s"},
      ]
    },
    options: {
      responsive: true,
      plugins:{legend:{position:"bottom"}},
      scales: { y: { min:0, max:100, ticks:{ callback:(v)=>v+"%" } } }
    }
  });
}

// For now, use generic columns if present. Customize column names as your sheet evolves.
function renderDemographics(){
  renderSplitPercent("chart-rural-urban-users", "Users in Rural Areas", "Users in Urban Areas",
    r=>r["Users in Rural Areas"]||r["Users (Rural)"],
    r=>r["Users in Urban Areas"]||r["Users (Urban)"]
  );
  renderSplitPercent("chart-rural-urban-active-users", "Active Users in Rural Areas", "Active Users in Urban Areas",
    r=>r["Active Users in Rural Areas"]||r["Active Users (Rural)"],
    r=>r["Active Users in Urban Areas"]||r["Active Users (Urban)"]
  );
  renderSplitPercent("chart-rural-urban-learners", "Learners in Rural Areas", "Learners in Urban Areas",
    r=>r["Learners in Rural Areas"]||r["Learners (Rural)"],
    r=>r["Learners in Urban Areas"]||r["Learners (Urban)"]
  );
  renderSplitPercent("chart-rural-urban-active-learners", "Active Learners in Rural Areas", "Active Learners in Urban Areas",
    r=>r["Active Learners in Rural Areas"]||r["Active Learners (Rural)"],
    r=>r["Active Learners in Urban Areas"]||r["Active Learners (Urban)"]
  );

  // Mirror on "Demographics" tab
  renderSplitPercent("chart-demog-users", "Users (Rural)", "Users (Urban)",
    r=>r["Users in Rural Areas"]||r["Users (Rural)"],
    r=>r["Users in Urban Areas"]||r["Users (Urban)"]
  );
  renderSplitPercent("chart-demog-learners", "Learners (Rural)", "Learners (Urban)",
    r=>r["Learners in Rural Areas"]||r["Learners (Rural)"],
    r=>r["Learners in Urban Areas"]||r["Learners (Urban)"]
  );
}

function renderGender(){
  renderSplitPercent("chart-gender-users","Male Users","Female Users",
    r=>r["Male Users"]||r["Users (Male)"],
    r=>r["Female Users"]||r["Users (Female)"]
  );
  renderSplitPercent("chart-gender-active-users","Male (Active Users)","Female (Active Users)",
    r=>r["Male (Active Users)"]||r["Active Users (Male)"],
    r=>r["Female (Active Users)"]||r["Active Users (Female)"]
  );
  renderSplitPercent("chart-gender-learners","Male Learners","Female Learners",
    r=>r["Male Learners"]||r["Learners (Male)"],
    r=>r["Female Learners"]||r["Learners (Female)"]
  );
  renderSplitPercent("chart-gender-active-learners","Male (Active Learners)","Female (Active Learners)",
    r=>r["Male (Active Learners)"]||r["Active Learners (Male)"],
    r=>r["Female (Active Learners)"]||r["Active Learners (Female)"]
  );
}

function renderRefugees(){
  renderSplitPercent("chart-refugee-users","Non-Displaced Refugee Users","Displaced Refugee Users",
    r=>r["Non-Displaced Refugee Users"]||r["Users (Non-Displaced)"],
    r=>r["Displaced Refugee Users"]||r["Users (Displaced)"]
  );
  renderSplitPercent("chart-refugee-active-users","Non-Displaced Refugees (Active Users)","Displaced Refugees (Active Users)",
    r=>r["Non-Displaced Refugees (Active Users)"]||r["Active Users (Non-Displaced)"],
    r=>r["Displaced Refugees (Active Users)"]||r["Active Users (Displaced)"]
  );
  renderSplitPercent("chart-refugee-learners","Learners (Not Displaced Refugee)","Learners (Displaced Refugee)",
    r=>r["Learners (Not Displaced Refugee)"]||r["Learners (Non-Displaced)"],
    r=>r["Learners (Displaced Refugee)"]||r["Learners (Displaced)"]
  );
  renderSplitPercent("chart-refugee-active-learners","Non-Displaced Refugees (Active Learners)","Displaced Refugees (Active Learners)",
    r=>r["Non-Displaced Refugees (Active Learners)"]||r["Active Learners (Non-Displaced)"],
    r=>r["Displaced Refugees (Active Learners)"]||r["Active Learners (Displaced)"]
  );
}

function renderPWDs(){
  renderSplitPercent("chart-pwd-users","Users who are not PWD","Users who are PWD",
    r=>r["Users who are not PWD"]||r["Users (Not PWD)"],
    r=>r["Users who are PWD"]||r["Users (PWD)"]
  );
  renderSplitPercent("chart-pwd-active-users","Active Users (Not PWDs)","PWD (Active Users)",
    r=>r["Active Users (Not PWDs)"]||r["Active Users (Not PWD)"],
    r=>r["PWD (Active Users)"]||r["Active Users (PWD)"]
  );
  renderSplitPercent("chart-pwd-learners","Learners (Not PWDs)","Learners (PWDs)",
    r=>r["Learners (Not PWDs)"]||r["Learners (Not PWD)"],
    r=>r["Learners (PWDs)"]||r["Learners (PWD)"]
  );
  renderSplitPercent("chart-pwd-active-learners","Active Learners (Not PWDs)","PWD (Active Learners)",
    r=>r["Active Learners (Not PWDs)"]||r["Active Learners (Not PWD)"],
    r=>r["PWD (Active Learners)"]||r["Active Learners (PWD)"]
  );
}

function renderRevenue(){
  const rows = state.filtered;
  const {months, groups} = monthBuckets(rows);
  const revenueGHS = months.map(m=>sum(groups[m], r=>r["Monthly Revenue (GHS)"]||r["Monthly R… (GHS)"]||r["Monthly R…"]));
  const investment = months.map(m=>sum(groups[m], r=>r["Investment Raised ($)"]||r["Investme…"]));
  const partnerships = months.map(m=>sum(groups[m], r=>r["Number of Partnerships"]||r["Partnerships"]));
  ensureChart("chart-revenue-ghs", {
    type: "bar",
    data: { labels: months, datasets:[ {label:"Monthly Revenue (GHS)", data: revenueGHS} ] },
    options: { responsive:true, plugins:{legend:{position:"bottom"}} }
  });
  ensureChart("chart-investment", {
    type: "bar",
    data: { labels: months, datasets:[ {label:"Investment Raised ($)", data: investment} ] },
    options: { responsive:true, plugins:{legend:{position:"bottom"}} }
  });
  ensureChart("chart-partnerships", {
    type: "bar",
    data: { labels: months, datasets:[ {label:"Partnerships", data: partnerships} ] },
    options: { responsive:true, plugins:{legend:{position:"bottom"}} }
  });
}

function renderEmployee(){
  const rows = state.filtered;
  const {months, groups} = monthBuckets(rows);
  const newEmp = months.map(m=>sum(groups[m], r=>r["New Employees Hired"]||r["New Empl… Hired"]||r["New Employees"]));
  const newWomen = months.map(m=>sum(groups[m], r=>r["New Women Employees Hired"]||r["New Women E… Hired"]||r["New Women Employees"]));
  ensureChart("chart-employees", {
    type:"bar",
    data:{labels:months, datasets:[{label:"New Employees Hired", data:newEmp}]},
    options:{responsive:true, plugins:{legend:{position:"bottom"}}}
  });
  ensureChart("chart-employees-women", {
    type:"bar",
    data:{labels:months, datasets:[{label:"New Women Employees Hired", data:newWomen}]},
    options:{responsive:true, plugins:{legend:{position:"bottom"}}}
  });
}

// ===== Tabs =====
function initTabs(){
  const tabs = document.querySelectorAll('.tab');
  tabs.forEach(btn=>{
    btn.addEventListener('click', ()=>{
      if(btn.classList.contains('ghost')) return;
      document.querySelectorAll('.tab').forEach(b=>b.classList.remove('active'));
      document.querySelectorAll('.tab-panel').forEach(p=>p.classList.remove('active'));
      const id = btn.dataset.tab;
      btn.classList.add('active');
      document.getElementById('tab-'+id).classList.add('active');
      // Re-render charts on tab change to ensure canvas sizes are correct
      renderAll();
    });
  });
}

// ===== Filters UI =====
function initFilters(){
  const monthSel = document.getElementById('filter-month');
  const fellowSel = document.getElementById('filter-fellow');

  const monthSet = new Set(state.raw.map(r=>toMonthKey(r["Month"]||r["Month(s)"]||r["Months"])).filter(Boolean));
  const fellowSet = new Set(state.raw.map(r=>(r["Fellows"]||r["Fellow"]||"").trim()).filter(Boolean));

  [...monthSet].sort((a,b)=>monthOrder.indexOf(a)-monthOrder.indexOf(b)).forEach(m=>{
    const o=document.createElement('option'); o.value=m; o.textContent=m; monthSel.appendChild(o);
  });
  [...fellowSet].sort().forEach(f=>{
    const o=document.createElement('option'); o.value=f; o.textContent=f; fellowSel.appendChild(o);
  });

  monthSel.addEventListener('change', ()=>{ applyFilters(); renderAll(); });
  fellowSel.addEventListener('change', ()=>{ applyFilters(); renderAll(); });
}

// ===== Render All =====
function renderAll(){
  renderKPIs();
  renderUsersLearners();
  renderDemographics();
  renderGender();
  renderRefugees();
  renderPWDs();
  renderRevenue();
  renderEmployee();
}

// ===== Boot =====
(async function(){
  try{
    state.raw = await loadWorkbook();
    initTabs();
    initFilters();
    applyFilters();
    renderAll();
  }catch(e){
    console.error(e);
    alert("Failed to load data: " + e.message + "\\nEnsure data/dataset.xlsx exists and is accessible on GitHub Pages.");
  }
})();
