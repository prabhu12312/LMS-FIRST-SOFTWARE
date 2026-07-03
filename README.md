<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>LOAN MANAGEMENT SYSTEM — Loan Management System</title>
<link href="https://fonts.googleapis.com/css2?family=DM+Serif+Display&family=IBM+Plex+Sans:wght@300;400;500;600&family=IBM+Plex+Mono:wght@400;500&display=swap" rel="stylesheet">
<script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
<style>
*,*::before,*::after{box-sizing:border-box;margin:0;padding:0}
:root{
  --bg:#080D1C;--sidebar:#050915;--card:#0D1526;--card2:#111B30;
  --border:rgba(255,255,255,.07);--border2:rgba(255,255,255,.12);
  --green:#00C896;--green2:#00A87E;--green-glow:rgba(0,200,150,.15);
  --gold:#F59E0B;--gold2:#D97706;
  --red:#EF4444;--blue:#3B82F6;--purple:#8B5CF6;
  --text:#E2E8F0;--muted:#64748B;--muted2:#94A3B8;
  --font:'IBM Plex Sans',sans-serif;--mono:'IBM Plex Mono',monospace;
  --serif:'DM Serif Display',serif;
}
html{scroll-behavior:smooth;height:100%}
body{font-family:var(--font);background:var(--bg);color:var(--text);min-height:100vh;height:100%;display:flex;overflow-x:hidden;overflow-y:auto}

/* ── SIDEBAR ── */
.sidebar{
  width:240px;min-width:240px;background:var(--sidebar);
  border-right:1px solid var(--border);
  display:flex;flex-direction:column;height:100vh;position:sticky;top:0;
}
.sidebar-logo{
  padding:1.5rem 1.25rem 1rem;
  border-bottom:1px solid var(--border);
}
.logo-mark{
  font-family:var(--serif);font-size:1.5rem;color:var(--green);
  display:flex;align-items:center;gap:.5rem;
}
.logo-mark span{color:var(--text);font-size:.75rem;font-family:var(--font);font-weight:300;display:block;margin-top:1px;color:var(--muted2)}
.sidebar-section{padding:.75rem 0;border-bottom:1px solid var(--border)}
.sidebar-label{font-size:.65rem;letter-spacing:.15em;color:var(--muted);padding:.5rem 1.25rem .25rem;text-transform:uppercase}
.nav-item{
  display:flex;align-items:center;gap:.75rem;
  padding:.6rem 1.25rem;cursor:pointer;
  font-size:.85rem;color:var(--muted2);
  transition:all .15s;border-left:2px solid transparent;
  position:relative;
}
.nav-item:hover{background:rgba(255,255,255,.03);color:var(--text)}
.nav-item.active{color:var(--green);border-left-color:var(--green);background:var(--green-glow)}
.nav-icon{font-size:1rem;width:20px;text-align:center}
.nav-badge{
  margin-left:auto;background:var(--red);color:#fff;
  font-size:.65rem;padding:.1rem .4rem;border-radius:99px;font-weight:600
}
.sidebar-footer{
  margin-top:auto;padding:1rem 1.25rem;border-top:1px solid var(--border);
  display:flex;align-items:center;gap:.75rem
}
.avatar{
  width:34px;height:34px;border-radius:50%;
  background:linear-gradient(135deg,var(--green),var(--blue));
  display:flex;align-items:center;justify-content:center;
  font-weight:600;font-size:.8rem;color:#fff;flex-shrink:0
}
.user-info{flex:1;min-width:0}
.user-name{font-size:.82rem;font-weight:500;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.user-role{font-size:.72rem;color:var(--muted)}

/* ── MAIN ── */
.main{flex:1;overflow-y:auto;display:flex;flex-direction:column;min-width:0;min-height:0}
.page-content{padding:1.75rem 2rem;flex:1;min-height:0}
.topbar{
  display:flex;align-items:center;justify-content:space-between;
  padding:1rem 2rem;border-bottom:1px solid var(--border);
  background: rgba(8,13,28,.8);
  -webkit-backdrop-filter: blur(10px);
  backdrop-filter: blur(10px);
  position:sticky;top:0;z-index:50;
}
.page-title{font-family:var(--serif);font-size:1.4rem;color:var(--text)}
.topbar-right{display:flex;align-items:center;gap:1rem}
.search-box{
  display:flex;align-items:center;gap:.5rem;
  background:var(--card);border:1px solid var(--border);
  border-radius:8px;padding:.45rem .8rem;
  font-size:.82rem;color:var(--muted2)
}
.search-box input{background:none;border:none;outline:none;color:var(--text);font-family:var(--font);font-size:.82rem;width:160px}
.search-box input::placeholder{color:var(--muted)}
.icon-btn{
  width:36px;height:36px;border-radius:8px;border:1px solid var(--border);
  background:var(--card);display:flex;align-items:center;justify-content:center;
  cursor:pointer;font-size:1rem;transition:border-color .15s
}
.icon-btn:hover{border-color:var(--border2)}
.page-content{padding:1.75rem 2rem;flex:1}

/* ── CARDS ── */
.kpi-grid{display:grid;grid-template-columns:repeat(4,1fr);gap:1rem;margin-bottom:1.75rem}
.kpi-card{
  background:var(--card);border:1px solid var(--border);border-radius:12px;
  padding:1.25rem 1.4rem;position:relative;overflow:hidden;
  transition:border-color .2s,transform .15s
}
.kpi-card:hover{border-color:var(--border2);transform:translateY(-2px)}
.kpi-card::after{
  content:'';position:absolute;top:0;right:0;
  width:80px;height:80px;border-radius:50%;
  background:radial-gradient(circle,var(--accent-glow,rgba(0,200,150,.08)),transparent 70%);
}
.kpi-label{font-size:.72rem;color:var(--muted2);letter-spacing:.05em;text-transform:uppercase;margin-bottom:.5rem}
.kpi-value{font-family:var(--serif);font-size:1.9rem;color:var(--text);margin-bottom:.4rem}
.kpi-change{font-size:.75rem;display:flex;align-items:center;gap:.3rem}
.kpi-change.up{color:var(--green)}
.kpi-change.down{color:var(--red)}
.kpi-icon{
  position:absolute;top:1.1rem;right:1.1rem;
  width:36px;height:36px;border-radius:8px;
  display:flex;align-items:center;justify-content:center;font-size:1rem
}

/* ── GRID LAYOUTS ── */
.grid-2{display:grid;grid-template-columns:1fr 1fr;gap:1rem;margin-bottom:1.75rem}
.grid-3{display:grid;grid-template-columns:2fr 1fr;gap:1rem;margin-bottom:1.75rem}
.card{background:var(--card);border:1px solid var(--border);border-radius:12px;padding:1.4rem}
.card-title{
  font-size:.8rem;font-weight:600;letter-spacing:.08em;
  text-transform:uppercase;color:var(--muted2);margin-bottom:1.2rem;
  display:flex;align-items:center;justify-content:space-between
}
.card-title a{font-size:.75rem;color:var(--green);text-decoration:none;letter-spacing:0;text-transform:none;font-weight:400}

/* ── MINI BAR CHART ── */
.bar-chart{display:flex;align-items:flex-end;gap:6px;height:80px;margin-bottom:.5rem}
.bar-wrap{flex:1;display:flex;flex-direction:column;align-items:center;gap:4px}
.bar{
  width:100%;border-radius:4px 4px 0 0;
  background:linear-gradient(180deg,var(--green),var(--green2));
  transition:height .6s cubic-bezier(.34,1.56,.64,1);min-height:4px
}
.bar.gold{background:linear-gradient(180deg,var(--gold),var(--gold2))}
.bar-label{font-size:.62rem;color:var(--muted);font-family:var(--mono)}

/* ── DONUT ── */
.donut-wrap{display:flex;align-items:center;gap:1.5rem}
.donut-svg{flex-shrink:0}
.donut-legend{display:flex;flex-direction:column;gap:.6rem}
.legend-item{display:flex;align-items:center;gap:.5rem;font-size:.8rem}
.legend-dot{width:8px;height:8px;border-radius:50%;flex-shrink:0}

/* ── TABLES ── */
.table-wrap{overflow-x:auto}
table{width:100%;border-collapse:collapse;font-size:.83rem}
thead th{
  padding:.65rem 1rem;text-align:left;
  font-size:.7rem;letter-spacing:.08em;text-transform:uppercase;
  color:var(--muted);border-bottom:1px solid var(--border);
  white-space:nowrap
}
tbody tr{border-bottom:1px solid rgba(255,255,255,.04);transition:background .1s}
tbody tr:hover{background:rgba(255,255,255,.02)}
tbody td{padding:.75rem 1rem;color:var(--muted2);vertical-align:middle}
tbody td:first-child{color:var(--text);font-weight:500}

/* ── BADGES ── */
.badge{
  display:inline-flex;align-items:center;gap:.3rem;
  font-size:.7rem;padding:.22rem .6rem;border-radius:99px;
  font-weight:500;white-space:nowrap
}
.badge-green{background:rgba(0,200,150,.12);color:var(--green);border:1px solid rgba(0,200,150,.2)}
.badge-gold{background:rgba(245,158,11,.12);color:var(--gold);border:1px solid rgba(245,158,11,.2)}
.badge-red{background:rgba(239,68,68,.12);color:var(--red);border:1px solid rgba(239,68,68,.2)}
.badge-blue{background:rgba(59,130,246,.12);color:var(--blue);border:1px solid rgba(59,130,246,.2)}
.badge-purple{background:rgba(139,92,246,.12);color:var(--purple);border:1px solid rgba(139,92,246,.2)}

/* ── BUTTONS ── */
.btn{
  display:inline-flex;align-items:center;gap:.4rem;
  padding:.5rem 1.1rem;border-radius:8px;font-family:var(--font);
  font-size:.8rem;font-weight:500;cursor:pointer;
  transition:all .15s;border:none;text-decoration:none
}
.section-header{display:flex;justify-content:space-between;align-items:flex-start;gap:1rem;margin-bottom:1.25rem}
.section-header .page-title{margin-bottom:.25rem}
.section-subtitle{font-size:.85rem;color:var(--muted2)}
.admin-tabs{margin-bottom:1.25rem}
.admin-toolbar{display:flex;justify-content:space-between;align-items:center;margin-bottom:1.25rem}

.btn-green{background:var(--green);color:#fff}
.btn-green:hover{background:var(--green2);box-shadow:0 4px 20px rgba(0,200,150,.3)}
.btn-outline{background:transparent;color:var(--muted2);border:1px solid var(--border2)}
.btn-outline:hover{color:var(--text);border-color:rgba(255,255,255,.25)}
.btn-sm{padding:.3rem .7rem;font-size:.75rem}

.quick-actions{display:flex;flex-wrap:wrap;gap:.75rem;margin-bottom:1.5rem}
.quick-actions .btn{min-width:150px}

body.fast-mode *{transition-duration:.08s !important;animation-duration:.1s !important}
body.fast-mode .bar{transition:none}
body.fast-mode .page.active{animation:none}

/* ── PROGRESS BAR ── */
.progress-bar{height:6px;background:rgba(255,255,255,.06);border-radius:99px;overflow:hidden;margin:.3rem 0}
.progress-fill{height:100%;border-radius:99px;transition:width 1s ease}

/* ── FORM ── */
.form-grid{display:grid;grid-template-columns:1fr 1fr;gap:1rem}
.form-group{display:flex;flex-direction:column;gap:.4rem}
.form-group.full{grid-column:1/-1}
label{font-size:.75rem;color:var(--muted2);letter-spacing:.04em}
input,select,textarea{
  background:var(--card2);border:1px solid var(--border);
  border-radius:8px;padding:.6rem .9rem;
  color:var(--text);font-family:var(--font);font-size:.85rem;
  outline:none;transition:border-color .15s;width:100%
}
input:focus,select:focus,textarea:focus{border-color:var(--green)}
select option{background:var(--card2)}
textarea{resize:vertical;min-height:80px}

/* ── TIMELINE ── */
.timeline{display:flex;flex-direction:column;gap:0}
.tl-item{display:flex;gap:1rem;padding:.8rem 0;position:relative}
.tl-item:not(:last-child)::before{
  content:'';position:absolute;left:10px;top:36px;bottom:0;
  width:1px;background:var(--border)
}
.tl-dot{
  width:22px;height:22px;border-radius:50%;flex-shrink:0;
  display:flex;align-items:center;justify-content:center;font-size:.65rem
}
.tl-content{flex:1;min-width:0}
.tl-title{font-size:.83rem;color:var(--text);font-weight:500}
.tl-meta{font-size:.72rem;color:var(--muted);margin-top:.1rem}

/* ── PRODUCT CARDS ── */
.product-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:1rem}
.product-card{
  background:var(--card);border:1px solid var(--border);border-radius:12px;
  padding:1.4rem;transition:all .2s;position:relative;overflow:hidden
}
.product-card:hover{border-color:var(--border2);transform:translateY(-3px)}
.product-card::before{
  content:'';position:absolute;top:0;left:0;right:0;height:2px;
  background:var(--accent,var(--green))
}
.product-name{font-family:var(--serif);font-size:1.1rem;margin-bottom:.4rem}
.product-rate{font-size:1.6rem;font-family:var(--mono);color:var(--green);margin:.5rem 0}
.product-rate span{font-size:.8rem;color:var(--muted);font-family:var(--font)}
.product-details{display:flex;flex-direction:column;gap:.4rem;margin:.8rem 0}
.product-detail{display:flex;justify-content:space-between;font-size:.8rem}
.product-detail .pk{color:var(--muted)}
.product-detail .pv{color:var(--text);font-weight:500}

/* ── CUSTOMER TABLE AVATAR ── */
.cust-avatar{
  width:30px;height:30px;border-radius:50%;
  display:inline-flex;align-items:center;justify-content:center;
  font-size:.7rem;font-weight:600;color:#fff;flex-shrink:0;
  margin-right:.5rem;vertical-align:middle
}

/* ── TABS ── */
.tabs{display:flex;gap:.25rem;background:var(--card2);border-radius:10px;padding:.3rem;margin-bottom:1.5rem;width:fit-content}
.tab{
  padding:.4rem 1rem;border-radius:8px;font-size:.8rem;
  cursor:pointer;color:var(--muted2);transition:all .15s
}
.tab.active{background:var(--card);color:var(--text);box-shadow:0 1px 4px rgba(0,0,0,.3)}

/* ── FILTER ROW ── */
.filter-row{display:flex;align-items:center;gap:.75rem;margin-bottom:1.25rem;flex-wrap:wrap}
.filter-pill{
  padding:.3rem .8rem;border-radius:99px;font-size:.75rem;
  border:1px solid var(--border);color:var(--muted2);cursor:pointer;transition:all .15s
}
.filter-pill.active,.filter-pill:hover{border-color:var(--green);color:var(--green);background:var(--green-glow)}

/* ── SECTION PAGES ── */
.page{display:none}.page.active{display:block}

/* ── STAT ROW ── */
.stat-row{display:flex;gap:1.5rem;margin-bottom:1.5rem}
.stat-chip{
  background:var(--card);border:1px solid var(--border);
  border-radius:8px;padding:.8rem 1.2rem;flex:1;text-align:center
}
.stat-chip-val{font-family:var(--serif);font-size:1.4rem;color:var(--text)}
.stat-chip-label{font-size:.7rem;color:var(--muted);margin-top:.2rem}

/* ── SCROLLBAR ── */
::-webkit-scrollbar{width:4px;height:4px}
::-webkit-scrollbar-track{background:transparent}
::-webkit-scrollbar-thumb{background:rgba(255,255,255,.1);border-radius:99px}

/* ── ANIMATIONS ── */
@keyframes fadeIn{from{opacity:0;transform:translateY(10px)}to{opacity:1;transform:none}}
.page.active{animation:fadeIn .25s ease}
@keyframes countUp{from{opacity:0}to{opacity:1}}

/* ── MODAL ── */
.modal-overlay{
  display:none;
  position:fixed;
  inset:0;
  background: rgba(5,9,21,.8);
  -webkit-backdrop-filter: blur(4px);
  backdrop-filter: blur(4px);
  z-index:200;
  align-items:center;
  justify-content:center;
}
.modal-overlay.open{display:flex}
.modal{
  background:var(--card);border:1px solid var(--border2);border-radius:16px;
  padding:2rem;width:100%;max-width:560px;max-height:90vh;overflow-y:auto
}
.modal.login-modal{
  max-width:420px;
  padding:2rem 2.25rem;
  border:1px solid rgba(255,255,255,.12);
  box-shadow:0 30px 80px rgba(0,0,0,.28);
}
.login-header{
  display:flex;justify-content:space-between;align-items:center;margin-bottom:1.25rem;
  gap:1rem;padding-bottom:1rem;border-bottom:1px solid rgba(255,255,255,.08)
}
.login-brand{
  font-size:2.4rem;line-height:1;color:var(--green);
  margin-bottom:.35rem
}
.login-title{
  font-family:var(--serif);font-size:1.45rem;color:var(--text);
  margin-bottom:.2rem
}
.login-subtitle{
  font-size:.85rem;color:var(--muted2)
}
.login-badge{
  background:rgba(34,197,94,.12);color:var(--green);
  padding:.6rem 1rem;border-radius:999px;font-size:.75rem;font-weight:600;
}
.login-intro{
  font-size:.9rem;color:var(--muted2);line-height:1.6;margin-bottom:1.5rem;
  padding:.9rem 1rem;background:rgba(255,255,255,.03);border:1px solid rgba(255,255,255,.06);border-radius:12px;
}
.modal-title{font-family:var(--serif);font-size:1.3rem;margin-bottom:1.5rem;display:flex;justify-content:space-between;align-items:center}
.modal-close{cursor:pointer;color:var(--muted);font-size:1.2rem}

/* ── NOTIFICATION ── */
.notif{
  position:fixed;bottom:1.5rem;right:1.5rem;
  background:var(--card2);border:1px solid var(--green);border-radius:10px;
  padding:.9rem 1.2rem;font-size:.83rem;color:var(--green);
  display:none;gap:.5rem;align-items:center;z-index:300;
  box-shadow:0 8px 32px rgba(0,0,0,.4)
}
.notif.show{display:flex;animation:fadeIn .2s ease}

/* ── ADMIN ── */
.admin-tab { display: none; }
.admin-tab.active { display: block; }

/* Button variants */
.btn-red { background: var(--red); color: white; border: 1px solid var(--red); }
.btn-red:hover { background: #dc2626; border-color: #dc2626; }
.btn-blue { background: var(--blue); color: white; border: 1px solid var(--blue); }
.btn-blue:hover { background: #2563eb; border-color: #2563eb; }
</style>
</head>
<body>

<!-- SIDEBAR -->
<nav class="sidebar">
  <div class="sidebar-logo">
    <div class="logo-mark">
      ◈ SCALE FINANCE PRIVATE LIMITED CREATED BY PRABHU
      <span>· LMS</span>
    </div>
  </div>
  <div class="sidebar-section">
    <div class="sidebar-label">Main</div>
    <div class="nav-item active" onclick="navigate('dashboard',this)">
      <span class="nav-icon">◉</span> Dashboard
    </div>
    <div class="nav-item" onclick="navigate('applications',this)">
      <span class="nav-icon">◧</span> Loan Applications
      <span class="nav-badge">8</span>
    </div>
    <div class="nav-item" onclick="navigate('disbursements',this)">
      <span class="nav-icon">⇄</span> Disbursements
    </div>
    <div class="nav-item" onclick="navigate('repayments',this)">
      <span class="nav-icon">↺</span> Repayments
    </div>
  </div>
  <div class="sidebar-section">
    <div class="sidebar-label">Management</div>
    <div class="nav-item" onclick="navigate('customers',this)">
      <span class="nav-icon">◎</span> Customers
    </div>
    <div class="nav-item" onclick="navigate('products',this)">
      <span class="nav-icon">◈</span> Loan Products
    </div>
    <div class="nav-item" onclick="navigate('reports',this)">
      <span class="nav-icon">▦</span> Reports
    </div>
    <div class="nav-item" onclick="navigate('demand-collection',this)">
      <span class="nav-icon">📊</span> Demand vs Collection
    </div>
    <div class="nav-item" onclick="navigate('import',this)">
      <span class="nav-icon">⬆</span> Import Data
    </div>
  </div>
  <div class="sidebar-section">
    <div class="sidebar-label">Administration</div>
    <div class="nav-item" onclick="navigate('admin',this)">
      <span class="nav-icon">🔐</span> User Management
    </div>
  </div>
  <div class="sidebar-section">
    <div class="sidebar-label">System</div>
    <div class="nav-item" onclick="navigate('settings',this)">
      <span class="nav-icon">◌</span> Settings
    </div>
  </div>
  <div class="sidebar-footer">
    <div class="avatar">AD</div>
    <div class="user-info">
      <div class="user-name">Admin User</div>
      <div class="user-role">Super Admin</div>
    </div>
    <span style="color:var(--muted);cursor:pointer;font-size:.9rem">⏻</span>
  </div>
</nav>

<!-- MAIN -->
<div class="main" id="main-lms" style="display:none">
  <div class="topbar">
    <div class="page-title" id="page-title">Dashboard</div>
    <div class="topbar-right">
      <div class="search-box">
        <span>🔍</span>
        <input id="search-input" type="text" placeholder="Search loans, customers...">
      </div>
      <div class="icon-btn" title="Notifications">🔔</div>
      <div class="icon-btn" title="Help">❓</div>
      <button class="btn btn-outline btn-sm" onclick="logoutUser()">Logout</button>
      <button class="btn btn-green btn-sm" onclick="openModal('modal-loan')">+ New Loan</button>
    </div>
  </div>

  <div class="page-content">
    <div class="quick-actions">
      <button class="btn btn-green btn-sm" onclick="openModal('modal-loan')">+ New Loan</button>
      <button class="btn btn-outline btn-sm" onclick="openModal('modal-customer')">+ Add Customer</button>
      <button class="btn btn-outline btn-sm" onclick="document.getElementById('excel-file').click()">Import Customers</button>
      <button class="btn btn-blue btn-sm" onclick="generateSummaryReport()">Summary Report</button>
      <button class="btn btn-outline btn-sm" onclick="toggleFastMode()">Fast Mode</button>
      <button class="btn btn-blue btn-sm" onclick="quickApprovePending()">Approve Pending</button>
    </div>

    <!-- ════════════ DASHBOARD ════════════ -->
    <div class="page active" id="page-dashboard">

      <!-- KPI Row -->
      <div class="kpi-grid">
        <div class="kpi-card" style="--accent-glow:rgba(0,200,150,.1)">
          <div class="kpi-icon" style="background:rgba(0,200,150,.1);color:var(--green)">₹</div>
          <div class="kpi-label">Total Disbursed</div>
          <div class="kpi-value" id="kpi1">₹0</div>
          <div class="kpi-change up">▲ 14.3% vs last month</div>
        </div>
        <div class="kpi-card" style="--accent-glow:rgba(59,130,246,.08)">
          <div class="kpi-icon" style="background:rgba(59,130,246,.1);color:var(--blue)">◧</div>
          <div class="kpi-label">Active Loans</div>
          <div class="kpi-value" id="kpi2">0</div>
          <div class="kpi-change up">▲ 6.1% vs last month</div>
        </div>
        <div class="kpi-card" style="--accent-glow:rgba(245,158,11,.08)">
          <div class="kpi-icon" style="background:rgba(245,158,11,.1);color:var(--gold)">⏳</div>
          <div class="kpi-label">Pending Approval</div>
          <div class="kpi-value" id="kpi3">0</div>
          <div class="kpi-change down">▼ 2 since yesterday</div>
        </div>
        <div class="kpi-card" style="--accent-glow:rgba(239,68,68,.08)">
          <div class="kpi-icon" style="background:rgba(239,68,68,.1);color:var(--red)">⚠</div>
          <div class="kpi-label">Overdue Accounts</div>
          <div class="kpi-value" id="kpi4">0</div>
          <div class="kpi-change down">▼ 3.2% vs last month</div>
        </div>
      </div>

      <!-- Charts Row -->
      <div class="grid-3">
        <div class="card">
          <div class="card-title">Monthly Disbursements (₹ Cr) <a href="#">View All</a></div>
          <div class="bar-chart" id="bar-chart"></div>
          <div style="display:flex;justify-content:space-between;font-size:.7rem;color:var(--muted);margin-top:.3rem">
            <span>Jan</span><span>Feb</span><span>Mar</span><span>Apr</span>
            <span>May</span><span>Jun</span><span>Jul</span><span>Aug</span>
            <span>Sep</span><span>Oct</span><span>Nov</span><span>Dec</span>
          </div>
        </div>
        <div class="card">
          <div class="card-title">Portfolio by Product</div>
          <div class="donut-wrap" style="margin-top:.5rem">
            <svg class="donut-svg" width="90" height="90" viewBox="0 0 90 90" id="donut-svg"></svg>
            <div class="donut-legend" id="donut-legend"></div>
          </div>
        </div>
      </div>

      <!-- Recent + Timeline -->
      <div class="grid-2">
        <div class="card">
          <div class="card-title">Recent Applications <a href="#" onclick="navigate('applications',null)">View All</a></div>
          <div class="table-wrap">
            <table>
              <thead><tr><th>Applicant</th><th>Product</th><th>Amount</th><th>Status</th></tr></thead>
              <tbody>
                <tr><td>Rajesh Kumar</td><td>Home Loan</td><td>₹45,00,000</td><td><span class="badge badge-gold">Pending</span></td></tr>
                <tr><td>Priya Sharma</td><td>Personal Loan</td><td>₹3,50,000</td><td><span class="badge badge-green">Approved</span></td></tr>
                <tr><td>Amit Patel</td><td>Business Loan</td><td>₹12,00,000</td><td><span class="badge badge-blue">In Review</span></td></tr>
                <tr><td>Sunita Verma</td><td>Vehicle Loan</td><td>₹8,00,000</td><td><span class="badge badge-green">Approved</span></td></tr>
                <tr><td>Vikram Singh</td><td>Education Loan</td><td>₹6,50,000</td><td><span class="badge badge-red">Rejected</span></td></tr>
              </tbody>
            </table>
          </div>
        </div>
        <div class="card">
          <div class="card-title">Recent Activity</div>
          <div class="timeline">
            <div class="tl-item">
              <div class="tl-dot" style="background:rgba(0,200,150,.15);color:var(--green)">✓</div>
              <div class="tl-content">
                <div class="tl-title">Loan #LN-2847 Disbursed</div>
                <div class="tl-meta">Priya Sharma · ₹3,50,000 · 2 min ago</div>
              </div>
            </div>
            <div class="tl-item">
              <div class="tl-dot" style="background:rgba(59,130,246,.15);color:var(--blue)">◧</div>
              <div class="tl-content">
                <div class="tl-title">New Application Received</div>
                <div class="tl-meta">Rajesh Kumar · Home Loan · 18 min ago</div>
              </div>
            </div>
            <div class="tl-item">
              <div class="tl-dot" style="background:rgba(245,158,11,.15);color:var(--gold)">₹</div>
              <div class="tl-content">
                <div class="tl-title">EMI Payment Received</div>
                <div class="tl-meta">Sunita Verma · ₹22,400 · 1 hr ago</div>
              </div>
            </div>
            <div class="tl-item">
              <div class="tl-dot" style="background:rgba(239,68,68,.15);color:var(--red)">!</div>
              <div class="tl-content">
                <div class="tl-title">Overdue Alert: Loan #LN-2391</div>
                <div class="tl-meta">Mohit Jain · 5 days overdue · 3 hr ago</div>
              </div>
            </div>
            <div class="tl-item">
              <div class="tl-dot" style="background:rgba(139,92,246,.15);color:var(--purple)">◎</div>
              <div class="tl-content">
                <div class="tl-title">New Customer Onboarded</div>
                <div class="tl-meta">Deepika Rao · KYC Verified · 5 hr ago</div>
              </div>
            </div>
          </div>
        </div>
      </div>

      <!-- Collection Progress -->
      <div class="card">
        <div class="card-title">Collection Performance — This Month</div>
        <div style="display:grid;grid-template-columns:repeat(4,1fr);gap:1.5rem">
          <div>
            <div style="display:flex;justify-content:space-between;font-size:.78rem;margin-bottom:.3rem">
              <span style="color:var(--muted2)">Home Loans</span><span style="color:var(--green)">92%</span>
            </div>
            <div class="progress-bar"><div class="progress-fill" style="width:92%;background:var(--green)"></div></div>
          </div>
          <div>
            <div style="display:flex;justify-content:space-between;font-size:.78rem;margin-bottom:.3rem">
              <span style="color:var(--muted2)">Personal Loans</span><span style="color:var(--blue)">87%</span>
            </div>
            <div class="progress-bar"><div class="progress-fill" style="width:87%;background:var(--blue)"></div></div>
          </div>
          <div>
            <div style="display:flex;justify-content:space-between;font-size:.78rem;margin-bottom:.3rem">
              <span style="color:var(--muted2)">Business Loans</span><span style="color:var(--gold)">78%</span>
            </div>
            <div class="progress-bar"><div class="progress-fill" style="width:78%;background:var(--gold)"></div></div>
          </div>
          <div>
            <div style="display:flex;justify-content:space-between;font-size:.78rem;margin-bottom:.3rem">
              <span style="color:var(--muted2)">Vehicle Loans</span><span style="color:var(--purple)">95%</span>
            </div>
            <div class="progress-bar"><div class="progress-fill" style="width:95%;background:var(--purple)"></div></div>
          </div>
        </div>
      </div>
    </div>

    <!-- ════════════ APPLICATIONS ════════════ -->
    <div class="page" id="page-applications">
      <div class="stat-row">
        <div class="stat-chip"><div class="stat-chip-val">142</div><div class="stat-chip-label">Total Applications</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--gold)">8</div><div class="stat-chip-label">Awaiting Approval</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--green)">98</div><div class="stat-chip-label">Approved</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--red)">12</div><div class="stat-chip-label">Rejected</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--blue)">24</div><div class="stat-chip-label">In Review</div></div>
      </div>
      <div class="filter-row">
        <div class="filter-pill active" onclick="applyApplicationFilter('All', this)">All</div>
        <div class="filter-pill" onclick="applyApplicationFilter('Pending', this)">Pending</div>
        <div class="filter-pill" onclick="applyApplicationFilter('Approved', this)">Approved</div>
        <div class="filter-pill" onclick="applyApplicationFilter('In Review', this)">In Review</div>
        <div class="filter-pill" onclick="applyApplicationFilter('Rejected', this)">Rejected</div>
        <div style="margin-left:auto;display:flex;gap:.5rem">
          <select style="width:auto;padding:.3rem .7rem;font-size:.78rem"><option>All Products</option><option>Home Loan</option><option>Personal Loan</option><option>Business Loan</option><option>Vehicle Loan</option></select>
          <button class="btn btn-green btn-sm" onclick="openModal('modal-loan')">+ New Application</button>
        </div>
      </div>
      <div class="card" style="padding:0">
        <div class="table-wrap">
          <table>
            <thead><tr><th>Loan ID</th><th>Applicant</th><th>Product</th><th>Amount</th><th>Applied On</th><th>CIBIL</th><th>Status</th><th>Action</th></tr></thead>
            <tbody id="applications-tbody">
              <!-- Table will be populated by JavaScript -->
            </tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ════════════ DISBURSEMENTS ════════════ -->
    <div class="page" id="page-disbursements">
      <div class="stat-row">
        <div class="stat-chip"><div class="stat-chip-val">₹4.8 Cr</div><div class="stat-chip-label">Disbursed This Month</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--gold)">₹1.2 Cr</div><div class="stat-chip-label">Pending Disbursement</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--green)">34</div><div class="stat-chip-label">Transactions</div></div>
        <div class="stat-chip"><div class="stat-chip-val">2.1 days</div><div class="stat-chip-label">Avg. Processing Time</div></div>
      </div>
      <div class="grid-2" style="margin-bottom:1.25rem">
        <div class="card" style="padding:1rem 1.4rem">
          <div style="font-size:.75rem;color:var(--muted2);margin-bottom:.3rem">NEFT / RTGS Queue</div>
          <div style="font-family:var(--serif);font-size:1.5rem">12 Pending Transfers</div>
          <div style="font-size:.78rem;color:var(--muted);margin-top:.2rem">Next batch: Today 4:00 PM</div>
        </div>
        <div class="card" style="padding:1rem 1.4rem">
          <div style="font-size:.75rem;color:var(--muted2);margin-bottom:.3rem">UPI / IMPS Instant</div>
          <div style="font-family:var(--serif);font-size:1.5rem">3 Awaiting Approval</div>
          <div style="font-size:.78rem;color:var(--muted);margin-top:.2rem">Process within 30 min</div>
        </div>
      </div>
      <div class="card" style="padding:0">
        <div style="padding:1rem 1.4rem;border-bottom:1px solid var(--border);display:flex;justify-content:space-between;align-items:center">
          <span style="font-size:.8rem;font-weight:600;letter-spacing:.05em;color:var(--muted2);text-transform:uppercase">Disbursement Register</span>
          <button class="btn btn-green btn-sm" onclick="openDisburse()">+ Process Disbursement</button>
        </div>
        <div class="table-wrap">
          <table>
            <thead><tr><th>Ref No.</th><th>Borrower</th><th>Loan ID</th><th>Amount</th><th>Mode</th><th>Bank</th><th>Date</th><th>Status</th></tr></thead>
            <tbody>
              <tr><td style="font-family:var(--mono);font-size:.78rem">DSB-8812</td><td>Priya Sharma</td><td>#LN-2847</td><td>₹3,50,000</td><td><span class="badge badge-blue">NEFT</span></td><td>HDFC Bank</td><td>20 Apr 2026</td><td><span class="badge badge-green">Completed</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">DSB-8811</td><td>Sunita Verma</td><td>#LN-2844</td><td>₹8,00,000</td><td><span class="badge badge-purple">RTGS</span></td><td>SBI</td><td>19 Apr 2026</td><td><span class="badge badge-green">Completed</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">DSB-8810</td><td>Deepika Rao</td><td>#LN-2842</td><td>₹32,00,000</td><td><span class="badge badge-purple">RTGS</span></td><td>ICICI Bank</td><td>19 Apr 2026</td><td><span class="badge badge-gold">Processing</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">DSB-8809</td><td>Anita Desai</td><td>#LN-2840</td><td>₹25,00,000</td><td><span class="badge badge-blue">NEFT</span></td><td>Axis Bank</td><td>18 Apr 2026</td><td><span class="badge badge-green">Completed</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">DSB-8808</td><td>Ravi Menon</td><td>#LN-2838</td><td>₹5,75,000</td><td><span class="badge badge-green">UPI</span></td><td>Kotak Bank</td><td>18 Apr 2026</td><td><span class="badge badge-green">Completed</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">DSB-8807</td><td>Neha Gupta</td><td>#LN-2836</td><td>₹15,00,000</td><td><span class="badge badge-purple">RTGS</span></td><td>PNB</td><td>17 Apr 2026</td><td><span class="badge badge-red">Failed</span></td></tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ════════════ REPAYMENTS ════════════ -->
    <div class="page" id="page-repayments">
      <div class="stat-row">
        <div class="stat-chip"><div class="stat-chip-val">₹2.3 Cr</div><div class="stat-chip-label">Collected This Month</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--red)">₹34.2 L</div><div class="stat-chip-label">Overdue Outstanding</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--green)">89%</div><div class="stat-chip-label">Collection Efficiency</div></div>
        <div class="stat-chip"><div class="stat-chip-val">247</div><div class="stat-chip-label">EMIs Due This Week</div></div>
      </div>
      <div class="tabs">
        <div class="tab active">EMI Schedule</div>
        <div class="tab">Overdue</div>
        <div class="tab">Prepayments</div>
        <div class="tab">Foreclosures</div>
      </div>
      <div class="card" style="padding:0">
        <div class="table-wrap">
          <table>
            <thead><tr><th>Loan ID</th><th>Borrower</th><th>EMI Amount</th><th>Due Date</th><th>Outstanding</th><th>Overdue Days</th><th>Status</th><th>Action</th></tr></thead>
            <tbody>
              <tr><td style="font-family:var(--mono);font-size:.78rem"><a href="#" onclick="viewLoanDetails('#LN-2801')">#LN-2801</a></td><td>Mohit Jain</td><td>₹22,400</td><td>15 Apr 2026</td><td>₹22,400</td><td><span style="color:var(--red)">5</span></td><td><span class="badge badge-red">Overdue</span></td><td><button class="btn btn-outline btn-sm">Collect</button></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem"><a href="#" onclick="viewLoanDetails('#LN-2790')">#LN-2790</a></td><td>Kiran Bhat</td><td>₹18,600</td><td>18 Apr 2026</td><td>₹18,600</td><td><span style="color:var(--gold)">2</span></td><td><span class="badge badge-gold">Pending</span></td><td><button class="btn btn-outline btn-sm">Collect</button></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem"><a href="#" onclick="viewLoanDetails('#LN-2785')">#LN-2785</a></td><td>Anup Mehta</td><td>₹35,200</td><td>20 Apr 2026</td><td>₹0</td><td>—</td><td><span class="badge badge-green">Paid</span></td><td><button class="btn btn-outline btn-sm">View</button></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem"><a href="#" onclick="viewLoanDetails('#LN-2772')">#LN-2772</a></td><td>Shalini Nair</td><td>₹12,800</td><td>20 Apr 2026</td><td>₹12,800</td><td>—</td><td><span class="badge badge-gold">Pending</span></td><td><button class="btn btn-outline btn-sm">Collect</button></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem"><a href="#" onclick="viewLoanDetails('#LN-2768')">#LN-2768</a></td><td>Ramesh Iyer</td><td>₹28,500</td><td>21 Apr 2026</td><td>₹28,500</td><td>—</td><td><span class="badge badge-blue">Upcoming</span></td><td><button class="btn btn-outline btn-sm">Remind</button></td></tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ════════════ CUSTOMERS ════════════ -->
    <div class="page" id="page-customers">
      <div class="filter-row">
        <div class="filter-pill active">All Customers</div>
        <div class="filter-pill">KYC Pending</div>
        <div class="filter-pill">Active Borrowers</div>
        <div class="filter-pill">Closed Accounts</div>
        <div style="margin-left:auto;display:flex;gap:.5rem">
          <input type="file" id="excel-file" accept=".xlsx,.xls,.csv" style="display:none">
          <button class="btn btn-outline btn-sm" onclick="document.getElementById('excel-file').click()">📊 Import Excel</button>
          <span id="import-status" style="font-size:.8rem;color:var(--muted);align-self:center"></span>
          <button class="btn btn-green btn-sm" onclick="openModal('modal-customer')">+ Add Customer</button>
        </div>
      </div>
      <div class="card" style="padding:0">
        <div class="table-wrap">
          <table>
            <thead><tr><th>Customer</th><th>Customer ID</th><th>Contact</th><th>KYC</th><th>Active Loans</th><th>Total Exposure</th><th>CIBIL</th><th>Action</th></tr></thead>
            <tbody>
              <tr>
                <td><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:linear-gradient(135deg,#00C896,#3B82F6)">RK</div>Rajesh Kumar</div></td>
                <td style="font-family:var(--mono);font-size:.78rem;color:var(--muted2)">CUS-10042</td>
                <td style="color:var(--muted2)">+91 98765 43210</td>
                <td><span class="badge badge-green">Verified</span></td>
                <td>2</td><td>₹48,50,000</td>
                <td><span style="color:var(--red)">642</span></td>
                <td><button class="btn btn-outline btn-sm">View</button></td>
              </tr>
              <tr>
                <td><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:linear-gradient(135deg,#F59E0B,#EF4444)">PS</div>Priya Sharma</div></td>
                <td style="font-family:var(--mono);font-size:.78rem;color:var(--muted2)">CUS-10041</td>
                <td style="color:var(--muted2)">+91 87654 32109</td>
                <td><span class="badge badge-green">Verified</span></td>
                <td>1</td><td>₹3,50,000</td>
                <td><span style="color:var(--green)">768</span></td>
                <td><button class="btn btn-outline btn-sm">View</button></td>
              </tr>
              <tr>
                <td><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:linear-gradient(135deg,#8B5CF6,#EC4899)">AP</div>Amit Patel</div></td>
                <td style="font-family:var(--mono);font-size:.78rem;color:var(--muted2)">CUS-10040</td>
                <td style="color:var(--muted2)">+91 76543 21098</td>
                <td><span class="badge badge-gold">Pending</span></td>
                <td>1</td><td>₹12,00,000</td>
                <td><span style="color:var(--gold)">710</span></td>
                <td><button class="btn btn-outline btn-sm">View</button></td>
              </tr>
              <tr>
                <td><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:linear-gradient(135deg,#00C896,#8B5CF6)">SV</div>Sunita Verma</div></td>
                <td style="font-family:var(--mono);font-size:.78rem;color:var(--muted2)">CUS-10039</td>
                <td style="color:var(--muted2)">+91 65432 10987</td>
                <td><span class="badge badge-green">Verified</span></td>
                <td>1</td><td>₹8,00,000</td>
                <td><span style="color:var(--green)">755</span></td>
                <td><button class="btn btn-outline btn-sm">View</button></td>
              </tr>
              <tr>
                <td><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:linear-gradient(135deg,#F59E0B,#3B82F6)">DR</div>Deepika Rao</div></td>
                <td style="font-family:var(--mono);font-size:.78rem;color:var(--muted2)">CUS-10038</td>
                <td style="color:var(--muted2)">+91 54321 09876</td>
                <td><span class="badge badge-green">Verified</span></td>
                <td>1</td><td>₹32,00,000</td>
                <td><span style="color:var(--green)">782</span></td>
                <td><button class="btn btn-outline btn-sm">View</button></td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ════════════ PRODUCTS ════════════ -->
    <div class="page" id="page-products">
      <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:1.25rem">
        <div style="font-size:.85rem;color:var(--muted2)" id="product-count">6 active loan products configured</div>
        <button class="btn btn-green btn-sm" onclick="openModal('modal-add-product')">+ Add Product</button>
      </div>
      <div class="product-grid">

        <div class="product-card" style="--accent:var(--green)">
          <div class="product-name">Home Loan</div>
          <div style="font-size:.75rem;color:var(--muted)">Long-term property financing</div>
          <div class="product-rate">8.5% <span>p.a. onwards</span></div>
          <div class="product-details">
            <div class="product-detail"><span class="pk">Tenure</span><span class="pv">5 – 30 Years</span></div>
            <div class="product-detail"><span class="pk">Min Amount</span><span class="pv">₹10,00,000</span></div>
            <div class="product-detail"><span class="pk">Max Amount</span><span class="pv">₹5,00,00,000</span></div>
            <div class="product-detail"><span class="pk">Processing Fee</span><span class="pv">0.5% of loan</span></div>
            <div class="product-detail"><span class="pk">Min CIBIL</span><span class="pv">700</span></div>
          </div>
          <div style="display:flex;gap:.5rem;margin-top:.8rem">
            <span class="badge badge-green">Active</span>
            <span class="badge badge-blue">Secured</span>
          </div>
        </div>

        <div class="product-card" style="--accent:var(--blue)">
          <div class="product-name">Personal Loan</div>
          <div style="font-size:.75rem;color:var(--muted)">Unsecured instant credit</div>
          <div class="product-rate" style="color:var(--blue)">11.5% <span>p.a. onwards</span></div>
          <div class="product-details">
            <div class="product-detail"><span class="pk">Tenure</span><span class="pv">1 – 5 Years</span></div>
            <div class="product-detail"><span class="pk">Min Amount</span><span class="pv">₹50,000</span></div>
            <div class="product-detail"><span class="pk">Max Amount</span><span class="pv">₹25,00,000</span></div>
            <div class="product-detail"><span class="pk">Processing Fee</span><span class="pv">1% – 2%</span></div>
            <div class="product-detail"><span class="pk">Min CIBIL</span><span class="pv">680</span></div>
          </div>
          <div style="display:flex;gap:.5rem;margin-top:.8rem">
            <span class="badge badge-green">Active</span>
            <span class="badge badge-red">Unsecured</span>
          </div>
        </div>

        <div class="product-card" style="--accent:var(--gold)">
          <div class="product-name">Business Loan</div>
          <div style="font-size:.75rem;color:var(--muted)">SME & enterprise financing</div>
          <div class="product-rate" style="color:var(--gold)">13.0% <span>p.a. onwards</span></div>
          <div class="product-details">
            <div class="product-detail"><span class="pk">Tenure</span><span class="pv">1 – 7 Years</span></div>
            <div class="product-detail"><span class="pk">Min Amount</span><span class="pv">₹2,00,000</span></div>
            <div class="product-detail"><span class="pk">Max Amount</span><span class="pv">₹2,00,00,000</span></div>
            <div class="product-detail"><span class="pk">Processing Fee</span><span class="pv">1.5%</span></div>
            <div class="product-detail"><span class="pk">Min CIBIL</span><span class="pv">700</span></div>
          </div>
          <div style="display:flex;gap:.5rem;margin-top:.8rem">
            <span class="badge badge-green">Active</span>
            <span class="badge badge-gold">Secured/Unsecured</span>
          </div>
        </div>

        <div class="product-card" style="--accent:var(--purple)">
          <div class="product-name">Vehicle Loan</div>
          <div style="font-size:.75rem;color:var(--muted)">Two/four-wheeler financing</div>
          <div class="product-rate" style="color:var(--purple)">9.25% <span>p.a. onwards</span></div>
          <div class="product-details">
            <div class="product-detail"><span class="pk">Tenure</span><span class="pv">1 – 7 Years</span></div>
            <div class="product-detail"><span class="pk">Min Amount</span><span class="pv">₹1,00,000</span></div>
            <div class="product-detail"><span class="pk">Max Amount</span><span class="pv">₹50,00,000</span></div>
            <div class="product-detail"><span class="pk">Processing Fee</span><span class="pv">0.75%</span></div>
            <div class="product-detail"><span class="pk">Min CIBIL</span><span class="pv">680</span></div>
          </div>
          <div style="display:flex;gap:.5rem;margin-top:.8rem">
            <span class="badge badge-green">Active</span>
            <span class="badge badge-blue">Secured</span>
          </div>
        </div>

        <div class="product-card" style="--accent:#10B981">
          <div class="product-name">Education Loan</div>
          <div style="font-size:.75rem;color:var(--muted)">Study now, pay later</div>
          <div class="product-rate" style="color:#10B981">10.0% <span>p.a. onwards</span></div>
          <div class="product-details">
            <div class="product-detail"><span class="pk">Tenure</span><span class="pv">5 – 15 Years</span></div>
            <div class="product-detail"><span class="pk">Min Amount</span><span class="pv">₹50,000</span></div>
            <div class="product-detail"><span class="pk">Max Amount</span><span class="pv">₹75,00,000</span></div>
            <div class="product-detail"><span class="pk">Processing Fee</span><span class="pv">Nil</span></div>
            <div class="product-detail"><span class="pk">Min CIBIL</span><span class="pv">650</span></div>
          </div>
          <div style="display:flex;gap:.5rem;margin-top:.8rem">
            <span class="badge badge-green">Active</span>
            <span class="badge badge-red">Unsecured</span>
          </div>
        </div>

        <div class="product-card" style="--accent:var(--red);opacity:.7">
          <div class="product-name">Gold Loan</div>
          <div style="font-size:.75rem;color:var(--muted)">Against gold jewellery/coins</div>
          <div class="product-rate" style="color:var(--gold)">7.5% <span>p.a. onwards</span></div>
          <div class="product-details">
            <div class="product-detail"><span class="pk">Tenure</span><span class="pv">3 – 24 Months</span></div>
            <div class="product-detail"><span class="pk">Min Amount</span><span class="pv">₹10,000</span></div>
            <div class="product-detail"><span class="pk">Max Amount</span><span class="pv">₹20,00,000</span></div>
            <div class="product-detail"><span class="pk">Processing Fee</span><span class="pv">Nil</span></div>
            <div class="product-detail"><span class="pk">Min CIBIL</span><span class="pv">No Requirement</span></div>
          </div>
          <div style="display:flex;gap:.5rem;margin-top:.8rem">
            <span class="badge badge-red">Inactive</span>
            <span class="badge badge-blue">Secured</span>
          </div>
        </div>

      </div>
    </div>

    <!-- ════════════ REPORTS ════════════ -->
    <div class="page" id="page-reports">
      <div class="grid-2" style="margin-bottom:1.25rem">
        <div class="card">
          <div class="card-title">Portfolio Summary</div>
          <div style="display:flex;flex-direction:column;gap:.8rem">
            <div>
              <div style="display:flex;justify-content:space-between;font-size:.8rem;margin-bottom:.25rem"><span style="color:var(--muted2)">Home Loans</span><span>₹12.4 Cr</span></div>
              <div class="progress-bar"><div class="progress-fill" style="width:62%;background:var(--green)"></div></div>
            </div>
            <div>
              <div style="display:flex;justify-content:space-between;font-size:.8rem;margin-bottom:.25rem"><span style="color:var(--muted2)">Business Loans</span><span>₹4.8 Cr</span></div>
              <div class="progress-bar"><div class="progress-fill" style="width:24%;background:var(--gold)"></div></div>
            </div>
            <div>
              <div style="display:flex;justify-content:space-between;font-size:.8rem;margin-bottom:.25rem"><span style="color:var(--muted2)">Personal Loans</span><span>₹1.9 Cr</span></div>
              <div class="progress-bar"><div class="progress-fill" style="width:10%;background:var(--blue)"></div></div>
            </div>
            <div>
              <div style="display:flex;justify-content:space-between;font-size:.8rem;margin-bottom:.25rem"><span style="color:var(--muted2)">Others</span><span>₹0.8 Cr</span></div>
              <div class="progress-bar"><div class="progress-fill" style="width:4%;background:var(--purple)"></div></div>
            </div>
          </div>
          <div style="margin-top:1.2rem;padding-top:1rem;border-top:1px solid var(--border);display:flex;justify-content:space-between">
            <span style="font-size:.8rem;color:var(--muted2)">Total AUM</span>
            <span style="font-family:var(--serif);font-size:1.1rem;color:var(--green)">₹19.9 Crore</span>
          </div>
        </div>
        <div class="card">
          <div class="card-title">Key Metrics</div>
          <div style="display:grid;grid-template-columns:1fr 1fr;gap:1rem">
            <div style="background:var(--card2);border-radius:8px;padding:.9rem;text-align:center">
              <div style="font-family:var(--serif);font-size:1.5rem;color:var(--green)">2.4%</div>
              <div style="font-size:.72rem;color:var(--muted);margin-top:.2rem">NPA Ratio</div>
            </div>
            <div style="background:var(--card2);border-radius:8px;padding:.9rem;text-align:center">
              <div style="font-family:var(--serif);font-size:1.5rem;color:var(--blue)">89%</div>
              <div style="font-size:.72rem;color:var(--muted);margin-top:.2rem">Collection %</div>
            </div>
            <div style="background:var(--card2);border-radius:8px;padding:.9rem;text-align:center">
              <div style="font-family:var(--serif);font-size:1.5rem;color:var(--gold)">3.8%</div>
              <div style="font-size:.72rem;color:var(--muted);margin-top:.2rem">Net Spread</div>
            </div>
            <div style="background:var(--card2);border-radius:8px;padding:.9rem;text-align:center">
              <div style="font-family:var(--serif);font-size:1.5rem;color:var(--purple)">142</div>
              <div style="font-size:.72rem;color:var(--muted);margin-top:.2rem">Active Loans</div>
            </div>
          </div>
        </div>
      </div>
      <div class="card" style="padding:1.4rem">
        <div class="card-title">Download Reports</div>
        <div style="display:grid;grid-template-columns:repeat(3,1fr);gap:.75rem">
          <div style="background:var(--card2);border:1px solid var(--border);border-radius:8px;padding:1rem;cursor:pointer;transition:border-color .15s" onmouseover="this.style.borderColor='rgba(0,200,150,.3)'" onmouseout="this.style.borderColor='var(--border)'">
            <div style="font-size:1.1rem;margin-bottom:.4rem">📊</div>
            <div style="font-size:.83rem;font-weight:500">Disbursement Report</div>
            <div style="font-size:.72rem;color:var(--muted);margin-top:.2rem">Daily / Monthly / YTD</div>
          </div>
          <div style="background:var(--card2);border:1px solid var(--border);border-radius:8px;padding:1rem;cursor:pointer;transition:border-color .15s" onmouseover="this.style.borderColor='rgba(0,200,150,.3)'" onmouseout="this.style.borderColor='var(--border)'">
            <div style="font-size:1.1rem;margin-bottom:.4rem">💰</div>
            <div style="font-size:.83rem;font-weight:500">Collection Report</div>
            <div style="font-size:.72rem;color:var(--muted);margin-top:.2rem">EMI-wise breakdown</div>
          </div>
          <div style="background:var(--card2);border:1px solid var(--border);border-radius:8px;padding:1rem;cursor:pointer;transition:border-color .15s" onmouseover="this.style.borderColor='rgba(0,200,150,.3)'" onmouseout="this.style.borderColor='var(--border)'">
            <div style="font-size:1.1rem;margin-bottom:.4rem">⚠️</div>
            <div style="font-size:.83rem;font-weight:500">NPA Report</div>
            <div style="font-size:.72rem;color:var(--muted);margin-top:.2rem">Overdue & NPA accounts</div>
          </div>
          <div style="background:var(--card2);border:1px solid var(--border);border-radius:8px;padding:1rem;cursor:pointer;transition:border-color .15s" onmouseover="this.style.borderColor='rgba(0,200,150,.3)'" onmouseout="this.style.borderColor='var(--border)'">
            <div style="font-size:1.1rem;margin-bottom:.4rem">📋</div>
            <div style="font-size:.83rem;font-weight:500">Portfolio Statement</div>
            <div style="font-size:.72rem;color:var(--muted);margin-top:.2rem">Full AUM breakdown</div>
          </div>
          <div style="background:var(--card2);border:1px solid var(--border);border-radius:8px;padding:1rem;cursor:pointer;transition:border-color .15s" onmouseover="this.style.borderColor='rgba(0,200,150,.3)'" onmouseout="this.style.borderColor='var(--border)'">
            <div style="font-size:1.1rem;margin-bottom:.4rem">🏦</div>
            <div style="font-size:.83rem;font-weight:500">RBI Regulatory Report</div>
            <div style="font-size:.72rem;color:var(--muted);margin-top:.2rem">Compliance submissions</div>
          </div>
          <div style="background:var(--card2);border:1px solid var(--border);border-radius:8px;padding:1rem;cursor:pointer;transition:border-color .15s" onmouseover="this.style.borderColor='rgba(0,200,150,.3)'" onmouseout="this.style.borderColor='var(--border)'">
            <div style="font-size:1.1rem;margin-bottom:.4rem">👥</div>
            <div style="font-size:.83rem;font-weight:500">Customer Statement</div>
            <div style="font-size:.72rem;color:var(--muted);margin-top:.2rem">Individual account history</div>
          </div>
        </div>
      </div>
    </div>

    <!-- ════════════ DEMAND VS COLLECTION ════════════ -->
    <div class="page" id="page-demand-collection">
      <div class="stat-row">
        <div class="stat-chip"><div class="stat-chip-val">₹4.2 Cr</div><div class="stat-chip-label">Total Demand</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--green)">₹3.8 Cr</div><div class="stat-chip-label">Total Collection</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--gold)">₹0.4 Cr</div><div class="stat-chip-label">Outstanding</div></div>
        <div class="stat-chip"><div class="stat-chip-val" style="color:var(--green)">90.5%</div><div class="stat-chip-label">Collection Rate</div></div>
      </div>
      
      <div class="filter-row">
        <div class="filter-pill active">This Month</div>
        <div class="filter-pill">Last Month</div>
        <div class="filter-pill">Last 3 Months</div>
        <div class="filter-pill">This Year</div>
        <div style="margin-left:auto">
          <select style="width:auto;padding:.3rem .7rem;font-size:.78rem">
            <option>All Products</option>
            <option>Home Loan</option>
            <option>Personal Loan</option>
            <option>Business Loan</option>
            <option>Vehicle Loan</option>
          </select>
        </div>
      </div>

      <div class="grid-2" style="margin-bottom:1.25rem">
        <div class="card">
          <div class="card-title">Collection Performance</div>
          <div style="display:flex;flex-direction:column;gap:.8rem;margin-top:1rem">
            <div style="display:flex;justify-content:space-between;font-size:.85rem">
              <span>Home Loans</span>
              <span style="color:var(--green)">95.2%</span>
            </div>
            <div class="progress-bar">
              <div class="progress-fill" style="width:95.2%;background:var(--green)"></div>
            </div>
            
            <div style="display:flex;justify-content:space-between;font-size:.85rem">
              <span>Personal Loans</span>
              <span style="color:var(--green)">88.7%</span>
            </div>
            <div class="progress-bar">
              <div class="progress-fill" style="width:88.7%;background:var(--green)"></div>
            </div>
            
            <div style="display:flex;justify-content:space-between;font-size:.85rem">
              <span>Business Loans</span>
              <span style="color:var(--gold)">76.3%</span>
            </div>
            <div class="progress-bar">
              <div class="progress-fill" style="width:76.3%;background:var(--gold)"></div>
            </div>
            
            <div style="display:flex;justify-content:space-between;font-size:.85rem">
              <span>Vehicle Loans</span>
              <span style="color:var(--green)">92.1%</span>
            </div>
            <div class="progress-bar">
              <div class="progress-fill" style="width:92.1%;background:var(--green)"></div>
            </div>
          </div>
        </div>
        
        <div class="card">
          <div class="card-title">Monthly Trend</div>
          <div style="margin-top:1rem">
            <canvas id="demand-collection-chart" width="300" height="200"></canvas>
          </div>
        </div>
      </div>

      <div class="card" style="padding:0">
        <div style="padding:1rem 1.4rem;border-bottom:1px solid var(--border);display:flex;justify-content:space-between;align-items:center">
          <span style="font-size:.8rem;font-weight:600;letter-spacing:.05em;color:var(--muted2);text-transform:uppercase">Demand vs Collection Details</span>
          <div style="display:flex;gap:.5rem">
            <button class="btn btn-outline btn-sm">Export CSV</button>
            <button class="btn btn-green btn-sm">Generate Report</button>
          </div>
        </div>
        <div class="table-wrap">
          <table>
            <thead><tr><th>Loan ID</th><th>Borrower</th><th>Product</th><th>Demand Amount</th><th>Collected Amount</th><th>Outstanding</th><th>Collection %</th><th>Status</th></tr></thead>
            <tbody>
              <tr><td style="font-family:var(--mono);font-size:.78rem">#LN-2801</td><td>Mohit Jain</td><td>Personal Loan</td><td>₹16,500</td><td>₹16,500</td><td>₹0</td><td style="color:var(--green)">100%</td><td><span class="badge badge-green">Paid</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">#LN-2790</td><td>Kiran Bhat</td><td>Home Loan</td><td>₹18,600</td><td>₹18,600</td><td>₹0</td><td style="color:var(--green)">100%</td><td><span class="badge badge-green">Paid</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">#LN-2785</td><td>Anup Mehta</td><td>Business Loan</td><td>₹35,200</td><td>₹26,640</td><td>₹8,560</td><td style="color:var(--gold)">75.6%</td><td><span class="badge badge-gold">Partial</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">#LN-2772</td><td>Shalini Nair</td><td>Vehicle Loan</td><td>₹14,200</td><td>₹14,200</td><td>₹0</td><td style="color:var(--green)">100%</td><td><span class="badge badge-green">Paid</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">#LN-2768</td><td>Ramesh Iyer</td><td>Education Loan</td><td>₹28,500</td><td>₹22,800</td><td>₹5,700</td><td style="color:var(--gold)">80.0%</td><td><span class="badge badge-gold">Partial</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">#LN-2765</td><td>Priya Singh</td><td>Home Loan</td><td>₹24,500</td><td>₹0</td><td>₹24,500</td><td style="color:var(--red)">0%</td><td><span class="badge badge-red">Overdue</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">#LN-2762</td><td>Vikram Rao</td><td>Personal Loan</td><td>₹8,900</td><td>₹8,900</td><td>₹0</td><td style="color:var(--green)">100%</td><td><span class="badge badge-green">Paid</span></td></tr>
              <tr><td style="font-family:var(--mono);font-size:.78rem">#LN-2759</td><td>Anjali Gupta</td><td>Business Loan</td><td>₹42,300</td><td>₹38,070</td><td>₹4,230</td><td style="color:var(--green)">90.0%</td><td><span class="badge badge-green">Good</span></td></tr>
            </tbody>
          </table>
        </div>
      </div>
    </div>

    <!-- ════════════ IMPORT ════════════ -->
    <div class="page" id="page-import">
      <div class="card">
        <div class="card-title">Import Data Files</div>
        <div style="display:flex;flex-direction:column;gap:1.5rem">
          <div>
            <label style="display:block;margin-bottom:.5rem;font-weight:500">Select File Type</label>
            <select id="import-type" style="width:100%;padding:.6rem;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--text)">
              <option value="loans">Loan Applications (CSV/XLSX)</option>
              <option value="customers">Customer Data (CSV/XLSX)</option>
              <option value="repayments">Repayment Records (CSV/XLSX)</option>
              <option value="disbursements">Disbursement Data (CSV/XLSX)</option>
            </select>
          </div>
          <div>
            <label style="display:block;margin-bottom:.5rem;font-weight:500">Upload File</label>
            <input type="file" id="import-file" accept=".csv,.xlsx,.xls,.xlsm,.ods,.txt" style="width:100%;padding:.6rem;border:1px solid var(--border);border-radius:6px;background:var(--card);color:var(--text)">
            <div style="margin-top:.5rem;font-size:.8rem;color:var(--muted)">Supported formats: CSV, XLSX, XLS, XLSM, ODS, TXT</div>
          </div>
          <div style="display:flex;gap:.75rem">
            <button class="btn btn-green" onclick="importData()">Import Data</button>
            <button class="btn btn-outline" onclick="clearImport()">Clear</button>
          </div>
        </div>
      </div>
      <div class="card" id="import-preview" style="display:none">
        <div class="card-title">Data Preview</div>
        <div id="preview-content" style="max-height:400px;overflow-y:auto"></div>
      </div>
    </div>

    <!-- ════════════ SETTINGS ════════════ -->
    <div class="page" id="page-settings">
      <div class="grid-2">
        <div class="card">
          <div class="card-title">Organization Details</div>
          <div class="form-grid">
            <div class="form-group"><label>Organization Name</label><input value="SCALE FINANCE PRIVATE LIMITED CREATED BY PRABHU"></div>
            <div class="form-group"><label>License Number</label><input value="NBFC-ML-2024-10042"></div>
            <div class="form-group"><label>RBI Registration</label><input value="RBI/2024/NBFC/00421"></div>
            <div class="form-group"><label>GSTIN</label><input value="27AABCF1234A1Z5"></div>
            <div class="form-group full"><label>Registered Address</label><textarea rows="2">123, Finance Tower, Bandra Kurla Complex, Mumbai - 400051, Maharashtra</textarea></div>
          </div>
          <div style="margin-top:1rem"><button class="btn btn-green" onclick="showNotif('Settings saved!')">Save Changes</button></div>
        </div>
        <div class="card">
          <div class="card-title">System Preferences</div>
          <div style="display:flex;flex-direction:column;gap:1rem">
            <div class="form-group"><label>Default Currency</label><select><option>INR (₹)</option><option>USD ($)</option></select></div>
            <div class="form-group"><label>Date Format</label><select><option>DD/MM/YYYY</option><option>MM/DD/YYYY</option><option>YYYY-MM-DD</option></select></div>
            <div class="form-group"><label>Financial Year Start</label><select><option>April 1</option><option>January 1</option></select></div>
            <div class="form-group"><label>Interest Calculation</label><select><option>Reducing Balance</option><option>Flat Rate</option></select></div>
            <div class="form-group"><label>Auto EMI Reminder (Days Before)</label><input type="number" value="3"></div>
          </div>
        </div>
      </div>
      <div class="card">
        <div class="card-title">Database Connection</div>
        <div class="form-grid">
          <div class="form-group"><label>Database Type</label><select><option>MySQL</option><option>PostgreSQL</option><option>SQLite</option><option>MongoDB</option></select></div>
          <div class="form-group"><label>Host</label><input type="text" placeholder="localhost" value="localhost"></div>
          <div class="form-group"><label>Port</label><input type="number" placeholder="3306" value="3306"></div>
          <div class="form-group"><label>Database Name</label><input type="text" placeholder="lms_db" value="lms_db"></div>
          <div class="form-group"><label>Username</label><input type="text" placeholder="root" value="root"></div>
          <div class="form-group"><label>Password</label><input type="password" placeholder="password"></div>
          <div class="form-group full"><label>Connection String</label><input type="text" placeholder="Optional custom connection string"></div>
        </div>
        <div style="display:flex;gap:.75rem;margin-top:1rem">
          <button class="btn btn-green" onclick="testDatabaseConnection()">Test Connection</button>
          <button class="btn btn-outline" onclick="showNotif('Database settings saved!')">Save Settings</button>
        </div>
      </div>
    </div>

  </div><!-- end page-content -->
</div><!-- end main -->

<!-- ════════════ ADMIN ════════════ -->
<div class="page" id="page-admin">
  <div class="section-header">
    <div>
      <div class="page-title">User Management</div>
      <div class="section-subtitle">Manage users, roles, passwords and activity logs</div>
    </div>
    <button class="btn btn-green btn-sm" onclick="resetUserModal();openModal('modal-add-user')">+ Add New User</button>
  </div>

  <div class="stat-row">
    <div class="stat-chip"><div class="stat-chip-val">12</div><div class="stat-chip-label">Total Users</div></div>
    <div class="stat-chip"><div class="stat-chip-val" style="color:var(--green)">8</div><div class="stat-chip-label">Active Users</div></div>
    <div class="stat-chip"><div class="stat-chip-val" style="color:var(--gold)">3</div><div class="stat-chip-label">Pending Approval</div></div>
    <div class="stat-chip"><div class="stat-chip-val" style="color:var(--red)">1</div><div class="stat-chip-label">Inactive Users</div></div>
  </div>

  <div class="tabs admin-tabs">
    <div class="tab active" onclick="showAdminTab(event, 'users')">Users</div>
    <div class="tab" onclick="showAdminTab(event, 'roles')">Roles & Permissions</div>
    <div class="tab" onclick="showAdminTab(event, 'passwords')">Password Management</div>
    <div class="tab" onclick="showAdminTab(event, 'logs')">Activity Logs</div>
  </div>

  <div id="admin-users" class="admin-tab active">
    <div class="admin-toolbar">
      <div class="section-subtitle">Manage system users and their access levels</div>
      <button class="btn btn-green btn-sm" onclick="resetUserModal();openModal('modal-add-user')">+ Add User</button>
    </div>

    <div class="card" style="padding:0">
      <div class="table-wrap">
        <table>
          <thead><tr><th>User</th><th>Role</th><th>Department</th><th>Employer</th><th>Field Officer</th><th>Status</th><th>Last Login</th><th>Actions</th></tr></thead>
          <tbody id="users-table-body">
            <tr data-username="admin" data-fullname="Admin User" data-email="admin@scalefinance.com" data-role="Super Admin" data-department="IT" data-employer="Scale Finance" data-field-officer="—" data-phone="+91 99999 99999" data-status="Active">
              <td><div style="display:flex;flex-direction:column;gap:.25rem"><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:linear-gradient(135deg,#00C896,#3B82F6)">AD</div>Admin User</div><span style="font-size:.78rem;color:var(--muted2)">Scale Finance</span></div></td>
              <td><span class="badge badge-purple">Super Admin</span></td>
              <td>IT</td>
              <td>Scale Finance</td>
              <td>—</td>
              <td><span class="badge badge-green">Active</span></td>
              <td>20 Apr 2026, 10:30 AM</td>
              <td><div style="display:flex;gap:.3rem"><button class="btn btn-outline btn-sm" onclick="editUser('admin')">Edit</button><button class="btn btn-blue btn-sm" onclick="assignUser('admin')">Assign</button><button class="btn btn-red btn-sm" onclick="deleteUser('admin')">Delete</button></div></td>
            </tr>
            <tr data-username="rajesh" data-fullname="Rajesh Sharma" data-email="rajesh.sharma@scalefinance.com" data-role="Loan Officer" data-department="Operations" data-employer="Scale Finance" data-field-officer="Kiran Patel" data-phone="+91 98765 43210" data-status="Active">
              <td><div style="display:flex;flex-direction:column;gap:.25rem"><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:linear-gradient(135deg,#F59E0B,#EF4444)">RS</div>Rajesh Sharma</div><span style="font-size:.78rem;color:var(--muted2)">Credit Operations</span></div></td>
              <td><span class="badge badge-blue">Loan Officer</span></td>
              <td>Operations</td>
              <td>Scale Finance</td>
              <td>Kiran Patel</td>
              <td><span class="badge badge-green">Active</span></td>
              <td>19 Apr 2026, 3:45 PM</td>
              <td><div style="display:flex;gap:.3rem"><button class="btn btn-outline btn-sm" onclick="editUser('rajesh')">Edit</button><button class="btn btn-blue btn-sm" onclick="assignUser('rajesh')">Assign</button><button class="btn btn-red btn-sm" onclick="deleteUser('rajesh')">Delete</button></div></td>
            </tr>
            <tr data-username="priya" data-fullname="Priya Kumar" data-email="priya.kumar@scalefinance.com" data-role="Credit Analyst" data-department="Risk" data-employer="Scale Finance" data-field-officer="Maya Singh" data-phone="+91 87654 32109" data-status="Active">
              <td><div style="display:flex;flex-direction:column;gap:.25rem"><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:linear-gradient(135deg,#8B5CF6,#EC4899)">PK</div>Priya Kumar</div><span style="font-size:.78rem;color:var(--muted2)">Risk Analytics</span></div></td>
              <td><span class="badge badge-gold">Credit Analyst</span></td>
              <td>Risk</td>
              <td>Scale Finance</td>
              <td>Maya Singh</td>
              <td><span class="badge badge-green">Active</span></td>
              <td>18 Apr 2026, 9:15 AM</td>
              <td><div style="display:flex;gap:.3rem"><button class="btn btn-outline btn-sm" onclick="editUser('priya')">Edit</button><button class="btn btn-blue btn-sm" onclick="assignUser('priya')">Assign</button><button class="btn btn-red btn-sm" onclick="deleteUser('priya')">Delete</button></div></td>
            </tr>
            <tr data-username="amit" data-fullname="Amit Kumar" data-email="amit.kumar@scalefinance.com" data-role="Loan Officer" data-department="Operations" data-employer="Scale Finance" data-field-officer="Sneha Verma" data-phone="+91 76543 21098" data-status="Pending">
              <td><div style="display:flex;flex-direction:column;gap:.25rem"><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:linear-gradient(135deg,#00C896,#8B5CF6)">AK</div>Amit Kumar</div><span style="font-size:.78rem;color:var(--muted2)">Branch Sales</span></div></td>
              <td><span class="badge badge-blue">Loan Officer</span></td>
              <td>Operations</td>
              <td>Scale Finance</td>
              <td>Sneha Verma</td>
              <td><span class="badge badge-gold">Pending</span></td>
              <td>Never</td>
              <td><div style="display:flex;gap:.3rem"><button class="btn btn-outline btn-sm" onclick="editUser('amit')">Edit</button><button class="btn btn-blue btn-sm" onclick="assignUser('amit')">Assign</button><button class="btn btn-red btn-sm" onclick="deleteUser('amit')">Delete</button></div></td>
            </tr>
          </tbody>
        </table>
      </div>
    </div>
  </div>

  <div id="admin-roles" class="admin-tab">
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:1.25rem">
      <div style="font-size:.9rem;color:var(--muted2)">Configure roles and their permissions</div>
      <button class="btn btn-green btn-sm" onclick="openModal('modal-add-role')">+ Add Role</button>
    </div>

    <div class="grid-2">
      <div class="card">
        <div class="card-title">Super Admin</div>
        <div style="font-size:.8rem;color:var(--muted2);margin-bottom:1rem">Full system access</div>
        <div style="display:flex;flex-wrap:wrap;gap:.3rem">
          <span class="badge badge-green">Users</span>
          <span class="badge badge-green">Loans</span>
          <span class="badge badge-green">Reports</span>
          <span class="badge badge-green">Settings</span>
          <span class="badge badge-green">Admin</span>
        </div>
        <div style="margin-top:1rem">
          <button class="btn btn-outline btn-sm">Edit Permissions</button>
        </div>
      </div>

      <div class="card">
        <div class="card-title">Loan Officer</div>
        <div style="font-size:.8rem;color:var(--muted2);margin-bottom:1rem">Loan processing and customer management</div>
        <div style="display:flex;flex-wrap:wrap;gap:.3rem">
          <span class="badge badge-green">Loans</span>
          <span class="badge badge-green">Customers</span>
          <span class="badge badge-blue">Reports</span>
        </div>
        <div style="margin-top:1rem">
          <button class="btn btn-outline btn-sm">Edit Permissions</button>
        </div>
      </div>

      <div class="card">
        <div class="card-title">Credit Analyst</div>
        <div style="font-size:.8rem;color:var(--muted2);margin-bottom:1rem">Credit assessment and risk analysis</div>
        <div style="display:flex;flex-wrap:wrap;gap:.3rem">
          <span class="badge badge-green">Loans</span>
          <span class="badge badge-green">Customers</span>
          <span class="badge badge-blue">Reports</span>
        </div>
        <div style="margin-top:1rem">
          <button class="btn btn-outline btn-sm">Edit Permissions</button>
        </div>
      </div>

      <div class="card">
        <div class="card-title">Customer Support</div>
        <div style="font-size:.8rem;color:var(--muted2);margin-bottom:1rem">Customer inquiries and support</div>
        <div style="display:flex;flex-wrap:wrap;gap:.3rem">
          <span class="badge badge-green">Customers</span>
          <span class="badge badge-blue">Loans</span>
        </div>
        <div style="margin-top:1rem">
          <button class="btn btn-outline btn-sm">Edit Permissions</button>
        </div>
      </div>
    </div>
  </div>

  <div id="admin-passwords" class="admin-tab">
    <div style="display:flex;justify-content:space-between;align-items:center;margin-bottom:1.25rem">
      <div style="font-size:.9rem;color:var(--muted2)">Manage user passwords and authentication</div>
      <button class="btn btn-green btn-sm" onclick="openModal('modal-reset-password')">🔑 Reset Password</button>
    </div>

    <div class="grid-2">
      <div class="card">
        <div class="card-title">Password Policies</div>
        <div style="font-size:.8rem;color:var(--muted2);margin-bottom:1rem">Current password requirements</div>
        <div style="display:flex;flex-direction:column;gap:.5rem">
          <div style="display:flex;align-items:center;gap:.5rem;font-size:.8rem">
            <span style="color:var(--green)">✓</span> Minimum 8 characters
          </div>
          <div style="display:flex;align-items:center;gap:.5rem;font-size:.8rem">
            <span style="color:var(--green)">✓</span> At least one uppercase letter
          </div>
          <div style="display:flex;align-items:center;gap:.5rem;font-size:.8rem">
            <span style="color:var(--green)">✓</span> At least one number
          </div>
          <div style="display:flex;align-items:center;gap:.5rem;font-size:.8rem">
            <span style="color:var(--green)">✓</span> At least one special character
          </div>
        </div>
        <div style="margin-top:1rem">
          <button class="btn btn-outline btn-sm">Edit Policies</button>
        </div>
      </div>

      <div class="card">
        <div class="card-title">Recent Password Changes</div>
        <div style="font-size:.8rem;color:var(--muted2);margin-bottom:1rem">Last password reset activities</div>
        <div style="display:flex;flex-direction:column;gap:.7rem">
          <div style="display:flex;justify-content:space-between;align-items:center">
            <div>
              <div style="font-size:.8rem;font-weight:500">Rajesh Sharma</div>
              <div style="font-size:.7rem;color:var(--muted2)">Password reset by Admin</div>
            </div>
            <div style="font-size:.7rem;color:var(--muted2)">2 hours ago</div>
          </div>
          <div style="display:flex;justify-content:space-between;align-items:center">
            <div>
              <div style="font-size:.8rem;font-weight:500">Priya Kumar</div>
              <div style="font-size:.7rem;color:var(--muted2)">First login setup</div>
            </div>
            <div style="font-size:.7rem;color:var(--muted2)">1 day ago</div>
          </div>
          <div style="display:flex;justify-content:space-between;align-items:center">
            <div>
              <div style="font-size:.8rem;font-weight:500">Amit Kumar</div>
              <div style="font-size:.7rem;color:var(--muted2)">Password reset by Admin</div>
            </div>
            <div style="font-size:.7rem;color:var(--muted2)">3 days ago</div>
          </div>
        </div>
      </div>
    </div>
  </div>

  <div id="admin-logs" class="admin-tab">
    <div class="card" style="padding:0">
      <div style="padding:1rem 1.4rem;border-bottom:1px solid var(--border)">
        <div style="font-size:.9rem;color:var(--muted2)">Recent system activities</div>
      </div>
      <div style="max-height:400px;overflow-y:auto">
        <div style="padding:1rem 1.4rem;border-bottom:1px solid rgba(255,255,255,.05)">
          <div style="display:flex;justify-content:space-between;margin-bottom:.3rem">
            <span style="font-size:.8rem;font-weight:500">User Login</span>
            <span style="font-size:.7rem;color:var(--muted2)">20 Apr 2026, 10:30 AM</span>
          </div>
          <div style="font-size:.75rem;color:var(--muted)">Admin User logged into the system</div>
        </div>
        <div style="padding:1rem 1.4rem;border-bottom:1px solid rgba(255,255,255,.05)">
          <div style="display:flex;justify-content:space-between;margin-bottom:.3rem">
            <span style="font-size:.8rem;font-weight:500">Loan Approved</span>
            <span style="font-size:.7rem;color:var(--muted2)">19 Apr 2026, 3:45 PM</span>
          </div>
          <div style="font-size:.75rem;color:var(--muted)">Rajesh Sharma approved loan #LN-2853</div>
        </div>
        <div style="padding:1rem 1.4rem;border-bottom:1px solid rgba(255,255,255,.05)">
          <div style="display:flex;justify-content:space-between;margin-bottom:.3rem">
            <span style="font-size:.8rem;font-weight:500">User Created</span>
            <span style="font-size:.7rem;color:var(--muted2)">18 Apr 2026, 9:15 AM</span>
          </div>
          <div style="font-size:.75rem;color:var(--muted)">Admin User created new user: Priya Kumar</div>
        </div>
      </div>
    </div>
  </div>
</div>

<!-- ══ NEW LOAN MODAL ══ -->
<div class="modal-overlay" id="modal-loan">
  <div class="modal">
    <div class="modal-title">
      New Loan Application
      <span class="modal-close" onclick="closeModal('modal-loan')">✕</span>
    </div>
    <div class="form-grid">
      <div class="form-group full"><label>Select Customer</label><select><option>-- Search Customer --</option><option>Rajesh Kumar (CUS-10042)</option><option>Priya Sharma (CUS-10041)</option><option>Amit Patel (CUS-10040)</option></select></div>
      <div class="form-group"><label>Loan Product</label><select><option>Home Loan</option><option>Personal Loan</option><option>Business Loan</option><option>Vehicle Loan</option><option>Education Loan</option></select></div>
      <div class="form-group"><label>Loan Amount (₹)</label><input type="number" placeholder="e.g. 500000"></div>
      <div class="form-group"><label>Tenure (Months)</label><input type="number" placeholder="e.g. 60"></div>
      <div class="form-group"><label>Interest Rate (%)</label><input type="number" placeholder="e.g. 11.5" step="0.1"></div>
      <div class="form-group"><label>Disbursement Date</label><input type="date"></div>
      <div class="form-group"><label>Purpose</label><select><option>Home Purchase</option><option>Business Expansion</option><option>Personal Use</option><option>Vehicle Purchase</option><option>Education</option></select></div>
      <div class="form-group"><label>Processing Fee (₹)</label><input type="number" placeholder="e.g. 5000"></div>
      <div class="form-group full"><label>Notes / Remarks</label><textarea placeholder="Any additional notes..."></textarea></div>
    </div>
    <div style="display:flex;gap:.75rem;justify-content:flex-end;margin-top:1.5rem">
      <button class="btn btn-outline" onclick="closeModal('modal-loan')">Cancel</button>
      <button class="btn btn-green" onclick="submitLoan()">Submit Application</button>
    </div>
  </div>
</div>

<!-- ══ DISBURSE MODAL ══ -->
<div class="modal-overlay" id="modal-disburse">
  <div class="modal">
    <div class="modal-title">
      Process Disbursement
      <span class="modal-close" onclick="closeModal('modal-disburse')">✕</span>
    </div>
    <div style="background:rgba(0,200,150,.06);border:1px solid rgba(0,200,150,.15);border-radius:8px;padding:1rem;margin-bottom:1.25rem;font-size:.83rem">
      <div style="color:var(--green);font-weight:500;margin-bottom:.4rem">Loan #LN-2853 — Priya Sharma</div>
      <div style="color:var(--muted2)">Personal Loan · ₹3,50,000 · 11.5% p.a. · 36 months</div>
    </div>
    <div class="form-grid">
      <div class="form-group"><label>Disbursement Amount (₹)</label><input type="number" value="350000"></div>
      <div class="form-group"><label>Transfer Mode</label><select><option>NEFT</option><option>RTGS</option><option>IMPS</option><option>UPI</option></select></div>
      <div class="form-group"><label>Beneficiary Bank</label><input placeholder="e.g. HDFC Bank"></div>
      <div class="form-group"><label>Account Number</label><input placeholder="Account number"></div>
      <div class="form-group"><label>IFSC Code</label><input placeholder="e.g. HDFC0001234"></div>
      <div class="form-group"><label>Disbursement Date</label><input type="date"></div>
      <div class="form-group full"><label>Remarks</label><textarea placeholder="Disbursement remarks..." rows="2"></textarea></div>
    </div>
    <div style="display:flex;gap:.75rem;justify-content:flex-end;margin-top:1.5rem">
      <button class="btn btn-outline" onclick="closeModal('modal-disburse')">Cancel</button>
      <button class="btn btn-green" onclick="submitDisburse()">Confirm & Disburse</button>
    </div>
  </div>
</div>

<!-- ══ ADD USER MODAL ══ -->
<div class="modal-overlay" id="modal-add-user">
  <div class="modal">
    <div class="modal-title">
      <span id="user-modal-title">Add New User</span>
      <span class="modal-close" onclick="closeModal('modal-add-user')">✕</span>
    </div>
    <div class="form-grid">
      <div class="form-group"><label>Full Name *</label><input id="user-fullname" placeholder="e.g. John Doe"></div>
      <div class="form-group"><label>Email *</label><input id="user-email" type="email" placeholder="john@example.com"></div>
      <div class="form-group"><label>Username *</label><input id="user-username" placeholder="johndoe"></div>
      <div class="form-group"><label>Password *</label><input id="user-password" type="password" placeholder="••••••••"></div>
      <div class="form-group"><label>Role *</label>
        <select id="user-role">
          <option value="">-- Select Role --</option>
          <option>Super Admin</option>
          <option>Loan Officer</option>
          <option>Credit Analyst</option>
          <option>Customer Support</option>
        </select>
      </div>
      <div class="form-group"><label>Department</label><input id="user-department" placeholder="e.g. Operations"></div>
      <div class="form-group"><label>Employer / Organisation</label><input id="user-employer" placeholder="e.g. Scale Finance"></div>
      <div class="form-group"><label>Field Officer</label>
        <select id="user-field-officer">
          <option value="">-- Select Field Officer --</option>
          <option>Rajesh Sharma</option>
          <option>Maya Singh</option>
          <option>Kiran Patel</option>
          <option>Sneha Verma</option>
        </select>
      </div>
      <div class="form-group"><label>Phone</label><input id="user-phone" placeholder="+91 XXXXX XXXXX"></div>
      <div class="form-group"><label>Status</label>
        <select id="user-status">
          <option>Active</option>
          <option>Pending</option>
          <option>Inactive</option>
        </select>
      </div>
      <input type="hidden" id="user-editing-username">
    </div>
    <div id="user-error" style="display:none;background:rgba(239,68,68,.1);border:1px solid rgba(239,68,68,.25);border-radius:8px;padding:.7rem 1rem;font-size:.8rem;color:var(--red);margin-bottom:1rem"></div>
    <div style="display:flex;gap:.75rem;justify-content:flex-end">
      <button class="btn btn-outline" onclick="closeModal('modal-add-user');resetUserModal()">Cancel</button>
      <button class="btn btn-green" id="user-modal-action" onclick="createUser()">Create User</button>
    </div>
  </div>
</div>

<!-- ══ ADD ROLE MODAL ══ -->
<div class="modal-overlay" id="modal-add-role">
  <div class="modal">
    <div class="modal-title">
      Add New Role
      <span class="modal-close" onclick="closeModal('modal-add-role')">✕</span>
    </div>
    <div class="form-grid">
      <div class="form-group full"><label>Role Name *</label><input id="role-name" placeholder="e.g. Loan Officer"></div>
      <div class="form-group full"><label>Description</label><textarea id="role-description" rows="2" placeholder="Role description and responsibilities"></textarea></div>
    </div>
    <div style="margin-bottom:1rem">
      <div style="font-size:.8rem;color:var(--muted2);margin-bottom:.5rem">Permissions</div>
      <div style="display:grid;grid-template-columns:repeat(2,1fr);gap:.5rem">
        <label style="display:flex;align-items:center;gap:.5rem;font-size:.8rem">
          <input type="checkbox" id="perm-users"> Users Management
        </label>
        <label style="display:flex;align-items:center;gap:.5rem;font-size:.8rem">
          <input type="checkbox" id="perm-loans"> Loan Applications
        </label>
        <label style="display:flex;align-items:center;gap:.5rem;font-size:.8rem">
          <input type="checkbox" id="perm-customers"> Customer Management
        </label>
        <label style="display:flex;align-items:center;gap:.5rem;font-size:.8rem">
          <input type="checkbox" id="perm-reports"> Reports & Analytics
        </label>
        <label style="display:flex;align-items:center;gap:.5rem;font-size:.8rem">
          <input type="checkbox" id="perm-settings"> System Settings
        </label>
        <label style="display:flex;align-items:center;gap:.5rem;font-size:.8rem">
          <input type="checkbox" id="perm-admin"> Administration
        </label>
      </div>
    </div>
    <div style="display:flex;gap:.75rem;justify-content:flex-end">
      <button class="btn btn-outline" onclick="closeModal('modal-add-role')">Cancel</button>
      <button class="btn btn-green" onclick="createRole()">Create Role</button>
    </div>
  </div>
</div>

<!-- ══ LOGIN MODAL ══ -->
<div class="modal-overlay" id="modal-login" style="display:flex">
  <div class="modal login-modal">
    <div class="login-header">
      <div>
        <div class="login-brand">◈</div>
        <div class="login-title">SCALE FINANCE</div>
        <div class="login-subtitle">Secure Loan Management System</div>
      </div>
      <div class="login-badge">Admin Access</div>
    </div>
    <div class="login-intro">
      Please sign in to continue. Your credentials are private and will not be displayed on screen.
    </div>
    <div class="form-grid" style="gap:1.5rem">
      <div class="form-group full"><label>Username</label><input id="login-username" placeholder="Enter username"></div>
      <div class="form-group full"><label>Password</label><input id="login-password" type="password" placeholder="Enter password"></div>
    </div>
    <div id="login-error" style="display:none;background:rgba(239,68,68,.1);border:1px solid rgba(239,68,68,.25);border-radius:8px;padding:.7rem 1rem;font-size:.8rem;color:var(--red);margin:1.5rem 0 0 0"></div>
    <button class="btn btn-green" style="width:100%;margin-top:1.5rem" onclick="loginUser()">Login</button>
  </div>
</div>

<!-- ══ ADD PRODUCT MODAL ══ -->
<div class="modal-overlay" id="modal-add-product">
  <div class="modal">
    <div class="modal-title">
      Add Loan Product
      <span class="modal-close" onclick="closeModal('modal-add-product')">✕</span>
    </div>
    <div class="form-grid">
      <div class="form-group full"><label>Product Name *</label><input id="product-name" placeholder="e.g. Personal Loan"></div>
      <div class="form-group full"><label>Description</label><textarea id="product-description" rows="2" placeholder="Short product summary"></textarea></div>
      <div class="form-group"><label>Interest Rate (%)</label><input id="product-rate" type="number" placeholder="e.g. 11.5" step="0.1"></div>
      <div class="form-group"><label>Min Amount (₹)</label><input id="product-min-amount" type="number" placeholder="e.g. 50000"></div>
      <div class="form-group"><label>Max Amount (₹)</label><input id="product-max-amount" type="number" placeholder="e.g. 2500000"></div>
      <div class="form-group"><label>Tenure</label><input id="product-tenure" placeholder="e.g. 1 – 5 Years"></div>
      <div class="form-group"><label>Processing Fee</label><input id="product-fee" placeholder="e.g. 1% – 2%"></div>
      <div class="form-group"><label>Minimum CIBIL</label><input id="product-cibil" placeholder="e.g. 680"></div>
      <div class="form-group"><label>Disbursement Mode</label>
        <select id="product-disbursement">
          <option value="">-- Select Mode --</option>
          <option>NEFT</option>
          <option>RTGS</option>
          <option>IMPS</option>
          <option>Cash</option>
          <option>Cheque</option>
        </select>
      </div>
      <div class="form-group"><label>Status</label>
        <select id="product-status">
          <option>Active</option>
          <option>Inactive</option>
        </select>
      </div>
    </div>
    <div style="margin:1rem 0">
      <div style="font-size:.8rem;color:var(--muted2);margin-bottom:.5rem">Assignable Roles</div>
      <div style="display:grid;grid-template-columns:repeat(2,1fr);gap:.5rem">
        <label style="display:flex;align-items:center;gap:.5rem;font-size:.8rem"><input type="checkbox" id="role-assign-superadmin"> Super Admin</label>
        <label style="display:flex;align-items:center;gap:.5rem;font-size:.8rem"><input type="checkbox" id="role-assign-loanofficer"> Loan Officer</label>
        <label style="display:flex;align-items:center;gap:.5rem;font-size:.8rem"><input type="checkbox" id="role-assign-analyst"> Credit Analyst</label>
        <label style="display:flex;align-items:center;gap:.5rem;font-size:.8rem"><input type="checkbox" id="role-assign-support"> Customer Support</label>
      </div>
    </div>
    <div style="display:flex;gap:.75rem;justify-content:flex-end">
      <button class="btn btn-outline" onclick="closeModal('modal-add-product')">Cancel</button>
      <button class="btn btn-green" onclick="createProduct()">Create Product</button>
    </div>
  </div>
</div>

<!-- ══ RESET PASSWORD MODAL ══ -->
<div class="modal-overlay" id="modal-reset-password">
  <div class="modal">
    <div class="modal-title">
      Reset User Password
      <span class="modal-close" onclick="closeModal('modal-reset-password')">✕</span>
    </div>
    <div class="form-grid">
      <div class="form-group full"><label>Select User *</label>
        <select id="reset-user-select">
          <option value="">-- Select User --</option>
          <option value="admin">Admin User (Super Admin)</option>
          <option value="rajesh">Rajesh Sharma (Loan Officer)</option>
          <option value="priya">Priya Kumar (Credit Analyst)</option>
          <option value="amit">Amit Kumar (Loan Officer)</option>
        </select>
      </div>
      <div class="form-group full"><label>New Password *</label><input id="reset-new-password" type="password" placeholder="Enter new password"></div>
      <div class="form-group full"><label>Confirm Password *</label><input id="reset-confirm-password" type="password" placeholder="Confirm new password"></div>
      <div class="form-group full">
        <label style="display:flex;align-items:center;gap:.5rem">
          <input type="checkbox" id="reset-force-change"> Force password change on next login
        </label>
      </div>
    </div>
    <div id="reset-error" style="display:none;background:rgba(239,68,68,.1);border:1px solid rgba(239,68,68,.25);border-radius:8px;padding:.7rem 1rem;font-size:.8rem;color:var(--red);margin-bottom:1rem"></div>
    <div style="display:flex;gap:.75rem;justify-content:flex-end">
      <button class="btn btn-outline" onclick="closeModal('modal-reset-password')">Cancel</button>
      <button class="btn btn-green" onclick="resetPassword()">Reset Password</button>
    </div>
  </div>
</div>

<!-- ══ ASSIGN USER MODAL ══ -->
<div class="modal-overlay" id="modal-assign-user">
  <div class="modal">
    <div class="modal-title">
      Assign User Role & Permissions
      <span class="modal-close" onclick="closeModal('modal-assign-user')">✕</span>
    </div>
    <div id="assign-user-info" style="margin-bottom:1.5rem;padding:1rem;background:var(--card2);border-radius:8px">
      <!-- User info will be populated by JavaScript -->
    </div>
    <div class="form-grid">
      <div class="form-group full"><label>Current Role</label><input id="assign-current-role" readonly></div>
      <div class="form-group full"><label>Assign New Role *</label>
        <select id="assign-new-role">
          <option value="">-- Select New Role --</option>
          <option>Super Admin</option>
          <option>Loan Officer</option>
          <option>Credit Analyst</option>
          <option>Customer Support</option>
        </select>
      </div>
      <div class="form-group full"><label>Department</label><input id="assign-department" placeholder="e.g. Operations, IT, Risk"></div>
      <div class="form-group full"><label>Status</label>
        <select id="assign-status">
          <option>Active</option>
          <option>Inactive</option>
          <option>Pending</option>
        </select>
      </div>
    </div>
    <div id="assign-error" style="display:none;background:rgba(239,68,68,.1);border:1px solid rgba(239,68,68,.25);border-radius:8px;padding:.7rem 1rem;font-size:.8rem;color:var(--red);margin-bottom:1rem"></div>
    <div style="display:flex;gap:.75rem;justify-content:flex-end">
      <button class="btn btn-outline" onclick="closeModal('modal-assign-user')">Cancel</button>
      <button class="btn btn-green" onclick="updateUserAssignment()">Update Assignment</button>
    </div>
  </div>
</div>

<!-- ══ DELETE USER CONFIRMATION MODAL ══ -->
<div class="modal-overlay" id="modal-delete-user">
  <div class="modal" style="max-width:450px">
    <div class="modal-title">
      Confirm User Deletion
      <span class="modal-close" onclick="closeModal('modal-delete-user')">✕</span>
    </div>
    <div style="text-align:center;padding:1.5rem 0">
      <div style="font-size:3rem;margin-bottom:1rem">⚠️</div>
      <div style="font-size:1.1rem;font-weight:600;margin-bottom:.5rem">Delete User Account</div>
      <div style="font-size:.9rem;color:var(--muted2);margin-bottom:1.5rem">
        Are you sure you want to delete <strong id="delete-user-name"></strong>? This action cannot be undone.
      </div>
      <div style="background:rgba(239,68,68,.1);border:1px solid rgba(239,68,68,.25);border-radius:8px;padding:1rem;margin-bottom:1.5rem">
        <div style="font-size:.8rem;color:var(--red);font-weight:500;margin-bottom:.5rem">This will permanently delete:</div>
        <ul style="font-size:.8rem;color:var(--muted);text-align:left;margin:0;padding-left:1rem">
          <li>User account and login credentials</li>
          <li>All user permissions and role assignments</li>
          <li>Activity logs and audit trail</li>
          <li>Associated data and preferences</li>
        </ul>
      </div>
      <div style="display:flex;gap:.75rem;justify-content:center">
        <button class="btn btn-outline" onclick="closeModal('modal-delete-user')">Cancel</button>
        <button class="btn btn-red" onclick="confirmDeleteUser()">Delete User</button>
      </div>
    </div>
  </div>
</div>

<!-- ══ ADD CUSTOMER MODAL ══ -->
<div class="modal-overlay" id="modal-customer">
  <div class="modal" style="max-width:620px">
    <div class="modal-title">
      Add New Customer
      <span class="modal-close" onclick="closeModal('modal-customer')">✕</span>
    </div>

    <div style="font-size:.72rem;letter-spacing:.1em;text-transform:uppercase;color:var(--green);margin-bottom:.8rem">Personal Details</div>
    <div class="form-grid" style="margin-bottom:1.2rem">
      <div class="form-group"><label>First Name *</label><input id="cust-fname" placeholder="e.g. Rajesh"></div>
      <div class="form-group"><label>Last Name *</label><input id="cust-lname" placeholder="e.g. Kumar"></div>
      <div class="form-group"><label>Date of Birth *</label><input id="cust-dob" type="date"></div>
      <div class="form-group"><label>Gender</label>
        <select id="cust-gender"><option value="">-- Select --</option><option>Male</option><option>Female</option><option>Other</option></select>
      </div>
      <div class="form-group"><label>Mobile Number *</label><input id="cust-mobile" placeholder="+91 XXXXX XXXXX" maxlength="15"></div>
      <div class="form-group"><label>Email Address</label><input id="cust-email" type="email" placeholder="email@example.com"></div>
    </div>

    <div style="font-size:.72rem;letter-spacing:.1em;text-transform:uppercase;color:var(--green);margin-bottom:.8rem">KYC & Identity</div>
    <div class="form-grid" style="margin-bottom:1.2rem">
      <div class="form-group"><label>PAN Number *</label><input id="cust-pan" placeholder="ABCDE1234F" maxlength="10" style="text-transform:uppercase"></div>
      <div class="form-group"><label>Aadhaar Number *</label><input id="cust-aadhaar" placeholder="XXXX XXXX XXXX" maxlength="14"></div>
      <div class="form-group"><label>KYC Status</label>
        <select id="cust-kyc"><option>Pending</option><option>Verified</option><option>Rejected</option></select>
      </div>
      <div class="form-group"><label>CIBIL Score</label><input id="cust-cibil" type="number" placeholder="e.g. 750" min="300" max="900"></div>
    </div>

    <div style="font-size:.72rem;letter-spacing:.1em;text-transform:uppercase;color:var(--green);margin-bottom:.8rem">Address</div>
    <div class="form-grid" style="margin-bottom:1.2rem">
      <div class="form-group full"><label>Street Address *</label><input id="cust-addr" placeholder="House No., Street, Area"></div>
      <div class="form-group"><label>City *</label><input id="cust-city" placeholder="e.g. Mumbai"></div>
      <div class="form-group"><label>State *</label>
        <select id="cust-state">
          <option value="">-- Select State --</option>
          <option>Andhra Pradesh</option><option>Bihar</option><option>Delhi</option>
          <option>Gujarat</option><option>Karnataka</option><option>Kerala</option>
          <option>Madhya Pradesh</option><option>Maharashtra</option><option>Punjab</option>
          <option>Rajasthan</option><option>Tamil Nadu</option><option>Telangana</option>
          <option>Uttar Pradesh</option><option>West Bengal</option>
        </select>
      </div>
      <div class="form-group"><label>PIN Code *</label><input id="cust-pin" placeholder="e.g. 400001" maxlength="6"></div>
    </div>

    <div style="font-size:.72rem;letter-spacing:.1em;text-transform:uppercase;color:var(--green);margin-bottom:.8rem">Financial Details</div>
    <div class="form-grid" style="margin-bottom:1.5rem">
      <div class="form-group"><label>Employment Type</label>
        <select id="cust-emptype"><option>Salaried</option><option>Self-Employed</option><option>Business Owner</option><option>Retired</option><option>Other</option></select>
      </div>
      <div class="form-group"><label>Monthly Income (₹)</label><input id="cust-income" type="number" placeholder="e.g. 75000"></div>
      <div class="form-group"><label>Employer / Business Name</label><input id="cust-employer" placeholder="e.g. Infosys Ltd"></div>
      <div class="form-group"><label>Bank Account Number</label><input id="cust-bank" placeholder="Account number"></div>
    </div>

    <div id="cust-error" style="display:none;background:rgba(239,68,68,.1);border:1px solid rgba(239,68,68,.25);border-radius:8px;padding:.7rem 1rem;font-size:.8rem;color:var(--red);margin-bottom:1rem"></div>

    <div style="display:flex;gap:.75rem;justify-content:flex-end">
      <button class="btn btn-outline" onclick="closeModal('modal-customer')">Cancel</button>
      <button class="btn btn-green" onclick="submitCustomer()">Save Customer</button>
    </div>
  </div>
</div>

<!-- ══ LOAN DETAILS MODAL ══ -->
<div class="modal-overlay" id="modal-loan-details">
  <div class="modal">
    <div class="modal-title">
      Loan Details
      <span class="modal-close" onclick="closeModal('modal-loan-details')">✕</span>
    </div>
    <div id="loan-details-content">
      <!-- Content will be populated by JS -->
    </div>
  </div>
</div>

<!-- ══ APPLICATION DETAILS MODAL ══ -->
<div class="modal-overlay" id="modal-application-details">
  <div class="modal">
    <div class="modal-title">
      Application Details
      <span class="modal-close" onclick="closeModal('modal-application-details')">✕</span>
    </div>
    <div id="application-details-content">
      <!-- Content will be populated by JS -->
    </div>
  </div>
</div>

<!-- SUMMARY REPORT MODAL -->
<div class="modal-overlay" id="modal-summary-report">
  <div class="modal">
    <div class="modal-title">
      LMS Summary Report
      <span class="modal-close" onclick="closeModal('modal-summary-report')">✕</span>
    </div>
    <div id="summary-report-body" style="font-size:.9rem;color:var(--muted2);line-height:1.6"></div>
    <div style="display:flex;gap:.75rem;justify-content:flex-end;margin-top:1.5rem">
      <button class="btn btn-outline" onclick="closeModal('modal-summary-report')">Close</button>
    </div>
  </div>
</div>

<!-- NOTIFICATION -->
<div class="notif" id="notif">✓ <span id="notif-text">Done!</span></div>

<script>
// ── NAVIGATION ──
function navigate(page, el) {
  if (window.currentUserRole && !window.canAccessPage(page)) {
    showNotif('You do not have permission to access this page.', 'error');
    return;
  }

  const target = document.getElementById('page-' + page);
  if (!target) return;

  document.querySelectorAll('.page').forEach(p => p.classList.remove('active'));
  document.querySelectorAll('.nav-item').forEach(n => n.classList.remove('active'));
  target.classList.add('active');
  if (el) el.classList.add('active');

  const titles = {
    dashboard:'Dashboard', applications:'Loan Applications',
    disbursements:'Disbursements', repayments:'Repayments',
    customers:'Customers', products:'Loan Products',
    reports:'Reports', 'demand-collection':'Demand vs Collection', import:'Import Data', settings:'Settings', admin:'User Management'
  };
  document.getElementById('page-title').textContent = titles[page] || page;
}

// ── MODALS ──
function openModal(id) {
  document.getElementById(id || 'modal-loan').classList.add('open');
}
function openDisburse() {
  document.getElementById('modal-disburse').classList.add('open');
}
function closeModal(id) {
  document.getElementById(id).classList.remove('open');
}

// ── SUBMIT CUSTOMER ──
let custIdCounter = 10043;
function submitCustomer() {
  const fname = document.getElementById('cust-fname').value.trim();
  const lname = document.getElementById('cust-lname').value.trim();
  const mobile = document.getElementById('cust-mobile').value.trim();
  const pan = document.getElementById('cust-pan').value.trim();
  const aadhaar = document.getElementById('cust-aadhaar').value.trim();
  const addr = document.getElementById('cust-addr').value.trim();
  const city = document.getElementById('cust-city').value.trim();
  const pin = document.getElementById('cust-pin').value.trim();
  const errBox = document.getElementById('cust-error');

  const errors = [];
  if (!fname) errors.push('First Name is required.');
  if (!lname) errors.push('Last Name is required.');
  if (!mobile || mobile.replace(/\D/g,'').length < 10) errors.push('Valid Mobile Number is required.');
  if (!pan || pan.length !== 10) errors.push('Valid PAN Number (10 characters) is required.');
  if (!aadhaar || aadhaar.replace(/\D/g,'').length !== 12) errors.push('Valid 12-digit Aadhaar Number is required.');
  if (!addr) errors.push('Street Address is required.');
  if (!city) errors.push('City is required.');
  if (!pin || pin.length !== 6) errors.push('Valid 6-digit PIN Code is required.');

  if (errors.length) {
    errBox.style.display = 'block';
    errBox.innerHTML = errors.map(e => '• ' + e).join('<br>');
    return;
  }
  errBox.style.display = 'none';

  const kyc = document.getElementById('cust-kyc').value;
  const cibil = document.getElementById('cust-cibil').value;
  const initials = (fname[0] + lname[0]).toUpperCase();
  const colors = [
    'linear-gradient(135deg,#00C896,#3B82F6)',
    'linear-gradient(135deg,#F59E0B,#EF4444)',
    'linear-gradient(135deg,#8B5CF6,#EC4899)',
    'linear-gradient(135deg,#00C896,#8B5CF6)',
    'linear-gradient(135deg,#F59E0B,#3B82F6)'
  ];
  const color = colors[custIdCounter % colors.length];
  const kycBadge = kyc === 'Verified' ? 'badge-green' : kyc === 'Rejected' ? 'badge-red' : 'badge-gold';
  const cibilColor = cibil >= 750 ? 'var(--green)' : cibil >= 650 ? 'var(--gold)' : 'var(--red)';
  const custId = 'CUS-' + custIdCounter++;

  const tbody = document.querySelector('#page-customers .card table tbody');
  const row = document.createElement('tr');
  row.innerHTML = `
    <td><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:${color}">${initials}</div>${fname} ${lname}</div></td>
    <td style="font-family:var(--mono);font-size:.78rem;color:var(--muted2)">${custId}</td>
    <td style="color:var(--muted2)">${mobile}</td>
    <td><span class="badge ${kycBadge}">${kyc}</span></td>
    <td>0</td>
    <td>—</td>
    <td><span style="color:${cibilColor}">${cibil || '—'}</span></td>
    <td><button class="btn btn-outline btn-sm">View</button></td>
  `;
  tbody.prepend(row);

  // Reset form
  ['cust-fname','cust-lname','cust-dob','cust-mobile','cust-email','cust-pan',
   'cust-aadhaar','cust-cibil','cust-addr','cust-city','cust-pin','cust-income',
   'cust-employer','cust-bank'].forEach(id => document.getElementById(id).value = '');
  document.getElementById('cust-gender').selectedIndex = 0;
  document.getElementById('cust-state').selectedIndex = 0;

  closeModal('modal-customer');
  showNotif('Customer ' + fname + ' ' + lname + ' added! ID: ' + custId);
}

// ── FORM SUBMIT ──
function submitLoan() {
  closeModal('modal-loan');
  showNotif('Application submitted successfully!');
}
function submitDisburse() {
  closeModal('modal-disburse');
  showNotif('Disbursement processed! Ref: DSB-8813');
}

function testDatabaseConnection() {
  // Simulate database connection test
  showNotif('Database connection successful!');
}

function importCustomers(data) {
  const savedCount = saveImportedCustomers(data);
  if (savedCount > 0) {
    updateCustomersTable();
  }
  document.getElementById('import-status').textContent = `Imported ${savedCount} customers`;
  setTimeout(() => document.getElementById('import-status').textContent = '', 5000);
}

function viewLoanDetails(loanId) {
  // Load data from both hardcoded and imported sources
  const hardcodedLoanData = {
    '#LN-2801': {
      borrower: 'Mohit Jain',
      product: 'Personal Loan',
      amount: '₹5,00,000',
      rate: '11.5% p.a.',
      tenure: '36 months',
      emi: '₹16,500',
      disbursed: '15 Mar 2026',
      status: 'Active',
      outstanding: '₹22,400'
    },
    '#LN-2790': {
      borrower: 'Kiran Bhat',
      product: 'Home Loan',
      amount: '₹25,00,000',
      rate: '8.5% p.a.',
      tenure: '240 months',
      emi: '₹18,600',
      disbursed: '10 Feb 2026',
      status: 'Active',
      outstanding: '₹18,600'
    },
    '#LN-2785': {
      borrower: 'Anup Mehta',
      product: 'Business Loan',
      amount: '₹10,00,000',
      rate: '13.0% p.a.',
      tenure: '60 months',
      emi: '₹35,200',
      disbursed: '05 Jan 2026',
      status: 'Active',
      outstanding: '₹0'
    },
    '#LN-2772': {
      borrower: 'Shalini Nair',
      product: 'Vehicle Loan',
      amount: '₹8,00,000',
      rate: '9.25% p.a.',
      tenure: '72 months',
      emi: '₹12,800',
      disbursed: '20 Dec 2025',
      status: 'Active',
      outstanding: '₹12,800'
    },
    '#LN-2768': {
      borrower: 'Ramesh Iyer',
      product: 'Education Loan',
      amount: '₹15,00,000',
      rate: '10.0% p.a.',
      tenure: '120 months',
      emi: '₹28,500',
      disbursed: '15 Nov 2025',
      status: 'Active',
      outstanding: '₹28,500'
    }
  };
  
  const importedLoanData = loadFromDatabase('loans');
  const loanData = {...hardcodedLoanData, ...importedLoanData};

  const data = loanData[loanId] || {
    borrower: 'Unknown',
    product: 'Unknown',
    amount: '—',
    rate: '—',
    tenure: '—',
    emi: '—',
    disbursed: '—',
    status: 'Unknown',
    outstanding: '—'
  };

  const content = `
    <div style="margin-bottom:1.5rem">
      <div style="font-size:1.1rem;font-weight:600;margin-bottom:.5rem">Loan ID: ${loanId}</div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:1rem">
        <div><strong>Borrower:</strong> ${data.borrower}</div>
        <div><strong>Product:</strong> ${data.product}</div>
        <div><strong>Loan Amount:</strong> ${data.amount}</div>
        <div><strong>Interest Rate:</strong> ${data.rate}</div>
        <div><strong>Tenure:</strong> ${data.tenure}</div>
        <div><strong>EMI Amount:</strong> ${data.emi}</div>
        <div><strong>Disbursement Date:</strong> ${data.disbursed}</div>
        <div><strong>Current Status:</strong> ${data.status}</div>
        <div><strong>Outstanding Balance:</strong> ${data.outstanding}</div>
      </div>
    </div>
    <div style="font-size:.9rem;color:var(--muted2);margin-bottom:1rem">Recent EMI History</div>
    <div style="max-height:250px;overflow-y:auto">
      <table style="width:100%;font-size:.8rem;border-collapse:collapse">
        <thead>
          <tr style="border-bottom:1px solid var(--border)">
            <th style="padding:.5rem;text-align:left">Due Date</th>
            <th style="padding:.5rem;text-align:left">Amount</th>
            <th style="padding:.5rem;text-align:left">Status</th>
            <th style="padding:.5rem;text-align:left">Paid Date</th>
          </tr>
        </thead>
        <tbody>
          <tr style="border-bottom:1px solid rgba(255,255,255,.05)">
            <td style="padding:.5rem">15 Apr 2026</td>
            <td style="padding:.5rem">${data.emi}</td>
            <td style="padding:.5rem;color:var(--red)">Overdue</td>
            <td style="padding:.5rem">—</td>
          </tr>
          <tr style="border-bottom:1px solid rgba(255,255,255,.05)">
            <td style="padding:.5rem">15 Mar 2026</td>
            <td style="padding:.5rem">${data.emi}</td>
            <td style="padding:.5rem;color:var(--green)">Paid</td>
            <td style="padding:.5rem">14 Mar 2026</td>
          </tr>
          <tr style="border-bottom:1px solid rgba(255,255,255,.05)">
            <td style="padding:.5rem">15 Feb 2026</td>
            <td style="padding:.5rem">${data.emi}</td>
            <td style="padding:.5rem;color:var(--green)">Paid</td>
            <td style="padding:.5rem">12 Feb 2026</td>
          </tr>
        </tbody>
      </table>
    </div>
  `;

  document.getElementById('loan-details-content').innerHTML = content;
  openModal('modal-loan-details');
}

function viewApplicationDetails(appId) {
  // Load data from both hardcoded and imported sources
  const hardcodedAppData = {
    '#LN-2854': {
      applicant: 'Rajesh Kumar',
      product: 'Home Loan',
      amount: '₹45,00,000',
      appliedOn: '20 Apr 2026',
      cibil: '642',
      status: 'Pending',
      purpose: 'Home Purchase',
      tenure: '240 months',
      income: '₹12,00,000',
      employer: 'TCS Ltd',
      address: '123 MG Road, Bangalore - 560001'
    },
    '#LN-2853': {
      applicant: 'Priya Sharma',
      product: 'Personal Loan',
      amount: '₹3,50,000',
      appliedOn: '19 Apr 2026',
      cibil: '768',
      status: 'Approved',
      purpose: 'Medical Expenses',
      tenure: '36 months',
      income: '₹8,50,000',
      employer: 'Infosys',
      address: '456 Brigade Road, Bangalore - 560025'
    },
    '#LN-2852': {
      applicant: 'Amit Patel',
      product: 'Business Loan',
      amount: '₹12,00,000',
      appliedOn: '19 Apr 2026',
      cibil: '710',
      status: 'In Review',
      purpose: 'Business Expansion',
      tenure: '60 months',
      income: '₹15,00,000',
      employer: 'Self-Employed',
      address: '789 Commercial Street, Ahmedabad - 380001'
    },
    '#LN-2851': {
      applicant: 'Sunita Verma',
      product: 'Vehicle Loan',
      amount: '₹8,00,000',
      appliedOn: '18 Apr 2026',
      cibil: '755',
      status: 'Approved',
      purpose: 'Car Purchase',
      tenure: '72 months',
      income: '₹6,00,000',
      employer: 'Wipro',
      address: '321 Residency Road, Chennai - 600001'
    },
    '#LN-2850': {
      applicant: 'Vikram Singh',
      product: 'Education Loan',
      amount: '₹6,50,000',
      appliedOn: '18 Apr 2026',
      cibil: '598',
      status: 'Rejected',
      purpose: 'Higher Education',
      tenure: '120 months',
      income: '₹4,50,000',
      employer: 'Student',
      address: '654 University Road, Delhi - 110001'
    },
    '#LN-2849': {
      applicant: 'Deepika Rao',
      product: 'Home Loan',
      amount: '₹32,00,000',
      appliedOn: '17 Apr 2026',
      cibil: '782',
      status: 'Approved',
      purpose: 'Home Construction',
      tenure: '240 months',
      income: '₹18,00,000',
      employer: 'Accenture',
      address: '987 Palm Grove, Hyderabad - 500001'
    },
    '#LN-2848': {
      applicant: 'Mohit Jain',
      product: 'Personal Loan',
      amount: '₹2,00,000',
      appliedOn: '17 Apr 2026',
      cibil: '690',
      status: 'In Review',
      purpose: 'Home Renovation',
      tenure: '24 months',
      income: '₹5,50,000',
      employer: 'HCL',
      address: '147 MG Road, Pune - 411001'
    },
    '#LN-2847': {
      applicant: 'Anita Desai',
      product: 'Business Loan',
      amount: '₹25,00,000',
      appliedOn: '16 Apr 2026',
      cibil: '741',
      status: 'Disbursed',
      purpose: 'Equipment Purchase',
      tenure: '84 months',
      income: '₹22,00,000',
      employer: 'Manufacturing Business',
      address: '258 Industrial Area, Surat - 395001'
    }
  };
  
  const importedAppData = loadFromDatabase('applications');
  const appData = {...hardcodedAppData, ...importedAppData};

  const data = appData[appId] || {
    applicant: 'Unknown',
    product: 'Unknown',
    amount: '—',
    appliedOn: '—',
    cibil: '—',
    status: 'Unknown',
    purpose: '—',
    tenure: '—',
    income: '—',
    employer: '—',
    address: '—'
  };

  const content = `
    <div style="margin-bottom:1.5rem">
      <div style="font-size:1.1rem;font-weight:600;margin-bottom:.5rem">Application ID: ${appId}</div>
      <div style="display:grid;grid-template-columns:1fr 1fr;gap:1rem">
        <div><strong>Applicant:</strong> ${data.applicant}</div>
        <div><strong>Product:</strong> ${data.product}</div>
        <div><strong>Loan Amount:</strong> ${data.amount}</div>
        <div><strong>Applied On:</strong> ${data.appliedOn}</div>
        <div><strong>CIBIL Score:</strong> ${data.cibil}</div>
        <div><strong>Status:</strong> ${data.status}</div>
        <div><strong>Purpose:</strong> ${data.purpose}</div>
        <div><strong>Tenure:</strong> ${data.tenure}</div>
        <div><strong>Monthly Income:</strong> ${data.income}</div>
        <div><strong>Employer:</strong> ${data.employer}</div>
      </div>
      <div style="margin-top:1rem"><strong>Address:</strong> ${data.address}</div>
    </div>
    <div style="font-size:.9rem;color:var(--muted2);margin-bottom:1rem">Application Documents</div>
    <div style="display:grid;grid-template-columns:repeat(2,1fr);gap:.5rem;margin-bottom:1.5rem">
      <div style="background:var(--card2);border:1px solid var(--border);border-radius:6px;padding:.8rem;text-align:center">
        <div style="font-size:1.2rem;margin-bottom:.3rem">📄</div>
        <div style="font-size:.8rem">ID Proof</div>
        <div style="font-size:.7rem;color:var(--green);margin-top:.2rem">Verified</div>
      </div>
      <div style="background:var(--card2);border:1px solid var(--border);border-radius:6px;padding:.8rem;text-align:center">
        <div style="font-size:1.2rem;margin-bottom:.3rem">🏠</div>
        <div style="font-size:.8rem">Address Proof</div>
        <div style="font-size:.7rem;color:var(--green);margin-top:.2rem">Verified</div>
      </div>
      <div style="background:var(--card2);border:1px solid var(--border);border-radius:6px;padding:.8rem;text-align:center">
        <div style="font-size:1.2rem;margin-bottom:.3rem">💰</div>
        <div style="font-size:.8rem">Income Proof</div>
        <div style="font-size:.7rem;color:var(--green);margin-top:.2rem">Verified</div>
      </div>
      <div style="background:var(--card2);border:1px solid var(--border);border-radius:6px;padding:.8rem;text-align:center">
        <div style="font-size:1.2rem;margin-bottom:.3rem">📊</div>
        <div style="font-size:.8rem">CIBIL Report</div>
        <div style="font-size:.7rem;color:${data.cibil >= 750 ? 'var(--green)' : data.cibil >= 650 ? 'var(--gold)' : 'var(--red)'};margin-top:.2rem">${data.cibil}</div>
      </div>
    </div>

    <div style="font-size:.9rem;color:var(--muted2);margin-bottom:1rem">Uploaded KYC Documents</div>
    <div style="font-size:.9rem;color:var(--muted2);margin-bottom:1rem">Uploaded KYC Documents</div>
    <div id="uploaded-kyc-${appId.replace('#', '')}" style="margin-bottom:1.5rem">
      <div style="display:grid;grid-template-columns:1fr;gap:.5rem">
        <div style="background:var(--card2);border:1px solid var(--border);border-radius:6px;padding:.8rem;display:flex;justify-content:space-between;align-items:center">
          <div style="display:flex;align-items:center;gap:.5rem">
            <div style="font-size:1.1rem">📄</div>
            <div>
              <div style="font-size:.8rem;font-weight:500">Aadhaar Card</div>
              <div style="font-size:.7rem;color:var(--muted2)">ID Proof • Uploaded on 15 Apr 2026</div>
            </div>
          </div>
          <div style="display:flex;gap:.3rem">
            <button class="btn btn-outline btn-sm" onclick="viewDocument('${appId}', 'Aadhaar Card')">👁 View</button>
            <button class="btn btn-outline btn-sm" onclick="downloadDocument('${appId}', 'Aadhaar Card')">⬇ Download</button>
          </div>
        </div>
        <div style="background:var(--card2);border:1px solid var(--border);border-radius:6px;padding:.8rem;display:flex;justify-content:space-between;align-items:center">
          <div style="display:flex;align-items:center;gap:.5rem">
            <div style="font-size:1.1rem">🏠</div>
            <div>
              <div style="font-size:.8rem;font-weight:500">Utility Bill</div>
              <div style="font-size:.7rem;color:var(--muted2)">Address Proof • Uploaded on 15 Apr 2026</div>
            </div>
          </div>
          <div style="display:flex;gap:.3rem">
            <button class="btn btn-outline btn-sm" onclick="viewDocument('${appId}', 'Utility Bill')">👁 View</button>
            <button class="btn btn-outline btn-sm" onclick="downloadDocument('${appId}', 'Utility Bill')">⬇ Download</button>
          </div>
        </div>
        <div style="background:var(--card2);border:1px solid var(--border);border-radius:6px;padding:.8rem;display:flex;justify-content:space-between;align-items:center">
          <div style="display:flex;align-items:center;gap:.5rem">
            <div style="font-size:1.1rem">💰</div>
            <div>
              <div style="font-size:.8rem;font-weight:500">Salary Slip</div>
              <div style="font-size:.7rem;color:var(--muted2)">Income Proof • Uploaded on 16 Apr 2026</div>
            </div>
          </div>
          <div style="display:flex;gap:.3rem">
            <button class="btn btn-outline btn-sm" onclick="viewDocument('${appId}', 'Salary Slip')">👁 View</button>
            <button class="btn btn-outline btn-sm" onclick="downloadDocument('${appId}', 'Salary Slip')">⬇ Download</button>
          </div>
        </div>
      </div>
    </div>

    <div style="font-size:.9rem;color:var(--muted2);margin-bottom:1rem">KYC Document Upload</div>
    <div style="background:var(--card2);border:1px solid var(--border);border-radius:8px;padding:1rem;margin-bottom:1.5rem">
      <div style="display:grid;grid-template-columns:1fr auto;gap:1rem;margin-bottom:1rem">
        <div>
          <label style="font-size:.8rem;color:var(--muted2)">Upload Document</label>
          <input type="file" id="kyc-file-${appId.replace('#', '')}" accept=".pdf,.jpg,.jpeg,.png" style="margin-top:.3rem;width:100%">
        </div>
        <div>
          <label style="font-size:.8rem;color:var(--muted2)">Document Type</label>
          <select id="doc-type-${appId.replace('#', '')}" style="margin-top:.3rem;width:100%;padding:.4rem;border:1px solid var(--border);border-radius:4px;background:var(--card);color:var(--text)">
            <option>ID Proof</option>
            <option>Address Proof</option>
            <option>Income Proof</option>
            <option>Bank Statement</option>
            <option>Property Documents</option>
          </select>
        </div>
      </div>
      <button class="btn btn-green btn-sm" onclick="uploadKYC('${appId}')">Upload Document</button>
      <div id="upload-status-${appId.replace('#', '')}" style="margin-top:.5rem;font-size:.8rem"></div>
    </div>

    <div style="display:flex;gap:.75rem;justify-content:flex-end">
      <button class="btn btn-outline" onclick="editApplication('${appId}')">Edit Details</button>
      <button class="btn btn-green" onclick="closeModal('modal-application-details')">Close</button>
    </div>
  `;

  document.getElementById('application-details-content').innerHTML = content;
  openModal('modal-application-details');
}

function uploadKYC(appId) {
  const fileInput = document.getElementById(`kyc-file-${appId.replace('#', '')}`);
  const docType = document.getElementById(`doc-type-${appId.replace('#', '')}`).value;
  const statusDiv = document.getElementById(`upload-status-${appId.replace('#', '')}`);

  if (!fileInput.files[0]) {
    statusDiv.innerHTML = '<span style="color:var(--red)">Please select a file to upload</span>';
    return;
  }

  const file = fileInput.files[0];
  const allowedTypes = ['application/pdf', 'image/jpeg', 'image/jpg', 'image/png'];
  const maxSize = 5 * 1024 * 1024; // 5MB

  if (!allowedTypes.includes(file.type)) {
    statusDiv.innerHTML = '<span style="color:var(--red)">Invalid file type. Please upload PDF, JPG, or PNG files only.</span>';
    return;
  }

  if (file.size > maxSize) {
    statusDiv.innerHTML = '<span style="color:var(--red)">File size too large. Maximum size is 5MB.</span>';
    return;
  }

  // Simulate upload
  statusDiv.innerHTML = '<span style="color:var(--gold)">Uploading...</span>';

  setTimeout(() => {
    statusDiv.innerHTML = `<span style="color:var(--green)">✓ ${docType} uploaded successfully</span>`;
    showNotif(`${docType} uploaded for ${appId}`);

    // Add to uploaded documents list
    const uploadedContainer = document.getElementById(`uploaded-kyc-${appId.replace('#', '')}`);
    const docIcon = docType === 'ID Proof' ? '📄' : docType === 'Address Proof' ? '🏠' : docType === 'Income Proof' ? '💰' : '📋';
    const newDoc = document.createElement('div');
    newDoc.style.cssText = 'background:var(--card2);border:1px solid var(--border);border-radius:6px;padding:.8rem;display:flex;justify-content:space-between;align-items:center;margin-top:.5rem';
    newDoc.innerHTML = `
      <div style="display:flex;align-items:center;gap:.5rem">
        <div style="font-size:1.1rem">${docIcon}</div>
        <div>
          <div style="font-size:.8rem;font-weight:500">${file.name}</div>
          <div style="font-size:.7rem;color:var(--muted2)">${docType} • Uploaded on ${new Date().toLocaleDateString('en-IN')}</div>
        </div>
      </div>
      <div style="display:flex;gap:.3rem">
        <button class="btn btn-outline btn-sm" onclick="viewDocument('${appId}', '${file.name}')">👁 View</button>
        <button class="btn btn-outline btn-sm" onclick="downloadDocument('${appId}', '${file.name}')">⬇ Download</button>
      </div>
    `;
    uploadedContainer.appendChild(newDoc);

    setTimeout(() => statusDiv.innerHTML = '', 3000);
  }, 2000);
}

function editApplication(appId) {
  // Open edit modal or inline editing
  const content = `
    <div style="margin-bottom:1.5rem">
      <div style="font-size:1.1rem;font-weight:600;margin-bottom:.5rem">Edit Application: ${appId}</div>
      <div style="color:var(--muted2);font-size:.8rem;margin-bottom:1rem">Make changes to the application details below</div>
    </div>

    <div class="form-grid">
      <div class="form-group">
        <label>Loan Amount (₹)</label>
        <input type="number" id="edit-amount" placeholder="e.g. 500000">
      </div>
      <div class="form-group">
        <label>Tenure (Months)</label>
        <input type="number" id="edit-tenure" placeholder="e.g. 60">
      </div>
      <div class="form-group">
        <label>Interest Rate (%)</label>
        <input type="number" id="edit-rate" step="0.1" placeholder="e.g. 11.5">
      </div>
      <div class="form-group">
        <label>Purpose</label>
        <select id="edit-purpose">
          <option>Home Purchase</option>
          <option>Business Expansion</option>
          <option>Personal Use</option>
          <option>Vehicle Purchase</option>
          <option>Education</option>
        </select>
      </div>
      <div class="form-group full">
        <label>Remarks</label>
        <textarea id="edit-remarks" rows="3" placeholder="Additional notes or changes..."></textarea>
      </div>
    </div>

    <div style="display:flex;gap:.75rem;justify-content:flex-end;margin-top:1.5rem">
      <button class="btn btn-outline" onclick="closeModal('modal-application-details')">Cancel</button>
      <button class="btn btn-green" onclick="saveApplicationChanges('${appId}')">Save Changes</button>
    </div>
  `;

  document.getElementById('application-details-content').innerHTML = content;
}

function saveApplicationChanges(appId) {
  const amount = document.getElementById('edit-amount').value;
  const tenure = document.getElementById('edit-tenure').value;
  const rate = document.getElementById('edit-rate').value;
  const purpose = document.getElementById('edit-purpose').value;
  const remarks = document.getElementById('edit-remarks').value;

  // Simulate saving changes
  showNotif(`Application ${appId} updated successfully!`);
  closeModal('modal-application-details');

  // In a real app, you would update the database here
}

function viewDocument(appId, docName) {
  // Simulate opening document in new tab/window
  showNotif(`Opening ${docName} for ${appId}...`);
  // In a real app, you would open the document URL
  // window.open(`/api/documents/${appId}/${docName}`, '_blank');
}

function downloadDocument(appId, docName) {
  // Simulate downloading document
  showNotif(`Downloading ${docName} for ${appId}...`);
  // In a real app, you would trigger download
  // const link = document.createElement('a');
  // link.href = `/api/documents/${appId}/${docName}/download`;
  // link.download = docName;
  // link.click();
}

// ── NOTIFICATION ──
function showNotif(msg, type) {
  const n = document.getElementById('notif');
  const text = document.getElementById('notif-text');
  text.textContent = msg;
  n.style.borderColor = type === 'error' ? 'rgba(239,68,68,.5)' : 'var(--green)';
  n.style.background = type === 'error' ? 'rgba(239,68,68,.15)' : 'var(--card2)';
  n.style.color = type === 'error' ? 'var(--red)' : 'var(--green)';
  n.classList.add('show');
  setTimeout(() => {
    n.classList.remove('show');
    n.style.borderColor = '';
    n.style.background = '';
    n.style.color = '';
  }, 3000);
}

window.applyApplicationFilter = function(filter, el) {
  document.querySelectorAll('#page-applications .filter-pill').forEach(p => p.classList.remove('active'));
  if (el) el.classList.add('active');
  const rows = document.querySelectorAll('#page-applications tbody tr');
  rows.forEach(row => {
    const status = row.querySelector('td:nth-child(7) .badge')?.textContent.trim() || '';
    row.style.display = filter === 'All' || status === filter ? '' : 'none';
  });
};

window.quickApprovePending = function() {
  const rows = document.querySelectorAll('#page-applications tbody tr');
  let count = 0;
  rows.forEach(row => {
    const badge = row.querySelector('td:nth-child(7) .badge');
    if (badge && badge.textContent.trim() === 'Pending') {
      badge.textContent = 'Approved';
      badge.className = 'badge badge-green';
      const actionCell = row.querySelector('td:last-child');
      if (actionCell) actionCell.innerHTML = '<button class="btn btn-outline btn-sm" onclick="openDisburse()">Disburse</button>';
      count++;
    }
  });
  if (count) {
    refreshApplicationStatsFromDOM();
    showNotif(`Approved ${count} pending application(s).`);
  } else {
    showNotif('No pending applications to approve.', 'error');
  }
};

window.refreshApplicationStatsFromDOM = function() {
  const rows = document.querySelectorAll('#page-applications tbody tr');
  const stats = { total: 0, pending: 0, approved: 0, rejected: 0, inReview: 0 };
  rows.forEach(row => {
    if (row.style.display === 'none') return;
    stats.total += 1;
    const status = row.querySelector('td:nth-child(7) .badge')?.textContent.trim();
    if (status === 'Pending') stats.pending += 1;
    else if (status === 'Approved' || status === 'Disbursed') stats.approved += 1;
    else if (status === 'Rejected') stats.rejected += 1;
    else if (status === 'In Review') stats.inReview += 1;
  });
  const chips = document.querySelectorAll('#page-applications .stat-chip-val');
  if (chips.length >= 5) {
    chips[0].textContent = stats.total;
    chips[1].textContent = stats.pending;
    chips[2].textContent = stats.approved;
    chips[3].textContent = stats.rejected;
    chips[4].textContent = stats.inReview;
  }
};

window.toggleFastMode = function() {
  document.body.classList.toggle('fast-mode');
  const enabled = document.body.classList.contains('fast-mode');
  showNotif(enabled ? 'Fast mode enabled: animations reduced.' : 'Fast mode disabled.');
};

window.generateSummaryReport = function() {
  const appRows = document.querySelectorAll('#page-applications tbody tr');
  const totalApps = appRows.length;
  let pending = 0, approved = 0, rejected = 0, inReview = 0;
  appRows.forEach(row => {
    const status = row.querySelector('td:nth-child(7) .badge')?.textContent.trim();
    if (status === 'Pending') pending += 1;
    else if (status === 'Approved' || status === 'Disbursed') approved += 1;
    else if (status === 'Rejected') rejected += 1;
    else if (status === 'In Review') inReview += 1;
  });
  const customerCount = document.querySelectorAll('#page-customers tbody tr').length;
  const productCount = document.querySelectorAll('#page-products .product-card').length;
  const summary = `
    <div><strong>Total Applications:</strong> ${totalApps}</div>
    <div><strong>Pending:</strong> ${pending}</div>
    <div><strong>Approved / Disbursed:</strong> ${approved}</div>
    <div><strong>Rejected:</strong> ${rejected}</div>
    <div><strong>In Review:</strong> ${inReview}</div>
    <div style="margin-top:1rem"><strong>Customer Records:</strong> ${customerCount}</div>
    <div><strong>Loan Products Configured:</strong> ${productCount}</div>
    <div style="margin-top:1rem;color:var(--text)">Use Fast Mode to reduce UI animations and speed up workflow.</div>
  `;
  document.getElementById('summary-report-body').innerHTML = summary;
  openModal('modal-summary-report');
};

// ── KPI COUNTER ANIMATION ──
function animateCount(el, target, prefix, suffix, duration) {
  let start = 0, step = target / (duration / 16);
  const timer = setInterval(() => {
    start = Math.min(start + step, target);
    el.textContent = prefix + Math.floor(start).toLocaleString('en-IN') + suffix;
    if (start >= target) clearInterval(timer);
  }, 16);
}
window.addEventListener('DOMContentLoaded', () => {
  setTimeout(() => {
    animateCount(document.getElementById('kpi1'), 4800000, '₹', '', 1200);
    animateCount(document.getElementById('kpi2'), 142, '', '', 1000);
    animateCount(document.getElementById('kpi3'), 8, '', '', 800);
    animateCount(document.getElementById('kpi4'), 11, '', '', 800);
  }, 400);

  // Bar chart
  const data = [28,35,42,38,55,60,48,72,65,80,74,90];
  const max = Math.max(...data);
  const bc = document.getElementById('bar-chart');
  data.forEach((v, i) => {
    const wrap = document.createElement('div');
    wrap.className = 'bar-wrap';
    const bar = document.createElement('div');
    bar.className = 'bar' + (i >= 10 ? ' gold' : '');
    bar.style.height = '4px';
    wrap.appendChild(bar);
    bc.appendChild(wrap);
    setTimeout(() => { bar.style.height = Math.round((v / max) * 76) + 'px'; }, 300 + i * 60);
  });

  // Donut chart
  const segments = [
    {label:'Home Loans', pct:62, color:'#00C896'},
    {label:'Business', pct:24, color:'#F59E0B'},
    {label:'Personal', pct:10, color:'#3B82F6'},
    {label:'Others', pct:4, color:'#8B5CF6'}
  ];
  let offset = -25, r = 28, cx = 45, cy = 45, stroke = 12;
  const circumference = 2 * Math.PI * r;
  const svg = document.getElementById('donut-svg');
  svg.innerHTML = `<circle cx="${cx}" cy="${cy}" r="${r}" fill="none" stroke="rgba(255,255,255,.05)" stroke-width="${stroke}"/>`;
  const legend = document.getElementById('donut-legend');
  segments.forEach(s => {
    const dash = (s.pct / 100) * circumference;
    const circle = document.createElementNS('http://www.w3.org/2000/svg','circle');
    circle.setAttribute('cx', cx); circle.setAttribute('cy', cy);
    circle.setAttribute('r', r); circle.setAttribute('fill', 'none');
    circle.setAttribute('stroke', s.color); circle.setAttribute('stroke-width', stroke);
    circle.setAttribute('stroke-dasharray', `${dash} ${circumference - dash}`);
    circle.setAttribute('stroke-dashoffset', -(offset / 360) * circumference);
    svg.appendChild(circle);
    offset += (s.pct / 100) * 360;
    legend.innerHTML += `<div class="legend-item"><div class="legend-dot" style="background:${s.color}"></div><span style="color:var(--muted2)">${s.label}</span><span style="margin-left:auto;color:var(--text);font-family:var(--mono);font-size:.75rem">${s.pct}%</span></div>`;
  });

  // Search functionality
  document.getElementById('search-input').addEventListener('input', function() {
    const query = this.value.toLowerCase().trim();
    const activePage = document.querySelector('.page.active');
    if (activePage) {
      const table = activePage.querySelector('table');
      if (table) {
        const tbody = table.querySelector('tbody');
        if (tbody) {
          const rows = tbody.querySelectorAll('tr');
          rows.forEach(row => {
            const text = row.textContent.toLowerCase();
            row.style.display = text.includes(query) ? '' : 'none';
          });
        }
      }
    }
  });

  // Excel import functionality
  document.getElementById('excel-file').addEventListener('change', function(e) {
    const file = e.target.files[0];
    if (file) {
      document.getElementById('import-status').textContent = 'Processing...';
      const reader = new FileReader();
      reader.onload = function(e) {
        try {
          const data = new Uint8Array(e.target.result);
          const workbook = XLSX.read(data, {type: 'array'});
          const sheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[sheetName];
          const json = XLSX.utils.sheet_to_json(worksheet);
          importCustomers(json);
        } catch (error) {
          document.getElementById('import-status').textContent = 'Error reading file';
          setTimeout(() => document.getElementById('import-status').textContent = '', 3000);
        }
      };
      reader.readAsArrayBuffer(file);
    }
  });

  // Filter pills interaction
  document.querySelectorAll('.filter-pill').forEach(pill => {
    pill.addEventListener('click', function() {
      this.closest('.filter-row').querySelectorAll('.filter-pill').forEach(p => p.classList.remove('active'));
      this.classList.add('active');
    });
  });

  // Tabs interaction
  document.querySelectorAll('.tabs').forEach(tabGroup => {
    tabGroup.querySelectorAll('.tab').forEach(tab => {
      tab.addEventListener('click', function() {
        tabGroup.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
        this.classList.add('active');
      });
    });
  });

  // In-memory user store for login/auth simulation
  window.userStore = {
    admin: {
      password: 'Scale@2026',
      fullName: 'Admin User',
      email: 'admin@scalefinance.com',
      role: 'Super Admin',
      department: 'IT',
      employer: 'Scale Finance',
      fieldOfficer: '—',
      phone: '+91 99999 99999',
      status: 'Active'
    }
  };

  // Role-based access control definitions
  window.roleAccess = {
    'Super Admin': ['dashboard', 'applications', 'disbursements', 'repayments', 'customers', 'products', 'reports', 'demand-collection', 'import', 'admin', 'settings'],
    'Loan Officer': ['dashboard', 'applications', 'disbursements', 'repayments', 'customers', 'reports', 'demand-collection'],
    'Credit Analyst': ['dashboard', 'applications', 'customers', 'reports'],
    'Customer Support': ['dashboard', 'customers', 'reports']
  };

  window.currentUser = null;
  window.currentUserRole = null;
  window.userToAssign = null;

  window.canAccessPage = function(page) {
    if (!window.currentUserRole) return false;
    const allowedPages = window.roleAccess[window.currentUserRole];
    if (!allowedPages) return page === 'dashboard';
    return allowedPages.includes(page);
  };

  window.applyRoleBasedAccess = function() {
    document.querySelectorAll('.nav-item').forEach(navItem => {
      const match = navItem.getAttribute('onclick')?.match(/navigate\('([^']+)'/);
      if (!match) return;
      const page = match[1];
      navItem.style.display = window.canAccessPage(page) ? 'flex' : 'none';
      navItem.classList.remove('active');
    });

    const footerName = document.querySelector('.sidebar-footer .user-name');
    const footerRole = document.querySelector('.sidebar-footer .user-role');
    if (footerName) footerName.textContent = window.currentUser ? window.userStore[window.currentUser]?.fullName || 'Guest' : 'Guest';
    if (footerRole) footerRole.textContent = window.currentUserRole || 'Guest';
  };

  window.setCurrentUser = function(username) {
    const user = window.userStore[username];
    if (!user) return;
    window.currentUser = username;
    window.currentUserRole = user.role;
    window.applyRoleBasedAccess();
    navigate('dashboard');
  };

  window.buildUserRowHtml = function({fullname, employer, role, department, fieldOfficer, status, username}) {
    const badgeColor = role === 'Super Admin' ? 'purple' : role === 'Loan Officer' ? 'blue' : role === 'Credit Analyst' ? 'gold' : 'green';
    const statusColor = status === 'Active' ? 'green' : status === 'Pending' ? 'gold' : 'red';
    const initials = fullname.split(' ').map(n => n[0]).join('').toUpperCase();
    const avatarColors = {
      'Super Admin': 'linear-gradient(135deg,#00C896,#3B82F6)',
      'Loan Officer': 'linear-gradient(135deg,#F59E0B,#EF4444)',
      'Credit Analyst': 'linear-gradient(135deg,#8B5CF6,#EC4899)',
      'Customer Support': 'linear-gradient(135deg,#00C896,#8B5CF6)'
    };
    const avatar = avatarColors[role] || 'linear-gradient(135deg,#00C896,#3B82F6)';
    return `
        <td><div style="display:flex;flex-direction:column;gap:.25rem"><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:${avatar}">${initials}</div>${fullname}</div><span style="font-size:.78rem;color:var(--muted2)">${employer}</span></div></td>
        <td><span class="badge badge-${badgeColor}">${role}</span></td>
        <td>${department}</td>
        <td>${employer}</td>
        <td>${fieldOfficer}</td>
        <td><span class="badge badge-${statusColor}">${status}</span></td>
        <td>Never</td>
        <td><div style="display:flex;gap:.3rem"><button class="btn btn-outline btn-sm" onclick="editUser('${username}')">Edit</button><button class="btn btn-blue btn-sm" onclick="assignUser('${username}')">Assign</button><button class="btn btn-red btn-sm" onclick="deleteUser('${username}')">Delete</button></div></td>
      `;
  };

  // Admin functions
  window.showAdminTab = function(event, tab) {
    document.querySelectorAll('.admin-tab').forEach(t => t.classList.remove('active'));
    const adminTabGroup = document.querySelector('#page-admin .tabs');
    if (adminTabGroup) {
      adminTabGroup.querySelectorAll('.tab').forEach(t => t.classList.remove('active'));
    }
    const target = document.getElementById('admin-' + tab);
    if (target) target.classList.add('active');
    const clickedTab = event && (event.currentTarget || event.target.closest('.tab'));
    if (clickedTab) clickedTab.classList.add('active');
  };

  window.resetUserModal = function() {
    window.editingUser = null;
    document.getElementById('user-editing-username').value = '';
    document.getElementById('user-modal-title').textContent = 'Add New User';
    document.getElementById('user-modal-action').textContent = 'Create User';
    document.getElementById('user-error').style.display = 'none';
    document.getElementById('user-fullname').value = '';
    document.getElementById('user-email').value = '';
    document.getElementById('user-username').value = '';
    document.getElementById('user-password').value = '';
    document.getElementById('user-role').value = '';
    document.getElementById('user-department').value = '';
    document.getElementById('user-employer').value = '';
    document.getElementById('user-field-officer').value = '';
    document.getElementById('user-phone').value = '';
    document.getElementById('user-status').value = 'Active';
  };

  window.editUser = function(username) {
    const row = document.querySelector(`#users-table-body tr[data-username="${username}"]`);
    if (!row) {
      showNotif('Unable to find user for editing', 'error');
      return;
    }

    window.editingUser = username;
    document.getElementById('user-editing-username').value = username;
    document.getElementById('user-modal-title').textContent = 'Edit User';
    document.getElementById('user-modal-action').textContent = 'Update User';
    document.getElementById('user-fullname').value = row.dataset.fullname || '';
    document.getElementById('user-email').value = row.dataset.email || '';
    document.getElementById('user-username').value = row.dataset.username || '';
    document.getElementById('user-password').value = '';
    document.getElementById('user-role').value = row.dataset.role || '';
    document.getElementById('user-department').value = row.dataset.department || '';
    document.getElementById('user-employer').value = row.dataset.employer || '';
    document.getElementById('user-field-officer').value = row.dataset.fieldOfficer || '';
    document.getElementById('user-phone').value = row.dataset.phone || '';
    document.getElementById('user-status').value = row.dataset.status || 'Active';

    openModal('modal-add-user');
  };

  window.createUser = function() {
    const fullname = document.getElementById('user-fullname').value;
    const email = document.getElementById('user-email').value;
    const username = document.getElementById('user-username').value;
    const password = document.getElementById('user-password').value;
    const role = document.getElementById('user-role').value;
    const department = document.getElementById('user-department').value;
    const employer = document.getElementById('user-employer').value;
    const fieldOfficer = document.getElementById('user-field-officer').value;
    const phone = document.getElementById('user-phone').value;
    const status = document.getElementById('user-status').value;
    const editing = window.editingUser;

    if (!fullname || !email || !username || (!editing && !password) || !role) {
      document.getElementById('user-error').textContent = 'Please fill in all required fields';
      document.getElementById('user-error').style.display = 'block';
      return;
    }

    const existingRow = document.querySelector(`#users-table-body tr[data-username="${username}"]`);
    if (!editing && existingRow) {
      document.getElementById('user-error').textContent = 'A user with that username already exists';
      document.getElementById('user-error').style.display = 'block';
      return;
    }
    if (editing && existingRow && existingRow.dataset.username !== editing) {
      document.getElementById('user-error').textContent = 'A user with that username already exists';
      document.getElementById('user-error').style.display = 'block';
      return;
    }

    const userValues = {
      username,
      fullname,
      email,
      password,
      role,
      department: department || 'N/A',
      employer: employer || 'N/A',
      fieldOfficer: fieldOfficer || '—',
      phone: phone || 'N/A',
      status: status || 'Active'
    };

    const buildRowHtml = ({fullname, employer, role, department, fieldOfficer, status, username}) => {
      const badgeColor = role === 'Super Admin' ? 'purple' : role === 'Loan Officer' ? 'blue' : role === 'Credit Analyst' ? 'gold' : 'green';
      const statusColor = status === 'Active' ? 'green' : status === 'Pending' ? 'gold' : 'red';
      const initials = fullname.split(' ').map(n => n[0]).join('').toUpperCase();
      const avatarColors = {
        'Super Admin': 'linear-gradient(135deg,#00C896,#3B82F6)',
        'Loan Officer': 'linear-gradient(135deg,#F59E0B,#EF4444)',
        'Credit Analyst': 'linear-gradient(135deg,#8B5CF6,#EC4899)',
        'Customer Support': 'linear-gradient(135deg,#00C896,#8B5CF6)'
      };
      const avatar = avatarColors[role] || 'linear-gradient(135deg,#00C896,#3B82F6)';
      return `
        <td><div style="display:flex;flex-direction:column;gap:.25rem"><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:${avatar}">${initials}</div>${fullname}</div><span style="font-size:.78rem;color:var(--muted2)">${employer}</span></div></td>
        <td><span class="badge badge-${badgeColor}">${role}</span></td>
        <td>${department}</td>
        <td>${employer}</td>
        <td>${fieldOfficer}</td>
        <td><span class="badge badge-${statusColor}">${status}</span></td>
        <td>Never</td>
        <td><div style="display:flex;gap:.3rem"><button class="btn btn-outline btn-sm" onclick="editUser('${username}')">Edit</button><button class="btn btn-blue btn-sm" onclick="assignUser('${username}')">Assign</button><button class="btn btn-red btn-sm" onclick="deleteUser('${username}')">Delete</button></div></td>
      `;
    };

    if (editing) {
      const row = document.querySelector(`#users-table-body tr[data-username="${editing}"]`);
      if (!row) {
        showNotif('Unable to update user; row not found', 'error');
        return;
      }
      if (editing !== userValues.username) {
        delete window.userStore[editing];
      }
      window.userStore[userValues.username] = {
        password: userValues.password || (window.userStore[editing] ? window.userStore[editing].password : ''),
        fullName: userValues.fullname,
        email: userValues.email,
        role: userValues.role,
        department: userValues.department,
        employer: userValues.employer,
        fieldOfficer: userValues.fieldOfficer,
        phone: userValues.phone,
        status: userValues.status
      };
      row.dataset.username = userValues.username;
      row.dataset.fullname = userValues.fullname;
      row.dataset.email = userValues.email;
      row.dataset.role = userValues.role;
      row.dataset.department = userValues.department;
      row.dataset.employer = userValues.employer;
      row.dataset.fieldOfficer = userValues.fieldOfficer;
      row.dataset.phone = userValues.phone;
      row.dataset.status = userValues.status;
      row.innerHTML = buildRowHtml(userValues);
      closeModal('modal-add-user');
      resetUserModal();
      showNotif('User updated successfully!');
      return;
    }

    const tbody = document.getElementById('users-table-body');
    const row = document.createElement('tr');
    row.dataset.username = userValues.username;
    row.dataset.fullname = userValues.fullname;
    row.dataset.email = userValues.email;
    row.dataset.role = userValues.role;
    row.dataset.department = userValues.department;
    row.dataset.employer = userValues.employer;
    row.dataset.fieldOfficer = userValues.fieldOfficer;
    row.dataset.phone = userValues.phone;
    row.dataset.status = userValues.status;
    row.innerHTML = buildRowHtml(userValues);
    tbody.appendChild(row);
    window.userStore[userValues.username] = {
      password: userValues.password,
      fullName: userValues.fullname,
      email: userValues.email,
      role: userValues.role,
      department: userValues.department,
      employer: userValues.employer,
      fieldOfficer: userValues.fieldOfficer,
      phone: userValues.phone,
      status: userValues.status
    };

    resetUserModal();
    closeModal('modal-add-user');
    showNotif('User created successfully!');
  };

  window.createProduct = function() {
    const name = document.getElementById('product-name').value;
    const description = document.getElementById('product-description').value;
    const rate = document.getElementById('product-rate').value;
    const minAmount = document.getElementById('product-min-amount').value;
    const maxAmount = document.getElementById('product-max-amount').value;
    const tenure = document.getElementById('product-tenure').value;
    const fee = document.getElementById('product-fee').value;
    const cibil = document.getElementById('product-cibil').value;
    const disbursement = document.getElementById('product-disbursement').value;
    const status = document.getElementById('product-status').value;

    if (!name || !rate || !minAmount || !maxAmount || !tenure || !cibil || !disbursement) {
      showNotif('Please fill in all required product fields', 'error');
      return;
    }

    const roles = [];
    if (document.getElementById('role-assign-superadmin').checked) roles.push('Super Admin');
    if (document.getElementById('role-assign-loanofficer').checked) roles.push('Loan Officer');
    if (document.getElementById('role-assign-analyst').checked) roles.push('Credit Analyst');
    if (document.getElementById('role-assign-support').checked) roles.push('Customer Support');
    const assignedRoles = roles.length ? roles.join(', ') : 'All Roles';

    const colors = ['var(--green)', 'var(--blue)', 'var(--gold)', 'var(--purple)'];
    const accent = colors[Math.floor(Math.random() * colors.length)];
    const statusBadge = status === 'Active' ? 'green' : 'red';

    const grid = document.querySelector('.product-grid');
    const card = document.createElement('div');
    card.className = 'product-card';
    card.style.setProperty('--accent', accent);
    card.innerHTML = `
      <div class="product-name">${name}</div>
      <div style="font-size:.75rem;color:var(--muted)">${description || 'No description provided'}</div>
      <div class="product-rate" style="color:${accent}">${rate}% <span>p.a. onwards</span></div>
      <div class="product-details">
        <div class="product-detail"><span class="pk">Tenure</span><span class="pv">${tenure}</span></div>
        <div class="product-detail"><span class="pk">Min Amount</span><span class="pv">₹${Number(minAmount).toLocaleString('en-IN')}</span></div>
        <div class="product-detail"><span class="pk">Max Amount</span><span class="pv">₹${Number(maxAmount).toLocaleString('en-IN')}</span></div>
        <div class="product-detail"><span class="pk">Processing Fee</span><span class="pv">${fee || 'N/A'}</span></div>
        <div class="product-detail"><span class="pk">Min CIBIL</span><span class="pv">${cibil}</span></div>
      </div>
      <div style="display:flex;flex-wrap:wrap;gap:.5rem;margin-top:.8rem">
        <span class="badge badge-${statusBadge}">${status}</span>
        <span class="badge badge-blue">${disbursement}</span>
      </div>
      <div style="margin-top:.75rem;font-size:.78rem;color:var(--muted2)">Assignable: ${assignedRoles}</div>
    `;
    grid.appendChild(card);

    closeModal('modal-add-product');
    document.querySelectorAll('#modal-add-product input, #modal-add-product textarea, #modal-add-product select').forEach(input => {
      if (input.type === 'checkbox') input.checked = false;
      else input.value = '';
    });
    showNotif('Loan product created successfully!');
    window.updateProductCount();
  };

  window.updateProductCount = function() {
    const count = document.querySelectorAll('#page-products .product-card').length;
    document.getElementById('product-count').textContent = `${count} active loan products configured`;
  };

  window.createRole = function() {
    const name = document.getElementById('role-name').value;
    const description = document.getElementById('role-description').value;

    if (!name) {
      showNotif('Please enter a role name', 'error');
      return;
    }

    // Simulate role creation
    const permissions = [];
    if (document.getElementById('perm-users').checked) permissions.push('Users');
    if (document.getElementById('perm-loans').checked) permissions.push('Loans');
    if (document.getElementById('perm-customers').checked) permissions.push('Customers');
    if (document.getElementById('perm-reports').checked) permissions.push('Reports');
    if (document.getElementById('perm-settings').checked) permissions.push('Settings');
    if (document.getElementById('perm-admin').checked) permissions.push('Admin');

    const accessPages = new Set(['dashboard']);
    if (document.getElementById('perm-users').checked || document.getElementById('perm-admin').checked) accessPages.add('admin');
    if (document.getElementById('perm-loans').checked) {
      accessPages.add('applications');
      accessPages.add('disbursements');
      accessPages.add('repayments');
    }
    if (document.getElementById('perm-customers').checked) accessPages.add('customers');
    if (document.getElementById('perm-reports').checked) accessPages.add('reports');
    if (document.getElementById('perm-settings').checked) accessPages.add('settings');
    window.roleAccess[name] = Array.from(accessPages);

    const addRoleOption = (selectId) => {
      const select = document.getElementById(selectId);
      if (!select) return;
      if (!Array.from(select.options).some(option => option.value === name)) {
        const option = document.createElement('option');
        option.value = name;
        option.textContent = name;
        select.appendChild(option);
      }
    };
    addRoleOption('user-role');
    addRoleOption('assign-new-role');

    const rolesGrid = document.querySelector('#admin-roles .grid-2');
    const card = document.createElement('div');
    card.className = 'card';
    card.innerHTML = `
      <div class="card-title">${name}</div>
      <div style="font-size:.8rem;color:var(--muted2);margin-bottom:1rem">${description || 'No description'}</div>
        <div style="display:flex;flex-wrap:wrap;gap:.3rem">
        ${permissions.map(p => `<span class="badge badge-green">${p}</span>`).join('')}
        <div style="display:flex;flex-wrap:wrap;gap:.3rem">
      </div>
        <div style="display:flex;flex-wrap:wrap;gap:.3rem">
      <div style="margin-top:1rem">
        <div style="display:flex;flex-wrap:wrap;gap:.3rem">
        <button class="btn btn-outline btn-sm">Edit Permissions</button>
      <div style="display:flex;flex-wrap:wrap;gap:.3rem;justify-content:center">
      </div>
    `;
    rolesGrid.appendChild(card);

    // Clear form and close modal
    document.getElementById('role-name').value = '';
    document.getElementById('role-description').value = '';
    document.querySelectorAll('#modal-add-role input[type="checkbox"]').forEach(cb => cb.checked = false);
    closeModal('modal-add-role');

    showNotif('Role created successfully!');
  };

  window.loginUser = function() {
    const username = document.getElementById('login-username').value;
    const password = document.getElementById('login-password').value;

    if (!username || !password) {
      document.getElementById('login-error').textContent = 'Please enter username and password';
      document.getElementById('login-error').style.display = 'block';
      return;
    }

    const user = window.userStore[username];
    if (user && user.password === password) {
      window.currentUser = username;
      window.currentUserRole = user.role;
      document.getElementById('modal-login').style.display = 'none';
      document.getElementById('main-lms').style.display = 'flex';
      window.applyRoleBasedAccess();
      navigate('dashboard');
      showNotif(`Login successful! Welcome back, ${user.fullName}.`);
      return;
    }

    document.getElementById('login-error').textContent = 'Invalid username or password';
    document.getElementById('login-error').style.display = 'block';
  };

  window.resetPassword = function() {
    const userSelect = document.getElementById('reset-user-select').value;
    const newPassword = document.getElementById('reset-new-password').value;
    const confirmPassword = document.getElementById('reset-confirm-password').value;
    const forceChange = document.getElementById('reset-force-change').checked;

    if (!userSelect || !newPassword || !confirmPassword) {
      document.getElementById('reset-error').textContent = 'Please fill in all required fields';
      document.getElementById('reset-error').style.display = 'block';
      return;
    }

    if (newPassword !== confirmPassword) {
      document.getElementById('reset-error').textContent = 'Passwords do not match';
      document.getElementById('reset-error').style.display = 'block';
      return;
    }

    if (newPassword.length < 8) {
      document.getElementById('reset-error').textContent = 'Password must be at least 8 characters long';
      document.getElementById('reset-error').style.display = 'block';
      return;
    }

    // Simulate password reset
    document.getElementById('reset-error').style.display = 'none';
    document.querySelectorAll('#modal-reset-password input, #modal-reset-password select').forEach(input => input.value = '');
    document.getElementById('reset-force-change').checked = false;
    closeModal('modal-reset-password');

    showNotif(`Password reset successfully for ${userSelect}!`);
  };

  window.assignUser = function(username) {
    const user = window.userStore[username];
    if (!user) {
      showNotif('Unable to find user for assignment', 'error');
      return;
    }

    const displayName = user.fullName || username;
    document.getElementById('assign-user-info').innerHTML = `
      <div style="display:flex;align-items:center;gap:1rem">
        <div class="cust-avatar" style="background:linear-gradient(135deg,#00C896,#3B82F6)">${displayName.split(' ').map(n => n[0]).join('')}</div>
        <div>
          <div style="font-weight:600">${displayName}</div>
          <div style="font-size:.8rem;color:var(--muted2)">Username: ${username}</div>
        </div>
      </div>
    `;
    document.getElementById('assign-current-role').value = user.role || '';
    document.getElementById('assign-department').value = user.department || 'N/A';
    document.getElementById('assign-status').value = user.status || 'Active';
    document.getElementById('assign-new-role').value = '';
    window.userToAssign = username;
    openModal('modal-assign-user');
  };

  window.updateUserAssignment = function() {
    const username = window.userToAssign;
    if (!username) {
      showNotif('No user selected for assignment', 'error');
      return;
    }

    const newRole = document.getElementById('assign-new-role').value;
    const department = document.getElementById('assign-department').value;
    const status = document.getElementById('assign-status').value;

    if (!newRole) {
      document.getElementById('assign-error').textContent = 'Please select a new role';
      document.getElementById('assign-error').style.display = 'block';
      return;
    }

    const user = window.userStore[username];
    if (!user) {
      showNotif('Unable to update user assignment', 'error');
      return;
    }

    user.role = newRole;
    user.department = department || user.department;
    user.status = status || user.status;

    const row = document.querySelector(`#users-table-body tr[data-username="${username}"]`);
    if (row) {
      row.dataset.role = user.role;
      row.dataset.department = user.department;
      row.dataset.status = user.status;
      const badgeColor = user.role === 'Super Admin' ? 'purple' : user.role === 'Loan Officer' ? 'blue' : user.role === 'Credit Analyst' ? 'gold' : 'green';
      const statusColor = user.status === 'Active' ? 'green' : user.status === 'Pending' ? 'gold' : 'red';
      const roleBadge = row.children[1].querySelector('.badge');
      if (roleBadge) {
        roleBadge.textContent = user.role;
        roleBadge.className = `badge badge-${badgeColor}`;
      }
      row.children[2].textContent = user.department;
      row.children[5].innerHTML = `<span class="badge badge-${statusColor}">${user.status}</span>`;
    }

    window.userToAssign = null;
    document.getElementById('assign-error').style.display = 'none';
    closeModal('modal-assign-user');
    showNotif('User assignment updated successfully!');
  };

  window.deleteUser = function(username) {
    // Mock user data
    const userData = {
      admin: 'Admin User',
      rajesh: 'Rajesh Sharma',
      priya: 'Priya Kumar',
      amit: 'Amit Kumar'
    };

    const userName = userData[username];
    if (userName) {
      document.getElementById('delete-user-name').textContent = userName;
      openModal('modal-delete-user');
      // Store username for deletion
      window.userToDelete = username;
    }
  };

  window.confirmDeleteUser = function() {
    if (window.userToDelete) {
      // Simulate user deletion
      const row = document.querySelector(`button[onclick="deleteUser('${window.userToDelete}')"]`).closest('tr');
      if (row) {
        row.remove();
      }
      closeModal('modal-delete-user');
      showNotif('User deleted successfully!');
      window.userToDelete = null;
    }
  };

  window.logoutUser = function() {
    window.currentUser = null;
    window.currentUserRole = null;
    window.applyRoleBasedAccess();
    // Hide main LMS interface
    document.getElementById('main-lms').style.display = 'none';
    // Show login modal
    document.getElementById('modal-login').style.display = 'flex';
    // Clear login form
    document.getElementById('login-username').value = '';
    document.getElementById('login-password').value = '';
    document.getElementById('login-error').style.display = 'none';
    showNotif('Logged out successfully!');
  };

  // ── IMPORT FUNCTIONS ──
  window.importData = function() {
    const fileInput = document.getElementById('import-file');
    const importType = document.getElementById('import-type').value;
    const file = fileInput.files[0];
    
    if (!file) {
      showNotif('Please select a file to import!', 'error');
      return;
    }
    
    if (!importType) {
      showNotif('Please select a data type to import!', 'error');
      return;
    }

    const reader = new FileReader();
    reader.onload = function(e) {
      try {
        let data;
        if (file.name.endsWith('.csv') || file.name.endsWith('.txt')) {
          // Parse CSV/TXT
          data = XLSX.utils.sheet_to_json(XLSX.read(e.target.result, {type: 'string'}).Sheets['Sheet1'], {header:1});
        } else {
          // Parse Excel/ODS
          const workbook = XLSX.read(e.target.result, {type: 'binary'});
          const sheetName = workbook.SheetNames[0];
          const worksheet = workbook.Sheets[sheetName];
          data = XLSX.utils.sheet_to_json(worksheet, {header:1});
        }

        // Process and save data to database
        const savedCount = saveImportedData(data, importType);
        
        // Refresh tables when applicable
        if (importType === 'customers') {
          updateCustomersTable();
        } else if (importType === 'applications') {
          updateApplicationsTable();
        }
        
        // Show preview
        showImportPreview(data);
        showNotif(`Data imported successfully! ${savedCount} records added to database.`);
        
        // Update UI counters if needed
        updateUICounters(importType);
        
      } catch (error) {
        showNotif('Error importing file: ' + error.message, 'error');
      }
    };

    if (file.name.endsWith('.csv') || file.name.endsWith('.txt')) {
      reader.readAsText(file);
    } else {
      reader.readAsBinaryString(file);
    }
  };

window.saveImportedData = function(data, type) {
    if (!data || data.length < 2) return 0; // Need at least header + 1 data row
    
    let savedCount = 0;
    const headers = data[0].map(h => h ? h.toLowerCase().trim() : '');
    
    // Get existing data from localStorage or initialize
    let existingData = window.loadFromDatabase(type);
    
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (!row || row.length === 0) continue;
      
      const record = {};
      headers.forEach((header, index) => {
        if (header) record[header] = row[index] || '';
      });
      
      // Generate ID and add to database
      const id = window.generateRecordId(type);
      existingData[id] = record;
      savedCount++;
    }
    
    // Save back to localStorage
    window.saveToDatabase(type, existingData);
    
    return savedCount;
  };
  
  window.generateRecordId = function(type) {
    const prefix = {
      'loans': 'LN',
      'customers': 'CUST', 
      'repayments': 'REP',
      'disbursements': 'DISB'
    }[type] || 'IMP';
    
    const timestamp = Date.now();
    const random = Math.floor(Math.random() * 1000);
    return `#${prefix}-${timestamp}-${random}`;
  };

  window.loadFromDatabase = function(type) {
    const key = `lms_${type}_data`;
    const stored = localStorage.getItem(key);
    return stored ? JSON.parse(stored) : {};
  };

  window.saveToDatabase = function(type, data) {
    const key = `lms_${type}_data`;
    localStorage.setItem(key, JSON.stringify(data));
  };

  window.saveImportedCustomers = function(data) {
    if (!Array.isArray(data) || data.length === 0) return 0;

    const existingData = window.loadFromDatabase('customers');
    let savedCount = 0;
    data.forEach(row => {
      if (!row || typeof row !== 'object') return;

      const normalized = {};
      Object.keys(row).forEach(key => {
        if (typeof key === 'string') {
          normalized[key.trim().toLowerCase()] = row[key];
        }
      });

      const name = normalized.name || normalized.customer || normalized['customer name'] || normalized.fullname || normalized['full name'];
      if (!name) return;

      const id = window.generateRecordId('customers');
      existingData[id] = {
        Name: name,
        Mobile: normalized.mobile || normalized.phone || normalized.contact || '',
        CIBIL: normalized.cibil || normalized['cibil score'] || '',
        KYC: normalized.kyc || normalized['kyc status'] || 'Pending',
        Address: normalized.address || normalized['street address'] || '',
        Notes: normalized.notes || normalized.remark || normalized.remarks || ''
      };
      savedCount++;
    });
    window.saveToDatabase('customers', existingData);
    return savedCount;
  };

  window.updateCustomersTable = function() {
    const importedCustomers = window.loadFromDatabase('customers');
    const tbody = document.querySelector('#page-customers .card table tbody');
    if (!tbody) return;

    tbody.querySelectorAll('tr[data-imported="true"]').forEach(row => row.remove());

    let index = 0;
    Object.entries(importedCustomers).forEach(([id, data]) => {
      const name = data.Name || data.name || 'Unknown';
      const mobile = data.Mobile || data.Phone || data.phone || '';
      const initials = name.split(' ').map(n => n[0]).join('').toUpperCase().slice(0, 2) || 'NA';
      const colors = [
        'linear-gradient(135deg,#00C896,#3B82F6)',
        'linear-gradient(135deg,#F59E0B,#EF4444)',
        'linear-gradient(135deg,#8B5CF6,#EC4899)',
        'linear-gradient(135deg,#00C896,#8B5CF6)',
        'linear-gradient(135deg,#F59E0B,#3B82F6)'
      ];
      const color = colors[index % colors.length];
      const kycStatus = data.KYC || data.kyc || 'Pending';
      const kycBadge = kycStatus === 'Verified' ? 'badge-green' : kycStatus === 'Rejected' ? 'badge-red' : 'badge-gold';
      const cibil = data.CIBIL || data.Cibil || data.cibil || '';
      const cibilColor = cibil >= 750 ? 'var(--green)' : cibil >= 650 ? 'var(--gold)' : 'var(--red)';
      const rowEl = document.createElement('tr');
      rowEl.dataset.imported = 'true';
      rowEl.dataset.customerId = id;
      rowEl.innerHTML = `
        <td><div style="display:flex;align-items:center"><div class="cust-avatar" style="background:${color}">${initials}</div>${name}</div></td>
        <td style="font-family:var(--mono);font-size:.78rem;color:var(--muted2)">${id}</td>
        <td style="color:var(--muted2)">${mobile}</td>
        <td><span class="badge ${kycBadge}">${kycStatus}</span></td>
        <td>0</td><td>—</td>
        <td><span style="color:${cibil ? cibilColor : 'var(--muted)'}">${cibil || '—'}</span></td>
        <td><button class="btn btn-outline btn-sm">View</button></td>
      `;
      tbody.appendChild(rowEl);
      index++;
    });
  };

  window.updateApplicationsTable = function() {
    const hardcodedAppData = {
      '#LN-2854': {applicant: 'Rajesh Kumar', product: 'Home Loan', amount: '₹45,00,000', appliedOn: '20 Apr 2026', cibil: '642', status: 'Pending'},
      '#LN-2853': {applicant: 'Priya Sharma', product: 'Personal Loan', amount: '₹3,50,000', appliedOn: '19 Apr 2026', cibil: '768', status: 'Approved'},
      '#LN-2852': {applicant: 'Amit Patel', product: 'Business Loan', amount: '₹12,00,000', appliedOn: '19 Apr 2026', cibil: '710', status: 'In Review'},
      '#LN-2851': {applicant: 'Sunita Verma', product: 'Vehicle Loan', amount: '₹8,00,000', appliedOn: '18 Apr 2026', cibil: '755', status: 'Approved'},
      '#LN-2850': {applicant: 'Vikram Singh', product: 'Education Loan', amount: '₹6,50,000', appliedOn: '18 Apr 2026', cibil: '598', status: 'Rejected'},
      '#LN-2849': {applicant: 'Deepika Rao', product: 'Home Loan', amount: '₹32,00,000', appliedOn: '17 Apr 2026', cibil: '782', status: 'Approved'},
      '#LN-2848': {applicant: 'Mohit Jain', product: 'Personal Loan', amount: '₹2,00,000', appliedOn: '17 Apr 2026', cibil: '690', status: 'In Review'},
      '#LN-2847': {applicant: 'Anita Desai', product: 'Business Loan', amount: '₹25,00,000', appliedOn: '16 Apr 2026', cibil: '741', status: 'Disbursed'}
    };
    
    const importedAppData = window.loadFromDatabase('applications');
    const allAppData = {...hardcodedAppData, ...importedAppData};
    
    const tbody = document.querySelector('#page-applications tbody');
    if (!tbody) return;
    
    tbody.innerHTML = '';
    
    Object.entries(allAppData).forEach(([id, data]) => {
      const cibilColor = data.cibil >= 750 ? 'var(--green)' : data.cibil >= 650 ? 'var(--gold)' : 'var(--red)';
      const statusClass = {
        'Pending': 'badge-gold',
        'Approved': 'badge-green', 
        'In Review': 'badge-blue',
        'Rejected': 'badge-red',
        'Disbursed': 'badge-green'
      }[data.status] || 'badge-gray';
      
      const actionBtn = data.status === 'Approved' ? `<button class="btn btn-outline btn-sm" onclick="openDisburse()">Disburse</button>` : `<button class="btn btn-outline btn-sm">Review</button>`;
      
      const row = document.createElement('tr');
      row.innerHTML = `
        <td style="font-family:var(--mono);font-size:.78rem;color:var(--muted2)"><a href="#" onclick="viewApplicationDetails('${id}')">${id}</a></td>
        <td>${data.applicant}</td>
        <td>${data.product}</td>
        <td>${data.amount}</td>
        <td>${data.appliedOn}</td>
        <td><span style="color:${cibilColor}">${data.cibil}</span></td>
        <td><span class="badge ${statusClass}">${data.status}</span></td>
        <td>${actionBtn}</td>
      `;
      tbody.appendChild(row);
    });
    
    // Update stats
    window.updateApplicationStats(allAppData);
  };
  
  window.updateApplicationStats = function(appData) {
    const stats = {
      total: Object.keys(appData).length,
      pending: 0,
      approved: 0,
      rejected: 0,
      inReview: 0
    };
    
    Object.values(appData).forEach(app => {
      switch(app.status) {
        case 'Pending': stats.pending++; break;
        case 'Approved': stats.approved++; break;
        case 'Rejected': stats.rejected++; break;
        case 'In Review': stats.inReview++; break;
      }
    });
    
    // Update stat chips
    const statChips = document.querySelectorAll('#page-applications .stat-chip-val');
    if (statChips.length >= 5) {
      statChips[0].textContent = stats.total;
      statChips[1].textContent = stats.pending;
      statChips[2].textContent = stats.approved;
      statChips[3].textContent = stats.rejected;
      statChips[4].textContent = stats.inReview;
    }
  };

  window.updateUICounters = function(type) {
    // Update badge counters in navigation
    if (type === 'applications') {
      const badge = document.querySelector('.nav-item[onclick*="applications"] .nav-badge');
      if (badge) {
        const current = parseInt(badge.textContent) || 0;
        badge.textContent = current + 1;
      }
      // Update applications table
      window.updateApplicationsTable();
    }
  };

  window.showImportPreview = function(data) {
    const preview = document.getElementById('import-preview');
    const content = document.getElementById('preview-content');

    if (data.length === 0) {
      content.innerHTML = '<p style="color:var(--muted)">No data found in file.</p>';
      preview.style.display = 'block';
      return;
    }

    // Create table
    let html = '<table style="width:100%;font-size:.8rem;border-collapse:collapse">';
    
    // Header
    if (data[0] && Array.isArray(data[0])) {
      html += '<thead><tr style="border-bottom:1px solid var(--border)">';
      data[0].forEach(header => {
        html += `<th style="padding:.5rem;text-align:left;background:var(--card2)">${header || ''}</th>`;
      });
      html += '</tr></thead>';
    }

    // Body (show first 10 rows)
    html += '<tbody>';
    const rowsToShow = Math.min(10, data.length - 1);
    for (let i = 1; i <= rowsToShow; i++) {
      if (data[i] && Array.isArray(data[i])) {
        html += '<tr style="border-bottom:1px solid rgba(255,255,255,.05)">';
        data[i].forEach(cell => {
          html += `<td style="padding:.5rem">${cell || ''}</td>`;
        });
        html += '</tr>';
      }
    }
    html += '</tbody></table>';

    if (data.length > 11) {
      html += `<p style="margin-top:1rem;font-size:.8rem;color:var(--muted)">Showing first 10 rows of ${data.length - 1} total rows.</p>`;
    }

    content.innerHTML = html;
    preview.style.display = 'block';
  };

  window.clearImport = function() {
    document.getElementById('import-file').value = '';
    document.getElementById('import-preview').style.display = 'none';
    document.getElementById('preview-content').innerHTML = '';
    showNotif('Import cleared.');
  };

  // Initialize dynamic tables
  updateApplicationsTable();
  updateCustomersTable();
});
</script>
</body>
</html>
