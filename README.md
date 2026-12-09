<!DOCTYPE html>
<html lang="es">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
  <meta http-equiv="X-UA-Compatible" content="IE=edge" />
  <meta name="theme-color" content="#0f294a" />
  <title>CUSTODIA EXPORTACION E IMPORTACION | Proval Cronos — SSO & PWA</title>
  <!-- jsPDF y AutoTable para informes PDF -->
  <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js"></script>
  <script src="https://cdnjs.cloudflare.com/ajax/libs/jspdf-autotable/3.8.2/jspdf.plugin.autotable.min.js"></script>
  <!-- MSAL Browser (@azure/msal-browser) para SSO OAuth 2.0 / Microsoft Entra ID -->
  <script src="https://alcdn.msauth.net/browser/2.38.3/js/msal-browser.min.js"></script>
  <style>
    :root {
      --primary: #0f294a;
      --primary-light: #1e40af;
      --accent: #b45309;
      --bg-main: #f1f5f9;
      --bg-card: #ffffff;
      --text-main: #0f172a;
      --text-muted: #475569;
      --border: #cbd5e1;
      --success: #15803d;
      --success-bg: #dcfce7;
      --warning: #b45309;
      --warning-bg: #fef3c7;
      --danger: #b91c1c;
      --danger-bg: #fee2e2;
      --info: #1d4ed8;
      --info-bg: #dbeafe;
      --sidebar-width: 275px;
    }

    * {
      box-sizing: border-box;
      margin: 0;
      padding: 0;
      font-family: 'Segoe UI', Roboto, Helvetica, Arial, sans-serif;
    }

    body {
      background: var(--bg-main);
      color: var(--text-main);
      display: flex;
      min-height: 100vh;
      overflow-x: hidden;
    }

    /* Pantalla de bloqueo SSO (Microsoft Entra ID / Azure) */
    .sso-lock-screen {
      position: fixed;
      inset: 0;
      background: linear-gradient(135deg, #09192f 0%, #0f294a 55%, #1e3a8a 100%);
      z-index: 9999;
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 20px;
    }
    .sso-lock-screen.hidden { display: none; }
    .sso-card {
      background: #ffffff;
      border-radius: 12px;
      max-width: 460px;
      width: 100%;
      padding: 32px 28px;
      box-shadow: 0 25px 50px -12px rgba(0, 0, 0, 0.5);
      text-align: center;
    }
    .sso-logo-badge {
      width: 58px;
      height: 58px;
      background: var(--accent);
      color: #fff;
      font-weight: 800;
      font-size: 1.5rem;
      border-radius: 12px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      margin-bottom: 14px;
    }
    .btn-ms-sso {
      background: #2f2f2f;
      color: #ffffff;
      width: 100%;
      padding: 12px 18px;
      border-radius: 6px;
      border: none;
      font-size: 0.95rem;
      font-weight: 600;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 12px;
      transition: 0.2s;
      margin-top: 14px;
    }
    .btn-ms-sso:hover { background: #1a1a1a; }
    .ms-squares {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 2px;
      width: 18px;
      height: 18px;
    }
    .ms-squares span:nth-child(1) { background: #f25022; }
    .ms-squares span:nth-child(2) { background: #7fba00; }
    .ms-squares span:nth-child(3) { background: #00a4ef; }
    .ms-squares span:nth-child(4) { background: #ffb900; }

    /* Banner superior */
    .env-banner {
      background: #1e293b;
      color: #f8fafc;
      font-size: 0.78rem;
      padding: 6px 16px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 8px;
      border-bottom: 2px solid var(--accent);
    }
    .env-banner span strong { color: #fbbf24; }

    /* Barra lateral */
    .sidebar {
      width: var(--sidebar-width);
      background: var(--primary);
      color: #fff;
      display: flex;
      flex-direction: column;
      position: fixed;
      top: 0;
      bottom: 0;
      left: 0;
      z-index: 100;
      transition: transform 0.25s ease;
    }

    .sidebar-header {
      padding: 18px 20px;
      border-bottom: 1px solid rgba(255, 255, 255, 0.12);
      display: flex;
      align-items: center;
      gap: 12px;
    }

    .brand-badge {
      width: 38px;
      height: 38px;
      background: var(--accent);
      border-radius: 6px;
      display: flex;
      align-items: center;
      justify-content: center;
      font-weight: 800;
      font-size: 1.1rem;
      flex-shrink: 0;
    }

    .sidebar-header h1 { font-size: 1.02rem; letter-spacing: 0.4px; line-height: 1.2; }
    .sidebar-header small { font-size: 0.72rem; color: #94a3b8; display: block; }

    .user-box {
      padding: 12px 18px;
      background: rgba(0, 0, 0, 0.22);
      border-bottom: 1px solid rgba(255, 255, 255, 0.08);
      font-size: 0.82rem;
    }

    .user-box select {
      width: 100%;
      margin-top: 6px;
      padding: 6px;
      border-radius: 4px;
      border: 1px solid #475569;
      background: #0f172a;
      color: #fff;
      font-size: 0.8rem;
    }

    .m365-auth-box {
      padding: 12px 18px;
      background: rgba(15, 23, 42, 0.55);
      border-bottom: 1px solid rgba(255, 255, 255, 0.08);
      font-size: 0.8rem;
    }

    .m365-connected-card {
      background: rgba(21, 128, 61, 0.22);
      border: 1px solid rgba(74, 222, 128, 0.45);
      border-radius: 6px;
      padding: 8px 10px;
      margin-bottom: 8px;
      line-height: 1.35;
    }

    .m365-status-tag {
      font-weight: 700;
      color: #86efac;
      margin-bottom: 3px;
      display: block;
    }

    .m365-user-name { font-weight: 600; color: #ffffff; word-break: break-word; }
    .m365-user-email { font-size: 0.74rem; color: #cbd5e1; word-break: break-all; }

    .nav-menu { flex: 1; padding: 10px 0; overflow-y: auto; }
    .nav-item {
      width: 100%;
      text-align: left;
      background: none;
      border: none;
      color: #cbd5e1;
      padding: 11px 20px;
      font-size: 0.88rem;
      cursor: pointer;
      display: flex;
      align-items: center;
      gap: 10px;
      border-left: 4px solid transparent;
      transition: 0.15s;
    }
    .nav-item:hover { background: rgba(255, 255, 255, 0.08); color: #fff; }
    .nav-item.active {
      background: rgba(255, 255, 255, 0.14);
      color: #fff;
      border-left-color: #fbbf24;
      font-weight: 600;
    }

    .main-wrapper {
      flex: 1;
      margin-left: var(--sidebar-width);
      display: flex;
      flex-direction: column;
      min-width: 0;
    }

    .topbar {
      background: var(--bg-card);
      padding: 14px 24px;
      border-bottom: 1px solid var(--border);
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 10px;
      position: sticky;
      top: 0;
      z-index: 50;
    }

    .mobile-toggle {
      display: none;
      background: var(--primary);
      color: #fff;
      border: none;
      padding: 8px 12px;
      border-radius: 4px;
      cursor: pointer;
    }

    .content-area { padding: 24px; max-width: 1400px; width: 100%; margin: 0 auto; }

    /* Tarjetas y Grid */
    .kpi-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(190px, 1fr));
      gap: 16px;
      margin-bottom: 24px;
    }

    .kpi-card {
      background: var(--bg-card);
      padding: 18px;
      border-radius: 8px;
      border: 1px solid var(--border);
      border-top: 4px solid var(--primary);
      box-shadow: 0 1px 2px rgba(0, 0, 0, 0.04);
    }
    .kpi-card.warn { border-top-color: var(--warning); }
    .kpi-card.danger { border-top-color: var(--danger); }
    .kpi-card.success { border-top-color: var(--success); }
    .kpi-title { font-size: 0.78rem; color: var(--text-muted); text-transform: uppercase; font-weight: 600; }
    .kpi-value { font-size: 1.85rem; font-weight: 700; margin-top: 6px; color: var(--text-main); }

    .card {
      background: var(--bg-card);
      border-radius: 8px;
      border: 1px solid var(--border);
      padding: 20px;
      margin-bottom: 20px;
      box-shadow: 0 1px 3px rgba(0, 0, 0, 0.04);
    }

    .card-header {
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 10px;
      padding-bottom: 12px;
      margin-bottom: 16px;
      border-bottom: 1px solid var(--border);
    }

    .card-title { font-size: 1.08rem; font-weight: 700; color: var(--primary); }

    /* Formularios */
    .form-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(230px, 1fr));
      gap: 14px;
      margin-bottom: 16px;
    }

    .form-group { display: flex; flex-direction: column; gap: 5px; text-align: left; }
    .form-group label { font-size: 0.82rem; font-weight: 600; color: var(--text-main); }
    .form-group label span.req { color: var(--danger); }

    input, select, textarea {
      padding: 9px 11px;
      border: 1px solid var(--border);
      border-radius: 5px;
      font-size: 0.9rem;
      background: #fff;
      color: var(--text-main);
      width: 100%;
    }

    input:focus, select:focus, textarea:focus {
      outline: none;
      border-color: var(--primary-light);
      box-shadow: 0 0 0 2px rgba(30, 64, 175, 0.15);
    }

    input:disabled, select:disabled, textarea:disabled {
      background: #f8fafc;
      color: #64748b;
      cursor: not-allowed;
    }

    /* Botones */
    .btn {
      padding: 9px 16px;
      border-radius: 5px;
      border: none;
      font-size: 0.88rem;
      font-weight: 600;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
      transition: 0.15s;
      text-decoration: none;
    }

    .btn:disabled { opacity: 0.5; cursor: not-allowed; }
    .btn-primary { background: var(--primary); color: #fff; }
    .btn-primary:hover:not(:disabled) { background: #1e3a8a; }
    .btn-success { background: var(--success); color: #fff; }
    .btn-success:hover:not(:disabled) { background: #166534; }
    .btn-warning { background: var(--warning); color: #fff; }
    .btn-warning:hover:not(:disabled) { background: #92400e; }
    .btn-danger { background: var(--danger); color: #fff; }
    .btn-danger:hover:not(:disabled) { background: #991b1b; }
    .btn-outlook { background: #0078d4; color: #fff; }
    .btn-outlook:hover:not(:disabled) { background: #106ebe; }
    .btn-outline { background: #fff; border: 1px solid var(--border); color: var(--text-main); }
    .btn-outline:hover:not(:disabled) { background: #f8fafc; }
    .btn-sm { padding: 5px 10px; font-size: 0.8rem; }
    .btn-block { width: 100%; }

    /* Badges */
    .badge { padding: 4px 9px; border-radius: 12px; font-size: 0.75rem; font-weight: 700; display: inline-block; }
    .badge-pendiente { background: #e2e8f0; color: #334155; }
    .badge-proceso { background: var(--info-bg); color: var(--info); }
    .badge-completado { background: var(--success-bg); color: var(--success); }
    .badge-incidencia { background: var(--danger-bg); color: var(--danger); }

    /* Tablas */
    .table-responsive { overflow-x: auto; }
    table { width: 100%; border-collapse: collapse; font-size: 0.86rem; }
    th, td { padding: 10px 12px; text-align: left; border-bottom: 1px solid var(--border); }
    th { background: #f8fafc; color: var(--primary); font-weight: 700; white-space: nowrap; }
    tr:hover td { background: #f8fafc; }

    /* Stepper de 6 Etapas */
    .stepper { display: grid; grid-template-columns: repeat(6, 1fr); gap: 8px; margin-bottom: 20px; }
    .step-btn {
      background: #fff;
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 10px 8px;
      text-align: left;
      cursor: pointer;
      transition: 0.15s;
    }
    .step-btn.active { border: 2px solid var(--primary); background: #eff6ff; }
    .step-btn.done { border-left: 4px solid var(--success); }
    .step-num { font-size: 0.72rem; font-weight: 700; color: var(--text-muted); text-transform: uppercase; }
    .step-name { font-size: 0.82rem; font-weight: 700; color: var(--text-main); margin: 3px 0; }
    .progress-bar { height: 5px; background: #e2e8f0; border-radius: 3px; overflow: hidden; margin-top: 6px; }
    .progress-fill { height: 100%; background: var(--success); transition: width 0.3s; }

    /* Checklist */
    .checklist-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(270px, 1fr));
      gap: 10px;
      margin-bottom: 16px;
    }
    .check-item {
      display: flex;
      align-items: center;
      gap: 10px;
      padding: 9px 12px;
      background: #f8fafc;
      border: 1px solid var(--border);
      border-radius: 5px;
      cursor: pointer;
      font-size: 0.86rem;
    }
    .check-item input[type="checkbox"] { width: 18px; height: 18px; accent-color: var(--primary); cursor: pointer; }

    /* Firmas Canvas */
    .sig-grid {
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(300px, 1fr));
      gap: 16px;
      margin-top: 12px;
    }
    .sig-box { border: 1px solid var(--border); border-radius: 6px; padding: 14px; background: #f8fafc; }
    .sig-canvas-wrap {
      background: #fff;
      border: 1px dashed #94a3b8;
      border-radius: 4px;
      margin: 10px 0;
      touch-action: none;
      position: relative;
      height: 140px;
    }
    canvas.sig-pad { width: 100%; height: 140px; display: block; cursor: crosshair; }
    .sig-locked { background: #f0fdf4; border: 1px solid #86efac; padding: 10px; border-radius: 5px; }
    .sig-locked img { max-height: 90px; border-bottom: 1px solid #cbd5e1; display: block; margin-bottom: 6px; }

    /* Módulo Fotográfico */
    .photo-capture-panel {
      background: #f8fafc;
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 14px;
      margin-bottom: 14px;
    }
    .photo-actions-row {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
      align-items: center;
      margin-top: 10px;
    }
    .photo-preview-strip {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(150px, 1fr));
      gap: 10px;
      margin-top: 12px;
    }
    .photo-draft-card {
      position: relative;
      border: 1px solid var(--border);
      border-radius: 6px;
      background: #fff;
      overflow: hidden;
    }
    .photo-draft-card img {
      width: 100%;
      height: 105px;
      object-fit: cover;
      display: block;
    }
    .photo-draft-info {
      padding: 6px 8px;
      font-size: 0.72rem;
      color: var(--text-muted);
    }
    .photo-remove-btn {
      position: absolute;
      top: 6px;
      right: 6px;
      background: rgba(185, 28, 28, 0.92);
      color: #fff;
      border: none;
      border-radius: 4px;
      padding: 2px 7px;
      font-size: 0.72rem;
      font-weight: 700;
      cursor: pointer;
    }

    .photo-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(185px, 1fr));
      gap: 12px;
      margin-top: 12px;
    }
    .photo-card {
      border: 1px solid var(--border);
      border-radius: 6px;
      overflow: hidden;
      background: #fff;
      position: relative;
    }
    .photo-card img { width: 100%; height: 135px; object-fit: cover; display: block; }
    .photo-meta { padding: 8px; font-size: 0.76rem; }

    /* Modal */
    .modal-backdrop {
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.65);
      display: none;
      align-items: center;
      justify-content: center;
      z-index: 200;
      padding: 16px;
    }
    .modal-backdrop.open { display: flex; }
    .modal-box {
      background: #fff;
      border-radius: 8px;
      max-width: 780px;
      width: 100%;
      max-height: 92vh;
      overflow-y: auto;
      padding: 22px;
      box-shadow: 0 20px 25px -5px rgba(0, 0, 0, 0.25);
    }

    .code-block {
      background: #0f172a;
      color: #e2e8f0;
      padding: 14px;
      border-radius: 6px;
      font-family: 'Courier New', monospace;
      font-size: 0.8rem;
      overflow-x: auto;
      white-space: pre;
      max-height: 360px;
      margin-top: 8px;
    }

    .alert {
      padding: 12px 16px;
      border-radius: 6px;
      margin-bottom: 14px;
      font-size: 0.88rem;
      border-left: 4px solid;
      text-align: left;
    }
    .alert-danger { background: var(--danger-bg); border-color: var(--danger); color: #7f1d1d; }
    .alert-warning { background: var(--warning-bg); border-color: var(--warning); color: #78350f; }
    .alert-info { background: var(--info-bg); border-color: var(--info); color: #1e3a8a; }
    .alert-success { background: var(--success-bg); border-color: var(--success); color: #14532d; }

    .toast-banner {
      position: fixed;
      bottom: 20px;
      right: 20px;
      max-width: 440px;
      z-index: 10000;
      display: none;
      box-shadow: 0 10px 25px rgba(0, 0, 0, 0.2);
    }
    .toast-banner.show { display: block; }

    .outlook-attachment-chip {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      background: #f1f5f9;
      border: 1px solid var(--border);
      border-radius: 4px;
      padding: 5px 10px;
      font-size: 0.78rem;
      margin: 3px 4px 3px 0;
    }

    @media (max-width: 960px) {
      .sidebar { transform: translateX(-100%); }
      .sidebar.open { transform: translateX(0); }
      .main-wrapper { margin-left: 0; }
      .mobile-toggle { display: inline-block; }
      .stepper { grid-template-columns: repeat(2, 1fr); }
    }
  </style>
</head>
<body>

  <!-- PANTALLA DE INICIO DE SESIÓN OBLIGATORIA SSO (MICROSOFT ENTRA ID / AZURE) -->
  <div id="ssoLockScreen" class="sso-lock-screen">
    <div class="sso-card">
      <div class="sso-logo-badge">Au</div>
      <h2 style="color:var(--primary); font-size:1.3rem; margin-bottom:4px;">PROVAL CRONOS</h2>
      <p style="color:var(--text-muted); font-size:0.86rem; margin-bottom:18px;">
        Sistema de Trazabilidad y Cadena de Custodia<br/>Autenticación Corporativa Única (SSO)
      </p>

      <div id="ssoStatusAlert" class="alert alert-info" style="font-size:0.82rem;">
        Inicie sesión con su cuenta corporativa de <strong>Microsoft Entra ID / Azure</strong> para acceder a las operaciones.
      </div>

      <button type="button" class="btn-ms-sso" onclick="loginWithSSO()">
        <span class="ms-squares"><span></span><span></span><span></span><span></span></span>
        <span>Iniciar sesión con Microsoft Entra ID (SSO)</span>
      </button>

      <div style="margin-top:16px; border-top:1px solid var(--border); padding-top:12px;">
        <button type="button" class="btn btn-outline btn-sm btn-block" onclick="toggleSsoSetupPanel()">
          ⚙️ Configurar Tenant / Client ID de Azure
        </button>

        <div id="ssoSetupPanel" style="display:none; margin-top:12px; background:#f8fafc; padding:12px; border-radius:6px; border:1px solid var(--border);">
          <div class="form-group" style="margin-bottom:8px;">
            <label>Application (Client) ID <span class="req">*</span></label>
            <input type="text" id="ssoInitClientId" placeholder="00000000-0000-0000-0000-000000000000" />
          </div>
          <div class="form-group" style="margin-bottom:8px;">
            <label>Directory (Tenant) ID o Authority</label>
            <input type="text" id="ssoInitAuthority" placeholder="https://login.microsoftonline.com/common" />
          </div>
          <div class="form-group" style="margin-bottom:10px;">
            <label style="display:flex; align-items:center; gap:6px; cursor:pointer; font-weight:normal;">
              <input type="checkbox" id="ssoInitEnforce" style="width:auto;" checked />
              Exigir SSO obligatorio al iniciar (desmarcar solo para pruebas offline)
            </label>
          </div>
          <button type="button" class="btn btn-primary btn-sm btn-block" onclick="saveInitialSsoSettings()">
            Guardar Configuración SSO
          </button>
        </div>
      </div>
    </div>
  </div>

  <!-- BARRA LATERAL -->
  <aside class="sidebar" id="sidebar">
    <div class="sidebar-header">
      <div class="brand-badge">Au</div>
      <div>
        <h1>CUSTODIA EXPORT/IMPORT</h1>
        <small>Proval Cronos • SSO & PWA</small>
      </div>
    </div>

    <!-- Sección de Autenticación Microsoft Entra ID (SSO) -->
    <div class="m365-auth-box" id="m365AuthContainer"></div>

    <div class="user-box">
      <div style="color:#94a3b8; font-size:0.72rem;">OPERADOR ACTIVO EN CAMPO (ROL)</div>
      <select id="activeUserSelect" onchange="switchActiveUser(this.value)"></select>
    </div>

    <nav class="nav-menu">
      <button class="nav-item active" data-view="dashboard" onclick="navigate('dashboard')">📊 Dashboard Operaciones Proval</button>
      <button class="nav-item" data-view="nuevo" onclick="navigate('nuevo')">➕ Crear Nuevo Servicio</button>
      <button class="nav-item" data-view="proceso" onclick="navigate('proceso')">⏳ Servicios en Proceso</button>
      <button class="nav-item" data-view="finalizados" onclick="navigate('finalizados')">✅ Servicios Finalizados</button>
      <button class="nav-item" data-view="historial" onclick="navigate('historial')">📜 Historial & Auditoría</button>
      <button class="nav-item" data-view="informes" onclick="navigate('informes')">📄 Consulta e Informes PDF</button>
      <button class="nav-item" data-view="correos" onclick="navigate('correos')">✉️ Destinatarios, SSO y PWA</button>
      <button class="nav-item" data-view="usuarios" onclick="navigate('usuarios')">👥 Usuarios y Responsables</button>
      <button class="nav-item" data-view="arquitectura" onclick="navigate('arquitectura')">⚙️ Arquitectura Azure & Manual</button>
    </nav>
  </aside>

  <!-- CONTENIDO PRINCIPAL -->
  <div class="main-wrapper">
    <div class="env-banner">
      <span><strong>PROVAL CRONOS</strong> • Cadena de Custodia</span>
      <span id="m365TopStatus">SSO Entra ID: Verificando sesión...</span>
    </div>

    <header class="topbar">
      <div style="display:flex; align-items:center; gap:12px;">
        <button class="mobile-toggle" onclick="toggleSidebar()">☰ Menú</button>
        <h2 id="pageTitle" style="font-size:1.15rem; color:var(--primary);">Dashboard de Operaciones Proval</h2>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
        <button type="button" id="installPwaBtn" class="btn btn-outlook btn-sm" style="display:none;" onclick="promptInstallPWA()">📲 Instalar App PWA</button>
        <button type="button" class="btn btn-outline btn-sm" onclick="exportBackupJSON()">💾 Respaldo JSON</button>
        <label class="btn btn-outline btn-sm" style="margin:0; cursor:pointer;">
          📂 Restaurar
          <input type="file" accept=".json" style="display:none" onchange="importBackupJSON(event)" />
        </label>
      </div>
    </header>

    <main class="content-area" id="appContent"></main>
  </div>

  <!-- NOTIFICACIÓN AMIGABLE FLOTANTE -->
  <div id="userNoticeToast" class="toast-banner alert alert-info" role="alert"></div>

  <!-- MODAL DE INCIDENCIAS -->
  <div class="modal-backdrop" id="incidentModal">
    <div class="modal-box">
      <div class="card-header">
        <h3 class="card-title">⚠️ Registrar / Gestionar Incidencia Operativa</h3>
        <button class="btn btn-outline btn-sm" type="button" onclick="closeModal('incidentModal')">✕</button>
      </div>
      <form id="incidentForm" onsubmit="saveIncident(event)">
        <input type="hidden" id="incServiceId" />
        <div class="form-grid">
          <div class="form-group">
            <label>Etapa donde ocurrió <span class="req">*</span></label>
            <select id="incStage" required>
              <option value="Etapa 1: Recepción y Pesaje en Aduana">Etapa 1: Recepción y Pesaje en Aduana</option>
              <option value="Etapa 2: Resguardo en Aduana">Etapa 2: Resguardo en Aduana</option>
              <option value="Etapa 3: Proceso de Escáner">Etapa 3: Proceso de Escáner</option>
              <option value="Etapa 4: Retorno a Unidad">Etapa 4: Retorno a Unidad</option>
              <option value="Etapa 5: Ingreso a Pista y Aerolínea">Etapa 5: Ingreso a Pista y Aerolínea</option>
            </select>
          </div>
          <div class="form-group">
            <label>Tipo de Incidencia <span class="req">*</span></label>
            <select id="incType" required>
              <option value="Diferencia de peso">Diferencia de peso</option>
              <option value="Diferencia en cantidad de bultos">Diferencia en cantidad de bultos</option>
              <option value="Marchamo incorrecto">Marchamo incorrecto</option>
              <option value="Marchamo dañado">Marchamo dañado</option>
              <option value="Empaque deteriorado">Empaque deteriorado</option>
              <option value="Demora operativa">Demora operativa</option>
              <option value="Diferencia documental">Diferencia documental</option>
              <option value="Observación de inspección">Observación de inspección</option>
              <option value="Otra incidencia">Otra incidencia</option>
            </select>
          </div>
          <div class="form-group">
            <label>Severidad <span class="req">*</span></label>
            <select id="incSeverity" required>
              <option value="CRITICA">CRÍTICA (Bloquea cierre hasta resolución)</option>
              <option value="MODERADA">MODERADA (Observación operativa)</option>
            </select>
          </div>
          <div class="form-group">
            <label>Responsable que reporta <span class="req">*</span></label>
            <input type="text" id="incReporter" required />
          </div>
        </div>
        <div class="form-group" style="margin-bottom:12px;">
          <label>Descripción detallada <span class="req">*</span></label>
          <textarea id="incDesc" rows="3" required placeholder="Describa exactamente los hechos, números de marchamo o bultos afectados..."></textarea>
        </div>
        <div class="form-grid">
          <div class="form-group">
            <label>Evidencia Fotográfica (Opcional)</label>
            <input type="file" id="incPhoto" accept="image/*" capture="environment" onchange="handleIncidentPhotoChange(event)" />
            <small id="incPhotoInfo" style="color:var(--text-muted); font-size:0.75rem;"></small>
          </div>
          <div class="form-group">
            <label>Estado de la incidencia</label>
            <select id="incStatus">
              <option value="ABIERTA">ABIERTA (Pendiente de resolución)</option>
              <option value="RESUELTA">RESUELTA / AUTORIZADA</option>
            </select>
          </div>
        </div>
        <div class="form-grid">
          <div class="form-group">
            <label>Acción correctiva / Autorización</label>
            <input type="text" id="incAction" placeholder="Requerido si el estado es RESUELTA" />
          </div>
          <div class="form-group">
            <label>Responsable de resolver</label>
            <input type="text" id="incResolver" />
          </div>
        </div>
        <div style="display:flex; justify-content:flex-end; gap:10px; margin-top:14px;">
          <button type="button" class="btn btn-outline" onclick="closeModal('incidentModal')">Cancelar</button>
          <button type="submit" class="btn btn-danger">Guardar Incidencia</button>
        </div>
      </form>
    </div>
  </div>

  <!-- MODAL DE RECTIFICACIÓN (TRAZABILIDAD INMUTABLE) -->
  <div class="modal-backdrop" id="rectifyModal">
    <div class="modal-box">
      <div class="card-header">
        <h3 class="card-title">🔒 Registro Formal de Rectificación</h3>
        <button class="btn btn-outline btn-sm" type="button" onclick="closeModal('rectifyModal')">✕</button>
      </div>
      <div class="alert alert-warning">
        Esta operación está cerrada. Los datos originales no se sobrescriben; se registrará una nota de rectificación auditada.
      </div>
      <form onsubmit="submitRectification(event)">
        <input type="hidden" id="rectServiceId" />
        <div class="form-group" style="margin-bottom:12px;">
          <label>Campo o Dato a Rectificar <span class="req">*</span></label>
          <input type="text" id="rectField" required placeholder="Ej. Peso Neto Etapa 1 / Matrícula de Aeronave Etapa 5" />
        </div>
        <div class="form-grid">
          <div class="form-group">
            <label>Valor Original Registrado <span class="req">*</span></label>
            <input type="text" id="rectOldVal" required />
          </div>
          <div class="form-group">
            <label>Nuevo Valor Rectificado <span class="req">*</span></label>
            <input type="text" id="rectNewVal" required />
          </div>
        </div>
        <div class="form-group" style="margin-bottom:14px;">
          <label>Justificación Obligatoria <span class="req">*</span></label>
          <textarea id="rectReason" rows="3" required placeholder="Explique el motivo documental u operativo de esta corrección..."></textarea>
        </div>
        <div style="display:flex; justify-content:flex-end; gap:10px;">
          <button type="button" class="btn btn-outline" onclick="closeModal('rectifyModal')">Cancelar</button>
          <button type="submit" class="btn btn-primary">Registrar Rectificación</button>
        </div>
      </form>
    </div>
  </div>

  <!-- MODAL DE DESPACHO DE CORREO VÍA PWA (OUTLOOK PWA / WEB SHARE / MAILTO) -->
  <div class="modal-backdrop" id="outlookComposerModal">
    <div class="modal-box">
      <div class="card-header">
        <h3 class="card-title">✉️ Abrir Cliente de Correo PWA — Informe Consolidado</h3>
        <button class="btn btn-outline btn-sm" type="button" onclick="closeModal('outlookComposerModal')">✕</button>
      </div>
      <div class="alert alert-info">
        <strong>Modo PWA Activo:</strong> Al continuar, se descargará el Informe PDF y se abrirá tu aplicación de correo instalada (<strong>Outlook PWA / App nativa</strong>) con los destinatarios, asunto y cuerpo precargados. En dispositivos móviles o compatibles con <em>Web Share</em>, el PDF y las fotos se adjuntarán automáticamente.
      </div>
      <form id="outlookComposerForm" onsubmit="launchPwaMailComposer(event)">
        <input type="hidden" id="outlookServiceId" />
        <div class="form-group" style="margin-bottom:12px;">
          <label>Destinatarios (separados por coma) <span class="req">*</span></label>
          <input type="text" id="outlookToInput" required placeholder="correo1@empresa.com, correo2@empresa.com" />
        </div>
        <div class="form-group" style="margin-bottom:12px;">
          <label>Asunto <span class="req">*</span></label>
          <input type="text" id="outlookSubjectInput" required />
        </div>
        <div class="form-group" style="margin-bottom:12px;">
          <label>Cuerpo del Mensaje <span class="req">*</span></label>
          <textarea id="outlookBodyInput" rows="7" required></textarea>
        </div>
        <div class="form-group" style="margin-bottom:16px;">
          <label>Archivos Preparados para la PWA (PDF + Evidencias Fotográficas)</label>
          <div id="outlookAttachmentsList" style="padding:8px; border:1px solid var(--border); border-radius:6px; background:#f8fafc;"></div>
        </div>
        <div style="display:flex; justify-content:flex-end; gap:10px; flex-wrap:wrap;">
          <button type="button" class="btn btn-outline" onclick="closeModal('outlookComposerModal')">Cancelar</button>
          <button type="button" class="btn btn-outline" onclick="openOutlookWebPwaDirect()">🌐 Abrir Outlook Web PWA</button>
          <button type="submit" id="outlookSendSubmitBtn" class="btn btn-outlook">📲 Abrir App de Correo PWA</button>
        </div>
      </form>
    </div>
  </div>

<script>
/* ============================================================================
   1. CONFIGURACIÓN PWA (MANIFEST + SERVICE WORKER DINÁMICO)
   ============================================================================ */
let deferredPwaPrompt = null;

function initPWACapabilities() {
  // 1. Generar Manifest PWA dinámicamente para permitir instalación como App
  const manifestData = {
    name: 'Proval Cronos — Cadena de Custodia',
    short_name: 'Proval Cronos',
    description: 'Sistema SSO de Trazabilidad y Cadena de Custodia de Valores y Oro',
    start_url: window.location.href,
    display: 'standalone',
    background_color: '#0f294a',
    theme_color: '#0f294a',
    icons: [
      {
        src: "data:image/svg+xml;charset=utf-8," + encodeURIComponent('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 192 192"><rect width="192" height="192" rx="32" fill="#0f294a"/><rect x="24" y="24" width="144" height="144" rx="22" fill="#b45309"/><text x="96" y="122" font-family="Arial,sans-serif" font-weight="bold" font-size="84" fill="#ffffff" text-anchor="middle">Au</text></svg>'),
        sizes: '192x192',
        type: 'image/svg+xml'
      }
    ]
  };

  const manifestBlob = new Blob([JSON.stringify(manifestData)], { type: 'application/manifest+json' });
  const manifestUrl = URL.createObjectURL(manifestBlob);
  const linkEl = document.createElement('link');
  linkEl.rel = 'manifest';
  linkEl.href = manifestUrl;
  document.head.appendChild(linkEl);

  // 2. Capturar evento de instalación PWA
  window.addEventListener('beforeinstallprompt', (e) => {
    e.preventDefault();
    deferredPwaPrompt = e;
    const installBtn = document.getElementById('installPwaBtn');
    if (installBtn) installBtn.style.display = 'inline-flex';
  });

  // 3. Registrar Service Worker ligero para soporte PWA
  if ('serviceWorker' in navigator && (window.location.protocol === 'https:' || window.location.hostname === 'localhost' || window.location.hostname === '127.0.0.1')) {
    const swCode = `
      self.addEventListener('install', (e) => self.skipWaiting());
      self.addEventListener('activate', (e) => self.clients.claim());
      self.addEventListener('fetch', (e) => {});
    `;
    const swBlob = new Blob([swCode], { type: 'application/javascript' });
    navigator.serviceWorker.register(URL.createObjectURL(swBlob)).catch(() => {});
  }
}

async function promptInstallPWA() {
  if (!deferredPwaPrompt) {
    showFriendlyNotice('Use el menú de su navegador ("Instalar aplicación" o "Agregar a pantalla de inicio").', 'info');
    return;
  }
  deferredPwaPrompt.prompt();
  const choice = await deferredPwaPrompt.userChoice;
  if (choice && choice.outcome === 'accepted') {
    deferredPwaPrompt = null;
    const installBtn = document.getElementById('installPwaBtn');
    if (installBtn) installBtn.style.display = 'none';
  }
}

/* ============================================================================
   2. CONFIGURACIÓN GENERAL, PERSISTENCIA (IndexedDB) Y ESTADO GLOBAL
   ============================================================================ */
const DB_NAME = 'PruebaCrono_CustodiaGold_v3';
const DB_VERSION = 3;
let dbInstance = null;

const PHOTO_MAX_WIDTH = 1280;
const PHOTO_MAX_HEIGHT = 1280;
const PHOTO_JPEG_QUALITY = 0.72;
const PHOTO_MAX_BYTES = 450 * 1024;

const STATE = {
  currentView: 'dashboard',
  selectedServiceId: null,
  activeStage: 1,
  activeUserId: 'USR-001',
  services: [],
  users: [],
  recipients: [],
  m365Config: {
    clientId: '', // Application (Client) ID de Microsoft Entra ID / Azure
    authority: 'https://login.microsoftonline.com/common', // O https://login.microsoftonline.com/<TU_TENANT_ID>
    enforceSSO: true, // Exige inicio de sesión SSO antes de operar
    institutionalHeader: 'DIVISIÓN DE TRASLADO DE VALORES Y METALES PRECIOSOS — PROVAL CRONOS'
  },
  m365Account: null,
  stagedPhotos: [],
  stagedIncidentPhoto: null,
  pendingPwaMailPayload: null,
  signatureListenersBound: false
};

const canvasStrokeRegistry = new Map();

function showFriendlyNotice(message, type = 'info') {
  const toast = document.getElementById('userNoticeToast');
  if (!toast) return;
  toast.className = `toast-banner show alert alert-${type}`;
  toast.textContent = message;
  clearTimeout(showFriendlyNotice._timer);
  showFriendlyNotice._timer = setTimeout(() => {
    toast.classList.remove('show');
  }, 5500);
}

function openDB() {
  return new Promise((resolve, reject) => {
    if (dbInstance) {
      resolve(dbInstance);
      return;
    }
    if (!window.indexedDB) {
      reject(new Error('INDEXEDDB_UNAVAILABLE'));
      return;
    }
    const req = window.indexedDB.open(DB_NAME, DB_VERSION);
    req.onupgradeneeded = (e) => {
      const db = e.target.result;
      if (!db.objectStoreNames.contains('services')) {
        db.createObjectStore('services', { keyPath: 'id' });
      }
      if (!db.objectStoreNames.contains('settings')) {
        db.createObjectStore('settings', { keyPath: 'key' });
      }
    };
    req.onsuccess = (e) => {
      dbInstance = e.target.result;
      dbInstance.onversionchange = () => {
        dbInstance.close();
        dbInstance = null;
      };
      resolve(dbInstance);
    };
    req.onerror = (e) => reject(e.target.error || new Error('INDEXEDDB_ERROR'));
  });
}

async function dbPut(storeName, value) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readwrite');
    tx.objectStore(storeName).put(value);
    tx.oncomplete = () => resolve();
    tx.onerror = (e) => reject(e.target.error || new Error('DB_WRITE_ERROR'));
    tx.onabort = (e) => reject(e.target.error || new Error('DB_ABORT_ERROR'));
  });
}

async function dbGetAll(storeName) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readonly');
    const req = tx.objectStore(storeName).getAll();
    req.onsuccess = () => resolve(Array.isArray(req.result) ? req.result : []);
    req.onerror = (e) => reject(e.target.error || new Error('DB_READ_ERROR'));
  });
}

async function dbGet(storeName, key) {
  const db = await openDB();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(storeName, 'readonly');
    const req = tx.objectStore(storeName).get(key);
    req.onsuccess = () => resolve(req.result ? req.result.value : null);
    req.onerror = (e) => reject(e.target.error || new Error('DB_READ_KEY_ERROR'));
  });
}

/* ============================================================================
   3. SSO MICROSOFT ENTRA ID / AZURE (MSAL.js + ssoSilent + loginPopup)
   ============================================================================ */
const SSO_SCOPES = ['User.Read', 'profile', 'openid', 'email'];
let msalClientInstance = null;

function createMsalInstance() {
  if (!window.msal || !window.msal.PublicClientApplication) {
    throw new Error('MSAL_LIB_MISSING');
  }
  const clientId = (STATE.m365Config.clientId || '').trim();
  if (!clientId) {
    throw new Error('M365_CLIENT_ID_MISSING');
  }

  let authority = (STATE.m365Config.authority || 'https://login.microsoftonline.com/common').trim();
  // Si el usuario ingresó solo el GUID del Tenant ID, construir la URL completa automáticamente
  if (authority && !authority.startsWith('http')) {
    authority = `https://login.microsoftonline.com/${authority}`; }  const redirectUri = window.location.origin + window.location.pathname;  return new window.msal.PublicClientApplication({ auth: { clientId, authority, redirectUri, navigateToLoginRequestUrl: true }, cache: { cacheLocation: 'localStorage', storeAuthStateInCookie: true } }); }  function toggleSsoSetupPanel() { const panel = document.getElementById('ssoSetupPanel'); if (!panel) return; const isHidden = panel.style.display === 'none'; panel.style.display = isHidden ? 'block' : 'none'; if (isHidden) { document.getElementById('ssoInitClientId').value = STATE.m365Config.clientId \vert{}\vert{} ''; document.getElementById('ssoInitAuthority').value = STATE.m365Config.authority \vert{}\vert{} 'https://login.microsoftonline.com/common'; document.getElementById('ssoInitEnforce').checked = STATE.m365Config.enforceSSO !== false; } }  async function saveInitialSsoSettings() { const clientId = (document.getElementById('ssoInitClientId')?.value \vert{}\vert{} '').trim(); let authority = (document.getElementById('ssoInitAuthority')?.value \vert{}\vert{} 'https://login.microsoftonline.com/common').trim(); const enforceSSO = Boolean(document.getElementById('ssoInitEnforce')?.checked);  if (authority && !authority.startsWith('http')) { authority = `https://login.microsoftonline.com/${authority}`;
  }

  STATE.m365Config.clientId = clientId;
  STATE.m365Config.authority = authority || 'https://login.microsoftonline.com/common';
  STATE.m365Config.enforceSSO = enforceSSO;
  msalClientInstance = null;

  await dbPut('settings', { key: 'm365Config', value: STATE.m365Config });
  await initializeSSOSession();
  showFriendlyNotice('Parámetros SSO de Microsoft Entra ID guardados.', 'success');
}

async function syncSsoUserToOperators(account, graphProfile = null) {
  if (!account) return;
  const email = (graphProfile && (graphProfile.mail || graphProfile.userPrincipalName)) || account.username || '';
  const name = (graphProfile && graphProfile.displayName) || account.name || email;
  const jobTitle = (graphProfile && graphProfile.jobTitle) || 'Operador Autenticado SSO';
  const empCode = (graphProfile && graphProfile.employeeId) || ('SSO-' + email.split('@')[0].toUpperCase().slice(0, 8));

  let existing = STATE.users.find((u) => u.email && u.email.toLowerCase() === email.toLowerCase());
  if (!existing) {
    existing = STATE.users.find((u) => u.name.toLowerCase() === name.toLowerCase());
  }

  if (existing) {
    existing.name = name;
    existing.email = email;
    if (graphProfile && graphProfile.jobTitle) existing.title = graphProfile.jobTitle;
    existing.active = true;
    STATE.activeUserId = existing.id;
  } else {
    const newUsr = {
      id: 'USR-SSO-' + Date.now(),
      code: empCode,
      name,
      email,
      role: 'SUPERVISOR',
      title: jobTitle,
      active: true
    };
    STATE.users.unshift(newUsr);
    STATE.activeUserId = newUsr.id;
  }

  await dbPut('settings', { key: 'users', value: STATE.users });
  renderUserSelector();
}

function updateSsoLockScreenVisibility() {
  const lockScreen = document.getElementById('ssoLockScreen');
  if (!lockScreen) return;

  const isAuthenticated = Boolean(STATE.m365Account && STATE.m365Account.username);
  const mustLock = STATE.m365Config.enforceSSO !== false && !isAuthenticated;

  lockScreen.classList.toggle('hidden', !mustLock);
}

async function initializeSSOSession() {
  const statusAlert = document.getElementById('ssoStatusAlert');
  try {
    if (!STATE.m365Config.clientId) {
      STATE.m365Account = null;
      if (statusAlert) {
        statusAlert.className = 'alert alert-warning';
        statusAlert.innerHTML = 'Falta configurar el <strong>Application (Client) ID</strong> de Azure / Entra ID. Pulse <em>Configurar Tenant / Client ID</em> abajo.';
      }
      renderM365AuthUI();
      updateSsoLockScreenVisibility();
      return;
    }

    msalClientInstance = createMsalInstance();
    if (typeof msalClientInstance.initialize === 'function') {
      await msalClientInstance.initialize();
    }

    // Manejar respuesta si viene de un loginRedirect
    const redirectResponse = await msalClientInstance.handleRedirectPromise();
    if (redirectResponse && redirectResponse.account) {
      await handleSuccessfulSsoToken(redirectResponse);
      return;
    }

    // 1. Verificar cuentas en caché local
    const accounts = msalClientInstance.getAllAccounts();
    if (accounts && accounts.length > 0) {
      const account = accounts[0];
      try {
        const silentResp = await msalClientInstance.acquireTokenSilent({
          scopes: SSO_SCOPES,
          account
        });
        await handleSuccessfulSsoToken(silentResp);
        return;
      } catch (_) {
        STATE.m365Account = {
          account,
          name: account.name || account.username,
          username: account.username
        };
        await syncSsoUserToOperators(account);
        renderM365AuthUI();
        updateSsoLockScreenVisibility();
        return;
      }
    }

    // 2. Intentar Single Sign-On silencioso (ssoSilent) si el usuario ya tiene sesión en Windows/Edge/M365
    try {
      const ssoResp = await msalClientInstance.ssoSilent({
        scopes: SSO_SCOPES
      });
      if (ssoResp && ssoResp.account) {
        await handleSuccessfulSsoToken(ssoResp);
        return;
      }
    } catch (_) {
      // Si requiere interacción, esperar a que el usuario pulse el botón SSO
    }

    STATE.m365Account = null;
  } catch (err) {
    STATE.m365Account = null;
  }
  renderM365AuthUI();
  updateSsoLockScreenVisibility();
}

async function handleSuccessfulSsoToken(authResponse) {
  const activeAcc = authResponse.account;
  let profile = null;
  try {
    if (authResponse.accessToken) {
      profile = await fetchMicrosoftGraphProfile(authResponse.accessToken);
    }
  } catch (_) {}

  const displayName = (profile && profile.displayName) || (activeAcc && activeAcc.name) || '';
  const emailAddr = (profile && (profile.mail || profile.userPrincipalName)) || (activeAcc && activeAcc.username) || '';

  STATE.m365Account = {
    account: activeAcc,
    name: displayName || emailAddr || 'Usuario Microsoft Entra ID',
    username: emailAddr
  };

  await syncSsoUserToOperators(activeAcc, profile);
  renderM365AuthUI();
  updateSsoLockScreenVisibility();
  renderView();
}

async function loginWithSSO() {
  if (!navigator.onLine) {
    showFriendlyNotice('Sin conexión a internet. Conéctese a la red para iniciar sesión con Microsoft Entra ID.', 'danger');
    return;
  }

  if (!STATE.m365Config.clientId) {
    const panel = document.getElementById('ssoSetupPanel');
    if (panel) panel.style.display = 'block';
    showFriendlyNotice('Ingrese primero el Application (Client) ID de Microsoft Entra ID / Azure.', 'warning');
    return;
  }

  try {
    msalClientInstance = createMsalInstance();
    if (typeof msalClientInstance.initialize === 'function') {
      await msalClientInstance.initialize();
    }

    const loginResponse = await msalClientInstance.loginPopup({
      scopes: SSO_SCOPES,
      prompt: 'select_account'
    });

    await handleSuccessfulSsoToken(loginResponse);
    showFriendlyNotice(`Sesión SSO iniciada como ${STATE.m365Account.name}.`, 'success');
  } catch (err) {
    const msg = (err && err.message) ? err.message : 'No fue posible completar el inicio de sesión SSO con Microsoft.';
    showFriendlyNotice(`Error SSO: ${msg}`, 'danger'); } }  async function logoutSSO() { try { if (msalClientInstance && STATE.m365Account && STATE.m365Account.account) { await msalClientInstance.logoutPopup({ account: STATE.m365Account.account }); } } catch (_) {} STATE.m365Account = null; renderM365AuthUI(); renderUserSelector(); updateSsoLockScreenVisibility(); showFriendlyNotice('Sesión SSO de Microsoft cerrada.', 'info'); }  async function fetchMicrosoftGraphProfile(accessToken) { const resp = await fetch('https://graph.microsoft.com/v1.0/me', { headers: { Authorization: `Bearer ${accessToken}` }
  });
  if (!resp.ok) throw new Error('GRAPH_PROFILE_ERROR');
  return resp.json();
}

function renderM365AuthUI() {
  const container = document.getElementById('m365AuthContainer');
  const topStatus = document.getElementById('m365TopStatus');
  if (!container) return;

  if (STATE.m365Account && STATE.m365Account.username) {
    if (topStatus) {
      topStatus.textContent = `SSO Entra ID Activo: ${STATE.m365Account.username}`;
    }
    container.innerHTML = `
      <div class="m365-connected-card">
        <span class="m365-status-tag">✅ SSO Entra ID Verificado</span>
        <div class="m365-user-name">${escapeHTML(STATE.m365Account.name)}</div>
        <div class="m365-user-email">${escapeHTML(STATE.m365Account.username)}</div>
      </div>
      <button type="button" class="btn btn-outline btn-sm btn-block" onclick="logoutSSO()">Cerrar sesión SSO</button>
    `;
  } else {
    if (topStatus) {
      topStatus.textContent = 'SSO Entra ID: Sesión no iniciada (Modo local)';
    }
    container.innerHTML = `
      <div style="color:#cbd5e1; font-size:0.74rem; margin-bottom:6px;">AUTENTICACIÓN MICROSOFT SSO</div>
      <button type="button" class="btn btn-outlook btn-sm btn-block" onclick="loginWithSSO()">
        Iniciar sesión con Entra ID
      </button>
    `;
  }
}

/* ============================================================================
   4. DESPACHO DE CORREO VÍA PWA (OUTLOOK PWA / WEB SHARE API / MAILTO)
   ============================================================================ */
function dataURLToFile(dataUrl, filename, mimeType) {
  const arr = dataUrl.split(',');
  const bstr = atob(arr[1]);
  let n = bstr.length;
  const u8arr = new Uint8Array(n);
  while (n--) {
    u8arr[n] = bstr.charCodeAt(n);
  }
  return new File([u8arr], filename, { type: mimeType });
}

/**
 * Paso 1: Prepara el PDF, las fotografías y los datos del correo y abre el modal PWA.
 */
function openOutlookReportComposer(serviceId) {
  const svc = STATE.services.find((s) => s.id === serviceId);
  if (!svc) return;

  try {
    const pdfDoc = buildPDFDocument(svc);
    const pdfBlob = pdfDoc.output('blob');
    const pdfFileName = `Informe_Custodia_${svc.id}.pdf`; const pdfFile = new File([pdfBlob], pdfFileName, { type: 'application/pdf' });  const shareFiles = [pdfFile]; const attachmentLabels = [{ name: pdfFileName }];  let photoIdx = 1; for (const stageNum of [1, 2, 3, 4, 5]) { const st = svc.stages[stageNum]; if (!st \vert{}\vert{} !Array.isArray(st.photos)) continue; for (const ph of st.photos) { if (ph && ph.dataUrl && ph.dataUrl.includes('base64,')) { const cleanTitle = (ph.desc \vert{}\vert{} `Foto_Etapa_${stageNum}`)
            .replace(/[^a-zA-Z0-9_-]/g, '_')
            .slice(0, 32);
          const photoName = `${svc.id}_E${stageNum}_${photoIdx}_${cleanTitle}.jpg`;
          const photoFile = dataURLToFile(ph.dataUrl, photoName, 'image/jpeg');
          shareFiles.push(photoFile);
          attachmentLabels.push({ name: photoName });
          photoIdx++;
        }
      }
    }

    const defaultRecipients = STATE.recipients
      .filter((r) => r.active && (r.opType === 'TODAS' || r.opType === svc.opType))
      .map((r) => r.email);

    const s1 = svc.stages[1]?.data || {};
    const s5 = svc.stages[5]?.data || {};
    const subject = `Informe de Trazabilidad y Cadena de Custodia — Servicio ${svc.id} (${svc.client})`;
    const bodyText = [
      `Estimados,`,
      ``,
      `Se comparte el informe oficial de cadena de custodia y evidencias fotográficas correspondientes al servicio ${svc.id}.`,
      ``,
      `Resumen de operación:`,
      `- Cliente: ${svc.client}`,
      `- Fecha: ${svc.date}`, `- Estado: ${svc.status} (Etapa ${svc.currentStage} de 6)`, `- Guía Aérea: ${s1.guideNumber || 'N/A'}`,
      `- Bultos / Peso Neto: ${s1.totalPackages || 'N/A'} bultos / ${s1.netWeight \vert{}\vert{} 'N/A'}${s1.weightUnit || 'KG'}`,
      `- Aerolínea / Vuelo: ${s5.airline \vert{}\vert{} svc.airline \vert{}\vert{} 'N/A'}${s5.flightNumber || ''}`.trim(),
      `- BIN / Matrícula: ${s5.binNumber \vert{}\vert{} 'N/A'} /${s5.aircraftReg || 'N/A'}`,
      `- Evidencias incluidas: Informe PDF + ${shareFiles.length - 1} fotografía(s).`, ``, `Atentamente,`, `${(STATE.m365Account && STATE.m365Account.name) || getActiveUser().name}`
    ].join('\n');

    STATE.pendingPwaMailPayload = {
      serviceId: svc.id,
      pdfDoc,
      pdfFileName,
      shareFiles
    };

    document.getElementById('outlookServiceId').value = svc.id;
    document.getElementById('outlookToInput').value = defaultRecipients.join(', ');
    document.getElementById('outlookSubjectInput').value = subject;
    document.getElementById('outlookBodyInput').value = bodyText;

    const attListEl = document.getElementById('outlookAttachmentsList');
    attListEl.innerHTML = attachmentLabels
      .map((att) => `<span class="outlook-attachment-chip">📎 ${escapeHTML(att.name)}</span>`)
      .join('');

    document.getElementById('outlookComposerModal').classList.add('open');
  } catch (err) {
    showFriendlyNotice('Error al generar el paquete PDF y evidencias para la PWA.', 'danger');
  }
}

/**
 * Paso 2: Abre la PWA de Correo mediante Web Share API (con adjuntos reales)
 * o mediante el manejador de protocolo PWA/Sistema (mailto:) descargando el PDF.
 */
async function launchPwaMailComposer(event) {
  event.preventDefault();
  const serviceId = document.getElementById('outlookServiceId').value;
  const svc = STATE.services.find((s) => s.id === serviceId);
  const payload = STATE.pendingPwaMailPayload;
  if (!svc || !payload) return;

  const toAddresses = (document.getElementById('outlookToInput').value || '')
    .split(',')
    .map((addr) => addr.trim())
    .filter(Boolean);
  const subject = document.getElementById('outlookSubjectInput').value.trim();
  const body = document.getElementById('outlookBodyInput').value;

  // 1. Intentar compartir nativamente vía PWA Web Share API (adjunta PDF + Fotos directamente en Outlook PWA / App)
  if (navigator.canShare && navigator.share && navigator.canShare({ files: payload.shareFiles })) {
    try {
      await navigator.share({
        title: subject,
        text: `Para: ${toAddresses.join(', ')}\n\n${body}`,
        files: payload.shareFiles
      });
      await registerPwaMailAudit(svc, toAddresses, 'COMPARTIDO VÍA PWA WEB SHARE');
      closeModal('outlookComposerModal');
      renderView();
      showFriendlyNotice('Paquete compartido con su aplicación de correo PWA.', 'success');
      return;
    } catch (err) {
      if (err && err.name === 'AbortError') return;
      // Si falla Web Share, continúa con el respaldo mailto + descarga PDF
    }
  }

  // 2. Descargar PDF automáticamente y disparar protocolo mailto: (abre Outlook PWA / cliente registrado)
  payload.pdfDoc.save(payload.pdfFileName);

  const mailtoUrl = `mailto:${encodeURIComponent(toAddresses.join(','))}?subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`; window.location.href = mailtoUrl;  await registerPwaMailAudit(svc, toAddresses, 'ABIERTO EN CLIENTE PWA (MAILTO + PDF DESCARGADO)'); closeModal('outlookComposerModal'); renderView(); showFriendlyNotice(`PDF "${payload.pdfFileName}" descargado y cliente de correo PWA abierto. Adjunte el PDF descargado antes de enviar.`, 'success');
}

/**
 * Alternativa directa: Descarga el PDF y abre Outlook Web PWA en el navegador.
 */
async function openOutlookWebPwaDirect() {
  const serviceId = document.getElementById('outlookServiceId').value;
  const svc = STATE.services.find((s) => s.id === serviceId);
  const payload = STATE.pendingPwaMailPayload;
  if (!svc || !payload) return;

  const toAddresses = (document.getElementById('outlookToInput').value || '')
    .split(',')
    .map((addr) => addr.trim())
    .filter(Boolean);
  const subject = document.getElementById('outlookSubjectInput').value.trim();
  const body = document.getElementById('outlookBodyInput').value;

  payload.pdfDoc.save(payload.pdfFileName);

  const outlookPwaUrl = `https://outlook.office.com/mail/deeplink/compose?to=${encodeURIComponent(toAddresses.join(';'))}&subject=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`; window.open(outlookPwaUrl, '_blank', 'noopener,noreferrer');  await registerPwaMailAudit(svc, toAddresses, 'ABIERTO EN OUTLOOK WEB PWA'); closeModal('outlookComposerModal'); renderView(); showFriendlyNotice(`PDF "${payload.pdfFileName}" descargado y Outlook Web PWA abierto en nueva pestaña.`, 'success');
}

async function registerPwaMailAudit(svc, toAddresses, methodLabel) {
  const now = new Date().toLocaleString('es-NI');
  svc.emailDispatch = {
    status: methodLabel,
    timestamp: now,
    recipients: toAddresses
  };
  svc.auditLog.push({
    timestamp: now,
    user: (STATE.m365Account && STATE.m365Account.name) || getActiveUser().name,
    action: 'ENVÍO DE INFORME POR PWA',
    detail: `${methodLabel} — Destinatarios:${toAddresses.join(', ')}.`
  });
  STATE.pendingPwaMailPayload = null;
  await dbPut('services', svc);
}

/* ============================================================================
   5. MÓDULO DE FOTOGRAFÍAS (CÁMARA, GALERÍA, COMPRESIÓN AUTOMÁTICA)
   ============================================================================ */
function estimateBase64Bytes(dataUrl) {
  if (!dataUrl || typeof dataUrl !== 'string') return 0;
  const parts = dataUrl.split(',');
  const base64 = parts.length > 1 ? parts[1] : parts[0];
  const padding = (base64.match(/=+$/) || [''])[0].length;
  return Math.max(0, Math.floor((base64.length * 3) / 4) - padding);
}

function formatBytesHuman(bytes) {
  if (!bytes || bytes <= 0) return '0 KB';
  if (bytes < 1024) return `${bytes} B`; if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`; }  function readFileAsDataURL(file) { return new Promise((resolve, reject) => { const reader = new FileReader(); reader.onload = () => resolve(reader.result); reader.onerror = () => reject(new Error('FILE_READ_ERROR')); reader.readAsDataURL(file); }); }  function loadImageElement(src) { return new Promise((resolve, reject) => { const img = new Image(); img.onload = () => resolve(img); img.onerror = () => reject(new Error('IMAGE_DECODE_ERROR')); img.src = src; }); }  async function compressImageFile(file) { if (!file \vert{}\vert{} !file.type.startsWith('image/')) { throw new Error('INVALID_IMAGE_TYPE'); }  const rawDataUrl = await readFileAsDataURL(file); const img = await loadImageElement(rawDataUrl);  let targetWidth = img.naturalWidth \vert{}\vert{} img.width; let targetHeight = img.naturalHeight \vert{}\vert{} img.height;  if (targetWidth > PHOTO_MAX_WIDTH \vert{}\vert{} targetHeight > PHOTO_MAX_HEIGHT) { const ratio = Math.min(PHOTO_MAX_WIDTH / targetWidth, PHOTO_MAX_HEIGHT / targetHeight); targetWidth = Math.max(1, Math.round(targetWidth * ratio)); targetHeight = Math.max(1, Math.round(targetHeight * ratio)); }  const canvas = document.createElement('canvas'); canvas.width = targetWidth; canvas.height = targetHeight; const ctx = canvas.getContext('2d'); if (!ctx) throw new Error('CANVAS_CONTEXT_ERROR');  ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, targetWidth, targetHeight); ctx.drawImage(img, 0, 0, targetWidth, targetHeight);  let quality = PHOTO_JPEG_QUALITY; let compressedUrl = canvas.toDataURL('image/jpeg', quality); let byteSize = estimateBase64Bytes(compressedUrl);  let attempts = 0; while (byteSize > PHOTO_MAX_BYTES && attempts < 6) { attempts++; if (quality > 0.35) { quality = Number((quality - 0.12).toFixed(2)); } else { canvas.width = Math.max(320, Math.round(canvas.width * 0.8)); canvas.height = Math.max(240, Math.round(canvas.height * 0.8)); ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, canvas.width, canvas.height); ctx.drawImage(img, 0, 0, canvas.width, canvas.height); } compressedUrl = canvas.toDataURL('image/jpeg', quality); byteSize = estimateBase64Bytes(compressedUrl); }  if (byteSize > PHOTO_MAX_BYTES) { throw new Error('PHOTO_SIZE_LIMIT_EXCEEDED'); }  canvas.width = 0; canvas.height = 0; img.src = '';  return { dataUrl: compressedUrl, mimeType: 'image/jpeg', sizeBytes: byteSize, width: targetWidth, height: targetHeight }; }  function triggerPhotoInput(mode) { const cameraInput = document.getElementById('photoCameraInput'); const galleryInput = document.getElementById('photoGalleryInput'); if (mode === 'camera' && cameraInput) { cameraInput.value = ''; cameraInput.click(); } else if (mode === 'gallery' && galleryInput) { galleryInput.value = ''; galleryInput.click(); } }  async function handlePhotoFilesSelected(event) { const files = Array.from(event.target.files \vert{}\vert{} []); if (!files.length) return;  let addedCount = 0; for (const file of files) { try { const compressed = await compressImageFile(file); const baseName = file.name ? file.name.replace(/\.[^/.]+$/, '') : `Captura_${Date.now()}`;
      STATE.stagedPhotos.push({
        tempId: 'TMP-' + Date.now() + '-' + Math.random().toString(36).slice(2, 7),
        desc: baseName,
        sizeBytes: compressed.sizeBytes,
        dataUrl: compressed.dataUrl
      });
      addedCount++;
    } catch (err) {
      if (err && err.message === 'PHOTO_SIZE_LIMIT_EXCEEDED') {
        showFriendlyNotice(`La imagen "${file.name}" excede el tamaño máximo permitido (${formatBytesHuman(PHOTO_MAX_BYTES)}) tras compresión.`, 'warning');
      } else {
        showFriendlyNotice(`No se pudo procesar la imagen "${file.name}". Verifique el formato e inténtelo de nuevo.`, 'warning');
      }
    }
  }

  if (addedCount > 0) {
    renderStagedPhotoPreviews();
    showFriendlyNotice(`${addedCount} fotografía(s) comprimida(s) y lista(s) para guardar.`, 'success');
  }
}

function removeStagedPhoto(tempId) {
  STATE.stagedPhotos = STATE.stagedPhotos.filter((p) => p.tempId !== tempId);
  renderStagedPhotoPreviews();
}

function updateStagedPhotoDesc(tempId, value) {
  const item = STATE.stagedPhotos.find((p) => p.tempId === tempId);
  if (item) item.desc = value;
}

function renderStagedPhotoPreviews() {
  const container = document.getElementById('stagedPhotoPreviewContainer');
  if (!container) return;

  if (!STATE.stagedPhotos.length) {
    container.innerHTML = `<p style="font-size:0.8rem; color:var(--text-muted); margin-top:8px;">No hay fotografías pendientes de guardar en esta selección.</p>`;
    return;
  }

  container.innerHTML = `
    <div style="font-size:0.8rem; font-weight:700; color:var(--primary); margin-top:10px;">
      Miniaturas listas para guardar (${STATE.stagedPhotos.length}):
    </div>
    <div class="photo-preview-strip">
      ${STATE.stagedPhotos.map((p) => `
        <div class="photo-draft-card">
          <button type="button" class="photo-remove-btn" onclick="removeStagedPhoto('${p.tempId}')">✕</button>
          <img src="${p.dataUrl}" alt="${escapeHTML(p.desc)}" />
          <div class="photo-draft-info">
            <input type="text" value="${escapeHTML(p.desc)}" onchange="updateStagedPhotoDesc('${p.tempId}', this.value)" style="padding:4px 6px; font-size:0.75rem; margin-bottom:4px;" />
            <div>Tamaño: <strong>${formatBytesHuman(p.sizeBytes)}</strong></div>
          </div>
        </div>
      `).join('')}
    </div>
  `;
}

async function saveStagedPhotosToStage(stageNum) {
  const svc = STATE.services.find((s) => s.id === STATE.selectedServiceId);
  if (!svc) return;

  const generalDesc = (document.getElementById('photoGeneralDescInput')?.value || '').trim();
  if (!STATE.stagedPhotos.length) {
    showFriendlyNotice('Seleccione o capture al menos una fotografía antes de guardar.', 'warning');
    return;
  }

  try {
    await syncFormInputsToState(svc, stageNum);
    const now = new Date().toLocaleString('es-NI');
    const actor = getActiveUser().name;

    STATE.stagedPhotos.forEach((p, idx) => {
      const finalDesc = generalDesc
        ? (STATE.stagedPhotos.length > 1 ? `${generalDesc} (${idx + 1})` : generalDesc)
        : (p.desc || `Evidencia Etapa ${stageNum}`);
      svc.stages[stageNum].photos.push({
        id: 'PH-' + Date.now() + '-' + idx,
        desc: finalDesc,
        timestamp: now,
        user: actor,
        sizeBytes: p.sizeBytes || estimateBase64Bytes(p.dataUrl),
        dataUrl: p.dataUrl
      });
    });

    svc.auditLog.push({
      timestamp: now,
      user: actor,
      action: `FOTOGRAFÍAS GUARDADAS (ETAPA ${stageNum})`,
      detail: `Se adjuntaron ${STATE.stagedPhotos.length} fotografía(s) comprimida(s).`
    });

    STATE.stagedPhotos = [];
    await dbPut('services', svc);
    renderView();
    showFriendlyNotice('Evidencia fotográfica guardada correctamente en la etapa.', 'success');
  } catch (err) {
    showFriendlyNotice('No fue posible guardar las fotografías. Intente nuevamente.', 'danger');
  }
}

async function deleteSavedStagePhoto(stageNum, photoId) {
  const svc = STATE.services.find((s) => s.id === STATE.selectedServiceId);
  if (!svc) return;
  const st = svc.stages[stageNum];
  if (!st || st.completed || svc.status === 'FINALIZADO') return;

  st.photos = st.photos.filter((ph) => ph.id !== photoId);
  await dbPut('services', svc);
  renderView();
  showFriendlyNotice('Fotografía eliminada de la etapa.', 'info');
}

async function handleIncidentPhotoChange(event) {
  const infoEl = document.getElementById('incPhotoInfo');
  const file = event.target.files && event.target.files[0];
  STATE.stagedIncidentPhoto = null;
  if (!file) {
    if (infoEl) infoEl.textContent = '';
    return;
  }
  try {
    const compressed = await compressImageFile(file);
    STATE.stagedIncidentPhoto = compressed;
    if (infoEl) infoEl.textContent = `Comprimida: ${formatBytesHuman(compressed.sizeBytes)}`; } catch (err) { event.target.value = ''; if (infoEl) infoEl.textContent = ''; showFriendlyNotice('La imagen de incidencia no es válida o excede el tamaño permitido.', 'warning'); } }  /* ============================================================================ 6. DATOS INICIALES Y OPERACIÓN DE PRUEBA COMPLETA (AUDITABLE) ============================================================================ */ function escapeHTML(str) { return String(str ?? '') .replace(/&/g, '&amp;') .replace(/</g, '&lt;') .replace(/>/g, '&gt;') .replace(/"/g, '&quot;') .replace(/'/g, '&#39;'); }  function generateDemoSignatureDataURL(name) { const c = document.createElement('canvas'); c.width = 320; c.height = 110; const ctx = c.getContext('2d'); ctx.fillStyle = '#ffffff'; ctx.fillRect(0, 0, c.width, c.height); ctx.strokeStyle = '#0f294a'; ctx.lineWidth = 2.2; ctx.beginPath(); ctx.moveTo(25, 65); ctx.bezierCurveTo(60, 20, 90, 90, 140, 45); ctx.bezierCurveTo(180, 15, 210, 80, 275, 50); ctx.stroke(); ctx.font = 'italic 14px Georgia'; ctx.fillStyle = '#1e293b'; ctx.fillText(name, 25, 92); const url = c.toDataURL('image/png'); c.width = 0; c.height = 0; return url; }  function generateDemoPhotoDataURL(label, code) { const c = document.createElement('canvas'); c.width = 480; c.height = 300; const ctx = c.getContext('2d'); ctx.fillStyle = '#1e293b'; ctx.fillRect(0, 0, 480, 300); ctx.strokeStyle = '#fbbf24'; ctx.lineWidth = 4; ctx.strokeRect(16, 16, 448, 268); ctx.fillStyle = '#fbbf24'; ctx.font = 'bold 18px sans-serif'; ctx.fillText('EVIDENCIA FOTOGRÁFICA DE CUSTODIA', 30, 58); ctx.fillStyle = '#f8fafc'; ctx.font = '15px sans-serif'; ctx.fillText(label, 30, 115); ctx.fillStyle = '#94a3b8'; ctx.font = '13px monospace'; ctx.fillText(`REF: ${code} | VERIFICADO EN CAMPO`, 30, 155);
  const url = c.toDataURL('image/jpeg', 0.75);
  c.width = 0;
  c.height = 0;
  return url;
}

async function seedInitialData() {
  const existingUsers = await dbGet('settings', 'users');
  if (!existingUsers) {
    STATE.users = [
      { id: 'USR-001', code: 'EMP-1042', name: 'Silvio Josué Moncada', role: 'SUPERVISOR', title: 'Coordinador de Operaciones', active: true },
      { id: 'USR-002', code: 'EMP-2088', name: 'Carlos Mendoza', role: 'CUSTODIO', title: 'Custodio Líder Blindado', active: true },
      { id: 'USR-003', code: 'EMP-3015', name: 'Ana María López', role: 'SEGURIDAD', title: 'Oficial de Seguridad Física', active: true },
      { id: 'USR-004', code: 'EMP-4090', name: 'Roberto Solís', role: 'ADMIN', title: 'Gerente de Operaciones', active: true }
    ];
    await dbPut('settings', { key: 'users', value: STATE.users });
  } else {
    STATE.users = existingUsers;
  }

  const existingRecipients = await dbGet('settings', 'recipients');
  if (!existingRecipients) {
    STATE.recipients = [
      { id: 'REC-1', area: 'Operaciones', name: 'Centro de Control COP', email: 'cop.operaciones@empresa-valores.com', opType: 'TODAS', active: true },
      { id: 'REC-2', area: 'Seguridad', name: 'Jefatura Seguridad Física', email: 'seguridad.fisica@empresa-valores.com', opType: 'TODAS', active: true },
      { id: 'REC-3', area: 'Supervisión', name: 'Coordinación Aérea', email: 'supervision.pista@empresa-valores.com', opType: 'EXPORTACION_ORO', active: true },
      { id: 'REC-4', area: 'Cliente', name: 'Logística Minera Exportadora', email: 'despachos@minera-oro.com', opType: 'EXPORTACION_ORO', active: true }
    ];
    await dbPut('settings', { key: 'recipients', value: STATE.recipients });
  } else {
    STATE.recipients = existingRecipients;
  }

  const savedM365 = await dbGet('settings', 'm365Config');
  if (savedM365) {
    STATE.m365Config = { ...STATE.m365Config, ...savedM365 };
  }

  const services = await dbGetAll('services');
  if (services.length === 0) {
    const demoService = createEmptyServiceObject('AU-2026-0001', 'Minera El Dorado S.A.', 'EXPORTACION_ORO', '2026-12-04');
    demoService.status = 'EN_PROCESO';
    demoService.currentStage = 4;

    demoService.stages[1] = {
      completed: true,
      completedAt: '2026-12-04 06:45:10',
      completedBy: 'Silvio Josué Moncada (EMP-1042)',
      data: {
        serviceNumber: 'AU-2026-0001',
        operationDate: '2026-12-04',
        client: 'Minera El Dorado S.A.',
        guideNumber: 'AWB-230-88492011',
        operationLead: 'Silvio Josué Moncada',
        securityStaff: 'Ana María López (EMP-3015), Jorge Pérez (EMP-3022)',
        grossWeight: '48.65',
        netWeight: '45.20',
        weightUnit: 'KG',
        totalPackages: '3',
        weighingNotes: 'Báscula certificada #B-02 calibrada al día.',
        inspectionResult: 'CONFORME',
        packagingCondition: 'Cajas metálicas selladas sin abolladuras ni humedad.',
        goodsCondition: 'Lingotes doré verificados visualmente y por serie.',
        findings: 'Sin diferencias contra manifiesto de exportación.'
      },
      checklist: {
        'Recepción física de la carga': true,
        'Conteo inicial de bultos': true,
        'Verificación de cantidad de bultos': true,
        'Inspección de marchamos originales': true,
        'Registro individual de marchamos originales': true,
        'Apertura de la carga': true,
        'Corte de marchamos originales': true,
        'Pesaje de la mercancía': true,
        'Verificación física del oro': true,
        'Colocación de nuevos marchamos': true,
        'Verificación final de los nuevos marchamos': true
      },
      seals: [
        { pkgNum: '1', origSeal: 'MIN-99401', origStatus: 'Intacto', cutNote: 'Corte autorizado en presencia de Aduana', newSeal: 'PRO-77101', placedBy: 'Carlos Mendoza', notes: 'Doble cierre verificado' },
        { pkgNum: '2', origSeal: 'MIN-99402', origStatus: 'Intacto', cutNote: 'Corte autorizado en presencia de Aduana', newSeal: 'PRO-77102', placedBy: 'Carlos Mendoza', notes: 'Doble cierre verificado' },
        { pkgNum: '3', origSeal: 'MIN-99403', origStatus: 'Intacto', cutNote: 'Corte autorizado en presencia de Aduana', newSeal: 'PRO-77103', placedBy: 'Carlos Mendoza', notes: 'Doble cierre verificado' }
      ],
      photos: [
        { id: 'PH-1', desc: 'Estado inicial de la carga', timestamp: '2026-12-04 06:12', user: 'Silvio Josué Moncada', dataUrl: generateDemoPhotoDataURL('Estado inicial - 3 Bultos', 'AU-2026-0001') },
        { id: 'PH-2', desc: 'Colocación de nuevos marchamos', timestamp: '2026-12-04 06:38', user: 'Carlos Mendoza', dataUrl: generateDemoPhotoDataURL('Marchamos PRO-77101 al 77103', 'AU-2026-0001') }
      ],
      signatures: {
        pesaje: {
          locked: true, roleType: 'Responsable del Pesaje', fullName: 'Silvio Josué Moncada', empCode: 'EMP-1042',
          jobTitle: 'Coordinador de Operaciones', interventionType: 'Supervisión y Pesaje',
          timestamp: '2026-12-04 06:42:00', dataUrl: generateDemoSignatureDataURL('Silvio J. Moncada')
        },
        custodio: {
          locked: true, roleType: 'Custodio que recibe la carga', fullName: 'Carlos Mendoza', empCode: 'EMP-2088',
          jobTitle: 'Custodio Líder Blindado', interventionType: 'Recepción de Carga',
          timestamp: '2026-12-04 06:43:15', dataUrl: generateDemoSignatureDataURL('Carlos Mendoza')
        },
        seguridad: {
          locked: true, roleType: 'Responsable de Seguridad / Supervisión', fullName: 'Ana María López', empCode: 'EMP-3015',
          jobTitle: 'Oficial de Seguridad Física', interventionType: 'Verificación de Seguridad',
          timestamp: '2026-12-04 06:44:50', dataUrl: generateDemoSignatureDataURL('Ana M. López')
        }
      }
    };

    demoService.stages[2] = {
      completed: true,
      completedAt: '2026-12-04 07:30:00',
      completedBy: 'Carlos Mendoza (EMP-2088)',
      data: {
        date: '2026-12-04', timeIn: '06:50', timeOut: '07:28',
        storageLocation: 'Bóveda Temporal Aduana Carga Aérea - Zona Estéril',
        deliveredBy: 'Silvio Josué Moncada', receivedBy: 'Carlos Mendoza',
        packageCount: '3', sealsVerified: 'PRO-77101, PRO-77102, PRO-77103 conformes',
        cargoCondition: 'Íntegra sin novedades'
      },
      checklist: {
        'Carga recibida en resguardo': true,
        'Cantidad de bultos verificada': true,
        'Marchamos verificados': true,
        'Integridad de empaques comprobada': true,
        'Carga entregada al área correspondiente': true,
        'Carga liberada para proceso de escáner': true
      },
      photos: [
        { id: 'PH-3', desc: 'Recepción en bóveda de resguardo', timestamp: '2026-12-04 06:52', user: 'Carlos Mendoza', dataUrl: generateDemoPhotoDataURL('Resguardo Zona Estéril', 'AU-2026-0001') }
      ],
      signatures: {
        entrega: {
          locked: true, roleType: 'Firma de Entrega', fullName: 'Silvio Josué Moncada', empCode: 'EMP-1042',
          jobTitle: 'Coordinador de Operaciones', interventionType: 'Entrega a Resguardo',
          timestamp: '2026-12-04 07:28:10', dataUrl: generateDemoSignatureDataURL('Silvio J. Moncada')
        },
        recepcion: {
          locked: true, roleType: 'Firma de Recepción', fullName: 'Carlos Mendoza', empCode: 'EMP-2088',
          jobTitle: 'Custodio Líder Blindado', interventionType: 'Recepción de Resguardo',
          timestamp: '2026-12-04 07:29:40', dataUrl: generateDemoSignatureDataURL('Carlos Mendoza')
        }
      }
    };

    demoService.stages[3] = {
      completed: true,
      completedAt: '2026-12-04 08:05:00',
      completedBy: 'Ana María López (EMP-3015)',
      data: {
        date: '2026-12-04', startTime: '07:35', endTime: '08:02',
        scannerPoint: 'Carril Rayos X #2 - Terminal de Carga',
        processLead: 'Ana María López', scanResult: 'APROBADO SIN ANOMALÍAS',
        observations: 'Imágenes radioscópicas coinciden con densidad declarada.',
        incidentsNote: 'Demora menor de 10 min en fila de escáner documentada en módulo de incidencias.'
      },
      checklist: {
        'Carga recibida para escaneo': true,
        'Bultos verificados': true,
        'Marchamos verificados': true,
        'Proceso de escaneo realizado': true,
        'Resultado del proceso documentado': true,
        'Carga liberada': true
      },
      photos: [
        { id: 'PH-4', desc: 'Salida de túnel de escáner', timestamp: '2026-12-04 08:01', user: 'Ana María López', dataUrl: generateDemoPhotoDataURL('Liberación Post-Escáner', 'AU-2026-0001') }
      ],
      signatures: {
        responsable: {
          locked: true, roleType: 'Responsable de Escáner / Seguridad', fullName: 'Ana María López', empCode: 'EMP-3015',
          jobTitle: 'Oficial de Seguridad Física', interventionType: 'Supervisión de Escáner',
          timestamp: '2026-12-04 08:04:12', dataUrl: generateDemoSignatureDataURL('Ana M. López')
        },
        custodio: {
          locked: true, roleType: 'Custodio Receptor Post-Escáner', fullName: 'Carlos Mendoza', empCode: 'EMP-2088',
          jobTitle: 'Custodio Líder Blindado', interventionType: 'Recepción Post-Escáner',
          timestamp: '2026-12-04 08:04:55', dataUrl: generateDemoSignatureDataURL('Carlos Mendoza')
        }
      }
    };

    demoService.incidents.push({
      id: 'INC-101',
      stage: 'Etapa 3: Proceso de Escáner',
      timestamp: '2026-12-04 07:45:00',
      type: 'Demora operativa',
      severity: 'MODERADA',
      description: 'Congestión en carril de inspección aduanera retrasó inicio de escaneo 10 minutos.',
      reporter: 'Ana María López',
      status: 'RESUELTA',
      correctiveAction: 'Se coordinó prioridad con supervisor de turno de terminal.',
      resolver: 'Silvio Josué Moncada',
      photo: null
    });

    demoService.auditLog.push(
      { timestamp: '2026-12-04 06:00:00', user: 'Silvio Josué Moncada', action: 'CREACIÓN DE SERVICIO', detail: 'Servicio AU-2026-0001 inicializado.' },
      { timestamp: '2026-12-04 06:45:10', user: 'Silvio Josué Moncada', action: 'CIERRE ETAPA 1', detail: 'Recepción, pesaje y cambio de 3 marchamos completado.' },
      { timestamp: '2026-12-04 07:30:00', user: 'Carlos Mendoza', action: 'CIERRE ETAPA 2', detail: 'Resguardo en Aduana completado.' },
      { timestamp: '2026-12-04 08:05:00', user: 'Ana María López', action: 'CIERRE ETAPA 3', detail: 'Proceso de escáner aprobado.' }
    );

    await dbPut('services', demoService);
  }
  STATE.services = await dbGetAll('services');
}

function createEmptyServiceObject(id, client, opType, date) {
  return {
    id,
    client,
    opType,
    date,
    airline: '',
    status: 'EN_PROCESO',
    currentStage: 1,
    createdAt: new Date().toLocaleString('es-NI'),
    createdBy: getActiveUser().name,
    emailDispatch: null,
    incidents: [],
    rectifications: [],
    auditLog: [
      { timestamp: new Date().toLocaleString('es-NI'), user: getActiveUser().name, action: 'CREACIÓN DE SERVICIO', detail: `Orden ${id} creada para cliente${client}.` }
    ],
    stages: {
      1: {
        completed: false,
        data: {
          serviceNumber: id, operationDate: date, client, guideNumber: '',
          operationLead: getActiveUser().name, securityStaff: '',
          grossWeight: '', netWeight: '', weightUnit: 'KG', totalPackages: '',
          weighingNotes: '', inspectionResult: 'CONFORME', packagingCondition: '', goodsCondition: '', findings: ''
        },
        checklist: {
          'Recepción física de la carga': false,
          'Conteo inicial de bultos': false,
          'Verificación de cantidad de bultos': false,
          'Inspección de marchamos originales': false,
          'Registro individual de marchamos originales': false,
          'Apertura de la carga': false,
          'Corte de marchamos originales': false,
          'Pesaje de la mercancía': false,
          'Verificación física del oro': false,
          'Colocación de nuevos marchamos': false,
          'Verificación final de los nuevos marchamos': false
        },
        seals: [],
        photos: [],
        signatures: {
          pesaje: { locked: false, roleType: 'Responsable del Pesaje' },
          custodio: { locked: false, roleType: 'Custodio que recibe la carga' },
          seguridad: { locked: false, roleType: 'Responsable de Seguridad / Supervisión' }
        }
      },
      2: {
        completed: false,
        data: { date, timeIn: '', timeOut: '', storageLocation: '', deliveredBy: '', receivedBy: '', packageCount: '', sealsVerified: '', cargoCondition: '' },
        checklist: {
          'Carga recibida en resguardo': false,
          'Cantidad de bultos verificada': false,
          'Marchamos verificados': false,
          'Integridad de empaques comprobada': false,
          'Carga entregada al área correspondiente': false,
          'Carga liberada para proceso de escáner': false
        },
        photos: [],
        signatures: {
          entrega: { locked: false, roleType: 'Firma de Entrega' },
          recepcion: { locked: false, roleType: 'Firma de Recepción' }
        }
      },
      3: {
        completed: false,
        data: { date, startTime: '', endTime: '', scannerPoint: '', processLead: '', scanResult: 'APROBADO', observations: '', incidentsNote: '' },
        checklist: {
          'Carga recibida para escaneo': false,
          'Bultos verificados': false,
          'Marchamos verificados': false,
          'Proceso de escaneo realizado': false,
          'Resultado del proceso documentado': false,
          'Carga liberada': false
        },
        photos: [],
        signatures: {
          responsable: { locked: false, roleType: 'Firma Responsable Escáner' },
          custodio: { locked: false, roleType: 'Firma Custodio Receptor' }
        }
      },
      4: {
        completed: false,
        data: { dateTime: '', unitNumber: '', vehiclePlate: '', custodianName: '', driverName: '', packagesReceived: '', sealsVerification: '', cargoCondition: '', observations: '' },
        checklist: {
          'Carga recibida': false,
          'Cantidad de bultos verificada': false,
          'Marchamos verificados': false,
          'Integridad física comprobada': false,
          'Carga asegurada dentro de la unidad': false,
          'Unidad lista para trasladarse a pista': false
        },
        photos: [],
        signatures: {
          entrega: { locked: false, roleType: 'Firma Entrega en Terminal' },
          recepcion: { locked: false, roleType: 'Firma Recepción Custodio Unidad' }
        }
      },
      5: {
        completed: false,
        data: {
          airline: '', flightNumber: '', flightDate: date, arrivalTime: '', scheduledDeparture: '', actualDeparture: '',
          aircraftReg: '', binPosition: '', binNumber: '',
          client, packageCount: '', grossWeight: '', netWeight: '', declaredAmount: '', currency: 'USD',
          sealsCount: '', sealsDetail: '', receiverName: '', receiverId: '', receiverCompany: '',
          custodianName: '', unitNumber: '', unitPlate: '', deliveryDateTime: ''
        },
        checklist: {
          'Llegada a pista': false,
          'Identificación de la aerolínea': false,
          'Verificación de la carga': false,
          'Conteo final de bultos': false,
          'Verificación de marchamos': false,
          'Confirmación de peso y documentación': false,
          'Identificación del receptor': false,
          'Registro de BIN': false,
          'Registro de matrícula de aeronave': false,
          'Entrega formal de la carga': false,
          'Confirmación de recepción': false
        },
        photos: [],
        signatures: {
          custodio: { locked: false, roleType: 'Firma Custodio que Entrega' },
          receptor: { locked: false, roleType: 'Firma Receptor de Aerolínea' },
          supervisor: { locked: false, roleType: 'Firma Supervisor Responsable' }
        }
      },
      6: {
        completed: false,
        data: { closingNotes: '' }
      }
    }
  };
}

function getActiveUser() {
  return STATE.users.find((u) => u.id === STATE.activeUserId) || STATE.users[0] || {
    id: 'USR-001',
    code: 'EMP-1042',
    name: 'Silvio Josué Moncada',
    role: 'SUPERVISOR',
    title: 'Coordinador de Operaciones'
  };
}

function switchActiveUser(id) {
  if (STATE.m365Account && STATE.m365Account.username) {
    showFriendlyNotice('El operador activo está vinculado a su sesión SSO de Microsoft Entra ID.', 'info');
    renderUserSelector();
    return;
  }
  STATE.activeUserId = id;
  renderView();
}

/* ============================================================================
   7. NAVEGACIÓN Y RENDERIZADO DE VISTAS
   ============================================================================ */
function toggleSidebar() {
  const sb = document.getElementById('sidebar');
  if (sb) sb.classList.toggle('open');
}

function navigate(view, serviceId = null) {
  STATE.currentView = view;
  if (serviceId) STATE.selectedServiceId = serviceId;
  STATE.stagedPhotos = [];
  document.querySelectorAll('.nav-item').forEach((btn) => {
    btn.classList.toggle('active', btn.dataset.view === view);
  });
  const sb = document.getElementById('sidebar');
  if (sb) sb.classList.remove('open');
  renderView();
}

function renderUserSelector() {
  const sel = document.getElementById('activeUserSelect');
  if (!sel) return;
  const isSsoLocked = Boolean(STATE.m365Account && STATE.m365Account.username);
  sel.disabled = isSsoLocked;
  sel.innerHTML = STATE.users
    .filter((u) => u.active)
    .map((u) => `<option
