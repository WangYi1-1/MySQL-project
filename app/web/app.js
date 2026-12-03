(() => {
  const DEMO_ACCOUNTS = [
    { role: "ADMIN", label: "系统管理员", user: "admin_zhu", pass: "Forest@2026", desc: "朱家纬 · 规则/设备/审批" },
    { role: "DATA_ADMIN", label: "数据管理员", user: "data_zhan", pass: "Data@2026", desc: "詹孜晨 · 监测/资源/报表" },
    { role: "RANGER", label: "区域护林员", user: "ranger_chen", pass: "Ranger@2026", desc: "陈奕夫 · 仅限本人辖区" },
    { role: "SUPERVISOR", label: "监管人员", user: "sup_zheng", pass: "Super@2026", desc: "模拟监管员 · 全域只读与核验" },
    { role: "PUBLIC", label: "公众用户", user: "pub_zhou", pass: "Public@2026", desc: "模拟公众访客 · 脱敏概览与反馈", wide: true },
  ];

  const TAB_TITLES = {
    overview: "生态总览",
    monitoring: "环境监测",
    alerts: "灾害预警",
    resources: "林草资源",
    devices: "设备与反馈",
    reports: "报表与视图",
    security: "安全与审计",
  };

  const state = {
    token: sessionStorage.getItem("sf_token") || "",
    profile: null,
    regions: [],
    sensors: [],
    tab: "overview",
    subtab: {
      monitoring: "latest",
      alerts: "open",
      resources: "list",
      devices: "list",
      reports: "reports",
    },
    selectedRegion: "",
    activeViewName: "",
    activeViewData: null,
    probeLog: null,
  };

  const $ = (sel, root = document) => root.querySelector(sel);
  const esc = (v) =>
    String(v ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");

  const fmtTime = (v) => (v ? String(v).replace("T", " ").slice(0, 19) : "—");
  const nowIsoMinute = () => {
    const d = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}T${pad(d.getHours())}:${pad(d.getMinutes())}`;
  };
  const todayIso = () => nowIsoMinute().slice(0, 10);

  function can(obj, action = "R") {
    const perms = state.profile?.permissions?.[obj] || [];
    return perms.includes(action);
  }

  function toast(message, isError = false, code = "") {
    const stack = $("#toast-root");
    const el = document.createElement("div");
    el.className = `toast ${isError ? "error" : ""}`;
    el.innerHTML = `${code ? `<div class="toast-code">${esc(code)}</div>` : ""}<div>${esc(message)}</div>`;
    stack.appendChild(el);
    setTimeout(() => el.remove(), 4200);
  }

  async function api(path, options = {}) {
    const headers = { ...(options.headers || {}) };
    if (state.token) headers["Authorization"] = `Bearer ${state.token}`;
    if (options.body && typeof options.body === "object") {
      headers["Content-Type"] = "application/json";
      options.body = JSON.stringify(options.body);
    }
    const resp = await fetch(path, { ...options, headers });
    if (options.raw) {
      if (!resp.ok) {
        let errText = `HTTP ${resp.status}`;
        try { errText = (await resp.json()).error || errText; } catch {}
        const e = new Error(errText);
        e.status = resp.status;
        throw e;
      }
      return resp;
    }
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) {
      if (resp.status === 401 && path !== "/session") {
        clearSession();
      }
      const err = new Error(data.error || `请求失败 (${resp.status})`);
      err.status = resp.status;
      throw err;
    }
    return data;
  }

  function statusBadge(st) {
    const s = String(st || "").toUpperCase();
    const map = {
      NORMAL: ["badge-pine", "正常"],
      VALID: ["badge-pine", "有效"],
      CLOSED: ["badge-pine", "已结案"],
      RESOLVED: ["badge-pine", "已解决"],
      READ: ["badge-pine", "已读"],
      APPROVED: ["badge-pine", "已审核"],
      PROCESSING: ["badge-amber", "处置中"],
      VERIFIED: ["badge-amber", "已核实"],
      DELIVERED: ["badge-amber", "已送达"],
      PENDING: ["badge-warm", "待处理"],
      MODERATE: ["badge-amber", "较重"],
      GENERAL: ["badge-stone", "一般"],
      SEVERE: ["badge-warm", "严重"],
      CRITICAL: ["badge-crimson", "特别严重"],
      FAULT: ["badge-crimson", "故障"],
      OFFLINE: ["badge-stone", "离线"],
      INVALID: ["badge-crimson", "异常"],
      ACCESS_DENIED: ["badge-crimson", "越权拦截"],
      LOCKED: ["badge-crimson", "账号锁定"],
      INVALID_DATA: ["badge-warm", "脏数据剔除"],
      FAULT_ALERT: ["badge-warm", "故障提醒"],
    };
    const [cls, label] = map[s] || ["badge-stone", st || "—"];
    return `<span class="badge ${cls}"><span class="dot"></span>${esc(label)}</span>`;
  }

  function openModal(title, bodyHtml, onMount) {
    const root = $("#modal-root");
    root.innerHTML = `
      <div class="modal-card" role="dialog" aria-modal="true">
        <div class="modal-head">
          <h3>${esc(title)}</h3>
          <button class="btn btn-ghost btn-sm" id="modal-close-btn">关闭</button>
        </div>
        <div id="modal-body">${bodyHtml}</div>
      </div>
    `;
    root.classList.remove("hidden");
    const close = () => {
      root.classList.add("hidden");
      root.innerHTML = "";
    };
    $("#modal-close-btn", root).onclick = close;
    root.onclick = (e) => {
      if (e.target === root) close();
    };
    if (onMount) onMount(root, close);
  }

  // ---------- Auth & Session ----------
  function renderQuickRoleButtons(container, onPick) {
    container.innerHTML = DEMO_ACCOUNTS.map(
      (a) => `
      <button type="button" class="role-pill-btn ${a.wide ? "wide" : ""}" data-user="${a.user}" data-pass="${a.pass}">
        <span class="role-pill-title">${esc(a.label)} <span class="mono" style="font-weight:400; color:var(--text-muted); font-size:11px;">${a.user}</span></span>
        <span class="role-pill-sub">${esc(a.desc)}</span>
      </button>
    `
    ).join("");
    container.querySelectorAll("button").forEach((btn) => {
      btn.onclick = () => onPick(btn.dataset.user, btn.dataset.pass);
    });
  }

  async function doLogin(username, password) {
    const errBox = $("#login-error");
    errBox.classList.add("hidden");
    try {
      const res = await api("/session", {
        method: "POST",
        body: { username, password },
      });
      state.token = res.token;
      sessionStorage.setItem("sf_token", res.token);
      await bootstrapWorkspace();
      toast(`欢迎回来，${state.profile.real_name}（${state.profile.role_name}）`, false, "200 OK · PBKDF2 认证通过");
    } catch (err) {
      errBox.textContent = err.message;
      errBox.classList.remove("hidden");
      toast(err.message, true, `HTTP ${err.status || 401}`);
    }
  }

  function clearSession() {
    state.token = "";
    state.profile = null;
    sessionStorage.removeItem("sf_token");
    $("#app-view").classList.add("hidden");
    $("#login-view").classList.remove("hidden");
  }

  async function bootstrapWorkspace() {
    const me = await api("/api/me");
    state.profile = me.profile;
    state.regions = me.regions || [];
    state.sensors = me.sensors || [];
    state.activeViewName = "";
    state.activeViewData = null;
    state.probeLog = null;

    $("#login-view").classList.add("hidden");
    $("#app-view").classList.remove("hidden");
    $("#user-avatar").textContent = (state.profile.real_name || "用").slice(0, 1);
    $("#user-name").textContent = state.profile.real_name;
    $("#user-role").textContent = `${state.profile.role_name} (${state.profile.role})`;
    $("#user-scope").textContent =
      state.profile.role === "RANGER"
        ? `辖区隔离：${state.profile.managed_regions.join(" / ") || "无"}`
        : state.profile.role === "PUBLIC"
        ? "仅限脱敏生态概览与本人反馈"
        : state.profile.role_desc || "全域业务权限";

    await switchTab(state.tab || "overview");
  }

  async function switchTab(tab) {
    state.tab = tab;
    document.querySelectorAll(".nav-item").forEach((b) => {
      b.classList.toggle("active", b.dataset.tab === tab);
    });
    $("#topbar-title").textContent = TAB_TITLES[tab] || tab;
    const root = $("#page-root");
    root.innerHTML = `<div class="empty-box">正在从 MySQL 8.0 加载实时数据…</div>`;
    try {
      if (tab === "overview") await renderOverview(root);
      else if (tab === "monitoring") await renderMonitoring(root);
      else if (tab === "alerts") await renderAlerts(root);
      else if (tab === "resources") await renderResources(root);
      else if (tab === "devices") await renderDevices(root);
      else if (tab === "reports") await renderReports(root);
      else if (tab === "security") await renderSecurity(root);
    } catch (err) {
      root.innerHTML = `<div class="locked-box"><strong>访问受限或加载失败（HTTP ${err.status || 500}）</strong><div style="margin-top:6px;">${esc(err.message)}</div></div>`;
      toast(err.message, true, `HTTP ${err.status || 500}`);
    }
  }

  // ---------- 1. Overview ----------
  async function renderOverview(root) {
    const data = await api("/api/overview");
    const openCount = (data.open_alerts || []).length;
    const badgeEl = $("#nav-alert-count");
    if (data.open_alerts && openCount > 0) {
      badgeEl.textContent = openCount;
      badgeEl.classList.remove("hidden");
    } else {
      badgeEl.classList.add("hidden");
    }

    const role = state.profile.role;
    const pubRows = data.public_overview || [];
    const totalTrees = pubRows.reduce((s, r) => s + Number(r.tree_count || 0), 0);
    const totalGrass = pubRows.reduce((s, r) => s + Number(r.grass_hectares || 0), 0);
    const devices = data.devices || [];
    const healthyDev = devices.filter((d) => d.current_status === "NORMAL").length;

    const kpis =
      role === "PUBLIC"
        ? [
            { label: "公开监测林草区域", val: pubRows.length, meta: "脱敏统计（不含经纬度与个人）" },
            { label: "林木资源总量", val: `${totalTrees.toLocaleString()}`, meta: "单位：株（树木与草地分计量）" },
            { label: "草地资源总面积", val: `${totalGrass.toFixed(1)}`, meta: "单位：公顷" },
            { label: "我的异常反馈", val: (data.feedback || []).length, meta: "行级隔离：仅可见本人提交" },
          ]
        : [
            { label: "待处置灾害预警", val: openCount, meta: role === "RANGER" ? "仅展示当前护林员辖区" : "PENDING / PROCESSING 实时数" },
            { label: "台账林草资源", val: (data.resources || []).length, meta: `全库 ${totalTrees.toLocaleString()} 株 · ${totalGrass.toFixed(1)} 公顷` },
            { label: "设备健康在线", val: `${healthyDev} / ${devices.length}`, meta: devices.length ? `异常/离线 ${devices.length - healthyDev} 台` : "当前角色未开放设备台账" },
            { label: "已归档统计报表", val: (data.reports || []).length, meta: "支持模板审核、生成与按辖区下载" },
          ];

    const maxTree = Math.max(1, ...pubRows.map((r) => Number(r.tree_count || 0)));
    const maxGrass = Math.max(1, ...pubRows.map((r) => Number(r.grass_hectares || 0)));

    root.innerHTML = `
      <div class="page-header">
        <div>
          <h1>欢迎回来，${esc(state.profile.real_name)}</h1>
          <p>当前以 <strong>${esc(state.profile.role_name)}</strong> 身份连接本地 MySQL 8.0 · 所有读写均经由 RBAC 矩阵与行级范围实时校验</p>
        </div>
        <div class="header-actions">
          ${can("env_monitor_data", "C") ? `<button class="btn btn-warm" id="ov-ingest-btn">模拟传感器上报</button>` : ""}
          ${can("public_feedback", "C") ? `<button class="btn btn-primary" id="ov-fb-btn">提交异常线索</button>` : ""}
          <button class="btn btn-secondary" id="ov-probe-btn">RBAC 实时攻防演示</button>
        </div>
      </div>

      <div class="kpi-grid">
        ${kpis
          .map(
            (k) => `
          <div class="kpi-card">
            <div class="kpi-label"><span>${esc(k.label)}</span></div>
            <div class="kpi-value mono">${esc(k.val)}</div>
            <div class="kpi-meta">${esc(k.meta)}</div>
          </div>
        `
          )
          .join("")}
      </div>

      <div class="split-grid">
        <div class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">林草区域生态资源分布</h2>
              <p class="card-desc">直接查询 MySQL 公开汇总视图 <span class="mono">v_stat_public_overview</span>（按株与按公顷分列）</p>
            </div>
          </div>
          <div class="bar-list">
            ${pubRows
              .map((r) => {
                const isTree = Number(r.tree_count || 0) > 0;
                const pct = isTree
                  ? Math.max(8, Math.round((Number(r.tree_count) / maxTree) * 100))
                  : Math.max(8, Math.round((Number(r.grass_hectares) / maxGrass) * 100));
                const txt = isTree
                  ? `${Number(r.tree_count).toLocaleString()} 株`
                  : `${Number(r.grass_hectares).toFixed(1)} 公顷`;
                return `
                  <div class="bar-row">
                    <div class="bar-row-head">
                      <span>${esc(r.region_name)} <span class="badge ${r.region_type === "FOREST" ? "badge-pine" : "badge-amber"}" style="margin-left:4px;">${r.region_type === "FOREST" ? "森林" : "草地"}</span></span>
                      <span class="mono" style="color:var(--text-secondary);">${txt}</span>
                    </div>
                    <div class="bar-track"><div class="bar-fill ${isTree ? "" : "warm"}" style="width:${pct}%"></div></div>
                  </div>
                `;
              })
              .join("")}
          </div>
        </div>

        <div class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">${role === "PUBLIC" ? "公开示范区温湿度日均值" : "最新待处置预警"}</h2>
              <p class="card-desc">${role === "PUBLIC" ? "仅展示管理员审核公开的非涉密区域日均值" : "含预警升级链与小时防抖窗口（点击进入处置）"}</p>
            </div>
            <button class="btn btn-ghost btn-sm" id="ov-more-right">查看全部 →</button>
          </div>
          ${
            role === "PUBLIC"
              ? renderSimpleTable(
                  ["区域", "日期", "指标", "日均值"],
                  (data.public_env || []).slice(0, 8).map((x) => [
                    esc(x.region_name),
                    `<span class="mono">${esc(x.stat_date)}</span>`,
                    esc(x.monitor_type),
                    `<span class="mono">${esc(x.avg_value)}</span>`,
                  ])
                )
              : (data.open_alerts || []).length
              ? renderSimpleTable(
                  ["编号", "区域", "状态", "预警内容"],
                  data.open_alerts.slice(0, 6).map((a) => [
                    `<span class="mono">#${a.alert_id}</span>`,
                    `<span class="mono">${esc(a.region_id)}</span>`,
                    statusBadge(a.handle_status),
                    `<span style="font-size:12.5px;">${esc(a.alert_content)}</span>`,
                  ])
                )
              : `<div class="empty-box">当前辖区暂无未结案预警</div>`
          }
        </div>
      </div>

      ${
        data.recent_audits
          ? `
        <div class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">最近安全与业务审计流水（<span class="mono">sys_audit_log</span>）</h2>
              <p class="card-desc">越权拦截与异常事件经由独立事务提交，业务回滚不可抹除</p>
            </div>
            <button class="btn btn-ghost btn-sm" id="ov-go-audit">进入安全中心 →</button>
          </div>
          ${renderSimpleTable(
            ["时间", "事件类型", "目标对象", "详情"],
            data.recent_audits.slice(0, 6).map((a) => [
              `<span class="mono" style="font-size:12px;">${fmtTime(a.created_at)}</span>`,
              statusBadge(a.action_type),
              `<span class="mono">${esc(a.target_table)}</span>`,
              esc(a.detail),
            ])
          )}
        </div>
      `
          : ""
      }
    `;

    if ($("#ov-ingest-btn")) $("#ov-ingest-btn").onclick = () => openIngestMonitorModal();
    if ($("#ov-fb-btn")) $("#ov-fb-btn").onclick = () => openFeedbackModal();
    $("#ov-probe-btn").onclick = () => switchTab("security");
    $("#ov-more-right").onclick = () => switchTab(role === "PUBLIC" ? "monitoring" : "alerts");
    if ($("#ov-go-audit")) $("#ov-go-audit").onclick = () => switchTab("security");
  }

  // ---------- 2. Monitoring ----------
  async function renderMonitoring(root) {
    const mode = state.subtab.monitoring;
    const latestFlag = mode === "latest" ? "1" : "0";
    const qs = `?latest=${latestFlag}${state.selectedRegion ? `&region_id=${encodeURIComponent(state.selectedRegion)}` : ""}`;
    const data = await api(`/api/monitoring${qs}`);
    const isPub = state.profile.role === "PUBLIC";

    root.innerHTML = `
      <div class="page-header">
        <div>
          <h1>环境监测</h1>
          <p>分钟级温湿度、烟雾、风速与图像采集；<span class="mono">ck_env_metric_range</span> 封堵 SQL 三值逻辑 NULL 绕过</p>
        </div>
        <div class="header-actions">
          ${can("env_monitor_data", "C") ? `<button class="btn btn-warm" id="mon-ingest-btn">模拟传感器上报 / 触发预警</button>` : ""}
        </div>
      </div>

      ${
        isPub
          ? `
        <div class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">公开示范区温湿度日均值</h2>
              <p class="card-desc">公众用户无权访问原始传感器明细，仅展示管理员审核公开的区域日均值</p>
            </div>
          </div>
          ${renderSimpleTable(
            ["林草区域", "统计日期", "监测类型", "日均值"],
            (data.public_env || []).map((r) => [
              esc(r.region_name),
              `<span class="mono">${esc(r.stat_date)}</span>`,
              `<span class="badge badge-pine">${esc(r.monitor_type)}</span>`,
              `<span class="mono">${esc(r.avg_value)}</span>`,
            ])
          )}
        </div>
      `
          : `
        <div style="display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:10px; margin-bottom:14px;">
          <div class="seg-tabs" style="margin-bottom:0;">
            <button class="seg-tab ${mode === "latest" ? "active" : ""}" data-m="latest">最新测点快照</button>
            <button class="seg-tab ${mode === "history" ? "active" : ""}" data-m="history">历史有效样本</button>
            ${data.issues ? `<button class="seg-tab ${mode === "issues" ? "active" : ""}" data-m="issues">异常与剔除审计 (${data.issues.samples.length})</button>` : ""}
          </div>
          <select id="mon-region-filter" class="select" style="width:230px;">
            <option value="">全部可见区域</option>
            ${state.regions
              .filter((r) => state.profile.role !== "RANGER" || state.profile.managed_regions.includes(r.region_id))
              .map((r) => `<option value="${r.region_id}" ${state.selectedRegion === r.region_id ? "selected" : ""}>${r.region_id} · ${esc(r.region_name)}</option>`)
              .join("")}
          </select>
        </div>

        ${
          mode === "issues" && data.issues
            ? `
          <div class="card">
            <div class="card-header">
              <div>
                <h2 class="card-title">异常监测数据队列（<span class="mono">v_env_abnormal_data</span>）</h2>
                <p class="card-desc">包含 INVALID 待复核样本及超阈值极值；数据管理员可直接订正并重评预警</p>
              </div>
            </div>
            ${renderSimpleTable(
              ["ID", "区域", "传感器", "类型", "采集时间", "数值/路径", "状态", "操作"],
              data.issues.samples.map((s) => [
                `<span class="mono">#${s.data_id}</span>`,
                `<span class="mono">${esc(s.region_id || s.region_name)}</span>`,
                `<span class="mono">${esc(s.sensor_id)}</span>`,
                esc(s.monitor_type),
                `<span class="mono" style="font-size:12px;">${fmtTime(s.collect_at)}</span>`,
                `<span class="mono">${esc(s.metric_value ?? s.image_path ?? "—")}</span>`,
                statusBadge(s.data_status),
                s.data_status === "INVALID" && can("env_monitor_data", "U")
                  ? `<button class="btn btn-secondary btn-sm btn-correct-mon" data-id="${s.data_id}" data-type="${s.monitor_type}">复核订正</button>`
                  : "—",
              ])
            )}
          </div>
          <div class="card">
            <div class="card-header"><h2 class="card-title">采集端剔除与量程拦截审计（<span class="mono">INVALID_DATA</span>）</h2></div>
            ${
              data.issues.events.length
                ? renderSimpleTable(
                    ["记录时间", "审计说明"],
                    data.issues.events.slice(0, 20).map((e) => [
                      `<span class="mono" style="font-size:12px;">${fmtTime(e.time)}</span>`,
                      esc(e.detail),
                    ])
                  )
                : `<div class="empty-box">暂无异常剔除事件</div>`
            }
          </div>
        `
            : `
          <div class="card">
            <div class="card-header">
              <div>
                <h2 class="card-title">${mode === "latest" ? "各传感器最新一条有效数据" : "环境监测历史有效样本"}</h2>
                <p class="card-desc">仅返回 <span class="mono">VALID</span> 样本，护林员自动过滤为本人辖区</p>
              </div>
            </div>
            ${renderSimpleTable(
              ["ID", "区域", "传感器", "监测类型", "采集时间", "监测值 / 图像路径"],
              (data.records || []).map((r) => [
                `<span class="mono">#${r.data_id}</span>`,
                `<span class="mono">${esc(r.region_id)}</span>`,
                `<span class="mono">${esc(r.sensor_id)}</span>`,
                `<span class="badge badge-pine">${esc(r.monitor_type)}</span>`,
                `<span class="mono" style="font-size:12px;">${fmtTime(r.collect_at)}</span>`,
                `<span class="mono">${esc(r.metric_value ?? r.image_path ?? "—")}</span>`,
              ])
            )}
          </div>
        `
        }
      `
      }
    `;

    root.querySelectorAll(".seg-tab").forEach((b) => {
      b.onclick = () => {
        state.subtab.monitoring = b.dataset.m;
        renderMonitoring(root);
      };
    });
    if ($("#mon-region-filter")) {
      $("#mon-region-filter").onchange = (e) => {
        state.selectedRegion = e.target.value;
        renderMonitoring(root);
      };
    }
    if ($("#mon-ingest-btn")) $("#mon-ingest-btn").onclick = () => openIngestMonitorModal();
    root.querySelectorAll(".btn-correct-mon").forEach((b) => {
      b.onclick = () => openCorrectMonitorModal(b.dataset.id, b.dataset.type);
    });
  }

  function openIngestMonitorModal() {
    const sensorOpts = state.sensors
      .filter((s) => s.is_enabled)
      .map((s) => `<option value="${s.sensor_id}" data-type="${s.monitor_type}">${s.sensor_id} · ${s.region_id} (${s.monitor_type})</option>`)
      .join("");
    openModal(
      "模拟传感器数据上报（自动触发预警评估）",
      `
      <div style="display:flex; gap:8px; margin-bottom:14px; flex-wrap:wrap;">
        <button type="button" class="btn btn-secondary btn-sm" id="preset-fire">一键填入：42.5℃ 高温触发火险预警</button>
        <button type="button" class="btn btn-danger-soft btn-sm" id="preset-dirty">一键填入：湿度 150% 测 CHECK 3819</button>
      </div>
      <form id="ingest-form">
        <div class="form-grid-2">
          <div class="field">
            <label>传感器</label>
            <select id="ing-sensor" class="select">${sensorOpts}</select>
          </div>
          <div class="field">
            <label>监测类型（自动同步）</label>
            <input id="ing-type" class="input mono" readonly />
          </div>
        </div>
        <div class="form-grid-2">
          <div class="field">
            <label>采集时间（分钟级）</label>
            <input id="ing-time" class="input mono" type="datetime-local" value="${nowIsoMinute()}" required />
          </div>
          <div class="field">
            <label>监测数值（IMAGE 留空）</label>
            <input id="ing-val" class="input mono" type="text" placeholder="如 42.50" />
          </div>
        </div>
        <div class="form-grid-2">
          <div class="field">
            <label>图像路径（仅 IMAGE 填）</label>
            <input id="ing-img" class="input mono" type="text" placeholder="/img/cam01.jpg" />
          </div>
          <div class="field">
            <label>数据状态</label>
            <select id="ing-status" class="select">
              <option value="VALID">VALID（有效，进入预警匹配）</option>
              <option value="INVALID">INVALID（无效，剔除并写审计）</option>
            </select>
          </div>
        </div>
        <div class="modal-foot">
          <button type="submit" class="btn btn-warm">提交至 MySQL 事务</button>
        </div>
      </form>
    `,
      (modal, close) => {
        const sel = $("#ing-sensor", modal);
        const typeInp = $("#ing-type", modal);
        const syncType = () => {
          const opt = sel.options[sel.selectedIndex];
          typeInp.value = opt ? opt.dataset.type : "TEMP";
        };
        syncType();
        sel.onchange = syncType;

        $("#preset-fire", modal).onclick = () => {
          sel.value = "SEN-001";
          syncType();
          $("#ing-val", modal).value = "42.50";
          $("#ing-img", modal).value = "";
          $("#ing-status", modal).value = "VALID";
        };
        $("#preset-dirty", modal).onclick = () => {
          sel.value = "SEN-002";
          syncType();
          $("#ing-val", modal).value = "150.00";
          $("#ing-img", modal).value = "";
          $("#ing-status", modal).value = "VALID";
        };

        $("#ingest-form", modal).onsubmit = async (e) => {
          e.preventDefault();
          try {
            const res = await api("/telemetry/monitor", {
              method: "POST",
              body: {
                sensor_id: sel.value,
                collect_at: $("#ing-time", modal).value + ":00+08:00",
                monitor_type: typeInp.value,
                metric_value: $("#ing-val", modal).value.trim() || null,
                image_path: $("#ing-img", modal).value.trim() || null,
                data_status: $("#ing-status", modal).value,
              },
            });
            close();
            if (res.discarded) {
              toast("样本标记为 INVALID，已剔除并写入 sys_audit_log", false, "200 OK · 已审计剔除");
            } else {
              toast(
                `入库成功 (data_id=#${res.data_id})，触发新增预警 ${res.alerts_created} 条（同小时窗重复规则已幂等去重）`,
                false,
                "200 OK · 事务提交"
              );
            }
            switchTab(state.tab);
          } catch (err) {
            toast(err.message, true, `HTTP ${err.status || 400}`);
          }
        };
      }
    );
  }

  function openCorrectMonitorModal(dataId, mtype) {
    openModal(
      `复核订正异常记录 #${dataId}`,
      `
      <form id="correct-form">
        <div class="field">
          <label>${mtype === "IMAGE" ? "有效图像路径" : `更正后的 ${mtype} 有效数值`}</label>
          <input id="cor-val" class="input mono" required placeholder="${mtype === "IMAGE" ? "/img/fixed.jpg" : "如 24.50"}" />
        </div>
        <div class="modal-foot">
          <button type="submit" class="btn btn-primary">确认有效并重评预警</button>
        </div>
      </form>
    `,
      (modal, close) => {
        $("#correct-form", modal).onsubmit = async (e) => {
          e.preventDefault();
          try {
            const v = $("#cor-val", modal).value.trim();
            const body = mtype === "IMAGE" ? { image_path: v } : { metric_value: v };
            const res = await api(`/api/monitoring/${dataId}/correct`, { method: "POST", body });
            close();
            toast(`复核通过（新增预警 ${res.alerts_created} 条），已写入审计日志`, false, "200 OK");
            switchTab("monitoring");
          } catch (err) {
            toast(err.message, true, `HTTP ${err.status}`);
          }
        };
      }
    );
  }

  // ---------- 3. Alerts ----------
  async function renderAlerts(root) {
    if (state.profile.role === "PUBLIC") {
      root.innerHTML = `<div class="page-header"><div><h1>灾害预警</h1><p>内部预警应急调度与规则引擎</p></div></div>
        <div class="locked-box"><strong>权限隔离生效（PUBLIC 角色）</strong><div style="margin-top:6px;">公众用户无权访问内部预警记录与规则库，如需上报林区异常线索请前往「设备与反馈」提交。</div></div>`;
      return;
    }
    const data = await api("/api/alerts");
    const mode = state.subtab.alerts;
    const canHandle = can("alert_record", "U");
    const canRule = can("alert_rule", "U");

    root.innerHTML = `
      <div class="page-header">
        <div>
          <h1>灾害预警</h1>
          <p>支持单/双条件规则匹配、小时窗防抖去重（<span class="mono">dedup_window</span>）、自关联升级链与站内信回执</p>
        </div>
      </div>

      <div class="seg-tabs">
        <button class="seg-tab ${mode === "open" ? "active" : ""}" data-a="open">待处置预警 (${(data.open_alerts || []).length})</button>
        ${data.inbox ? `<button class="seg-tab ${mode === "inbox" ? "active" : ""}" data-a="inbox">我的站内信 (${data.inbox.length})</button>` : ""}
        ${data.rules ? `<button class="seg-tab ${mode === "rules" ? "active" : ""}" data-a="rules">预警规则库 (${data.rules.length})</button>` : ""}
      </div>

      ${
        mode === "open"
          ? `
        <div class="card">
          ${
            (data.open_alerts || []).length
              ? renderSimpleTable(
                  ["编号", "规则", "区域", "触发时间", "状态", "预警内容", "处置操作"],
                  data.open_alerts.map((a) => [
                    `<span class="mono">#${a.alert_id}</span>`,
                    `<span class="mono">${esc(a.rule_id)}</span>`,
                    `<span class="mono">${esc(a.region_id)}</span>`,
                    `<span class="mono" style="font-size:12px;">${fmtTime(a.triggered_at)}</span>`,
                    statusBadge(a.handle_status),
                    esc(a.alert_content),
                    canHandle
                      ? a.handle_status === "PENDING"
                        ? `<button class="btn btn-secondary btn-sm btn-alert-start" data-id="${a.alert_id}">接单处置</button>`
                        : `<button class="btn btn-primary btn-sm btn-alert-close" data-id="${a.alert_id}">结案</button>`
                      : "—",
                  ])
                )
              : `<div class="empty-box">当前范围内所有灾害预警均已结案</div>`
          }
        </div>
      `
          : mode === "inbox"
          ? `
        <div class="card">
          ${
            (data.inbox || []).length
              ? renderSimpleTable(
                  ["通知ID", "预警", "区域", "发送时间", "状态", "内容", "回执"],
                  data.inbox.map((n) => [
                    `<span class="mono">#${n.notify_id}</span>`,
                    `<span class="mono">#${n.alert_id}</span>`,
                    `<span class="mono">${esc(n.region_id)}</span>`,
                    `<span class="mono" style="font-size:12px;">${fmtTime(n.sent_at)}</span>`,
                    statusBadge(n.receive_status),
                    esc(n.alert_content),
                    n.receive_status === "DELIVERED" && can("alert_notification", "U")
                      ? `<button class="btn btn-secondary btn-sm btn-ack-notify" data-id="${n.notify_id}">确认已读</button>`
                      : "—",
                  ])
                )
              : `<div class="empty-box">您的站内信收件箱为空</div>`
          }
        </div>
      `
          : `
        <div class="card">
          ${renderSimpleTable(
            ["规则编号", "类型", "主条件", "级别", "时限", "状态", "启停"],
            (data.rules || []).map((r) => [
              `<span class="mono">${esc(r.rule_id)}</span>`,
              esc(r.alert_type),
              `<span class="mono">${esc(r.monitor_type)} ${esc(r.operator)} ${esc(r.threshold_value)}${r.secondary_monitor_type ? ` 且 ${esc(r.secondary_monitor_type)} ${esc(r.secondary_operator)} ${esc(r.secondary_threshold_value)}` : ""}</span>`,
              statusBadge(r.alert_level),
              `<span class="mono">${r.response_limit_hours}h</span>`,
              r.is_enabled ? `<span class="badge badge-pine">已启用</span>` : `<span class="badge badge-stone">已停用</span>`,
              canRule
                ? `<button class="btn btn-secondary btn-sm btn-toggle-rule" data-id="${r.rule_id}" data-en="${r.is_enabled ? "0" : "1"}">${r.is_enabled ? "停用" : "启用"}</button>`
                : "—",
            ])
          )}
        </div>
      `
      }
    `;

    root.querySelectorAll(".seg-tab").forEach((b) => {
      b.onclick = () => {
        state.subtab.alerts = b.dataset.a;
        renderAlerts(root);
      };
    });
    root.querySelectorAll(".btn-alert-start").forEach((b) => {
      b.onclick = async () => {
        try {
          await api(`/api/alerts/${b.dataset.id}/handle`, { method: "POST", body: { status: "PROCESSING" } });
          toast(`预警 #${b.dataset.id} 已转为处置中 (PROCESSING)`, false, "200 OK");
          renderAlerts(root);
        } catch (err) {
          toast(err.message, true, `HTTP ${err.status}`);
        }
      };
    });
    root.querySelectorAll(".btn-alert-close").forEach((b) => {
      b.onclick = () =>
        openModal(
          `结案灾害预警 #${b.dataset.id}`,
          `<form id="close-alert-form">
            <div class="field"><label>现场处置结果（必填）</label><textarea id="alert-res-txt" class="textarea" required placeholder="例如：已现场核查林区并消除火险隐患"></textarea></div>
            <div class="modal-foot"><button type="submit" class="btn btn-primary">确认结案 (CLOSED)</button></div>
          </form>`,
          (modal, close) => {
            $("#close-alert-form", modal).onsubmit = async (e) => {
              e.preventDefault();
              try {
                await api(`/api/alerts/${b.dataset.id}/handle`, {
                  method: "POST",
                  body: { status: "CLOSED", result: $("#alert-res-txt", modal).value },
                });
                close();
                toast(`预警 #${b.dataset.id} 已结案并记录审计`, false, "200 OK");
                renderAlerts(root);
              } catch (err) {
                toast(err.message, true, `HTTP ${err.status}`);
              }
            };
          }
        );
    });
    root.querySelectorAll(".btn-ack-notify").forEach((b) => {
      b.onclick = async () => {
        try {
          await api(`/api/notifications/${b.dataset.id}/ack`, { method: "POST" });
          toast(`站内信 #${b.dataset.id} 已回执确认阅读`, false, "200 OK");
          renderAlerts(root);
        } catch (err) {
          toast(err.message, true, `HTTP ${err.status}`);
        }
      };
    });
    root.querySelectorAll(".btn-toggle-rule").forEach((b) => {
      b.onclick = async () => {
        try {
          await api("/api/alert-rules", {
            method: "POST",
            body: { rule_id: b.dataset.id, create: false, is_enabled: b.dataset.en === "1" },
          });
          toast(`规则 ${b.dataset.id} 状态已更新`, false, "200 OK");
          renderAlerts(root);
        } catch (err) {
          toast(err.message, true, `HTTP ${err.status}`);
        }
      };
    });
  }

  // ---------- 4. Resources ----------
  async function renderResources(root) {
    if (state.profile.role === "PUBLIC") {
      root.innerHTML = `<div class="page-header"><div><h1>林草资源</h1><p>树木（按株）与草地（按公顷）台账</p></div></div>
        <div class="locked-box"><strong>权限隔离生效（PUBLIC 角色）</strong><div style="margin-top:6px;">公众用户请从「生态总览」或「报表与视图 → v_stat_public_overview」查看公开汇总统计，无法访问内部台账明细与变动流水。</div></div>`;
      return;
    }
    const data = await api("/api/resources");
    const mode = state.subtab.resources;
    const canUpdate = can("forestry_resource", "U");
    const canCreate = can("forestry_resource", "C");

    root.innerHTML = `
      <div class="page-header">
        <div>
          <h1>林草资源</h1>
          <p>悲观行锁增量更新（<span class="mono">SELECT ... FOR UPDATE</span>）+ 触发器保护 <span class="mono">resource_change_log</span> 永久只允许追加</p>
        </div>
        <div class="header-actions">
          ${canCreate ? `<button class="btn btn-primary" id="res-create-btn">新建林草资源建档</button>` : ""}
        </div>
      </div>

      <div class="seg-tabs">
        <button class="seg-tab ${mode === "list" ? "active" : ""}" data-r="list">资源台账 (${(data.items || []).length})</button>
        ${data.changes ? `<button class="seg-tab ${mode === "changes" ? "active" : ""}" data-r="changes">永久变动留痕 (${data.changes.length})</button>` : ""}
      </div>

      ${
        mode === "list"
          ? `
        <div class="card">
          ${renderSimpleTable(
            ["编号", "类型", "区域", "品种名称", "数量/面积", "生长阶段", "操作"],
            (data.items || []).map((r) => [
              `<span class="mono">${esc(r.resource_id)}</span>`,
              r.resource_type === "TREE" ? `<span class="badge badge-pine">树木</span>` : `<span class="badge badge-amber">草地</span>`,
              `<span class="mono">${esc(r.region_id)}</span>`,
              esc(r.species_name),
              `<span class="mono">${esc(r.quantity_or_area)} ${esc(r.measure_unit)}</span>`,
              `<span class="badge badge-stone">${esc(r.growth_stage)}</span>`,
              canUpdate
                ? `<button class="btn btn-secondary btn-sm btn-upd-res" data-id="${r.resource_id}" data-stage="${r.growth_stage}" data-unit="${r.measure_unit}">增量变动</button>`
                : "—",
            ])
          )}
        </div>
      `
          : `
        <div class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">资源变动永久留痕流水</h2>
              <p class="card-desc">由触发器 <span class="mono">TRG3</span> 保护：禁止任何 DELETE 或 UPDATE 篡改历史</p>
            </div>
          </div>
          ${renderSimpleTable(
            ["流水ID", "资源编号", "变动类型", "变动前 → 后", "阶段变化", "变动原因", "时间"],
            (data.changes || []).map((c) => [
              `<span class="mono">#${c.change_id}</span>`,
              `<span class="mono">${esc(c.resource_id)}</span>`,
              `<span class="badge badge-pine">${esc(c.change_type)}</span>`,
              `<span class="mono">${esc(c.before_value)} → ${esc(c.after_value)}</span>`,
              `<span class="mono" style="font-size:12px;">${esc(c.before_stage || "—")} → ${esc(c.after_stage || "—")}</span>`,
              esc(c.change_reason),
              `<span class="mono" style="font-size:12px;">${fmtTime(c.changed_at)}</span>`,
            ])
          )}
        </div>
      `
      }
    `;

    root.querySelectorAll(".seg-tab").forEach((b) => {
      b.onclick = () => {
        state.subtab.resources = b.dataset.r;
        renderResources(root);
      };
    });
    if ($("#res-create-btn")) $("#res-create-btn").onclick = () => openCreateResourceModal(root);
    root.querySelectorAll(".btn-upd-res").forEach((b) => {
      b.onclick = () => openUpdateResourceModal(b.dataset.id, b.dataset.stage, b.dataset.unit, root);
    });
  }

  function openUpdateResourceModal(resId, curStage, unit, root) {
    openModal(
      `原子更新资源 ${resId}（自动写留痕）`,
      `<form id="upd-res-form">
        <div class="form-grid-2">
          <div class="field">
            <label>变动类型</label>
            <select id="ur-type" class="select">
              <option value="ADD">ADD（补种 / 扩面，增量 > 0）</option>
              <option value="REDUCE">REDUCE（受灾 / 采伐，增量 < 0）</option>
              <option value="STAGE_UPDATE">STAGE_UPDATE（仅阶段更新，增量 = 0）</option>
            </select>
          </div>
          <div class="field">
            <label>变动增量（单位：${esc(unit)}）</label>
            <input id="ur-delta" class="input mono" value="10" required />
          </div>
        </div>
        <div class="field">
          <label>更新后生长阶段</label>
          <select id="ur-stage" class="select">
            ${["SEEDLING", "GROWING", "MATURE", "DEGRADED"].map((s) => `<option value="${s}" ${s === curStage ? "selected" : ""}>${s}</option>`).join("")}
          </select>
        </div>
        <div class="field">
          <label>变动原因（写入永久留痕）</label>
          <input id="ur-reason" class="input" required placeholder="例如：春季生态补植验收" />
        </div>
        <div class="modal-foot"><button type="submit" class="btn btn-primary">行锁提交并留痕</button></div>
      </form>`,
      (modal, close) => {
        $("#upd-res-form", modal).onsubmit = async (e) => {
          e.preventDefault();
          try {
            const res = await api(`/api/resources/${resId}/update`, {
              method: "POST",
              body: {
                change_type: $("#ur-type", modal).value,
                delta_amount: $("#ur-delta", modal).value.trim(),
                new_stage: $("#ur-stage", modal).value,
                change_reason: $("#ur-reason", modal).value,
              },
            });
            close();
            toast(`更新成功：${res.before_value} → ${res.after_value}（留痕 #${res.change_id}）`, false, "200 OK · 事务提交");
            renderResources(root);
          } catch (err) {
            toast(err.message, true, `HTTP ${err.status}`);
          }
        };
      }
    );
  }

  function openCreateResourceModal(root) {
    const regOpts = state.regions.map((r) => `<option value="${r.region_id}">${r.region_id} · ${esc(r.region_name)}</option>`).join("");
    openModal(
      "新建林草资源台账",
      `<form id="cr-res-form">
        <div class="form-grid-2">
          <div class="field"><label>资源编号</label><input id="cr-id" class="input mono" required placeholder="RES-T099" /></div>
          <div class="field"><label>资源类型</label><select id="cr-type" class="select"><option value="TREE">TREE（按株）</option><option value="GRASSLAND">GRASSLAND（按公顷）</option></select></div>
        </div>
        <div class="form-grid-2">
          <div class="field"><label>所属区域</label><select id="cr-reg" class="select">${regOpts}</select></div>
          <div class="field"><label>品种名称</label><input id="cr-sp" class="input" required placeholder="例如：华北落叶松" /></div>
        </div>
        <div class="form-grid-2">
          <div class="field"><label>初始数量 / 面积</label><input id="cr-qty" class="input mono" required value="120" /></div>
          <div class="field"><label>生长阶段</label><select id="cr-stage" class="select"><option value="SEEDLING">SEEDLING</option><option value="GROWING">GROWING</option><option value="MATURE">MATURE</option></select></div>
        </div>
        <div class="form-grid-2">
          <div class="field"><label>种植 / 建档日期</label><input id="cr-date" class="input mono" type="date" value="${todayIso()}" required /></div>
          <div class="field"><label>建档原因</label><input id="cr-reason" class="input" required value="春季造林建档" /></div>
        </div>
        <div class="modal-foot"><button type="submit" class="btn btn-primary">提交建档</button></div>
      </form>`,
      (modal, close) => {
        $("#cr-res-form", modal).onsubmit = async (e) => {
          e.preventDefault();
          try {
            const res = await api("/api/resources", {
              method: "POST",
              body: {
                resource_id: $("#cr-id", modal).value.trim(),
                resource_type: $("#cr-type", modal).value,
                region_id: $("#cr-reg", modal).value,
                species_name: $("#cr-sp", modal).value.trim(),
                quantity_or_area: $("#cr-qty", modal).value.trim(),
                growth_stage: $("#cr-stage", modal).value,
                planted_date: $("#cr-date", modal).value,
                change_reason: $("#cr-reason", modal).value.trim(),
              },
            });
            close();
            toast(`建档成功：${res.resource_id}（留痕 #${res.change_id}）`, false, "200 OK");
            renderResources(root);
          } catch (err) {
            toast(err.message, true, `HTTP ${err.status}`);
          }
        };
      }
    );
  }

  // ---------- 5. Devices & Feedback ----------
  async function renderDevices(root) {
    const isPub = state.profile.role === "PUBLIC";
    if (isPub) state.subtab.devices = "feedback";
    const mode = state.subtab.devices;
    const [devData, fbData] = await Promise.all([
      isPub ? Promise.resolve({}) : api("/api/devices").catch(() => ({})),
      can("public_feedback", "R") ? api("/api/feedback").catch(() => ({ items: [] })) : Promise.resolve({ items: [] }),
    ]);

    root.innerHTML = `
      <div class="page-header">
        <div>
          <h1>设备运维与公众反馈</h1>
          <p>单调时间戳 <span class="mono">status_updated_at</span> 防迟到心跳覆盖维修结果 · 公众反馈严格按本人/辖区隔离</p>
        </div>
        <div class="header-actions">
          ${can("device_status_data", "C") ? `<button class="btn btn-secondary" id="dev-offline-btn">执行 2 小时离线巡检</button>` : ""}
          ${can("public_feedback", "C") ? `<button class="btn btn-primary" id="fb-new-btn">提交公众异常反馈</button>` : ""}
        </div>
      </div>

      <div class="seg-tabs">
        ${!isPub ? `<button class="seg-tab ${mode === "list" ? "active" : ""}" data-d="list">设备档案 (${(devData.devices || []).length})</button>` : ""}
        ${!isPub && devData.maintenances ? `<button class="seg-tab ${mode === "maint" ? "active" : ""}" data-d="maint">巡检维修记录 (${devData.maintenances.length})</button>` : ""}
        ${can("public_feedback", "R") ? `<button class="seg-tab ${mode === "feedback" ? "active" : ""}" data-d="feedback">公众异常反馈 (${(fbData.items || []).length})</button>` : ""}
      </div>

      ${
        mode === "list" && !isPub
          ? `
        <div class="card">
          ${renderSimpleTable(
            ["设备编号", "名称", "类型", "区域", "供电", "当前状态", "状态生效时间", "操作"],
            (devData.devices || []).map((d) => [
              `<span class="mono">${esc(d.device_id)}</span>`,
              esc(d.device_name),
              esc(d.device_type),
              `<span class="mono">${esc(d.region_id)}</span>`,
              d.is_mobile ? "移动供电" : "固定市电",
              statusBadge(d.current_status),
              `<span class="mono" style="font-size:12px;">${fmtTime(d.status_updated_at)}</span>`,
              can("device_maintenance", "C")
                ? `<button class="btn btn-secondary btn-sm btn-dev-maint" data-id="${d.device_id}">登记维保</button>`
                : "—",
            ])
          )}
        </div>
      `
          : mode === "maint"
          ? `
        <div class="card">
          ${renderSimpleTable(
            ["工单ID", "设备", "类型", "状态变化", "费用", "完工时间", "维修结果"],
            (devData.maintenances || []).map((m) => [
              `<span class="mono">#${m.maintenance_id}</span>`,
              `<span class="mono">${esc(m.device_id)}</span>`,
              esc(m.maintenance_type),
              `${statusBadge(m.before_status)} → ${statusBadge(m.after_status)}`,
              `<span class="mono">¥${esc(m.maintenance_cost)}</span>`,
              `<span class="mono" style="font-size:12px;">${fmtTime(m.maintained_at)}</span>`,
              esc(m.maintenance_result),
            ])
          )}
        </div>
      `
          : `
        <div class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">公众异常线索反馈</h2>
              <p class="card-desc">${isPub ? "行级隔离：仅展示您本人提交的反馈与处理进度" : "按待核实 (PENDING) → 已核实 (VERIFIED) → 已解决 (RESOLVED) 流转"}</p>
            </div>
          </div>
          ${
            (fbData.items || []).length
              ? renderSimpleTable(
                  ["编号", "区域", "类型", "线索描述", "状态", "回复说明", "操作"],
                  fbData.items.map((f) => [
                    `<span class="mono">#${f.feedback_id}</span>`,
                    `<span class="mono">${esc(f.region_id)}</span>`,
                    esc(f.feedback_type),
                    esc(f.description),
                    statusBadge(f.handle_status),
                    esc(f.reply_content || "—"),
                    can("public_feedback", "U") && f.handle_status !== "RESOLVED"
                      ? `<button class="btn btn-secondary btn-sm btn-handle-fb" data-id="${f.feedback_id}" data-next="${f.handle_status === "PENDING" ? "VERIFIED" : "RESOLVED"}">${f.handle_status === "PENDING" ? "标记核实" : "标记解决"}</button>`
                      : "—",
                  ])
                )
              : `<div class="empty-box">暂无反馈记录</div>`
          }
        </div>
      `
      }
    `;

    root.querySelectorAll(".seg-tab").forEach((b) => {
      b.onclick = () => {
        state.subtab.devices = b.dataset.d;
        renderDevices(root);
      };
    });
    if ($("#dev-offline-btn")) {
      $("#dev-offline-btn").onclick = async () => {
        try {
          const flagged = await api("/telemetry/check-offline", { method: "POST" });
          toast(`巡检完成：新标记离线设备 ${flagged.length} 台${flagged.length ? ` (${flagged.join(", ")})` : ""}`, false, "200 OK");
          renderDevices(root);
        } catch (err) {
          toast(err.message, true, `HTTP ${err.status}`);
        }
      };
    }
    if ($("#fb-new-btn")) $("#fb-new-btn").onclick = () => openFeedbackModal();
    root.querySelectorAll(".btn-dev-maint").forEach((b) => {
      b.onclick = () => openMaintenanceModal(b.dataset.id, root);
    });
    root.querySelectorAll(".btn-handle-fb").forEach((b) => {
      b.onclick = () =>
        openModal(
          `处理公众反馈 #${b.dataset.id} → ${b.dataset.next}`,
          `<form id="hfb-form">
            <div class="field"><label>处理说明 / 公众回复</label><textarea id="hfb-reply" class="textarea" required placeholder="请填写核实情况或处置结果"></textarea></div>
            <div class="modal-foot"><button type="submit" class="btn btn-primary">提交处理</button></div>
          </form>`,
          (modal, close) => {
            $("#hfb-form", modal).onsubmit = async (e) => {
              e.preventDefault();
              try {
                await api(`/api/feedback/${b.dataset.id}/handle`, {
                  method: "POST",
                  body: { status: b.dataset.next, reply: $("#hfb-reply", modal).value },
                });
                close();
                toast(`反馈 #${b.dataset.id} 状态已更新为 ${b.dataset.next}`, false, "200 OK");
                renderDevices(root);
              } catch (err) {
                toast(err.message, true, `HTTP ${err.status}`);
              }
            };
          }
        );
    });
  }

  function openFeedbackModal() {
    const regOpts = state.regions.map((r) => `<option value="${r.region_id}">${r.region_id} · ${esc(r.region_name)}</option>`).join("");
    openModal(
      "提交林草异常线索反馈",
      `<form id="new-fb-form">
        <div class="form-grid-2">
          <div class="field"><label>涉及区域</label><select id="fb-reg" class="select">${regOpts}</select></div>
          <div class="field"><label>异常类型</label><select id="fb-type" class="select"><option value="FIRE_CLUE">FIRE_CLUE（火情烟雾线索）</option><option value="PEST_CLUE">PEST_CLUE（病虫害线索）</option><option value="ILLEGAL_LOGGING">ILLEGAL_LOGGING（违规砍伐）</option><option value="OTHER">OTHER（其他生态异常）</option></select></div>
        </div>
        <div class="field"><label>详细描述</label><textarea id="fb-desc" class="textarea" required placeholder="请描述具体地点与现场情况…"></textarea></div>
        <div class="modal-foot"><button type="submit" class="btn btn-primary">提交线索</button></div>
      </form>`,
      (modal, close) => {
        $("#new-fb-form", modal).onsubmit = async (e) => {
          e.preventDefault();
          try {
            const res = await api("/api/feedback", {
              method: "POST",
              body: {
                region_id: $("#fb-reg", modal).value,
                feedback_type: $("#fb-type", modal).value,
                description: $("#fb-desc", modal).value.trim(),
              },
            });
            close();
            toast(`反馈已提交 (#${res.feedback_id})，提交人 ID 由会话自动注入`, false, "200 OK");
            switchTab("devices");
          } catch (err) {
            toast(err.message, true, `HTTP ${err.status}`);
          }
        };
      }
    );
  }

  function openMaintenanceModal(devId, root) {
    const nowStr = nowIsoMinute();
    openModal(
      `登记设备维保 ${devId}`,
      `<form id="maint-form">
        <div class="form-grid-2">
          <div class="field"><label>维护类型</label><select id="m-type" class="select"><option value="REPAIR">REPAIR（故障维修）</option><option value="INSPECT">INSPECT（日常巡检）</option><option value="REPLACE">REPLACE（备件更换）</option></select></div>
          <div class="field"><label>维护后状态</label><select id="m-after" class="select"><option value="NORMAL">NORMAL（恢复正常）</option><option value="FAULT">FAULT（待二次维修）</option><option value="OFFLINE">OFFLINE（下线停用）</option></select></div>
        </div>
        <div class="form-grid-2">
          <div class="field"><label>派单时间</label><input id="m-disp" class="input mono" type="datetime-local" value="${nowStr}" required /></div>
          <div class="field"><label>完工时间（须 >= 派单）</label><input id="m-done" class="input mono" type="datetime-local" value="${nowStr}" required /></div>
        </div>
        <div class="field"><label>维护费用（元）</label><input id="m-cost" class="input mono" value="180.00" required /></div>
        <div class="field"><label>维护内容</label><input id="m-cont" class="input" required value="校准探头并更换防潮密封圈" /></div>
        <div class="field"><label>维护结果</label><input id="m-res" class="input" required value="数据采集与通信恢复正常" /></div>
        <div class="modal-foot"><button type="submit" class="btn btn-primary">提交并同步设备档案</button></div>
      </form>`,
      (modal, close) => {
        $("#maint-form", modal).onsubmit = async (e) => {
          e.preventDefault();
          try {
            const res = await api(`/api/devices/${devId}/maintenance`, {
              method: "POST",
              body: {
                maintenance_type: $("#m-type", modal).value,
                dispatched_at: $("#m-disp", modal).value + ":00+08:00",
                maintained_at: $("#m-done", modal).value + ":00+08:00",
                after_status: $("#m-after", modal).value,
                maintenance_cost: $("#m-cost", modal).value.trim(),
                maintenance_content: $("#m-cont", modal).value.trim(),
                maintenance_result: $("#m-res", modal).value.trim(),
              },
            });
            close();
            toast(`工单 #${res.maintenance_id} 提交成功：${res.before_status} → ${res.after_status}`, false, "200 OK");
            renderDevices(root);
          } catch (err) {
            toast(err.message, true, `HTTP ${err.status}`);
          }
        };
      }
    );
  }

  // ---------- 6. Reports & 15 SQL Views ----------
  async function renderReports(root) {
    const data = await api("/api/reports/workspace");
    if (state.profile.role === "PUBLIC") state.subtab.reports = "views";
    const mode = state.subtab.reports;

    root.innerHTML = `
      <div class="page-header">
        <div>
          <h1>统计报表与 15 业务视图</h1>
          <p>模板审核准入（<span class="mono">TRG5</span>）· 真实 CSV 生成与辖区过滤下载 · 15 个 SQL 视图按角色即时验证</p>
        </div>
      </div>

      <div class="seg-tabs">
        ${state.profile.role !== "PUBLIC" ? `<button class="seg-tab ${mode === "reports" ? "active" : ""}" data-rp="reports">统计报表中心</button>` : ""}
        <button class="seg-tab ${mode === "views" ? "active" : ""}" data-rp="views">15 个 SQL 业务视图浏览器</button>
      </div>

      ${
        mode === "reports"
          ? `
        ${
          data.templates
            ? `
          <div class="card">
            <div class="card-header">
              <div>
                <h2 class="card-title">报表模板库（<span class="mono">report_template</span>）</h2>
                <p class="card-desc">未审核模板会被触发器 <span class="mono">TRG5</span> 拦截禁止生成</p>
              </div>
            </div>
            ${renderSimpleTable(
              ["模板ID", "报表名称", "维度", "周期", "审核态", "操作"],
              data.templates.map((t) => [
                `<span class="mono">${esc(t.template_id)}</span>`,
                esc(t.report_name),
                `<span class="mono">${esc(t.stat_dimension)}</span>`,
                `<span class="mono">${esc(t.generate_cycle)}</span>`,
                t.is_approved ? statusBadge("APPROVED") : statusBadge("PENDING"),
                `<div style="display:flex; gap:6px;">
                  ${!t.is_approved && can("report_template", "U") ? `<button class="btn btn-warm btn-sm btn-approve-tpl" data-id="${t.template_id}">审核通过</button>` : ""}
                  ${t.is_approved && can("generated_report", "C") ? `<button class="btn btn-secondary btn-sm btn-gen-rep" data-id="${t.template_id}" data-cycle="${t.generate_cycle}">生成 CSV</button>` : ""}
                </div>`,
              ])
            )}
          </div>
        `
            : ""
        }

        <div class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">已归档统计报表（<span class="mono">generated_report</span>）</h2>
              <p class="card-desc">护林员下载区域报表时，后端按本人辖区自动裁剪 CSV 行数据</p>
            </div>
          </div>
          ${renderSimpleTable(
            ["报表ID", "报表名称", "统计周期", "维度", "发布状态", "操作"],
            (data.reports || []).map((r) => [
              `<span class="mono">#${r.report_id}</span>`,
              esc(r.report_name),
              `<span class="mono">${esc(r.stat_period)}</span>`,
              `<span class="mono">${esc(r.stat_dimension)}</span>`,
              r.published_at ? `<span class="badge badge-pine">已发布</span>` : `<span class="badge badge-stone">草稿</span>`,
              `<div style="display:flex; gap:6px;">
                ${r.has_file && !r.published_at && can("generated_report", "U") ? `<button class="btn btn-secondary btn-sm btn-pub-rep" data-id="${r.report_id}">发布</button>` : ""}
                ${r.has_file ? `<button class="btn btn-primary btn-sm btn-dl-rep" data-id="${r.report_id}">下载 CSV</button>` : `<span style="font-size:12px; color:var(--text-muted);">样本记录（点击上方生成真实 CSV）</span>`}
              </div>`,
            ])
          )}
        </div>
      `
          : `
        <div class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">15 个 SQL 业务视图实时查询</h2>
              <p class="card-desc">虚线加锁视图表示当前角色无权访问——点击即可现场触发真实 <span class="mono">403 Forbidden</span> 拦截并记录审计！</p>
            </div>
          </div>
          <div class="view-chips">
            ${(data.views || [])
              .map(
                (v) => `
              <button class="view-chip ${v.allowed ? "" : "locked"} ${state.activeViewName === v.name ? "active" : ""}" data-view="${v.name}">
                ${v.allowed ? "✓" : "🔒"} ${v.name}${v.scoped ? " · 辖区" : ""}
              </button>
            `
              )
              .join("")}
          </div>
          <div id="view-result-box">
            ${
              state.activeViewData
                ? renderViewResult(state.activeViewData)
                : `<div class="empty-box">点击上方任意 SQL 视图名称，实时从 MySQL 查询结果（推荐测试 <span class="mono">v_env_sensor_summary</span> 看手机号脱敏，或用公众账号点加锁视图测越权拦截）</div>`
            }
          </div>
        </div>
      `
      }
    `;

    root.querySelectorAll(".seg-tab").forEach((b) => {
      b.onclick = () => {
        state.subtab.reports = b.dataset.rp;
        renderReports(root);
      };
    });
    root.querySelectorAll(".btn-approve-tpl").forEach((b) => {
      b.onclick = async () => {
        try {
          await api(`/api/reports/templates/${b.dataset.id}/approve`, { method: "POST" });
          toast(`模板 ${b.dataset.id} 已审核通过并绑定审核人`, false, "200 OK");
          renderReports(root);
        } catch (err) {
          toast(err.message, true, `HTTP ${err.status}`);
        }
      };
    });
    root.querySelectorAll(".btn-gen-rep").forEach((b) => {
      b.onclick = () => {
        const defPeriod = b.dataset.cycle === "DAILY" ? "2026-11-20" : b.dataset.cycle === "WEEKLY" ? "2026-W47" : "2026-11";
        openModal(
          `生成真实 CSV 报表（${b.dataset.id}）`,
          `<form id="gen-rep-form">
            <div class="field"><label>统计周期（日报 YYYY-MM-DD / 周报 YYYY-Www / 月报 YYYY-MM）</label><input id="gr-period" class="input mono" value="${defPeriod}" required /></div>
            <div class="modal-foot"><button type="submit" class="btn btn-primary">立即生成真实 CSV</button></div>
          </form>`,
          (modal, close) => {
            $("#gen-rep-form", modal).onsubmit = async (e) => {
              e.preventDefault();
              try {
                const res = await api("/api/reports/generate", {
                  method: "POST",
                  body: { template_id: b.dataset.id, stat_period: $("#gr-period", modal).value.trim() },
                });
                close();
                toast(res.created ? `已生成报表 #${res.report_id} 真实 CSV 文件` : `该周期报表 #${res.report_id} 已存在（幂等复用）`, false, "200 OK");
                renderReports(root);
              } catch (err) {
                toast(err.message, true, `HTTP ${err.status}`);
              }
            };
          }
        );
      };
    });
    root.querySelectorAll(".btn-pub-rep").forEach((b) => {
      b.onclick = async () => {
        try {
          await api(`/api/reports/${b.dataset.id}/publish`, { method: "POST" });
          toast(`报表 #${b.dataset.id} 已发布，授权角色可下载`, false, "200 OK");
          renderReports(root);
        } catch (err) {
          toast(err.message, true, `HTTP ${err.status}`);
        }
      };
    });
    root.querySelectorAll(".btn-dl-rep").forEach((b) => {
      b.onclick = async () => {
        try {
          const resp = await api(`/reports/${b.dataset.id}/download`, { raw: true });
          const blob = await resp.blob();
          const url = URL.createObjectURL(blob);
          const a = document.createElement("a");
          a.href = url;
          a.download = `forestry-report-${b.dataset.id}.csv`;
          a.click();
          URL.revokeObjectURL(url);
          toast(`已下载 forestry-report-${b.dataset.id}.csv`, false, "200 OK · text/csv");
        } catch (err) {
          toast(err.message, true, `HTTP ${err.status}`);
        }
      };
    });
    root.querySelectorAll(".view-chip").forEach((b) => {
      b.onclick = async () => {
        const vname = b.dataset.view;
        state.activeViewName = vname;
        root.querySelectorAll(".view-chip").forEach((x) => x.classList.toggle("active", x.dataset.view === vname));
        const box = $("#view-result-box");
        box.innerHTML = `<div class="empty-box">正在执行 SELECT * FROM ${esc(vname)}…</div>`;
        try {
          const res = await api(`/api/views/${vname}`);
          state.activeViewData = res;
          box.innerHTML = renderViewResult(res);
          toast(`视图 ${vname} 查询成功，返回 ${res.rows.length} 行`, false, "200 OK");
        } catch (err) {
          state.activeViewData = null;
          box.innerHTML = `<div class="locked-box"><strong>HTTP ${err.status || 403} · 数据库安全层已拦截</strong><div style="margin-top:6px;">${esc(err.message)}</div><div style="margin-top:6px; font-size:12px;">本次越权访问已通过独立事务记入 <span class="mono">sys_audit_log</span>，切换管理员/监管账号可查证。</div></div>`;
          toast(err.message, true, `HTTP ${err.status || 403} · ACCESS_DENIED`);
        }
      };
    });
  }

  function renderViewResult(res) {
    if (!res.rows || !res.rows.length) {
      return `<div class="empty-box">视图 <span class="mono">${esc(res.view_name)}</span> 当前返回 0 行</div>`;
    }
    const cols = Object.keys(res.rows[0]);
    return `
      <div style="margin-bottom:8px; font-size:12.5px; color:var(--text-secondary);">
        视图 <strong class="mono">${esc(res.view_name)}</strong> · 共 <strong>${res.rows.length}</strong> 行
      </div>
      ${renderSimpleTable(
        cols,
        res.rows.map((r) => cols.map((c) => `<span class="mono" style="font-size:12px;">${esc(r[c] ?? "NULL")}</span>`))
      )}
    `;
  }

  // ---------- 7. Security & Audit ----------
  async function renderSecurity(root) {
    const data = await api("/api/security/overview");
    const roleLabels = { ADMIN: "系统管理员", DATA_ADMIN: "数据管理员", RANGER: "区域护林员", PUBLIC: "公众用户", SUPERVISOR: "监管人员" };
    const objs = ["env_monitor_data", "alert_record", "forestry_resource", "device_archive", "generated_report", "public_feedback", "sys_audit_log"];

    root.innerHTML = `
      <div class="page-header">
        <div>
          <h1>安全保护与审计中心</h1>
          <p>PBKDF2 独立盐哈希 · 5 次锁 15 分钟 · 30 分钟超时 · 实时 RBAC + 行级权限隔离 + 独立事务审计</p>
        </div>
      </div>

      <div class="card">
        <div class="card-header">
          <div>
            <h2 class="card-title">实时安全攻防演示台（录视频必点）</h2>
            <p class="card-desc">直接向后端发送真实越权/脏数据请求，现场验证 HTTP 403 / MySQL Error 3819 与独立审计留痕</p>
          </div>
        </div>
        <div class="probe-grid">
          <div class="probe-card">
            <div>
              <strong style="font-size:13.5px;">① 垂直越权：读取设备健康视图</strong>
              <p class="card-desc">用公众/数据管理员账号点击，触发 RBAC 403 拦截并写 <span class="mono">ACCESS_DENIED</span></p>
            </div>
            <button class="btn btn-secondary btn-sm btn-probe" data-case="read_device_view">立即实测</button>
          </div>
          <div class="probe-card">
            <div>
              <strong style="font-size:13.5px;">② 水平越权：跨区查 REG-F03 预警</strong>
              <p class="card-desc">用护林员 <span class="mono">ranger_chen</span> 点击，验证跨非辖区行级隔离拦截</p>
            </div>
            <button class="btn btn-secondary btn-sm btn-probe" data-case="ranger_cross_region">立即实测</button>
          </div>
          <div class="probe-card">
            <div>
              <strong style="font-size:13.5px;">③ 脏数据攻击：提交湿度 150%</strong>
              <p class="card-desc">用数据管理员点击，触发 MySQL <span class="mono">Error 3819 (ck_env_metric_range)</span> 硬拒绝</p>
            </div>
            <button class="btn btn-danger-soft btn-sm btn-probe" data-case="dirty_humidity_150">立即实测</button>
          </div>
        </div>
        <div id="probe-console" class="probe-output">${
          state.probeLog ||
          `# 当前会话身份：${esc(state.profile.username)} (${esc(state.profile.role)})\n# 点击上方任意场景，实时查看后端安全层返回状态码与 MySQL 审计结果…`
        }</div>
      </div>

      <div class="card">
        <div class="card-header">
          <div>
            <h2 class="card-title">5 角色 × 核心表 RBAC 权限矩阵</h2>
            <p class="card-desc">直接读取后端 <span class="mono">app/security.py::RBAC_MATRIX</span> 实时渲染</p>
          </div>
        </div>
        ${renderSimpleTable(
          ["角色", ...objs],
          Object.keys(roleLabels).map((r) => [
            `<strong>${roleLabels[r]}</strong> <span class="mono" style="font-size:11px; color:var(--text-muted);">${r}</span>`,
            ...objs.map((o) => {
              const acts = data.rbac_matrix?.[r]?.[o] || [];
              return acts.length
                ? `<span class="badge ${r === state.profile.role ? "badge-warm" : "badge-pine"} mono">${acts.join("/")}</span>`
                : `<span style="color:var(--text-muted);">—</span>`;
            }),
          ])
        )}
      </div>

      ${
        data.audits
          ? `
        <div class="card">
          <div class="card-header">
            <div>
              <h2 class="card-title">全库安全审计流水（<span class="mono">sys_audit_log</span> 最新 40 条）</h2>
              <p class="card-desc">管理员与监管人员专属只读审计视图</p>
            </div>
          </div>
          ${renderSimpleTable(
            ["ID", "时间", "用户ID", "事件类型", "目标表", "主键值", "详细说明"],
            data.audits.map((a) => [
              `<span class="mono">#${a.audit_id}</span>`,
              `<span class="mono" style="font-size:12px;">${fmtTime(a.created_at)}</span>`,
              `<span class="mono">${esc(a.user_id ?? "SYS")}</span>`,
              statusBadge(a.action_type),
              `<span class="mono">${esc(a.target_table)}</span>`,
              `<span class="mono">${esc(a.target_pk)}</span>`,
              esc(a.detail),
            ])
          )}
        </div>
      `
          : `<div class="locked-box">当前角色（${esc(state.profile.role_name)}）无权查看全库安全审计流水 <span class="mono">sys_audit_log</span>。切换「系统管理员」或「监管人员」即可实时核查。</div>`
      }
    `;

    root.querySelectorAll(".btn-probe").forEach((b) => {
      b.onclick = async () => {
        const box = $("#probe-console");
        const c = b.dataset.case;
        const ts = nowIsoMinute().replace("T", " ");
        try {
          const res = await api("/api/security/probe", { method: "POST", body: { case: c } });
          state.probeLog = `[${ts}] POST /api/security/probe {"case": "${c}"}\n<span class="status-ok">HTTP 200 OK</span> · ${esc(res.summary)}`;
          box.innerHTML = state.probeLog;
          toast(res.summary, false, "200 OK");
        } catch (err) {
          state.probeLog = `[${ts}] POST /api/security/probe {"case": "${c}"}\n<span class="status-deny">HTTP ${err.status || 403} BLOCKED</span> · ${esc(err.message)}\n→ 独立审计事务已落地，拒绝操作绝不续期会话 TTL。`;
          box.innerHTML = state.probeLog;
          toast(err.message, true, `HTTP ${err.status || 403} · 已拦截`);
          if (data.audits) renderSecurity(root);
        }
      };
    });
  }

  function renderSimpleTable(headers, rows) {
    if (!rows.length) return `<div class="empty-box">暂无记录</div>`;
    return `
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr>${headers.map((h) => `<th>${esc(h)}</th>`).join("")}</tr></thead>
          <tbody>
            ${rows.map((r) => `<tr>${r.map((cell) => `<td>${cell}</td>`).join("")}</tr>`).join("")}
          </tbody>
        </table>
      </div>
    `;
  }

  // ---------- Event Wiring ----------
  renderQuickRoleButtons($("#quick-role-buttons"), (user, pass) => {
    $("#login-username").value = user;
    $("#login-password").value = pass;
  });

  $("#login-form").onsubmit = async (e) => {
    e.preventDefault();
    await doLogin($("#login-username").value.trim(), $("#login-password").value);
  };

  $("#nav-list").querySelectorAll(".nav-item").forEach((btn) => {
    btn.onclick = () => switchTab(btn.dataset.tab);
  });

  $("#btn-refresh").onclick = () => switchTab(state.tab);

  $("#btn-logout").onclick = async () => {
    try {
      await api("/session", { method: "DELETE" });
    } catch {}
    clearSession();
    toast("已安全退出登录", false, "DELETE /session");
  };

  $("#btn-switch-role").onclick = () => {
    openModal(
      "一键切换演示角色（真实重新认证）",
      `<p style="margin:0 0 14px; font-size:13px; color:var(--text-secondary);">点击任意角色将调用真实 <span class="mono">POST /session</span> 完成 PBKDF2 密码校验并切换独立会话令牌：</p>
       <div class="quick-roles" id="modal-quick-roles"></div>`,
      (modal, close) => {
        renderQuickRoleButtons($("#modal-quick-roles", modal), async (user, pass) => {
          close();
          await doLogin(user, pass);
        });
      }
    );
  };

  // Auto-restore session if token exists in sessionStorage
  if (state.token) {
    bootstrapWorkspace().catch(() => clearSession());
  }
})();
