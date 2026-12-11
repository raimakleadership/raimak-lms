const todayStr = new Date().toDateString();
const cachedSkips = sessionStorage.getItem("_skippedSessionLeads");
const cachedSkipDate = sessionStorage.getItem("_skippedSessionDate");

// 🚀 If it is a brand new day, nuke the memory so they get a fresh queue!
if (cachedSkipDate !== todayStr) {
  sessionStorage.removeItem("_skippedSessionLeads");
  sessionStorage.setItem("_skippedSessionDate", todayStr);
  window._skippedSessionLeads = [];
} else {
  window._skippedSessionLeads = cachedSkips ? JSON.parse(cachedSkips) : [];
}
const savedSyncDate = localStorage.getItem("RaimakActivityLastSyncDate");
const savedLeadsSyncDate = localStorage.getItem("RaimakLeadsLastSyncDate");

const State = {
  leads: [],
  contractors: [],
  activityLog: [],
  todaySales: [],
  drafts: {},
  agentScores: [],
  currentView: "dashboard",
  filters: { status: "all", search: "", assignedTo: "all" },
  editingLeadId: null,
  loading: false,
  role: "agent",
  currentUser: null,
  salesFeedTimer: null,
  dripLead: null,
  selectedLeads: new Set(),

  // 🚀 THE NEW TIME-BASED TRACKER
  lastSyncDate: savedSyncDate || null,
};

const stateTimezones = {
  AL: "America/Chicago",
  AK: "America/Anchorage",
  AZ: "America/Phoenix",
  AR: "America/Chicago",
  CA: "America/Los_Angeles",
  CO: "America/Denver",
  CT: "America/New_York",
  DE: "America/New_York",
  FL: "America/New_York",
  GA: "America/New_York",
  HI: "America/Honolulu",
  ID: "America/Boise",
  IL: "America/Chicago",
  IN: "America/Indianapolis",
  IA: "America/Chicago",
  KS: "America/Chicago",
  KY: "America/New_York",
  LA: "America/Chicago",
  ME: "America/New_York",
  MD: "America/New_York",
  MA: "America/New_York",
  MI: "America/Detroit",
  MN: "America/Chicago",
  MS: "America/Chicago",
  MO: "America/Chicago",
  MT: "America/Denver",
  NE: "America/Chicago",
  NV: "America/Los_Angeles",
  NH: "America/New_York",
  NJ: "America/New_York",
  NM: "America/Denver",
  NY: "America/New_York",
  NC: "America/New_York",
  ND: "America/Chicago",
  OH: "America/New_York",
  OK: "America/Chicago",
  OR: "America/Los_Angeles",
  PA: "America/New_York",
  RI: "America/New_York",
  SC: "America/New_York",
  SD: "America/Chicago",
  TN: "America/Chicago",
  TX: "America/Chicago",
  UT: "America/Denver",
  VT: "America/New_York",
  VA: "America/New_York",
  WA: "America/Los_Angeles",
  WV: "America/New_York",
  WI: "America/Chicago",
  WY: "America/Denver",
};

// ==========================================
// 📊 PIPELINE INSIGHTS MODULE
// ==========================================
window._activeInsightChart = null;

const PipelineInsights = {
  currentLeads: [],
  currentDataArr: [],
  currentMode: "",
  colorMap: {},
  currentTotal: 0,

  getColorForLabel: function (label) {
    const colors = [
      "#0ea5e9",
      "#10b981",
      "#8b5cf6",
      "#f59e0b",
      "#f43f5e",
      "#14b8a6",
      "#64748b",
      "#f97316",
      "#3b82f6",
      "#84cc16",
      "#d946ef",
      "#06b6d4",
    ];
    if (!this.colorMap[label]) {
      const assignedCount = Object.keys(this.colorMap).length;
      this.colorMap[label] = colors[assignedCount % colors.length];
    }
    return this.colorMap[label];
  },

  aggregate: function (leads, mode) {
    const counts = {};
    if (mode === "assigned") {
      let assigned = 0,
        unassigned = 0;
      leads.forEach((l) => (l.assignedTo ? assigned++ : unassigned++));
      return [
        ["Assigned", assigned],
        ["Unassigned", unassigned],
      ].filter((x) => x[1] > 0);
    }
    leads.forEach((lead) => {
      let key = "Unknown";
      if (mode === "status") key = lead.status || "New";
      if (mode === "state") key = (lead.state || "Unknown").toUpperCase();
      if (mode === "type") key = lead.leadType || "None";
      if (key.trim() !== "") counts[key] = (counts[key] || 0) + 1;
    });
    return Object.entries(counts).sort((a, b) => b[1] - a[1]);
  },

  render: function (canvasId, leads, mode) {
    const canvas = document.getElementById(canvasId);
    if (!canvas) return;

    if (this.currentMode !== mode) {
      this.currentMode = mode;
      this.colorMap = {};
    }

    this.currentDataArr = this.aggregate(leads, mode);
    const labels = this.currentDataArr.map((item) => item[0]);
    const data = this.currentDataArr.map((item) => item[1]);
    const backgroundColors = labels.map((label) =>
      this.getColorForLabel(label),
    );

    const newTotal = data.reduce((a, b) => a + b, 0);

    if (
      window._activeInsightChart &&
      document.body.contains(window._activeInsightChart.canvas)
    ) {
      window._activeInsightChart.data.labels = labels;
      window._activeInsightChart.data.datasets[0].data = data;
      window._activeInsightChart.data.datasets[0].backgroundColor =
        backgroundColors;
      this.currentTotal = newTotal;
      window._activeInsightChart.update();
      return;
    }

    if (window._activeInsightChart) {
      window._activeInsightChart.destroy();
      window._activeInsightChart = null;
    }

    this.currentTotal = newTotal;

    window._activeInsightChart = new Chart(canvas, {
      type: "doughnut",
      data: {
        labels: labels,
        datasets: [
          {
            data: data,
            backgroundColor: backgroundColors,
            borderWidth: 2,
            borderColor: "#ffffff",
            hoverOffset: 6,
          },
        ],
      },
      plugins: [
        {
          id: "centerTotalText",
          beforeDraw: (chart) => {
            const { ctx, chartArea } = chart;
            const meta = chart.getDatasetMeta(0);
            if (!chartArea || !meta) return;

            ctx.restore();

            let centerX, centerY;
            if (meta.data && meta.data.length > 0) {
              centerX = meta.data[0].x;
              centerY = meta.data[0].y;
            } else {
              centerX = (chartArea.left + chartArea.right) / 2;
              centerY = (chartArea.top + chartArea.bottom) / 2;
            }

            ctx.font = "bold 28px var(--font-mono, sans-serif)";
            ctx.textBaseline = "middle";
            ctx.fillStyle = "#0D1B3E";

            const text = PipelineInsights.currentTotal.toLocaleString();
            const textX = Math.round(centerX - ctx.measureText(text).width / 2);
            const textY = centerY - 6;
            ctx.fillText(text, textX, textY);

            ctx.font = "600 11px sans-serif";
            ctx.fillStyle = "#64748B";
            const label = "TOTAL";
            const labelX = Math.round(
              centerX - ctx.measureText(label).width / 2,
            );
            ctx.fillText(label, labelX, centerY + 18);
            ctx.save();
          },
        },
      ],
      options: {
        responsive: true,
        maintainAspectRatio: false,
        cutout: "65%",
        animation: {
          onProgress: () => {
            if (window._activeInsightChart) window._activeInsightChart.draw();
          },
        },
        onClick: (event, elements) => {
          if (!elements.length) return;
          const clickedLabel =
            PipelineInsights.currentDataArr[elements[0].index][0];

          // 🚀 THE FIX: We now tell the chart to look for BOTH the standard IDs and the "opt-" quarantined IDs!
          let targetIds = [];
          if (PipelineInsights.currentMode === "state")
            targetIds = [
              "filter-state",
              "opt-filter-state",
              "bulk-state-select",
            ];
          if (PipelineInsights.currentMode === "type")
            targetIds = ["filter-type", "opt-filter-type", "bulk-type-select"];
          if (PipelineInsights.currentMode === "status")
            targetIds = ["filter-status", "opt-filter-status"];

          for (let id of targetIds) {
            const selectEl = document.getElementById(id);
            if (selectEl) {
              for (let i = 0; i < selectEl.options.length; i++) {
                const opt = selectEl.options[i];
                if (
                  opt.value.toUpperCase() === clickedLabel.toUpperCase() ||
                  opt.text.toUpperCase() === clickedLabel.toUpperCase()
                ) {
                  selectEl.value = opt.value;
                  selectEl.dispatchEvent(
                    new Event("change", { bubbles: true }),
                  );
                  return;
                }
              }
            }
          }
        },
        plugins: {
          legend: {
            position: "right",
            labels: {
              color: "#475569",
              font: { size: 12, family: "var(--font-mono)" },
              padding: 16,
            },
            onClick: null,
          },
        },
      },
    });
  },

  init: function (selectId, canvasId, leads, isMainPage) {
    const selector = document.getElementById(selectId);
    if (!selector) return;
    this.currentLeads = leads;
    let options = `<option value="type">Lead Type Distribution</option><option value="state">Geographic (State)</option>`;
    if (isMainPage)
      options =
        `<option value="status">Pipeline Status</option><option value="assigned">Assigned vs Unassigned</option>` +
        options;
    if (!selector.innerHTML.trim()) selector.innerHTML = options;
    this.render(canvasId, this.currentLeads, selector.value);
    selector.addEventListener("change", (e) =>
      this.render(canvasId, this.currentLeads, e.target.value),
    );
  },

  updateLive: function (selectId, canvasId, leads) {
    const selector = document.getElementById(selectId);
    this.currentLeads = leads;
    if (selector && window._activeInsightChart)
      this.render(canvasId, this.currentLeads, selector.value);
  },
};

const AgentDirectory = {
  /**
   * Translates a full name into an official email using the SharePoint roster.
   */
  getEmail: function (fullName) {
    if (!fullName) return "";

    const searchName = fullName.toLowerCase().trim();

    // 1. Check the local SharePoint roster first
    if (State.contractors && State.contractors.length > 0) {
      const found = State.contractors.find(
        (c) => (c.name || c.Title || "").toLowerCase().trim() === searchName,
      );
      if (found && found.email) return found.email;
    }

    // 2. LEGACY FALLBACK: If not found, use the old assumption (e.g. "Jennifer Smith" -> "j.smith@raimak.com")
    const parts = searchName.split(" ");
    if (parts.length > 1) {
      return `${parts[0].charAt(0)}.${parts[parts.length - 1]}@raimak.com`;
    }
    return `${searchName}@raimak.com`;
  },

  /**
   * Translates an email into a properly capitalized display name.
   */
  getName: function (email) {
    if (!email) return "Unknown Agent";

    const searchEmail = email.toLowerCase().trim();

    // 1. Check the local SharePoint roster first
    if (State.contractors && State.contractors.length > 0) {
      const found = State.contractors.find(
        (c) => (c.email || "").toLowerCase().trim() === searchEmail,
      );
      if (found && (found.name || found.Title))
        return found.name || found.Title;
    }

    // 2. LEGACY FALLBACK: If not found, attempt to capitalize the email prefix (e.g. "j.smith" -> "J Smith")
    const prefix = searchEmail.split("@")[0];
    const nameParts = prefix.split(".");
    return nameParts
      .map((part) => part.charAt(0).toUpperCase() + part.slice(1))
      .join(" ");
  },
};

function isAdmin() {
  return State.role === "admin";
}

function isScrubber() {
  return Config.roles.scrubbers.some(
    (e) => e.toLowerCase() === State.currentUser.email.toLowerCase(),
  );
}

function detectRole(user) {
  if (!user) return "agent";
  const email = (user.email || "").toLowerCase();
  const admins = (Config.roles.admins || []).map(function (a) {
    return a.toLowerCase();
  });
  return admins.includes(email) ? "admin" : "agent";
}

// ── Boot ──────────────────────────────────────────────────────
window.addEventListener("DOMContentLoaded", async function () {
  const loginBtn = document.getElementById("ms-login-btn");
  if (loginBtn) {
    loginBtn.addEventListener("click", function () {
      Auth.signIn();
    });
  }

  try {
    const redirectResult = await Auth.init();

    if (!Auth.isSignedIn()) {
      showLoginScreen();
      return;
    }

    if (redirectResult) {
      window.history.replaceState({}, document.title, window.location.pathname);
    }

    await LocalDB.init();
    State.currentUser = Auth.getUser();
    State.role = detectRole(State.currentUser);

    // ==========================================
    // ♻️ 6-DAY FORCED ADMIN RESYNC
    // ==========================================
    if (isAdmin()) {
      const lastHardSync = localStorage.getItem("RaimakAdminLastHardSync");
      const now = Date.now();
      const sixDaysMs = 6 * 24 * 60 * 60 * 1000;

      // If there is no record, OR it's been more than 6 days...
      if (!lastHardSync || now - parseInt(lastHardSync, 10) > sixDaysMs) {
        console.warn("♻️ Admin 6-Day cycle reached. Forcing full cache wipe.");

        await LocalDB.clearTable("leads");
        await LocalDB.clearTable("activity_logs");

        localStorage.removeItem("RaimakLeadsLastSyncDate");
        localStorage.removeItem("RaimakActivityLastSyncDate");
        localStorage.setItem("RaimakAdminLastHardSync", now.toString());
      }
    }
    // ==========================================

    showAppShell();
    Points.initHUDAutoHider();
    LightTickets.init();

    // 🛑 THE SUSPENSION GATEKEEPER
    const userEmail = State.currentUser ? State.currentUser.email : null;

    if (userEmail) {
      const suspensionExpiration = await Graph.checkSuspensionStatus(userEmail);

      if (suspensionExpiration) {
        const mainContent = document.getElementById("main-content");
        const template = document.getElementById("tmpl-suspended");
        const sidebar = document.getElementById("sidebar");

        if (sidebar) sidebar.style.display = "none";

        if (mainContent && template) {
          mainContent.style.marginLeft = "0";
          mainContent.style.width = "100%";
          mainContent.innerHTML = "";
          mainContent.appendChild(template.content.cloneNode(true));
          startSuspensionCountdown(suspensionExpiration);
        }
        return;
      }
    }

    await loadAllData();

    if (localStorage.getItem("raimak_perf_mode") === "true") {
      document.body.classList.add("perf-mode");
    }

    Points.updateHUD();
    renderDashboard();
    Ticker.update();
  } catch (err) {
    console.error("Boot error:", err);
    showLoginScreen();
  }
});

async function loadAllData() {
  setLoading(true);
  UI.showToast("Syncing floor data...", "info");

  // 🚀 THE REFRESH RESURRECT: Bring back their skipped callbacks on a fresh sync!
  window._skippedSessionLeads = [];
  sessionStorage.removeItem("_skippedSessionLeads");

  try {
    // 1. Resolve IDs once
    await Graph.resolveSiteIds();

    // 🚀 STEP 1: Concurrent Data Race for Lightweight/Essential Data
    const [rawLeads, contractors, pointsData] = await Promise.all([
      Graph.getLeads(savedLeadsSyncDate, State.leads).then((data) => {
        UI.showToast("✅ Leads synced!", "success");
        return data;
      }),
      Graph.getContractors().then((data) => {
        UI.showToast("✅ Contractors synced!", "success");
        return data;
      }),
      Points.fetchBalances().then((data) => {
        UI.showToast("✅ Points balances synced!", "success");
        return data;
      }),
    ]);

    // 🚀 A-Z ROSTER SAFEGUARD
    State.contractors = (contractors || []).sort((a, b) =>
      (a.name || "").localeCompare(b.name || ""),
    );

    State.leads = Graph.applyBusinessRules(rawLeads, State.contractors);

    // 🚀 STEP 2: The Smart Activity Fetch
    // (graph.js now perfectly handles the 30-day iOS Server Choke internally!)
    if (isAdmin()) {
      UI.showToast("Syncing historical admin logs...", "info");
      const logData = await Graph.getActivityLog(
        State.lastSyncDate,
        State.activityLog,
      );
      State.activityLog = logData.updatedLogs;
      State.lastSyncDate = logData.newSyncDate;
      UI.showToast("✅ Admin logs synced!", "success");
    } else {
      UI.showToast("Syncing today's activity...", "info");
      const logData = await Graph.getActivityLog(
        State.lastSyncDate,
        State.activityLog,
      );
      State.activityLog = logData.updatedLogs;
      State.lastSyncDate = logData.newSyncDate;
      UI.showToast("✅ Activity synced!", "success");
    }

    // 🚀 STEP 3: Extract today's logs for BOTH Admins and Agents
    const todayStr = new Date().toDateString();
    const todayLogs = (State.activityLog || []).filter(
      (log) =>
        log.timestamp && new Date(log.timestamp).toDateString() === todayStr,
    );

    // 🚀 STEP 4: Instant, synchronous math
    State.todaySales = Graph.getTodaySales(todayLogs);
  } catch (err) {
    UI.showToast("Failed to load data: " + err.message, "error");
    console.error("Data Load Error:", err);
  } finally {
    setLoading(false);
  }
}

// ============================================================
//  LOGIN
// ============================================================
function showLoginScreen() {
  // 1. Hide the main app wrapper
  document.getElementById("app-shell").style.display = "none";

  // 2. Show the login view
  document.getElementById("login-view").style.display = "flex";

  // 3. Safely inject the version number
  if (typeof Config !== "undefined" && Config.rules) {
    document.getElementById("app-version-text").textContent =
      Config.rules.appVersion;
  }
}

// ============================================================
//  APP SHELL
// ============================================================
function showAppShell() {
  const user = State.currentUser;

  // 1. Hide Login, Show App Shell
  document.getElementById("login-view").style.display = "none";
  document.getElementById("app-shell").style.display = "flex";

  // 2. Populate User Data dynamically into the HTML we just made
  if (user) {
    document.getElementById("ui-user-name").textContent = user.name || "User";
    document.getElementById("ui-user-email").textContent = user.email || "";
    document.getElementById("ui-user-initial").textContent = (user.name ||
      "U")[0].toUpperCase();
  }

  // 3. The "Cardboard" Security Guard (Frontend Role Check)
  // Hide all elements with the 'admin-only' class if they aren't an admin.
  if (!isAdmin()) {
    document.querySelectorAll(".admin-only").forEach((el) => {
      el.style.display = "none";
    });
  } else {
    document.querySelectorAll(".admin-only").forEach((el) => {
      el.style.display = "flex"; // Or 'block', depending on your CSS
    });
  }

  // Hide all elements with the 'scrubber-only' class if they aren't a scrubber.
  if (!isScrubber()) {
    document.querySelectorAll(".scrubber-only").forEach((el) => {
      el.style.display = "none";
    });
  } else {
    document.querySelectorAll(".scrubber-only").forEach((el) => {
      el.style.display = "flex";
    });
  }
}

// ============================================================
//  NAVIGATION
// ============================================================
function navigate(view) {
  // ==========================================
  // 🧹 THE GLOBAL GARBAGE COLLECTOR
  // ==========================================
  // 1. Kill any active UI timers
  if (window._clockTimer) clearInterval(window._clockTimer);
  if (window._vaultInterval) clearInterval(window._vaultInterval);

  // 2. Assassinate Ghost Charts! (Prevents severe memory leaks)
  if (window._activeInsightChart) {
    window._activeInsightChart.destroy();
    window._activeInsightChart = null;
  }

  if (window._chartInstances) {
    Object.values(window._chartInstances).forEach((chart) => {
      if (chart && typeof chart.destroy === "function") {
        chart.destroy();
      }
    });
    window._chartInstances = {};
  }
  // ==========================================

  const adminOnly = [
    "leads",
    "drip",
    "assign",
    "report",
    "contractors",
    "activity",
  ];

  if (!isAdmin() && adminOnly.includes(view)) {
    view = "myleads";
  }

  State.currentView = view;
  document.querySelectorAll(".nav-item").forEach(function (el) {
    el.classList.remove("active");
  });

  const navEl = document.querySelector("[data-view='" + view + "']");
  if (navEl) navEl.classList.add("active");

  switch (view) {
    case "dashboard":
      renderDashboard();
      break;
    case "leads":
      renderLeads();
      break;
    case "myleads":
      renderMyLeads();
      break;
    case "callbacks":
      renderCallBacks();
      break;
    case "scrubhub":
      renderScrubHub();
      break;
    case "stats":
      renderStats();
      break;
    case "drip":
      renderDripFeed();
      break;
    case "assign":
      renderAssignLeads();
      break;
    case "contractors":
      renderContractors();
      break;
    case "activity":
      renderActivity();
      break;
    case "report":
      renderDailyReport();
      break;
    case "shop":
      renderShop();
      break;
    case "comingsoon":
      renderComingSoon();
      break;
  }
}

// ============================================================
//  DASHBOARD
// ============================================================
function renderDashboard() {
  const leads = State.leads;
  const todaySales = State.todaySales;
  const total = leads.length;

  const active = leads.filter(
    (l) => !Config.terminalStatuses.includes(l.status),
  ).length;
  const sold = leads.filter((l) => l.status === "Sold").length;
  const needRecycle = leads.filter(
    (l) => l.flags && l.flags.includes("needs_recycle"),
  ).length;
  const coolOff = leads.filter(
    (l) => l.flags && l.flags.includes("cool_off"),
  ).length;

  const statusCounts = {};
  Config.leadStatuses.forEach((s) => {
    statusCounts[s] = leads.filter((l) => l.status === s).length;
  });

  // 🚀 UPGRADE 1: Translate the sales leaderboard names
  const agentSales = {};
  todaySales.forEach((l) => {
    if (l.assignedTo) {
      const displayName = AgentDirectory.getName(l.assignedTo);
      agentSales[displayName] = (agentSales[displayName] || 0) + 1;
    }
  });

  const top5 = Object.entries(agentSales)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 5);

  // ==========================================
  //  THE NEW RENDER LOGIC
  // ==========================================
  const mainContent = document.getElementById("main-content");
  mainContent.innerHTML = "";

  // 1. Clone the HTML blueprint
  const template = document.getElementById("tmpl-dashboard");
  const clone = template.content.cloneNode(true);

  // 2. Handle Admin Security
  if (!isAdmin()) {
    clone.querySelectorAll(".admin-only").forEach((el) => el.remove());
  }

  // 3. Populate Header & KPIs
  clone.getElementById("dash-subtitle").textContent =
    `${isAdmin() ? "// ADMIN VIEW" : "// AGENT VIEW"} · v${Config.rules.appVersion}`;
  clone.getElementById("kpi-total").textContent = total;
  clone.getElementById("kpi-active-sub").textContent =
    `${active} active in pipeline`;
  clone.getElementById("kpi-sold-today").textContent = todaySales.length;
  clone.getElementById("kpi-close-rate").textContent =
    `${total ? Math.round((sold / total) * 100) : 0}% all-time close rate`;
  clone.getElementById("kpi-cooloff").textContent = coolOff;
  clone.getElementById("kpi-cooloff-sub").textContent =
    `${Config.rules.coolOffDays}-day rule active`;

  const coolOffCard = clone.getElementById("kpi-cooloff-card");
  coolOffCard.className = `kpi-card ${coolOff > 0 ? "kpi-info" : "kpi-neutral"}`;

  if (isAdmin()) {
    const recycleCard = clone.getElementById("kpi-recycle-card");
    clone.getElementById("kpi-recycle-count").textContent = needRecycle;
    clone.getElementById("kpi-recycle-sub").textContent =
      needRecycle > 0 ? "↓ See recycle queue below" : "All leads current";
    recycleCard.className = `kpi-card admin-only ${needRecycle > 0 ? "kpi-warn" : "kpi-neutral"}`;
    if (needRecycle > 0) {
      recycleCard.style.cursor = "pointer";
      recycleCard.onclick = () =>
        document
          .getElementById("dash-recycle-section")
          .scrollIntoView({ behavior: "smooth" });
    }
  }

  // 4. Inject Dynamic Lists
  if (isAdmin()) {
    clone.getElementById("dash-pipeline-status").innerHTML = Config.leadStatuses
      .map((s) => {
        const cls =
          "status-" +
          s
            .toLowerCase()
            .replace(/\s+/g, "-")
            .replace(/[^a-z0-9-]/g, "");
        return `<div class="status-row">
                <span class="status-badge ${cls}">${s}</span>
                <div class="status-bar-wrap"><div class="status-bar" style="width:${total ? (statusCounts[s] / total) * 100 : 0}%"></div></div>
                <span class="status-count">${statusCounts[s]}</span>
              </div>`;
      })
      .join("");
  }

  clone.getElementById("dash-top5").innerHTML = top5.length
    ? top5
        .map(
          (e, i) => `
      <div class="top5-row">
        <span class="top5-rank rank-${i + 1}">${i + 1}</span>
        <span class="top5-name">${escHtml(e[0])}</span>
        <span class="top5-count">${e[1]} sale${e[1] !== 1 ? "s" : ""}</span>
      </div>`,
        )
        .join("")
    : `<p class="empty-state">No sales yet today.</p>`;

  const todayStr = new Date().toLocaleDateString();
  const agentUniqueLeads = {};

  // ✂️ DELETED: The hardcoded aliasMap is officially dead!

  (State.activityLog || []).forEach((log) => {
    let isToday = false;
    if (log.timestamp) {
      isToday = new Date(log.timestamp).toLocaleDateString() === todayStr;
    }

    const actionStr = log.action || log.ActionType || "";
    const isContact =
      actionStr.startsWith("Status:") ||
      actionStr === "1st Contact" ||
      actionStr === "2nd Contact" ||
      actionStr === "3rd Contact";

    if (isToday && isContact) {
      // 🚀 UPGRADE 2: Cleanly convert the raw agent string into the official display name
      const rawAgent = log.agent || log.AgentEmail || "Unknown";
      const displayName = AgentDirectory.getName(rawAgent);

      const leadId = log.leadId || log.LeadID;

      if (!agentUniqueLeads[displayName])
        agentUniqueLeads[displayName] = new Set();
      if (leadId) agentUniqueLeads[displayName].add(leadId);
    }
  });

  const top5Contacts = Object.entries(agentUniqueLeads)
    .map(([name, leadSet]) => [name, leadSet.size])
    .sort((a, b) => b[1] - a[1])
    .slice(0, 5);

  const dashContactsEl = clone.getElementById("dash-top5-contacts");
  if (dashContactsEl) {
    dashContactsEl.innerHTML = top5Contacts.length
      ? top5Contacts
          .map(
            (e, i) => `
        <div class="top5-row">
          <span class="top5-rank rank-${i + 1}">${i + 1}</span>
          <span class="top5-name">${escHtml(e[0])}</span>
          <span class="top5-count" style="color: var(--blue, #3b82f6);">${e[1]} contact${e[1] !== 1 ? "s" : ""}</span>
        </div>`,
          )
          .join("")
      : `<p class="empty-state">No contacts logged yet today.</p>`;
  }

  // 5. Inject the Recycle Queue Table
  if (isAdmin() && needRecycle > 0) {
    clone.getElementById("dash-recycle-title").textContent =
      `⚠️ Recycle Queue — ${needRecycle} lead${needRecycle !== 1 ? "s" : ""} ready`;

    const recycleQueue = leads.filter(
      (l) => l.flags && l.flags.includes("needs_recycle"),
    );

    clone.getElementById("dash-recycle-table").innerHTML = `
      <table class="data-table">
        <thead>
          <tr>
            <th>Name</th><th>Address</th><th>Previously Assigned To</th><th>Last Contacted</th><th>Action</th>
          </tr>
        </thead>
        <tbody>
          ${recycleQueue
            .map(
              (l) => `
            <tr>
              <td><span class="lead-name">${escHtml(l.name)}</span></td>
              <td class="td-mono" style="font-size:11px">${escHtml(l.address || "—")}${l.city ? ", " + escHtml(l.city) : ""}</td>
              <td>
                <div style="display:flex;flex-direction:column;gap:2px">
                  ${l.assignedTo ? `<span style="font-size:13px;font-weight:600;color:#1A2640">${escHtml(AgentDirectory.getName(l.assignedTo))}</span>` : "—"}
                  ${l.previousAgents ? `<span style="font-family:var(--font-mono);font-size:10px;color:#8EA5C8">Previously: ${escHtml(l.previousAgents)}</span>` : ""}
                </div>
              </td>
              <td class="td-mono">${formatDate(l.lastContacted) || "—"}</td>
              <td>
                <button class="btn-primary" style="padding:6px 14px;font-size:12px" onclick="recycleLeadAction('${l.id}','${escHtml(l.assignedTo || "")}','${escHtml(l.name)}')">
                  Recycle
                </button>
              </td>
            </tr>
          `,
            )
            .join("")}
        </tbody>
      </table>
    `;
  } else if (isAdmin()) {
    clone.getElementById("dash-recycle-section").style.display = "none";
  }

  // 6. Mount it to the screen!
  mainContent.appendChild(clone);

  updateBadges();
  startSalesFeedPolling();
}

async function recycleLeadAction(leadId, currentAgent, leadName) {
  if (
    !confirm(
      'Recycle "' +
        leadName +
        '"?\n\nThis will:\n• Reset status to New\n• Unassign from ' +
        (currentAgent || "current agent") +
        "\n• Record previous assignment history\n\nThe lead can then be reassigned to a different agent.",
    )
  )
    return;
  setLoading(true);
  try {
    await Graph.recycleLead(leadId, currentAgent);
    await Graph.logActivity({
      LeadID: leadId,
      Title: leadName,
      ActionType: "Recycled",
      AgentEmail: (State.currentUser && State.currentUser.email) || "",
      Notes:
        "Recycled by admin — previous agent: " + (currentAgent || "unknown"),
    });
    UI.showToast(leadName + " recycled and ready to reassign!", "success");
    await loadAllData();
    renderDashboard();
  } catch (err) {
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

async function recycleAllLeads() {
  // 🚀 DOUBLE-TAP: Delta Sync before calculating what needs recycling
  UI.showToast("Verifying recycle queue...", "info");
  setLoading(true);
  try {
    const leadsSyncDate = localStorage.getItem("RaimakLeadsLastSyncDate");
    State.leads = await Graph.getLeads(leadsSyncDate, State.leads);
  } catch (err) {
    console.error("Pre-recycle sync failed:", err);
    UI.showToast(
      "Cannot recycle: Live sync failed. Check your connection.",
      "error",
    );
    setLoading(false);
    return; // 🛑 HARD STOP: Do not proceed if we don't have fresh data
  }
  setLoading(false);

  const recycleLeads = State.leads.filter((l) => {
    return l.flags && l.flags.includes("needs_recycle");
  });

  if (!recycleLeads.length) {
    UI.showToast("No leads to recycle.", "info");
    return;
  }

  const leadWord = recycleLeads.length !== 1 ? "leads" : "lead";

  if (
    !confirm(
      `Recycle ALL ${recycleLeads.length} ${leadWord} in the queue?\n\nThis will:\nReset all their statuses to New\nUnassign them from their current agents\nRecord previous assignment history\n\nThis cannot be undone.`,
    )
  ) {
    return;
  }

  setLoading(true);
  try {
    // 🚀 THE UPGRADE: Process in concurrent chunks of 10 to prevent SharePoint rate limits
    const batchSize = 10;

    for (let i = 0; i < recycleLeads.length; i += batchSize) {
      // Slice out the next 10 leads
      const chunk = recycleLeads.slice(i, i + batchSize);

      // Process all 10 leads in this chunk at the exact same time
      await Promise.all(
        chunk.map(async (lead) => {
          await Graph.recycleLead(lead.id, lead.assignedTo || "");

          // 🚀 THE NEW CLEAR: Explicitly wipe LastAssigned so it enters the unassigned pool fresh
          await Graph.updateLead(lead.id, { LastAssigned: null });

          await Graph.logActivity({
            LeadID: lead.id,
            Title: lead.name,
            ActionType: "Recycled",
            AgentEmail: (State.currentUser && State.currentUser.email) || "",
            Notes: `Bulk recycled by admin — previous agent: ${lead.assignedTo || "unknown"}`,
          });
        }),
      );
    }

    UI.showToast(
      `Recycled ${recycleLeads.length} ${leadWord} successfully!`,
      "success",
    );

    await loadAllData();
    if (typeof renderDashboard === "function") renderDashboard();
  } catch (err) {
    console.error("Bulk Recycle Error:", err);
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

function startSalesFeedPolling() {
  if (State.salesFeedTimer) clearTimeout(State.salesFeedTimer);

  let knownSaleIds = new Set(
    (State.todaySales || []).map(function (l) {
      return l.id;
    }),
  );

  async function pollSalesData() {
    if (document.visibilityState === "hidden") {
      State.salesFeedTimer = setTimeout(
        pollSalesData,
        Config.salesFeedInterval || 60000,
      );
      return;
    }
    console.log("Polling sales data...");
    try {
      // 🚀 THE IPHONE 7 FIX: The RAM "Amnesia" Backup
      // If Safari rejects the physical storage save, we hold the sync date in memory.
      const leadsSyncDate = localStorage.getItem("RaimakLeadsLastSyncDate");
      const userEmail = State.currentUser ? State.currentUser.email : null;

      const [updatedLeads, logData, suspensionExpiration] = await Promise.all([
        Graph.getLeads(leadsSyncDate, State.leads),
        Graph.getActivityLog(State.lastSyncDate, State.activityLog),
        userEmail
          ? Graph.checkSuspensionStatus(userEmail).catch((err) => {
              console.warn("Suspension check skipped/failed this poll:", err);
              return null;
            })
          : Promise.resolve(null),
      ]);

      if (suspensionExpiration) {
        console.warn("Agent suspended mid-session! Locking app.");
        State.isSuspended = true;
        State.suspensionUntil = suspensionExpiration;

        const mainContent = document.getElementById("main-content");
        const template = document.getElementById("tmpl-suspended");
        const sidebar = document.getElementById("sidebar");

        if (sidebar) sidebar.style.display = "none";

        if (mainContent && template) {
          mainContent.style.marginLeft = "0";
          mainContent.style.width = "100%";
          mainContent.innerHTML = "";
          mainContent.appendChild(template.content.cloneNode(true));

          if (typeof startSuspensionCountdown === "function") {
            startSuspensionCountdown(suspensionExpiration);
          }
        }
        return;
      }

      State.leads = updatedLeads;
      State.activityLog = logData.updatedLogs;
      State.lastSyncDate = logData.newSyncDate;

      const newSales = Graph.getTodaySales(State.activityLog);
      State.todaySales = newSales;

      const newOnes = newSales.filter((l) => !knownSaleIds.has(l.id));
      if (newOnes.length > 0) {
        if (typeof Ticker !== "undefined" && Ticker.update) Ticker.update();
        if (typeof UI !== "undefined" && UI.showConfetti) UI.showConfetti();
        newOnes.forEach((l) => knownSaleIds.add(l.id));
      }

      if (State.currentView === "dashboard") {
        updateDashboardUI(newSales);
      }
    } catch (e) {
      console.error("Sync polling error:", e);
    }

    State.salesFeedTimer = setTimeout(pollSalesData, Config.salesFeedInterval);
  }

  function updateDashboardUI(newSales) {
    const feed = document.getElementById("dash-sales-feed");
    const time = document.getElementById("sales-feed-time");
    if (!feed) return;

    if (time) {
      time.textContent = "Updated " + formatTime(new Date().toISOString());
    }

    if (!newSales || !newSales.length) {
      feed.innerHTML = `<p class="empty-state" style="padding:24px; text-align:center;">No sales yet today.</p>`;
      return;
    }

    feed.innerHTML = [...newSales]
      .sort((a, b) => new Date(b.saleTime) - new Date(a.saleTime))
      .slice(0, 6)
      .map(function (l) {
        const displayAgent = l.soldBy || "Unassigned";
        const displayName = l.name || "Unknown Lead";

        return `
          <div class="sale-entry">
            <div class="sale-icon">🎉</div>
            <div class="sale-info">
              <span class="sale-name">${escHtml(displayName)}</span>
              <span class="sale-agent">${escHtml(displayAgent)}</span>
            </div>
            <span class="sale-time">${formatTime(l.saleTime)}</span>
          </div>`;
      })
      .join("");
  }

  State.salesFeedTimer = setTimeout(
    pollSalesData,
    Config.salesFeedInterval || 60000,
  );
}

// ============================================================
//  ADMIN — DRIP FEED
// ============================================================
function renderDripFeed() {
  // 1. Security & Data Prep (Kept exactly the same)
  if (!isAdmin()) {
    navigate("myleads");
    return;
  }

  const unassigned = State.leads.filter(
    (l) => !l.assignedTo && !Config.terminalStatuses.includes(l.status),
  );

  if (!State.dripLead && unassigned.length) {
    State.dripLead = unassigned[0];
  }

  const lead = State.dripLead;
  const remaining = unassigned.length;

  // 2. Setup Template
  const mainContent = document.getElementById("main-content");
  mainContent.innerHTML = "";

  const template = document.getElementById("tmpl-drip-feed");
  const clone = template.content.cloneNode(true);

  clone.getElementById("drip-subtitle").textContent =
    `// ASSIGN ONE LEAD AT A TIME · ${remaining} unassigned`;
  if (!lead) {
    clone.getElementById("drip-empty-state").style.display = "block";
    clone.getElementById("drip-header-skip").style.display = "none";
  } else {
    clone.getElementById("drip-active-state").style.display = "block";

    const typeBadge = clone.getElementById("drip-lead-type");
    if (lead.leadType) {
      typeBadge.textContent = lead.leadType;
      typeBadge.className = `lead-type-badge lead-type-${lead.leadType.toLowerCase()}`;
    } else {
      typeBadge.style.display = "none";
    }

    const statusBadge = clone.getElementById("drip-lead-status");
    statusBadge.textContent = lead.status;
    statusBadge.className = `status-badge status-${lead.status
      .toLowerCase()
      .replace(/\s+/g, "-")
      .replace(/[^a-z0-9-]/g, "")}`;

    // Build Text Fields
    clone.getElementById("drip-lead-name").textContent = lead.name;

    const notesEl = clone.getElementById("drip-notes");
    if (lead.notes) notesEl.textContent = lead.notes;
    else notesEl.style.display = "none";

    // Build Meta Icons (Phone, Email, etc.)
    let metaHtml = "";
    if (lead.phone)
      metaHtml += `<span class="feed-meta"><svg width="13" height="13" fill="none" viewBox="0 0 24 24"><path d="M22 16.92v3a2 2 0 0 1-2.18 2 19.79 19.79 0 0 1-8.63-3.07A19.5 19.5 0 0 1 4.69 12 19.79 19.79 0 0 1 1.61 3.38 2 2 0 0 1 3.6 1.22h3a2 2 0 0 1 2 1.72c.127.96.361 1.903.7 2.81a2 2 0 0 1-.45 2.11L7.91 8.96a16 16 0 0 0 6 6l.92-.92a2 2 0 0 1 2.11-.45c.907.339 1.85.573 2.81.7A2 2 0 0 1 21.73 16.92z" stroke="currentColor" stroke-width="2"/></svg>${escHtml(lead.phone)}</span>`;
    if (lead.email)
      metaHtml += `<span class="feed-meta"><svg width="13" height="13" fill="none" viewBox="0 0 24 24"><path d="M4 4h16c1.1 0 2 .9 2 2v12c0 1.1-.9 2-2 2H4c-1.1 0-2-.9-2-2V6c0-1.1.9-2 2-2z" stroke="currentColor" stroke-width="2"/><polyline points="22,6 12,13 2,6" stroke="currentColor" stroke-width="2"/></svg>${escHtml(lead.email)}</span>`;
    if (lead.currentMRC)
      metaHtml += `<span class="feed-meta">MRC: $${escHtml(lead.currentMRC)}/mo</span>`;
    if (lead.currentProducts)
      metaHtml += `<span class="feed-meta">Has: ${escHtml(lead.currentProducts)}</span>`;
    clone.getElementById("drip-meta-container").innerHTML = metaHtml;

    // Build Agent Dropdown
    const selectEl = clone.getElementById("drip-agent-select");
    let optionsHtml = `<option value="">Select an agent...</option>`;
    State.contractors.forEach((c) => {
      const count = State.leads.filter(
        (l) =>
          l.assignedTo === c.name &&
          !Config.terminalStatuses.includes(l.status),
      ).length;
      const full = count >= Config.rules.maxLeadsPerAgent;
      optionsHtml += `<option value="${escHtml(c.name)}" ${full ? "disabled" : ""}>${escHtml(c.name)} — ${count}/${Config.rules.maxLeadsPerAgent}${full ? " (FULL)" : ""}</option>`;
    });
    selectEl.innerHTML = optionsHtml;

    // Wire up the dynamic ID to the assign button
    clone.getElementById("drip-assign-btn").onclick = () =>
      confirmDripAssign(lead.id);

    // Build Remaining Table
    clone.getElementById("drip-remaining-title").textContent =
      `Remaining Unassigned (${remaining})`;
    clone
      .getElementById("drip-remaining-table")
      .replaceChildren(renderLeadsTable(unassigned.slice(0, 10), true));
  }

  // 4. Mount
  mainContent.appendChild(clone);
}

async function confirmDripAssign(leadId) {
  const select = document.getElementById("drip-agent-select");
  const agent = select && select.value;
  if (!agent) {
    UI.showToast("Please select an agent first.", "error");
    return;
  }
  if (!Graph.canAgentTakeLead(agent, State.leads)) {
    UI.showToast(
      agent + " is at the " + Config.rules.maxLeadsPerAgent + "-lead limit.",
      "error",
    );
    return;
  }
  const lead = State.leads.find(function (l) {
    return l.id === leadId;
  });
  setLoading(true);
  try {
    await Graph.assignAgent(leadId, agent);
    await Graph.logActivity({
      LeadID: leadId,
      Title: lead ? lead.name : "",
      ActionType: "Drip Assigned",
      AgentEmail: agent,
      Notes:
        "Drip-assigned by " +
        ((State.currentUser && State.currentUser.name) || "Admin"),
    });
    UI.showToast(lead.name + " assigned to " + agent, "success");
    await loadAllData();
    const remaining = State.leads.filter(function (l) {
      return !l.assignedTo && !Config.terminalStatuses.includes(l.status);
    });
    State.dripLead = remaining.length ? remaining[0] : null;
    renderDripFeed();
  } catch (err) {
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

function skipDripLead() {
  const unassigned = State.leads.filter(function (l) {
    return !l.assignedTo && !Config.terminalStatuses.includes(l.status);
  });
  const currentIdx = unassigned.findIndex(function (l) {
    return State.dripLead && l.id === State.dripLead.id;
  });
  const nextIdx = (currentIdx + 1) % unassigned.length;
  State.dripLead = unassigned[nextIdx] || null;
  renderDripFeed();
}

// ============================================================
//  AGENT — MY LEADS
// ============================================================
function getStatusColor(status) {
  const colors = Config.statusColors || {};
  if ((colors.red || []).includes(status)) return "#FF4444";
  if ((colors.yellow || []).includes(status)) return "#FFD700";
  if ((colors.green || []).includes(status)) return "#00FF88";
  if ((colors.blue || []).includes(status)) return "#4D79FF";
  if ((colors.cyan || []).includes(status)) return "#00E5FF";
  if ((colors.white || []).includes(status)) return "#FFFFFF";
  return "#7A98C8";
}

function getStatusDot(status) {
  const color = getStatusColor(status);
  return `<span style="display:inline-block;width:10px;height:10px;border-radius:50%;background:${color};box-shadow:0 0 6px ${color};flex-shrink:0;margin-right:6px"></span>`;
}

let _leadSaved = false;
let _currentFeedIndex = 0;

function renderMyLeads() {
  if (typeof _leadSaved === "undefined") window._leadSaved = false;

  // ==========================================
  // 🛑 THE SHRINKING ARRAY FIX
  // ==========================================
  if (!window._forceShowLead) {
    window._currentFeedIndex = 0;
  }

  // 🕒 KEEPING THE CLOCK LOGIC AT THE TOP
  const updateClock = () => {
    const clockEl = document.getElementById("myleads-clock");
    if (!clockEl) return;

    const activeLead = (window._myLeads || [])[_currentFeedIndex];
    const leadState =
      activeLead && activeLead.state
        ? activeLead.state.toUpperCase().trim()
        : null;

    let tz = Intl.DateTimeFormat().resolvedOptions().timeZone;
    if (leadState && stateTimezones[leadState]) {
      tz = stateTimezones[leadState];
    }
    try {
      clockEl.textContent = new Date().toLocaleTimeString([], {
        hour: "2-digit",
        minute: "2-digit",
        second: "2-digit",
        timeZone: tz,
        timeZoneName: "short",
      });
    } catch (e) {
      clockEl.textContent = new Date().toLocaleTimeString([], {
        hour: "2-digit",
        minute: "2-digit",
        second: "2-digit",
      });
    }
  };

  const user = State.currentUser;
  const userName = ((user && user.name) || "").toLowerCase().trim();
  const userEmail = ((user && user.email) || "").toLowerCase().trim();

  const contractor = State.contractors.find((c) => {
    return (
      (c.email || "").toLowerCase().trim() === userEmail ||
      (c.name || "").toLowerCase().trim() === userName
    );
  });
  const agentName = contractor
    ? contractor.name.toLowerCase().trim()
    : userName;

  // ==========================================
  //  THE STRICT BOUNCER
  // ==========================================
  let myLeads;
  let hiddenByTimezone = 0; // 🕵️ NEW: Our tracker for sleeping leads!

  const filterNow = new Date();
  const filterTodayMidnight = new Date(filterNow);
  filterTodayMidnight.setHours(0, 0, 0, 0);

  const tzHourCache = {};

  if (window._forceShowLead && window._myLeads && window._myLeads.length > 0) {
    myLeads = window._myLeads;
  } else {
    myLeads = State.leads.filter((l) => {
      // 1. Agent Match
      const assigned = (l.assignedTo || "")
        .toLowerCase()
        .replace(/\s+/g, " ")
        .trim();
      const matchesAgent =
        assigned &&
        (assigned === agentName.replace(/\s+/g, " ") ||
          assigned === userName.replace(/\s+/g, " ") ||
          assigned === userEmail.replace(/\s+/g, " "));

      if (!matchesAgent) return false;

      // 2. Terminal Status
      if (Config.terminalStatuses.includes(l.status)) return false;

      // 2.5 🛑 3rd Contact Eviction
      if (l.status === "3rd Contact") return false;

      // 3. Dismissed Leads
      if (
        window._skippedSessionLeads &&
        window._skippedSessionLeads.includes(l.id)
      ) {
        return false;
      }

      // 3.5 Patch for the lead polling
      if (window._sessionWorkedLeads && window._sessionWorkedLeads.has(l.id)) {
        const savedTime = window._sessionWorkedLeads.get(l.id);
        const minutesSinceSave = (Date.now() - savedTime) / 60000;

        if (minutesSinceSave < 5) {
          return false;
        } else {
          window._sessionWorkedLeads.delete(l.id);
        }
      }

      // 4. Callback Math
      let waitingForDate = false;
      let isDueCallback = false;

      if (l.callbackAt) {
        const scheduledDate = new Date(l.callbackAt);
        scheduledDate.setHours(0, 0, 0, 0);

        if (l.status === "Pending Order") {
          if (filterTodayMidnight <= scheduledDate) waitingForDate = true;
        } else {
          if (filterTodayMidnight < scheduledDate) waitingForDate = true;
        }
        if (!waitingForDate) isDueCallback = true;
      }

      if (waitingForDate) return false;

      // 5. Cool-Off Shield
      const inCoolOff = Graph.isInCoolOff(l);
      const passedCoolOff = isDueCallback ? true : !inCoolOff;

      if (!passedCoolOff) return false;

      // ==========================================
      // 🚀 THE TIMEZONE SHIELD
      // ==========================================
      if (l.state) {
        let tz = "America/New_York";
        if (typeof stateTimezones !== "undefined" && stateTimezones[l.state]) {
          tz = stateTimezones[l.state];
        }

        if (tzHourCache[tz] === undefined) {
          try {
            tzHourCache[tz] = parseInt(
              new Intl.DateTimeFormat("en-US", {
                hour: "numeric",
                hour12: false,
                timeZone: tz,
              }).format(filterNow),
              10,
            );
          } catch (e) {
            console.warn("Timezone calculation failed for tz:", tz);
            tzHourCache[tz] = 12;
          }
        }

        const localHour = tzHourCache[tz];
        const isAwake = localHour >= 8 && localHour < 20;

        if (!isAwake) {
          hiddenByTimezone++; // 🎯 THE TRACKER: Catch the sleeping lead before it drops
          return false;
        }
      }

      return true;
    });

    const statusPriority = {
      "3rd Contact": 1,
      "2nd Contact": 2,
      "1st Contact": 3,
    };

    myLeads.sort((a, b) => {
      const aIsCallback = !!a.callbackAt;
      const bIsCallback = !!b.callbackAt;
      if (aIsCallback && !bIsCallback) return -1;
      if (!aIsCallback && bIsCallback) return 1;
      if (aIsCallback && bIsCallback)
        return new Date(a.callbackAt) - new Date(b.callbackAt);

      const aWeight = statusPriority[a.status] || 4;
      const bWeight = statusPriority[b.status] || 4;

      if (aWeight !== bWeight) {
        return aWeight - bWeight;
      }

      return a.id.localeCompare(b.id);
    });
  }

  const rawMyLeads = State.leads.filter((l) => {
    const assigned = (l.assignedTo || "")
      .toLowerCase()
      .replace(/\s+/g, " ")
      .trim();
    return (
      assigned &&
      (assigned === agentName ||
        assigned === userName ||
        assigned === userEmail)
    );
  });

  console.log("--- QUEUE DIAGNOSTIC ---");
  console.log(
    `Total leads technically assigned to this agent in RAM: ${rawMyLeads.length}`,
  );
  if (hiddenByTimezone > 0)
    console.log(`🌙 Sleeping Leads Caught: ${hiddenByTimezone}`);
  console.log("------------------------");

  window._myLeads = myLeads;
  window._agentName = agentName;
  _leadSaved = false;
  window._forceShowLead = false;

  // ==========================================
  //  ☕ THE FINISH LINE (Preserving the UI)
  // ==========================================
  const mainContent = document.getElementById("main-content");
  mainContent.innerHTML = "";

  const template = document.getElementById("tmpl-my-leads");
  const clone = template.content.cloneNode(true);

  const contactsToday =
    typeof getMyContactsToday === "function" ? getMyContactsToday() : 0;
  const textEl = clone.getElementById("myleads-contact-text");
  if (textEl) textEl.textContent = contactsToday;

  const subtitleEl = clone.getElementById("myleads-subtitle");
  const feedWrap = clone.getElementById("lead-feed-wrap");

  // If the queue is empty, inject the empty state INTO the feed wrapper
  if (myLeads.length === 0 || _currentFeedIndex >= myLeads.length) {
    _currentFeedIndex = 0;
    if (window._clockTimer) clearInterval(window._clockTimer);

    if (subtitleEl) subtitleEl.textContent = `// 0 remaining`;

    if (feedWrap) {
      // 🎨 Dynamic HTML: Inject the banner ONLY if there are sleeping leads
      const sleepingBannerHTML =
        hiddenByTimezone > 0
          ? `<div style="background: var(--blue-light, #e0e7ff); color: var(--blue-dark, #3730a3); padding: 10px 16px; border-radius: 8px; display: inline-block; margin-bottom: 24px; font-size: 14px; font-weight: 600;">
             🌙 ${hiddenByTimezone} lead${hiddenByTimezone !== 1 ? "s" : ""} resting outside 8 AM - 8 PM dialing hours.
           </div><br>`
          : ``;

      feedWrap.innerHTML = `
        <div class="card" style="text-align:center; padding:60px 20px;">
          <div style="font-size:4rem; margin-bottom:20px;">☕</div>
          <h2 class="view-title">Queue Clear!</h2>
          <p style="color:var(--text-3); margin-bottom:${hiddenByTimezone > 0 ? "16px" : "24px"};">Worked everything available for now.</p>
          
          ${sleepingBannerHTML}

          <button class="btn-primary" onclick="this.innerHTML='Syncing...'; this.disabled=true; typeof loadAllData === 'function' ? loadAllData() : window.location.reload();">Check for Updates</button>
        </div>`;
    }

    mainContent.appendChild(clone);
    return;
  }

  // ==========================================
  //  THE RENDER LOGIC (If there are leads)
  // ==========================================
  if (subtitleEl) {
    subtitleEl.textContent = `// ${myLeads.length} remaining · lead ${_currentFeedIndex + 1} of ${myLeads.length}`;
  }

  if (feedWrap) {
    feedWrap.innerHTML = "";
    feedWrap.appendChild(renderLeadFeedCard(myLeads));
  }

  mainContent.appendChild(clone);

  updateClock();
  if (window._clockTimer) clearInterval(window._clockTimer);
  window._clockTimer = setInterval(updateClock, 1000);
}

function searchMyLeads(q) {
  const wrap = document.getElementById("my-leads-table");
  if (!wrap) return;

  if (!q.trim()) {
    wrap.innerHTML = "";
    return;
  }

  const queryLower = q.trim().toLowerCase();
  const toggleEl = document.getElementById("toggle-search-all");
  const searchAll = toggleEl ? toggleEl.checked : true;

  // Grab the current agent's identity (matching the logic from your render function)
  const agentName = (window._agentName || "")
    .toLowerCase()
    .replace(/\s+/g, " ");
  const userName = ((State.currentUser && State.currentUser.name) || "")
    .toLowerCase()
    .replace(/\s+/g, " ");
  const userEmail = ((State.currentUser && State.currentUser.email) || "")
    .toLowerCase()
    .replace(/\s+/g, " ");

  // THE FIX: Always search the master database so we catch cool-off and terminal leads!
  const filtered = (State.leads || []).filter((l) => {
    const assigned = (l.assignedTo || "")
      .toLowerCase()
      .replace(/\s+/g, " ")
      .trim();

    let passesAssignmentFilter = false;

    if (searchAll) {
      // Searching everything: just verify it's assigned to someone
      passesAssignmentFilter = assigned !== "";
    } else {
      // Searching "My Leads": verify it belongs to THIS agent specifically
      passesAssignmentFilter =
        assigned &&
        (assigned === agentName ||
          assigned === userName ||
          assigned === userEmail);
    }

    const matchesSearch =
      (l.name && l.name.toLowerCase().includes(queryLower)) ||
      (l.phone && l.phone.includes(queryLower)) ||
      (l.btn && l.btn.includes(queryLower)) ||
      (l.cbr && l.cbr.includes(queryLower)) ||
      (l.address && l.address.toLowerCase().includes(queryLower));

    return passesAssignmentFilter && matchesSearch;
  });

  if (filtered.length) {
    // THE QOL UPGRADE: Slice down to 25 max for instant rendering
    const displayLeads = filtered.slice(0, 25);

    // Draw the table
    wrap.replaceChildren(renderLeadsTable(displayLeads, false, true));

    // Add a helpful hint if we truncated the list
    if (filtered.length > 25) {
      const hint = document.createElement("div");
      hint.style.cssText =
        "text-align:center; padding:12px; font-size:12px; color:#64748b; font-style:italic; border-top:1px solid #e2e8f0;";
      hint.textContent = `+ ${filtered.length - 25} more matches. Keep typing to narrow it down.`;
      wrap.appendChild(hint);
    }
  } else {
    wrap.innerHTML = `<div class="empty-state">No leads found for "${escHtml(q)}"</div>`;
  }
}

function getMyContactsToday() {
  const logs = State.activityLog || [];
  const user = State.currentUser || {};

  const myEmail = (user.email || "").toLowerCase().trim();
  let myName = (user.name || "").toLowerCase().trim();

  const contractor = State.contractors.find(
    (c) =>
      (c.email || "").toLowerCase().trim() === myEmail ||
      (c.name || "").toLowerCase().trim() === myName,
  );
  if (contractor) myName = contractor.name.toLowerCase().trim();

  // 1. Get today's local date (e.g., "4/18/2026")
  const todayString = new Date().toLocaleDateString();

  const uniqueLeads = new Set();

  logs.forEach((log) => {
    const entryAgent = (log.agent || log.AgentEmail || "").toLowerCase().trim();
    const actionStr = log.action || log.ActionType || "";
    const leadId = log.leadId || log.LeadID;

    // 2. Convert the log's timestamp to a local date string and compare
    let isToday = false;
    if (log.timestamp) {
      isToday = new Date(log.timestamp).toLocaleDateString() === todayString;
    }

    const isMyLog = entryAgent === myEmail || entryAgent === myName;
    const isContact =
      actionStr.startsWith("Status:") ||
      actionStr === "1st Contact" ||
      actionStr === "2nd Contact" ||
      actionStr === "3rd Contact";

    // 3. The new requirement: It MUST happen today
    if (isMyLog && isContact && isToday && leadId) {
      uniqueLeads.add(leadId);
    }
  });

  return uniqueLeads.size;
}

function getMyScrubsToday() {
  const logs = State.activityLog || [];
  const user = State.currentUser || {};

  const myEmail = (user.email || "").toLowerCase().trim();
  let myName = (user.name || "").toLowerCase().trim();

  const contractor = (State.contractors || []).find(
    (c) =>
      (c.email || "").toLowerCase().trim() === myEmail ||
      (c.name || "").toLowerCase().trim() === myName,
  );
  if (contractor) myName = contractor.name.toLowerCase().trim();

  const todayString = new Date().toLocaleDateString();
  const uniqueScrubs = new Set();

  logs.forEach((log) => {
    const entryAgent = (log.agent || log.AgentEmail || "").toLowerCase().trim();
    const actionStr = (log.action || log.ActionType || "").trim();
    const leadId = log.leadId || log.LeadID;

    let isToday = false;
    if (log.timestamp) {
      isToday = new Date(log.timestamp).toLocaleDateString() === todayString;
    }

    const isMyLog = entryAgent === myEmail || entryAgent === myName;

    // Matches BTN Added, Status: Bad Lead/Pending Order, and legacy Bad Lead logs
    const isScrub = actionStr.toLowerCase().startsWith("scrubbed");

    if (isMyLog && isScrub && isToday && leadId) {
      uniqueScrubs.add(String(leadId));
    }
  });

  return uniqueScrubs.size;
}

let _stagedStatus = null;

function renderLeadFeedCard(myLeads) {
  // 1. FIXED LOGIC: Grab the exact lead we are supposed to be looking at!
  let lead = myLeads[_currentFeedIndex];

  const isCoolOff = lead ? Graph.isInCoolOff(lead) : false;

  _stagedStatus = null;
  window._forceShowLead = false;

  // 2. Setup Template
  const template = document.getElementById("tmpl-lead-feed-card");
  const clone = template.content.cloneNode(true);

  const emptyState = clone.getElementById("feed-card-empty");
  const activeState = clone.getElementById("feed-card-active");

  // 3. Handle Empty State
  if (!lead) {
    emptyState.style.display = "flex";
    clone.getElementById("feed-empty-text").textContent =
      myLeads.length > 0
        ? "Remaining leads are in the cool-off period."
        : "No leads assigned yet — ask your manager.";

    const wrapper = document.createElement("div");
    wrapper.appendChild(clone);
    return wrapper;
  }

  // THE DRAFT PEEK (Moved up slightly so we can use it for the name field)
  const draft = State.drafts[lead.id] || {};

  // 4. Handle Active Lead State
  activeState.style.display = "block";

  // Badges
  const typeBadge = clone.getElementById("feed-lead-type");
  if (lead.leadType) {
    typeBadge.textContent = lead.leadType;
    typeBadge.className = `lead-type-badge lead-type-${lead.leadType.toLowerCase()}`;
  } else {
    typeBadge.style.display = "none";
  }

  const statusBadge = clone.getElementById("feed-current-status");
  statusBadge.textContent = lead.status;
  statusBadge.className = `status-badge status-${lead.status
    .toLowerCase()
    .replace(/\s+/g, "-")
    .replace(/[^a-z0-9-]/g, "")}`;

  // ==========================================
  // ✏️ INLINE NAME EDITOR LOGIC
  // ==========================================
  const nameDisplayWrap = clone.getElementById("feed-name-display-wrap");
  const nameEditWrap = clone.getElementById("feed-name-edit-wrap");
  const nameDisplay = clone.getElementById("feed-lead-name");
  const nameInput = clone.getElementById("feed-name-input");
  const editNameBtn = clone.getElementById("feed-edit-name-btn");
  const saveNameBtn = clone.getElementById("feed-save-name-btn");

  // Prefer draft name if they started typing it, otherwise use actual name
  const activeName =
    draft.name !== undefined ? draft.name : lead.name || "Current Resident";
  nameDisplay.textContent = activeName;
  nameInput.value = activeName;

  const toggleNameEdit = (showEdit) => {
    if (showEdit) {
      nameDisplayWrap.style.display = "none";
      nameEditWrap.style.display = "flex";
      nameInput.focus();
      // Move cursor to the end of the input
      nameInput.setSelectionRange(
        nameInput.value.length,
        nameInput.value.length,
      );
    } else {
      const newName = nameInput.value.trim() || "Current Resident";
      nameDisplay.textContent = newName;
      nameEditWrap.style.display = "none";
      nameDisplayWrap.style.display = "flex";
      // Note: We don't manually call updateLeadDraft here because the event listener below catches it!
    }
  };

  editNameBtn.onclick = () => toggleNameEdit(true);
  saveNameBtn.onclick = () => toggleNameEdit(false);

  // Close and save when they hit Enter
  nameInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      toggleNameEdit(false);
    }
  });

  // Cooloff Alert
  if (isCoolOff) {
    const alert = clone.getElementById("feed-cooloff-alert");
    alert.style.display = "block";
    alert.textContent = `⏱ This lead is in the ${Config.rules.coolOffDays}-day cool-off period — you can still update it if the customer reached out.`;
  }

  // ==========================================
  // 1. THE CALLBACK / INSTALL ALERT BADGE
  // ==========================================
  const callbackAlert = clone.getElementById("feed-callback-alert");
  if (callbackAlert && lead.callbackAt) {
    const targetDate = new Date(lead.callbackAt);
    const today = new Date();

    const todayMidnight = new Date(today);
    todayMidnight.setHours(0, 0, 0, 0);
    const targetMidnight = new Date(targetDate);
    targetMidnight.setHours(0, 0, 0, 0);

    if (todayMidnight >= targetMidnight) {
      const timeString = targetDate.toLocaleTimeString([], {
        hour: "2-digit",
        minute: "2-digit",
      });

      if (lead.status === "Pending Order") {
        callbackAlert.innerHTML =
          "📅 INSTALL DUE: Check if fiber is active today!";
      } else {
        callbackAlert.innerHTML = `📅 ACTION REQUIRED: Scheduled follow-up today at ${timeString}`;
      }
      callbackAlert.style.display = "block";
    }
  }

  // Meta Row (Icons)
  let metaHtml = "";
  if (lead.phone)
    metaHtml += `<span class="feed-meta">📞 ${escHtml(lead.phone)}</span>`;
  if (lead.email)
    metaHtml += `<span class="feed-meta">✉️ ${escHtml(lead.email)}</span>`;
  if (lead.address)
    metaHtml += `<span class="feed-meta">📍 ${escHtml(lead.address)}${lead.city ? ", " + escHtml(lead.city) : ""}${lead.state ? " " + escHtml(lead.state) : ""}${lead.zip ? " " + escHtml(lead.zip) : ""}</span>`;
  clone.getElementById("feed-meta-container").innerHTML = metaHtml;

  // Form Inputs
  clone.getElementById("feed-btn").value = lead.btn || "";
  clone.getElementById("feed-mrc").value = lead.currentMRC || "";
  clone.getElementById("feed-cbr").value = lead.cbr || "";

  // ==========================================
  // 2. PULLING THE SAVED CALLBACK DATE UI
  // ==========================================
  const callbackInput = clone.getElementById("f-callback-date");
  const callbackWrap = clone.getElementById("callback-wrapper");
  const callbackBtn = clone.getElementById("btn-toggle-callback");
  const callbackLabel = clone.getElementById("callback-label");

  if (callbackInput && lead.callbackAt) {
    const localDate = new Date(lead.callbackAt);
    const tzOffset = localDate.getTimezoneOffset() * 60000;
    const localISOTime = new Date(localDate - tzOffset)
      .toISOString()
      .slice(0, 16);

    callbackInput.value = localISOTime;

    if (callbackWrap) {
      callbackWrap.style.width = "200px";
      callbackWrap.style.opacity = "1";
      callbackWrap.style.overflow = "visible";
      callbackWrap.dataset.manuallyOpened = "false";
    }

    if (lead.status === "Pending Order" && callbackBtn) {
      if (callbackLabel)
        callbackLabel.innerHTML =
          'Scheduled Install <span style="color: var(--red)">*</span>';
      callbackBtn.disabled = true;
      callbackBtn.style.opacity = "0.4";
      callbackBtn.style.cursor = "not-allowed";
      callbackInput.required = true;
    }
  }

  if (callbackInput) {
    callbackInput.addEventListener("change", (e) => {
      const selectedVal = e.target.value;

      if (callbackWrap) {
        callbackWrap.dataset.manuallyOpened = "true";
      }

      if (selectedVal) {
        callbackInput.style.transition =
          "background-color 0.3s, border-color 0.3s";
        callbackInput.style.backgroundColor = "var(--green-dim, #e6f8f3)";
        callbackInput.style.borderColor = "var(--green, #10b981)";

        setTimeout(() => {
          callbackInput.style.backgroundColor = "";
        }, 600);

        if (lead.status !== "Pending Order" && callbackBtn) {
          if (callbackLabel) {
            const d = new Date(selectedVal);
            const formattedStr =
              d.toLocaleDateString([], { month: "short", day: "numeric" }) +
              " @ " +
              d.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
            callbackLabel.innerHTML = `✅ Set: ${formattedStr}`;
            callbackLabel.style.color = "var(--green, #10b981)";
          }

          callbackBtn.disabled = true;
          callbackBtn.style.opacity = "0.4";
          callbackBtn.style.cursor = "not-allowed";

          setTimeout(() => {
            if (lead.status !== "Pending Order") {
              callbackBtn.disabled = false;
              callbackBtn.style.opacity = "1";
              callbackBtn.style.cursor = "pointer";
            }
          }, 2000);
        }
      } else {
        callbackInput.style.borderColor = "";
        if (callbackLabel) {
          callbackLabel.innerHTML = "Callback date and time";
          callbackLabel.style.color = "#6b85b0";
        }
      }
    });
  }

  // Products Dropdown
  const productsSelect = clone.getElementById("feed-products");
  Config.currentProducts.forEach((p) => {
    const option = document.createElement("option");
    option.value = p;
    option.textContent = p;
    if (lead.currentProducts === p) option.selected = true;
    productsSelect.appendChild(option);
  });

  // Sold By Dropdown
  const soldBySelect = clone.getElementById("feed-sold-by");
  State.contractors.forEach((c) => {
    const option = document.createElement("option");
    option.value = c.name;
    option.textContent = c.name;
    soldBySelect.appendChild(option);
  });

  const activeAutoPay =
    draft.autoPay !== undefined ? draft.autoPay : lead.autoPay;

  // AutoPay Radios
  const autoPayContainer = clone.getElementById("feed-autopay-container");
  ["ACH - Debit Card", "ACH - Credit Card", "No Auto Pay"].forEach((opt) => {
    const isChecked = activeAutoPay === opt ? "checked" : "";
    autoPayContainer.innerHTML += `
      <label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-size:13px;color:#1A2640;background:#F4F7FD;border:1px solid #D0DCF0;padding:8px 14px;border-radius:6px;">
        <input type="radio" name="feed-autopay" value="${opt}" ${isChecked} style="accent-color:#2563B0"> ${opt}
      </label>`;
  });

  // Status Buttons
  const statusContainer = clone.getElementById("feed-status-buttons");
  const hiddenStatuses = ["New", "TD Non-Reg", "D2D Lead"];

  Config.leadStatuses
    .filter((s) => !hiddenStatuses.includes(s))
    .forEach((s) => {
      const isTDM = s === "TDM" ? " ↩" : "";
      const cls =
        "status-btn-" +
        s
          .toLowerCase()
          .replace(/\s+/g, "-")
          .replace(/[^a-z0-9-]/g, "");
      statusContainer.innerHTML += `<button class="status-btn ${cls}" id="sbtn-${s.replace(/\s+/g, "-")}" onclick="stageStatus('${lead.id}','${s}')">${s}${isTDM}</button>`;
    });

  clone.getElementById("feed-today-date").textContent =
    new Date().toLocaleDateString("en-US", {
      month: "2-digit",
      day: "2-digit",
      year: "2-digit",
    });

  // THE RESTORED LEGACY NOTES PARSER (Robust Multi-Line Support)
  const pastNotesContainer = clone.getElementById("feed-past-notes-container");
  if (lead.notes && lead.notes.trim()) {
    pastNotesContainer.style.display = "block";

    // 🚀 THE FIX: Split strictly by the start of a timestamp bracket, not just line breaks
    // This regex looks for [MM/DD/YY] or [MM/DD/YYYY] at the start of a line, or following a newline
    const noteBlocks = lead.notes.split(
      /(?=\n?\[\d{2}\/\d{2}(?:\/\d{2,4})?.*?\])/g,
    );

    const notesHtml = noteBlocks
      .filter((block) => block.trim())
      .map((block) => {
        const cleanBlock = block.trim();
        // Extract the bracket data and the actual text body
        const match = cleanBlock.match(
          /^\[(\d{2}\/\d{2}(?:\/\d{2,4})?)(.*?)\]\s*([\s\S]*)/,
        );

        if (match) {
          const date = match[1];
          const agent = match[2] ? match[2].replace(/^\s*-\s*/, "") : "";
          const textBody = match[3];

          return `
            <div style="margin-bottom:8px;padding-bottom:8px;border-bottom:1px solid #E8EFF8">
              <div style="display:flex;gap:8px;align-items:center;margin-bottom:3px">
                <span style="font-family:var(--font-mono);font-size:10px;color:#2563B0;font-weight:700;background:#E8F0FF;padding:1px 6px;border-radius:3px">${date}</span>
                ${agent ? `<span style="font-family:var(--font-mono);font-size:10px;color:#6B85B0">${escHtml(agent)}</span>` : ""}
              </div>
              <span style="font-size:13px;color:#1A2640;white-space:pre-wrap;">${escHtml(textBody)}</span>
            </div>`;
        }

        // Fallback for completely unformatted legacy notes
        return `
          <div style="margin-bottom:8px;padding-bottom:8px;border-bottom:1px solid #E8EFF8">
            <div style="margin-bottom:3px">
              <span style="font-family:var(--font-mono);font-size:10px;color:#8EA5C8;background:#F4F7FD;padding:1px 6px;border-radius:3px">Legacy note — author unknown</span>
            </div>
            <span style="font-size:13px;color:#4A6080;white-space:pre-wrap;">${escHtml(cleanBlock)}</span>
          </div>`;
      })
      .join("");

    pastNotesContainer.innerHTML = notesHtml;
  }

  // Save Button Action
  clone.getElementById("feed-save-btn").onclick = () => agentSaveAll(lead.id);

  // THE DRAFT MEMORY ENABLER
  const inputsToDraft = [
    { id: "feed-name-input", key: "name" }, // 🚀 ADDED THE NEW NAME FIELD HERE!
    { id: "feed-btn", key: "btn" },
    { id: "feed-mrc", key: "mrc" },
    { id: "feed-cbr", key: "cbr" },
    { id: "feed-notes", key: "notes" },
    { id: "feed-products", key: "products" },
    { id: "feed-sold-by", key: "soldBy" },
  ];

  inputsToDraft.forEach((item) => {
    const el = clone.getElementById(item.id);
    if (el) {
      if (draft[item.key] !== undefined) {
        el.value = draft[item.key];
      }
      const eventType = el.tagName === "SELECT" ? "change" : "input";
      el.addEventListener(eventType, (e) =>
        updateLeadDraft(lead.id, item.key, e.target.value),
      );
    }
  });

  const allAutoPayRadios = clone.querySelectorAll('input[name="feed-autopay"]');
  if (allAutoPayRadios.length > 0) {
    allAutoPayRadios.forEach((r) => {
      r.addEventListener("change", (e) =>
        updateLeadDraft(lead.id, "autoPay", e.target.value),
      );
    });
  }

  // Wrap and Return
  const wrapper = document.createElement("div");
  wrapper.appendChild(clone);
  return wrapper;
}

function toggleCallbackDate() {
  const wrap = document.getElementById("callback-wrapper");
  const btn = document.getElementById("btn-toggle-callback");
  const input = document.getElementById("f-callback-date");
  const label = document.getElementById("callback-label");

  // Prevent toggling if it's locked (like for Pending Orders or during our 2-second cooldown!)
  if (btn.disabled) return;

  if (wrap.style.width === "0px" || wrap.style.width === "") {
    // Slide & Fade IN
    wrap.style.width = "200px";
    wrap.style.opacity = "1";

    // THE MEMORY: Remember that the agent specifically asked for this to be open
    wrap.dataset.manuallyOpened = "true";

    setTimeout(() => {
      wrap.style.overflow = "visible";
    }, 300);
  } else {
    // Slide & Fade OUT
    wrap.style.width = "0px";
    wrap.style.opacity = "0";
    wrap.style.overflow = "hidden";

    // THE MEMORY: Remember that the agent closed it
    wrap.dataset.manuallyOpened = "false";

    // Scrub the data and reset the UI *after* the menu finishes sliding shut
    setTimeout(() => {
      if (input) {
        input.value = "";
        input.style.borderColor = "";
        input.style.backgroundColor = "";
      }

      // Reset the label ONLY if it's our dynamic "✅ Set:" text
      if (label && label.innerHTML.includes("✅ Set:")) {
        label.innerHTML = "Callback date and time"; // <-- Updated to match template!
        label.style.color = "#6b85b0";
      }
    }, 300);
  }
}

function updateCallbackUIForStatus(status) {
  const wrap = document.getElementById("callback-wrapper");
  const label = document.getElementById("callback-label");
  const btn = document.getElementById("btn-toggle-callback");
  const dateInput = document.getElementById("f-callback-date");

  if (!wrap || !label || !btn || !dateInput) return;

  if (status === "Pending Order") {
    // Force the menu open instantly and lock the button
    wrap.style.width = "200px";
    wrap.style.opacity = "1";
    wrap.style.overflow = "visible";

    label.innerHTML =
      'Scheduled Install <span style="color: var(--red)">*</span>';
    btn.disabled = true;
    btn.style.opacity = "0.4";
    btn.style.cursor = "not-allowed";
    dateInput.required = true;
  } else {
    // Return everything to normal callback mode
    label.textContent = "Callback date and time";
    btn.disabled = false;
    btn.style.opacity = "1";
    btn.style.cursor = "pointer";
    dateInput.required = false;

    // THE FIX: Check the memory! If they didn't manually open it before, slide it shut.
    if (wrap.dataset.manuallyOpened !== "true") {
      wrap.style.width = "0px";
      wrap.style.opacity = "0";
      wrap.style.overflow = "hidden";

      // Wait for the slide animation to finish before clearing the data
      setTimeout(() => {
        if (wrap.style.width === "0px") dateInput.value = "";
      }, 300);
    }
  }
}

function stageStatus(leadId, newStatus) {
  const lead = State.leads.find(function (l) {
    return l.id === leadId;
  });
  if (!lead) return;

  if (Graph.isInCoolOff(lead) && !Config.terminalStatuses.includes(newStatus)) {
    UI.showToast(
      "Note: this lead is in the " +
        Config.rules.coolOffDays +
        "-day cool-off period.",
      "info",
    );
  }

  _stagedStatus = newStatus;
  updateCallbackUIForStatus(newStatus);
  document.querySelectorAll(".status-btn").forEach(function (btn) {
    btn.style.borderColor = "";
    btn.style.color = "";
    btn.style.background = "";
    btn.style.boxShadow = "";
  });
  const selectedBtn = document.getElementById(
    "sbtn-" + newStatus.replace(/\s+/g, "-"),
  );
  if (selectedBtn) {
    selectedBtn.style.borderColor = "var(--cyan)";
    selectedBtn.style.color = "var(--cyan)";
    selectedBtn.style.background = "var(--cyan-dim)";
    selectedBtn.style.boxShadow = "0 0 12px var(--cyan-glow)";
  }

  const notice = document.getElementById("feed-staged-notice");
  if (notice) {
    notice.style.display = "block";
    notice.textContent =
      '⚡ "' + newStatus + '" staged — click Save to confirm';
  }

  const badge = document.getElementById("feed-current-status");
  if (badge) {
    badge.textContent = newStatus + " (staged)";
    badge.style.opacity = "0.7";
  }
}

function openDpiVerificationModal(leadId, uiData) {
  const overlay = document.createElement("div");
  overlay.className = "modal-overlay";
  overlay.id = "dpi-overlay";

  const modal = document.createElement("div");
  modal.className = "modal";
  modal.style.animation = "fadeUp 0.2s ease both";
  modal.style.maxWidth = "420px"; // Keeps it tight and focused

  modal.innerHTML = `
    <div class="modal-header">
      <h2 style="display:flex; align-items:center; gap:8px; color: var(--cyan) !important;">
        ✅ Order Verification
      </h2>
      <button id="dpi-close" style="background:none; border:none; font-size:24px; cursor:pointer; color:#94a3b8; line-height:1; padding:0; margin:0; transition: color 0.2s;">&times;</button>
    </div>

    <div class="modal-form">
      <div class="form-group" style="text-align: center; margin-bottom: 8px;">
        <label style="font-size:13px;">DPI Order # <span style="color: var(--red);">*</span></label>
        <input type="text" id="dpi-input" class="form-input" placeholder="8-Digit Number" maxlength="8" style="font-family:var(--font-mono); font-size:22px; font-weight:bold; letter-spacing: 4px; text-align: center; padding: 16px; margin-top: 8px;">
      </div>
    </div>

    <div class="modal-footer" style="justify-content: space-between; flex-wrap: wrap;">
      <button id="dpi-memo-btn" class="btn-ghost" style="color: var(--cyan); border-color: rgba(0, 212, 255, 0.3);">
        <svg width="14" height="14" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z" /></svg>
        Open Memo Generator
      </button>
      
      <div style="display: flex; gap: 8px;">
        <button id="dpi-cancel" class="btn-ghost">Cancel</button>
        <button id="dpi-confirm" class="btn-primary">Finalize Sale</button>
      </div>
    </div>
  `;

  overlay.appendChild(modal);
  document.body.appendChild(overlay);

  const dpiInput = document.getElementById("dpi-input");
  const confirmBtn = document.getElementById("dpi-confirm");

  // Real-time validation glow
  dpiInput.addEventListener("input", (e) => {
    if (/^\d{8}$/.test(e.target.value.trim())) {
      e.target.style.borderColor = "var(--green)";
      e.target.style.boxShadow = "0 0 12px var(--green-glow)";
    } else {
      e.target.style.borderColor = "var(--border)";
      e.target.style.boxShadow = "none";
    }
  });

  // Basic closes
  const closeIt = () => overlay.remove();
  document.getElementById("dpi-close").onclick = closeIt;
  document.getElementById("dpi-cancel").onclick = closeIt;

  // ROUTE A: Finalize directly without a memo
  confirmBtn.onclick = () => {
    const dpi = dpiInput.value.trim();
    if (!/^\d{8}$/.test(dpi)) {
      dpiInput.style.borderColor = "var(--red)";
      dpiInput.style.boxShadow = "0 0 12px var(--red-dim)";
      UI.showToast("Please enter a valid 8-digit DPI Order Number.", "error");
      return;
    }

    confirmBtn.disabled = true;
    confirmBtn.innerHTML = "Processing...";

    setTimeout(() => {
      overlay.remove();
      // Notice memoText is explicitly null here!
      agentSaveAll(leadId, true, { dpi, memoText: null });
    }, 300);
  };

  // ROUTE B: Pivot to the Memo Generator
  document.getElementById("dpi-memo-btn").onclick = () => {
    const currentDpi = dpiInput.value.trim();
    overlay.remove();
    // Pass whatever they already typed into the next modal
    uiData.prefilledDpi = currentDpi;
    openSaleVerificationModal(leadId, uiData);
  };
}

function openSaleVerificationModal(leadId, uiData) {
  const lead = State.leads.find((l) => l.id === leadId);
  if (!lead) return;

  const overlay = document.createElement("div");
  overlay.className = "modal-overlay";
  overlay.id = "csvm-overlay";

  const modal = document.createElement("div");
  modal.className = "modal";
  modal.style.animation = "fadeUp 0.3s ease both";

  modal.innerHTML = `
    <div class="modal-header">
      <h2 style="display:flex; align-items:center; gap:8px; color: var(--green) !important;">
        🎉 Sale Verification & Memo
      </h2>
      <button id="csvm-close" style="background:none; border:none; font-size:24px; cursor:pointer; color:#94a3b8; line-height:1; padding:0; margin:0; transition: color 0.2s;">&times;</button>
    </div>

    <div class="modal-form" style="display:flex; flex-direction:column; gap:16px;">
      
      <!-- Top Row: DPI and New MRC -->
      <div style="display:grid; grid-template-columns: 1fr 1fr; gap:16px;">
        <div class="form-group">
          <label>DPI Order # <span style="color: var(--red);">*</span></label>
          <input type="text" id="csvm-dpi" class="form-input" placeholder="8-Digit Number" maxlength="8" style="font-family:var(--font-mono); font-size:15px; font-weight:bold; letter-spacing: 2px;">
        </div>
        <div class="form-group">
          <label>New MRC</label>
          <input type="text" id="csvm-mrc" class="form-input" value="${escHtml(uiData.mrc)}" placeholder="e.g. 44.99">
        </div>
      </div>

      <!-- Package & VOIP -->
      <div style="display:grid; grid-template-columns: 1fr auto; gap:16px; align-items: end;">
        <div class="form-group">
          <label>Package</label>
          <select id="csvm-package" class="form-input">
            <option value="Fiber 200">Fiber 200</option>
            <option value="Fiber 500">Fiber 500</option>
            <option value="Fiber 1 Gig">Fiber 1 Gig</option>
            <option value="Fiber 2 Gig">Fiber 2 Gig</option>
            <option value="Fiber 5 Gig">Fiber 5 Gig</option>
            <option value="Fiber 7 Gig">Fiber 7 Gig</option>
          </select>
        </div>
        <div class="form-group" style="padding-bottom: 10px;">
          <label style="display:flex; align-items:center; gap:8px; cursor:pointer; font-size: 13px; color: #f8fafc !important; text-transform: none; letter-spacing: 0.5px;">
            <input type="checkbox" id="csvm-voip" style="width:16px; height:16px; accent-color: var(--cyan);">
            Include VOIP
          </label>
        </div>
      </div>

      <!-- Extras Checkboxes -->
      <div class="form-group">
        <label>Extras</label>
        <div style="display:flex; flex-wrap:wrap; gap:12px; margin-top:4px; padding: 12px 16px; background: rgba(0, 0, 0, 0.2); border: 1px solid rgba(255, 255, 255, 0.1); border-radius: 8px;">
           <label style="display:flex; align-items:center; gap:6px; cursor:pointer; color: #cbd5e1 !important; font-size:13px; text-transform:none; letter-spacing:0;"><input type="checkbox" value="Wifi Sec" class="csvm-extra-cb" style="accent-color: var(--cyan);"> Wifi Sec</label>
           <label style="display:flex; align-items:center; gap:6px; cursor:pointer; color: #cbd5e1 !important; font-size:13px; text-transform:none; letter-spacing:0;"><input type="checkbox" value="Wifi Sec+" class="csvm-extra-cb" style="accent-color: var(--cyan);"> Wifi Sec+</label>
           <label style="display:flex; align-items:center; gap:6px; cursor:pointer; color: #cbd5e1 !important; font-size:13px; text-transform:none; letter-spacing:0;"><input type="checkbox" value="WHW" class="csvm-extra-cb" style="accent-color: var(--cyan);"> WHW</label>
           <label style="display:flex; align-items:center; gap:6px; cursor:pointer; color: #cbd5e1 !important; font-size:13px; text-transform:none; letter-spacing:0;"><input type="checkbox" value="Unbreakable" class="csvm-extra-cb" style="accent-color: var(--cyan);"> Unbreakable</label>
           <label style="display:flex; align-items:center; gap:6px; cursor:pointer; color: #cbd5e1 !important; font-size:13px; text-transform:none; letter-spacing:0;"><input type="checkbox" value="MPTP" class="csvm-extra-cb" style="accent-color: var(--cyan);"> MPTP</label>
           <label style="display:flex; align-items:center; gap:6px; cursor:pointer; color: #cbd5e1 !important; font-size:13px; text-transform:none; letter-spacing:0;"><input type="checkbox" value="TS" class="csvm-extra-cb" style="accent-color: var(--cyan);"> TS</label>
        </div>
      </div>

      <!-- Live Preview -->
      <div class="form-group" style="margin-top: 8px;">
        <label>Generated Memo Preview</label>
        <textarea id="csvm-preview" readonly class="form-input" style="height:190px; font-family:var(--font-mono); font-size:12px; background: rgba(0, 0, 0, 0.4); color: var(--green); border-color: rgba(255, 255, 255, 0.1); resize:none; line-height:1.5; box-shadow: inset 0 4px 6px rgba(0,0,0,0.3); outline: none;"></textarea>
      </div>

    </div>

    <div class="modal-footer">
      <button id="csvm-cancel" class="btn-ghost">Go Back</button>
      <button id="csvm-confirm" class="btn-primary" style="background: linear-gradient(135deg, var(--green), #059669); border: none; box-shadow: 0 4px 15px var(--green-glow);">
        <svg width="16" height="16" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M8 5H6a2 2 0 00-2 2v12a2 2 0 002 2h10a2 2 0 002-2v-1M8 5a2 2 0 002 2h2a2 2 0 002-2M8 5a2 2 0 012-2h2a2 2 0 012 2m0 0h2a2 2 0 012 2v3m2 4H10m0 0l3-3m-3 3l3 3" /></svg>
        Copy Memo & Finalize Sale
      </button>
    </div>
  `;

  overlay.appendChild(modal);
  document.body.appendChild(overlay);

  const dpiEl = document.getElementById("csvm-dpi");
  const mrcEl = document.getElementById("csvm-mrc");
  const pkgEl = document.getElementById("csvm-package");
  const voipEl = document.getElementById("csvm-voip");
  const extraCbs = document.querySelectorAll(".csvm-extra-cb");
  const previewEl = document.getElementById("csvm-preview");
  const confirmBtn = document.getElementById("csvm-confirm");

  if (uiData.prefilledDpi) dpiEl.value = uiData.prefilledDpi;

  const updateMemo = () => {
    const dpi = dpiEl.value.trim() || "[DPI ORDER #]";
    const mrc = mrcEl.value.trim() || "0.00";

    let pkg = pkgEl.value;
    if (voipEl.checked) pkg += " + VOIP";

    const selectedExtras = Array.from(extraCbs)
      .filter((cb) => cb.checked)
      .map((cb) => cb.value);
    const extrasStr =
      selectedExtras.length > 0 ? selectedExtras.join(", ") : "None";

    const cbr = uiData.cbr || lead.cbr || lead.phone || "[NO CONTACT NUMBER]";
    const btn = uiData.btn || lead.btn || lead.BTN || "[NO BTN]";
    const address =
      `${lead.address || ""} ${lead.city || ""} ${lead.state || ""} ${lead.zip || ""}`.trim() ||
      "[NO ADDRESS]";

    const memo = `Name: ${lead.name || "Unknown"}
Service Address: ${address}
Billing Telephone Number (BTN): ${btn}
Order Number: ${dpi}
==Order Details: RESI C2F MIGRATION==
Package: ${pkg}
Monthly Price: $${mrc}
Extras: ${extrasStr}
Best Contact Number: ${cbr}
Best Time of Day to Contact: 8AM-8PM
Method of Contact: PHONE CALL
For notes for tech, please see plant remarks.
CX WAS INFORMED OF REQUIRED DUE DATE RESPONSE.`;

    // 🚀 We build the short string here to send to SharePoint
    const shortMemo = `${pkg} | Extras: ${extrasStr} | MRC: $${mrc}`;

    previewEl.value = memo;

    if (/^\d{8}$/.test(dpiEl.value.trim())) {
      dpiEl.style.borderColor = "var(--green)";
      dpiEl.style.boxShadow = "0 0 12px var(--green-glow)";
    } else if (dpiEl.value.trim().length > 0) {
      dpiEl.style.borderColor = "var(--border)";
      dpiEl.style.boxShadow = "none";
    }

    return { memo, shortMemo, dpi: dpiEl.value.trim() };
  };

  dpiEl.addEventListener("input", updateMemo);
  mrcEl.addEventListener("input", updateMemo);
  pkgEl.addEventListener("change", updateMemo);
  voipEl.addEventListener("change", updateMemo);
  extraCbs.forEach((cb) => cb.addEventListener("change", updateMemo));

  updateMemo();

  document.getElementById("csvm-close").onmouseover = function () {
    this.style.color = "var(--red)";
  };
  document.getElementById("csvm-close").onmouseout = function () {
    this.style.color = "#94a3b8";
  };

  const closeIt = () => overlay.remove();
  document.getElementById("csvm-close").onclick = closeIt;
  document.getElementById("csvm-cancel").onclick = closeIt;

  confirmBtn.onclick = async () => {
    const { memo, shortMemo, dpi } = updateMemo();

    if (!/^\d{8}$/.test(dpi)) {
      dpiEl.style.borderColor = "var(--red)";
      dpiEl.style.boxShadow = "0 0 12px var(--red-dim)";
      UI.showToast("Please enter a valid 8-digit DPI Order Number.", "error");
      return;
    }

    try {
      await navigator.clipboard.writeText(memo);
      UI.showToast("Memo copied to clipboard!", "success");
    } catch (err) {
      console.warn("Clipboard failed, but sale continuing", err);
    }

    confirmBtn.disabled = true;
    confirmBtn.innerHTML = "Processing Sale...";

    setTimeout(() => {
      overlay.remove();
      // Pass the shortMemo via the payload
      agentSaveAll(leadId, true, {
        dpi,
        memoText: memo,
        shortMemoText: shortMemo,
      });
    }, 400);
  };
}

async function agentSaveAll(
  leadId,
  bypassSaleVerification = false,
  saleMemoData = null,
) {
  const user = State.currentUser;

  const lead = State.leads.find((l) => l.id === leadId);
  if (!lead) return;

  const newStatus = _stagedStatus || lead.status;

  const mrc = (document.getElementById("feed-mrc") || {}).value || "";
  const productsSelectEl = document.getElementById("feed-products");
  let products = "";
  if (
    productsSelectEl &&
    productsSelectEl.options.length > 0 &&
    productsSelectEl.selectedIndex !== -1
  ) {
    products = productsSelectEl.options[productsSelectEl.selectedIndex].value;
  }
  const newNote = (document.getElementById("feed-notes") || {}).value || "";
  const cbr = (document.getElementById("feed-cbr") || {}).value || "";
  const btn = (document.getElementById("feed-btn") || {}).value || "";
  const autoPayEl = document.querySelector(
    'input[name="feed-autopay"]:checked',
  );
  const autoPay = autoPayEl ? autoPayEl.value : "";
  const soldByEl = document.getElementById("feed-sold-by");
  const soldByName = soldByEl ? soldByEl.value : "";
  let rawCallbackDate =
    (document.getElementById("f-callback-date") || {}).value || "";

  if (newStatus === "New") {
    return UI.showToast("Please update the lead status from 'New'.", "warning");
  }

  if (!newNote.trim()) {
    const notesEl = document.getElementById("feed-notes");
    if (notesEl) {
      notesEl.style.transition = "border-color 0.3s, box-shadow 0.3s";
      notesEl.style.borderColor = "var(--red, #ef4444)";
      notesEl.style.boxShadow = "0 0 8px rgba(239, 68, 68, 0.4)";
      notesEl.focus();

      setTimeout(() => {
        notesEl.style.borderColor = "";
        notesEl.style.boxShadow = "";
      }, 2500);
    }
    return UI.showToast(
      "Please enter a note describing the interaction before saving!",
      "error",
    );
  }

  const soldStatus =
    typeof Config !== "undefined" && Config.soldStatus
      ? Config.soldStatus
      : "Sold";

  if (newStatus === soldStatus && !bypassSaleVerification) {
    if (!mrc) return UI.showToast("Enter MRC before finalizing", "error");
    if (btn.replace(/\D/g, "").length !== 10)
      return UI.showToast("Valid 10-digit BTN required", "error");

    openDpiVerificationModal(leadId, { btn, cbr, mrc, newNote });
    return;
  }

  const isTerminal = Config.terminalStatuses.includes(newStatus);
  if (!isTerminal) {
    if (!autoPay) return UI.showToast("Select AutoPay", "error");
    if (!mrc) return UI.showToast("Enter MRC", "error");
    if (btn.replace(/\D/g, "").length !== 10)
      return UI.showToast("Valid BTN required", "error");
  }

  // 🚀 SINGLE-LINE NOTE STAMPING
  let notes = lead.notes || "";
  if (newNote.trim()) {
    const today = new Date();
    const dateStamp =
      (today.getMonth() + 1).toString().padStart(2, "0") +
      "/" +
      today.getDate().toString().padStart(2, "0") +
      "/" +
      String(today.getFullYear()).slice(-2);
    const agentTag = user && user.name ? " - " + user.name : "";

    // Check if we need to prepend the short DPI string inline with the note
    let dpiPrefix = "";
    if (saleMemoData) {
      if (saleMemoData.shortMemoText) {
        dpiPrefix = `[DPI: ${saleMemoData.dpi} | ${saleMemoData.shortMemoText}] `;
      } else {
        dpiPrefix = `[DPI: ${saleMemoData.dpi}] `;
      }
    }
    const stamped = `${dpiPrefix}[${dateStamp}${agentTag}] ${newStatus} - ${newNote.replace(/\n/g, " ").trim()}`;
    notes = notes ? stamped + "\n" + notes : stamped;
  }

  let activityEmail = (user && user.email) || "";
  if (newStatus === soldStatus && soldByName) {
    const soldByContractor = State.contractors.find(
      (c) => c.name === soldByName,
    );
    activityEmail = soldByContractor
      ? soldByContractor.email || soldByName
      : activityEmail;
  }

  const todayDate = new Date().toISOString();

  // ==========================================
  // 🚀 1. BUILD BASE FIELDS
  // ==========================================
  const saveFields = {
    Status: newStatus,
    LastTouchedOn: todayDate,
    Notes: notes,
  };

  // ==========================================
  // ✏️ 2. THE NAME SPLITTER
  // Grab the edited name from drafts, split it, and push it to SharePoint
  // ==========================================
  const draft = State.drafts[leadId] || {};
  let finalCalculatedName = lead.name; // Keep local state accurate

  if (draft.name !== undefined && draft.name.trim() !== "") {
    const nameParts = draft.name.trim().split(" ");
    const parsedFirst = nameParts[0];
    const parsedLast = nameParts.slice(1).join(" ") || " "; // Fallback space if no last name

    saveFields["FirstName"] = parsedFirst;
    saveFields["LastName"] = parsedLast;

    // Update our local string so the Activity Log gets the fresh name
    finalCalculatedName = `${parsedFirst} ${parsedLast}`.trim();
  }

  // ==========================================
  // 3. APPEND METADATA
  // ==========================================
  if (mrc) saveFields["MonthlyRecurringCharge_x0028_MRC"] = mrc;
  if (products) saveFields["CurrentProducts"] = products;
  if (cbr) saveFields["CBR"] = cbr;
  if (btn) saveFields["BTN"] = btn;
  if (autoPay) saveFields["AutoPay"] = autoPay;

  saveFields["CallbackDateTime"] = rawCallbackDate
    ? new Date(rawCallbackDate).toISOString()
    : newStatus === "Pending Order"
      ? lead.callbackAt
      : null;

  if (newStatus === "TDM") {
    saveFields["Agent_x0020_Assigned"] = null;
  }

  setLoading(true);
  try {
    const logEntry = {
      LeadID: leadId,
      Title: finalCalculatedName || "Unknown Lead", // Use the fresh name!
      ActionType: "Status: " + newStatus,
      AgentEmail: activityEmail,
      Notes:
        notes +
        (newStatus === soldStatus && soldByName
          ? ` [Sold by ${soldByName}]`
          : ""),
    };

    await Graph.updateLead(leadId, saveFields);
    await Graph.logActivity(logEntry);

    window._sessionWorkedLeads = window._sessionWorkedLeads || new Map();
    window._sessionWorkedLeads.set(leadId, Date.now());

    State.activityLog.push({
      id: "local-" + Date.now(),
      leadId: leadId,
      leadName: finalCalculatedName || "Unknown Lead",
      agent: activityEmail,
      agentEmail: activityEmail,
      action: "Status: " + newStatus,
      notes: notes,
      timestamp: new Date().toISOString(),
    });

    // ==========================================
    // 💾 4. UPDATE LOCAL RAM
    // ==========================================
    lead.status = newStatus;
    lead.notes = notes;
    if (finalCalculatedName !== lead.name) {
      lead.name = finalCalculatedName;
      // Wipe the draft so it doesn't stick around next time the card loads
      delete State.drafts[leadId].name;
    }
    if (mrc) lead.currentMRC = mrc;
    if (products) lead.currentProducts = products;
    if (cbr) lead.cbr = cbr;
    if (btn) lead.btn = btn;
    if (autoPay) lead.autoPay = autoPay;
    lead.callbackAt = rawCallbackDate || null;

    lead.lastContacted = new Date().toISOString();

    Points.awardPoints(newStatus, leadId);

    if (newStatus === "TDM") {
      UI.showToast("TDM — lead returned to admin queue.", "info");
    } else {
      UI.showToast("Saved!", "success");
    }

    _stagedStatus = null;
    _leadSaved = true;

    const saveBtn = document.getElementById("feed-save-btn");
    if (saveBtn) {
      saveBtn.textContent = "Saved ✓";
      saveBtn.disabled = true;
      saveBtn.style.background = "var(--green, #10b981)";
      saveBtn.style.borderColor = "var(--green, #10b981)";
      saveBtn.style.cursor = "default";

      setTimeout(() => {
        saveBtn.textContent = "Save";
        saveBtn.disabled = false;
        saveBtn.style.background = "";
        saveBtn.style.borderColor = "";
        saveBtn.style.cursor = "pointer";
      }, 2000);
    }

    const nextRow = document.getElementById("feed-next-row");
    if (nextRow) {
      nextRow.style.display = "block";
      const nextBtn = nextRow.querySelector("button");
      if (nextBtn) {
        if (window._isWorkingCallback) {
          nextBtn.innerHTML = "Complete Callback ✓";
          nextBtn.classList.replace("btn-cyan", "btn-green");
          nextBtn.onclick = () => {
            window._isWorkingCallback = false;
            completeCallbackLead(leadId);
          };
        } else {
          nextBtn.onclick = () => advanceToNextLead();
        }
      }
    }

    if (Ticker && Ticker.update) Ticker.update();
  } catch (err) {
    console.error("Save Error:", err);
    UI.showToast("Failed to save: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

async function skipOutOfHoursLead(leadId) {
  const lead = State.leads.find((l) => l.id === leadId);
  if (!lead) return;

  // 1. Grab any data they managed to scrub/find
  const mrc = (document.getElementById("feed-mrc") || {}).value || "";
  const products = (document.getElementById("feed-products") || {}).value || "";
  const cbr = (document.getElementById("feed-cbr") || {}).value || "";
  const btn = (document.getElementById("feed-btn") || {}).value || "";
  const newNote = (document.getElementById("feed-notes") || {}).value || "";

  // Note Stamping
  let notes = lead.notes || "";
  if (newNote.trim()) {
    const today = new Date();
    const dateStamp =
      (today.getMonth() + 1).toString().padStart(2, "0") +
      "/" +
      today.getDate().toString().padStart(2, "0") +
      "/" +
      String(today.getFullYear()).slice(-2);
    const stamped = `[${dateStamp} - Skipped] Out of Hours Scrub - ${newNote.trim()}`;
    notes = notes ? stamped + "\n" + notes : stamped;
  }

  // 2. Setup the "Stealth" Payload
  // Notice we DO NOT change the Status, and we DO NOT update LastContacted.
  //const todayDate = new Date().toISOString().split("T")[0];
  const saveFields = {
    //LastTouchedOn: todayDate, // Resets the recycle clock so they keep it!
    Notes: notes,
  };

  if (mrc) saveFields["MonthlyRecurringCharge_x0028_MRC"] = mrc;
  if (products) saveFields["CurrentProducts"] = products;
  if (cbr) saveFields["CBR"] = cbr;
  if (btn) saveFields["BTN"] = btn;

  setLoading(true);
  try {
    // 3. Save silently to SharePoint
    await Graph.updateLead(leadId, saveFields);

    // 4. Update Local RAM
    lead.notes = notes;
    if (mrc) lead.currentMRC = mrc;
    if (products) lead.currentProducts = products;
    if (cbr) lead.cbr = cbr;
    if (btn) lead.btn = btn;

    UI.showToast("Data scrubbed and lead skipped for later!", "info");

    // 5. Move to the next lead without burning this one
    advanceToNextLead();
  } catch (err) {
    console.error("Skip Error:", err);
    UI.showToast("Failed to skip: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

function advanceToNextLead() {
  const currentLead = window._myLeads[_currentFeedIndex];

  if (currentLead) {
    let isDismissedCallback = false;

    if (currentLead.callbackAt) {
      // 1. Initialize the memory bank just in case
      if (!window._skippedSessionLeads) window._skippedSessionLeads = [];

      // 2. Prevent duplicates and memorize the dismiss
      if (!window._skippedSessionLeads.includes(currentLead.id)) {
        window._skippedSessionLeads.push(currentLead.id);
        sessionStorage.setItem(
          "_skippedSessionLeads",
          JSON.stringify(window._skippedSessionLeads),
        );
        // 🚀 THE FIX: Keep the date stamp perfectly in sync!
        sessionStorage.setItem(
          "_skippedSessionDate",
          new Date().toDateString(),
        );
      }
      isDismissedCallback = true;
    }

    const isTerminal = Config.terminalStatuses.includes(currentLead.status);
    const isExhausted = currentLead.status === "3rd Contact";
    const inCoolOff = Graph.isInCoolOff(currentLead);

    // 🛑 THE FIX: Did the agent literally JUST click the save button on this lead?
    const justWorked =
      window._sessionWorkedLeads &&
      window._sessionWorkedLeads.has(currentLead.id);

    // 3. Only increment the index if the lead is DEFINITELY staying in the active queue!
    if (
      !isTerminal &&
      !isExhausted &&
      !inCoolOff &&
      !isDismissedCallback &&
      !justWorked
    ) {
      _currentFeedIndex++;
    }
  }

  _leadSaved = false;
  renderMyLeads();
}

// ============================================================
//  ASSIGN LEADS (Admin only)
// ============================================================
async function renderAssignLeads() {
  if (!isAdmin()) {
    navigate("myleads");
    return;
  }

  // 🚀 DOUBLE-TAP 1: The Lightweight Delta Sync on Page Load
  UI.showToast("Syncing live queue...", "info");
  setLoading(true);
  try {
    const leadsSyncDate = localStorage.getItem("RaimakLeadsLastSyncDate");
    State.leads = await Graph.getLeads(leadsSyncDate, State.leads);
  } catch (err) {
    console.error("Sync failed:", err);
  }
  setLoading(false);

  const { leads, contractors } = State;
  const unassigned = leads.filter(function (l) {
    const isValidLead = l && l.id && (l.name || l.phone || l.BTN || l.btn);
    const isAvailable =
      !l.assignedTo && !Config.terminalStatuses.includes(l.status);
    return isValidLead && isAvailable;
  });

  const agentCounts = {};
  contractors.forEach((c) => (agentCounts[c.name] = 0));
  leads.forEach((l) => {
    if (
      l.assignedTo &&
      !Config.terminalStatuses.includes(l.status) &&
      agentCounts[l.assignedTo] !== undefined
    ) {
      agentCounts[l.assignedTo]++;
    }
  });

  // ==========================================
  // 🧠 BATCH CLUSTERER
  // ==========================================
  const batches = [];
  let currentBatch = null;
  let legacyCount = 0;

  const sortedForBatches = [...unassigned].sort((a, b) => {
    return (
      (b.createdAt ? new Date(b.createdAt).getTime() : 0) -
      (a.createdAt ? new Date(a.createdAt).getTime() : 0)
    );
  });

  sortedForBatches.forEach((l) => {
    if (!l.createdAt) {
      l._batchId = "legacy";
      legacyCount++;
      return;
    }
    const lTime = new Date(l.createdAt).getTime();
    if (!currentBatch) {
      currentBatch = { time: lTime, count: 1 };
      batches.push(currentBatch);
    } else {
      const diffMinutes = Math.abs(currentBatch.time - lTime) / 60000;
      if (diffMinutes <= 30) {
        currentBatch.count++;
      } else {
        currentBatch = { time: lTime, count: 1 };
        batches.push(currentBatch);
      }
    }
    l._batchId = currentBatch.time.toString();
  });

  const batchOptionsHTML = batches
    .map((b) => {
      const d = new Date(b.time);
      return `<option value="${b.time}">${d.getMonth() + 1}/${d.getDate()} @ ${d.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" })} (${b.count} leads)</option>`;
    })
    .join("");

  const legacyHTML =
    legacyCount > 0
      ? `<option value="legacy">Legacy / Unknown Date (${legacyCount} leads)</option>`
      : "";

  // ==========================================
  // 🎨 THE NEW LAYOUT RESTRUCTURE
  // ==========================================
  document.getElementById("main-content").innerHTML = `
    <div class="view-header" style="margin-bottom: 16px;">
      <div>
        <h1 class="view-title">Assign Leads</h1>
        <span class="view-subtitle">// ${unassigned.length} total unassigned</span>
      </div>
      <div style="display:flex;gap:8px">
        <button class="btn-cyan" onclick="navigate('drip')">Drip Feed Mode</button>
        <button class="btn-primary" onclick="autoAssignLeads()">Auto-Assign Evenly</button>
      </div>
    </div>

    <div style="display:flex; gap:10px; align-items:center; flex-wrap:wrap; margin-bottom: 24px;">
      <select id="bulk-batch-select" class="form-input" style="width: 160px;">
        <option value="all">Any Batch</option>
        ${batchOptionsHTML}
        ${legacyHTML}
      </select>

      <select id="bulk-type-select" class="form-input" style="width: 120px;"><option value="all">Any Type</option></select>
      <select id="bulk-state-select" class="form-input" style="width: 120px;"><option value="all">Any State</option></select>
      
      <select id="bulk-sort-select" class="form-input" style="width: 150px;">
        <option value="newest">Sort: Newest First</option>
        <option value="least_worked">Sort: Least Worked</option>
        <option value="most_worked">Sort: Most Worked</option>
      </select>

      <label style="display:flex; align-items:center; gap:6px; font-size:13px; color:#0D1B3E; cursor:pointer; margin-left:8px;">
        <input type="checkbox" id="bulk-unworked-check" style="cursor:pointer; width:15px; height:15px;"> Unworked Only
      </label>

      <!-- 🚀 NEW: Unworked & Scrubbed Checkbox -->
      <label style="display:flex; align-items:center; gap:6px; font-size:13px; color:#0D1B3E; cursor:pointer; margin-left:8px;">
        <input type="checkbox" id="bulk-unworked-scrubbed-check" style="cursor:pointer; width:15px; height:15px;"> Unworked (Scrubbed)
      </label>

      <label style="display:flex; align-items:center; gap:6px; font-size:13px; color:#0D1B3E; cursor:pointer; margin-left:8px;">
        <input type="checkbox" id="bulk-worked-check" style="cursor:pointer; width:15px; height:15px;"> Worked At Least Once
      </label>

      <button id="assign-reset-filters" class="btn-ghost" style="padding: 6px; margin-left: auto;" title="Reset Filters">
        <svg width="18" height="18" fill="none" viewBox="0 0 24 24" stroke="#64748B" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M4 4v5h.582m15.356 2A8.001 8.001 0 004.582 9m0 0H9m11 11v-5h-.581m0 0a8.003 8.003 0 01-15.357-2m15.357 2H15" /></svg>
      </button>
    </div>

    <div style="margin-bottom: 28px; padding: 0 4px;">
      <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px;">
        <h2 style="font-size: 13px; font-weight: 700; color: #64748B; text-transform: uppercase; letter-spacing: 0.5px; margin: 0;">Pipeline Insights</h2>
        <select id="insights-selector" class="form-input" style="width: 220px; padding: 6px 12px; height: auto; font-size: 13px;"></select>
      </div>
      <div style="height: 220px; width: 100%;">
        <canvas id="insights-canvas"></canvas>
      </div>
    </div>

    <div class="card" style="margin-bottom:24px;border-color:#2563B0">
      <div class="card-header" style="background:#EEF4FB; padding: 12px 20px;">
        <h2 class="card-title" style="color:#0D1B3E; font-size: 14px;">Bulk Assign Filtered Leads</h2>
      </div>
      <div style="padding:16px 20px; display:flex; gap:16px; align-items:center; flex-wrap:wrap;">
        
        <select id="bulk-agent-select" class="form-input" style="min-width: 220px;">
          <option value="">Select Agent...</option>
          ${contractors.map((c) => `<option value="${escHtml(c.name)}">${escHtml(c.name)} (${agentCounts[c.name]} assigned)</option>`).join("")}
        </select>

        <span id="agent-readiness-badge" style="display:none; align-items:center; padding: 4px 10px; border-radius: 6px; font-size: 13px; font-weight: 700; transition: all 0.2s ease; white-space: nowrap;"></span>
        
        <span id="agent-last-batch-badge" style="display:none; align-items:center; padding: 4px 10px; border-radius: 6px; font-size: 12px; font-weight: 600; color: #475569; background: #F1F5F9; white-space: nowrap; border: 1px solid #CBD5E1;"></span>
        
        <span id="agent-recommendation-badge" style="display:none; align-items:center; padding: 4px 10px; border-radius: 6px; font-size: 12px; font-weight: 700; color: #0369A1; background: #E0F2FE; white-space: nowrap; border: 1px solid #7DD3FC;"></span>

        <div style="display:flex; align-items:center; gap:12px; margin-left: auto;">
          <input type="number" id="bulk-agent-qty" class="form-input" min="1" max="${unassigned.length}" placeholder="Qty" style="width: 90px;">
          <span id="bulk-type-count" style="font-size: 13px; color: #6B85B0; white-space: nowrap;">of ${unassigned.length} available</span>
          <button class="btn-primary" onclick="bulkAssignToSelectedAgent()">Assign Leads</button>
        </div>
      </div>
    </div>

    <div class="card">
      <div class="card-header" style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px;">
        <div>
          <h2 class="card-title">Unassigned Leads Preview</h2>
          <span class="card-meta" id="table-meta-count">Loading...</span>
        </div>
        <div style="display:flex; gap:8px; align-items:center;">
          <button id="btn-prev-page" class="btn-secondary" style="padding: 4px 10px;">&larr; Prev</button>
          <span id="page-indicator" style="font-family:var(--font-mono); font-size: 13px; font-weight: 600; color: #0D1B3E;">Page 1</span>
          <button id="btn-next-page" class="btn-secondary" style="padding: 4px 10px;">Next &rarr;</button>
        </div>
      </div>
      
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr><th>Name</th><th>Type</th><th>BTN</th><th>State</th><th style="text-align: right;">Assign To</th></tr></thead>
          <tbody id="assign-tbody"></tbody>
        </table>
      </div>
    </div>
  `;

  // 3. Internal Pointers
  let currentPage = 1;
  const itemsPerPage = 25;
  const unworkedCheck = document.getElementById("bulk-unworked-check");
  const unworkedScrubbedCheck = document.getElementById(
    "bulk-unworked-scrubbed-check",
  );
  const workedCheck = document.getElementById("bulk-worked-check");
  const typeSelect = document.getElementById("bulk-type-select");
  const stateSelect = document.getElementById("bulk-state-select");
  const batchSelect = document.getElementById("bulk-batch-select");
  const sortSelect = document.getElementById("bulk-sort-select");
  const qtyInput = document.getElementById("bulk-agent-qty");
  const countDisplay = document.getElementById("bulk-type-count");
  const resetFiltersBtn = document.getElementById("assign-reset-filters");

  // ==========================================
  // 🧠 CASCADING DROPDOWNS
  // ==========================================
  function updateDynamicDropdowns() {
    const selectedBatch = batchSelect ? batchSelect.value : "all";
    const currentType = typeSelect ? typeSelect.value : "all";
    const currentState = stateSelect ? stateSelect.value : "all";

    const batchLeads = unassigned.filter(
      (l) => selectedBatch === "all" || l._batchId === selectedBatch,
    );

    const availableTypes = [
      ...new Set(
        batchLeads.map((l) => (l.leadType || "").trim()).filter(Boolean),
      ),
    ].sort();
    const availableStates = [
      ...new Set(
        batchLeads
          .map((l) => (l.state || "").trim().toUpperCase())
          .filter(Boolean),
      ),
    ].sort();

    if (typeSelect) {
      typeSelect.innerHTML =
        `<option value="all">Any Type</option>` +
        availableTypes
          .map((t) => `<option value="${escHtml(t)}">${escHtml(t)}</option>`)
          .join("");
      typeSelect.value = availableTypes.includes(currentType)
        ? currentType
        : "all";
    }

    if (stateSelect) {
      stateSelect.innerHTML =
        `<option value="all">Any State</option>` +
        availableStates
          .map((s) => `<option value="${escHtml(s)}">${escHtml(s)}</option>`)
          .join("");
      stateSelect.value = availableStates.includes(currentState)
        ? currentState
        : "all";
    }
  }

  // ==========================================
  // 🧠 TABLE RENDERING & MATH
  // ==========================================
  function updateTableAndMath() {
    const selectedType = typeSelect ? typeSelect.value : "all";
    const selectedState = stateSelect ? stateSelect.value : "all";
    const selectedBatch = batchSelect ? batchSelect.value : "all";
    const selectedSort = sortSelect ? sortSelect.value : "newest";
    const workFilters = {
      requireUnworked: unworkedCheck ? unworkedCheck.checked : false,
      requireUnworkedScrubbed: unworkedScrubbedCheck
        ? unworkedScrubbedCheck.checked
        : false,
      requireWorked: workedCheck ? workedCheck.checked : false,
    };

    const filteredLeads = unassigned.filter(function (l) {
      if (!passesAssignWorkFilter(l, workFilters)) return false;

      return (
        (selectedType === "all" ||
          (l.leadType &&
            l.leadType.toLowerCase() === selectedType.toLowerCase())) &&
        (selectedState === "all" ||
          (l.state && l.state.toUpperCase() === selectedState.toUpperCase())) &&
        (selectedBatch === "all" || l._batchId === selectedBatch)
      );
    });

    filteredLeads.sort((a, b) => {
      const countA = parseLeadWorkHistory(a).realAgentCount;
      const countB = parseLeadWorkHistory(b).realAgentCount;

      if (selectedSort === "least_worked")
        return (
          countA - countB ||
          new Date(b.createdAt || 0) - new Date(a.createdAt || 0)
        );
      if (selectedSort === "most_worked")
        return (
          countB - countA ||
          new Date(b.createdAt || 0) - new Date(a.createdAt || 0)
        );
      return new Date(b.createdAt || 0) - new Date(a.createdAt || 0);
    });

    const total = filteredLeads.length;
    if (countDisplay) countDisplay.textContent = `of ${total} available`;
    if (qtyInput) {
      qtyInput.max = total;
      if (parseInt(qtyInput.value, 10) > total) qtyInput.value = total;
    }

    const totalPages = Math.max(1, Math.ceil(total / itemsPerPage));
    if (currentPage > totalPages) currentPage = totalPages;
    if (currentPage < 1) currentPage = 1;

    document.getElementById("page-indicator").textContent =
      `Page ${currentPage} of ${totalPages}`;
    document.getElementById("table-meta-count").textContent =
      `Showing ${total} leads matching filters`;

    document.getElementById("btn-prev-page").disabled = currentPage === 1;
    document.getElementById("btn-prev-page").style.opacity =
      currentPage === 1 ? "0.4" : "1";
    document.getElementById("btn-next-page").disabled =
      currentPage === totalPages;
    document.getElementById("btn-next-page").style.opacity =
      currentPage === totalPages ? "0.4" : "1";

    const startIndex = (currentPage - 1) * itemsPerPage;
    const displayLeads = filteredLeads.slice(
      startIndex,
      startIndex + itemsPerPage,
    );

    const tbody = document.getElementById("assign-tbody");
    if (displayLeads.length === 0) {
      tbody.innerHTML = `<tr><td colspan="5" class="empty-state">No unassigned leads match these filters!</td></tr>`;
    } else {
      tbody.innerHTML = displayLeads
        .map(function (lead) {
          const { hasScrubbed, realAgents, realAgentCount } =
            parseLeadWorkHistory(lead);

          const scrubBadge = hasScrubbed
            ? `<span style="font-size:10px; background:#ecfdf5; color:#047857; border:1px solid #a7f3d0; padding:2px 6px; border-radius:4px; margin-left:6px; font-weight:600;">🧽 Scrubbed</span>`
            : "";

          const prevBadge =
            realAgentCount > 0
              ? `<span title="${escHtml(realAgents.join(", "))}" style="font-size:10px; background:#f1f5f9; color:#64748b; padding:2px 6px; border-radius:4px; margin-left:6px; font-weight:600; cursor:help;">↺ ${realAgentCount} prev agent${realAgentCount === 1 ? "" : "s"}</span>`
              : "";

          return `
        <tr>
          <td>
            <div style="display:flex; align-items:center; flex-wrap:wrap;">
              <span class="lead-name">${escHtml(lead.name)}</span>${scrubBadge}${prevBadge}
            </div>
          </td>
          <td>${lead.leadType ? `<span class="lead-type-badge lead-type-${(lead.leadType || "").toLowerCase()}">${escHtml(lead.leadType)}</span>` : "—"}</td>
          <td class="td-mono">${escHtml(lead.BTN || lead.btn || lead.phone || "—")}</td>
          <td>
            <span style="background: rgba(13, 27, 62, 0.08); color: #0d1b3e; padding: 4px 8px; border-radius: 4px; font-weight: 700; font-size: 11px; letter-spacing: 0.5px;">
              ${escHtml((lead.state || "—").toUpperCase())}
            </span>
          </td>
          <td>
            <div class="assign-select-row" style="display:flex; gap:6px; align-items:center; justify-content: flex-end;">
              <select class="filter-select assign-select" id="assign-${lead.id}">
                <option value="">Select agent</option>
                ${contractors.map((c) => `<option value="${escHtml(c.name)}">${escHtml(c.name)} (${agentCounts[c.name]} assigned)</option>`).join("")}
              </select>
              <button class="btn-primary" style="padding:6px 14px;font-size:12px" onclick="assignLead('${lead.id}')">Assign</button>
            </div>
          </td>
        </tr>`;
        })
        .join("");
    }

    PipelineInsights.updateLive(
      "insights-selector",
      "insights-canvas",
      filteredLeads,
    );
  }

  PipelineInsights.init(
    "insights-selector",
    "insights-canvas",
    unassigned,
    false,
  );

  // 6. Attach Event Listeners
  const triggers = [
    unworkedCheck,
    unworkedScrubbedCheck,
    workedCheck,
    typeSelect,
    stateSelect,
    sortSelect,
  ];
  triggers.forEach(
    (el) =>
      el &&
      el.addEventListener("change", () => {
        currentPage = 1;
        updateTableAndMath();
      }),
  );

  // 🚀 AGENT READINESS & LAST ASSIGNED LISTENER (Synced 1:1 with renderMyLeads)
  const agentSelect = document.getElementById("bulk-agent-select");
  const readinessBadge = document.getElementById("agent-readiness-badge");
  const lastBatchBadge = document.getElementById("agent-last-batch-badge");
  const recBadge = document.getElementById("agent-recommendation-badge");

  if (agentSelect) {
    agentSelect.addEventListener("change", (e) => {
      const selectedAgent = e.target.value;

      if (!selectedAgent) {
        if (readinessBadge) readinessBadge.style.display = "none";
        if (lastBatchBadge) lastBatchBadge.style.display = "none";
        if (recBadge) recBadge.style.display = "none";
        return;
      }

      const norm = (str) =>
        (str || "").toLowerCase().replace(/\s+/g, " ").trim();
      const targetName = norm(selectedAgent);
      const contractorObj = contractors.find(
        (c) => norm(c.name) === targetName,
      );
      const targetEmail = contractorObj ? norm(contractorObj.email) : "";

      const belongsToAgent = (lead) => {
        const assigned = norm(lead.assignedTo);
        if (!assigned) return false;
        return (
          assigned === targetName || (targetEmail && assigned === targetEmail)
        );
      };

      // --- Readiness Calculator ---
      if (readinessBadge) {
        let unworkedCount = 0;
        let callbackCount = 0;
        let outOfHoursCount = 0;
        const flaggedLeads = [];

        const now = new Date();
        const todayMidnight = new Date(now);
        todayMidnight.setHours(0, 0, 0, 0);
        const tzHourCache = {};

        State.leads.forEach((lead) => {
          // 1. Agent Match (normalized name OR email)
          if (!belongsToAgent(lead)) return;

          // 2. Terminal Status
          const status = (lead.status || "New").trim();
          if (Config.terminalStatuses.includes(status)) return;

          // 2.5 🛑 3rd Contact Eviction (matches renderMyLeads)
          if (status === "3rd Contact") return;

          // 2.6 Recycle Flag
          if (lead.flags?.includes("needs_recycle")) return;

          // 3. Callback Math (MUST run BEFORE Cool-Off Shield!)
          let waitingForDate = false;
          let isDueCallback = false;

          if (lead.callbackAt) {
            const scheduledDate = new Date(lead.callbackAt);
            if (!isNaN(scheduledDate.getTime())) {
              scheduledDate.setHours(0, 0, 0, 0);

              if (status === "Pending Order") {
                if (todayMidnight <= scheduledDate) waitingForDate = true;
              } else {
                if (todayMidnight < scheduledDate) waitingForDate = true;
              }

              if (!waitingForDate) isDueCallback = true;
            }
          }

          if (waitingForDate) return;

          // 4. Cool-Off Shield (Due Callbacks bypass cool-off, matching renderMyLeads)
          const inCoolOff = Graph.isInCoolOff(lead);
          const passedCoolOff = isDueCallback ? true : !inCoolOff;
          if (!passedCoolOff) return;

          // 5. Timezone Shield (8 AM - 8 PM local)
          let isAwake = true;
          if (lead.state) {
            const stateKey = lead.state.toUpperCase().trim();
            let tz = "America/New_York";
            if (
              typeof stateTimezones !== "undefined" &&
              stateTimezones[stateKey]
            ) {
              tz = stateTimezones[stateKey];
            }

            if (tzHourCache[tz] === undefined) {
              try {
                tzHourCache[tz] = parseInt(
                  new Intl.DateTimeFormat("en-US", {
                    hour: "numeric",
                    hourCycle: "h23",
                    timeZone: tz,
                  }).format(now),
                  10,
                );
              } catch (err) {
                console.warn("Timezone calculation failed for tz:", tz);
                tzHourCache[tz] = 12;
              }
            }

            const localHour = tzHourCache[tz];
            isAwake = localHour >= 8 && localHour < 20;
          }

          if (!isAwake) {
            outOfHoursCount++;
          } else if (isDueCallback) {
            callbackCount++;
            flaggedLeads.push({
              id: lead.id,
              name: lead.name,
              status,
              bucket: "Callback",
              callbackAt: lead.callbackAt,
              lastContacted: lead.lastContacted || "—",
            });
          } else {
            unworkedCount++;
            flaggedLeads.push({
              id: lead.id,
              name: lead.name,
              status,
              bucket: "Unworked",
              callbackAt: "—",
              lastContacted: lead.lastContacted || "—",
            });
          }
        });

        // Quick DevTools audit hook
        window._readinessAudit = { agent: selectedAgent, flaggedLeads };
        if (flaggedLeads.length > 0) {
          console.groupCollapsed(
            `🔍 Readiness Audit: ${selectedAgent} (${flaggedLeads.length} active)`,
          );
          console.table(flaggedLeads);
          console.groupEnd();
        }

        readinessBadge.style.display = "inline-flex";
        const workableActive = unworkedCount + callbackCount;

        if (workableActive === 0) {
          readinessBadge.textContent =
            outOfHoursCount > 0
              ? `🟢 Ready for Leads (${outOfHoursCount} Out of Hours)`
              : "🟢 Ready for Leads";
          readinessBadge.style.backgroundColor = "rgba(16, 185, 129, 0.15)";
          readinessBadge.style.color = "#059669";
        } else {
          const details = [];
          if (unworkedCount > 0) details.push(`${unworkedCount} Unworked`);
          if (callbackCount > 0)
            details.push(
              `${callbackCount} Callback${callbackCount !== 1 ? "s" : ""}`,
            );
          if (outOfHoursCount > 0)
            details.push(`${outOfHoursCount} Out of Hours`);

          readinessBadge.textContent = `🔴 Not Ready (${details.join(", ")})`;
          readinessBadge.style.backgroundColor = "rgba(244, 63, 94, 0.15)";
          readinessBadge.style.color = "#E11D48";
        }
      }

      // --- Last Batch Calculator & Alternate Lead Recommendation ---
      if (lastBatchBadge) {
        const assignedLeadsWithTime = State.leads.filter(
          (l) => belongsToAgent(l) && l.lastAssigned,
        );

        if (assignedLeadsWithTime.length > 0) {
          assignedLeadsWithTime.sort(
            (a, b) =>
              new Date(b.lastAssigned).getTime() -
              new Date(a.lastAssigned).getTime(),
          );

          const newestTime = new Date(
            assignedLeadsWithTime[0].lastAssigned,
          ).getTime();
          const typeCounts = {};

          for (const l of assignedLeadsWithTime) {
            const lTime = new Date(l.lastAssigned).getTime();
            if (newestTime - lTime <= 180000) {
              const t = l.leadType || "Leads";
              typeCounts[t] = (typeCounts[t] || 0) + 1;
            } else {
              break;
            }
          }

          const breakdown = Object.keys(typeCounts)
            .sort((a, b) => typeCounts[b] - typeCounts[a])
            .map((type) => `${typeCounts[type]} ${type}`)
            .join(", ");

          lastBatchBadge.textContent = `Last assigned ${breakdown}`;
          lastBatchBadge.style.display = "inline-flex";

          if (recBadge) {
            let broadbandCount = 0;
            let voiceCount = 0;

            for (const [type, count] of Object.entries(typeCounts)) {
              if (type === "OFS" || type === "MLR") {
                broadbandCount += count;
              } else if (type === "D2D TDM" || type === "D2D OFS") {
                voiceCount += count;
              }
            }

            if (voiceCount > broadbandCount) {
              recBadge.textContent = "💡 Recommend: MLR/OFS";
              recBadge.style.display = "inline-flex";
            } else if (broadbandCount > voiceCount) {
              recBadge.textContent = "💡 Recommend: D2D TDM/D2D OFS";
              recBadge.style.display = "inline-flex";
            } else {
              recBadge.style.display = "none";
            }
          }
        } else {
          lastBatchBadge.style.display = "none";
          if (recBadge) recBadge.style.display = "none";
        }
      }
    });
  }

  if (batchSelect) {
    batchSelect.addEventListener("change", () => {
      updateDynamicDropdowns();
      currentPage = 1;
      updateTableAndMath();
    });
  }

  if (resetFiltersBtn) {
    resetFiltersBtn.addEventListener("click", () => {
      if (batchSelect) batchSelect.value = "all";
      if (typeSelect) typeSelect.value = "all";
      if (stateSelect) stateSelect.value = "all";
      if (sortSelect) sortSelect.value = "newest";
      if (unworkedCheck) unworkedCheck.checked = false;
      if (unworkedScrubbedCheck) unworkedScrubbedCheck.checked = false;
      if (workedCheck) workedCheck.checked = false;

      currentPage = 1;
      updateDynamicDropdowns();
      updateTableAndMath();
    });
  }

  document.getElementById("btn-prev-page").addEventListener("click", () => {
    if (currentPage > 1) {
      currentPage--;
      updateTableAndMath();
    }
  });
  document.getElementById("btn-next-page").addEventListener("click", () => {
    currentPage++;
    updateTableAndMath();
  });

  // 7. Initial Draw
  updateDynamicDropdowns();
  updateTableAndMath();
}

function parseLeadWorkHistory(lead) {
  const tokens = (lead.previousAgents || "")
    .split(",")
    .map((a) => a.trim())
    .filter(Boolean);

  const isScrubToken = (t) => t.toLowerCase().includes("scrub");
  const hasScrubbed = tokens.some(isScrubToken);
  const realAgents = tokens.filter((t) => !isScrubToken(t));

  return {
    hasScrubbed,
    realAgents,
    realAgentCount: realAgents.length,
    hasRealAgent: realAgents.length > 0,
  };
}

function passesAssignWorkFilter(
  lead,
  { requireUnworked, requireUnworkedScrubbed, requireWorked },
) {
  if (!requireUnworked && !requireUnworkedScrubbed && !requireWorked) {
    return true;
  }

  const { hasScrubbed, hasRealAgent } = parseLeadWorkHistory(lead);

  const matchesUnworkedRaw = !hasRealAgent && !hasScrubbed;
  const matchesUnworkedScrubbed = !hasRealAgent && hasScrubbed;
  const matchesWorked = hasRealAgent;

  return (
    (requireUnworked && matchesUnworkedRaw) ||
    (requireUnworkedScrubbed && matchesUnworkedScrubbed) ||
    (requireWorked && matchesWorked)
  );
}

/**
 * Helper: Checks if a lead type is reserved for D2D agents
 */
function isD2DLeadType(leadType) {
  const type = (leadType || "").trim().toUpperCase();
  return type === "D2D TDM" || type === "D2D OFS";
}

/**
 * Helper: Checks if an agent belongs to the Sales Center roster
 * (Anyone NOT matching this list is automatically treated as D2D)
 */
function canAgentWorkLeadType(agentIdentifier, leadType) {
  if (!agentIdentifier) return false;
  const target = String(agentIdentifier).trim().toLowerCase();

  // Bulletproof helper: strips spaces on both sides and checks name + email
  const isInList = (list) => {
    if (!list || !Array.isArray(list)) return false;

    // 1. Direct match against config items (with .trim() added!)
    if (list.some((item) => String(item).trim().toLowerCase() === target)) {
      return true;
    }

    // 2. Lookup contractor by Name OR Email in State.contractors
    const contractor = (State.contractors || []).find((c) => {
      const cName = c.name ? String(c.name).trim().toLowerCase() : "";
      const cEmail = c.email ? String(c.email).trim().toLowerCase() : "";
      return cName === target || cEmail === target;
    });

    if (contractor && contractor.email) {
      const cleanContractorEmail = String(contractor.email)
        .trim()
        .toLowerCase();
      return list.some(
        (item) => String(item).trim().toLowerCase() === cleanContractorEmail,
      );
    }

    return false;
  };

  // 1. VIP Universal Bypass
  if (isInList(Config.universalAgents)) {
    return true;
  }

  // 2. Identify the lead queue
  const type = (leadType || "").trim().toUpperCase();
  const isD2DLead = type === "D2D TDM" || type === "D2D OFS";

  // 3. Check Sales Center Roster
  const isSalesCenter = isInList(Config.salesCenterAgents);

  // 🕵️ DEBUG LOG: Uncomment this line if an agent is still having trouble!
  // console.log(`[Routing Check] Agent: "${target}" | Sales Center? ${isSalesCenter} | Target Type: "${type}"`);

  return isSalesCenter ? !isD2DLead : isD2DLead;
}
async function assignLead(leadId) {
  const select = document.getElementById("assign-" + leadId);
  const agent = select && select.value;
  if (!agent) {
    UI.showToast("Please select an agent.", "error");
    return;
  }
  if (!Graph.canAgentTakeLead(agent, State.leads)) {
    UI.showToast(agent + " is at the lead limit.", "error");
    return;
  }
  const lead = State.leads.find(function (l) {
    return l.id === leadId;
  });
  setLoading(true);
  try {
    await Graph.assignAgent(leadId, agent);
    await Graph.logActivity({
      LeadID: leadId,
      Title: lead ? lead.name : "",
      ActionType: "Assigned",
      AgentEmail: (State.currentUser && State.currentUser.email) || "",
      Notes:
        "Assigned by " +
        ((State.currentUser && State.currentUser.name) || "Admin"),
    });
    UI.showToast("Assigned to " + agent, "success");
    await loadAllData();
    renderAssignLeads();
  } catch (err) {
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

async function bulkAssignToSelectedAgent() {
  // 1. Grab all WYSIWYG dropdown & checkbox filters from the UI
  const agentSelect = document.getElementById("bulk-agent-select");
  const agentName = agentSelect ? agentSelect.value : "";

  const qtyInput = document.getElementById("bulk-agent-qty");
  const qty = qtyInput ? parseInt(qtyInput.value, 10) : 0;

  const typeSelect = document.getElementById("bulk-type-select");
  const selectedType = typeSelect ? typeSelect.value : "all";

  const stateSelect = document.getElementById("bulk-state-select");
  const selectedState = stateSelect ? stateSelect.value : "all";

  const batchSelect = document.getElementById("bulk-batch-select");
  const selectedBatch = batchSelect ? batchSelect.value : "all";

  const sortSelect = document.getElementById("bulk-sort-select");
  const selectedSort = sortSelect ? sortSelect.value : "newest";

  const unworkedCheck = document.getElementById("bulk-unworked-check");
  const unworkedScrubbedCheck = document.getElementById(
    "bulk-unworked-scrubbed-check",
  );
  const workedCheck = document.getElementById("bulk-worked-check");

  const workFilters = {
    requireUnworked: unworkedCheck ? unworkedCheck.checked : false,
    requireUnworkedScrubbed: unworkedScrubbedCheck
      ? unworkedScrubbedCheck.checked
      : false,
    requireWorked: workedCheck ? workedCheck.checked : false,
  };

  if (!agentName) {
    UI.showToast("Please select an agent first.", "warning");
    return;
  }
  if (!qty || qty <= 0) {
    UI.showToast("Please enter a valid number of leads.", "warning");
    return;
  }

  // 🚀 DOUBLE-TAP 2: The Point of No Return Delta Sync
  UI.showToast("Verifying lead availability...", "info");
  setLoading(true);
  try {
    const leadsSyncDate = localStorage.getItem("RaimakLeadsLastSyncDate");
    State.leads = await Graph.getLeads(leadsSyncDate, State.leads);
  } catch (err) {
    console.warn("Pre-assign sync failed, proceeding with local cache:", err);
  }
  setLoading(false);

  // ==========================================
  // 🛡️ EARLY ROUTING VALIDATION
  // ==========================================
  if (
    selectedType !== "all" &&
    !canAgentWorkLeadType(agentName, selectedType)
  ) {
    UI.showToast(
      `🚫 Routing Error: ${agentName} is not authorized to work ${selectedType} leads based on queue rules.`,
      "error",
    );
    return;
  }

  // 2. Get the base unassigned pool (Using fresh data from the sync)
  const unassigned = State.leads.filter(function (l) {
    const isValidLead = l && l.id && (l.name || l.phone || l.BTN || l.btn);
    const isAvailable =
      !l.assignedTo && !Config.terminalStatuses.includes(l.status);
    return isValidLead && isAvailable;
  });

  // 3. Filter using exact WYSIWYG rules + Smart Routing Bouncer
  const validLeads = unassigned.filter(function (l) {
    const typeMatch =
      selectedType === "all" ||
      (l.leadType && l.leadType.toLowerCase() === selectedType.toLowerCase());
    const stateMatch =
      selectedState === "all" ||
      (l.state && l.state.toUpperCase() === selectedState.toUpperCase());
    const batchMatch = selectedBatch === "all" || l._batchId === selectedBatch;

    const passesWorkFilter = passesAssignWorkFilter(l, workFilters);

    // Make sure the selected agent hasn't worked this lead before
    const prevAgents = (l.previousAgents || "").toLowerCase();
    const agentMatch = !prevAgents.includes(agentName.toLowerCase());

    // 🛡️ ONE-LINE ROUTING CHECK:
    const routingMatch = canAgentWorkLeadType(agentName, l.leadType);

    return (
      typeMatch &&
      stateMatch &&
      batchMatch &&
      passesWorkFilter &&
      agentMatch &&
      routingMatch
    );
  });

  // 4. SORT USING THE EXACT SAME RULES AS THE TABLE PREVIEW 🚀
  validLeads.sort((a, b) => {
    const countA = parseLeadWorkHistory(a).realAgentCount;
    const countB = parseLeadWorkHistory(b).realAgentCount;

    if (selectedSort === "least_worked") {
      return (
        countA - countB ||
        new Date(b.createdAt || 0) - new Date(a.createdAt || 0)
      );
    } else if (selectedSort === "most_worked") {
      return (
        countB - countA ||
        new Date(b.createdAt || 0) - new Date(a.createdAt || 0)
      );
    } else {
      return new Date(b.createdAt || 0) - new Date(a.createdAt || 0);
    }
  });

  const stateLabel = selectedState === "all" ? "" : `${selectedState} `;
  const typeLabel = selectedType === "all" ? "leads" : `${selectedType} leads`;
  const combinedLabel = `${stateLabel}${typeLabel}`.trim();

  // 5. Validation Checks
  if (validLeads.length === 0) {
    UI.showToast(
      `${agentName} has no eligible ${combinedLabel} left to work with these filters!`,
      "warning",
    );
    return;
  }

  if (qty > validLeads.length) {
    UI.showToast(
      `Only ${validLeads.length} eligible ${combinedLabel} available for ${agentName} (others restricted by rules).`,
      "warning",
    );
    return;
  }

  // 6. Slice from the newly sorted top!
  const leadsToAssign = validLeads.slice(0, qty);

  setLoading(true);
  try {
    const assignmentTimestamp = new Date().toISOString();

    await Promise.all(
      leadsToAssign.map(async (lead) => {
        await Graph.updateLead(lead.id, {
          Agent_x0020_Assigned: agentName,
          LastAssigned: assignmentTimestamp,
        });

        lead.assignedTo = agentName;
        lead.lastAssigned = assignmentTimestamp;
      }),
    );

    UI.showToast(
      `Successfully assigned ${qty} ${combinedLabel} to ${agentName}!`,
      "success",
    );

    renderAssignLeads();
  } catch (err) {
    console.error("Bulk Assign Error:", err);
    UI.showToast("Failed to assign leads: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

// ============================================================
// CALLBACKS
// ============================================================
function renderCallBacks() {
  const mainContent = document.getElementById("main-content");
  mainContent.innerHTML = "";

  // 1. Setup Template
  const template = document.getElementById("tmpl-callbacks-page");
  const clone = template.content.cloneNode(true);
  const wrap = clone.getElementById("callbacks-list-wrap");

  // 2. Identify the current agent
  const userName = ((State.currentUser && State.currentUser.name) || "")
    .toLowerCase()
    .trim();
  const userEmail = ((State.currentUser && State.currentUser.email) || "")
    .toLowerCase()
    .trim();

  const contractor = (State.contractors || []).find((c) => {
    return (
      (c.email || "").toLowerCase().trim() === userEmail ||
      (c.name || "").toLowerCase().trim() === userName
    );
  });

  const agentName = contractor
    ? contractor.name.toLowerCase().trim()
    : userName;

  // 3. Filter the master database
  const callbacks = (State.leads || []).filter((l) => {
    const assigned = (l.assignedTo || "")
      .toLowerCase()
      .replace(/\s+/g, " ")
      .trim();

    const isAssignedToMe =
      assigned &&
      (assigned === agentName.replace(/\s+/g, " ") ||
        assigned === userName.replace(/\s+/g, " ") ||
        assigned === userEmail.replace(/\s+/g, " "));

    const isTerminal =
      l.status === "TDM" || l.status === (Config.soldStatus || "Sold");

    return isAssignedToMe && !isTerminal && l.callbackAt;
  });

  // 4. Sort chronologically
  callbacks.sort((a, b) => {
    const dateA = new Date(a.callbackAt);
    if (a.status === "Pending Order") dateA.setDate(dateA.getDate() + 1);

    const dateB = new Date(b.callbackAt);
    if (b.status === "Pending Order") dateB.setDate(dateB.getDate() + 1);

    return dateA - dateB;
  });

  // 5. Handle the Empty State
  if (callbacks.length === 0) {
    wrap.innerHTML = `
      <div class="card">
        <div class="animate-fade-up cb-empty-state">
          <div class="cb-empty-icon">📅</div>
          <h3 class="cb-empty-title">Pipeline Clear</h3>
          <p class="cb-empty-text">You have no upcoming callbacks or installations scheduled.</p>
        </div>
      </div>
    `;
  } else {
    // 6. Build the Table using CSS Classes inside a Glass Card
    // 🚀 THE FIX: The outer .card has NO animation so the glass renders instantly.
    // The inner .table-wrap gets the animation to slide the data in cleanly!
    let html = `
      <div class="card">
        <div class="card-header animate-fade-up">
          <h2 class="card-title">Scheduled Action Items</h2>
          <span class="card-meta">${callbacks.length} pending</span>
        </div>
        <div class="table-wrap cb-table-wrap animate-fade-up" style="animation-delay: 0.1s;">
          <table class="data-table cb-table">
            <thead>
              <tr>
                <th>Scheduled For</th>
                <th>Customer Info</th>
                <th>Status</th>
                <th class="cb-align-right">Action</th>
              </tr>
            </thead>
            <tbody>
    `;

    const today = new Date();
    today.setHours(0, 0, 0, 0);

    callbacks.forEach((l, index) => {
      const actionDate = new Date(l.callbackAt);
      const isInstall = l.status === "Pending Order";

      if (isInstall) {
        actionDate.setDate(actionDate.getDate() + 1);
      }

      const actionMidnight = new Date(actionDate);
      actionMidnight.setHours(0, 0, 0, 0);

      let dateStatusClass = "cb-date-normal";
      let badgeHtml = "";

      if (actionMidnight < today) {
        dateStatusClass = "cb-date-overdue";
        badgeHtml = `<span class="cb-badge cb-badge-overdue">OVERDUE</span>`;
      } else if (actionMidnight.getTime() === today.getTime()) {
        dateStatusClass = "cb-date-today";
        badgeHtml = `<span class="cb-badge cb-badge-today">TODAY</span>`;
      }

      const dateStrFull = actionDate.toLocaleDateString([], {
        weekday: "short",
        month: "short",
        day: "numeric",
      });
      const dateStrShort = actionDate.toLocaleDateString([], {
        month: "numeric",
        day: "numeric",
      });

      const timeStr = actionDate.toLocaleTimeString([], {
        hour: "numeric",
        minute: "2-digit",
      });

      const installDateStr = new Date(l.callbackAt).toLocaleDateString([], {
        month: "short",
        day: "numeric",
      });
      const typeStrFull = isInstall
        ? `Install Check (Installed ${installDateStr})`
        : "Scheduled Call";
      const typeStrShort = isInstall ? `Install Check` : "Scheduled Call";

      const statusCls = `status-${(l.status || "")
        .toLowerCase()
        .replace(/\s+/g, "-")
        .replace(/[^a-z0-9-]/g, "")}`;

      html += `
        <tr class="animate-row-fade lead-row" style="animation-delay: ${index * 0.05 + 0.2}s;">
          
          <td class="${dateStatusClass}">
            <div class="cb-date-primary">
              <span class="cb-date-full">${dateStrFull} @ ${timeStr}</span>
              <span class="cb-date-short">${dateStrShort} @ ${timeStr}</span>
              ${badgeHtml}
            </div>
            <div class="cb-date-full cb-type-sub">${typeStrFull}</div>
            <div class="cb-date-short cb-type-sub">${typeStrShort}</div>
          </td>
          
          <td>
            <div class="cb-customer-name">${escHtml(l.name || "Unknown")}</div>
            <div class="cb-customer-phone">📞 ${escHtml(l.cbr || "No Phone Number")}</div>
          </td>
          
          <td>
            <span class="status-badge ${statusCls}">${l.status}</span>
          </td>
          
          <td class="cb-cell-actions">
            <div class="cb-actions">
              <button class="btn-secondary cb-action-btn" onclick="viewCallbackLead('${l.id}')">
                View
              </button>
              <button class="btn-primary cb-action-btn" onclick="workCallbackLead('${l.id}')">
                Work
              </button>
            </div>
          </td>
          
        </tr>
      `;
    });

    html += `</tbody></table></div></div>`;
    wrap.innerHTML = html;
  }

  mainContent.appendChild(clone);
}

function viewCallbackLead(leadId) {
  const targetLead = State.leads.find((l) => l.id === leadId);
  if (!targetLead) return;

  const currentQueue = window._myLeads || [];
  const filteredQueue = currentQueue.filter((l) => l.id !== leadId);
  window._myLeads = [targetLead, ...filteredQueue];

  window._forceShowLead = true;
  window._currentFeedIndex = 0;

  // NEW: Make sure the app knows we are just viewing
  window._isWorkingCallback = false;

  navigate("myleads");
}

function workCallbackLead(leadId) {
  const targetLead = State.leads.find((l) => l.id === leadId);
  if (!targetLead) return;
  const currentQueue = window._myLeads || [];
  const filteredQueue = currentQueue.filter((l) => l.id !== leadId);
  window._myLeads = [targetLead, ...filteredQueue];

  window._forceShowLead = true;
  window._currentFeedIndex = 0;

  // NEW: Tell the app to intercept the "Next Lead" button
  window._isWorkingCallback = true;

  navigate("myleads");
}

function completeCallbackLead(leadId) {
  const targetLead = State.leads.find((l) => l.id === leadId);

  if (targetLead) {
    // 1. NOW we wipe the date since the interaction is over
    targetLead.callbackAt = null;

    // 2. Secretly update SharePoint in the background
    if (window.Graph && Graph.updateLead) {
      Graph.updateLead(leadId, { CallbackDateTime: null }).catch((err) =>
        console.error("Failed to clear callback", err),
      );
    }
  }

  // 3. Reset all our bypass flags so the Bouncer wakes back up
  window._isWorkingCallback = false;
  window._forceShowLead = false;
  updateBadges();
  // 4. Send them back to their pipeline
  navigate("callbacks");
}
// ============================================================
//  LEADS VIEW (Admin only)
// ============================================================
function renderLeads() {
  if (!isAdmin()) {
    navigate("myleads");
    return;
  }

  // 1. Security & Data Prep
  State.selectedLeads.clear();
  const contractors = State.contractors.map((c) => c.name);

  // ==========================================
  // 🧠 THE BATCH CLUSTERER
  // ==========================================
  const batches = [];
  let currentBatch = null;
  let legacyCount = 0;

  const sortedForBatches = [...State.leads].sort((a, b) => {
    const timeA = a.createdAt ? new Date(a.createdAt).getTime() : 0;
    const timeB = b.createdAt ? new Date(b.createdAt).getTime() : 0;
    return timeB - timeA;
  });

  sortedForBatches.forEach((l) => {
    // 🚀 CACHE THE HEAVY MATH ONCE ON LOAD
    l._time = l.createdAt ? new Date(l.createdAt).getTime() : 0;
    l._prevCount = l.previousAgents
      ? l.previousAgents.split(",").filter((x) => x.trim()).length
      : 0;

    if (!l.createdAt) {
      l._batchId = "legacy";
      legacyCount++;
      return;
    }

    const lTime = new Date(l.createdAt).getTime();

    if (!currentBatch) {
      currentBatch = { time: lTime, count: 1 };
      batches.push(currentBatch);
    } else {
      const diffMinutes = Math.abs(currentBatch.time - lTime) / 60000;
      if (diffMinutes <= 30) {
        currentBatch.count++;
      } else {
        currentBatch = { time: lTime, count: 1 };
        batches.push(currentBatch);
      }
    }
    l._batchId = currentBatch.time.toString();
  });

  const uniqueStates = [
    ...new Set(
      State.leads
        .map((l) => (l.state || "").trim().toUpperCase())
        .filter(Boolean),
    ),
  ].sort();

  // 2. Setup Template
  const mainContent = document.getElementById("main-content");
  mainContent.innerHTML = "";

  const template = document.getElementById("tmpl-all-leads");
  const clone = template.content.cloneNode(true);

  // 3. Header
  clone.getElementById("leads-subtitle").textContent =
    `// ${State.leads.length} total`;

  // ==========================================
  // 🚀 4. CSV IMPORTER WIRING
  // ==========================================
  const importBtn = clone.getElementById("importLeadsBtn");
  const fileInput = clone.getElementById("leadFileInput");

  if (importBtn && fileInput) {
    importBtn.onclick = () => {
      const overlay = document.createElement("div");
      overlay.style.cssText =
        "position:fixed; top:0; left:0; width:100vw; height:100vh; background:rgba(13, 27, 62, 0.6); z-index:9999; display:flex; align-items:center; justify-content:center; backdrop-filter: blur(3px);";

      const modal = document.createElement("div");
      modal.style.cssText =
        "background:#fff; padding:24px; border-radius:12px; width:320px; box-shadow:0 10px 25px rgba(0,0,0,0.2); display:flex; flex-direction:column; gap:16px;";

      modal.innerHTML = `
        <div>
          <h3 style="margin:0 0 4px 0; font-size:18px; color:#0D1B3E;">Upload Leads</h3>
          <p style="margin:0; font-size:13px; color:#666;">What type of leads are in this file?</p>
        </div>
        <select id="tempLeadType" class="filter-select" style="width:100%; padding:10px; border-radius:6px;">
          <option value="OFS">OFS Leads</option>
          <option value="MLR">MLR Leads</option>
          <option value="Forced">Forced Leads</option>
          <!-- 🚀 NEW D2D PRE-SCRUBBED TYPES -->
          <option value="D2D TDM">D2D TDM</option>
          <option value="D2D OFS">D2D OFS</option>
        </select>
        <div style="display:flex; justify-content:flex-end; gap:10px; margin-top:8px;">
          <button id="cancelTypeBtn" class="btn-ghost" style="padding:8px 16px;">Cancel</button>
          <button id="confirmTypeBtn" class="btn-primary" style="padding:8px 16px;">Choose File</button>
        </div>
      `;

      overlay.appendChild(modal);
      document.body.appendChild(overlay);

      document.getElementById("cancelTypeBtn").onclick = () => overlay.remove();
      document.getElementById("confirmTypeBtn").onclick = () => {
        const selectedType = document.getElementById("tempLeadType").value;
        fileInput.dataset.leadType = selectedType;
        overlay.remove();
        fileInput.click();
      };
    };

    fileInput.addEventListener("change", handleFileSelect, false);
  }

  // ==========================================
  // 5. Populate Bulk Bar Dropdowns
  // ==========================================
  const bulkAssignSelect = clone.getElementById("bulk-assign-select");

  const unassignOption = document.createElement("option");
  unassignOption.value = "";
  unassignOption.textContent = "-- Unassign Leads --";
  unassignOption.style.fontStyle = "italic";
  unassignOption.style.color = "#64748b";
  bulkAssignSelect.appendChild(unassignOption);

  contractors.forEach((c) => {
    const option = document.createElement("option");
    option.value = c;
    option.textContent = c;
    bulkAssignSelect.appendChild(option);
  });

  const bulkTypeSelect = clone.getElementById("bulk-type-select");
  Config.leadTypes.forEach((t) => {
    const option = document.createElement("option");
    option.value = t;
    option.textContent = t;
    bulkTypeSelect.appendChild(option);
  });

  // ==========================================
  // 6. Populate Filters & Dynamic Injection
  // ==========================================
  const searchInput = clone.getElementById("opt-search-input");
  if (searchInput) searchInput.value = State.filters.search || "";

  const statusFilter = clone.getElementById("opt-filter-status");
  Config.leadStatuses.forEach((s) => {
    const option = document.createElement("option");
    option.value = s;
    option.textContent = s;
    if (State.filters.status === s) option.selected = true;
    statusFilter.appendChild(option);
  });

  const agentFilter = clone.getElementById("opt-filter-agent");
  contractors.forEach((c) => {
    const option = document.createElement("option");
    option.value = c;
    option.textContent = c;
    if (State.filters.assignedTo === c) option.selected = true;
    agentFilter.appendChild(option);
  });

  if (agentFilter && agentFilter.parentNode) {
    const batchOptionsHTML = batches
      .map((b) => {
        const d = new Date(b.time);
        const dateStr = `${d.getMonth() + 1}/${d.getDate()}`;
        const timeStr = d.toLocaleTimeString([], {
          hour: "2-digit",
          minute: "2-digit",
        });
        return `<option value="${b.time}">${dateStr} @ ${timeStr} (${b.count})</option>`;
      })
      .join("");

    const legacyHTML =
      legacyCount > 0
        ? `<option value="legacy">Legacy (${legacyCount})</option>`
        : "";
    const stateOptionsHTML = uniqueStates
      .map((s) => `<option value="${s}">${s}</option>`)
      .join("");
    const typeOptionsHTML = (Config.leadTypes || [])
      .map((t) => `<option value="${t}">${t}</option>`)
      .join("");

    agentFilter.parentNode.insertAdjacentHTML(
      "beforeend",
      `
      <select id="filter-batch" class="filter-select">
        <option value="all">Any Batch</option>
        ${batchOptionsHTML}
        ${legacyHTML}
      </select>
      <select id="filter-type" class="filter-select">
        <option value="all">Any Type</option>
        ${typeOptionsHTML}
      </select>
      <select id="filter-state" class="filter-select">
        <option value="all">Any State</option>
        ${stateOptionsHTML}
      </select>
      <select id="filter-sort" class="filter-select">
        <option value="newest">Sort: Newest First</option>
        <option value="least_worked">Sort: Least Worked</option>
        <option value="most_worked">Sort: Most Worked</option>
      </select>
      
      <button id="leads-reset-filters" class="btn-ghost" style="padding: 6px; margin-left: 4px;" title="Reset Filters">
        <svg width="18" height="18" fill="none" viewBox="0 0 24 24" stroke="#64748B" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M4 4v5h.582m15.356 2A8.001 8.001 0 004.582 9m0 0H9m11 11v-5h-.581m0 0a8.003 8.003 0 01-15.357-2m15.357 2H15" /></svg>
      </button>

      <button id="leads-delete-batch" class="btn-ghost" style="padding: 6px; color: #ef4444;" title="Delete Selected Batch">
        <svg width="18" height="18" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16" /></svg>
      </button>
    `,
    );
  }

  const batchFilter = clone.querySelector("#filter-batch");
  const stateFilter = clone.querySelector("#filter-state");
  const typeFilter = clone.querySelector("#filter-type");
  const sortFilter = clone.querySelector("#filter-sort");
  const resetFiltersBtn = clone.querySelector("#leads-reset-filters");
  const deleteBatchBtn = clone.querySelector("#leads-delete-batch");

  if (batchFilter && State.filters.batch)
    batchFilter.value = State.filters.batch;
  if (stateFilter && State.filters.state)
    stateFilter.value = State.filters.state;
  if (typeFilter && State.filters.type) typeFilter.value = State.filters.type;
  if (sortFilter && State.filters.sort) sortFilter.value = State.filters.sort;

  // ==========================================
  // 🗑️ THE DELETE BATCH WORKFLOW (WYSIWYG VERSION)
  // ==========================================
  if (deleteBatchBtn) {
    deleteBatchBtn.addEventListener("click", () => {
      const selectedBatch = batchFilter ? batchFilter.value : "all";

      if (selectedBatch === "all") {
        alert(
          "Please select a specific upload batch from the 'Any Batch' dropdown first.",
        );
        return;
      }

      let baseLeads =
        typeof getFilteredLeads === "function"
          ? getFilteredLeads()
          : State.leads;

      const selectedState = stateFilter ? stateFilter.value : "all";
      const selectedType = typeFilter ? typeFilter.value : "all";

      const leadsToDelete = baseLeads.filter((l) => {
        const batchMatch = l._batchId === selectedBatch;
        const stateMatch =
          selectedState === "all" ||
          (l.state && l.state.toUpperCase() === selectedState.toUpperCase());
        const typeMatch =
          selectedType === "all" ||
          (l.leadType &&
            l.leadType.toLowerCase() === selectedType.toLowerCase());

        return batchMatch && stateMatch && typeMatch;
      });

      if (leadsToDelete.length === 0) {
        alert("No leads match your current filters within this batch.");
        return;
      }

      const overlay = document.createElement("div");
      overlay.style.cssText =
        "position:fixed; top:0; left:0; width:100vw; height:100vh; background:rgba(13, 27, 62, 0.6); z-index:9999; display:flex; align-items:center; justify-content:center; backdrop-filter: blur(3px);";

      const modal = document.createElement("div");
      modal.style.cssText =
        "background:#fff; padding:24px; border-radius:12px; width:380px; box-shadow:0 10px 25px rgba(0,0,0,0.2); display:flex; flex-direction:column; gap:16px; color:#0D1B3E;";

      modal.innerHTML = `
        <div>
          <h3 style="margin:0 0 4px 0; font-size:18px; color:#ef4444;">⚠️ Delete Filtered Leads?</h3>
          <p style="margin:0; font-size:13px; color:#64748b; line-height: 1.5;">You are about to permanently remove <strong>${leadsToDelete.length} filtered leads</strong> from this cluster. This will tag them as Deleted in SharePoint.</p>
        </div>
        <div style="display:flex; justify-content:flex-end; gap:10px; margin-top:8px;">
          <button id="cancelBatchDelBtn" class="btn-ghost" style="padding:8px 16px;">Cancel</button>
          <button id="confirmBatchDelBtn" style="padding:8px 16px; background:#ef4444; color:#fff; border:none; border-radius:6px; cursor:pointer; font-weight:600; display:flex; align-items:center; gap:6px;">
            <svg width="16" height="16" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M19 7l-.867 12.142A2 2 0 0116.138 21H7.862a2 2 0 01-1.995-1.858L5 7m5 4v6m4-6v6m1-10V4a1 1 0 00-1-1h-4a1 1 0 00-1 1v3M4 7h16" /></svg>
            Wipe Leads
          </button>
        </div>
      `;

      overlay.appendChild(modal);
      document.body.appendChild(overlay);

      document.getElementById("cancelBatchDelBtn").onclick = () =>
        overlay.remove();

      document.getElementById("confirmBatchDelBtn").onclick = async () => {
        const confirmBtn = document.getElementById("confirmBatchDelBtn");
        confirmBtn.innerHTML = `<span>Deleting...</span>`;
        confirmBtn.style.opacity = "0.7";
        confirmBtn.disabled = true;

        const idsToDelete = leadsToDelete.map((l) => l.id);

        try {
          const updatePromises = idsToDelete.map(async (id) => {
            try {
              await Graph.updateLead(id, { Status: "Deleted" });
              return { id: id, success: true };
            } catch (err) {
              console.error(`Failed to delete lead: ${id}`, err);
              return { id: id, success: false };
            }
          });

          const results = await Promise.all(updatePromises);
          const successfulIds = results
            .filter((res) => res.success === true)
            .map((res) => res.id);
          const failedCount = results.length - successfulIds.length;

          State.leads = State.leads.filter(
            (l) => !successfulIds.includes(l.id),
          );

          for (const id of successfulIds) {
            await LocalDB.deleteItem("leads", id);
          }

          State.filters.batch = "all";
          overlay.remove();
          renderLeads();

          if (failedCount > 0) {
            alert(
              `Batch complete, but ${failedCount} leads failed to delete. They will remain on your screen.`,
            );
          }
        } catch (error) {
          console.error("Catastrophic batch failure:", error);
          alert(
            "Network error: Could not process the batch. Check the console.",
          );
          confirmBtn.innerHTML = `Wipe Leads`;
          confirmBtn.style.opacity = "1";
          confirmBtn.disabled = false;
        }
      };
    });
  }

  // ==========================================
  // 📊 PIPELINE INSIGHTS INJECTION
  // ==========================================
  const tableWrap = clone.getElementById("opt-leads-table-wrap");

  if (tableWrap) {
    const insightsContainer = document.createElement("div");
    insightsContainer.style.cssText = "margin-bottom: 28px; padding: 0 4px;";
    insightsContainer.innerHTML = `
      <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 12px;">
        <h2 style="font-size: 13px; font-weight: 700; color: #64748B; text-transform: uppercase; letter-spacing: 0.5px; margin: 0;">Pipeline Insights</h2>
        <select id="insights-selector-main" class="form-input" style="width: 220px; padding: 6px 12px; height: auto; font-size: 13px;"></select>
      </div>
      <div style="height: 220px; width: 100%;">
        <canvas id="insights-canvas-main"></canvas>
      </div>
    `;
    tableWrap.parentNode.insertBefore(insightsContainer, tableWrap);
  }

  // ==========================================
  // 🧠 CASCADING DROPDOWNS
  // ==========================================
  function updateDynamicDropdowns() {
    const selectedBatch = batchFilter ? batchFilter.value : "all";
    const currentState = stateFilter ? stateFilter.value : "all";

    const batchLeads = State.leads.filter(
      (l) => selectedBatch === "all" || l._batchId === selectedBatch,
    );
    const availableStates = [
      ...new Set(
        batchLeads
          .map((l) => (l.state || "").trim().toUpperCase())
          .filter(Boolean),
      ),
    ].sort();

    if (stateFilter) {
      stateFilter.innerHTML =
        `<option value="all">Any State</option>` +
        availableStates
          .map((s) => `<option value="${escHtml(s)}">${escHtml(s)}</option>`)
          .join("");
      stateFilter.value = availableStates.includes(currentState)
        ? currentState
        : "all";
    }
  }

  // ==========================================
  // 7. THE SMART PAGINATION RENDERER
  // ==========================================
  let currentPage = 1;
  const itemsPerPage = 50;

  const paginationWrap = document.createElement("div");
  paginationWrap.style.cssText =
    "display:flex; gap:6px; align-items:center; justify-content:flex-end; padding: 12px 0; margin-top: 8px;";
  paginationWrap.innerHTML = `
    <button id="leads-prev-page" class="btn-secondary" style="padding: 6px 12px; font-size:13px;">&larr; Prev</button>
    <span id="leads-page-indicator" style="font-family:var(--font-mono); font-size:13px; font-weight:600; color:#0D1B3E; min-width: 80px; text-align: center;">Pg 1</span>
    <button id="leads-next-page" class="btn-secondary" style="padding: 6px 12px; font-size:13px;">Next &rarr;</button>
  `;

  if (tableWrap) {
    tableWrap.parentNode.insertBefore(paginationWrap, tableWrap.nextSibling);
  }

  const prevBtn = paginationWrap.querySelector("#leads-prev-page");
  const nextBtn = paginationWrap.querySelector("#leads-next-page");
  const pageIndicator = paginationWrap.querySelector("#leads-page-indicator");

  function updateTable() {
    // START WITH GLOBAL FILTERED LEADS (May or may not include Address search)
    let filtered =
      typeof getFilteredLeads === "function" ? getFilteredLeads() : State.leads;

    // 🚀 NEW: FALLBACK ADDRESS SEARCH
    // If the user typed a search term, make absolutely sure we filter by Address here
    // just in case the global getFilteredLeads() misses it.
    const searchTerm = (State.filters.search || "").trim().toLowerCase();
    if (searchTerm) {
      filtered = State.leads.filter((l) => {
        const nameMatch = l.name && l.name.toLowerCase().includes(searchTerm);
        const addressMatch =
          l.address && l.address.toLowerCase().includes(searchTerm);
        const btnMatch =
          l.btn && String(l.btn).toLowerCase().includes(searchTerm);

        // Also manually enforce the current Status and Agent filters
        // to mimic getFilteredLeads() perfectly
        const statusMatch =
          State.filters.status === "all" || l.status === State.filters.status;
        const agentMatch =
          State.filters.assignedTo === "all" ||
          l.assignedTo === State.filters.assignedTo;

        return (
          (nameMatch || addressMatch || btnMatch) && statusMatch && agentMatch
        );
      });
    }

    const selectedBatch = batchFilter ? batchFilter.value : "all";
    const selectedState = stateFilter ? stateFilter.value : "all";
    const selectedType = typeFilter ? typeFilter.value : "all";
    const selectedSort = sortFilter ? sortFilter.value : "newest";

    filtered = filtered.filter((l) => {
      const batchMatch =
        selectedBatch === "all" || l._batchId === selectedBatch;
      const stateMatch =
        selectedState === "all" ||
        (l.state && l.state.toUpperCase() === selectedState.toUpperCase());
      const typeMatch =
        selectedType === "all" ||
        (l.leadType && l.leadType.toLowerCase() === selectedType.toLowerCase());

      return batchMatch && stateMatch && typeMatch;
    });

    // 🚀 BLAZING FAST SORT (Uses the cached variables)
    filtered.sort((a, b) => {
      if (selectedSort === "least_worked") {
        return a._prevCount - b._prevCount || b._time - a._time;
      } else if (selectedSort === "most_worked") {
        return b._prevCount - a._prevCount || b._time - a._time;
      } else {
        return b._time - a._time;
      }
    });

    const total = filtered.length;
    const totalPages = Math.max(1, Math.ceil(total / itemsPerPage));

    if (currentPage > totalPages) currentPage = totalPages;
    if (currentPage < 1) currentPage = 1;

    if (pageIndicator)
      pageIndicator.textContent = `Pg ${currentPage} / ${totalPages}`;

    if (prevBtn) {
      prevBtn.disabled = currentPage === 1;
      prevBtn.style.opacity = currentPage === 1 ? "0.4" : "1";
    }
    if (nextBtn) {
      nextBtn.disabled = currentPage === totalPages;
      nextBtn.style.opacity = currentPage === totalPages ? "0.4" : "1";
    }

    const startIndex = (currentPage - 1) * itemsPerPage;
    const displayLeads = filtered.slice(startIndex, startIndex + itemsPerPage);

    if (tableWrap) {
      tableWrap.replaceChildren(renderLeadsTable(displayLeads));
    }
    // 🚀 NON-BLOCKING CHART RENDER: Paints the table instantly, calculates chart math next frame
    setTimeout(() => {
      PipelineInsights.updateLive(
        "insights-selector-main",
        "insights-canvas-main",
        filtered,
      );
    }, 0);
  }

  if (prevBtn)
    prevBtn.addEventListener("click", () => {
      if (currentPage > 1) {
        currentPage--;
        updateTable();
      }
    });
  if (nextBtn)
    nextBtn.addEventListener("click", () => {
      currentPage++;
      updateTable();
    });

  const handleFilterChange = (e) => {
    // 1. Instantly save the filter selections to state
    State.filters.search = searchInput ? searchInput.value : "";
    State.filters.status = statusFilter ? statusFilter.value : "all";
    State.filters.assignedTo = agentFilter ? agentFilter.value : "all";
    State.filters.batch = batchFilter ? batchFilter.value : "all";
    State.filters.state = stateFilter ? stateFilter.value : "all";
    State.filters.type = typeFilter ? typeFilter.value : "all";
    State.filters.sort = sortFilter ? sortFilter.value : "newest";

    currentPage = 1;

    // If the Batch filter changed, update the cascading options instantly
    if (e && e.target === batchFilter) {
      updateDynamicDropdowns();
    }

    // 🚀 THE PERFORMANCE FIX: Defer the table calculation to the next CPU cycle.
    // This allows the dropdown menu to visually close smoothly before processing data.
    requestAnimationFrame(() => {
      setTimeout(() => {
        updateTable();
      }, 0);
    });
  };

  if (searchInput) {
    let searchTimeout;
    searchInput.addEventListener("input", (e) => {
      clearTimeout(searchTimeout);
      searchTimeout = setTimeout(() => {
        handleFilterChange(e);
      }, 300); // Waits 300ms after the last keystroke before updating
    });
  }
  if (statusFilter) statusFilter.addEventListener("change", handleFilterChange);
  if (agentFilter) agentFilter.addEventListener("change", handleFilterChange);
  if (batchFilter) batchFilter.addEventListener("change", handleFilterChange);
  if (stateFilter) stateFilter.addEventListener("change", handleFilterChange);
  if (typeFilter) typeFilter.addEventListener("change", handleFilterChange);
  if (sortFilter) sortFilter.addEventListener("change", handleFilterChange);

  // 🚀 THE RESET LISTENER (Resets all inputs AND the global State object)
  if (resetFiltersBtn) {
    resetFiltersBtn.addEventListener("click", () => {
      if (searchInput) searchInput.value = "";
      if (statusFilter) statusFilter.value = "all";
      if (agentFilter) agentFilter.value = "all";
      if (batchFilter) batchFilter.value = "all";
      if (typeFilter) typeFilter.value = "all";
      if (stateFilter) stateFilter.value = "all";
      if (sortFilter) sortFilter.value = "newest";

      State.filters.search = "";
      State.filters.status = "all";
      State.filters.assignedTo = "all";
      State.filters.batch = "all";
      State.filters.type = "all";
      State.filters.state = "all";
      State.filters.sort = "newest";

      currentPage = 1;
      updateDynamicDropdowns();
      updateTable();
    });
  }

  updateDynamicDropdowns();

  mainContent.appendChild(clone);

  PipelineInsights.init(
    "insights-selector-main",
    "insights-canvas-main",
    State.leads,
    true,
  );

  updateTable();
}

function toggleLeadSelect(id, checked) {
  if (checked) {
    State.selectedLeads.add(id);
  } else {
    State.selectedLeads.delete(id);
  }
  updateBulkBar();
}

function toggleSelectAll(checked) {
  const checkboxes = document.querySelectorAll(".lead-checkbox");
  checkboxes.forEach(function (cb) {
    cb.checked = checked;
    if (checked) {
      State.selectedLeads.add(cb.dataset.id);
    } else {
      State.selectedLeads.delete(cb.dataset.id);
    }
  });
  updateBulkBar();
}

function updateBulkBar() {
  const bar = document.getElementById("bulk-bar");
  const count = document.getElementById("bulk-count");
  const n = State.selectedLeads.size;
  if (!bar) return;
  bar.style.display = n > 0 ? "flex" : "none";
  if (count)
    count.textContent = n + " lead" + (n !== 1 ? "s" : "") + " selected";
  const allCbs = document.querySelectorAll(".lead-checkbox");
  const selAll = document.getElementById("select-all-cb");
  if (selAll && allCbs.length) {
    selAll.indeterminate = n > 0 && n < allCbs.length;
    selAll.checked = n === allCbs.length;
  }
}

function clearSelection() {
  State.selectedLeads.clear();
  document.querySelectorAll(".lead-checkbox").forEach(function (cb) {
    cb.checked = false;
  });
  const selAll = document.getElementById("select-all-cb");
  if (selAll) {
    selAll.checked = false;
    selAll.indeterminate = false;
  }
  updateBulkBar();
}

async function bulkDelete() {
  const ids = Array.from(State.selectedLeads);
  if (!ids.length) return;
  if (
    !confirm(
      "Permanently delete " +
        ids.length +
        " lead" +
        (ids.length !== 1 ? "s" : "") +
        "? This cannot be undone.",
    )
  )
    return;
  setLoading(true);
  try {
    for (var i = 0; i < ids.length; i++) {
      await Graph.deleteLead(ids[i]);
    }
    UI.showToast(
      "Deleted " + ids.length + " lead" + (ids.length !== 1 ? "s" : ""),
      "success",
    );
    State.selectedLeads.clear();
    await loadAllData();
    renderLeads();
  } catch (err) {
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

async function bulkAssign() {
  const ids = Array.from(State.selectedLeads);
  const agentSelect = document.getElementById("bulk-assign-select");

  // Safely grab the value. If the dropdown is missing, it falls back to undefined.
  const agent = agentSelect ? agentSelect.value : undefined;

  if (!ids.length) {
    UI.showToast("Please select at least one lead first.", "warning");
    return;
  }

  // 🛡️ THE BOUNCER: Allow the empty string ("") to pass through!
  if (agent === undefined || agent === null) {
    UI.showToast("Please select an assignment option.", "error");
    return;
  }

  const isUnassigning = agent === "";
  const actionWord = isUnassigning ? "Unassign" : "Assign";
  const targetWord = isUnassigning ? "" : ` to ${agent}`;
  const leadWord = ids.length === 1 ? "lead" : "leads";

  // Dynamic popup: "Unassign 5 leads?" vs "Assign 5 leads to Michael?"
  if (!confirm(`${actionWord} ${ids.length} ${leadWord}${targetWord}?`)) {
    return;
  }

  setLoading(true);
  try {
    // 🚀 THE UPGRADE: Promise.all processes the entire batch concurrently
    await Promise.all(
      ids.map(async (id) => {
        if (isUnassigning) {
          // Unassigning: Clear the agent AND reset status in ONE network call
          await Graph.updateLead(id, {
            Agent_x0020_Assigned: null, // (Or "", depending on your SP column rules)
            Status: "New",
          });
        } else {
          // Assigning: Just run your standard assign method
          await Graph.assignAgent(id, agent);
        }
      }),
    );
    const successAction = isUnassigning ? "Unassigned" : `Assigned to ${agent}`;
    UI.showToast(
      `Successfully ${successAction}: ${ids.length} ${leadWord}!`,
      "success",
    );

    State.selectedLeads.clear();

    // Refresh the local UI state
    await loadAllData();
    renderLeads();
  } catch (err) {
    console.error("Bulk Assign Error:", err);
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

async function bulkAssignType() {
  const ids = Array.from(State.selectedLeads);
  const typeSelect = document.getElementById("bulk-type-select");

  // Safely grab the value in case the DOM element is missing
  const type = typeSelect ? typeSelect.value : undefined;

  if (!ids.length) {
    UI.showToast("Please select at least one lead first.", "warning");
    return;
  }

  if (!type) {
    UI.showToast("Please select a lead type first.", "error");
    return;
  }

  const leadWord = ids.length === 1 ? "lead" : "leads";

  if (!confirm(`Set type to "${type}" for ${ids.length} ${leadWord}?`)) {
    return;
  }

  setLoading(true);
  try {
    // 🚀 THE UPGRADE: Promise.all blasts these requests out simultaneously
    await Promise.all(
      ids.map(async (id) => {
        await Graph.updateLead(id, { Lead_x0020_Type: type });
      }),
    );

    UI.showToast(
      `Successfully set ${ids.length} ${leadWord} to type: ${type}!`,
      "success",
    );

    State.selectedLeads.clear();
    await loadAllData();
    renderLeads();
  } catch (err) {
    console.error("Bulk Type Assign Error:", err);
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

function bulkExportSelected() {
  const ids = Array.from(State.selectedLeads);
  const leads = State.leads.filter((l) => ids.includes(l.id));

  if (!leads.length) return;

  const today = new Date().toISOString().slice(0, 10);

  // 📝 THE UPGRADE: Headers match the D2D Export perfectly
  const headers = [
    "First Name",
    "Last Name",
    "Address",
    "City",
    "State",
    "BTN",
    "CBR",
    "currentMRC",
    "currentProducts",
  ];

  // Map the exact same fields as exportD2DLeads
  const rows = leads.map((l) => {
    const firstName = l.firstName || "";
    const lastName = l.lastName || "";
    const address = l.address || "";
    const city = l.city || "";
    const state = l.state || "";
    const btn = l.BTN || l.btn || l.phone || "";
    const cbr = l.CBR || l.cbr || l.altPhone || "";

    // 💰 THE MRC UPGRADE: Append AP or CC based on Autopay type
    let mrc = l.currentMRC || l.mrc || "";
    if (l.autoPay === "ACH - Debit Card") {
      mrc = mrc ? `${mrc} AP` : "AP";
    } else if (l.autoPay === "ACH - Credit Card") {
      mrc = mrc ? `${mrc} CC` : "CC";
    }

    const products = l.currentProducts || l.products || "";

    // 🛡️ Format as clean, quote-wrapped CSV row
    return `"${firstName}","${lastName}","${address}","${city}","${state}","${btn}","${cbr}","${mrc}","${products}"`;
  });

  // Stitch it all together
  const csvContent = headers.join(",") + "\n" + rows.join("\n");

  // Create the download blob
  const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);

  const link = document.createElement("a");
  link.setAttribute("href", url);
  link.setAttribute("download", `raimak-leads-selected-${today}.csv`);

  // Append, click, and clean up (Firefox safe!)
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);

  UI.showToast(`Exported ${leads.length} leads!`, "success");
}

function getFilteredLeads() {
  const { status, search, assignedTo } = State.filters;
  const q = (search || "").trim().toLowerCase();

  // 🚀 FAST PATH: If nothing is filtered, bypass the entire array loop instantly
  if (!q && status === "all" && assignedTo === "all") {
    return State.leads;
  }

  return State.leads.filter(function (l) {
    // 1. Status Match (Instant boolean escape)
    if (status !== "all" && l.status !== status) return false;

    // 2. Strict Agent Match (Instant boolean escape)
    if (assignedTo !== "all" && l.assignedTo !== assignedTo) return false;

    // 3. Targeted Search Match (Only hits this if the lead passed steps 1 & 2)
    if (q) {
      const nameMatch = l.name && l.name.toLowerCase().includes(q);
      const phoneMatch = l.phone && l.phone.includes(q);

      // Smart matching for your updated billing telephone and contact number metrics
      const btnMatch = (l.BTN || l.btn) && String(l.BTN || l.btn).includes(q);
      const cbrMatch = l.cbr && String(l.cbr).includes(q);

      // If it doesn't match any of our target fields, throw it away
      if (!nameMatch && !phoneMatch && !btnMatch && !cbrMatch) return false;
    }

    // Lead passed all tests!
    return true;
  });
}

function applyFilters() {
  State.filters.search =
    (document.getElementById("search-input") || {}).value || "";
  State.filters.status =
    (document.getElementById("filter-status") || {}).value || "all";
  State.filters.assignedTo =
    (document.getElementById("filter-agent") || {}).value || "all";

  const wrap = document.getElementById("leads-table-wrap");

  if (wrap) {
    wrap.replaceChildren(renderLeadsTable(getFilteredLeads()));
  }
}

function renderLeadsTable(leads, compact = false, agentView = false) {
  // 1. Handle Empty State
  if (!leads.length) {
    const empty = document.createElement("div");
    empty.className = "empty-state";
    empty.innerHTML = "<p>No leads found.</p>";
    return empty;
  }

  // 2. Setup Template
  const template = document.getElementById("tmpl-leads-table");
  const clone = template.content.cloneNode(true);

  // We wrap it so we can return the outer element properly
  const wrapper = document.createElement("div");
  wrapper.appendChild(clone);

  const thead = wrapper.querySelector("#table-header-row");
  const tbody = wrapper.querySelector("#table-body");

  // 3. Build Headers dynamically based on 'compact' mode
  let headers = "<tr>";
  if (!compact)
    headers += `<th style="width:36px"><input type="checkbox" id="select-all-cb" class="lead-cb" onchange="toggleSelectAll(this.checked)" title="Select all"></th>`;
  headers += `<th>Name</th><th>Type</th><th>Status</th><th>Phone</th><th>Assigned To</th><th>Address</th><th>Last Contacted</th>`;
  if (!compact) headers += `<th>CBR</th><th>BTN</th><th>Flags</th><th></th>`;
  headers += "</tr>";
  thead.innerHTML = headers;

  // 4. Build Rows instantly using our helper
  const admin = isAdmin();
  tbody.innerHTML = leads
    .map((lead) => buildLeadRowHtml(lead, compact, agentView, admin))
    .join("");

  return wrapper.firstElementChild; // Return the living DOM element!
}

function buildLeadRowHtml(lead, compact, agentView, admin) {
  const statusCls =
    "status-" +
    lead.status
      .toLowerCase()
      .replace(/\s+/g, "-")
      .replace(/[^a-z0-9-]/g, "");
  const typeCls = lead.leadType
    ? "lead-type-" + lead.leadType.toLowerCase()
    : "";
  const isChecked = State.selectedLeads.has(lead.id);

  const rowClick = agentView
    ? `loadLeadInFeed('${lead.id}')`
    : admin
      ? `openEditLeadModal('${lead.id}')`
      : "";
  const rowStyle = agentView ? "cursor:pointer" : "";
  const warnCls =
    lead.flags && lead.flags.includes("needs_recycle") ? "row-warn" : "";
  const selCls = isChecked ? "row-selected" : "";

  // 🚀 THE BADGE CALCULATOR
  const prevArray = lead.previousAgents
    ? lead.previousAgents.split(",").filter((a) => a.trim() !== "")
    : [];
  const prevCount = prevArray.length;
  const prevBadge =
    prevCount > 0
      ? `<span title="${escHtml(lead.previousAgents)}" style="font-size:10px; background:#f1f5f9; color:#64748b; padding:2px 6px; border-radius:4px; margin-left:8px; font-weight:600; white-space:nowrap; cursor:help;">↺ ${prevCount} prev agent${prevCount > 1 ? "s" : ""}</span>`
      : "";

  let html = `<tr class="lead-row ${warnCls} ${selCls}" onclick="${rowClick}" style="${rowStyle}">`;

  if (!compact) {
    html += `<td onclick="event.stopPropagation()" style="width:36px">
              <input type="checkbox" class="lead-checkbox lead-cb" data-id="${lead.id}" ${isChecked ? "checked" : ""} onchange="toggleLeadSelect('${lead.id}',this.checked)">
             </td>`;
  }

  // 🚀 THE UPGRADED NAME COLUMN
  html += `<td>
            <div style="display:flex; align-items:center;">
              <span class="lead-name" style="font-weight: 600; color: #0D1B3E;">${escHtml(lead.name)}</span>
              ${prevBadge}
            </div>
           </td>`;

  html += `<td>${lead.leadType ? `<span class="lead-type-badge ${typeCls}">${escHtml(lead.leadType)}</span>` : "—"}</td>`;
  html += `<td><span class="status-badge ${statusCls}">${lead.status}</span></td>`;
  html += `<td class="td-mono">${escHtml(lead.phone || "—")}</td>`;
  html += `<td>${escHtml(lead.assignedTo || "—")}</td>`;
  html += `<td class="td-mono" style="font-size:11px">${lead.address ? escHtml(lead.address) : "—"}${lead.city ? ", " + escHtml(lead.city) : ""}${lead.state ? " " + escHtml(lead.state) : ""}</td>`;
  html += `<td class="td-mono">${formatDate(lead.lastContacted) || "—"}</td>`;

  if (!compact) {
    html += `<td class="td-mono">${escHtml(lead.cbr || "—")}</td>`;
    html += `<td class="td-mono">${escHtml(lead.btn || "—")}</td>`;

    const flagsHtml = (lead.flags || [])
      .map((f) => `<span class="flag flag-${f}">${flagLabel(f)}</span>`)
      .join("");
    html += `<td class="td-flags">${flagsHtml}</td>`;

    html += `<td class="td-actions">`;
    if (admin) {
      html += `
        <button class="btn-icon" onclick="event.stopPropagation();openEditLeadModal('${lead.id}')" title="Edit">
          <svg width="13" height="13" fill="none" viewBox="0 0 24 24"><path d="M11 4H4a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2v-7" stroke="currentColor" stroke-width="2" stroke-linecap="round"/><path d="M18.5 2.5a2.121 2.121 0 0 1 3 3L12 15l-4 1 1-4 9.5-9.5z" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg>
        </button>
        <button class="btn-icon btn-danger" onclick="event.stopPropagation();deleteLead('${lead.id}')" title="Delete">
          <svg width="13" height="13" fill="none" viewBox="0 0 24 24"><polyline points="3,6 5,6 21,6" stroke="currentColor" stroke-width="2" stroke-linecap="round"/><path d="M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6m3 0V4a1 1 0 0 1 1-1h4a1 1 0 0 1 1 1v2" stroke="currentColor" stroke-width="2" stroke-linecap="round"/></svg>
        </button>`;
    }
    html += `</td>`;
  }

  html += `</tr>`;
  return html;
}

function loadLeadInFeed(leadId) {
  let realIndex = (window._myLeads || []).findIndex((l) => l.id === leadId);
  if (realIndex === -1) {
    const masterList = State.leads || State.allLeads || [];
    const globalLead = masterList.find((l) => l.id === leadId);

    if (globalLead) {
      // Temporarily inject it at the very beginning of their personal feed
      window._myLeads = window._myLeads || [];
      window._myLeads.unshift(globalLead);
      realIndex = 0;
    } else {
      if (window.UI && UI.showToast)
        UI.showToast("Lead not found in database.", "error");
      return;
    }
  }

  // 3. Render the card (now guaranteed to work)
  _leadSaved = false;
  _currentFeedIndex = realIndex;
  window._forceShowLead = true;
  renderMyLeads();
  window.scrollTo({ top: 0, behavior: "smooth" });
}

async function handleFileSelect(event) {
  const files = event.target.files;
  if (!files || files.length === 0) return;

  // 🎯 Grab the Lead Type we saved from the modal
  const selectedLeadType = event.target.dataset.leadType || "OFS";
  let combinedCSVData = [];

  UI.showToast(`📄 Reading ${files.length} file(s)...`, "info");

  // Helper function to turn the FileReader into an awaitable Promise
  const readSingleFile = (file) => {
    return new Promise((resolve) => {
      const reader = new FileReader();
      reader.onload = (e) => {
        // Use your existing parseCSV function to turn the text into objects
        const parsed = parseCSV(e.target.result);
        resolve(parsed);
      };
      reader.readAsText(file);
    });
  };

  // Loop through every file they selected and parse it
  for (let i = 0; i < files.length; i++) {
    const parsedData = await readSingleFile(files[i]);
    // Merge the new data into our master list
    combinedCSVData = combinedCSVData.concat(parsedData);
  }

  console.log(
    `📂 Merged ${files.length} files. Total raw leads: ${combinedCSVData.length}`,
  );

  // Send the massive combined list to your uploader
  // Your "Bouncer" inside this function will automatically filter duplicates across all the files!
  await uploadLeadsToSharePoint(combinedCSVData, selectedLeadType);

  // Reset input so they can upload again later
  event.target.value = "";
}

// ==========================================
// 📄 1. THE CSV PARSER
// ==========================================
function parseCSV(text) {
  const lines = text
    .replace(/\r/g, "")
    .split("\n")
    .filter((line) => line.trim() !== "");
  const headers = lines[0].split(",").map((h) => h.trim().replace(/"/g, ""));
  const data = [];

  for (let i = 1; i < lines.length; i++) {
    const values = lines[i]
      .split(/,(?=(?:(?:[^"]*"){2})*[^"]*$)/)
      .map((v) => v.trim().replace(/"/g, ""));
    let row = {};

    headers.forEach((h, index) => {
      row[h] = values[index] || "";
    });
    data.push(row);
  }
  return data;
}

function getCSVField(row, candidates) {
  if (!row || !candidates || !Array.isArray(candidates)) return "";

  const rowKeys = Object.keys(row);

  for (const candidate of candidates) {
    const cleanCandidate = String(candidate).trim().toLowerCase();
    const matchingKey = rowKeys.find(
      (key) => String(key).trim().toLowerCase() === cleanCandidate,
    );

    if (
      matchingKey &&
      row[matchingKey] !== undefined &&
      row[matchingKey] !== null &&
      String(row[matchingKey]).trim() !== ""
    ) {
      return String(row[matchingKey]).trim();
    }
  }

  return "";
}

// ==========================================
// 🗺️ 2. THE FIELD MAPPER (Updated for Verizon)
// ==========================================
function mapCSVRowToSharePointFields(row, selectedLeadType) {
  // 1. RESOLVE NAME & ADDRESS FIELDS
  const firstName = getCSVField(row, ["FirstName", "First Name", "First"]);
  const lastName = getCSVField(row, ["LastName", "Last Name", "Last"]);

  // Combine Number + Streetname if StreetAddress isn't already a full address
  let street = getCSVField(row, [
    "StreetAddress",
    "Street Address",
    "Address",
    "WorkAddress",
  ]);
  if (!street) {
    const num = getCSVField(row, ["Number", "House Number", "HouseNo"]);
    const stName = getCSVField(row, ["Streetname", "Street Name", "Street"]);
    street = `${num} ${stName}`.trim();
  }

  // Combine Street + Street 2 (if present) into WorkAddress
  const street2 = getCSVField(row, ["Street2", "Address2", "Apt", "Unit"]);
  const fullWorkAddress = street2 ? `${street} ${street2}`.trim() : street;

  const city = getCSVField(row, ["City", "WorkCity"]);
  const state = getCSVField(row, ["State"], "FL");
  const zip = getCSVField(row, ["Zip", "ZipCode", "PostalCode"]);

  // 2. RESOLVE PRE-SCRUBBED NEW FIELDS
  const btn = getCSVField(row, ["BTN", "Billing Phone", "Phone"]);
  const cbr = getCSVField(row, ["CBR", "Contact Phone", "Callback Number"]);
  const rawMRC = getCSVField(row, [
    "MRC",
    "Price",
    "Cost",
    "Monthly Price",
    "MonthlyRecurringCharge",
    "Monthly Charge",
  ]);
  const cleanMRC = rawMRC ? rawMRC.replace(/[^0-9.]/g, "") : "0";
  const rawProducts = getCSVField(row, ["PRODUCTS", "Products", "Product"]);

  // 3. AUTO PAY LOGIC
  let autoPayValue = "No Auto Pay";
  const rawAutoPay = getCSVField(row, [
    "AUTO PAY",
    "AutoPay",
    "AUTOPAY",
    "Auto Pay",
  ]).toUpperCase();

  if (rawAutoPay === "ACH" || rawAutoPay.includes("ACH")) {
    autoPayValue = "ACH - Debit Card";
  } else if (
    rawAutoPay === "CC" ||
    rawAutoPay === "CREDIT" ||
    rawAutoPay.includes("CC")
  ) {
    autoPayValue = "ACH - Credit Card";
  } else if (
    rawAutoPay === "N" ||
    rawAutoPay === "NO" ||
    rawAutoPay === "NONE"
  ) {
    autoPayValue = "No Auto Pay";
  }

  // 4. CURRENT PRODUCTS & NOTES BUSINESS RULES
  let currentProductsValue = "";
  if (selectedLeadType === "D2D TDM") {
    currentProductsValue = "Phone";
  }

  let notesValue = "";
  if (rawProducts) {
    notesValue = `Pre-Scrubbed Products: ${rawProducts}`;
  }

  // Apply fallbacks for missing names
  const finalFirstName = firstName || "Current";
  const finalLastName = lastName || "Resident";
  const finalTitle = `${finalFirstName} ${finalLastName}`.trim();

  // 5. BUILD THE FINAL SHAREPOINT GRAPH PAYLOAD
  return {
    Title: finalTitle,
    FirstName: finalFirstName,
    LastName: finalLastName,
    WorkAddress: fullWorkAddress,
    WorkCity: city,
    State: state,
    Zip: zip,

    Lead_x0020_Type: selectedLeadType,
    Agent_x0020_Assigned: "",
    Status: "New",

    BTN: btn,
    CBR: cbr,
    MonthlyRecurringCharge_x0028_MRC: cleanMRC,
    AutoPay: autoPayValue,
    CurrentProducts: currentProductsValue,
    Notes: notesValue,
  };
}

// ==========================================
// 🚀 3. THE UPLOAD ENGINE (Address-Only Deduplication)
// ==========================================
async function uploadLeadsToSharePoint(csvData, leadType) {
  // 🛡️ 1. STRICT ADDRESS DEDUPLICATION
  const generateAddressDedupeKey = (addressStr, zipStr) => {
    const cleanAddr = String(addressStr || "")
      .toLowerCase()
      .replace(/[^a-z0-9]/g, "");
    const cleanZip = String(zipStr || "")
      .toLowerCase()
      .replace(/[^a-z0-9]/g, "");
    return `ADDR_${cleanAddr}_${cleanZip}`;
  };

  const existingKeys = new Set();

  // 1. Build the list of existing keys from SharePoint (Address + Zip only)
  (State.leads || []).forEach((lead) => {
    const key = generateAddressDedupeKey(lead.address, lead.zip);
    existingKeys.add(key);
  });

  const validPayloads = [];
  let duplicateCount = 0;

  // 2. Process the CSV rows
  csvData.forEach((row) => {
    // Run through the mapper FIRST so Street 1 & 2 are perfectly combined
    const mappedFields = mapCSVRowToSharePointFields(row, leadType);

    // Deduplicate strictly on the final merged address and zip
    const key = generateAddressDedupeKey(
      mappedFields.WorkAddress,
      mappedFields.Zip,
    );

    if (existingKeys.has(key)) {
      duplicateCount++;
    } else {
      validPayloads.push(mappedFields); // Save the finished payload
      existingKeys.add(key); // Catch duplicates within the CSV itself
    }
  });

  const totalLeads = validPayloads.length;

  if (totalLeads === 0) {
    UI.showToast(
      `❌ Upload aborted: All ${csvData.length} leads are already in the system.`,
      "error",
    );
    return;
  }

  UI.showToast(
    `🚀 Starting batch upload of ${totalLeads} leads... (Skipped ${duplicateCount} duplicates)`,
    "info",
  );

  // 🛑 2. HIJACK THE UI
  const importBtn = document.getElementById("importLeadsBtn");
  const originalBtnHTML = importBtn ? importBtn.innerHTML : "Import CSV";
  if (importBtn) {
    importBtn.disabled = true;
    importBtn.style.cursor = "not-allowed";
  }

  // 🔀 3. URL SETUP FOR BATCHING
  const host = Config.sharePoint.hostname;
  const sitePath = Config.sharePoint.sites.team;
  const listId = Config.sharePoint.lists.leadsList;
  const batchUrl = `${Config.sharePoint.graphBase}/$batch`;
  const relativeUploadUrl = `/sites/${host}:/${sitePath}:/lists/${listId}/items`;

  let successCount = 0;
  let failCount = 0;
  const batchSize = 20;

  // 📦 4. THE BATCHING ENGINE (WITH SMART FIELDS)
  for (let i = 0; i < totalLeads; i += batchSize) {
    const chunk = validPayloads.slice(i, i + batchSize);
    const currentBatchNum = Math.ceil(i / batchSize) + 1;
    const totalBatches = Math.ceil(totalLeads / batchSize);

    if (importBtn) {
      importBtn.innerHTML = `⏳ Batch ${currentBatchNum}/${totalBatches}... (${i} saved)`;
    }

    const batchRequests = chunk.map((mappedFields, index) => {
      return {
        id: String(index + 1),
        method: "POST",
        url: relativeUploadUrl,
        headers: { "Content-Type": "application/json" },
        body: {
          fields: mappedFields,
        },
      };
    });

    try {
      const batchResponse = await Graph.apiFetch(batchUrl, {
        method: "POST",
        body: { requests: batchRequests },
      });

      if (batchResponse && batchResponse.responses) {
        batchResponse.responses.forEach((res) => {
          if (res.status >= 200 && res.status < 300) {
            successCount++;
          } else {
            console.error(`❌ Batch item ${res.id} failed:`, res.body);
            failCount++;
          }
        });
      }
    } catch (error) {
      console.error("❌ Entire batch failed:", error);
      failCount += chunk.length;
      UI.showToast(`⚠️ Network error on batch ${currentBatchNum}.`, "error");
    }
  }

  // ✅ 5. RESTORE THE UI & REPORT
  if (importBtn) {
    importBtn.disabled = false;
    importBtn.style.cursor = "pointer";
    importBtn.innerHTML = originalBtnHTML;
  }

  if (failCount === 0) {
    UI.showToast(`✅ Upload complete! ${successCount} leads added.`, "success");
  } else {
    UI.showToast(
      `⚠️ Finished: ${successCount} added, ${failCount} failed.`,
      "warning",
    );
  }

  await loadAllData();
}
// ============================================================
//  DAILY REPORT (Admin only)
// ============================================================
async function renderDailyReport() {
  if (!isAdmin()) {
    navigate("myleads");
    return;
  }

  function getDynamicColor(contacts) {
    let hue = 0;
    if (contacts <= 25) {
      hue = (contacts / 25) * 60; // Red to Yellow
    } else if (contacts <= 50) {
      hue = 60 + ((contacts - 25) / 25) * 60; // Yellow to Green
    } else {
      hue = 120; // Goal Green
    }
    return `hsl(${hue}, 80%, 45%)`;
  }

  function getDynamicScrubColor(scrubs) {
    let hue = 0;
    if (scrubs <= 25) {
      hue = (scrubs / 25) * 60;
    } else if (scrubs <= 50) {
      hue = 60 + ((scrubs - 25) / 25) * 60;
    } else {
      hue = 120;
    }
    return `hsl(${hue}, 70%, 40%)`;
  }

  document.getElementById("main-content").innerHTML = `
    <div class="view-header"><h1 class="view-title">Daily Report</h1></div>
    <div class="card"><div class="empty-state" style="padding:40px">Loading report...</div></div>`;

  try {
    const stats = await Graph.getDailyStats(); // 🚀 This now includes .scrubs!
    const today = new Date().toLocaleDateString("en-GB", {
      weekday: "long",
      year: "numeric",
      month: "long",
      day: "numeric",
    });

    const agentOptions = (State.contractors || [])
      .map((c) => `<option value="${c.email}">${c.name}</option>`)
      .join("");

    document.getElementById("main-content").innerHTML = `
      <div class="view-header" style="display: flex; justify-content: space-between; align-items: flex-end; flex-wrap: wrap; gap: 15px;">
        <div>
          <h1 class="view-title">Daily Report</h1>
          <span class="view-subtitle">// ${today}</span>
        </div>
        
        <div style="display: flex; flex-direction: column; gap: 10px; align-items: flex-end;">
          <div style="display: flex; gap: 10px; align-items: center; background: #f8fafc; padding: 10px 15px; border-radius: 8px; border: 1px solid #e2e8f0;">
            
            <div style="display: flex; flex-direction: column; gap: 2px;">
               <span style="font-size: 11px; font-weight: 700; color: #64748b; text-transform: uppercase;">Agent Filter</span>
               <select id="export-agent" style="padding: 4px 8px; border: 1px solid #ccc; border-radius: 4px; font-size: 13px; width: 150px;">
                 <option value="ALL">All Agents</option>
                 ${agentOptions}
               </select>
            </div>

            <div style="display: flex; flex-direction: column; gap: 2px;">
               <span style="font-size: 11px; font-weight: 700; color: #64748b; text-transform: uppercase;">Start Date</span>
               <input type="date" id="export-start" style="padding: 4px 8px; border: 1px solid #ccc; border-radius: 4px; font-size: 13px;">
            </div>

            <div style="display: flex; flex-direction: column; gap: 2px;">
               <span style="font-size: 11px; font-weight: 700; color: #64748b; text-transform: uppercase;">End Date</span>
               <input type="date" id="export-end" style="padding: 4px 8px; border: 1px solid #ccc; border-radius: 4px; font-size: 13px;">
            </div>

            <button class="btn-ghost" style="font-size: 13px; margin-top: 15px;" onclick="exportDateRangeCSV()" id="btn-export-range">Download CSV</button>
          </div>
          <button class="btn-ghost" style="font-size: 13px;" onclick="exportReportCSV()">Export Today Only (.csv)</button>
        </div>
      </div>

      <div class="kpi-grid">
        <div class="kpi-card kpi-primary">
          <span class="kpi-label">Total Contacts Today</span>
          <span class="kpi-value">${stats.reduce((s, a) => s + a.contacts, 0)}</span>
        </div>
        <div class="kpi-card kpi-success">
          <span class="kpi-label">Total Sales Today</span>
          <span class="kpi-value">${State.todaySales ? State.todaySales.length : 0}</span>
        </div>
        <!-- 🚀 NEW: TOTAL SCRUBS KPI -->
        <div class="kpi-card" style="background: rgba(16, 185, 129, 0.1); border-left: 4px solid #10b981;">
          <span class="kpi-label" style="color: #047857;">Total Scrubs Today</span>
          <span class="kpi-value" style="color: #059669;">${stats.reduce((s, a) => s + (a.scrubs || 0), 0)}</span>
        </div>
        <div class="kpi-card kpi-neutral">
          <span class="kpi-label">Active Agents</span>
          <span class="kpi-value">${stats.length}</span>
        </div>
      </div>

      <div class="card">
        <div class="card-header"><h2 class="card-title">Agent Breakdown</h2></div>
        <div class="table-wrap">
          <table class="data-table">
            <thead>
              <tr>
                <th>Agent</th>
                <th style="text-align:center;">Contacts</th>
                <th style="text-align:center;">Scrubs</th>
                <th style="text-align:center;">Sales</th>
                <th style="text-align:center;">Avg. Contact Time</th>
                <th style="text-align:right;">Last Action</th>
              </tr>
            </thead>
            <tbody>
              ${
                stats.length
                  ? stats
                      .map(function (a) {
                        const last = a.actions.length
                          ? a.actions.sort(
                              (x, y) =>
                                new Date(y.timestamp) - new Date(x.timestamp),
                            )[0]
                          : null;

                        const statusColor = getDynamicColor(a.contacts);
                        const scrubColor = getDynamicScrubColor(a.scrubs || 0);

                        return `<tr>
                        <td><span class="lead-name" style="font-weight:600;">${escHtml(a.agent)}</span></td>
                        <td style="text-align:center;">
                          <span class="td-mono" style="color:${statusColor}; font-size:1.1rem; font-weight:800;">${a.contacts}</span>
                        </td>
                        <td style="text-align:center;">
                          <span class="td-mono" style="color:${scrubColor}; font-size:1.1rem; font-weight:700;">${a.scrubs || 0}</span>
                        </td>
                        <td style="text-align:center;">
                          <span class="status-badge status-sold" style="font-weight:700; padding: 4px 12px;">${a.sold}</span>
                        </td>
                        <td style="text-align:center;" class="td-mono">${a.avgTime || "—"}</td>
                        <td style="text-align:right;" class="td-mono">
                          <span style="color:var(--text-3); font-size: 0.85rem;">${last ? formatDateTime(last.timestamp) : "—"}</span>
                        </td>
                      </tr>`;
                      })
                      .join("")
                  : `<tr><td colspan="6" class="empty-state">No activity today yet.</td></tr>`
              }
            </tbody>
          </table>
        </div>
      </div>`;

    window._reportStats = stats;
  } catch (err) {
    UI.showToast("Failed to load report: " + err.message, "error");
    console.error(err);
  }
}

function _tallyReportLogs(logs) {
  const emailToName = {};
  (State.contractors || []).forEach((c) => {
    if (c.email) emailToName[c.email.toLowerCase().trim()] = c.name;
  });

  const soldStatus =
    (typeof Config !== "undefined" && Config.soldStatus) || "Sold";
  const agentData = {};

  logs.forEach((log) => {
    if (!log.timestamp) return;

    const actionStr = (log.action || log.ActionType || "").trim();
    const leadId = log.leadId || log.LeadID;

    const isContact =
      !!actionStr &&
      (actionStr.indexOf("Status:") === 0 || actionStr.includes("Contact"));
    const isSale = actionStr === "Status: " + soldStatus;
    const isScrub = actionStr.toLowerCase().startsWith("scrubbed");

    // Skip non-production logs (e.g., Admin System Repair)
    if (!isContact && !isSale && !isScrub) return;

    const rawAgent = (log.agentEmail || log.agent || "Unknown").trim();
    const key = rawAgent.toLowerCase();
    const displayName = emailToName[key] || rawAgent;
    const localDateStr = new Date(log.timestamp).toLocaleDateString();

    if (!agentData[key]) {
      agentData[key] = {
        agent: displayName,
        dailyContactIds: {},
        dailyScrubIds: {},
        dailySaleIds: {},
        daysWorked: new Set(),
        timestampsByDay: {},
      };
    }

    const entry = agentData[key];
    const uniqueKey = leadId
      ? String(leadId)
      : `log_${log.id || log.timestamp}`;

    if (isContact) {
      if (!entry.dailyContactIds[localDateStr])
        entry.dailyContactIds[localDateStr] = new Set();
      entry.dailyContactIds[localDateStr].add(uniqueKey);
    }

    if (isScrub) {
      if (!entry.dailyScrubIds[localDateStr])
        entry.dailyScrubIds[localDateStr] = new Set();
      entry.dailyScrubIds[localDateStr].add(uniqueKey);
    }

    if (isSale) {
      if (!entry.dailySaleIds[localDateStr])
        entry.dailySaleIds[localDateStr] = new Set();
      entry.dailySaleIds[localDateStr].add(uniqueKey);
    }

    entry.daysWorked.add(localDateStr);
    if (!entry.timestampsByDay[localDateStr])
      entry.timestampsByDay[localDateStr] = [];
    entry.timestampsByDay[localDateStr].push(new Date(log.timestamp).getTime());
  });

  // Finalize daily and total counts
  return Object.values(agentData)
    .map((data) => {
      const dailyContacts = {};
      const dailyScrubs = {};
      const dailySales = {};
      let totalContacts = 0;
      let totalScrubs = 0;
      let totalSales = 0;

      data.daysWorked.forEach((d) => {
        const c = data.dailyContactIds[d] ? data.dailyContactIds[d].size : 0;
        const sc = data.dailyScrubIds[d] ? data.dailyScrubIds[d].size : 0;
        const s = data.dailySaleIds[d] ? data.dailySaleIds[d].size : 0;
        dailyContacts[d] = c;
        dailyScrubs[d] = sc;
        dailySales[d] = s;
        totalContacts += c;
        totalScrubs += sc;
        totalSales += s;
      });

      // Calculate Time Gaps (Ignoring lunch/breaks over 2hrs)
      let totalDiffMs = 0,
        diffCount = 0;
      Object.values(data.timestampsByDay).forEach((dayTimes) => {
        if (dayTimes.length > 1) {
          dayTimes.sort((a, b) => a - b);
          for (let i = 1; i < dayTimes.length; i++) {
            const diff = dayTimes[i] - dayTimes[i - 1];
            if (diff > 0 && diff < 7200000) {
              totalDiffMs += diff;
              diffCount++;
            }
          }
        }
      });

      let avgTimeStr = "—";
      if (diffCount > 0) {
        const avgMs = totalDiffMs / diffCount;
        avgTimeStr = `${Math.floor(avgMs / 60000)}m ${Math.floor((avgMs % 60000) / 1000)}s`;
      }

      return {
        agent: data.agent,
        totalContacts,
        totalScrubs,
        totalSales,
        dailyContacts,
        dailyScrubs,
        dailySales,
        daysWorked: data.daysWorked,
        avgTimeStr,
      };
    })
    .sort(
      (a, b) =>
        b.totalContacts - a.totalContacts || b.totalScrubs - a.totalScrubs,
    );
}

async function exportDateRangeCSV() {
  const startVal = document.getElementById("export-start").value;
  const endVal = document.getElementById("export-end").value;
  const agentFilter = document.getElementById("export-agent").value;
  const btn = document.getElementById("btn-export-range");

  if (!startVal || !endVal)
    return UI.showToast("Select a date range.", "warning");

  // Force Local Time by splitting the YYYY-MM-DD string
  const [sYear, sMonth, sDay] = startVal.split("-");
  const startObj = new Date(sYear, sMonth - 1, sDay, 0, 0, 0, 0);

  const [eYear, eMonth, eDay] = endVal.split("-");
  const endObj = new Date(eYear, eMonth - 1, eDay, 23, 59, 59, 999);

  if (startObj > endObj) return UI.showToast("Invalid date range.", "warning");

  if (btn) {
    btn.disabled = true;
    btn.textContent = "Processing...";
  }

  try {
    const filterLower = agentFilter.toLowerCase().trim();

    // 1. Filter Logs by Date AND Agent
    const logs = (State.activityLog || []).filter((log) => {
      if (!log.timestamp) return false;
      const logDate = new Date(log.timestamp);
      if (logDate < startObj || logDate > endObj) return false;

      if (agentFilter !== "ALL") {
        const logEmail = (log.agentEmail || "").toLowerCase().trim();
        const logAgent = (log.agent || "").toLowerCase().trim();
        return logEmail === filterLower || logAgent === filterLower;
      }
      return true;
    });

    // 2. Generate a reference list of every date in the range
    const rangeDates = [];
    const curr = new Date(startObj);
    while (curr <= endObj) {
      rangeDates.push(curr.toLocaleDateString());
      curr.setDate(curr.getDate() + 1);
    }

    // 3. Tally Data (contacts, scrubs, and sales separated & deduplicated per day)
    const agents = _tallyReportLogs(logs);

    if (agents.length === 0) {
      return UI.showToast("No activity found.", "warning");
    }

    // 4. Build CSV Rows (Block Format per Agent)
    const csvRows = [];

    csvRows.push(
      [
        "Agent",
        "Total Contacts",
        "Total Scrubs",
        "Total Sales",
        "Overall Close Rate",
        "Days Logged In",
        "Avg Contacts/Active Day",
        "Avg Scrubs/Active Day",
        "Avg Time Between Contacts",
      ].join(","),
    );

    // 5. Build Each Agent's Scorecard Block
    agents.forEach((data) => {
      const activeDays = data.daysWorked.size || 1;
      const overallCloseRate =
        data.totalContacts > 0
          ? Math.round((data.totalSales / data.totalContacts) * 100) + "%"
          : "0%";

      // ROW 1: Base Stats
      csvRows.push(
        [
          `"${data.agent.replace(/"/g, '""')}"`,
          data.totalContacts,
          data.totalScrubs,
          data.totalSales,
          `"${overallCloseRate}"`,
          activeDays,
          (data.totalContacts / activeDays).toFixed(1),
          (data.totalScrubs / activeDays).toFixed(1),
          `"${data.avgTimeStr}"`,
        ].join(","),
      );

      // Include any date with contacts, scrubs, or sales
      const activeDatesOnly = rangeDates.filter(
        (dateStr) =>
          (data.dailyContacts[dateStr] || 0) > 0 ||
          (data.dailyScrubs[dateStr] || 0) > 0 ||
          (data.dailySales[dateStr] || 0) > 0,
      );

      if (activeDatesOnly.length > 0) {
        csvRows.push("");

        // ROW 2: Date Headers
        csvRows.push(
          ["Date", ...activeDatesOnly.map((d) => `"${d}"`)].join(","),
        );

        // ROW 3: Contacts
        csvRows.push(
          [
            "Contacts",
            ...activeDatesOnly.map((d) => data.dailyContacts[d] || 0),
          ].join(","),
        );

        // ROW 4: Scrubs
        csvRows.push(
          [
            "Scrubs",
            ...activeDatesOnly.map((d) => data.dailyScrubs[d] || 0),
          ].join(","),
        );

        // ROW 5: Sales
        csvRows.push(
          [
            "Sales",
            ...activeDatesOnly.map((d) => data.dailySales[d] || 0),
          ].join(","),
        );

        // ROW 6: Close Rate
        csvRows.push(
          [
            "Close Rate",
            ...activeDatesOnly.map((d) => {
              const c = data.dailyContacts[d] || 0;
              const s = data.dailySales[d] || 0;
              return `"${c > 0 ? Math.round((s / c) * 100) : 0}%"`;
            }),
          ].join(","),
        );
      }

      csvRows.push("", "");
    });

    // 6. Download Trigger
    const csvContent = csvRows.join("\n");
    const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `Report_${agentFilter}_${startVal}_to_${endVal}.csv`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);

    UI.showToast("Report downloaded!", "success");
  } catch (err) {
    console.error("Export failed:", err);
    UI.showToast("Export failed: " + err.message, "error");
  } finally {
    if (btn) {
      btn.disabled = false;
      btn.textContent = "Download CSV";
    }
  }
}

function exportReportCSV() {
  const now = new Date();
  const startObj = new Date(
    now.getFullYear(),
    now.getMonth(),
    now.getDate(),
    0,
    0,
    0,
    0,
  );
  const endObj = new Date(
    now.getFullYear(),
    now.getMonth(),
    now.getDate(),
    23,
    59,
    59,
    999,
  );
  const todayStr = now.toLocaleDateString();

  // 1. Filter logs for TODAY only
  const todayLogs = (State.activityLog || []).filter((log) => {
    if (!log.timestamp) return false;
    const logDate = new Date(log.timestamp);
    return logDate >= startObj && logDate <= endObj;
  });

  // 2. Tally Data
  const agents = _tallyReportLogs(todayLogs);

  if (agents.length === 0) {
    return UI.showToast("No activity found for today.", "warning");
  }

  // 3. Build CSV Rows
  const csvRows = [
    [
      "Agent",
      "Contacts Today",
      "Scrubs Today",
      "Sales Today",
      "Close Rate",
      "Avg Time Between Contacts",
      "Date",
    ].join(","),
  ];

  agents.forEach((data) => {
    const closeRate =
      data.totalContacts > 0
        ? Math.round((data.totalSales / data.totalContacts) * 100) + "%"
        : "0%";

    csvRows.push(
      [
        `"${data.agent.replace(/"/g, '""')}"`,
        data.totalContacts,
        data.totalScrubs,
        data.totalSales,
        `"${closeRate}"`,
        `"${data.avgTimeStr}"`,
        `"${todayStr}"`,
      ].join(","),
    );
  });

  // 4. Download Trigger
  const csvContent = csvRows.join("\n");
  const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;

  const safeDate = todayStr.replace(/\//g, "-");
  a.download = `raimak-daily-report-${safeDate}.csv`;

  a.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);

  UI.showToast("Daily report exported!", "success");
}

// ============================================================
//  RAIMAK TEAM (Admin only)
// ============================================================
function renderContractors(searchTerm = "") {
  if (!isAdmin()) {
    navigate("myleads");
    return;
  }

  const { contractors, leads, activityLog } = State;
  const query = searchTerm.toLowerCase().trim();

  // 🚀 PERFORMANCE FIX & METRICS MAP
  const metricsMap = {};
  const agentResolver = {};

  contractors.forEach((c) => {
    const nameKey = (c.name || "").toLowerCase().trim();
    const emailKey = (c.email || "").toLowerCase().trim();

    metricsMap[nameKey] = {
      activeLeads: 0,
      totalSales: 0,
      uniqueLeadsTouched: new Set(),
      uniqueSalesSet: new Set(),
      lastActionTime: 0, // ⏱️ NEW: Tracks their last pulse
    };

    if (nameKey) agentResolver[nameKey] = nameKey;
    if (emailKey) agentResolver[emailKey] = nameKey;
  });

  leads.forEach((l) => {
    const assigned = (l.assignedTo || "").toLowerCase().trim();
    if (assigned && !Config.terminalStatuses.includes(l.status)) {
      if (!metricsMap[assigned]) {
        metricsMap[assigned] = {
          activeLeads: 0,
          totalSales: 0,
          uniqueLeadsTouched: new Set(),
          uniqueSalesSet: new Set(),
          lastActionTime: 0,
        };
      }
      metricsMap[assigned].activeLeads++;
    }
  });

  (activityLog || []).forEach((log) => {
    if (!log.action || !log.action.includes("Status:")) return;

    const rawAgentInput = (log.agentEmail || log.agent || "")
      .toLowerCase()
      .trim();
    if (!rawAgentInput) return;

    let matchedKey = agentResolver[rawAgentInput];

    if (!matchedKey) {
      matchedKey = AgentDirectory.getName(rawAgentInput).toLowerCase().trim();
      agentResolver[rawAgentInput] = matchedKey;

      if (!metricsMap[matchedKey]) {
        metricsMap[matchedKey] = {
          activeLeads: 0,
          totalSales: 0,
          uniqueLeadsTouched: new Set(),
          uniqueSalesSet: new Set(),
          lastActionTime: 0,
        };
      }
    }

    // ⏱️ Record the pulse
    const logTime = new Date(log.timestamp || 0).getTime();
    if (logTime && logTime > metricsMap[matchedKey].lastActionTime) {
      metricsMap[matchedKey].lastActionTime = logTime;
    }

    const trueLeadId = log.leadId || log.LeadId || log.LeadID;
    const fallbackName = log.leadName || log.Title || "Unknown";
    const uniqueKey = String(trueLeadId || fallbackName)
      .toLowerCase()
      .trim();

    if (!uniqueKey || uniqueKey === "unknown") return;

    metricsMap[matchedKey].uniqueLeadsTouched.add(uniqueKey);

    if (log.action.includes("Sold") || log.action.includes("Sale")) {
      if (!metricsMap[matchedKey].uniqueSalesSet.has(uniqueKey)) {
        metricsMap[matchedKey].uniqueSalesSet.add(uniqueKey);
        metricsMap[matchedKey].totalSales++;
      }
    }
  });

  const activeContractors = contractors.filter((c) => {
    const hasEmail = c.email && c.email.trim() !== "";
    const agentName = (c.name || "").toLowerCase().trim();
    const metrics = metricsMap[agentName] || { activeLeads: 0 };
    return hasEmail || metrics.activeLeads > 0;
  });

  const filteredContractors = activeContractors.filter((c) => {
    if (!query) return true;
    const name = (c.name || "").toLowerCase();
    const email = (c.email || "").toLowerCase();
    const role = (c.role || "").toLowerCase();
    return (
      name.includes(query) || email.includes(query) || role.includes(query)
    );
  });

  filteredContractors.sort((a, b) =>
    (a.name || "").localeCompare(b.name || ""),
  );

  document.getElementById("main-content").innerHTML = `
    <div class="view-header" style="margin-bottom: 20px;">
      <div>
        <h1 class="view-title">Raimak Team</h1>
        <span class="view-subtitle">// ${filteredContractors.length} active agent${filteredContractors.length !== 1 ? "s" : ""}</span>
      </div>
      <div class="search-wrap" style="width: 280px;">
        <svg width="16" height="16" fill="none" viewBox="0 0 24 24">
          <circle cx="11" cy="11" r="8" stroke="currentColor" stroke-width="2" />
          <line x1="21" y1="21" x2="16.65" y2="16.65" stroke="currentColor" stroke-width="2" stroke-linecap="round" />
        </svg>
        <input 
          type="text" 
          class="search-input" 
          placeholder="Search team members..." 
          value="${escHtml(searchTerm)}"
          oninput="renderContractors(this.value)"
          autofocus
        />
      </div>
    </div>

    <div class="contractor-grid" style="display: grid; grid-template-columns: repeat(auto-fill, minmax(280px, 1fr)); gap: 20px;">
      ${
        filteredContractors.length > 0
          ? filteredContractors
              .map(function (c) {
                const agentName = (c.name || "").toLowerCase().trim();
                const cleanEmail = (c.email || "").toLowerCase().trim();
                const metrics = metricsMap[agentName] || {
                  activeLeads: 0,
                  totalSales: 0,
                  uniqueLeadsTouched: new Set(),
                  lastActionTime: 0,
                };

                const touchesSize = metrics.uniqueLeadsTouched.size;
                const closeRate =
                  touchesSize > 0
                    ? ((metrics.totalSales / touchesSize) * 100).toFixed(1) +
                      "%"
                    : "0%";

                // ⏱️ Compute Time Since Last Action
                let lastActionText = "No recent activity";
                if (metrics.lastActionTime > 0) {
                  const diffMins = Math.floor(
                    (Date.now() - metrics.lastActionTime) / 60000,
                  );
                  if (diffMins < 1) lastActionText = "Last action: Just now";
                  else if (diffMins < 60)
                    lastActionText = `Last action: ${diffMins}m ago`;
                  else if (diffMins < 1440) {
                    const hrs = Math.floor(diffMins / 60);
                    const mins = diffMins % 60;
                    lastActionText = `Last action: ${hrs}h ${mins}m ago`;
                  } else {
                    lastActionText = `Last action: ${Math.floor(diffMins / 1440)}d ago`;
                  }
                }

                // 🏷️ Queue Badges (Matches your routing rules!)
                let queueBadge = "";
                const uniList = (
                  typeof Config !== "undefined" && Config.universalAgents
                    ? Config.universalAgents
                    : []
                ).map((a) => a.toLowerCase().trim());
                const scList = (
                  typeof Config !== "undefined" && Config.salesCenterAgents
                    ? Config.salesCenterAgents
                    : []
                ).map((a) => a.toLowerCase().trim());

                if (
                  uniList.includes(cleanEmail) ||
                  uniList.includes(agentName)
                ) {
                  queueBadge = `<span style="font-size: 10px; background: #f3e8ff; color: #7e22ce; padding: 2px 6px; border-radius: 4px; font-weight: 700; border: 1px solid #e9d5ff;">★ ALL QUEUES</span>`;
                } else if (
                  scList.includes(cleanEmail) ||
                  scList.includes(agentName)
                ) {
                  queueBadge = `<span style="font-size: 10px; background: #e0f2fe; color: #0369a1; padding: 2px 6px; border-radius: 4px; font-weight: 700; border: 1px solid #bae6fd;">🎧 SALES CENTER</span>`;
                } else {
                  queueBadge = `<span style="font-size: 10px; background: #dcfce7; color: #047857; padding: 2px 6px; border-radius: 4px; font-weight: 700; border: 1px solid #bbf7d0;">🚶 D2D FIELD</span>`;
                }

                return `
                <div class="card contractor-card" style="padding: 20px; display: flex; flex-direction: column; gap: 14px;">
                  <div class="contractor-header" style="display: flex; align-items: flex-start; gap: 12px;">
                    <div class="contractor-avatar" style="width: 40px; height: 40px; border-radius: 50%; background: #2563b0; color: #fff; display: flex; align-items: center; justify-content: center; font-weight: bold; font-size: 16px;">
                      ${(c.name || "U")[0].toUpperCase()}
                    </div>
                    <div style="flex: 1; min-width: 0;">
                      <div style="display: flex; align-items: center; justify-content: space-between;">
                        <div class="contractor-name" style="font-weight: 700; color: #0d1b3e; font-size: 15px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;">${escHtml(c.name)}</div>
                        <span class="status-dot ${c.active ? "dot-active" : "dot-inactive"}" title="${c.active ? "Active" : "Inactive"}"></span>
                      </div>
                      <div class="contractor-role" style="font-size: 11px; color: #64748b; font-family: var(--font-mono); margin-top: 2px;">
                        ${lastActionText}
                      </div>
                      <div style="margin-top: 6px;">${queueBadge}</div>
                    </div>
                  </div>

                  <!-- Key Metrics Grid -->
                  <div style="display: grid; grid-template-columns: repeat(3, 1fr); gap: 8px; background: #f8fafc; padding: 10px; border-radius: 8px; border: 1px solid #e2e8f0; text-align: center; margin-top: auto;">
                    <div>
                      <div style="font-size: 10px; font-weight: 700; color: #64748b; text-transform: uppercase;">Active</div>
                      <div style="font-size: 16px; font-weight: 800; color: #0d1b3e; font-family: var(--font-mono);">${metrics.activeLeads}</div>
                    </div>
                    <div>
                      <div style="font-size: 10px; font-weight: 700; color: #64748b; text-transform: uppercase;">Sales</div>
                      <div style="font-size: 16px; font-weight: 800; color: #10b981; font-family: var(--font-mono);">${metrics.totalSales}</div>
                    </div>
                    <div>
                      <div style="font-size: 10px; font-weight: 700; color: #64748b; text-transform: uppercase;">Close Rate</div>
                      <div style="font-size: 16px; font-weight: 800; color: #8b5cf6; font-family: var(--font-mono);">${closeRate}</div>
                    </div>
                  </div>

                  <!-- Quick Action Buttons -->
                  <div style="display: flex; gap: 8px; margin-top: 2px;">
                    <button class="btn-ghost" style="flex: 1; font-size: 12px; padding: 6px; justify-content: center; background: rgba(59, 130, 246, 0.05); color: #3b82f6;" onclick="viewAgentActivity('${escHtml(c.name)}')">
                      Activity Log
                    </button>
                    <button class="btn-ghost" style="flex: 1; font-size: 12px; padding: 6px; justify-content: center; background: rgba(139, 92, 246, 0.05); color: #8b5cf6;" onclick="viewAgentStats('${escHtml(c.email || c.name)}')">
                      View Stats
                    </button>
                  </div>

                </div>`;
              })
              .join("")
          : `<div class="card" style="grid-column: 1 / -1;"><div class="empty-state" style="padding: 40px; text-align: center;">No team members found matching "${escHtml(searchTerm)}"</div></div>`
      }
    </div>`;

  if (query) {
    setTimeout(() => {
      const input = document.querySelector(".search-input");
      if (input) {
        input.focus();
        input.setSelectionRange(input.value.length, input.value.length);
      }
    }, 0);
  }
}

// ==========================================
// 🚀 QUICK ACTION HELPERS
// ==========================================
window.viewAgentActivity = function (agentName) {
  navigate("activity");
  setTimeout(() => {
    const af = document.getElementById("filter-agent");
    if (af && Array.from(af.options).some((opt) => opt.value === agentName)) {
      af.value = agentName;
      af.dispatchEvent(new Event("change"));
    }
  }, 50);
};

window.viewAgentStats = function (agentEmail) {
  navigate("stats");
  setTimeout(() => {
    const ss = document.getElementById("stats-agent-select");
    // The stats page normalizes agent emails to lowercase for matching
    const targetVal = agentEmail.toLowerCase().trim();
    if (ss && Array.from(ss.options).some((opt) => opt.value === targetVal)) {
      ss.value = targetVal;
      ss.dispatchEvent(new Event("change"));
    }
  }, 50);
};

// ============================================================
//  ACTIVITY LOG (Admin only)
// ============================================================
function renderActivity() {
  if (!isAdmin()) {
    navigate("myleads");
    return;
  }

  const { activityLog } = State;

  // ✂️ DELETED: The Predictable Identity Map and Bulletproof Normalizer are completely gone!
  // AgentDirectory now handles all of this globally.

  // 1. EXTRACT UNIQUE DATA FOR DROPDOWNS (SORTED A–Z)
  const uniqueAgents = [
    ...new Set(
      activityLog.map((e) => AgentDirectory.getName(e.agent)).filter(Boolean),
    ),
  ].sort((a, b) => a.localeCompare(b));

  const uniqueActions = [
    ...new Set(activityLog.map((e) => (e.action || "").trim()).filter(Boolean)),
  ].sort();

  // Draw the layout skeleton
  document.getElementById("main-content").innerHTML = `
    <div class="view-header">
      <div>
        <h1 class="view-title">Activity Log</h1>
        <span class="view-subtitle">// ${activityLog.length} total entries</span>
      </div>
    </div>

    <div class="card">
      <div class="card-header" style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:16px;">
        
        <div>
          <h2 class="card-title">Recent Activity</h2>
          <span class="card-meta" id="activity-meta-count">Loading...</span>
        </div>
        
        <div style="display:flex; gap:16px; align-items:center; flex-wrap:wrap; justify-content:flex-end; flex:1;">
          
          <div style="display:flex; gap:8px; align-items:center;">
            
            <div id="date-inputs-container" style="display:flex; align-items:center; gap:6px; max-width:0px; opacity:0; overflow:hidden; transition:all 0.3s ease-out; white-space:nowrap; pointer-events:none;">
              <input type="date" id="filter-start-date" class="form-input" style="padding:6px 10px; font-size:13px;">
              <span style="font-size:13px; color:#666; font-weight:600;">to</span>
              <input type="date" id="filter-end-date" class="form-input" style="padding:6px 10px; font-size:13px;">
            </div>

            <label style="display:flex; align-items:center; gap:4px; font-size:13px; font-weight:600; cursor:pointer; color:#0D1B3E; margin:0; white-space:nowrap;">
              <input type="checkbox" id="toggle-date-filter" style="cursor:pointer; margin:0; width:14px; height:14px;">
              Date
            </label>
          </div>

          <select id="filter-agent" class="form-input" style="padding:6px 24px 6px 10px; font-size:13px; min-width:130px; max-width:160px;">
            <option value="all">All Agents</option>
            ${uniqueAgents.map((a) => `<option value="${escHtml(a)}">${escHtml(a)}</option>`).join("")}
          </select>

          <select id="filter-action" class="form-input" style="padding:6px 24px 6px 10px; font-size:13px; min-width:130px; max-width:160px;">
            <option value="all">All Actions</option>
            ${uniqueActions.map((a) => `<option value="${escHtml(a)}">${escHtml(a)}</option>`).join("")}
          </select>

          <select id="sort-date" class="form-input" style="padding:6px 24px 6px 10px; font-size:13px; min-width:130px; max-width:160px;">
            <option value="desc">Newest First</option>
            <option value="asc">Oldest First</option>
          </select>

          <div style="display:flex; gap:6px; align-items:center; white-space:nowrap; border-left: 1px solid #e2e8f0; padding-left: 12px; margin-left: 4px;">
            <button id="btn-prev-page" class="btn-secondary" style="padding: 6px 12px; font-size:13px;">&larr; Prev</button>
            <span id="page-indicator" style="font-family:var(--font-mono); font-size:13px; font-weight:600; color:#0D1B3E; min-width: 50px; text-align: center;">Pg 1</span>
            <button id="btn-next-page" class="btn-secondary" style="padding: 6px 12px; font-size:13px;">Next &rarr;</button>
          </div>

        </div>
      </div>
      
      <div class="table-wrap">
        <table class="data-table">
          <thead><tr><th>Time</th><th>Lead</th><th>Action</th><th>Agent</th><th>Notes</th></tr></thead>
          <tbody id="activity-tbody">
            </tbody>
        </table>
      </div>
    </div>
  `;

  // Internal State & DOM Pointers
  let currentPage = 1;
  const itemsPerPage = 50;

  const tbody = document.getElementById("activity-tbody");
  const prevBtn = document.getElementById("btn-prev-page");
  const nextBtn = document.getElementById("btn-next-page");
  const pageIndicator = document.getElementById("page-indicator");

  const agentFilter = document.getElementById("filter-agent");
  const actionFilter = document.getElementById("filter-action");
  const dateSort = document.getElementById("sort-date");
  const metaCount = document.getElementById("activity-meta-count");

  const dateToggle = document.getElementById("toggle-date-filter");
  const dateContainer = document.getElementById("date-inputs-container");
  const startDateFilter = document.getElementById("filter-start-date");
  const endDateFilter = document.getElementById("filter-end-date");

  // The Smart Table Renderer
  function updateTable() {
    const selectedAgent = agentFilter ? agentFilter.value : "all";
    const selectedAction = actionFilter ? actionFilter.value : "all";
    const sortOrder = dateSort ? dateSort.value : "desc";

    const isDateActive = dateToggle ? dateToggle.checked : false;
    const startDateStr = startDateFilter ? startDateFilter.value : "";
    const endDateStr = endDateFilter ? endDateFilter.value : "";

    const startTimestamp =
      isDateActive && startDateStr
        ? new Date(startDateStr + "T00:00:00").getTime()
        : 0;
    const endTimestamp =
      isDateActive && endDateStr
        ? new Date(endDateStr + "T23:59:59").getTime()
        : Infinity;

    // Step A: Filter by Agent, Action, AND Date
    let processedLog = activityLog.filter(function (e) {
      // 🚀 UPGRADE: Match using the global directory
      const matchAgent =
        selectedAgent === "all" ||
        AgentDirectory.getName(e.agent) === selectedAgent;
      const matchAction =
        selectedAction === "all" || (e.action || "").trim() === selectedAction;

      const logTime = new Date(e.timestamp || 0).getTime();
      const matchDate = logTime >= startTimestamp && logTime <= endTimestamp;

      return matchAgent && matchAction && matchDate;
    });

    // Step B: Sort by Date
    processedLog.sort(function (a, b) {
      const timeA = new Date(a.timestamp || 0).getTime();
      const timeB = new Date(b.timestamp || 0).getTime();
      return sortOrder === "desc" ? timeB - timeA : timeA - timeB;
    });

    // Step C: Pagination Math
    const total = processedLog.length;
    const totalPages = Math.max(1, Math.ceil(total / itemsPerPage));

    if (currentPage > totalPages) currentPage = totalPages;
    if (currentPage < 1) currentPage = 1;

    // Update UI Text
    pageIndicator.textContent = `Pg ${currentPage} / ${totalPages}`;
    if (metaCount) metaCount.textContent = `Showing ${total} entries`;

    prevBtn.disabled = currentPage === 1;
    prevBtn.style.opacity = currentPage === 1 ? "0.4" : "1";

    nextBtn.disabled = currentPage === totalPages;
    nextBtn.style.opacity = currentPage === totalPages ? "0.4" : "1";

    // Step D: Slice and Draw HTML
    const startIndex = (currentPage - 1) * itemsPerPage;
    const displayLog = processedLog.slice(
      startIndex,
      startIndex + itemsPerPage,
    );

    if (displayLog.length === 0) {
      tbody.innerHTML = `<tr><td colspan="5" class="empty-state">No activity matches these filters.</td></tr>`;
      return;
    }

    // 🚀 THE UPGRADE: Inject the raw array index and add a pointer cursor
    tbody.innerHTML = displayLog
      .map(function (e) {
        const rawIndex = activityLog.indexOf(e);
        return `
        <tr data-raw-index="${rawIndex}" style="cursor: pointer; transition: background 0.1s;" onmouseover="this.style.background='#f8fafc'" onmouseout="this.style.background='transparent'">
          <td class="td-mono">${formatDateTime(e.timestamp)}</td>
          <td>${escHtml(e.leadName || e.leadId || "—")}</td>
          <td><span class="action-badge">${escHtml(e.action || "—")}</span></td>
          <!-- 🚀 UPGRADE: Clean name format in the table row -->
          <td>${escHtml(AgentDirectory.getName(e.agent) || "—")}</td>
          <td class="td-notes" style="max-width: 200px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;">${escHtml(e.notes || "")}</td>
        </tr>`;
      })
      .join("");
  }

  // ==========================================
  // 🔍 THE MODAL LOGIC & TIME CALCULATOR
  // ==========================================
  function showActivityModal(rawIndex) {
    const entry = activityLog[rawIndex];
    if (!entry) return;

    // 🚀 UPGRADE: Clean modal logic
    const currentAgent = AgentDirectory.getName(entry.agent);

    // Grab all logs for this specific agent and sort newest -> oldest
    const agentLogs = activityLog
      .filter((e) => AgentDirectory.getName(e.agent) === currentAgent)
      .sort(
        (a, b) =>
          new Date(b.timestamp || 0).getTime() -
          new Date(a.timestamp || 0).getTime(),
      );

    const entryIndex = agentLogs.indexOf(entry);
    let timeSinceLast = "— (First logged action)";

    // If it's not their oldest action, look at the NEXT older item in their array
    if (entryIndex < agentLogs.length - 1) {
      const previousEntry = agentLogs[entryIndex + 1];
      const diffMs =
        new Date(entry.timestamp || 0).getTime() -
        new Date(previousEntry.timestamp || 0).getTime();

      const diffMins = Math.floor(diffMs / 60000);
      const diffSecs = Math.floor((diffMs % 60000) / 1000);

      if (diffMins > 60) {
        const diffHours = Math.floor(diffMins / 60);
        const remainMins = diffMins % 60;
        timeSinceLast = `${diffHours}h ${remainMins}m since last action`;
      } else {
        timeSinceLast = `${diffMins}m ${diffSecs}s since last action`;
      }
    }

    // Build and inject the modal
    const overlay = document.createElement("div");
    overlay.style.cssText =
      "position:fixed; top:0; left:0; width:100vw; height:100vh; background:rgba(13, 27, 62, 0.6); z-index:9999; display:flex; align-items:center; justify-content:center; backdrop-filter: blur(3px);";

    const modal = document.createElement("div");
    // 🛡️ THE FIX: Re-applying dark text color to ensure readability
    modal.style.cssText =
      "background:#fff; padding:24px; border-radius:12px; width:450px; max-width:90vw; box-shadow:0 10px 25px rgba(0,0,0,0.2); display:flex; flex-direction:column; gap:16px; color:#0D1B3E;";

    modal.innerHTML = `
      <div style="display:flex; justify-content:space-between; align-items:flex-start; border-bottom:1px solid #e2e8f0; padding-bottom:12px;">
        <div>
          <h3 style="margin:0 0 4px 0; font-size:18px; color:#0D1B3E;">Action: ${escHtml(entry.action || "Unknown")}</h3>
          <p style="margin:0; font-size:13px; color:#64748b; font-family:var(--font-mono);">${formatDateTime(entry.timestamp)}</p>
        </div>
        <button id="closeModalBtn" style="background:none; border:none; font-size:20px; cursor:pointer; color:#94a3b8;">&times;</button>
      </div>

      <div style="display:grid; grid-template-columns: 1fr 1fr; gap:12px; font-size:14px; color:#0D1B3E;">
        <div>
          <span style="color:#64748b; font-size:12px; text-transform:uppercase; font-weight:600;">Agent</span>
          <div style="font-weight:500;">${escHtml(currentAgent)}</div>
        </div>
        <div>
          <span style="color:#64748b; font-size:12px; text-transform:uppercase; font-weight:600;">Lead Info</span>
          <div style="font-weight:500;">${escHtml(entry.leadName || entry.leadId || "—")}</div>
        </div>
      </div>

      <div style="background:#f1f5f9; border-radius:6px; padding:12px;">
        <span style="color:#64748b; font-size:12px; text-transform:uppercase; font-weight:600;">Pacing Metric</span>
        <div style="font-family:var(--font-mono); font-size:13px; margin-top:4px; color:#3b82f6; font-weight:600;">
          ⏱️ ${timeSinceLast}
        </div>
      </div>

      <div>
        <span style="color:#64748b; font-size:12px; text-transform:uppercase; font-weight:600;">Full Note</span>
        <div style="background:#f8fafc; border:1px solid #e2e8f0; border-radius:6px; padding:12px; margin-top:4px; font-size:14px; min-height:80px; white-space:pre-wrap; line-height:1.5; color:#1a1a1a;">${escHtml(entry.notes || "No notes provided.")}</div>
      </div>
    `;

    overlay.appendChild(modal);
    document.body.appendChild(overlay);

    // Close logic
    const closeIt = () => overlay.remove();
    document.getElementById("closeModalBtn").onclick = closeIt;
    overlay.onclick = (e) => {
      if (e.target === overlay) closeIt();
    };
  }

  // Bind the delegated listener to the table body
  if (tbody) {
    tbody.addEventListener("click", (e) => {
      const tr = e.target.closest("tr");
      if (!tr || !tr.dataset.rawIndex) return;
      showActivityModal(parseInt(tr.dataset.rawIndex, 10));
    });
  }

  // Attach Event Listeners
  if (prevBtn)
    prevBtn.addEventListener("click", () => {
      if (currentPage > 1) {
        currentPage--;
        updateTable();
      }
    });
  if (nextBtn)
    nextBtn.addEventListener("click", () => {
      currentPage++;
      updateTable();
    });

  if (agentFilter)
    agentFilter.addEventListener("change", () => {
      currentPage = 1;
      updateTable();
    });
  if (actionFilter)
    actionFilter.addEventListener("change", () => {
      currentPage = 1;
      updateTable();
    });
  if (dateSort)
    dateSort.addEventListener("change", () => {
      currentPage = 1;
      updateTable();
    });

  if (startDateFilter)
    startDateFilter.addEventListener("change", () => {
      currentPage = 1;
      updateTable();
    });
  if (endDateFilter)
    endDateFilter.addEventListener("change", () => {
      currentPage = 1;
      updateTable();
    });

  // THE SMOOTH ANIMATION TOGGLE
  if (dateToggle) {
    dateToggle.addEventListener("change", (e) => {
      if (e.target.checked) {
        dateContainer.style.maxWidth = "350px";
        dateContainer.style.opacity = "1";
        dateContainer.style.pointerEvents = "auto";
      } else {
        dateContainer.style.maxWidth = "0px";
        dateContainer.style.opacity = "0";
        dateContainer.style.pointerEvents = "none";

        if (startDateFilter) startDateFilter.value = "";
        if (endDateFilter) endDateFilter.value = "";
        currentPage = 1;
        updateTable();
      }
    });
  }

  // Initialize on first load
  updateTable();
}

// ==========================================
// 🚀 1. SCRUB HUB (MAIN SHELL & CACHE)
// ==========================================
// Initialize cache if it doesn't exist yet
State.scrubFilters = State.scrubFilters || {
  batch: "all",
  state: "all",
  type: "all",
  sort: "newest",
};

// ==========================================
// 🚀 1. SCRUB HUB (MAIN SHELL & CACHE)
// ==========================================
// Initialize cache if it doesn't exist yet
State.scrubFilters = State.scrubFilters || {
  batch: "all",
  state: "all",
  type: "all",
  sort: "newest",
};

function renderScrubHub() {
  const badStatuses = ["FNQ", "Already Has Fiber", "Do Not Call"];

  const unscrubbedLeads = State.leads.filter((l) => {
    // 🚀 NEW: STRICT UNASSIGNED CHECK - Only show leads with no owner
    const isUnassigned = !l.assignedTo || l.assignedTo.trim() === "";
    if (!isUnassigned) return false;

    // Ensure bad leads pop off the queue instantly even without a BTN
    if (Config.terminalStatuses && Config.terminalStatuses.includes(l.status))
      return false;
    if (badStatuses.includes(l.status)) return false;

    return (l.btn || "").trim() === "";
  });

  const mainContent = document.getElementById("main-content");
  mainContent.innerHTML = "";

  const template = document.getElementById("tmpl-scrub-hub");
  if (!template) return;
  const clone = template.content.cloneNode(true);

  // Wire up the Daily Scrub Counter
  const scrubCountText = clone.getElementById("scrub-count-text");
  if (scrubCountText) {
    scrubCountText.textContent =
      typeof getMyScrubsToday === "function" ? getMyScrubsToday() : 0;
  }

  const countEl = clone.getElementById("scrub-hub-count");
  if (countEl) countEl.textContent = unscrubbedLeads.length;
  const sidebarBadge = document.getElementById("badge-scrubhub");
  if (sidebarBadge) {
    sidebarBadge.textContent = unscrubbedLeads.length;
    sidebarBadge.style.display =
      unscrubbedLeads.length > 0 ? "inline-block" : "none";
  }

  const queueContainer = clone.getElementById("scrub-queue-container");

  if (unscrubbedLeads.length === 0) {
    if (queueContainer) {
      queueContainer.innerHTML = `
        <div class="card" style="text-align:center; padding:60px 20px;">
          <div style="font-size:4rem; margin-bottom:20px;">✨</div>
          <h2 class="view-title">Queue Empty!</h2>
          <p style="color:var(--text-3); margin-bottom:24px;">All unassigned leads have BTNs or have been resolved.</p>
          <button class="btn-primary" onclick="this.innerHTML='Syncing...'; this.disabled=true; typeof loadAllData === 'function' ? loadAllData() : window.location.reload();">Check for Updates</button>
        </div>`;
    }
    mainContent.appendChild(clone);
    return;
  }

  const batches = [];
  let currentBatch = null;
  let legacyCount = 0;

  const sortedForBatches = [...unscrubbedLeads].sort((a, b) => {
    return (
      (b.createdAt ? new Date(b.createdAt).getTime() : 0) -
      (a.createdAt ? new Date(a.createdAt).getTime() : 0)
    );
  });

  sortedForBatches.forEach((l) => {
    if (!l.createdAt) {
      l._batchId = "legacy";
      legacyCount++;
      return;
    }
    const lTime = new Date(l.createdAt).getTime();
    if (!currentBatch) {
      currentBatch = { time: lTime, count: 1 };
      batches.push(currentBatch);
    } else {
      const diffMinutes = Math.abs(currentBatch.time - lTime) / 60000;
      if (diffMinutes <= 30) {
        currentBatch.count++;
      } else {
        currentBatch = { time: lTime, count: 1 };
        batches.push(currentBatch);
      }
    }
    l._batchId = currentBatch.time.toString();
  });

  const batchSelect = clone.getElementById("scrub-batch-select");
  const stateSelect = clone.getElementById("scrub-state-select");
  const typeSelect = clone.getElementById("scrub-type-select");
  const sortSelect = clone.getElementById("scrub-sort-select");
  const resetBtn = clone.getElementById("scrub-reset-filters");

  let viewMode = localStorage.getItem("RaimakScrubViewMode") || "list";
  const btnList = clone.getElementById("view-toggle-list");
  const btnGrid = clone.getElementById("view-toggle-grid");

  function applyViewModeStyling() {
    if (viewMode === "list") {
      btnList.style.background = "rgba(255,255,255,0.8)";
      btnList.style.color = "#0f172a";
      btnList.style.boxShadow = "0 1px 2px rgba(0,0,0,0.1)";
      btnGrid.style.background = "transparent";
      btnGrid.style.color = "rgba(255,255,255,0.7)";
      btnGrid.style.boxShadow = "none";
    } else {
      btnGrid.style.background = "rgba(255,255,255,0.8)";
      btnGrid.style.color = "#0f172a";
      btnGrid.style.boxShadow = "0 1px 2px rgba(0,0,0,0.1)";
      btnList.style.background = "transparent";
      btnList.style.color = "rgba(255,255,255,0.7)";
      btnList.style.boxShadow = "none";
    }
  }
  applyViewModeStyling();

  btnList.addEventListener("click", () => {
    viewMode = "list";
    localStorage.setItem("RaimakScrubViewMode", "list");
    applyViewModeStyling();
    updateQueue();
  });

  btnGrid.addEventListener("click", () => {
    viewMode = "grid";
    localStorage.setItem("RaimakScrubViewMode", "grid");
    applyViewModeStyling();
    updateQueue();
  });

  if (batchSelect) {
    const batchOptionsHTML = batches
      .map((b) => {
        const d = new Date(b.time);
        return `<option value="${b.time}">${d.getMonth() + 1}/${d.getDate()} @ ${d.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" })} (${b.count} leads)</option>`;
      })
      .join("");
    const legacyHTML =
      legacyCount > 0
        ? `<option value="legacy">Legacy / Unknown (${legacyCount} leads)</option>`
        : "";
    batchSelect.innerHTML =
      `<option value="all">Any Batch</option>` + batchOptionsHTML + legacyHTML;
  }

  function updateDropdowns() {
    const currentBatch = batchSelect ? batchSelect.value : "all";
    const currentState = stateSelect ? stateSelect.value : "all";
    const currentType = typeSelect ? typeSelect.value : "all";

    const availableLeads = unscrubbedLeads.filter(
      (l) => currentBatch === "all" || l._batchId === currentBatch,
    );

    const states = [
      ...new Set(
        availableLeads
          .map((l) => (l.state || "").trim().toUpperCase())
          .filter(Boolean),
      ),
    ].sort();
    const types = [
      ...new Set(
        availableLeads.map((l) => (l.leadType || "").trim()).filter(Boolean),
      ),
    ].sort();

    if (stateSelect) {
      stateSelect.innerHTML =
        `<option value="all">Any State</option>` +
        states
          .map((s) => `<option value="${escHtml(s)}">${escHtml(s)}</option>`)
          .join("");
      stateSelect.value = states.includes(currentState) ? currentState : "all";
    }

    if (typeSelect) {
      typeSelect.innerHTML =
        `<option value="all">Any Type</option>` +
        types
          .map((t) => `<option value="${escHtml(t)}">${escHtml(t)}</option>`)
          .join("");
      typeSelect.value = types.includes(currentType) ? currentType : "all";
    }
  }

  function updateQueue() {
    const selectedBatch = batchSelect ? batchSelect.value : "all";
    const selectedState = stateSelect ? stateSelect.value : "all";
    const selectedType = typeSelect ? typeSelect.value : "all";
    const selectedSort = sortSelect ? sortSelect.value : "newest";

    let filtered = unscrubbedLeads.filter((l) => {
      return (
        (selectedBatch === "all" || l._batchId === selectedBatch) &&
        (selectedState === "all" ||
          (l.state || "").toUpperCase() === selectedState) &&
        (selectedType === "all" || (l.leadType || "").trim() === selectedType)
      );
    });

    filtered.sort((a, b) => {
      const tA = a.createdAt ? new Date(a.createdAt).getTime() : 0;
      const tB = b.createdAt ? new Date(b.createdAt).getTime() : 0;
      return selectedSort === "newest" ? tB - tA : tA - tB;
    });

    const renderLimit = viewMode === "grid" ? 24 : 25;
    const displayLeads = filtered.slice(0, renderLimit);

    if (queueContainer) {
      queueContainer.innerHTML = "";

      if (filtered.length === 0) {
        queueContainer.innerHTML = `<div style="text-align:center; padding: 40px; color: #64748b;">No leads match these filters.</div>`;
        return;
      }

      if (viewMode === "list") {
        displayLeads.forEach((lead) =>
          queueContainer.appendChild(renderScrubCard(lead)),
        );
      } else {
        for (let i = 0; i < displayLeads.length; i += 4) {
          const chunk = displayLeads.slice(i, i + 4);
          queueContainer.appendChild(renderScrubGroup(chunk));
        }
      }

      if (filtered.length > renderLimit) {
        const remaining = filtered.length - renderLimit;
        const notice = document.createElement("div");
        notice.style.cssText =
          "text-align: center; padding: 20px; color: rgba(13, 27, 62, 0.7); font-size: 13px; font-weight: 600; background: rgba(255,255,255,0.4); border-radius: 8px; border: 1px dashed rgba(13, 27, 62, 0.2); margin-top: 10px;";
        notice.innerHTML = `Showing first ${renderLimit} leads matching filters. Scrub these to reveal the remaining ${remaining} leads.`;
        queueContainer.appendChild(notice);
      }
    }
  }

  [batchSelect, stateSelect, typeSelect, sortSelect].forEach((el) => {
    if (el)
      el.addEventListener("change", () => {
        if (el === batchSelect) {
          State.scrubFilters.batch = el.value;
          updateDropdowns();
        }
        if (el === stateSelect) State.scrubFilters.state = el.value;
        if (el === typeSelect) State.scrubFilters.type = el.value;
        if (el === sortSelect) State.scrubFilters.sort = el.value;
        updateQueue();
      });
  });

  if (resetBtn) {
    resetBtn.addEventListener("click", () => {
      if (batchSelect) batchSelect.value = "all";
      if (sortSelect) sortSelect.value = "newest";
      State.scrubFilters.batch = "all";
      State.scrubFilters.sort = "newest";
      updateDropdowns();

      if (stateSelect) stateSelect.value = "all";
      if (typeSelect) typeSelect.value = "all";
      State.scrubFilters.state = "all";
      State.scrubFilters.type = "all";
      updateQueue();
    });
  }

  // Restore cached values before final render
  if (batchSelect && State.scrubFilters.batch)
    batchSelect.value = State.scrubFilters.batch;
  if (sortSelect && State.scrubFilters.sort)
    sortSelect.value = State.scrubFilters.sort;
  updateDropdowns();

  if (stateSelect && State.scrubFilters.state) {
    const optionExists = Array.from(stateSelect.options).some(
      (opt) => opt.value === State.scrubFilters.state,
    );
    if (optionExists) stateSelect.value = State.scrubFilters.state;
  }
  if (typeSelect && State.scrubFilters.type) {
    const optionExists = Array.from(typeSelect.options).some(
      (opt) => opt.value === State.scrubFilters.type,
    );
    if (optionExists) typeSelect.value = State.scrubFilters.type;
  }

  updateQueue();
  mainContent.appendChild(clone);
}

// ==========================================
// 🚀 2. SCRUB CARD (LIST MODE)
// ==========================================
function renderScrubCard(lead) {
  const template = document.getElementById("tmpl-scrub-card");
  const clone = template.content.cloneNode(true);
  const cardEl = clone.firstElementChild;

  const elements = {
    leadTypeBadge: clone.getElementById("sc-lead-type"),
    nameDisplayWrap: clone.getElementById("sc-name-display-container"),
    displayName: clone.getElementById("sc-display-name"),
    nameEditWrap: clone.getElementById("sc-name-edit-container"),
    nameCloseBtn: clone.getElementById("sc-name-close-btn"),
    firstName: clone.getElementById("sc-first-name"),
    lastName: clone.getElementById("sc-last-name"),
    btn: clone.getElementById("sc-btn"),
    cbr: clone.getElementById("sc-cbr"),
    mrc: clone.getElementById("sc-mrc"),
    products: clone.getElementById("sc-products"),
    autopay: clone.getElementById("sc-autopay"),
    status: clone.getElementById("sc-status"),
    pendingWrap: clone.getElementById("sc-pending-date-wrap"), // 🚀 NEW
    callbackDate: clone.getElementById("sc-callback-date"), // 🚀 NEW
    notes: clone.getElementById("sc-notes"),
    pastNotes: clone.getElementById("sc-past-notes"),
    address: clone.getElementById("sc-address"),
    metaContainer: clone.getElementById("sc-meta-container"),
    saveBtn: clone.getElementById("sc-save-btn"),
  };

  Object.keys(elements).forEach((key) => {
    if (elements[key]) elements[key].id = `${elements[key].id}-${lead.id}`;
  });

  if (elements.leadTypeBadge) {
    elements.leadTypeBadge.textContent = lead.leadType
      ? `Staging: ${lead.leadType}`
      : "Staging: Unknown Type";
  }

  if (lead.address) {
    elements.address.textContent = `📍 ${lead.address}${lead.city ? ", " + lead.city : ""}${lead.state ? " " + lead.state : ""}${lead.zip ? " " + lead.zip : ""}`;
  } else {
    elements.address.style.display = "none";
  }

  const fName = lead.firstName || "";
  const lName =
    lead.lastName || (lead.name && !lead.firstName ? lead.name : "");
  const fullName = (fName + " " + lName).trim() || "Unknown Lead";

  if (elements.displayName) elements.displayName.textContent = fullName;
  if (elements.firstName) elements.firstName.value = fName;
  if (elements.lastName) elements.lastName.value = lName;

  if (elements.nameDisplayWrap) {
    elements.nameDisplayWrap.addEventListener("click", () => {
      elements.nameDisplayWrap.style.display = "none";
      if (elements.nameEditWrap) elements.nameEditWrap.style.display = "flex";
      if (elements.firstName) elements.firstName.focus();
    });
  }

  if (elements.nameCloseBtn) {
    elements.nameCloseBtn.addEventListener("click", () => {
      const updatedFName = elements.firstName
        ? elements.firstName.value.trim()
        : "";
      const updatedLName = elements.lastName
        ? elements.lastName.value.trim()
        : "";
      const updatedFullName =
        (updatedFName + " " + updatedLName).trim() || "Unknown Lead";

      if (elements.displayName)
        elements.displayName.textContent = updatedFullName;
      if (elements.nameEditWrap) elements.nameEditWrap.style.display = "none";
      if (elements.nameDisplayWrap)
        elements.nameDisplayWrap.style.display = "inline-flex";
    });
  }

  if (elements.btn) elements.btn.value = lead.btn || "";
  if (elements.cbr) elements.cbr.value = lead.cbr || "";
  if (elements.mrc) {
    elements.mrc.value =
      lead.currentMRC == 0 || lead.currentMRC === "0"
        ? ""
        : lead.currentMRC || "";
  }
  if (elements.autopay) elements.autopay.value = lead.autoPay || "None";

  // 🚀 STATUS DROPDOWN LISTENER
  if (elements.status) {
    elements.status.value = [
      "FNQ",
      "Already Has Fiber",
      "Do Not Call",
      "Pending Order",
    ].includes(lead.status)
      ? lead.status
      : "New";

    elements.status.addEventListener("change", (e) => {
      if (e.target.value === "Pending Order") {
        elements.pendingWrap.style.display = "block";
      } else {
        elements.pendingWrap.style.display = "none";
        elements.callbackDate.value = "";
      }
    });
  }

  if (
    elements.products &&
    typeof Config !== "undefined" &&
    Config.currentProducts
  ) {
    Config.currentProducts.forEach((p) => {
      const option = document.createElement("option");
      option.value = p;
      option.textContent = p;
      if (lead.currentProducts === p) option.selected = true;
      elements.products.appendChild(option);
    });
  }

  let metaHtml = "";
  if (lead.status)
    metaHtml += `<span class="feed-meta" style="margin-right:12px;">🚦 Status: ${escHtml(lead.status)}</span>`;
  if (elements.metaContainer) elements.metaContainer.innerHTML = metaHtml;

  if (lead.notes && lead.notes.trim() && elements.pastNotes) {
    elements.pastNotes.style.display = "block";
    const notesHtml = lead.notes
      .split("\n")
      .filter((l) => l.trim())
      .map((line) => {
        const match = line.match(/^\[(\d{2}\/\d{2}(?:\/\d{2})?)(.*?)\]\s*(.*)/);
        if (match) {
          const date = match[1];
          const agent = match[2] ? match[2].replace(/^\s*-\s*/, "") : "";
          const text = match[3];
          return `<div style="margin-bottom:8px;padding-bottom:8px;border-bottom:1px solid rgba(13,27,62,0.08)"><div style="display:flex;gap:8px;align-items:center;margin-bottom:3px"><span style="font-family:var(--font-mono);font-size:10px;color:#2563B0;font-weight:700;background:rgba(37,99,176,0.1);padding:1px 6px;border-radius:3px">${date}</span>${agent ? `<span style="font-family:var(--font-mono);font-size:10px;color:#6B85B0">${escHtml(agent)}</span>` : ""}</div><span style="font-size:13px;color:#1A2640">${escHtml(text)}</span></div>`;
        }
        return `<div style="margin-bottom:8px;padding-bottom:8px;border-bottom:1px solid rgba(13,27,62,0.08)"><div style="margin-bottom:3px"><span style="font-family:var(--font-mono);font-size:10px;color:#8EA5C8;background:rgba(142,165,200,0.15);padding:1px 6px;border-radius:3px">Legacy note</span></div><span style="font-size:13px;color:#4A6080">${escHtml(line)}</span></div>`;
      })
      .join("");
    elements.pastNotes.innerHTML = notesHtml;
  }

  elements.saveBtn.addEventListener("click", async () => {
    const newBtn = elements.btn ? elements.btn.value.trim() : "";
    const newCbr = elements.cbr ? elements.cbr.value.trim() : "";
    const newMrc = elements.mrc ? elements.mrc.value.trim() : "";
    const newProducts = elements.products ? elements.products.value : "";
    const newAutoPay = elements.autopay ? elements.autopay.value : "None";
    const newStatus = elements.status ? elements.status.value : "New";
    const newNoteText = elements.notes ? elements.notes.value.trim() : "";
    const pendingDateString = elements.callbackDate
      ? elements.callbackDate.value
      : "";

    const newFirstName = elements.firstName
      ? elements.firstName.value.trim()
      : "";
    const newLastName = elements.lastName ? elements.lastName.value.trim() : "";
    const newFullName = (newFirstName + " " + newLastName).trim();

    // 🚀 VALIDATION CHECKS
    const isBadLead = ["FNQ", "Already Has Fiber", "Do Not Call"].includes(
      newStatus,
    );
    const isPendingOrder = newStatus === "Pending Order";
    const isTerminalOrPending = isBadLead || isPendingOrder;

    if (!newBtn && !isTerminalOrPending) {
      return (
        typeof UI !== "undefined" &&
        UI.showToast(
          "A BTN is required unless marking as Bad Lead or Pending Order.",
          "warning",
        )
      );
    }

    if (isPendingOrder && !pendingDateString) {
      return (
        typeof UI !== "undefined" &&
        UI.showToast(
          "A Follow-Up Date is required for Pending Orders.",
          "warning",
        )
      );
    }

    let parsedCallback = null;
    if (pendingDateString) {
      parsedCallback = new Date(pendingDateString).toISOString();
    }

    elements.saveBtn.textContent = "Scrubbing...";
    elements.saveBtn.disabled = true;
    elements.saveBtn.style.opacity = "0.7";

    try {
      const user = State.currentUser || {};
      const activityEmail = (user.email || "").toLowerCase().trim();

      let currentPrev = lead.previousAgents || "";
      if (!currentPrev.includes("Scrubbed")) {
        currentPrev = currentPrev ? currentPrev + ", Scrubbed" : "Scrubbed";
      }

      const payload = {
        BTN: newBtn,
        CBR: newCbr,
        MonthlyRecurringCharge_x0028_MRC: newMrc,
        CurrentProducts: newProducts,
        AutoPay: newAutoPay,
        FirstName: newFirstName,
        LastName: newLastName,
        Title: newFullName,
        PreviousAgents: currentPrev,
        Status: isTerminalOrPending ? newStatus : "New",
      };

      if (parsedCallback) payload.CallbackDateTime = parsedCallback;

      // 🚀 THE GHOST FIX: If terminal or pending, permanently assign it to the scrubber!
      if (isTerminalOrPending && activityEmail) {
        payload.Agent_x0020_Assigned = activityEmail;
      }

      let finalNotes = lead.notes || "";
      if (newNoteText) {
        const today = new Date();
        const dateStamp =
          (today.getMonth() + 1).toString().padStart(2, "0") +
          "/" +
          today.getDate().toString().padStart(2, "0") +
          "/" +
          String(today.getFullYear()).slice(-2);
        const agentTag = user.name ? " - " + user.name : "";

        const apTag = newAutoPay !== "None" ? ` [AP: ${newAutoPay}]` : "";
        const stamped = `[${dateStamp}${agentTag}] Scrubbed${apTag}\n\n${newNoteText}`;

        finalNotes = finalNotes ? stamped + "\n" + finalNotes : stamped;
        payload.Notes = finalNotes;
      }

      await Graph.updateLead(lead.id, payload);
      await Graph.logActivity({
        LeadID: lead.id,
        Title: newFullName || "Unknown Lead",
        ActionType: isTerminalOrPending
          ? `Scrubbed (Status: ${newStatus})`
          : "Scrubbed (BTN Added)",
        AgentEmail: activityEmail,
        Notes: newNoteText
          ? `Status: ${newStatus}. AP: ${newAutoPay}. Note: ${newNoteText}`
          : `Status: ${newStatus}. AP: ${newAutoPay} during manual scrub.`,
      });

      lead.btn = newBtn;
      lead.cbr = newCbr;
      lead.currentMRC = newMrc;
      lead.currentProducts = newProducts;
      lead.autoPay = newAutoPay;
      lead.firstName = newFirstName;
      lead.lastName = newLastName;
      lead.name = newFullName;
      lead.previousAgents = currentPrev;
      lead.status = isTerminalOrPending ? newStatus : "New";
      if (isTerminalOrPending && activityEmail) lead.assignedTo = activityEmail; // RAM update
      if (parsedCallback) lead.callbackAt = parsedCallback; // RAM update
      if (newNoteText) lead.notes = finalNotes;

      if (typeof UI !== "undefined")
        UI.showToast("Lead scrubbed successfully!", "success");

      cardEl.classList.add("scrub-exit");
      setTimeout(() => {
        if (typeof renderScrubHub === "function") renderScrubHub();
      }, 250);
    } catch (err) {
      console.error("Scrub Error:", err);
      if (typeof UI !== "undefined")
        UI.showToast("Failed to scrub: " + err.message, "error");
      elements.saveBtn.textContent = "Save & Scrub ✓";
      elements.saveBtn.disabled = false;
      elements.saveBtn.style.opacity = "1";
    }
  });

  return clone;
}

// ==========================================
// 🚀 3. SCRUB GROUP (GRID MODE)
// ==========================================
function renderScrubGroup(leadsChunk) {
  const templateGroup = document.getElementById("tmpl-scrub-group");
  const cloneGroup = templateGroup.content.cloneNode(true);
  const groupEl = cloneGroup.firstElementChild;

  const gridContainer = cloneGroup.getElementById("sg-grid-container");
  const saveBtn = cloneGroup.getElementById("sg-save-batch-btn");
  const statusText = cloneGroup.getElementById("sg-status-text");

  statusText.textContent = `Ready to batch scrub ${leadsChunk.length} lead${leadsChunk.length > 1 ? "s" : ""}`;
  saveBtn.textContent = `Save ${leadsChunk.length} Leads ✓`;

  const miniTemplate = document.getElementById("tmpl-scrub-mini-card");

  leadsChunk.forEach((lead) => {
    const miniClone = miniTemplate.content.cloneNode(true);

    const elements = {
      address: miniClone.getElementById("scm-address"),
      leadType: miniClone.getElementById("scm-lead-type"),
      nameDisplayWrap: miniClone.getElementById("scm-name-display-container"),
      displayName: miniClone.getElementById("scm-display-name"),
      nameEditWrap: miniClone.getElementById("scm-name-edit-container"),
      nameCloseBtn: miniClone.getElementById("scm-name-close-btn"),
      firstName: miniClone.getElementById("scm-first-name"),
      lastName: miniClone.getElementById("scm-last-name"),
      btn: miniClone.getElementById("scm-btn"),
      cbr: miniClone.getElementById("scm-cbr"),
      mrc: miniClone.getElementById("scm-mrc"),
      products: miniClone.getElementById("scm-products"),
      autopay: miniClone.getElementById("scm-autopay"),
      status: miniClone.getElementById("scm-status"),
      pendingWrap: miniClone.getElementById("scm-pending-date-wrap"), // 🚀 NEW
      callbackDate: miniClone.getElementById("scm-callback-date"), // 🚀 NEW
      notes: miniClone.getElementById("scm-notes"),
    };

    Object.keys(elements).forEach((key) => {
      if (elements[key]) elements[key].id = `${elements[key].id}-${lead.id}`;
    });

    const city = lead.city ? lead.city.trim() : "";
    const state = lead.state ? lead.state.trim() : "";

    let fullLocation = lead.address || "Unknown Address";
    if (city && state) {
      fullLocation += ` | ${city}, ${state}`;
    } else if (city) {
      fullLocation += ` | ${city}`;
    } else if (state) {
      fullLocation += ` | ${state}`;
    }

    elements.address.textContent = fullLocation;
    elements.leadType.textContent = lead.leadType || "Unknown";

    const fName = lead.firstName || "";
    const lName =
      lead.lastName || (lead.name && !lead.firstName ? lead.name : "");
    const fullName = (fName + " " + lName).trim() || "Unknown Lead";

    if (elements.displayName) elements.displayName.textContent = fullName;
    if (elements.firstName) elements.firstName.value = fName;
    if (elements.lastName) elements.lastName.value = lName;

    if (elements.nameDisplayWrap) {
      elements.nameDisplayWrap.addEventListener("click", () => {
        elements.nameDisplayWrap.style.display = "none";
        if (elements.nameEditWrap) elements.nameEditWrap.style.display = "flex";
        if (elements.firstName) elements.firstName.focus();
      });
    }

    if (elements.nameCloseBtn) {
      elements.nameCloseBtn.addEventListener("click", () => {
        const updatedFName = elements.firstName
          ? elements.firstName.value.trim()
          : "";
        const updatedLName = elements.lastName
          ? elements.lastName.value.trim()
          : "";
        const updatedFullName =
          (updatedFName + " " + updatedLName).trim() || "Unknown Lead";

        if (elements.displayName)
          elements.displayName.textContent = updatedFullName;
        if (elements.nameEditWrap) elements.nameEditWrap.style.display = "none";
        if (elements.nameDisplayWrap)
          elements.nameDisplayWrap.style.display = "inline-flex";
      });
    }

    if (elements.btn) elements.btn.value = lead.btn || "";
    if (elements.cbr) elements.cbr.value = lead.cbr || "";
    if (elements.mrc) {
      elements.mrc.value =
        lead.currentMRC == 0 || lead.currentMRC === "0"
          ? ""
          : lead.currentMRC || "";
    }
    if (elements.autopay) elements.autopay.value = lead.autoPay || "None";

    // 🚀 GRID STATUS DROPDOWN LISTENER
    if (elements.status) {
      elements.status.value = [
        "FNQ",
        "Already Has Fiber",
        "Do Not Call",
        "Pending Order",
      ].includes(lead.status)
        ? lead.status
        : "New";

      elements.status.addEventListener("change", (e) => {
        if (e.target.value === "Pending Order") {
          elements.pendingWrap.style.display = "block";
        } else {
          elements.pendingWrap.style.display = "none";
          elements.callbackDate.value = "";
        }
      });
    }

    if (
      elements.products &&
      typeof Config !== "undefined" &&
      Config.currentProducts
    ) {
      Config.currentProducts.forEach((p) => {
        const option = document.createElement("option");
        option.value = p;
        option.textContent = p;
        if (lead.currentProducts === p) option.selected = true;
        elements.products.appendChild(option);
      });
    }

    gridContainer.appendChild(miniClone);
  });

  saveBtn.addEventListener("click", async () => {
    const batchUpdates = [];
    let validationFailed = false;

    leadsChunk.forEach((lead) => {
      if (validationFailed) return;

      const newBtn = document.getElementById(`scm-btn-${lead.id}`).value.trim();
      const newCbr = document.getElementById(`scm-cbr-${lead.id}`).value.trim();
      const newMrc = document.getElementById(`scm-mrc-${lead.id}`).value.trim();
      const newProducts = document.getElementById(
        `scm-products-${lead.id}`,
      ).value;
      const newAutoPay = document.getElementById(`scm-autopay-${lead.id}`)
        ? document.getElementById(`scm-autopay-${lead.id}`).value
        : "None";
      const newStatus = document.getElementById(`scm-status-${lead.id}`).value;
      const newNote = document
        .getElementById(`scm-notes-${lead.id}`)
        .value.trim();
      const pendingDateString = document.getElementById(
        `scm-callback-date-${lead.id}`,
      )
        ? document.getElementById(`scm-callback-date-${lead.id}`).value
        : "";

      const newFirstName = document
        .getElementById(`scm-first-name-${lead.id}`)
        .value.trim();
      const newLastName = document
        .getElementById(`scm-last-name-${lead.id}`)
        .value.trim();
      const newFullName = (newFirstName + " " + newLastName).trim();

      const isBadLead = ["FNQ", "Already Has Fiber", "Do Not Call"].includes(
        newStatus,
      );
      const isPendingOrder = newStatus === "Pending Order";
      const isTerminalOrPending = isBadLead || isPendingOrder;

      if (!newBtn && !isTerminalOrPending) {
        if (typeof UI !== "undefined")
          UI.showToast(
            `Validation failed: Lead at ${lead.address} is missing a BTN.`,
            "warning",
          );
        validationFailed = true;
        return;
      }

      if (isPendingOrder && !pendingDateString) {
        if (typeof UI !== "undefined")
          UI.showToast(
            `Validation failed: Lead at ${lead.address} is missing a Follow-Up Date.`,
            "warning",
          );
        validationFailed = true;
        return;
      }

      let parsedCallback = null;
      if (pendingDateString) {
        parsedCallback = new Date(pendingDateString).toISOString();
      }

      let currentPrev = lead.previousAgents || "";
      if (!currentPrev.includes("Scrubbed")) {
        currentPrev = currentPrev ? currentPrev + ", Scrubbed" : "Scrubbed";
      }

      batchUpdates.push({
        lead: lead,
        updates: {
          BTN: newBtn,
          CBR: newCbr,
          MonthlyRecurringCharge_x0028_MRC: newMrc,
          CurrentProducts: newProducts,
          AutoPay: newAutoPay,
          FirstName: newFirstName,
          LastName: newLastName,
          Title: newFullName,
          PreviousAgents: currentPrev,
          Status: isTerminalOrPending ? newStatus : "New",
          _noteContent: newNote,
          _parsedCallback: parsedCallback, // Passed through hidden property
        },
        isTerminalOrPending: isTerminalOrPending,
      });
    });

    if (validationFailed) return;

    saveBtn.textContent = "Saving...";
    saveBtn.disabled = true;
    saveBtn.style.opacity = "0.7";

    try {
      const user = State.currentUser || {};
      const activityEmail = (user.email || "").toLowerCase().trim();

      await Promise.all(
        batchUpdates.map(async (item) => {
          const payload = { ...item.updates };

          delete payload._noteContent;
          const callbackBackup = payload._parsedCallback;
          delete payload._parsedCallback;

          if (callbackBackup) payload.CallbackDateTime = callbackBackup;

          // 🚀 THE GHOST FIX BATCH: Assign it!
          if (item.isTerminalOrPending && activityEmail) {
            payload.Agent_x0020_Assigned = activityEmail;
          }

          let finalNotes = item.lead.notes || "";
          if (item.updates._noteContent) {
            const today = new Date();
            const dateStamp =
              (today.getMonth() + 1).toString().padStart(2, "0") +
              "/" +
              today.getDate().toString().padStart(2, "0") +
              "/" +
              String(today.getFullYear()).slice(-2);
            const agentTag = user.name ? " - " + user.name : "";

            const apTag =
              item.updates.AutoPay !== "None"
                ? ` [AP: ${item.updates.AutoPay}]`
                : "";
            const stamped = `[${dateStamp}${agentTag}] Scrubbed${apTag}\n\n${item.updates._noteContent}`;

            finalNotes = finalNotes ? stamped + "\n" + finalNotes : stamped;
            payload.Notes = finalNotes;
          }

          await Graph.updateLead(item.lead.id, payload);
          await Graph.logActivity({
            LeadID: item.lead.id,
            Title: item.updates.Title || "Unknown Lead",
            ActionType: item.isTerminalOrPending
              ? `Scrubbed (Status: ${item.updates.Status})`
              : "Scrubbed (BTN Added)",
            AgentEmail: activityEmail,
            Notes: item.updates._noteContent
              ? `Status: ${item.updates.Status}. AP: ${item.updates.AutoPay}. Note: ${item.updates._noteContent}`
              : `Status: ${item.updates.Status}. AP: ${item.updates.AutoPay} during manual scrub.`,
          });

          item.lead.btn = item.updates.BTN;
          item.lead.cbr = item.updates.CBR;
          item.lead.currentMRC = item.updates.MonthlyRecurringCharge_x0028_MRC;
          item.lead.currentProducts = item.updates.CurrentProducts;
          item.lead.autoPay = item.updates.AutoPay;
          item.lead.firstName = item.updates.FirstName;
          item.lead.lastName = item.updates.LastName;
          item.lead.name = item.updates.Title;
          item.lead.previousAgents = item.updates.PreviousAgents;
          item.lead.status = item.updates.Status;
          if (item.isTerminalOrPending && activityEmail)
            item.lead.assignedTo = activityEmail; // RAM update
          if (callbackBackup) item.lead.callbackAt = callbackBackup; // RAM update
          if (item.updates._noteContent) item.lead.notes = finalNotes;
        }),
      );

      if (typeof UI !== "undefined")
        UI.showToast(`Batch saved successfully!`, "success");

      groupEl.classList.add("scrub-exit");
      setTimeout(() => {
        if (typeof renderScrubHub === "function") renderScrubHub();
      }, 250);
    } catch (err) {
      console.error("Batch Scrub Error:", err);
      if (typeof UI !== "undefined")
        UI.showToast("Failed to save batch: " + err.message, "error");
      saveBtn.textContent = `Save ${leadsChunk.length} Leads ✓`;
      saveBtn.disabled = false;
      saveBtn.style.opacity = "1";
    }
  });

  return cloneGroup;
}
// ============================================================
//  STATS PAGE
// ============================================================
function renderStats() {
  const currentUser = State.currentUser;
  if (!currentUser || !currentUser.email) return;

  const appContainer = document.getElementById("main-content");
  appContainer.innerHTML = "";

  const template = document.getElementById("tmpl-stats-page");
  const clone = template.content.cloneNode(true);
  appContainer.appendChild(clone);

  const adminControls = document.getElementById("admin-stats-controls");
  const agentSelect = document.getElementById("stats-agent-select");
  const timeframeSelect = document.getElementById("stats-timeframe-select");

  const refreshData = () => {
    // Now grabs 'all' if selected, otherwise target email
    const targetEmail =
      isAdmin() && agentSelect.value ? agentSelect.value : currentUser.email;
    const timeframe = timeframeSelect.value;
    paintStats(targetEmail, timeframe);
  };

  timeframeSelect.addEventListener("change", refreshData);

  if (isAdmin()) {
    adminControls.style.display = "flex";

    // 🌟 THE FIX: Inject the "All Agents" option first
    const allOption = document.createElement("option");
    allOption.value = "all";
    allOption.textContent = "-- All Agents (Floor Total) --";
    agentSelect.appendChild(allOption);

    const agents = (State.agentScores || [])
      .map((s) => ({
        name: s.AgentName || "Unknown",
        email: s.AgentEmail || "",
      }))
      .filter((a) => a.email !== "")
      .sort((a, b) => a.name.localeCompare(b.name));

    const seenEmails = new Set();

    agents.forEach((agent) => {
      const safeEmail = agent.email.toLowerCase().trim();
      if (seenEmails.has(safeEmail)) return;
      seenEmails.add(safeEmail);

      const option = document.createElement("option");
      option.value = agent.email;
      option.textContent = agent.name;

      // Select the current user by default so they see their own stats first
      if (safeEmail === currentUser.email.toLowerCase().trim()) {
        option.selected = true;
      }
      agentSelect.appendChild(option);
    });

    agentSelect.addEventListener("change", refreshData);
  }

  refreshData();
}

function paintStats(email, timeframe) {
  const stats = getAgentStats(email, timeframe);

  let timeLabel = "(Today)";
  if (timeframe === "week") timeLabel = "(Past 7 Days)";
  if (timeframe === "month") timeLabel = "(Past 30 Days)";
  if (timeframe === "all") timeLabel = "(All Time)";

  let salesSubtext = "";
  let touchesSubtext = "";
  let rateSubtext = "";

  if (email === "all" && stats.leaderboard && stats.leaderboard.length > 0) {
    const topSales = [...stats.leaderboard].sort(
      (a, b) => b.sales - a.sales,
    )[0];
    const topTouches = [...stats.leaderboard].sort(
      (a, b) => b.touches - a.touches,
    )[0];

    // 🛡️ THE TROPHY THRESHOLD: Require at least 5 touches to win the Close Rate award
    const eligibleForRate = stats.leaderboard.filter((a) => a.touches >= 5);
    const topRate =
      eligibleForRate.length > 0
        ? eligibleForRate.sort((a, b) => b.rate - a.rate)[0]
        : null;

    if (topSales && topSales.sales > 0) {
      salesSubtext = `<br><span style="font-size:12px; font-weight:600; color:#10b981;">🏆 Top: ${escHtml(topSales.name)} (${topSales.sales})</span>`;
    }
    if (topTouches && topTouches.touches > 0) {
      touchesSubtext = `<br><span style="font-size:12px; font-weight:600; color:#f59e0b;">🔥 Top: ${escHtml(topTouches.name)} (${topTouches.touches})</span>`;
    }
    if (topRate && topRate.rate > 0) {
      rateSubtext = `<br><span style="font-size:12px; font-weight:600; color:#8b5cf6;">🎯 Top: ${escHtml(topRate.name)} (${topRate.rate}%)</span>`;
    }
  } else if (
    email !== "all" &&
    timeframe === "day" &&
    stats.personalBestSales > 0
  ) {
    salesSubtext = `<br><span style="font-size:12px; font-weight:600; color:#8b5cf6;">⭐ Record: ${stats.personalBestSales} (${stats.personalBestDate})</span>`;
  }

  document.getElementById("label-sales").innerHTML =
    `Sales ${timeLabel} ${salesSubtext}`;
  document.getElementById("label-touches").innerHTML =
    `Leads Touched ${timeLabel} ${touchesSubtext}`;
  document.getElementById("label-conversion").innerHTML =
    `Close Rate ${timeLabel} ${rateSubtext}`;

  const animateValue = (id, endVal, isPercent = false) => {
    const obj = document.getElementById(id);
    if (!obj) return;

    if (
      endVal === undefined ||
      endVal === null ||
      (typeof endVal === "number" && isNaN(endVal))
    ) {
      endVal = 0;
    }

    let startTimestamp = null;
    const duration = 600;

    const step = (timestamp) => {
      if (!startTimestamp) startTimestamp = timestamp;
      const progress = Math.min((timestamp - startTimestamp) / duration, 1);

      if (isPercent) {
        const rawPercent = parseFloat(endVal) || 0;
        const currentPercent = (progress * rawPercent).toFixed(1);
        obj.textContent = currentPercent + "%";
      } else {
        const currentVal = Math.floor(progress * endVal);
        obj.textContent = currentVal;
      }

      if (progress < 1) window.requestAnimationFrame(step);
      else obj.textContent = endVal;
    };
    window.requestAnimationFrame(step);
  };

  animateValue("stat-sales-timeframe", stats.salesTimeframe);
  animateValue("stat-touches-timeframe", stats.uniqueLeadsTimeframe);
  animateValue("stat-sales-total", stats.salesTotal);
  animateValue("stat-conversion", stats.conversionRate, true);

  document.getElementById("stat-actions-timeframe").textContent =
    stats.touchesTimeframe;
  animateValue("stat-current-points", stats.currentPoints);

  if (timeframe === "day") {
    document.getElementById("stat-avg-daily").textContent = "--";
  } else {
    animateValue("stat-avg-daily", stats.avgDailyLeads);
  }

  // ==========================================
  // CHART GENERATION LOGIC
  // ==========================================
  const chartsContainer = document.getElementById("stats-charts-container");

  if (timeframe === "day" || stats.trends.labels.length <= 1) {
    chartsContainer.style.display = "none";
  } else {
    chartsContainer.style.display = "block";
    window._chartInstances = window._chartInstances || {};

    const drawChart = (
      canvasId,
      title,
      dataArray,
      colorStr,
      isPercent = false,
    ) => {
      if (window._chartInstances[canvasId]) {
        window._chartInstances[canvasId].destroy();
      }

      const canvasEl = document.getElementById(canvasId);
      if (!canvasEl) return;

      const ctx = canvasEl.getContext("2d");
      const gradient = ctx.createLinearGradient(0, 0, 0, 300);
      gradient.addColorStop(0, colorStr + "66");
      gradient.addColorStop(1, colorStr + "00");

      window._chartInstances[canvasId] = new Chart(ctx, {
        type: "line",
        data: {
          labels: stats.trends.labels,
          datasets: [
            {
              label: title,
              data: dataArray,
              borderColor: colorStr,
              backgroundColor: gradient,
              borderWidth: 3,
              fill: true,
              pointBackgroundColor: "#ffffff",
              pointBorderColor: colorStr,
              pointBorderWidth: 2,
              pointRadius: 4,
              pointHoverRadius: 6,
              tension: 0.4,
            },
          ],
        },
        options: {
          responsive: true,
          plugins: {
            legend: { display: false },
            title: { display: true, text: title },
          },
          scales: {
            y: {
              beginAtZero: true,
              ticks: {
                callback: function (value) {
                  return isPercent ? value + "%" : value;
                },
              },
            },
          },
        },
      });
    };

    drawChart("chart-sales", "Daily Sales", stats.trends.sales, "#10b981");
    drawChart(
      "chart-touches",
      "Daily Leads Touched",
      stats.trends.touches,
      "#f59e0b",
    );
    drawChart(
      "chart-conversion",
      "Daily Close Rate (%)",
      stats.trends.rates,
      "#8b5cf6",
      true,
    );
  }

  // ==========================================
  // LEADERBOARD INJECTION LOGIC
  // ==========================================
  let lbContainer = document.getElementById("stats-leaderboard-card");

  if (!lbContainer) {
    lbContainer = document.createElement("div");
    lbContainer.id = "stats-leaderboard-card";
    lbContainer.className = "card";
    lbContainer.style.marginTop = "24px";

    if (chartsContainer) {
      chartsContainer.parentNode.insertBefore(
        lbContainer,
        chartsContainer.nextSibling,
      );
    } else {
      document.getElementById("main-content").appendChild(lbContainer);
    }
  }

  if (email !== "all" || !stats.leaderboard || stats.leaderboard.length === 0) {
    lbContainer.style.display = "none";
  } else {
    lbContainer.style.display = "block";
    const topPerformers = stats.leaderboard.slice(0, 5);

    lbContainer.innerHTML = `
      <div class="card-header">
        <h2 class="card-title">Top Performers ${timeLabel}</h2>
      </div>
      <div class="table-wrap">
        <table class="data-table">
          <thead>
            <tr>
              <th style="width: 60px;">Rank</th>
              <th>Agent</th>
              <th>Sales</th>
              <th>Leads Touched</th>
              <th>Close Rate</th>
            </tr>
          </thead>
          <tbody>
            ${topPerformers
              .map((agent, index) => {
                const rankDisplay = index === 0 ? "🏆 1" : index + 1;
                return `
              <tr>
                <td><span class="top5-rank rank-${index + 1}">${rankDisplay}</span></td>
                <td style="font-weight: 600; color: #0D1B3E;">${escHtml(agent.name)}</td>
                <td style="color: #10b981; font-weight: bold;">${agent.sales}</td>
                <td class="td-mono">${agent.touches}</td>
                <td style="color: #8b5cf6; font-weight: 600;">${agent.rate}%</td>
              </tr>
            `;
              })
              .join("")}
          </tbody>
        </table>
      </div>
    `;
  }
}

function getAgentStats(targetInput, timeframe = "day") {
  const rawTarget = targetInput.toLowerCase().trim();
  const isAllAgents = rawTarget === "all";

  // 🚀 THE FIX: Force the incoming target to be the official email!
  // This way, whether the app passes "Jessica Smith" or "j.smith@raimak.com",
  // the stats engine always compares apples to apples.
  const target = isAllAgents
    ? "all"
    : AgentDirectory.getEmail(rawTarget).toLowerCase();

  const now = Date.now();
  let startMs = 0;

  if (timeframe === "day") {
    const today = new Date();
    today.setHours(0, 0, 0, 0);
    startMs = today.getTime();
  } else if (timeframe === "week") {
    startMs = now - 7 * 24 * 60 * 60 * 1000;
  } else if (timeframe === "month") {
    startMs = now - 30 * 24 * 60 * 60 * 1000;
  }

  let salesTimeframe = 0;
  let salesTotal = 0;
  let touchesTimeframe = 0;
  let uniqueLeadsTouchedTimeframe = new Set();

  let uniqueSalesTotal = new Set();
  let uniqueSalesTimeframe = new Set();
  let seenDailyActions = new Set();

  let dailyMap = {};
  let agentMap = {};

  (State.activityLog || []).forEach((log) => {
    const rawAgentInput = (log.agentEmail || log.agent || "")
      .toLowerCase()
      .trim();
    if (!rawAgentInput) return;

    // 1. Get the official email
    const finalEmail = AgentDirectory.getEmail(rawAgentInput).toLowerCase();
    // 2. Get the official display name
    const knownName = AgentDirectory.getName(finalEmail);

    const logEmail = finalEmail;

    // 🚀 Now this safely compares two perfectly standardized emails
    if (!isAllAgents && logEmail !== target) return;
    if (!log.action || !log.action.includes("Status:")) return;

    const logMs =
      typeof log.timestamp === "number"
        ? log.timestamp
        : Date.parse(log.timestamp);
    if (isNaN(logMs)) return;

    const isInTimeframe = logMs >= startMs;

    let dateKey = "";
    if (isInTimeframe) {
      const d = new Date(logMs);
      dateKey = `${d.getMonth() + 1}/${d.getDate()}`;
      if (!dailyMap[dateKey]) {
        dailyMap[dateKey] = {
          sales: 0,
          touches: 0,
          uniqueLeads: new Set(),
          timestamp: d.setHours(0, 0, 0, 0),
        };
      }

      if (isAllAgents && !agentMap[logEmail]) {
        agentMap[logEmail] = {
          name: knownName, // Use our perfectly capitalized name
          sales: 0,
          uniqueLeads: new Set(),
        };
      }
    }

    const trueLeadId = log.leadId || log.LeadId || log.LeadID;
    const fallbackName = log.leadName || log.Title || "Unknown";
    const rawKey = trueLeadId || fallbackName;
    const uniqueKey = String(rawKey).toLowerCase().trim();

    if (!uniqueKey || uniqueKey === "unknown") return;

    const dedupeKey = `${uniqueKey}-${log.action}-${dateKey}`;
    if (seenDailyActions.has(dedupeKey)) return;
    seenDailyActions.add(dedupeKey);

    if (isInTimeframe) {
      touchesTimeframe++;
      uniqueLeadsTouchedTimeframe.add(uniqueKey);
      if (dateKey) dailyMap[dateKey].uniqueLeads.add(uniqueKey);

      if (isAllAgents && agentMap[logEmail]) {
        agentMap[logEmail].uniqueLeads.add(uniqueKey);
      }
    }

    if (log.action.includes("Sold")) {
      if (!uniqueSalesTotal.has(uniqueKey)) {
        uniqueSalesTotal.add(uniqueKey);
        salesTotal++;
      }
      if (isInTimeframe && !uniqueSalesTimeframe.has(uniqueKey)) {
        uniqueSalesTimeframe.add(uniqueKey);
        salesTimeframe++;
        if (dateKey) dailyMap[dateKey].sales++;

        if (isAllAgents && agentMap[logEmail]) {
          agentMap[logEmail].sales++;
        }
      }
    }
  });

  const sortedDays = Object.values(dailyMap).sort(
    (a, b) => a.timestamp - b.timestamp,
  );
  const trends = { labels: [], sales: [], touches: [], rates: [] };

  sortedDays.forEach((day) => {
    const d = new Date(day.timestamp);
    trends.labels.push(`${d.getMonth() + 1}/${d.getDate()}`);
    trends.sales.push(day.sales);
    trends.touches.push(day.uniqueLeads.size);
    trends.rates.push(
      day.uniqueLeads.size > 0
        ? parseFloat(((day.sales / day.uniqueLeads.size) * 100).toFixed(1))
        : 0,
    );
  });

  const activeDays =
    Object.keys(dailyMap).length > 0 ? Object.keys(dailyMap).length : 1;
  let totalDailyUniqueTouches = 0;

  Object.values(dailyMap).forEach((day) => {
    totalDailyUniqueTouches += day.uniqueLeads.size;
  });

  const avgDailyLeads = Math.round(totalDailyUniqueTouches / activeDays);

  let currentPoints = 0;
  if (isAllAgents) {
    currentPoints = (State.agentScores || []).reduce(
      (sum, s) => sum + (s.CurrentPoints || 0),
      0,
    );
  } else {
    // 🚀 UPGRADE: Force the score loop to use the Directory too!
    const scoreRow = (State.agentScores || []).find((s) => {
      const scoreEmail = AgentDirectory.getEmail(
        s.AgentEmail || s.AgentName || "",
      ).toLowerCase();
      return scoreEmail === target;
    });
    currentPoints = scoreRow ? scoreRow.CurrentPoints : 0;
  }

  let leaderboard = [];
  if (isAllAgents) {
    leaderboard = Object.values(agentMap)
      .map((a) => {
        const touches = a.uniqueLeads.size;
        const rate = touches > 0 ? ((a.sales / touches) * 100).toFixed(1) : 0;
        return {
          name: a.name,
          sales: a.sales,
          touches: touches,
          rate: parseFloat(rate),
        };
      })
      .sort((a, b) => b.sales - a.sales || b.rate - a.rate);
  }

  let personalBestSales = 0;
  let personalBestDate = "";

  if (!isAllAgents && timeframe === "day") {
    const allTimeSalesMap = {};
    const recordTracker = new Set();

    (State.activityLog || []).forEach((log) => {
      const rawAgent = (log.agentEmail || log.agent || "").toLowerCase().trim();

      const standardizedEmail = AgentDirectory.getEmail(rawAgent).toLowerCase();

      // 🚀 Now perfectly matches the normalized target
      if (
        standardizedEmail !== target ||
        !log.action ||
        !log.action.includes("Sold")
      )
        return;

      const logMs =
        typeof log.timestamp === "number"
          ? log.timestamp
          : Date.parse(log.timestamp);
      if (isNaN(logMs)) return;

      const uniqueKey = String(
        log.leadId || log.LeadId || log.leadName || log.Title || "unknown",
      )
        .toLowerCase()
        .trim();
      if (!uniqueKey || uniqueKey === "unknown") return;

      const d = new Date(logMs);
      const dateKey = `${d.getMonth() + 1}/${d.getDate()}/${d.getFullYear()}`;
      const dedupeKey = `${uniqueKey}-${dateKey}`;

      if (!recordTracker.has(dedupeKey)) {
        recordTracker.add(dedupeKey);
        allTimeSalesMap[dateKey] = (allTimeSalesMap[dateKey] || 0) + 1;

        if (allTimeSalesMap[dateKey] > personalBestSales) {
          personalBestSales = allTimeSalesMap[dateKey];
          personalBestDate = `${d.getMonth() + 1}/${d.getDate()}`;
        }
      }
    });
  }

  return {
    salesTimeframe,
    salesTotal,
    touchesTimeframe,
    uniqueLeadsTimeframe: uniqueLeadsTouchedTimeframe.size,
    conversionRate:
      uniqueLeadsTouchedTimeframe.size > 0
        ? ((salesTimeframe / uniqueLeadsTouchedTimeframe.size) * 100).toFixed(
            1,
          ) + "%"
        : "0%",
    avgDailyLeads,
    currentPoints,
    trends,
    leaderboard,
    personalBestSales,
    personalBestDate,
  };
}

// Global variable to track the hold-to-redeem timer
let shopHoldTimer = null;

function renderShop() {
  const mainContent = document.getElementById("main-content");
  const template = document.getElementById("tmpl-shop");

  if (!template) return;
  mainContent.innerHTML = "";
  const shopView = template.content.cloneNode(true);

  const currentPoints = Points.currentBalance || 0;

  const balanceDisplay = shopView.querySelector("#shop-current-balance");
  if (balanceDisplay) balanceDisplay.innerText = currentPoints.toLocaleString();

  const catalog = [
    // ==========================================
    // 🥉 $25 REWARD TIER (11,250 Points)
    // ==========================================

    // update the amazon_25 value on both this script and in the power automate reward map to the proper value after testing
    { id: "amazon_25", name: "$25 Amazon Gift Card", cost: 11250, icon: "📦" },
    { id: "amc_25", name: "$25 AMC Theatres", cost: 11250, icon: "🍿" },
    { id: "apple_25", name: "$25 Apple Gift Card", cost: 11250, icon: "🍎" },
    { id: "doordash_25", name: "$25 DoorDash", cost: 11250, icon: "🍔" },
    { id: "dunkin_25", name: "$25 Dunkin'", cost: 11250, icon: "🍩" },
    { id: "ebay_25", name: "$25 eBay", cost: 11250, icon: "🛍️" },
    { id: "googleplay_25", name: "$25 Google Play", cost: 11250, icon: "📱" },
    { id: "playstation_25", name: "$25 PlayStation", cost: 11250, icon: "🎮" },
    { id: "samsclub_25", name: "$25 Sam's Club", cost: 11250, icon: "🛒" },
    { id: "starbucks_25", name: "$25 Starbucks", cost: 11250, icon: "☕" },
    { id: "target_25", name: "$25 Target", cost: 11250, icon: "🎯" },
    { id: "ubereats_25", name: "$25 Uber Eats", cost: 11250, icon: "🚗" },
    { id: "visa_25", name: "$25 Visa Virtual Card", cost: 11250, icon: "💳" },
    { id: "walmart_25", name: "$25 Walmart", cost: 11250, icon: "🏪" },
    { id: "xbox_25", name: "$25 Xbox", cost: 11250, icon: "🟩" },

    // ==========================================
    // 🥈 $50 REWARD TIER (20,750 Points)
    // ==========================================
    { id: "amazon_50", name: "$50 Amazon Gift Card", cost: 20750, icon: "📦" },
    { id: "amc_50", name: "$50 AMC Theatres", cost: 20750, icon: "🍿" },
    { id: "apple_50", name: "$50 Apple Gift Card", cost: 20750, icon: "🍎" },
    { id: "doordash_50", name: "$50 DoorDash", cost: 20750, icon: "🍔" },
    { id: "dunkin_50", name: "$50 Dunkin'", cost: 20750, icon: "🍩" },
    { id: "ebay_50", name: "$50 eBay", cost: 20750, icon: "🛍️" },
    { id: "googleplay_50", name: "$50 Google Play", cost: 20750, icon: "📱" },
    { id: "playstation_50", name: "$50 PlayStation", cost: 20750, icon: "🎮" },
    { id: "samsclub_50", name: "$50 Sam's Club", cost: 20750, icon: "🛒" },
    { id: "starbucks_50", name: "$50 Starbucks", cost: 20750, icon: "☕" },
    { id: "target_50", name: "$50 Target", cost: 20750, icon: "🎯" },
    { id: "ubereats_50", name: "$50 Uber Eats", cost: 20750, icon: "🚗" },
    { id: "visa_50", name: "$50 Visa Virtual Card", cost: 20750, icon: "💳" },
    { id: "walmart_50", name: "$50 Walmart", cost: 20750, icon: "🏪" },
    { id: "xbox_50", name: "$50 Xbox", cost: 20750, icon: "🟩" },

    // ==========================================
    // 🥇 $100 REWARD TIER (38,500 Points)
    // ==========================================
    {
      id: "amazon_100",
      name: "$100 Amazon Gift Card",
      cost: 38500,
      icon: "📦",
    },
    { id: "amc_100", name: "$100 AMC Theatres", cost: 38500, icon: "🍿" },
    { id: "apple_100", name: "$100 Apple Gift Card", cost: 38500, icon: "🍎" },
    { id: "doordash_100", name: "$100 DoorDash", cost: 38500, icon: "🍔" },
    { id: "dunkin_100", name: "$100 Dunkin'", cost: 38500, icon: "🍩" },
    { id: "ebay_100", name: "$100 eBay", cost: 38500, icon: "🛍️" },
    { id: "googleplay_100", name: "$100 Google Play", cost: 38500, icon: "📱" },
    {
      id: "playstation_100",
      name: "$100 PlayStation",
      cost: 38500,
      icon: "🎮",
    },
    { id: "samsclub_100", name: "$100 Sam's Club", cost: 38500, icon: "🛒" },
    { id: "starbucks_100", name: "$100 Starbucks", cost: 38500, icon: "☕" },
    { id: "target_100", name: "$100 Target", cost: 38500, icon: "🎯" },
    { id: "ubereats_100", name: "$100 Uber Eats", cost: 38500, icon: "🚗" },
    { id: "visa_100", name: "$100 Visa Virtual Card", cost: 38500, icon: "💳" },
    { id: "walmart_100", name: "$100 Walmart", cost: 38500, icon: "🏪" },
    { id: "xbox_100", name: "$100 Xbox", cost: 38500, icon: "🟩" },
  ];

  // 1. Split the catalog into tiers
  const tier25 = catalog.filter((item) => item.cost <= 11250);
  const tier50 = catalog.filter((item) => item.cost === 20750);
  const tier100 = catalog.filter((item) => item.cost === 38500);

  // 2. Helper function containing your exact card logic
  function renderGrid(items) {
    return `
      <div class="shop-grid" style="display: grid; grid-template-columns: repeat(auto-fill, minmax(240px, 1fr)); gap: 16px;">
        ${items
          .map(function (item) {
            const canAfford = currentPoints >= item.cost;
            const isLegendary = item.cost >= 21000;
            const isWayOutOfReach = currentPoints < item.cost * 0.7;

            // Generate a random negative delay between 0s and -3s
            const shineDelay = isLegendary
              ? `-${(Math.random() * 3).toFixed(2)}s`
              : "0s";

            const btnClass = canAfford
              ? "btn-primary btn-hold"
              : "btn-disabled";
            const cardClass = `card shop-item ${isLegendary ? "card-legendary" : ""}`;

            // We drop the opacity of the main content if it's locked so the padlock stands out
            const mainOpacity = isWayOutOfReach
              ? "0.3"
              : canAfford
                ? "1"
                : "0.7";
            const cardBorder = canAfford
              ? isLegendary
                ? ""
                : "#10B981"
              : "#94A3B8";

            return `
          <div class="shop-item-wrapper" 
               onmousemove="handleCardTilt(event, this)" 
               onmouseleave="resetCardTilt(this)">
               
            <div class="${cardClass}" id="card-${item.id}"
                 style="text-align: center; padding: 24px; border: 1px solid #E2E8F0; ${cardBorder ? `border-top: 4px solid ${cardBorder};` : ""} --shine-delay: ${shineDelay};">
              
              ${
                isWayOutOfReach
                  ? `
                <div class="frosted-overlay" style="transform: translateZ(30px);">
                  <div class="lock-icon">🔒</div>
                  <div class="lock-text">LOCKED</div>
                </div>
              `
                  : ""
              }

              <div style="opacity: ${mainOpacity}; transition: opacity 0.3s;">
                <div style="font-size: 40px; margin-bottom: 12px; transform: translateZ(20px);">${item.icon}</div>
                <h3 style="margin-bottom: 8px; color: ${canAfford ? "#0D1B3E" : "#64748B"}; transform: translateZ(15px);">${item.name}</h3>
                <p style="color: ${canAfford ? (isLegendary ? "#EAB308" : "#10B981") : "#94A3B8"}; font-weight: bold; margin-bottom: 16px; transform: translateZ(10px);">
                  ${item.cost.toLocaleString()} Points
                </p>
              </div>
              
              <button class="btn ${btnClass}" style="width: 100%; transform: translateZ(25px);" 
                      onmousedown="startHoldToRedeem('${item.id}', ${item.cost}, this)" 
                      onmouseup="cancelHoldToRedeem(this)" 
                      onmouseleave="cancelHoldToRedeem(this)"
                      ontouchstart="startHoldToRedeem('${item.id}', ${item.cost}, this)"
                      ontouchend="cancelHoldToRedeem(this)">
                <div class="btn-fill"></div>
                <span class="btn-text">${canAfford ? "Hold to Redeem" : "Need more points"}</span>
              </button>
            </div>
          </div>`;
          })
          .join("")}
      </div>`;
  }

  // 3. Inject the tiered layout into the original grid container
  const gridContainer = shopView.querySelector(".shop-grid");
  if (gridContainer) {
    // Strip original class so it acts as a block wrapper, not a CSS grid
    gridContainer.className = "shop-tiers-container";
    gridContainer.style.display = "block";

    gridContainer.innerHTML = `
      <!-- BRONZE TIER -->
      <div style="display: flex; justify-content: space-between; align-items: center; padding: 12px 20px; border-radius: 8px; margin: 8px 0 16px 0; color: #fff; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1); background: linear-gradient(135deg, #b87333 0%, #d49a6a 100%); border-bottom: 3px solid #8c5523;">
        <h2 style="margin: 0; font-size: 18px; font-weight: 700;">🥉 $25 Rewards</h2>
        <span style="font-family: var(--font-mono, monospace); font-size: 14px; font-weight: 600; background: rgba(255,255,255,0.2); padding: 4px 10px; border-radius: 20px;">11,250 PTS</span>
      </div>
      ${renderGrid(tier25)}

      <!-- SILVER TIER -->
      <div style="display: flex; justify-content: space-between; align-items: center; padding: 12px 20px; border-radius: 8px; margin: 32px 0 16px 0; color: #fff; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1); background: linear-gradient(135deg, #718096 0%, #a0aec0 100%); border-bottom: 3px solid #4a5568;">
        <h2 style="margin: 0; font-size: 18px; font-weight: 700;">🥈 $50 Rewards</h2>
        <span style="font-family: var(--font-mono, monospace); font-size: 14px; font-weight: 600; background: rgba(255,255,255,0.2); padding: 4px 10px; border-radius: 20px;">20,750 PTS</span>
      </div>
      ${renderGrid(tier50)}

      <!-- GOLD TIER -->
      <div style="display: flex; justify-content: space-between; align-items: center; padding: 12px 20px; border-radius: 8px; margin: 32px 0 16px 0; color: #fff; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.1); background: linear-gradient(135deg, #d4af37 0%, #f3e5ab 100%); border-bottom: 3px solid #aa8c2c;">
        <h2 style="margin: 0; font-size: 18px; font-weight: 700;">🥇 $100 Rewards</h2>
        <span style="font-family: var(--font-mono, monospace); font-size: 14px; font-weight: 600; background: rgba(255,255,255,0.2); padding: 4px 10px; border-radius: 20px;">38,500 PTS</span>
      </div>
      ${renderGrid(tier100)}
    `;
  }

  mainContent.appendChild(shopView);
}

// --- 🎮 3D TILT ENGINE ---
function handleCardTilt(e, wrapper) {
  const card = wrapper.querySelector(".shop-item");
  const rect = wrapper.getBoundingClientRect();

  const x = e.clientX - rect.left;
  const y = e.clientY - rect.top;
  const centerX = rect.width / 2;
  const centerY = rect.height / 2;

  const rotateX = ((y - centerY) / centerY) * -8;
  const rotateY = ((x - centerX) / centerX) * 8;

  card.style.transition = "none";
  card.style.transform = `rotateX(${rotateX}deg) rotateY(${rotateY}deg) scale3d(1.02, 1.02, 1.02)`;
  card.style.boxShadow = `${-rotateY}px ${rotateX}px 20px rgba(0,0,0,0.1)`;

  // 🔦 Inject the spotlight coordinates dynamically!
  card.style.setProperty("--mouse-x", `${x}px`);
  card.style.setProperty("--mouse-y", `${y}px`);
}

function resetCardTilt(wrapper) {
  const card = wrapper.querySelector(".shop-item");
  card.style.transition =
    "transform 0.4s cubic-bezier(0.175, 0.885, 0.32, 1.275), box-shadow 0.4s ease";
  card.style.transform = `rotateX(0) rotateY(0) scale3d(1, 1, 1)`;
  card.style.boxShadow = "none";
}

function spawnCombatText(btnEl, textStr) {
  const rect = btnEl.getBoundingClientRect();
  const text = document.createElement("div");
  text.className = "combat-text";
  text.innerText = textStr;

  // Spawn exactly in the middle of the button they just clicked
  text.style.left = `${rect.left + rect.width / 2 - 40}px`;
  text.style.top = `${rect.top - 10}px`;

  document.body.appendChild(text);

  // Clean it up after the animation completes
  setTimeout(() => text.remove(), 800);
}
// --- ⏱️ HOLD-TO-REDEEM ENGINE ---
function startHoldToRedeem(rewardId, cost, btnEl) {
  const currentPoints = Points.currentBalance || 0;
  const card = btnEl.closest(".shop-item");

  // 1. 🛑 THE BROKE SHAKE & COMBAT TEXT
  if (currentPoints < cost) {
    card.classList.remove("shake-error");
    void card.offsetWidth; // Force DOM reflow to restart animation
    card.classList.add("shake-error");

    // 💥 Fire the combat text!
    spawnCombatText(btnEl, "Not Enough!");

    // 🧹 THE FIX: Remove the red border class after the 400ms shake finishes!
    setTimeout(() => {
      if (card) card.classList.remove("shake-error");
    }, 400);

    return;
  }

  // 2. Start the progress bar fill
  const fill = btnEl.querySelector(".btn-fill");
  const text = btnEl.querySelector(".btn-text");

  fill.style.transition = "width 1.2s linear";
  fill.style.width = "100%";
  text.innerText = "Confirming...";

  // 3. Set the trigger timer
  shopHoldTimer = setTimeout(() => {
    executePurchaseSequence(rewardId, cost, btnEl, card);
  }, 1200);
}

function cancelHoldToRedeem(btnEl) {
  if (shopHoldTimer) clearTimeout(shopHoldTimer);

  const fill = btnEl.querySelector(".btn-fill");
  const text = btnEl.querySelector(".btn-text");

  // Only reverse the animation if they haven't already succeeded
  if (fill && !btnEl.disabled) {
    fill.style.transition = "width 0.2s ease-out";
    fill.style.width = "0%";

    // Reset text only if they aren't broke
    const currentPoints = Points.currentBalance || 0;
    const costText = btnEl.closest(".shop-item").querySelector("p").innerText;
    const costNum = parseInt(costText.replace(/,/g, ""));
    if (currentPoints >= costNum) text.innerText = "Hold to Redeem";
  }
}

// --- 🎉 THE SECURE CHECKOUT & LOOT DROP ---
async function executePurchaseSequence(rewardId, cost, btnEl, cardEl) {
  // 1. Hard Lock the button so they can't double-fire
  btnEl.disabled = true;
  const text = btnEl.querySelector(".btn-text");
  text.innerText = "Processing...";

  try {
    await Graph.createRewardOrder(State.currentUser.email, rewardId, cost);
    //await new Promise((r) => setTimeout(r, 600)); // Simulating network

    // 2. Process Point Deduction
    Points.currentBalance -= cost;
    if (typeof Points !== "undefined" && Points.updateHUD) {
      Points.updateHUD();
      const elBalance = document.getElementById("hud-balance");
      if (elBalance) {
        elBalance.style.color = "#E11D48";
        setTimeout(() => (elBalance.style.color = ""), 1000);
      }
    }

    // 3. 🎁 THE LOOT DROP VISUALS
    cardEl.classList.add("loot-pop");
    btnEl.style.background = "#10B981"; // Snap to solid green
    text.innerText = "✅ Unlocked!";

    // Fire the massive particle burst from the existing engine!
    if (Points.flyParticlesToHUD) Points.flyParticlesToHUD(25, 0);

    // Refresh the whole shop after letting them enjoy the animation for 2 seconds
    setTimeout(() => renderShop(), 2200);
  } catch (err) {
    console.error("Reward error:", err);
    UI.showToast("Failed to process reward.", "error");
    btnEl.disabled = false;
    text.innerText = "Hold to Redeem";
    btnEl.querySelector(".btn-fill").style.width = "0%";
  }
}

function renderComingSoon() {
  const mainContent = document.getElementById("main-content");
  mainContent.innerHTML = "";

  const template = document.getElementById("tmpl-coming-soon-page");

  if (template) {
    const clone = template.content.cloneNode(true);
    mainContent.appendChild(clone);

    // ==========================================
    // 1. The Global Flashlight Tracking
    // ==========================================
    const wrapper = document.getElementById("coming-soon-wrap");
    if (wrapper) {
      wrapper.addEventListener("mousemove", (e) => {
        // Track mouse position directly relative to the wrapper bounds
        const rect = wrapper.getBoundingClientRect();
        const x = e.clientX - rect.left;
        const y = e.clientY - rect.top;

        // Update the CSS variables driving the radial mask
        wrapper.style.setProperty("--cursor-x", `${x}px`);
        wrapper.style.setProperty("--cursor-y", `${y}px`);
      });
    }

    // ==========================================
    // 2. The 3D Hover & Shockwave Click
    // ==========================================
    const card = document.querySelector(".vault-card");
    if (card) {
      // 3D Tilt
      card.addEventListener("mousemove", (e) => {
        if (card.classList.contains("is-shocked")) return; // Freeze tilt while shaking
        const rect = card.getBoundingClientRect();
        const x = e.clientX - rect.left;
        const y = e.clientY - rect.top;
        const centerX = rect.width / 2;
        const centerY = rect.height / 2;

        const rotateX = ((y - centerY) / centerY) * -4;
        const rotateY = ((x - centerX) / centerX) * 4;

        card.style.transform = `perspective(1000px) rotateX(${rotateX}deg) rotateY(${rotateY}deg) scale3d(1.01, 1.01, 1.01)`;
        card.style.transition = "none";
      });

      card.addEventListener("mouseleave", () => {
        if (card.classList.contains("is-shocked")) return;
        card.style.transform = `perspective(1000px) rotateX(0deg) rotateY(0deg) scale3d(1, 1, 1)`;
        card.style.transition = "transform 0.6s ease-out";
      });

      // The "Access Denied" Event
      card.addEventListener("click", () => {
        // Prevent spam clicking
        if (card.classList.contains("is-shocked")) return;

        card.classList.add("is-shocked");
        const stamp = document.getElementById("denied-stamp");
        const flash = document.getElementById("alarm-flash");

        if (stamp) stamp.classList.add("is-stamped");
        if (flash) flash.classList.add("is-flashing");

        // Reset the alarms after 2 seconds
        setTimeout(() => {
          card.classList.remove("is-shocked");
          if (stamp) stamp.classList.remove("is-stamped");
          if (flash) flash.classList.remove("is-flashing");
        }, 2000);
      });
    }

    // ==========================================
    // 3. The Cyber-Decrypt Hover Hack
    // ==========================================
    const letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789#$+<>;";
    const glitchText = document.querySelector(".glitch-text");

    if (glitchText) {
      glitchText.addEventListener("mouseover", (event) => {
        let iterations = 0;
        clearInterval(glitchText.interval);

        glitchText.interval = setInterval(() => {
          event.target.innerText = event.target.innerText
            .split("")
            .map((letter, index) => {
              if (index < iterations) return event.target.dataset.value[index];
              return letters[Math.floor(Math.random() * letters.length)];
            })
            .join("");

          if (iterations >= event.target.dataset.value.length) {
            clearInterval(glitchText.interval);
          }
          iterations += 1 / 3;
        }, 30);
      });
    }

    // ==========================================
    // 4. The Terminal Status Cycler
    // ==========================================
    const statusPhrases = [
      "Status: Decrypting Protocol...",
      "Status: Routing XP Matrix...",
      "Status: Bypassing Security Handshake...",
      "Status: Synchronizing Combo Streaks...",
      "Status: Verifying Agent Clearance...",
      "Status: Establishing Secure Uplink...",
      "Status: Compiling Reward Nodes...",
      "Status: Overriding Mainframe Limits...",
    ];

    const statusText = document.getElementById("vault-status-text");
    if (statusText) {
      let phraseIndex = 0;
      if (window._vaultInterval) clearInterval(window._vaultInterval);

      window._vaultInterval = setInterval(() => {
        phraseIndex = (phraseIndex + 1) % statusPhrases.length;
        statusText.innerText = statusPhrases[phraseIndex];
      }, 2400);
    }
  } else {
    console.error("Coming soon template is missing from index.html!");
  }
}
// ============================================================
//  LEAD MODAL (Admin — Add/Edit)
// ============================================================
function openAddLeadModal() {
  if (!isAdmin()) return;
  State.editingLeadId = null;
  renderLeadModal(null);
}

function openEditLeadModal(id) {
  if (!isAdmin()) return;
  const lead = State.leads.find(function (l) {
    return l.id === id;
  });
  if (!lead) return;
  State.editingLeadId = id;
  renderLeadModal(lead);
}

function renderLeadModal(lead) {
  const isEdit = !!lead;
  const contractors = State.contractors.map((c) => c.name);
  const modalContainer = document.getElementById("modal");
  modalContainer.innerHTML = "";
  const template = document.getElementById("tmpl-lead-modal");
  const clone = template.content.cloneNode(true);

  // 2. Header & Button Logic
  clone.getElementById("modal-title").textContent = isEdit
    ? "Edit Lead"
    : "New Lead";
  const submitBtn = clone.getElementById("modal-submit-btn");
  submitBtn.textContent = isEdit ? "Save Changes" : "Add Lead";
  submitBtn.onclick = () => (isEdit ? submitEditLead() : submitAddLead());

  // 3. Populate Standard Text Inputs
  const safeVal = (val) => val || "";

  clone.getElementById("f-firstname").value = safeVal(lead?.firstName);
  clone.getElementById("f-lastname").value = safeVal(lead?.lastName);

  // Maps BTN securely, falling back to legacy phone data if needed
  clone.getElementById("f-btn").value = safeVal(
    lead?.BTN || lead?.btn || lead?.phone,
  );
  clone.getElementById("f-cbr").value = safeVal(lead?.cbr);

  clone.getElementById("f-address").value = safeVal(lead?.address);
  clone.getElementById("f-city").value = safeVal(lead?.city);
  clone.getElementById("f-state").value = safeVal(lead?.state);
  clone.getElementById("f-zip").value = safeVal(lead?.zip);
  clone.getElementById("f-mrc").value = safeVal(lead?.currentMRC);

  if (lead && lead.lastContacted) {
    clone.getElementById("f-lastcontacted").value =
      lead.lastContacted.split("T")[0];
  }

  // 4. Populate Dropdowns dynamically
  const leadTypeSelect = clone.getElementById("f-leadtype");
  Config.leadTypes.forEach((t) => {
    const opt = document.createElement("option");
    opt.value = t;
    opt.textContent = t;
    if (lead && lead.leadType === t) opt.selected = true;
    leadTypeSelect.appendChild(opt);
  });

  const statusSelect = clone.getElementById("f-status");
  Config.leadStatuses.forEach((s) => {
    const opt = document.createElement("option");
    opt.value = s;
    opt.textContent = s;
    if ((lead?.status || "New") === s) opt.selected = true;
    statusSelect.appendChild(opt);
  });

  const assignedSelect = clone.getElementById("f-assigned");
  contractors.forEach((c) => {
    const opt = document.createElement("option");
    opt.value = c;
    opt.textContent = c;
    if (lead && lead.assignedTo === c) opt.selected = true;
    assignedSelect.appendChild(opt);
  });

  const productsSelect = clone.getElementById("f-products");
  Config.currentProducts.forEach((p) => {
    const opt = document.createElement("option");
    opt.value = p;
    opt.textContent = p;
    if (lead && lead.currentProducts === p) opt.selected = true;
    productsSelect.appendChild(opt);
  });

  // 5. Build AutoPay Radios
  // 🛡️ THE FIX: Set text color to #cbd5e1 (slate-300) so it's readable on dark
  const autopayContainer = clone.getElementById("f-autopay-container");
  ["ACH - Debit Card", "ACH - Credit Card", "No Auto Pay"].forEach((opt) => {
    const isChecked = lead && lead.autoPay === opt ? "checked" : "";
    autopayContainer.innerHTML += `
      <label style="display:flex;align-items:center;gap:6px;font-size:12px;cursor:pointer;color:#cbd5e1;">
        <input type="radio" name="f-autopay" value="${opt}" ${isChecked} style="accent-color:#0ea5e9;width:13px;height:13px">
        ${opt}
      </label>`;
  });

  // 6. Notes History Parser
  // 🛡️ THE FIX: Replaced light mode backgrounds with translucent dark slate
  const notesHistory = clone.getElementById("modal-notes-history");
  if (lead && lead.notes && lead.notes.trim()) {
    const notesHtml = lead.notes
      .split("\n")
      .filter((l) => l.trim())
      .map((line) => {
        const match = line.match(/^\[(\d{2}\/\d{2}(?:\/\d{2})?)(.*?)\]\s*(.*)/);
        if (match) {
          const date = match[1];
          const agent = match[2] ? match[2].replace(/^\s*-\s*/, "") : "";
          const text = match[3];
          return `
            <div style="margin-bottom:6px;padding-bottom:6px;border-bottom:1px solid rgba(255,255,255,0.05)">
              <div style="display:flex;gap:6px;align-items:center;margin-bottom:2px">
                <span style="font-family:var(--font-mono);font-size:10px;color:#38bdf8;font-weight:700;background:rgba(56, 189, 248, 0.1);padding:2px 4px;border-radius:4px">${date}</span>
                ${agent ? `<span style="font-family:var(--font-mono);font-size:10px;color:#94a3b8;font-weight:600;">${escHtml(agent)}</span>` : ""}
              </div>
              <span style="font-size:12px;color:#e2e8f0;line-height:1.3;">${escHtml(text)}</span>
            </div>`;
        }
        return `
          <div style="margin-bottom:6px;padding-bottom:6px;border-bottom:1px solid rgba(255,255,255,0.05)">
            <div style="margin-bottom:2px">
              <span style="font-family:var(--font-mono);font-size:10px;color:#94a3b8;background:rgba(255,255,255,0.05);padding:2px 4px;border-radius:4px">Legacy note</span>
            </div>
            <span style="font-size:12px;color:#cbd5e1;line-height:1.3;">${escHtml(line)}</span>
          </div>`;
      })
      .join("");

    notesHistory.innerHTML = `<div style="background:rgba(0,0,0,0.2);border:1px solid rgba(255,255,255,0.1);border-radius:6px;padding:8px 10px;margin-bottom:8px;max-height:140px;overflow-y:auto">${notesHtml}</div>`;
  } else {
    notesHistory.innerHTML = `<div style="font-size:12px;color:#64748b;margin-bottom:8px;font-style:italic;">No notes yet.</div>`;
  }

  // 7. Mount & Display
  modalContainer.appendChild(clone);
  document.getElementById("modal-overlay").style.display = "flex";
}

async function submitAddLead() {
  const fields = collectLeadForm();
  if (!fields) return;
  const agentName = fields._agentName;
  delete fields._agentName;
  setLoading(true);
  try {
    const newLead = await Graph.addLead(fields);
    if (agentName) await Graph.assignAgent(newLead.id, agentName);
    await Graph.logActivity({
      LeadID: newLead.id,
      Title: fields.Title,
      ActionType: "Lead Created",
      AgentEmail: (State.currentUser && State.currentUser.email) || "",
    });
    await refreshData();
    closeModal();
    UI.showToast("Lead added!", "success");
  } catch (err) {
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

async function submitEditLead() {
  const fields = collectLeadForm();
  if (!fields) return;
  const agentName = fields._agentName;
  delete fields._agentName;
  setLoading(true);
  try {
    await Graph.updateLead(State.editingLeadId, fields);
    if (agentName) await Graph.assignAgent(State.editingLeadId, agentName);
    await Graph.logActivity({
      LeadID: State.editingLeadId,
      Title: fields.Title,
      ActionType: "Lead Updated",
      AgentEmail: (State.currentUser && State.currentUser.email) || "",
    });
    await refreshData();
    closeModal();
    UI.showToast("Lead updated!", "success");
  } catch (err) {
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

function collectLeadForm() {
  const firstName = (
    (document.getElementById("f-firstname") || {}).value || ""
  ).trim();
  const lastName = (
    (document.getElementById("f-lastname") || {}).value || ""
  ).trim();
  const agentName = (document.getElementById("f-assigned") || {}).value || "";
  const nameEl = document.getElementById("f-name");
  const fullName = nameEl
    ? (nameEl.value || "").trim()
    : (firstName + " " + lastName).trim();

  if (!firstName && !lastName && !fullName) {
    UI.showToast("Name is required.", "error");
    return null;
  }

  const fields = { _agentName: agentName };
  if (firstName) fields["FirstName"] = firstName;
  if (lastName) fields["LastName"] = lastName;
  if (fullName && !firstName) fields["Title"] = fullName;

  const add = function (key, elId, trim) {
    const el = document.getElementById(elId);
    const val = el ? (trim ? (el.value || "").trim() : el.value || "") : "";
    if (val) fields[key] = val;
  };

  add("Lead_x0020_Type", "f-leadtype");
  add("Email", "f-email", true);
  add("Phone", "f-phone", true);
  add("Status", "f-status");
  add("LastTouchedOn", "f-lastcontacted");
  add("MonthlyRecurringCharge_x0028_MRC", "f-mrc", true);
  add("CurrentProducts", "f-products");
  add("CBR", "f-cbr", true);
  add("BTN", "f-btn", true);
  add("WorkAddress", "f-address", true);
  add("WorkCity", "f-city", true);
  add("State", "f-state", true);
  add("Zip", "f-zip", true);
  add("AutoPay", "f-autopay");

  const notesEl = document.getElementById("f-notes");
  if (notesEl && notesEl.value.trim()) {
    const today = new Date();
    const dateStamp =
      (today.getMonth() + 1).toString().padStart(2, "0") +
      "/" +
      today.getDate().toString().padStart(2, "0") +
      "/" +
      String(today.getFullYear()).slice(-2);
    const adminName =
      State.currentUser && State.currentUser.name
        ? " - " + State.currentUser.name
        : "";
    const lead = State.editingLeadId
      ? State.leads.find(function (l) {
          return l.id === State.editingLeadId;
        })
      : null;
    const existing = (lead && lead.notes) || "";
    const stamped = "[" + dateStamp + adminName + "] " + notesEl.value.trim();
    fields["Notes"] = existing ? stamped + "\n" + existing : stamped;
  }

  if (!fields.Status) fields.Status = "New";
  return fields;
}

/*async function deleteLead(id) {
  const lead = State.leads.find(function (l) {
    return l.id === id;
  });
  if (!confirm('Delete "' + (lead && lead.name) + '"? This cannot be undone.'))
    return;
  setLoading(true);
  try {
    await Graph.deleteLead(id);
    await refreshData();
    UI.showToast("Lead deleted.", "success");
  } catch (err) {
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}*/

function closeModal(event) {
  if (event && event.target !== document.getElementById("modal-overlay"))
    return;
  document.getElementById("modal-overlay").style.display = "none";
}

// ============================================================
//  UTILITIES
// ============================================================
async function refreshData() {
  await loadAllData();
  navigate(State.currentView);
}

function setLoading(on) {
  State.loading = on;
  const o = document.getElementById("loading-overlay");
  if (o) o.style.display = on ? "flex" : "none";
}

function updateBadges() {
  // --- 1. ESTABLISH CURRENT USER IDENTITY ---
  const user = State.currentUser;
  const userName = ((user && user.name) || "").toLowerCase().trim();
  const userEmail = ((user && user.email) || "").toLowerCase().trim();

  const contractor = State.contractors.find((c) => {
    return (
      (c.email || "").toLowerCase().trim() === userEmail ||
      (c.name || "").toLowerCase().trim() === userName
    );
  });
  const agentName = contractor
    ? contractor.name.toLowerCase().trim()
    : userName;

  // Helper to match the robust regex spacing you use in myLeads
  const cleanStr = (str) => str.replace(/\s+/g, " ");
  const matchAgentName = cleanStr(agentName);
  const matchUserName = cleanStr(userName);
  const matchUserEmail = cleanStr(userEmail);

  // Helper to check if a lead belongs to the current user
  function isMyLead(l) {
    const assigned = (l.assignedTo || "")
      .toLowerCase()
      .replace(/\s+/g, " ")
      .trim();
    return (
      assigned &&
      (assigned === matchAgentName ||
        assigned === matchUserName ||
        assigned === matchUserEmail)
    );
  }

  // --- 2. LEADS BADGE LOGIC ---
  const leadsCount = State.leads.filter(function (l) {
    if (!isMyLead(l)) return false;

    return (
      l.flags &&
      (l.flags.includes("needs_recycle") ||
        l.flags.includes("agent_overloaded"))
    );
  }).length;

  const leadsBadge = document.getElementById("badge-leads");
  if (leadsBadge) {
    leadsBadge.textContent = leadsCount > 0 ? leadsCount : "";
    leadsBadge.style.display = leadsCount > 0 ? "inline-flex" : "none";
  }

  // --- 3. CALLBACKS BADGE LOGIC ---
  const now = new Date();
  const cbCount = State.leads.filter(function (l) {
    if (!isMyLead(l)) return false;

    if (!l.callbackAt) return false;
    const cbDate = new Date(l.callbackAt);

    return cbDate <= now;
  }).length;

  const cbBadge = document.getElementById("badge-callbacks");
  if (cbBadge) {
    cbBadge.textContent = cbCount > 0 ? cbCount : "";
    cbBadge.style.display = cbCount > 0 ? "inline-flex" : "none";
  }
}
/** 
async function exportD2DLeads() {
  const groupA_Unassigned = [];
  const groupB_Assigned = [];

  (State.leads || []).forEach((l) => {
    // 🛑 Skip leads that are already terminal (using your global Config) or ALREADY exported & flagged
    if (l.Status && (Config.terminalStatuses || []).includes(l.Status)) return;
    if (l.flaggedForExport === true || l.FlaggedForExport === true) return;

    let count = 0;
    if (Array.isArray(l.previousAgents)) {
      count = l.previousAgents.length;
    } else if (typeof l.previousAgents === "string") {
      count = l.previousAgents
        .split(",")
        .map((a) => a.trim())
        .filter((a) => a !== "").length;
    } else {
      count = parseInt(l.previousAgents) || 0;
    }

    const isUnassigned = !l.assignedTo || l.assignedTo.trim() === "";

    // 🎯 Group 1: Unassigned & 3+ touches
    if (isUnassigned && count >= 3) {
      groupA_Unassigned.push(l);
    }
    // 🎯 Group 2: Assigned & 5+ touches
    else if (!isUnassigned && count >= 5) {
      groupB_Assigned.push(l);
    }
  });

  const allExportLeads = [...groupA_Unassigned, ...groupB_Assigned];

  if (allExportLeads.length === 0) {
    UI.showToast("No leads meet the criteria for D2D export.", "warning");
    return;
  }

  // --- 📝 CSV GENERATION ---
  const headers = [
    "First Name",
    "Last Name",
    "Address",
    "City",
    "State",
    "BTN",
    "CBR",
    "currentMRC",
    "currentProducts",
  ];

  const rows = allExportLeads.map((l) => {
    const firstName = l.firstName || "";
    const lastName = l.lastName || "";
    const address = l.address || "";
    const city = l.city || "";
    const state = l.state || "";
    const btn = l.BTN || l.btn || l.phone || "";
    const cbr = l.CBR || l.cbr || l.altPhone || "";
    const mrc = l.currentMRC || l.mrc || "";
    const products = l.currentProducts || l.products || "";

    return `"${firstName}","${lastName}","${address}","${city}","${state}","${btn}","${cbr}","${mrc}","${products}"`;
  });

  const csvContent = headers.join(",") + "\n" + rows.join("\n");
  const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.setAttribute("href", url);
  link.setAttribute(
    "download",
    `D2D_Export_${new Date().toLocaleDateString().replace(/\//g, "-")}.csv`,
  );
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);

  UI.showToast(
    `📁 Exported ${allExportLeads.length} leads! (Unassigned: ${groupA_Unassigned.length}, Flagged: ${groupB_Assigned.length})`,
    "info",
  );

  // --- 🔄 SHAREPOINT BATCH UPDATES ---
  const host = Config.sharePoint.hostname;
  const sitePath = Config.sharePoint.sites.team;
  const listId = Config.sharePoint.lists.leadsList;
  const batchUrl = `${Config.sharePoint.graphBase}/$batch`;

  const batchSize = 20;
  let updateCount = 0;

  for (let i = 0; i < allExportLeads.length; i += batchSize) {
    const chunk = allExportLeads.slice(i, i + batchSize);

    const batchRequests = chunk.map((lead, index) => {
      // Intelligently route the update payload based on which group the lead belongs to
      const isGroupA = groupA_Unassigned.includes(lead);
      const updateFields = isGroupA
        ? { Status: "D2D Lead" }
        : { FlaggedForExport: true }; // Flags the assigned leads silently

      return {
        id: String(index + 1),
        method: "PATCH",
        url: `/sites/${host}:/${sitePath}:/lists/${listId}/items/${lead.id}`,
        headers: { "Content-Type": "application/json", "If-Match": "*" },
        body: {
          fields: updateFields,
        },
      };
    });

    try {
      await Graph.apiFetch(batchUrl, {
        method: "POST",
        body: { requests: batchRequests },
      });
      updateCount += chunk.length;
    } catch (error) {
      console.error("❌ Batch update failed:", error);
    }
  }

  UI.showToast(
    `✅ Successfully updated ${updateCount} leads in SharePoint!`,
    "success",
  );
  await loadAllData();
}
*/

function updateLeadDraft(leadId, fieldName, value) {
  // If this lead doesn't have a draft object yet, create one
  if (!State.drafts[leadId]) {
    State.drafts[leadId] = {};
  }
  // Save the keystroke
  State.drafts[leadId][fieldName] = value;
}
function flagLabel(f) {
  return (
    {
      cool_off: "Cool-off",
      needs_recycle: "Recycle",
      agent_overloaded: "Overloaded",
    }[f] || f
  );
}

// ==========================================
// ☢️ ADMIN CACHE NUKE & RESYNC
// ==========================================
async function adminForceResync() {
  if (
    !confirm(
      "Are you sure you want to completely wipe your local database and perform a 100% cold boot? This will take a moment.",
    )
  )
    return;

  UI.showToast("Nuking local cache...", "info");
  setLoading(true);

  try {
    // 1. Wipe the hard drive (IndexedDB)
    await LocalDB.clearTable("leads");
    await LocalDB.clearTable("activity_logs");

    // 2. Wipe the sync tokens
    localStorage.removeItem("RaimakLeadsLastSyncDate");
    localStorage.removeItem("RaimakActivityLastSyncDate");

    // 3. Reset the 6-Day timer
    localStorage.setItem("RaimakAdminLastHardSync", Date.now().toString());

    // 4. Wipe RAM
    State.leads = [];
    State.activityLog = [];

    UI.showToast("Cache cleared. Downloading fresh data...", "info");

    // 5. Rebuild
    await loadAllData();

    UI.showToast("✅ Full Resync Complete!", "success");

    // Rerender whatever view they are currently looking at
    if (
      typeof renderDashboard === "function" &&
      State.currentView === "dashboard"
    )
      renderDashboard();
    if (typeof renderMyLeads === "function" && State.currentView === "myleads")
      renderMyLeads();
  } catch (error) {
    console.error("Failed to resync:", error);
    UI.showToast("Resync failed. Check console.", "error");
  } finally {
    setLoading(false);
  }
}

function formatDate(d) {
  if (!d) return "";
  return new Date(d).toLocaleDateString("en-GB", {
    day: "2-digit",
    month: "short",
    year: "numeric",
  });
}
function formatTime(d) {
  if (!d) return "";
  return new Date(d).toLocaleTimeString("en-GB", {
    hour: "2-digit",
    minute: "2-digit",
  });
}
function formatDateTime(d) {
  if (!d) return "";
  return new Date(d).toLocaleString("en-GB", {
    day: "2-digit",
    month: "short",
    year: "numeric",
    hour: "2-digit",
    minute: "2-digit",
  });
}
function escHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function startSuspensionCountdown(expirationDate) {
  const end = expirationDate.getTime();

  // Run immediately so there's no 1-second lag, then loop
  const timer = setInterval(() => {
    const now = new Date().getTime();
    const distance = end - now;

    // If the countdown hits zero, refresh the page to let them in!
    if (distance < 0) {
      clearInterval(timer);
      window.location.reload();
      return;
    }

    // Math magic
    const days = Math.floor(distance / (1000 * 60 * 60 * 24));
    const hours = Math.floor(
      (distance % (1000 * 60 * 60 * 24)) / (1000 * 60 * 60),
    );
    const minutes = Math.floor((distance % (1000 * 60 * 60)) / (1000 * 60));
    const seconds = Math.floor((distance % (1000 * 60)) / 1000);

    // Update the DOM safely (adding leading zeros for style)
    const elDays = document.getElementById("cd-days");
    const elHours = document.getElementById("cd-hours");
    const elMins = document.getElementById("cd-mins");
    const elSecs = document.getElementById("cd-secs");

    if (elDays) elDays.innerText = String(days).padStart(2, "0");
    if (elHours) elHours.innerText = String(hours).padStart(2, "0");
    if (elMins) elMins.innerText = String(minutes).padStart(2, "0");
    if (elSecs) elSecs.innerText = String(seconds).padStart(2, "0");
  }, 1000);
}

// ==========================================
// ⚡ PERFORMANCE MODE ENGINE
// ==========================================
function togglePerformanceMode() {
  if (!document.body) return;
  const isPerf = document.body.classList.toggle("perf-mode");
  localStorage.setItem("raimak_perf_mode", isPerf ? "true" : "false");

  if (typeof UI !== "undefined" && UI.showToast) {
    UI.showToast(
      isPerf ? "⚡ Performance Mode Enabled" : "✨ High Quality Mode Enabled",
      "info",
    );
  }
}

const UI = {
  showToast: function (msg, type) {
    type = type || "info";

    let c = document.getElementById("toast-container");

    if (!c) {
      c = document.createElement("div");
      c.id = "toast-container";

      // THE FIX: Nuke the z-index to a billion, and ensure absolute highest priority
      c.style.cssText =
        "position: fixed !important; bottom: 20px !important; right: 20px !important; z-index: 2147483647 !important; display: flex !important; flex-direction: column !important; gap: 10px !important; pointer-events: none !important;";

      // THE FIX: Attach it directly to the HTML document element, bypassing the body entirely
      document.documentElement.appendChild(c);
    }

    const t = document.createElement("div");
    t.className = "toast toast-" + type;
    t.textContent = msg;
    t.style.pointerEvents = "auto";

    c.appendChild(t);

    setTimeout(function () {
      t.classList.add("show");
    }, 10);

    setTimeout(function () {
      t.classList.remove("show");
      setTimeout(function () {
        t.remove();
      }, 300);
    }, 4000);
  },
  showConfetti: function () {
    const el = document.createElement("div");
    el.className = "confetti-burst";
    el.innerHTML = "&#127881; SOLD! &#127881;";
    document.body.appendChild(el);
    setTimeout(function () {
      el.remove();
    }, 2600);
  },
};

const Ticker = {
  update: function () {
    const tickerEl = document.getElementById("sales-ticker-content");
    if (!tickerEl) return;

    // 1. USE THE DASHBOARD'S EXACT DATA SOURCE
    const soldToday = State.todaySales ? [...State.todaySales] : [];

    // Sort by exact timestamp so the newest is always mathematically first
    soldToday.sort(
      (a, b) => new Date(b.lastContacted) - new Date(a.lastContacted),
    );

    // 2. Calculate Top 5 Agents
    const agentSales = {};
    soldToday.forEach((l) => {
      const seller = l.assignedTo;
      if (seller) {
        // 🚀 UPGRADE: Ensure the leaderboard gets perfectly clean names
        const displayName = AgentDirectory.getName(seller);
        agentSales[displayName] = (agentSales[displayName] || 0) + 1;
      }
    });

    const topAgents = Object.entries(agentSales)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 5)
      .map(
        (entry, i) =>
          `<span class="ticker-badge leader">#${i + 1} <strong>${escHtml(entry[0])}</strong> <span class="count">${entry[1]}</span></span>`,
      );

    // 🎲 THE RNG ARRAYS
    const emojis = ["🤑", "💰", "💸", "💵", "📈"];
    const directPhrases = [
      "closed",
      "secured a deal",
      "locked in a sale",
      "just closed",
      "bagged a deal",
      "made it happen",
    ];
    const splitPhrases = [
      "split for",
      "shared a win with",
      "tag-teamed a close for",
      "assisted a close for",
    ];

    // 3. Grab the 5 most recent sales
    const recentSales = soldToday.slice(0, 5).map((l) => {
      const soldBy = l.soldBy || l.assignedTo || "Someone";
      const forAgent = l.assignedTo;

      // 🚀 UPGRADE: Use the new directory to format both names perfectly
      const cleanSoldBy = AgentDirectory.getName(soldBy);
      const cleanForAgent = AgentDirectory.getName(forAgent);

      // Pick a random emoji for this specific iteration
      const randomEmoji = emojis[Math.floor(Math.random() * emojis.length)];

      if (forAgent && soldBy !== forAgent) {
        const randomSplit =
          splitPhrases[Math.floor(Math.random() * splitPhrases.length)];
        return `<span class="ticker-badge sale">${randomEmoji} <strong>${escHtml(cleanSoldBy)}</strong> ${randomSplit} <strong>${escHtml(cleanForAgent)}</strong>: ${escHtml(l.name)}</span>`;
      } else {
        const randomDirect =
          directPhrases[Math.floor(Math.random() * directPhrases.length)];
        return `<span class="ticker-badge sale">${randomEmoji} <strong>${escHtml(cleanSoldBy)}</strong> ${randomDirect}: ${escHtml(l.name)}</span>`;
      }
    });

    // 4. Build the HTML string
    let content = "";

    if (recentSales.length > 0) {
      content += `<span class="ticker-section"><span class="ticker-label"><span class="live-dot-ticker"></span>LATEST ACTIVITY:</span> ${recentSales.join("")}</span>`;
    }

    if (topAgents.length > 0) {
      content += `<span class="ticker-section"><span class="ticker-label">🏆 TODAY'S TOP:</span> ${topAgents.join("")}</span>`;
    }

    // 5. Inject the data
    tickerEl.innerHTML =
      content ||
      `<span class="ticker-badge empty">🚀 Pipeline is waiting. Let's make some sales today!</span>`;

    // 🚀 NEW: Tell the ticker to drop down into view NOW!
    setTimeout(() => {
      if (tickerEl.parentElement) {
        tickerEl.parentElement.classList.remove("booting");
        document.body.classList.add("ticker-ready");
      }
    }, 50);
  },
};
