// ============================================================
// ⚡ LIGHT TICKETS — CONSOLE RECORDER + SUPPORT WIDGET
// ============================================================
const LightTickets = (() => {
  // 👇 Change this one line when deploying to another LMS
  const TICKET_ORIGIN = "Frontier LMS";

  const MAX_LOG_ENTRIES = 100;
  const MAX_DEBUG_CHARS = 24000; // Safely under SharePoint multi-line text limits
  const logBuffer = [];
  let isMounted = false;
  let selectedCategory = "Bug";

  // ----------------------------------------------------------
  // 1. ROLLING CONSOLE & RUNTIME ERROR CAPTURE
  // ----------------------------------------------------------
  function safeSerialize(arg) {
    if (arg instanceof Error) {
      return `${arg.name}: ${arg.message}${arg.stack ? "\n" + arg.stack : ""}`;
    }
    if (typeof arg === "string") return arg;
    if (arg === null || arg === undefined) return String(arg);
    if (typeof arg !== "object") return String(arg);

    try {
      const seen = new WeakSet();
      const json = JSON.stringify(arg, (key, val) => {
        if (/token|auth|secret|password/i.test(key)) return "[REDACTED]";
        if (typeof val === "object" && val !== null) {
          if (seen.has(val)) return "[Circular]";
          seen.add(val);
        }
        return val;
      });
      return json && json.length > 400
        ? json.slice(0, 400) + "...[truncated]"
        : json;
    } catch {
      return Object.prototype.toString.call(arg);
    }
  }

  function pushLog(level, args) {
    const time = new Date().toLocaleTimeString("en-US", { hour12: false });
    const message = Array.from(args).map(safeSerialize).join(" ");
    logBuffer.push(`[${time}] [${level.toUpperCase()}] ${message}`);
    if (logBuffer.length > MAX_LOG_ENTRIES) {
      logBuffer.shift();
    }
  }

  // Install console hooks immediately on script load
  ["log", "info", "warn", "error"].forEach((level) => {
    const original = console[level].bind(console);
    console[level] = (...args) => {
      pushLog(level, args);
      original(...args);
    };
  });

  window.addEventListener("error", (event) => {
    pushLog("uncaught", [
      `${event.message} (${event.filename || "inline"}:${event.lineno}:${event.colno})`,
    ]);
  });

  window.addEventListener("unhandledrejection", (event) => {
    pushLog("promise_reject", [event.reason]);
  });

  // ----------------------------------------------------------
  // 2. TICKET ID GENERATOR & DEBUG SNAPSHOT BUILDER
  // ----------------------------------------------------------
  function generateTicketId() {
    const now = new Date();
    const yy = String(now.getFullYear()).slice(-2);
    const mm = String(now.getMonth() + 1).padStart(2, "0");
    const dd = String(now.getDate()).padStart(2, "0");
    const rand = Math.random().toString(36).substring(2, 6).toUpperCase();
    return `LT-${yy}${mm}${dd}-${rand}`;
  }

  function getActiveViewName() {
    const activeNav = document.querySelector(".nav-item.active");
    const titleEl = document.querySelector(".main-content .view-title");
    return (
      (activeNav && activeNav.textContent.trim().replace(/\s+/g, " ")) ||
      (titleEl && titleEl.textContent.trim()) ||
      window.location.hash ||
      "Unknown"
    );
  }

  function buildDebugOutput() {
    const user = (typeof State !== "undefined" && State.currentUser) || {};
    const leadsCount =
      typeof State !== "undefined" && Array.isArray(State.leads)
        ? State.leads.length
        : "N/A";
    const activityCount =
      typeof State !== "undefined" && Array.isArray(State.activityLog)
        ? State.activityLog.length
        : "N/A";

    const snapshot = {
      capturedAt: new Date().toISOString(),
      localTime: new Date().toLocaleString(),
      timeZone: Intl.DateTimeFormat().resolvedOptions().timeZone,
      origin: TICKET_ORIGIN,
      url: window.location.href,
      activeView: getActiveViewName(),
      user: {
        name: user.name || "Unknown",
        email: user.email || "Unknown",
        role:
          user.role ||
          (typeof isAdmin === "function" && isAdmin() ? "Admin" : "Agent"),
      },
      appState: {
        leadsInRAM: leadsCount,
        activityLogsInRAM: activityCount,
        lastLeadsSync:
          localStorage.getItem("RaimakLeadsLastSyncDate") || "None",
        lastActivitySync:
          localStorage.getItem("RaimakActivityLastSyncDate") || "None",
        perfMode: document.body.classList.contains("perf-mode"),
        online: navigator.onLine,
      },
      environment: {
        viewport: `${window.innerWidth}x${window.innerHeight}`,
        screen: `${window.screen.width}x${window.screen.height}`,
        userAgent: navigator.userAgent,
      },
    };

    const headerBlock =
      "=== SYSTEM SNAPSHOT ===\n" +
      JSON.stringify(snapshot, null, 2) +
      `\n\n=== CONSOLE OUTPUT (last ${logBuffer.length} entries) ===\n`;

    const logsBlock =
      logBuffer.length > 0
        ? logBuffer.join("\n")
        : "(No console messages captured)";

    const combined = headerBlock + logsBlock;
    if (combined.length <= MAX_DEBUG_CHARS) return combined;

    const available = Math.max(0, MAX_DEBUG_CHARS - headerBlock.length - 40);
    return (
      headerBlock + "...[older logs trimmed]\n" + logsBlock.slice(-available)
    );
  }

  // ----------------------------------------------------------
  // 3. WIDGET MOUNTING & UI LOGIC
  // ----------------------------------------------------------
  function init() {
    if (isMounted || document.getElementById("lt-root")) return;

    const tmpl = document.getElementById("tmpl-light-tickets");
    if (!tmpl) {
      console.warn("LightTickets: #tmpl-light-tickets not found in DOM.");
      return;
    }

    document.body.appendChild(tmpl.content.cloneNode(true));
    isMounted = true;

    const root = document.getElementById("lt-root");
    const fab = document.getElementById("lt-fab");
    const panel = document.getElementById("lt-panel");
    const closeBtn = document.getElementById("lt-close-btn");
    const form = document.getElementById("lt-form");
    const successBox = document.getElementById("lt-success");
    const bodyInput = document.getElementById("lt-body-input");
    const charCount = document.getElementById("lt-char-count");
    const agentPreview = document.getElementById("lt-agent-preview");
    const originTag = document.getElementById("lt-origin-tag");
    const debugPreview = document.getElementById("lt-debug-preview");
    const logCount = document.getElementById("lt-log-count");
    const submitBtn = document.getElementById("lt-submit-btn");
    const createdIdEl = document.getElementById("lt-created-id");
    const newBtn = document.getElementById("lt-new-btn");
    const doneBtn = document.getElementById("lt-done-btn");
    const pills = root.querySelectorAll(".lt-pill");

    originTag.textContent = `// ${TICKET_ORIGIN.toUpperCase()} SUPPORT`;

    function refreshLiveMeta() {
      const email =
        (typeof State !== "undefined" &&
          State.currentUser &&
          State.currentUser.email) ||
        "Not signed in";
      agentPreview.textContent = `Agent: ${email}`;
      logCount.textContent = `${logBuffer.length} log${logBuffer.length === 1 ? "" : "s"}`;
      debugPreview.textContent = buildDebugOutput();
    }

    function setOpen(open) {
      root.classList.toggle("is-open", open);
      fab.setAttribute("aria-expanded", String(open));
      panel.setAttribute("aria-hidden", String(!open));

      if (open) {
        refreshLiveMeta();
        if (form.style.display !== "none") {
          setTimeout(() => bodyInput.focus(), 120);
        }
      }
    }

    function resetForm() {
      form.reset();
      charCount.textContent = "0 / 4000";
      selectedCategory = "Bug";
      pills.forEach((p) =>
        p.classList.toggle("active", p.dataset.type === "Bug"),
      );
      successBox.style.display = "none";
      form.style.display = "flex";
      refreshLiveMeta();
    }

    fab.addEventListener("click", () => {
      setOpen(!root.classList.contains("is-open"));
    });

    closeBtn.addEventListener("click", () => setOpen(false));
    doneBtn.addEventListener("click", () => {
      setOpen(false);
      setTimeout(resetForm, 250);
    });
    newBtn.addEventListener("click", () => {
      resetForm();
      bodyInput.focus();
    });

    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape" && root.classList.contains("is-open")) {
        setOpen(false);
      }
    });

    pills.forEach((pill) => {
      pill.addEventListener("click", () => {
        selectedCategory = pill.dataset.type;
        pills.forEach((p) => p.classList.remove("active"));
        pill.classList.add("active");
      });
    });

    bodyInput.addEventListener("input", () => {
      charCount.textContent = `${bodyInput.value.length} / 4000`;
    });

    form.addEventListener("submit", async (e) => {
      e.preventDefault();

      const rawText = bodyInput.value.trim();
      if (!rawText) {
        bodyInput.focus();
        return;
      }

      const agentEmail =
        (typeof State !== "undefined" &&
          State.currentUser &&
          State.currentUser.email) ||
        "unknown@raimak.com";

      const ticketId = generateTicketId();
      const debugDump = buildDebugOutput();

      const payload = {
        Title: ticketId,
        Agent: agentEmail,
        Body: `[${selectedCategory}] ${rawText}`,
        Status: "Unresolved",
        Origin: TICKET_ORIGIN,
        DebugOutput: debugDump,
      };

      submitBtn.disabled = true;
      submitBtn.textContent = "Sending...";

      try {
        await Graph.createSupportTicket(payload);

        createdIdEl.textContent = ticketId;
        form.style.display = "none";
        successBox.style.display = "block";

        if (typeof UI !== "undefined" && UI.showToast) {
          UI.showToast(`Ticket ${ticketId} submitted!`, "success");
        }
      } catch (err) {
        console.error("LightTickets submission failed:", err);
        if (typeof UI !== "undefined" && UI.showToast) {
          UI.showToast("Failed to submit ticket: " + err.message, "error");
        }
      } finally {
        submitBtn.disabled = false;
        submitBtn.textContent = "Submit Ticket";
      }
    });
  }

  return { init, buildDebugOutput, getLogs: () => [...logBuffer] };
})();
