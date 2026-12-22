// Raimak LMS - Graph API / SharePoint Data Layer v3.0

const Graph = (() => {
  const base = Config.sharePoint.graphBase;
  const host = Config.sharePoint.hostname;
  const lists = Config.sharePoint.lists;
  let siteIds = { leadship: null, team: null };
  let agentCache = null;

  // ── Generic Fetch ──────────────────────────────────────────
  async function apiFetch(url, options = {}) {
    // 1. Auth Check
    const token = await Auth.getToken();
    if (!token) {
      console.warn("No auth token available — redirecting to sign in.");
      Auth.signIn();
      return null;
    }

    // 2. Setup Default Headers & Merge Custom Ones
    const headers = {
      Authorization: "Bearer " + token,
      "Content-Type": "application/json",
      // 🚀 THE PREFERENCE HEADER: Tells SharePoint to try harder on large lists
      // Prefer: "HonorNonIndexedQueriesWarningMayFailRandomly",
      ...options.headers, // This allows updateLead to inject "If-Match": "*"
    };

    // 3. Prepare Fetch Options
    const method = options.method || "GET";
    const fetchOpts = {
      method: method,
      headers: headers,
    };

    // If a body was passed, ensure it is stringified
    if (options.body) {
      fetchOpts.body =
        typeof options.body === "string"
          ? options.body
          : JSON.stringify(options.body);
    }

    const maxRetries = options.maxRetries || 3;

    // 4. Execution Loop with Retry Logic
    for (let attempt = 1; attempt <= maxRetries; attempt++) {
      const res = await fetch(url, fetchOpts);

      if (res.ok) {
        if (res.status === 204) return null;
        return res.json();
      }

      // Intercept 429 Throttling
      if (res.status === 429) {
        const retryAfterStr = res.headers.get("Retry-After");
        const waitMs = retryAfterStr
          ? parseInt(retryAfterStr) * 1000
          : Math.pow(2, attempt) * 1000;

        console.warn(
          `Graph API Throttled! Pausing for ${waitMs}ms (Attempt ${attempt} of ${maxRetries})`,
        );
        await new Promise((resolve) => setTimeout(resolve, waitMs));
        continue;
      }

      // Handle other errors
      const err = await res.json().catch(() => ({}));
      throw new Error((err.error && err.error.message) || "HTTP " + res.status);
    }

    throw new Error("Microsoft Graph request failed after max retries.");
  }

  // ── Resolve Site IDs ───────────────────────────────────────
  async function resolveSiteIds() {
    if (siteIds.leadship && siteIds.team) return;

    try {
      const [s1, s2] = await Promise.all([
        // 🚀 Pattern Shift: Passing an empty object or { method: "GET" }
        // ensures it hits the upgraded apiFetch signature correctly.
        apiFetch(
          base + "/sites/" + host + ":/" + Config.sharePoint.sites.leadship,
          { method: "GET" },
        ),
        apiFetch(
          base + "/sites/" + host + ":/" + Config.sharePoint.sites.team,
          { method: "GET" },
        ),
      ]);

      siteIds.leadship = s1.id;
      siteIds.team = s2.id;
    } catch (err) {
      console.error(
        "Critical Error: Could not resolve SharePoint Site IDs.",
        err,
      );
      throw err;
    }
  }

  // ── Build Agent ID Cache ───────────────────────────────────
  async function resolveAgentCache() {
    if (agentCache) return agentCache;
    await resolveSiteIds();
    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.contractorList +
      "/items?expand=fields&$top=500";
    const raw = await getAllItems(url);
    agentCache = {};
    raw.forEach(function (item) {
      const name = (
        item.fields &&
        (item.fields.Title || item.fields.ContractorName || "")
      )
        .toLowerCase()
        .trim();
      if (name) agentCache[name] = parseInt(item.id, 10);
    });
    return agentCache;
  }

  async function resolveAgentId(agentName) {
    if (!agentName) return null;
    const cache = await resolveAgentCache();
    return cache[agentName.toLowerCase().trim()] || null;
  }

  async function assignAgent(itemId, agentName) {
    await updateLead(itemId, { Agent_x0020_Assigned: agentName });
  }

  // ── Paginate ───────────────────────────────────────────────
  async function getAllItems(url) {
    const items = [];
    let next = url;

    try {
      while (next) {
        // 🚀 Pattern Shift: Explicitly passing the method in an options object
        const data = await apiFetch(next, { method: "GET" });

        if (data && data.value) {
          items.push(...data.value);
        }

        next = data["@odata.nextLink"] || null;
      }
    } catch (error) {
      console.error("❌ Pagination failed on URL:", next, error);
      if (window.UI && UI.showToast) {
        UI.showToast("Network interrupted. Partial data loaded.", "warning");
      }
    }

    return items;
  }

  // ============================================================
  //  LEADS
  // ============================================================

  // ============================================================
  //  LEADS (WITH 30-DAY CHECK & EXACT SHAREPOINT LIST COUNTING)
  // ============================================================

  async function getLeads(lastSyncDate = null, existingLeads = []) {
    await resolveSiteIds();

    // 🚀 STEP 1: Load from IndexedDB
    if (!existingLeads || existingLeads.length === 0) {
      existingLeads = await LocalDB.getAllItems("leads");
      console.log(
        `📦 [Graph.getLeads] Loaded ${existingLeads.length} leads from IndexedDB.`,
      );
    }

    // 🛑 THE AUTO-HEALER
    // Fixes "phantom queues" when Mac IndexedDB drops but localStorage persists
    if (lastSyncDate && existingLeads.length < 5) {
      console.warn(
        "⚠️ Auto-Healer: Missing cache detected. Wiping ghost token.",
      );
      localStorage.removeItem("RaimakLeadsLastSyncDate");
      lastSyncDate = null; // Force cold boot state
      existingLeads = [];
    }

    // 🚀 STEP 2: CHECK FOR 30+ DAY STALE CACHE OR FIRST LOGIN
    let isStaleCache = false;
    if (lastSyncDate && typeof lastSyncDate === "string") {
      const parsedLastSync = safeDate(lastSyncDate);
      if (parsedLastSync) {
        const daysSinceSync =
          (Date.now() - parsedLastSync.getTime()) / (1000 * 60 * 60 * 24);
        if (daysSinceSync > 30) {
          isStaleCache = true;
          console.warn(
            `⏳ [Graph.getLeads] Cache is ${Math.round(daysSinceSync)} days old (>30 days). Forcing Cold Boot.`,
          );
        }
      }
    } else {
      isStaleCache = true; // No timestamp = First login ever
    }

    // 🚀 STEP 3: GUARANTEED COLD BOOT TRIGGER
    const isColdBoot = existingLeads.length < 1000 || isStaleCache;

    const expandQuery = "expand=fields";
    let url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.leadsList +
      `/items?${expandQuery}&$select=id,lastModifiedDateTime,createdDateTime&$top=5000`;

    // 🕒 THE 5-MINUTE OVERLAP BUFFER & MAC FIX
    if (!isColdBoot && lastSyncDate && typeof lastSyncDate === "string") {
      const parsedDate = safeDate(lastSyncDate);
      if (parsedDate) {
        parsedDate.setMinutes(parsedDate.getMinutes() - 5); // Wind back 5 mins to catch SharePoint index delays
        url += `&$filter=fields/Modified gt '${parsedDate.toISOString()}'`;
      }
    }

    // 🚀 STEP 4: Fetch with Streamed Progress Modal if Cold Booting
    let raw = [];
    if (isColdBoot) {
      raw = await getAllItemsStreamed("leads", url);
    } else {
      raw = await getAllItems(url);
    }

    if (raw.length === 0) {
      return existingLeads.filter(
        (l) =>
          l.status !== "D2D Lead" &&
          l.status !== "TDM Non-Reg" &&
          l.status !== "Deleted",
      );
    }

    const updatedBatch = raw.map(normalizeLeadItem);

    if (!isColdBoot) {
      await LocalDB.saveItems("leads", updatedBatch);
    }

    // 🗺️ THE MAP DEDUPLICATOR
    const leadMap = new Map();
    existingLeads.forEach((l) => leadMap.set(l.id, l));
    updatedBatch.forEach((l) => leadMap.set(l.id, l)); // Overwrites old data with fresh fetched versions

    const finalizedLeads = Array.from(leadMap.values()).filter(
      (l) =>
        l.status !== "D2D Lead" &&
        l.status !== "TDM Non-Reg" &&
        l.status !== "Deleted",
    );

    // 🚀 STACK-SAFE HIGH-WATER MARK
    let maxTime = 0;
    for (let i = 0; i < updatedBatch.length; i++) {
      const parsed = safeDate(
        updatedBatch[i].modified || updatedBatch[i].lastModifiedDateTime,
      );
      if (parsed) {
        const time = parsed.getTime();
        if (!isNaN(time) && time > maxTime) {
          maxTime = time;
        }
      }
    }

    if (maxTime > 0) {
      localStorage.setItem(
        "RaimakLeadsLastSyncDate",
        new Date(maxTime).toISOString(),
      );
    }

    return finalizedLeads;
  }

  async function getAllItemsStreamed(storeName, initialUrl) {
    const items = [];
    let next = initialUrl;
    let pageCount = 0;

    // 🚀 1. QUERY SHAREPOINT LIST METADATA FOR EXACT ITEM COUNT (NO ESTIMATES!)
    let exactTotal = 30000; // Fallback default
    try {
      const metaUrl = `${base}/sites/${siteIds.team}/lists/${lists.leadsList}?$select=id,list`;
      const metaRes = await apiFetch(metaUrl, { method: "GET" });
      if (
        metaRes &&
        metaRes.list &&
        typeof metaRes.list.itemCount === "number"
      ) {
        exactTotal = metaRes.list.itemCount;
        console.log(
          `🎯 [Graph.getAllItemsStreamed] Exact SharePoint list size: ${exactTotal.toLocaleString()}`,
        );
      }
    } catch (metaErr) {
      console.warn(
        "⚠️ Could not fetch exact list itemCount; falling back to 30,000 estimate.",
        metaErr,
      );
    }

    // 🚀 2. FIND OR BUILD THE MODAL WITH MAX Z-INDEX (FRONTIER CYAN/BLUE THEME)
    let modal = document.getElementById("cold-boot-overlay");
    if (!modal) {
      modal = document.createElement("div");
      modal.id = "cold-boot-overlay";
      modal.style.cssText =
        "position: fixed; inset: 0; background: rgba(4, 8, 17, 0.94); backdrop-filter: blur(10px); z-index: 2147483647; display: flex; align-items: center; justify-content: center; padding: 20px;";
      modal.innerHTML = `
        <div class="card" style="max-width: 440px; width: 100%; padding: 32px; text-align: center; border: 1px solid rgba(0, 212, 255, 0.3); background: rgba(13, 27, 62, 0.85); box-shadow: 0 0 50px rgba(0, 212, 255, 0.2); border-radius: 16px;">
          <div style="font-size: 48px; margin-bottom: 16px;">⚡</div>
          <h2 style="font-family: var(--font-head, sans-serif); font-size: 24px; font-weight: 700; text-transform: uppercase; letter-spacing: 1px; margin-bottom: 8px; color: #ffffff;">
            Caching Frontier Floor Data
          </h2>
          <p style="color: #94a3b8; font-size: 13px; margin-bottom: 24px; line-height: 1.5;">
            Downloading active leads to your device for instant offline search and zero-lag dialing. This only runs on first login or after 30 days away.
          </p>
          <div style="width: 100%; background: rgba(0, 0, 0, 0.6); height: 10px; border-radius: 5px; overflow: hidden; border: 1px solid rgba(255, 255, 255, 0.1); margin-bottom: 12px;">
            <div id="cold-boot-fill" style="width: 0%; height: 100%; background: linear-gradient(90deg, #2563b0, #00d4ff); transition: width 0.3s ease; box-shadow: 0 0 12px rgba(0, 212, 255, 0.8);"></div>
          </div>
          <div style="display: flex; justify-content: space-between; font-family: var(--font-mono, monospace); font-size: 11px; color: #94a3b8;">
            <span id="cold-boot-status">Connecting to Microsoft Graph...</span>
            <span id="cold-boot-percent" style="color: #00ff88; font-weight: 700;">0%</span>
          </div>
        </div>
      `;
    }

    // 🚀 3. HOISTING FIX: Always append to document.body
    document.body.appendChild(modal);
    modal.style.display = "flex";

    const fill = document.getElementById("cold-boot-fill");
    const statusText = document.getElementById("cold-boot-status");
    const percentText = document.getElementById("cold-boot-percent");

    try {
      while (next) {
        pageCount++;
        if (statusText)
          statusText.textContent = `Downloading floor batch #${pageCount}...`;

        const data = await apiFetch(next, {
          method: "GET",
          maxRetries: 7,
          headers: { Prefer: "allow-throttleable-queries" },
        });

        if (data && data.value) {
          items.push(...data.value);

          // Stream page directly into IndexedDB
          const normalizedChunk = data.value.map(normalizeLeadItem);
          await LocalDB.saveItems(storeName, normalizedChunk);

          // 🚀 4. CALCULATE PROGRESS USING EXACT SHAREPOINT LIST SIZE
          const currentPct = Math.min(
            99,
            Math.round((items.length / exactTotal) * 100),
          );
          if (fill) fill.style.width = `${currentPct}%`;
          if (percentText) percentText.textContent = `${currentPct}%`;
          if (statusText)
            statusText.textContent = `Cached ${items.length.toLocaleString()} of ${exactTotal.toLocaleString()} leads...`;
        }

        next = data["@odata.nextLink"] || null;

        // ⏱️ Polite 350ms TCPA/Graph pacing between pages
        if (next) {
          await new Promise((resolve) => setTimeout(resolve, 350));
        }
      }

      if (fill) fill.style.width = "100%";
      if (percentText) percentText.textContent = "100%";
      if (statusText) statusText.textContent = "Floor cache ready!";
      await new Promise((resolve) => setTimeout(resolve, 600));
    } catch (error) {
      console.error("❌ Cold boot streaming failed:", error);
      if (window.UI && UI.showToast) {
        UI.showToast(
          "Sync interrupted. Partially cached floor data.",
          "warning",
        );
      }
    } finally {
      if (modal) modal.style.display = "none";
    }

    return items;
  }

  async function getNextLeadForAgent(agentEmail) {
    await resolveSiteIds();
    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.leadsList +
      "/items?expand=fields&$top=500";
    const raw = await getAllItems(url);
    const leads = raw.map(normalizeLeadItem);
    return (
      leads.find(
        (l) => l.status === "New" && !l.assignedTo && !isInCoolOff(l),
      ) || null
    );
  }

  async function addLead(fields) {
    await resolveSiteIds();
    const url =
      base + "/sites/" + siteIds.team + "/lists/" + lists.leadsList + "/items";

    const res = await apiFetch(url, {
      method: "POST",
      body: { fields },
    });

    return normalizeLeadItem(res);
  }

  async function updateLead(itemId, fields) {
    await resolveSiteIds();

    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.leadsList +
      "/items/" +
      itemId +
      "/fields";

    const options = {
      method: "PATCH",
      body: JSON.stringify(fields),
      headers: {
        "Content-Type": "application/json",
        "If-Match": "*",
      },
    };

    try {
      // Try the normal update first
      return await apiFetch(url, options);
    } catch (err) {
      const errMsg = (err.message || "").toLowerCase();

      // 👻 THE GHOST LEAD INTERCEPTOR
      if (errMsg.includes("404") || errMsg.includes("not found")) {
        console.warn(
          `Lead ${itemId} missing from server! Checking local memory...`,
        );

        // 1. Find the INDEX of the ghost using type-safe String coercion
        const deadLeadIndex =
          window.State && window.State.leads
            ? window.State.leads.findIndex(
                (l) => String(l.id) === String(itemId),
              )
            : -1;

        if (deadLeadIndex === -1) {
          throw new Error(
            "Lead missing from server and no local memory found to rebuild it.",
          );
        }

        const deadLead = window.State.leads[deadLeadIndex];

        // 🚀 THE PURGE MECHANIC: Strictly enforces Name & Address
        if (!deadLead.name || !deadLead.address) {
          console.warn(
            `Lead ${itemId} lacks mandatory Name/Address. Purging from local cache.`,
          );
          window.State.leads.splice(deadLeadIndex, 1);
          throw new Error(
            "Lead missing from server and lacked minimum data to resurrect. It has been deleted locally.",
          );
        }

        console.warn(`Resurrecting Lead ${itemId}...`);

        // 2. REVERSE MAP: Building the payload using your normalizeLeadItem schema
        const rebuiltPayload = {
          // THE MANDATORIES
          Title: deadLead.name,
          Address: deadLead.address,

          // THE NICE-TO-HAVES (Pulled from local cache, ignoring Phone/CBR/BTN)
          FirstName: deadLead.firstName || "",
          LastName: deadLead.lastName || "",
          Email: deadLead.email || "",
          Status: deadLead.status || "New",
          AssignedTo: deadLead.assignedTo || "",
          City: deadLead.city || "",
          State: deadLead.state || "",
          Zip: deadLead.zip || "",
          Notes: deadLead.notes || "",
          LeadType: deadLead.leadType || "",
          PreviousAgents: deadLead.previousAgents || "",

          // 3. Drop the brand new edits right on top of the resurrected data
          ...fields,
        };

        // 4. Fire your existing addLead function to create the new row in SharePoint
        const resurrectedLead = await addLead(rebuiltPayload);

        // 5. Swap the ID in local RAM so the UI knows about the newly generated SharePoint ID
        deadLead.id = resurrectedLead.id;

        // Pretend everything went perfectly
        return resurrectedLead;
      }

      // If it failed for any other reason (like a 500 error), throw it normally
      throw err;
    }
  }

  /*  async function deleteLead(itemId) {
    await resolveSiteIds();
    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.leadsList +
      "/items/" +
      itemId;

    // 🚀 Pattern Shift: Using the options object with If-Match to prevent version conflicts
    await apiFetch(url, {
      method: "DELETE",
      headers: {
        "If-Match": "*",
      },
    });
 } */

  function normalizeLeadItem(item) {
    const f = item.fields || {};
    const first = f.FirstName || f.First_x0020_Name || "";
    const last = f.LastName || f.Last_x0020_Name || "";
    const name = (first + " " + last).trim() || f.Title || f.LeadName || "";
    return {
      id: item.id,
      name: name,
      firstName: first,
      lastName: last,
      email: f.Email || f.EmailAddress || "",
      phone: f.Phone || f.PhoneNumber || "",
      status: f.Status || "New",
      source: f.Campaign || f.LeadSource || f.Source || "",
      assignedTo:
        f.Agent_x0020_Assigned ||
        f.AgentAssigned ||
        f.AssignedTo ||
        f.Agent ||
        "",
      notes: f.Notes || "",
      address: f.WorkAddress || f.Address || "",
      city: f.WorkCity || f.City || "",
      state: f.State || "",
      zip: f.Zip || f.ZipCode || "",
      cbr: f.CBR || "",
      btn: f.BTN || "",
      lockFlag: f.LockFlag || false,
      callbackAt: f.CallbackDateTime || null,
      lastContacted: f.LastTouchedOn || f.LastContacted || null,
      createdAt: item.createdDateTime || f.Created || null,
      modified: item.lastModifiedDateTime || null,
      leadType:
        f.Lead_x0020_Type || f.Type || f.Item_x0020_Type || f.LeadType || "",
      currentMRC:
        f.MonthlyRecurringCharge_x0028_MRC || f.CurrentMRC || f.MRC || "",
      currentProducts: f.CurrentProducts || "",
      autoPay: f.AutoPay || "",
      previousAgents: f.PreviousAgents || "",
      lastAssigned: f.LastAssigned || null,
    };
  }

  // ============================================================
  //  CONTRACTORS / AGENTS
  // ============================================================

  async function getContractors() {
    await resolveSiteIds();
    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.contractorList +
      "/items?expand=fields&$top=500";
    const raw = await getAllItems(url);
    const contractors = raw.map((item) => {
      const f = item.fields || {};
      return {
        id: item.id,
        name: f.Title || f.ContractorName || "",
        email: f.Email || "",
        phone: f.Phone || "",
        role: f.Role || "Agent",
        active: f.Active !== undefined ? f.Active : true,
      };
    });

    // 🚀 THE FIX: Always return contractors sorted A–Z by display name!
    return contractors.sort((a, b) =>
      (a.name || "").localeCompare(b.name || ""),
    );
  }

  async function getAgentScores() {
    await resolveSiteIds();

    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.agentScores + // <-- Now using the dynamic config ID
      "/items?expand=fields($select=AgentEmail,AgentName,CurrentPoints,LifetimePoints)&$top=500";

    const raw = await getAllItems(url);

    return raw.map((item) => {
      const f = item.fields || {};
      return {
        id: item.id,
        AgentEmail: f.AgentEmail || "",
        AgentName: f.AgentName || "",
        CurrentPoints:
          typeof f.CurrentPoints === "number" ? f.CurrentPoints : 0,
        LifetimePoints:
          typeof f.LifetimePoints === "number" ? f.LifetimePoints : 0,
      };
    });
  }

  async function getAgentScoreById(itemId) {
    await resolveSiteIds();

    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.agentScores +
      "/items/" +
      itemId +
      "?expand=fields($select=AgentEmail,AgentName,CurrentPoints,LifetimePoints)";

    const item = await apiFetch(url, { method: "GET" });
    const f = (item && item.fields) || {};
    return {
      id: item.id,
      AgentEmail: f.AgentEmail || "",
      AgentName: f.AgentName || "",
      CurrentPoints: typeof f.CurrentPoints === "number" ? f.CurrentPoints : 0,
      LifetimePoints:
        typeof f.LifetimePoints === "number" ? f.LifetimePoints : 0,
    };
  }

  async function createAgentScore(email, name) {
    await resolveSiteIds();

    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.agentScores +
      "/items";

    const payload = {
      fields: {
        AgentEmail: email,
        AgentName: name,
        CurrentPoints: 0,
        LifetimePoints: 0,
      },
    };

    // 🚀 Pattern Shift: Using the options object for the POST request
    const res = await apiFetch(url, {
      method: "POST",
      body: payload,
    });

    return {
      id: res.id,
      AgentEmail: email,
      AgentName: name,
      CurrentPoints: 0,
      LifetimePoints: 0,
    };
  }

  async function checkLedgerForDuplicate(leadId, actionType) {
    if (!leadId || !actionType) return false;

    await resolveSiteIds();

    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.agentScoresLedger +
      `/items?$expand=fields&$filter=fields/LeadID eq '${leadId}' and fields/ActionType eq '${actionType}'`;

    try {
      // 🚀 Pattern Shift: Using the options object for the GET request
      const res = await apiFetch(url, { method: "GET" });

      if (res && res.value && res.value.length > 0) {
        return true;
      }
      return false;
    } catch (err) {
      console.error("Ledger Check Error:", err);
      // Safe-fail: Assume duplicate if check fails to prevent double-point awarding
      return true;
    }
  }

  // ── THE RECEIPT: Write the transaction to the Ledger ──
  async function writeLedgerTransaction(
    agentEmail,
    actionType,
    pointValue,
    leadId = "",
  ) {
    await resolveSiteIds();

    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.agentScoresLedger +
      "/items";

    // Generate a unique transaction ID
    const transactionId = `${agentEmail}_${actionType}_${Date.now()}`;

    const payload = {
      fields: {
        Title: transactionId,
        AgentEmail: agentEmail,
        ActionType: actionType,
        PointValue: pointValue,
        LeadID: leadId,
      },
    };

    // 🚀 Pattern Shift: Using the options object for the POST request
    await apiFetch(url, {
      method: "POST",
      body: payload,
    });
  }

  async function updateAgentScore(itemId, currentPoints, lifetimePoints) {
    await resolveSiteIds();

    const url =
      base +
      "/sites/" +
      siteIds.team +
      "/lists/" +
      lists.agentScores +
      "/items/" +
      itemId +
      "/fields";

    const payload = {
      CurrentPoints: currentPoints,
      LifetimePoints: lifetimePoints,
    };

    // 🚀 Pattern Shift: Using the options object with If-Match to prevent score conflicts
    await apiFetch(url, {
      method: "PATCH",
      body: payload,
      headers: {
        "If-Match": "*",
      },
    });
  }

  // ============================================================
  //  ACTIVITY LOG
  // ============================================================
  // ============================================================
  //  ACTIVITY LOG (WITH COLD-BOOT STREAMING ENGINE)
  // ============================================================

  async function getActivityLog(
    lastSyncDate = null,
    existingLogs = [],
    isDeltaRefresh = false,
  ) {
    await resolveSiteIds();

    // 🚀 STEP 1: Load from IndexedDB
    if (!existingLogs || existingLogs.length === 0) {
      existingLogs = await LocalDB.getAllItems("activity_logs");
      existingLogs.sort((a, b) => {
        const tA = a.timestamp || "";
        const tB = b.timestamp || "";
        return tB > tA ? 1 : tB < tA ? -1 : 0;
      });
      if (existingLogs.length > 0) {
        console.log(
          `📦 [Graph.getActivityLog] Loaded ${existingLogs.length} logs from IndexedDB.`,
        );
      }
    }

    // 🛑 THE AUTO-HEALER
    if (lastSyncDate && existingLogs.length < 5) {
      console.warn(
        "⚠️ Auto-Healer: Missing log cache detected. Wiping ghost token.",
      );
      localStorage.removeItem("RaimakActivityLastSyncDate");
      lastSyncDate = null;
      existingLogs = [];
    }

    // 🚀 STEP 2: CHECK FOR 30+ DAY STALE CACHE OR FIRST LOGIN
    let isStaleCache = false;
    if (lastSyncDate && typeof lastSyncDate === "string") {
      const parsedLastSync = safeDate(lastSyncDate);
      if (parsedLastSync) {
        const daysSinceSync =
          (Date.now() - parsedLastSync.getTime()) / (1000 * 60 * 60 * 24);
        if (daysSinceSync > 30) {
          isStaleCache = true;
          console.warn(
            `⏳ [Graph.getActivityLog] Activity cache is ${Math.round(daysSinceSync)} days old (>30 days). Forcing Cold Boot.`,
          );
        }
      }
    } else {
      isStaleCache = true;
    }

    // 🚀 STEP 3: GUARANTEED COLD BOOT TRIGGER
    const isColdBoot = existingLogs.length < 1000 || isStaleCache;

    const selectedFields =
      "LeadID,LeadId,Title,LeadName,ActionType,Action,Activity,AgentEmail,Agent,Notes,Created";
    let url =
      base +
      "/sites/" +
      siteIds.leadship +
      "/lists/" +
      lists.activityLog +
      `/items?expand=fields($select=${selectedFields})&$select=id,createdDateTime&$top=5000`;

    // ==========================================
    // 🍏 🚀 THE IOS SERVER-SIDE CHOKE
    // ==========================================
    let applyFilterDate = null;

    if (!isColdBoot && lastSyncDate && typeof lastSyncDate === "string") {
      applyFilterDate = lastSyncDate;
    }

    const isIOS =
      /iPad|iPhone|iPod/.test(navigator.userAgent) ||
      (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);

    if (isIOS) {
      const cutoff = new Date();
      cutoff.setDate(cutoff.getDate() - 30);

      const filterDateObj = safeDate(applyFilterDate);
      if (!filterDateObj || filterDateObj < cutoff) {
        applyFilterDate = cutoff.toISOString();
        console.log(
          "[Perf] iOS Server Choke Engaged: Forcing SharePoint to only send 30 days.",
        );
      }
    }

    // 🕒 THE 5-MINUTE OVERLAP BUFFER & MAC FIX
    if (applyFilterDate) {
      const parsed = safeDate(applyFilterDate);
      if (parsed) {
        // Only wind back 5 minutes if we are using the actual delta sync date (not the strict 30 day cutoff)
        if (applyFilterDate === lastSyncDate) {
          parsed.setMinutes(parsed.getMinutes() - 5);
        }
        url += `&$filter=fields/Created gt '${parsed.toISOString()}'`;
      }
    }
    // ==========================================

    // 🚀 STEP 4: Fetch with Streamed Progress Modal if Cold Booting
    let raw = [];
    if (isColdBoot) {
      raw = await getActivityLogStreamed("activity_logs", url);
    } else {
      raw = await getAllItems(url);
    }

    if (raw.length === 0) {
      if (isDeltaRefresh) UI.showToast("✅ Logs are up to date.", "success");
      return { updatedLogs: existingLogs, newSyncDate: lastSyncDate };
    }

    // 🚀 STEP 5: Normalize the new logs
    const newLogs = raw.map((item) => {
      const f = item.fields || {};
      return {
        id: item.id,
        leadId: String(f.LeadID || f.LeadId || ""),
        leadName: f.Title || f.LeadName || "",
        action: f.ActionType || f.Action || f.Activity || "",
        agent: f.AgentEmail || f.Agent || "",
        agentEmail: f.AgentEmail || "",
        notes: f.Notes || "",
        timestamp: item.createdDateTime || f.Created || null,
      };
    });

    if (!isColdBoot) {
      await LocalDB.saveItems("activity_logs", newLogs);
    }

    // 🗺️ FIX: MAP DEDUPLICATOR FOR ACTIVITY LOGS
    const logMap = new Map();
    existingLogs.forEach((l) => logMap.set(l.id, l));
    newLogs.forEach((l) => logMap.set(l.id, l));

    const finalizedLogs = Array.from(logMap.values());

    // Fast ISO string sort (avoids 2.8M Date allocations on 120k rows)
    finalizedLogs.sort((a, b) => {
      const tA = a.timestamp || "";
      const tB = b.timestamp || "";
      return tB > tA ? 1 : tB < tA ? -1 : 0;
    });

    // 🚀 STEP 7: Update the Sync Date (Stack-Safe for 120k+ rows)
    let maxTime = 0;
    for (let i = 0; i < newLogs.length; i++) {
      const parsed = safeDate(newLogs[i].timestamp);
      if (parsed) {
        const time = parsed.getTime();
        if (!isNaN(time) && time > maxTime) {
          maxTime = time;
        }
      }
    }

    let newLastSyncDate = lastSyncDate;
    if (maxTime > 0) {
      newLastSyncDate = new Date(maxTime).toISOString();
      localStorage.setItem("RaimakActivityLastSyncDate", newLastSyncDate);
    }

    if (lastSyncDate && isDeltaRefresh) {
      UI.showToast(`✅ Synced ${newLogs.length} new logs.`, "success");
    }

    return {
      updatedLogs: finalizedLogs,
      newSyncDate: newLastSyncDate,
    };
  }

  async function getActivityLogStreamed(storeName, initialUrl) {
    const items = [];
    let next = initialUrl;
    let pageCount = 0;

    // 🚀 1. QUERY SHAREPOINT METADATA FOR EXACT ITEM COUNT
    // Using siteIds.leadship since activityLog lives on the leadship site!
    let exactTotal = 50000; // Fallback default
    try {
      const metaUrl = `${base}/sites/${siteIds.leadship}/lists/${lists.activityLog}?$select=id,list`;
      const metaRes = await apiFetch(metaUrl, { method: "GET" });
      if (
        metaRes &&
        metaRes.list &&
        typeof metaRes.list.itemCount === "number"
      ) {
        exactTotal = metaRes.list.itemCount;
        console.log(
          `🎯 [Graph.getActivityLogStreamed] Exact Activity Log size: ${exactTotal.toLocaleString()}`,
        );
      }
    } catch (metaErr) {
      console.warn(
        "⚠️ Could not fetch exact activity itemCount; falling back to 50,000 estimate.",
        metaErr,
      );
    }

    // 🚀 2. FIND OR BUILD THE MODAL WITH MAX Z-INDEX
    let modal = document.getElementById("cold-boot-overlay");
    if (!modal) {
      modal = document.createElement("div");
      modal.id = "cold-boot-overlay";
      modal.style.cssText =
        "position: fixed; inset: 0; background: rgba(4, 8, 17, 0.94); backdrop-filter: blur(10px); z-index: 2147483647; display: flex; align-items: center; justify-content: center; padding: 20px;";
      modal.innerHTML = `
        <div class="card" style="max-width: 440px; width: 100%; padding: 32px; text-align: center; border: 1px solid rgba(0, 212, 255, 0.3); background: rgba(13, 27, 62, 0.85); box-shadow: 0 0 50px rgba(0, 212, 255, 0.2); border-radius: 16px;">
          <div style="font-size: 48px; margin-bottom: 16px;">⚡</div>
          <h2 id="cold-boot-title" style="font-family: var(--font-head, sans-serif); font-size: 24px; font-weight: 700; text-transform: uppercase; letter-spacing: 1px; margin-bottom: 8px; color: #ffffff;">
            Caching Activity History
          </h2>
          <p id="cold-boot-desc" style="color: #94a3b8; font-size: 13px; margin-bottom: 24px; line-height: 1.5;">
            Downloading floor activity history to your device for instant offline reporting and leaderboard tracking.
          </p>
          <div style="width: 100%; background: rgba(0, 0, 0, 0.6); height: 10px; border-radius: 5px; overflow: hidden; border: 1px solid rgba(255, 255, 255, 0.1); margin-bottom: 12px;">
            <div id="cold-boot-fill" style="width: 0%; height: 100%; background: linear-gradient(90deg, #2563b0, #00d4ff); transition: width 0.3s ease; box-shadow: 0 0 12px rgba(0, 212, 255, 0.8);"></div>
          </div>
          <div style="display: flex; justify-content: space-between; font-family: var(--font-mono, monospace); font-size: 11px; color: #94a3b8;">
            <span id="cold-boot-status">Connecting to Microsoft Graph...</span>
            <span id="cold-boot-percent" style="color: #00ff88; font-weight: 700;">0%</span>
          </div>
        </div>
      `;
    } else {
      // If modal was already open from getLeads(), update the text seamlessly!
      const titleEl = modal.querySelector("h2");
      const descEl = modal.querySelector("p");
      if (titleEl) titleEl.textContent = "CACHING ACTIVITY HISTORY";
      if (descEl)
        descEl.textContent =
          "Downloading floor activity history to your device for instant offline reporting and leaderboard tracking.";
    }

    // Always re-append to document.body to ensure top-level z-index stacking
    document.body.appendChild(modal);
    modal.style.display = "flex";

    const fill = document.getElementById("cold-boot-fill");
    const statusText = document.getElementById("cold-boot-status");
    const percentText = document.getElementById("cold-boot-percent");

    // Reset progress bar to 0% for the activity phase
    if (fill) fill.style.width = "0%";
    if (percentText) percentText.textContent = "0%";

    try {
      while (next) {
        pageCount++;
        if (statusText)
          statusText.textContent = `Downloading activity batch #${pageCount}...`;

        const data = await apiFetch(next, {
          method: "GET",
          maxRetries: 7,
          headers: { Prefer: "allow-throttleable-queries" },
        });

        if (data && data.value) {
          items.push(...data.value);

          // Stream page directly into IndexedDB immediately
          const normalizedChunk = data.value.map((item) => {
            const f = item.fields || {};
            return {
              id: item.id,
              leadId: String(f.LeadID || f.LeadId || ""),
              leadName: f.Title || f.LeadName || "",
              action: f.ActionType || f.Action || f.Activity || "",
              agent: f.AgentEmail || f.Agent || "",
              agentEmail: f.AgentEmail || "",
              notes: f.Notes || "",
              timestamp: item.createdDateTime || f.Created || null,
            };
          });

          await LocalDB.saveItems(storeName, normalizedChunk);

          // Calculate exact progress against metadata count
          const currentPct = Math.min(
            99,
            Math.round((items.length / exactTotal) * 100),
          );
          if (fill) fill.style.width = `${currentPct}%`;
          if (percentText) percentText.textContent = `${currentPct}%`;
          if (statusText)
            statusText.textContent = `Cached ${items.length.toLocaleString()} of ${exactTotal.toLocaleString()} logs...`;
        }

        next = data["@odata.nextLink"] || null;

        // ⏱️ Polite 350ms pacing between pages to avoid HTTP 429 throttling
        if (next) {
          await new Promise((resolve) => setTimeout(resolve, 350));
        }
      }

      if (fill) fill.style.width = "100%";
      if (percentText) percentText.textContent = "100%";
      if (statusText) statusText.textContent = "Activity cache ready!";
      await new Promise((resolve) => setTimeout(resolve, 600));
    } catch (error) {
      console.error("❌ Activity log cold boot streaming failed:", error);
      if (window.UI && UI.showToast) {
        UI.showToast(
          "Sync interrupted. Partially cached activity logs.",
          "warning",
        );
      }
    } finally {
      if (modal) modal.style.display = "none";
    }

    return items;
  }

  async function getActivityLogForToday() {
    await resolveSiteIds();

    const selectedFields =
      "LeadID,LeadId,Title,LeadName,ActionType,Action,Activity,AgentEmail,Agent,Notes,Created";

    const url =
      base +
      "/sites/" +
      siteIds.leadship +
      "/lists/" +
      lists.activityLog +
      `/items?expand=fields($select=${selectedFields})&$select=id,createdDateTime&$top=5000`;

    let next = url;
    const todayStr = new Date().toDateString();
    const todayLogs = [];

    try {
      while (next) {
        // 🚀 Pattern Shift: Method and Headers wrapped into the options object
        const response = await apiFetch(next, {
          method: "GET",
          headers: {
            Prefer: "allow-throttleable-queries",
          },
        });

        const items = response.value || [];

        for (const item of items) {
          const f = item.fields || {};
          const timestamp = item.createdDateTime || f.Created;

          if (!timestamp) continue;

          if (new Date(timestamp).toDateString() === todayStr) {
            todayLogs.push({
              id: item.id,
              leadId: String(f.LeadID || f.LeadId || ""),
              leadName: f.Title || f.LeadName || "",
              action: f.ActionType || f.Action || f.Activity || "",
              agent: f.AgentEmail || f.Agent || "",
              agentEmail: f.AgentEmail || "",
              notes: f.Notes || "",
              timestamp: timestamp,
            });
          }
        }

        next = response["@odata.nextLink"] || null;
      }
    } catch (err) {
      console.error("Failed to fetch today's logs:", err);
    }

    // Newest logs at index 0 for the UI
    return todayLogs.reverse();
  }

  async function logActivity(entry) {
    await resolveSiteIds();
    const url =
      base +
      "/sites/" +
      siteIds.leadship + // 🚀 Using your 'leadship' site ID
      "/lists/" +
      lists.activityLog +
      "/items";

    // 🚀 THE FIX: Wrap the method and body into a single options object
    // to match your upgraded apiFetch signature.
    await apiFetch(url, {
      method: "POST",
      body: {
        fields: entry,
      },
    });
  }

  // Get today's sold leads based on activity log entries.
  // Fetches leads directly to avoid timing issues with State.leads.
  function getTodaySales(todayLogs = []) {
    // 1. THE MAPPER: Build the translation dictionary from contractors
    const nameLookup = {};
    (State.contractors || []).forEach((c) => {
      if (c.email) nameLookup[c.email.toLowerCase().trim()] = c.name;
    });

    const sales = [];
    const seenLeadIds = new Set(); // The Bouncer
    const todayStr = new Date().toDateString(); // Get today's date for filtering

    todayLogs.forEach(function (e) {
      // 🛑 CRITICAL: Make sure the log actually happened today!
      const isToday =
        e.timestamp && new Date(e.timestamp).toDateString() === todayStr;

      if (isToday && e.action === "Status: " + Config.soldStatus && e.leadId) {
        // Only count the sale if we haven't seen this exact lead ID yet today
        if (!seenLeadIds.has(e.leadId)) {
          seenLeadIds.add(e.leadId);

          // 2. THE INTERCEPT: Translate the raw agent ID before saving it
          const rawAgent = e.agent || "Unknown";
          const displayName =
            nameLookup[rawAgent.toLowerCase().trim()] || rawAgent;

          sales.push({
            id: e.leadId,
            name: e.leadName || "Unknown Lead",
            soldBy: displayName, // Saves "John Doe" instead of "jdoe@..."
            assignedTo: displayName, // Saves "John Doe" instead of "jdoe@..."
            modified: e.timestamp,
            saleTime: e.timestamp,
          });
        }
      }
    });

    return sales;
  }

  // Get daily activity stats per agent for the report.
  // Maps agent emails back to display names via the contractors list.
  async function getDailyStats() {
    const log = State.activityLog || [];
    const today = new Date().toDateString();

    const todayEntries = log.filter(
      (e) => e.timestamp && new Date(e.timestamp).toDateString() === today,
    );

    const emailToName = {};
    (State.contractors || []).forEach((c) => {
      if (c.email) emailToName[c.email.toLowerCase().trim()] = c.name;
    });

    const stats = {};
    for (const entry of todayEntries) {
      const rawAgent = entry.agent || entry.AgentEmail || "";
      const agentEmail = rawAgent.toLowerCase().trim();
      const agent = emailToName[agentEmail] || rawAgent || "Unknown";

      if (!stats[agent]) {
        stats[agent] = {
          agent,
          actions: [],
          uniqueLeads: new Set(),
          uniqueSales: new Set(),
          uniqueScrubs: new Set(),
        };
      }

      const actionStr = (entry.action || entry.ActionType || "").trim();
      const leadId = entry.leadId || entry.LeadID;

      // Check if it's a contact
      const isContact =
        actionStr &&
        (actionStr.indexOf("Status:") === 0 || actionStr.includes("Contact"));
      if (isContact && leadId) stats[agent].uniqueLeads.add(String(leadId));

      // Check if it's a sale
      if (actionStr === "Status: " + Config.soldStatus && leadId)
        stats[agent].uniqueSales.add(String(leadId));

      // Check if it's any Scrub (BTN Added, Bad Lead, Pending Order, etc.)
      const isScrub = actionStr.toLowerCase().startsWith("scrubbed");
      if (isScrub && leadId) stats[agent].uniqueScrubs.add(String(leadId));

      stats[agent].actions.push(entry);
    }

    return Object.values(stats)
      .map(function (s) {
        // 🚀 CALCULATE AVERAGE CADENCE
        const sorted = s.actions.sort(
          (a, b) => new Date(a.timestamp) - new Date(b.timestamp),
        );
        let totalDiff = 0;
        let intervalCount = 0;

        for (let i = 1; i < sorted.length; i++) {
          const diff =
            new Date(sorted[i].timestamp) - new Date(sorted[i - 1].timestamp);

          // Only count intervals under 30 minutes (exclude lunch/long breaks)
          if (diff > 0 && diff < 30 * 60 * 1000) {
            totalDiff += diff;
            intervalCount++;
          }
        }

        const avgMs = intervalCount > 0 ? totalDiff / intervalCount : 0;
        const mins = Math.floor(avgMs / 60000);
        const secs = Math.floor((avgMs % 60000) / 1000);

        s.avgTime = avgMs > 0 ? `${mins}m ${secs}s` : "—";
        s.contacts = s.uniqueLeads.size;
        s.sold = s.uniqueSales.size;
        s.scrubs = s.uniqueScrubs.size;

        delete s.uniqueLeads;
        delete s.uniqueSales;
        delete s.uniqueScrubs;
        return s;
      })
      .sort((a, b) => b.contacts - a.contacts || b.scrubs - a.scrubs);
  }

  // ============================================================
  //  SUPPORT TICKETS (LIGHT TICKETS)
  // ============================================================

  async function createSupportTicket(ticketFields) {
    await resolveSiteIds();

    if (!lists.supportTicketList) {
      throw new Error("Missing Config.sharePoint.lists.supportTicketList.");
    }

    const url =
      base +
      "/sites/" +
      siteIds.leadship + // Swap to siteIds.team if the list lives on the team site
      "/lists/" +
      lists.supportTicketList +
      "/items";

    return apiFetch(url, {
      method: "POST",
      body: { fields: ticketFields },
    });
  }

  async function getSupportTickets() {
    await resolveSiteIds();

    const url =
      base +
      "/sites/" +
      siteIds.leadship + // Match the site used above
      "/lists/" +
      lists.supportTicketList +
      "/items?expand=fields&$top=500";

    const raw = await getAllItems(url);

    return raw
      .map((item) => {
        const f = item.fields || {};
        return {
          id: item.id,
          ticketId: f.Title || "",
          agent: f.Agent || "",
          body: f.Body || "",
          status: f.Status || "Unresolved",
          origin: f.Origin || "",
          debugOutput: f.DebugOutput || "",
          createdAt: item.createdDateTime || f.Created || null,
          modified: item.lastModifiedDateTime || null,
        };
      })
      .sort((a, b) => {
        const tA = a.createdAt || "";
        const tB = b.createdAt || "";
        return tB > tA ? 1 : tB < tA ? -1 : 0;
      });
  }

  async function updateSupportTicket(itemId, fields) {
    await resolveSiteIds();

    const url =
      base +
      "/sites/" +
      siteIds.leadship + // Match the site used above
      "/lists/" +
      lists.supportTicketList +
      "/items/" +
      itemId +
      "/fields";

    return apiFetch(url, {
      method: "PATCH",
      body: fields,
      headers: {
        "If-Match": "*",
      },
    });
  }

  // ============================================================
  //  BUSINESS RULES
  // ============================================================

  function applyBusinessRules(leads, contractors) {
    const now = new Date();
    const { coolOffDays, maxLeadsPerAgent, recycleAfterDays } = Config.rules;

    const agentCounts = {};
    for (const lead of leads) {
      if (lead.assignedTo && !Config.terminalStatuses.includes(lead.status)) {
        agentCounts[lead.assignedTo] = (agentCounts[lead.assignedTo] || 0) + 1;
      }
    }

    return leads.map(function (lead) {
      const flags = [];
      const assignedLower = (lead.assignedTo || "").trim().toLowerCase();

      // 🚀 CELINDA SHIELD: Bypass all recycle rules for incomplete holding campaigns
      const isCelinda =
        assignedLower === "remote incomplete" ||
        assignedLower === "florida incomplete";

      // 🚀 THE BOUNCER: Is an agent actually holding this lead?
      const isAssigned = assignedLower !== "";

      // 🛡️ THE CALLBACK SHIELD: Does the lead have a scheduled follow-up?
      const hasCallback = !!lead.callbackAt;

      // 🚀 THE DRY FIX: One single source of truth for the entire app!
      if (Graph.isInCoolOff(lead)) {
        flags.push("cool_off");
      }

      // If it's not Celinda, run standard recycle rules
      if (!isCelinda) {
        // 🛡️ NEW REPAIR SHIELD: If this lead was assigned within the last 48 hours (like a bulk repair),
        // give the agent their full grace period. Do NOT recycle it for being stale.
        let justAssigned = false;
        if (lead.lastAssigned) {
          const hoursSinceAssigned =
            (now - new Date(lead.lastAssigned)) / (1000 * 60 * 60);
          if (hoursSinceAssigned < 48) {
            justAssigned = true;
          }
        }

        if (lead.lastContacted) {
          const daysSince = (now - new Date(lead.lastContacted)) / 86400000;

          // 3RD CONTACT RECYCLE: Only flag if assigned, out of cool-off, no callback, and NOT just assigned
          if (
            lead.status === "3rd Contact" &&
            daysSince >= coolOffDays &&
            isAssigned &&
            !hasCallback &&
            !justAssigned
          ) {
            flags.push("needs_recycle");
          }
        }

        // STALE / IDLE RECYCLE LOGIC
        if (lead.lastAssigned) {
          const daysSinceAssigned =
            (now - new Date(lead.lastAssigned)) / 86400000;

          if (
            daysSinceAssigned > recycleAfterDays &&
            !Config.terminalStatuses.includes(lead.status) &&
            lead.status !== "3rd Contact" &&
            isAssigned &&
            !hasCallback &&
            !justAssigned
          ) {
            flags.push("needs_recycle");
          }
        } else {
          // FALLBACK: Use the old logic if LastAssigned is not set
          const ref =
            lead.lastTouchedOn || lead.LastTouchedOn || lead.lastContacted;

          if (
            ref &&
            !Config.terminalStatuses.includes(lead.status) &&
            lead.status !== "3rd Contact" &&
            isAssigned &&
            !hasCallback &&
            !justAssigned
          ) {
            const daysSince = (now - new Date(ref)) / 86400000;
            if (daysSince > recycleAfterDays) flags.push("needs_recycle");
          }
        }
      }

      if (lead.assignedTo && agentCounts[lead.assignedTo] > maxLeadsPerAgent) {
        flags.push("agent_overloaded");
      }

      return Object.assign({}, lead, {
        flags: flags,
        agentLeadCount: agentCounts[lead.assignedTo] || 0,
      });
    });
  }

  // 🛑 Check SharePoint LMSSuspensions list
  async function checkSuspensionStatus(agentEmail) {
    if (!agentEmail) return false;

    try {
      await resolveSiteIds();
      const emailLower = agentEmail.toLowerCase().trim();

      const url =
        base +
        "/sites/" +
        siteIds.leadship +
        "/lists/" +
        Config.sharePoint.lists.suspensionsList +
        "/items?expand=fields";

      const response = await apiFetch(url, { method: "GET" });
      const records = response ? response.value || [] : [];

      if (records.length === 0) return false;

      const now = new Date();

      const parseDuration = (timeString) => {
        if (!timeString) return 0;
        const parts = timeString.split(" ");
        const amount = parseInt(parts[0], 10) || 0;
        const unit = parts[1] ? parts[1].toLowerCase() : "";

        let days = 0;
        if (unit.includes("day")) days = amount;
        if (unit.includes("week")) days = amount * 7;

        return days * 24 * 60 * 60 * 1000;
      };

      // Loop through records
      for (let i = 0; i < records.length; i++) {
        const item = records[i];
        const fields = item.fields;
        const lookupId = fields.AgentLookupId;

        // Skip if the team lead left the Person column blank
        if (!lookupId) continue;

        const createdDate = new Date(item.createdDateTime);
        const durationMs = parseDuration(fields.SuspensionTime);
        const expirationDate = new Date(createdDate.getTime() + durationMs);

        // First, check if this suspension record is actually still active time-wise
        if (now < expirationDate) {
          // 🚀 THE DECODER: It's an active suspension, so we ask SharePoint who this ID belongs to
          const userUrl =
            base +
            "/sites/" +
            siteIds.leadship +
            "/lists/User Information List/items/" +
            lookupId +
            "?expand=fields";

          try {
            const userRes = await apiFetch(userUrl, { method: "GET" });
            if (userRes && userRes.fields) {
              // Extract the email from the hidden system list
              const recordEmail = (userRes.fields.EMail || "")
                .toLowerCase()
                .trim();

              // Now we check if it matches the current logged-in agent!
              if (recordEmail === emailLower) {
                console.warn(
                  `Agent is suspended until ${expirationDate.toLocaleString()}`,
                );
                return expirationDate;
              }
            }
          } catch (userErr) {
            console.warn(
              "Failed to decode AgentLookupId against SharePoint system",
              userErr,
            );
          }
        }
      }

      return false; // Time served!
    } catch (err) {
      console.error("Failed to check suspension status:", err);
      return false;
    }
  }

  function canAgentTakeLead(agentName, leads) {
    const count = leads.filter(function (l) {
      return (
        l.assignedTo === agentName &&
        !Config.terminalStatuses.includes(l.status)
      );
    }).length;
    return count < Config.rules.maxLeadsPerAgent;
  }

  // Recycle a lead — record previous agent, unassign, reset to New
  async function recycleLead(leadId, currentAgent) {
    await resolveSiteIds();

    const lead = State
      ? State.leads.find(function (l) {
          return l.id === leadId;
        })
      : null;

    const prev = lead ? lead.previousAgents || "" : "";
    const newPrev = prev ? prev + ", " + currentAgent : currentAgent;

    // 🚀 THE FIX: Stamp it with today's date instead of null
    const todayDate = new Date().toISOString().split("T")[0];

    // 🛑 THE INTERCEPTOR: Check if this lead has the D2D bounty flag
    const isFlagged =
      lead &&
      (lead.flaggedForExport === true || lead.FlaggedForExport === true);

    // If flagged, lock it away. Otherwise, toss it back in the "New" pool.
    const targetStatus = isFlagged ? "D2D Lead" : "New";

    await updateLead(leadId, {
      Status: targetStatus,
      Agent_x0020_Assigned: null,
      PreviousAgents: newPrev,
      CallbackDateTime: null,
      LastTouchedOn: todayDate, // Resets the clock!
    });
  }

  function isInCoolOff(lead) {
    // Temporary Frontier NC/SC blackout: 12/4/26 11:00 PM EST to 12/7/26 8:00 AM EST
    const leadState = (lead.state || "").trim().toUpperCase();
    const isBlackoutState =
      leadState === "NC" ||
      leadState === "SC" ||
      leadState === "NORTH CAROLINA" ||
      leadState === "SOUTH CAROLINA";

    if (isBlackoutState) {
      const now = Date.now();
      const blackoutStart = Date.parse("2026-12-04T23:00:00-05:00");
      const blackoutEnd = Date.parse("2027-12-07T08:00:00-05:00");

      if (now >= blackoutStart && now < blackoutEnd) {
        return true;
      }
    }

    const currentStatus = (lead.status || "").trim().toLowerCase();

    if (currentStatus === "new") return false;

    if (!lead.lastContacted) return false;
    const daysSince = (new Date() - new Date(lead.lastContacted)) / 86400000;
    return daysSince < Config.rules.coolOffDays;
  }

  // Count unique leads an agent contacted today.
  // Accepts email directly for reliable matching against activity log.
  function agentContactsToday(agentEmail, activityLog) {
    const emailLower = (agentEmail || "").toLowerCase().trim();
    const uniqueLeads = new Set();

    activityLog.forEach(function (e) {
      // Safety check: Handle both your mapped frontend names AND raw Graph API names
      const entryAgent = (e.agent || e.AgentEmail || "").toLowerCase().trim();
      const actionStr = e.action || e.ActionType || "";
      const leadId = e.leadId || e.LeadID;

      // Is it an actual lead touch?
      const isContact =
        actionStr.startsWith("Status:") ||
        actionStr === "1st Contact" ||
        actionStr === "2nd Contact" ||
        actionStr === "3rd Contact";

      // If it's a contact, by this agent, add the lead ID to the unique Set
      if (isContact && entryAgent === emailLower && leadId) {
        uniqueLeads.add(leadId);
      }
    });

    // A Set automatically prevents duplicates, so its size is the exact number of unique leads worked!
    return uniqueLeads.size;
  }

  // ============================================================
  //  REWARD SHOP (TREMENDOUS API MIDDLEMAN)
  // ============================================================

  async function createRewardOrder(agentEmail, rewardId, cost) {
    if (!agentEmail || !rewardId || !cost) {
      throw new Error("Missing required data to process reward.");
    }

    await resolveSiteIds();

    // Using the leadship site assuming you want to keep this list secure/hidden from the general team site
    const url =
      base +
      "/sites/" +
      siteIds.leadship +
      "/lists/" +
      Config.sharePoint.lists.rewardOrdersList + // 🚀 We will need to add this to Config!
      "/items";

    const payload = {
      fields: {
        Title: rewardId, // e.g., "visa_25"
        AgentEmail: agentEmail,
        Status: "Pending", // Power Automate will watch for "Pending"
      },
    };

    // Use your robust wrapper
    const res = await apiFetch(url, {
      method: "POST",
      body: payload,
    });

    return res;
  }

  // ==========================================
  // 🛠️ MAC SAFE-DATE UTILITY
  // ==========================================
  function safeDate(dateStr) {
    if (!dateStr) return null;

    let str = String(dateStr).trim();

    // Convert spaces to 'T' for strict ISO parsing
    if (str.includes(" ") && !str.includes("T")) {
      str = str.replace(" ", "T");
    }

    let d = new Date(str);

    // The WebKit Fallback: If it's NaN and has hyphens, swap to slashes for Mac/Safari
    if (isNaN(d.getTime()) && str.includes("-")) {
      d = new Date(str.replace(/-/g, "/"));
    }

    return isNaN(d.getTime()) ? null : d;
  }

  return {
    apiFetch,
    getLeads,
    addLead,
    updateLead,
    assignAgent,
    recycleLead,
    getNextLeadForAgent,
    getContractors,
    getActivityLog,
    getActivityLogForToday,
    logActivity,
    getTodaySales,
    getDailyStats,
    resolveSiteIds,
    applyBusinessRules,
    checkSuspensionStatus,
    canAgentTakeLead,
    isInCoolOff,
    agentContactsToday,
    getAgentScores,
    getAgentScoreById,
    createAgentScore,
    checkLedgerForDuplicate,
    writeLedgerTransaction,
    updateAgentScore,
    createRewardOrder,
    createSupportTicket,
    getSupportTickets,
    updateSupportTicket,
  };
})();
