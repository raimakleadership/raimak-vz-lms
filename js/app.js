// Raimak LMS - App Logic v3.0
window._isWorkingCallback = false;
const cachedSkips = sessionStorage.getItem("_skippedSessionLeads");
window._skippedSessionLeads = cachedSkips ? JSON.parse(cachedSkips) : [];
const savedSyncDate = localStorage.getItem("RaimakVZActivityLastSyncDate");
const savedLeadsSyncDate = localStorage.getItem("RaimakVZLeadsLastSyncDate");
const savedSmsSyncDate = localStorage.getItem("RaimakVZSMSLastSyncDate");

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
  lastSmsSyncDate: savedSmsSyncDate || null,
};

// ============================================================
// 📱 GLOBAL SMS CONSOLE CONTROLLER
// ============================================================
const SMS = {
  currentLead: null,

  // 1. Loads the chat history when a lead is pulled up
  loadConversation: async function (lead) {
    this.currentLead = lead;

    const thread = document.getElementById("sms-message-thread");
    const nameEl = document.getElementById("sms-lead-name");
    const phoneEl = document.getElementById("sms-lead-phone");
    const dot = document.getElementById("sms-status-dot");
    const input = document.getElementById("sms-input-box");
    const sendBtn = document.getElementById("btn-send-sms");
    const optOutBanner = document.getElementById("sms-optout-banner");

    // If the elements aren't on screen (e.g., in a different view), just exit
    if (!thread || !nameEl) return;

    if (!lead || !lead.cbr) {
      nameEl.textContent = "No Lead Selected";
      phoneEl.textContent = "--";
      thread.innerHTML = `<div style="text-align: center; color: #475569; font-size: 13px; margin: auto;">Select a lead to view messages.</div>`;
      if (input) input.disabled = true;
      if (sendBtn) sendBtn.disabled = true;
      return;
    }

    const cleanCBR = lead.cbr.replace(/\D/g, "");
    nameEl.textContent = lead.name;
    phoneEl.textContent = lead.cbr;
    thread.innerHTML = `<div style="text-align: center; color: #475569; font-size: 13px; margin: auto;">Loading conversation...</div>`;

    try {
      // 🚀 Fetch from SharePoint
      const messages = await Graph.getLeadMessages(cleanCBR);
      thread.innerHTML = "";

      // Check if they previously opted out (hard STOP)
      const hasOptedOut = messages.some(
        (m) =>
          m.direction === "Inbound" &&
          /\b(stop|unsubscribe|cancel|quit)\b/i.test(m.message),
      );

      if (hasOptedOut || lead.status === "Do Not Contact") {
        optOutBanner.style.display = "flex";
        input.disabled = true;
        sendBtn.disabled = true;
        dot.style.background = "#ff3b30";
        dot.style.boxShadow = "0 0 8px #ff3b30";
      } else {
        optOutBanner.style.display = "none";
        input.disabled = false;
        sendBtn.disabled = false;
        dot.style.background = "#00e676";
        dot.style.boxShadow = "0 0 8px #00e676";
      }

      if (messages.length === 0) {
        thread.innerHTML = `<div style="text-align: center; color: #475569; font-size: 13px; margin: auto;">No previous messages. Send a text to start the conversation!</div>`;
      } else {
        messages.forEach((msg) => {
          thread.insertAdjacentHTML("beforeend", this.renderBubble(msg));
        });
        thread.scrollTop = thread.scrollHeight;
      }
    } catch (e) {
      console.error("SMS Load Error:", e);
      thread.innerHTML = `<div style="text-align: center; color: #ff3b30; font-size: 13px; margin: auto;">Failed to load messages from SharePoint.</div>`;
    }
  },

  // 2. Fires the text to Twilio/SharePoint
  sendCurrentMessage: async function () {
    const input = document.getElementById("sms-input-box");
    const thread = document.getElementById("sms-message-thread");

    // 🛡️ Sanitize the text before it ever hits the database!
    const text = this.sanitizeForGSM7(input.value.trim());

    if (!text || !this.currentLead) return;

    const cleanCBR = this.currentLead.cbr.replace(/\D/g, "");

    // Optimistic UI (Clear input and show bubble instantly)
    input.value = "";
    this.updateCharCount(input);

    if (thread.innerHTML.includes("No previous messages"))
      thread.innerHTML = "";

    // Build a temporary local bubble
    const tempId = "temp-" + Date.now();
    const tempBubble = this.renderBubble({
      id: tempId,
      direction: "Outbound",
      message: text,
      status: "Sending...",
      agent: State.currentUser ? State.currentUser.name : "You",
      timestamp: new Date().toISOString(),
    });

    thread.insertAdjacentHTML("beforeend", tempBubble);
    thread.scrollTop = thread.scrollHeight;

    try {
      // 🚀 Send to SharePoint -> Power Automate -> Twilio
      const sentMsg = await Graph.sendTextMessage(cleanCBR, text);

      // Replace temp bubble with confirmed database bubble
      const tempEl = document.getElementById(tempId);
      if (tempEl) tempEl.outerHTML = this.renderBubble(sentMsg);
      thread.scrollTop = thread.scrollHeight;
    } catch (e) {
      const tempEl = document.getElementById(tempId);
      if (tempEl) {
        const meta = tempEl.querySelector(".sms-meta");
        if (meta) {
          meta.textContent = "Failed to send - Check Connection";
          meta.style.color = "#ff3b30";
        }
      }
    }
  },

  // 3. HTML Generator for the Bubbles
  renderBubble: function (msg) {
    const isOut = msg.direction === "Outbound";
    const align = isOut ? "flex-end" : "flex-start";
    const bg = isOut ? "#2563B0" : "#1e1e24";
    const color = isOut ? "#fff" : "#f8fafc";
    const radius = isOut ? "18px 18px 4px 18px" : "18px 18px 18px 4px";

    let timeStr = "";
    if (msg.timestamp) {
      const d = new Date(msg.timestamp);
      timeStr = isNaN(d)
        ? ""
        : d.toLocaleDateString([], { month: "short", day: "numeric" }) +
          " " +
          d.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
    }

    const meta = isOut
      ? `${msg.status || "Sent"} · ${msg.agent ? msg.agent.split("@")[0] : "Agent"} · ${timeStr}`
      : `${timeStr}`;

    return `
      <div id="${msg.id || Date.now()}" style="display: flex; flex-direction: column; align-items: ${align}; max-width: 85%; align-self: ${align}; animation: popIn 0.2s ease-out forwards;">
        <div style="background: ${bg}; color: ${color}; padding: 10px 14px; border-radius: ${radius}; font-size: 13.5px; line-height: 1.4; word-wrap: break-word;">
          ${escHtml(msg.message)}
        </div>
        <div class="sms-meta" style="font-size: 10px; color: #64748b; margin-top: 4px; padding: 0 4px;">
          ${meta}
        </div>
      </div>
    `;
  },

  // 4. Handles the Quick Reply buttons
  insertQuickReply: function (text) {
    const input = document.getElementById("sms-input-box");
    if (input && !input.disabled) {
      input.value = text;
      this.updateCharCount(input);
      input.focus();
    }
  },

  // 5. Handles the Character Counter
  updateCharCount: function (el) {
    const counter = document.getElementById("sms-char-counter");
    if (!counter) return;
    const len = el.value.length;
    const segments = Math.ceil(len / 160) || 1;
    counter.textContent = `${len} / 160 chars (${segments} SMS)`;
    counter.style.color = len > 160 ? "#f59e0b" : "#64748b";
  },

  // 🛡️ 6. THE GSM-7 SANITIZER: Prevents Unicode pricing spikes
  sanitizeForGSM7: function (text) {
    if (!text) return "";
    return text
      .replace(/[\u2018\u2019\u201A\u201B\u00B4\u0060]/g, "'") // Smart single quotes & backticks -> '
      .replace(/[\u201C\u201D\u201E\u201F]/g, '"') // Smart double quotes -> "
      .replace(/[\u2013]/g, "-") // En dash -> -
      .replace(/[\u2014]/g, "--") // Em dash -> --
      .replace(/[\u2026]/g, "...") // Ellipsis -> ...
      .replace(/[\u00A0]/g, " "); // Non-breaking space -> normal space
  },
};
// 🧠 SMS Triage Classifier
const SMSBrain = {
  classifyText: function (text) {
    const cleanText = (text || "").toLowerCase().trim();
    if (!cleanText) return "Unclassified";

    // 1. CARRIER OPT-OUTS
    if (/\b(stop|unsubscribe|cancel|end|quit|remove)\b/.test(cleanText)) {
      return "Do Not Contact";
    }

    // 2. THE "NO" BUCKET (With False-Positive Protection)
    if (
      /\b(no|nah|not interested|pass|never|wrong number|dont call|do not call)\b/.test(
        cleanText,
      )
    ) {
      if (!/\b(no problem|not bad|no worries|know)\b/.test(cleanText)) {
        return "NO";
      }
    }

    // 3. THE "YES" BUCKET
    if (
      /\b(yes|yeah|yep|sure|ok|okay|interested|bundle|savings|quote|call me|how much|price|cost|speed)\b/.test(
        cleanText,
      )
    ) {
      return "YES";
    }

    // 4. THE "BUSY" BUCKET
    if (
      /\b(later|tomorrow|next week|busy|work|driving|after)\b/.test(cleanText)
    ) {
      return "Needs Follow-up";
    }

    return "Unclassified";
  },
};

// 🥷 The Background Auto-Sorter
async function processSilentTriage(leadsToCheck) {
  // 1. Find leads that have an unread message
  const unreadLeads = leadsToCheck.filter((l) => l.SMSUnread === true);

  for (const lead of unreadLeads) {
    const bucket = SMSBrain.classifyText(lead.LastInboundSMS);
    let updatePayload = null;

    // 2. Determine if it's a hard rejection
    if (bucket === "NO") {
      updatePayload = {
        Status: "Do Not Call",
        SMSUnread: false,
      };
    } else if (bucket === "Do Not Contact") {
      updatePayload = {
        Status: "Do Not Call",
        SMSOptOut: true,
        SMSUnread: false,
      };
    }

    // 3. If it IS a rejection, silently patch SharePoint
    if (updatePayload) {
      try {
        console.log(
          `[Auto-Sorter] Silently archiving ${lead.cbr} as ${bucket}`,
        );

        // Push the update to Microsoft Graph
        const updatedLead = await Graph.updateLead(lead.id, updatePayload);

        // Immediately update local State so the Inbox badge doesn't light up
        const localIndex = State.leads.findIndex((l) => l.id === lead.id);
        if (localIndex > -1) {
          State.leads[localIndex] = updatedLead;
        }

        // If the rep happens to be staring at the Inbox view, refresh it
        if (State.currentView === "inbox") {
          renderInbox();
        }
      } catch (error) {
        console.error(
          `[Auto-Sorter] Failed to silently sort ${lead.cbr}:`,
          error,
        );
      }
    }
    // If it's YES, Needs Follow-up, or Unclassified, we do nothing.
    // It remains SMSUnread === true and drops straight into the rep's Triage Inbox.
  }
}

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

function isContractorUser() {
  const email = State.currentUser.email.toLowerCase();
  return Config.contractorDomains.some((d) => email.includes(d));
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
  //separated login page html and js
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

    // If they aren't suspended, load the rest of the app!
    showAppShell();
    Points.initHUDAutoHider();
    // ==========================================
    // 🛑 THE SUSPENSION GATEKEEPER
    // ==========================================
    const userEmail = State.currentUser ? State.currentUser.email : null;

    if (userEmail) {
      // 🚀 Now returns the expiration date instead of true/false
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

          // 🚀 Start the clock!
          startSuspensionCountdown(suspensionExpiration);
        }

        return;
      }
    }
    await loadAllData();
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

  try {
    // 1. Resolve IDs once
    await Graph.resolveSiteIds();

    // 🚀 THE FIX Part 1: We pull the Activity Log OUT of the concurrent race.
    // Leads are heavy, but Contractors and Points are tiny, so they can safely race together!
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

    State.contractors = contractors;
    State.leads = Graph.applyBusinessRules(rawLeads, contractors);

    // 🚀 THE FIX Part 2: The Smart Activity & SMS Fetch
    let todayLogs = [];

    if (isAdmin()) {
      UI.showToast("Syncing historical admin logs & SMS...", "info");

      // Admins use the hyper-fast Delta Sync to get both databases fully
      const [logData, smsData] = await Promise.all([
        Graph.getActivityLog(State.lastSyncDate, State.activityLog),
        Graph.syncSMSHistory(State.lastSmsSyncDate, State.smsHistory),
      ]);

      State.activityLog = logData.updatedLogs;
      State.lastSyncDate = logData.newSyncDate;

      State.smsHistory = smsData.updatedMessages;
      State.lastSmsSyncDate = smsData.newSyncDate;

      // Extract today's logs purely from RAM so we don't have to fetch them again!
      const todayStr = new Date().toDateString();
      todayLogs = State.activityLog.filter(
        (log) =>
          log.timestamp && new Date(log.timestamp).toDateString() === todayStr,
      );

      UI.showToast("✅ Admin logs & SMS synced!", "success");
    } else {
      UI.showToast("Syncing today's activity & SMS...", "info");

      // Standard agents just get the fast daily log, but we sync both simultaneously
      const [logData, smsData] = await Promise.all([
        Graph.getActivityLog(State.lastSyncDate, State.activityLog),
        Graph.syncSMSHistory(State.lastSmsSyncDate, State.smsHistory),
      ]);

      State.activityLog = logData.updatedLogs;
      State.lastSyncDate = logData.newSyncDate;

      State.smsHistory = smsData.updatedMessages;
      State.lastSmsSyncDate = smsData.newSyncDate;

      UI.showToast("✅ Activity & SMS synced!", "success");
    }

    // 3. Instant, synchronous math!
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
}

// ============================================================
//  NAVIGATION
// ============================================================
function navigate(view) {
  if (window._clockTimer) clearInterval(window._clockTimer);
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

    case "triage":
      renderTriage();
      break;

    case "automation":
      renderAutomation();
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

  const todayStr = new Date().toLocaleDateString();
  const agentUniqueLeads = {};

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

  // 🚀 THE CONTRACTOR UI LOCKDOWN
  if (isContractorUser()) {
    clone.getElementById("dash-subtitle").textContent =
      `// CONTRACTOR VIEW · v${Config.rules.appVersion}`;

    // Hide all KPI cards instantly
    clone
      .querySelectorAll(".kpi-card")
      .forEach((el) => (el.style.display = "none"));

    // Hide the Leaderboards, Pipeline, and Recycle cards
    clone
      .querySelectorAll(
        "#dash-top5, #dash-top5-contacts, #dash-pipeline-status, #dash-recycle-section",
      )
      .forEach((el) => {
        (el.closest(".card") || el).style.display = "none";
      });

    // 🚀 THE VISUAL HIDE: Remove "My Leads" and "Callbacks" from the sidebar menu
    const myLeadsBtn = document.querySelector('a[data-view="myleads"]');
    if (myLeadsBtn) myLeadsBtn.style.display = "none";

    const callbacksBtn = document.querySelector('a[data-view="callbacks"]');
    if (callbacksBtn) callbacksBtn.style.display = "none";

    // Inject Welcome Banner
    const welcomeWrap = document.createElement("div");
    const firstName = State.currentUser.name
      ? State.currentUser.name.split(" ")[0]
      : "there";

    // 🚀 UPDATED: Removed "My Leads" from the welcome text, replaced with Triage Inbox
    welcomeWrap.innerHTML = `
      <div class="card" style="text-align:center; padding: 60px 20px; margin-top: 20px;">
        <div style="font-size:3rem; margin-bottom:16px;">👋</div>
        <h2 class="view-title">Welcome back, ${escHtml(firstName)}</h2>
        <p style="color: var(--text-3); font-size: 15px;">Please use the sidebar menu to access the <b>Triage Inbox</b> and your <b>Automation</b> tools.</p>
      </div>
    `;
    clone
      .querySelector(".view-header")
      .insertAdjacentElement("afterend", welcomeWrap);
  } else {
    // 3. Populate Header & KPIs FOR REGULAR EMPLOYEES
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
      clone.getElementById("dash-pipeline-status").innerHTML =
        Config.leadStatuses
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
                  <button class="btn-primary" style="padding:6px 14px;font-size:12px" onclick="recycleLeadAction('${l.id}','${escHtml(l.assignedTo || "").replace(/'/g, "\\'")}','${escHtml(l.name).replace(/'/g, "\\'")}')">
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
      `Recycle ALL ${recycleLeads.length} ${leadWord} in the queue?\n\nThis will:\n• Reset all their statuses to New\n• Unassign them from their current agents\n• Record previous assignment history\n\nThis cannot be undone.`,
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
    renderDashboard();
  } catch (err) {
    console.error("Bulk Recycle Error:", err);
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

function startSalesFeedPolling() {
  if (State.salesFeedTimer) clearInterval(State.salesFeedTimer);

  let knownSaleIds = new Set(
    (State.todaySales || []).map(function (l) {
      return l.id;
    }),
  );

  async function pollSalesData() {
    // 🛑 1. THE SHIELD: Do not poll Graph API if tab is hidden OR if we are busy uploading/syncing!
    if (document.visibilityState === "hidden" || State.loading) {
      return;
    }

    try {
      const leadsSyncDate = localStorage.getItem("RaimakVZLeadsLastSyncDate");
      const userEmail = State.currentUser ? State.currentUser.email : null;

      // 🛡️ 2. SAFE-FAIL PROMISES: If background polling gets throttled (429), catch it silently
      // so it doesn't throw Uncaught Promise errors or break the sales feed!
      const [updatedLeads, logData, smsData, suspensionExpiration] =
        await Promise.all([
          Graph.getLeads(leadsSyncDate, State.leads).catch((err) => {
            console.warn(
              "⏳ [Poll] getLeads throttled/skipped this interval:",
              err.message,
            );
            return State.leads; // Keep using existing RAM leads
          }),
          Graph.getActivityLog(State.lastSyncDate, State.activityLog).catch(
            (err) => {
              console.warn(
                "⏳ [Poll] getActivityLog throttled/skipped this interval:",
                err.message,
              );
              return {
                updatedLogs: State.activityLog,
                newSyncDate: State.lastSyncDate,
              };
            },
          ),
          Graph.syncSMSHistory(State.lastSmsSyncDate, State.smsHistory).catch(
            (err) => {
              console.warn(
                "⏳ [Poll] syncSMSHistory throttled/skipped this interval:",
                err.message,
              );
              return {
                updatedMessages: State.smsHistory,
                newSyncDate: State.lastSmsSyncDate,
              };
            },
          ),
          userEmail
            ? Graph.checkSuspensionStatus(userEmail).catch(() => null)
            : Promise.resolve(null),
        ]);

      if (suspensionExpiration) {
        console.warn("Agent suspended mid-session! Locking app.");
        if (State.salesFeedTimer) clearInterval(State.salesFeedTimer);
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

      // Update local RAM first
      State.leads = updatedLeads;
      State.activityLog = logData.updatedLogs;
      State.lastSyncDate = logData.newSyncDate;
      State.smsHistory = smsData.updatedMessages;
      State.lastSmsSyncDate = smsData.newSyncDate;

      // 🥷 3. THE BOUNCER: Let the AI silently scrub and archive hard NOs
      // before they can trigger the Triage Inbox UI or bother the reps
      await processSilentTriage(State.leads);
      refreshMyLeadsBadges();
      // 🚀 4a. Silently redraw the active SMS thread (Dialer view)
      if (typeof SMS !== "undefined" && SMS.currentLead) {
        SMS.loadConversation(SMS.currentLead);
      }

      // 🚀 4b. Silently redraw the Admin Lead Modal chat (If it happens to be open!)
      const modalOverlay = document.getElementById("modal-overlay");
      const modalSmsContainer = document.getElementById("modal-sms-history");

      if (
        modalOverlay &&
        modalOverlay.style.display === "flex" &&
        modalSmsContainer &&
        State.editingLeadId
      ) {
        const activeLead = State.leads.find(
          (l) => l.id === State.editingLeadId,
        );
        if (activeLead && activeLead.cbr) {
          Graph.getLeadMessages(activeLead.cbr).then((msgs) => {
            if (msgs.length > 0) {
              modalSmsContainer.innerHTML = msgs
                .map((m) => {
                  const isOut = m.direction === "Outbound";
                  const color = isOut ? "#38bdf8" : "#00e676";
                  const align = isOut ? "right" : "left";

                  let dateStr = "";
                  if (m.timestamp) {
                    const d = new Date(m.timestamp);
                    if (!isNaN(d)) {
                      dateStr =
                        d.toLocaleDateString([], {
                          month: "short",
                          day: "numeric",
                        }) +
                        " " +
                        d.toLocaleTimeString([], {
                          hour: "2-digit",
                          minute: "2-digit",
                        });
                    }
                  }

                  return `
                  <div style="margin-bottom:8px; text-align:${align};">
                    <span style="font-size:9px; color:#64748b; font-family:var(--font-mono); text-transform:uppercase;">${m.direction} · ${m.status || "Sent"} ${dateStr ? "· " + dateStr : ""}</span><br>
                    <div style="display:inline-block; background:rgba(255,255,255,0.05); border-left:3px solid ${color}; padding:6px 10px; border-radius:4px; font-size:12px; color:#e2e8f0; text-align:left; max-width:85%;">
                      ${escHtml(m.message)}
                    </div>
                  </div>
                `;
                })
                .join("");

              // Only scroll to bottom if the agent isn't manually scrolling up to read old history
              if (
                modalSmsContainer.scrollHeight - modalSmsContainer.scrollTop <=
                modalSmsContainer.clientHeight + 50
              ) {
                modalSmsContainer.scrollTop = modalSmsContainer.scrollHeight;
              }
            }
          });
        }
      }

      // 5. Update sales ticker and dashboard UI
      const newSales = Graph.getTodaySales(State.activityLog);
      State.todaySales = newSales;

      const newOnes = newSales.filter((l) => !knownSaleIds.has(l.id));
      if (newOnes.length > 0) {
        if (typeof Ticker !== "undefined" && Ticker.update) Ticker.update();
        if (typeof UI !== "undefined" && UI.showConfetti) UI.showConfetti();
        newOnes.forEach((l) => knownSaleIds.add(l.id));
      }

      // Re-render UI views if needed (Triage Inbox is handled directly inside processSilentTriage if active)
      if (State.currentView === "dashboard") {
        updateDashboardUI(newSales);
      }
    } catch (e) {
      console.warn("⏳ [Poll] Background sync cycle skipped:", e.message);
    }
  }

  function refreshMyLeadsBadges() {
    const feedWrap = document.getElementById("lead-feed-wrap");
    if (!feedWrap) return;

    const filterNow = new Date();
    const tzHourCache = {};
    let callbacks = 0,
      yes = 0,
      followup = 0,
      newLeads = 0;

    // Grab the exact agent name string using your existing logic
    const user = State.currentUser;
    const userName = ((user && user.name) || "").toLowerCase().trim();
    const userEmail = ((user && user.email) || "").toLowerCase().trim();
    const contractor = (State.contractors || []).find((c) => {
      return (
        (c.email || "").toLowerCase().trim() === userEmail ||
        (c.name || "").toLowerCase().trim() === userName
      );
    });
    const agentName = contractor
      ? contractor.name.toLowerCase().trim()
      : userName;

    (State.leads || []).forEach((l) => {
      // VIP Gate
      if (!l.verifiedYes && l.status !== "Yes") return;

      // Agent match
      const assigned = (l.assignedTo || "")
        .toLowerCase()
        .replace(/\s+/g, " ")
        .trim();
      const matchesAgent =
        assigned &&
        (assigned === agentName.replace(/\s+/g, " ") ||
          assigned === userName.replace(/\s+/g, " ") ||
          assigned === userEmail.replace(/\s+/g, " "));
      if (!matchesAgent) return;

      // Terminal & 3rd Contact
      if (
        Config.terminalStatuses.includes(l.status) ||
        l.status === "3rd Contact"
      )
        return;

      // Skipped & Cooldowns
      if (
        window._skippedSessionLeads &&
        window._skippedSessionLeads.includes(l.id)
      )
        return;
      if (window._sessionWorkedLeads && window._sessionWorkedLeads.has(l.id)) {
        const savedTime = window._sessionWorkedLeads.get(l.id);
        if ((Date.now() - savedTime) / 60000 < 5) return;
      }

      // Callbacks & Cool-off
      let waitingForDate = false;
      let isDueCallback = false;
      if (l.callbackAt) {
        const scheduledTime = new Date(l.callbackAt).getTime();
        const dueThreshold = filterNow.getTime() + 5 * 60000;
        if (scheduledTime > dueThreshold) waitingForDate = true;
        else isDueCallback = true;
      }

      if (waitingForDate) return;
      if (
        !isDueCallback &&
        typeof Graph !== "undefined" &&
        Graph.isInCoolOff(l)
      )
        return;

      // Timezone
      if (l.state) {
        let tz = "America/New_York";
        if (typeof stateTimezones !== "undefined" && stateTimezones[l.state])
          tz = stateTimezones[l.state];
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
            tzHourCache[tz] = 12;
          }
        }
        const localHour = tzHourCache[tz];
        if (localHour < 8 || localHour >= 20) return;
      }

      // 🚀 BUCKETING
      const isUnread = l.SMSUnread || l.smsUnread;
      const isFresh = l.status === "Yes" || l.status === "New";

      if (isDueCallback) callbacks++;
      else if (isUnread) yes++;
      else if (isFresh) newLeads++;
      else followup++;
    });

    const updateBadge = (id, count) => {
      const b = document.getElementById(id);
      if (b) {
        b.textContent = count;
        b.style.opacity = count > 0 ? "1" : "0.3";
      }
    };

    updateBadge("badge-ml-callbacks", callbacks);
    updateBadge("badge-ml-yes", yes);
    updateBadge("badge-ml-followup", followup);
    updateBadge("badge-ml-new", newLeads);

    // Auto-switch tabs if idle
    const isIdle =
      feedWrap.innerHTML.includes("Tab Clear!") ||
      feedWrap.innerHTML.includes("Queue Clear!");
    if (isIdle && typeof renderMyLeads === "function") {
      if (
        (window._currentMyLeadsTab === "callbacks" && callbacks > 0) ||
        (window._currentMyLeadsTab === "yes" && yes > 0) ||
        (window._currentMyLeadsTab === "followup" && followup > 0) ||
        (window._currentMyLeadsTab === "new" && newLeads > 0)
      ) {
        renderMyLeads(window._currentMyLeadsTab);
      }
    }
  }
  // UI update helper stays the same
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

  pollSalesData();
  State.salesFeedTimer = setInterval(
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
window._currentMyLeadsTab = window._currentMyLeadsTab || null;

function renderMyLeads(tab = window._currentMyLeadsTab) {
  if (isContractorUser()) {
    UI.showToast("Access Restricted: Routing to Triage Inbox", "error");
    return switchView("triage");
  }

  if (typeof _leadSaved === "undefined") window._leadSaved = false;

  if (!window._forceShowLead && tab === window._currentMyLeadsTab) {
    window._currentFeedIndex = 0;
  }

  const updateClock = () => {
    const clockEl = document.getElementById("myleads-clock");
    if (!clockEl) return;
    const activeLead = (window._myLeads || [])[_currentFeedIndex];
    const leadState =
      activeLead && activeLead.state
        ? activeLead.state.toUpperCase().trim()
        : null;

    let tz = Intl.DateTimeFormat().resolvedOptions().timeZone;
    if (leadState && stateTimezones[leadState]) tz = stateTimezones[leadState];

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

  const contractor = (State.contractors || []).find((c) => {
    return (
      (c.email || "").toLowerCase().trim() === userEmail ||
      (c.name || "").toLowerCase().trim() === userName
    );
  });
  const agentName = contractor
    ? contractor.name.toLowerCase().trim()
    : userName;

  let hiddenByTimezone = 0;
  const filterNow = new Date();
  const tzHourCache = {};

  const baseLeads = State.leads.filter((l) => {
    const currentStatus = l.status || "New";
    const validQueueStatuses = ["New", "Yes", "1st Contact", "2nd Contact"];

    if (!l.verifiedYes && !validQueueStatuses.includes(currentStatus))
      return false;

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
    if (Config.terminalStatuses && Config.terminalStatuses.includes(l.status))
      return false;
    if (
      window._skippedSessionLeads &&
      window._skippedSessionLeads.includes(l.id)
    )
      return false;

    if (window._sessionWorkedLeads && window._sessionWorkedLeads.has(l.id)) {
      const savedTime = window._sessionWorkedLeads.get(l.id);
      const minutesSinceSave = (Date.now() - savedTime) / 60000;
      if (minutesSinceSave < 5) return false;
      else window._sessionWorkedLeads.delete(l.id);
    }

    let waitingForDate = false;
    let isDueCallback = false;

    if (l.callbackAt) {
      const scheduledTime = new Date(l.callbackAt).getTime();
      const dueThreshold = filterNow.getTime() + 5 * 60000;
      if (scheduledTime > dueThreshold) waitingForDate = true;
      else isDueCallback = true;
    }

    const hasUnread = l.SMSUnread === true || l.smsUnread === true;

    if (waitingForDate && !hasUnread) return false;
    if (!isDueCallback && !hasUnread && Graph.isInCoolOff(l)) return false;

    if (l.state) {
      let tz = "America/New_York";
      if (stateTimezones[l.state]) tz = stateTimezones[l.state];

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
          tzHourCache[tz] = 12;
        }
      }
      const localHour = tzHourCache[tz];
      if (localHour < 8 || localHour >= 20) {
        if (!hasUnread) {
          hiddenByTimezone++;
          return false;
        }
      }
    }
    return true;
  });

  const buckets = { callbacks: [], yes: [], followup: [], new: [] };
  const fiveMinsFromNow = Date.now() + 5 * 60000;

  baseLeads.forEach((l) => {
    const isCallbackDue =
      l.callbackAt && new Date(l.callbackAt).getTime() <= fiveMinsFromNow;
    const isUnread = l.SMSUnread || l.smsUnread;
    const isFresh = l.status === "Yes" || l.status === "New";

    if (isCallbackDue) buckets.callbacks.push(l);
    else if (isUnread) buckets.yes.push(l);
    else if (isFresh) buckets.new.push(l);
    else buckets.followup.push(l);
  });

  buckets.callbacks.sort(
    (a, b) => new Date(a.callbackAt) - new Date(b.callbackAt),
  );
  buckets.followup.sort((a, b) => {
    const aTime = a.lastContacted ? new Date(a.lastContacted).getTime() : 0;
    const bTime = b.lastContacted ? new Date(b.lastContacted).getTime() : 0;
    return aTime - bTime;
  });
  buckets.yes.sort((a, b) => a.id.localeCompare(b.id));
  buckets.new.sort((a, b) => a.id.localeCompare(b.id));

  let myLeads = [];
  const adminView = isAdmin();

  if (window._forceShowLead && window._myLeads && window._myLeads.length > 0) {
    myLeads = window._myLeads;
  } else if (adminView) {
    if (
      !tab ||
      tab === "noreply" ||
      !["callbacks", "yes", "followup", "new"].includes(tab)
    ) {
      if (buckets.callbacks.length > 0) tab = "callbacks";
      else if (buckets.yes.length > 0) tab = "yes";
      else if (buckets.followup.length > 0) tab = "followup";
      else tab = "new";
    }
    window._currentMyLeadsTab = tab;
    myLeads = buckets[tab] || [];
  } else {
    if (!tab || tab === "noreply" || !["queue", "replies"].includes(tab)) {
      if (buckets.yes.length > 0) tab = "replies";
      else tab = "queue";
    }
    window._currentMyLeadsTab = tab;

    if (tab === "replies") {
      myLeads = buckets.yes;
    } else {
      myLeads = [...buckets.callbacks, ...buckets.followup, ...buckets.new];
    }
  }

  window._myLeads = myLeads;
  window._agentName = agentName;
  _leadSaved = false;
  window._forceShowLead = false;

  const mainContent = document.getElementById("main-content");
  mainContent.innerHTML = "";

  const template = document.getElementById("tmpl-my-leads");
  const clone = template.content.cloneNode(true);

  const contactsToday = getMyContactsToday();
  const textEl = clone.getElementById("myleads-contact-text");
  if (textEl) textEl.textContent = contactsToday;

  if (!adminView) {
    const tabCallbacks = clone.getElementById("tab-ml-callbacks");
    const tabFollowup = clone.getElementById("tab-ml-followup");
    const tabYes = clone.getElementById("tab-ml-yes");
    const tabNew = clone.getElementById("tab-ml-new");

    if (tabCallbacks) tabCallbacks.style.display = "none";
    if (tabFollowup) tabFollowup.style.display = "none";

    const queueCount =
      buckets.callbacks.length + buckets.followup.length + buckets.new.length;
    const repliesCount = buckets.yes.length;

    if (tabNew) {
      tabNew.setAttribute("onclick", "renderMyLeads('queue')");
      tabNew.innerHTML = `My Queue <span style="background: var(--surface-2); color: var(--text-1); padding: 2px 8px; border-radius: 12px; font-size: 11px; margin-left: 6px; border: 1px solid var(--border); opacity: ${queueCount > 0 ? "1" : "0.3"}">${queueCount}</span>`;
    }

    if (tabYes) {
      tabYes.setAttribute("onclick", "renderMyLeads('replies')");
      tabYes.innerHTML = `New Replies <span style="background: #00e676; color: #0a1a14; padding: 2px 8px; border-radius: 12px; font-size: 11px; margin-left: 6px; opacity: ${repliesCount > 0 ? "1" : "0.3"}">${repliesCount}</span>`;

      if (repliesCount > 0) {
        if (!document.getElementById("style-pulse-replies")) {
          const style = document.createElement("style");
          style.id = "style-pulse-replies";
          style.innerHTML = `
            @keyframes pulse-replies-text {
              0% { color: #00e676; text-shadow: 0 0 10px rgba(0,230,118,0.6); }
              50% { color: var(--text-2); text-shadow: none; }
              100% { color: #00e676; text-shadow: 0 0 10px rgba(0,230,118,0.6); }
            }
          `;
          document.head.appendChild(style);
        }
        tabYes.style.animation = "pulse-replies-text 1.5s infinite";
      }
    }

    const tabsUI = { queue: tabNew, replies: tabYes };
    Object.keys(tabsUI).forEach((key) => {
      if (tabsUI[key]) {
        if (key === tab) {
          tabsUI[key].style.color = "var(--text-1)";
          tabsUI[key].style.borderBottomColor = "#38bdf8";
        } else {
          tabsUI[key].style.color = "var(--text-2)";
          tabsUI[key].style.borderBottomColor = "transparent";
        }
      }
    });
  } else {
    const tabsUI = {
      callbacks: clone.getElementById("tab-ml-callbacks"),
      yes: clone.getElementById("tab-ml-yes"),
      followup: clone.getElementById("tab-ml-followup"),
      new: clone.getElementById("tab-ml-new"),
    };

    Object.keys(tabsUI).forEach((key) => {
      if (tabsUI[key]) {
        if (key === tab) {
          tabsUI[key].style.color = "var(--text-1)";
          tabsUI[key].style.borderBottomColor = "#38bdf8";
        } else {
          tabsUI[key].style.color = "var(--text-2)";
          tabsUI[key].style.borderBottomColor = "transparent";
        }
      }
    });

    const updateBadge = (id, count) => {
      const b = clone.getElementById(id);
      if (b) {
        b.textContent = count;
        b.style.opacity = count > 0 ? "1" : "0.3";
      }
    };

    updateBadge("badge-ml-callbacks", buckets.callbacks.length);
    updateBadge("badge-ml-yes", buckets.yes.length);
    updateBadge("badge-ml-followup", buckets.followup.length);
    updateBadge("badge-ml-new", buckets.new.length);
  }

  const subtitleEl = clone.getElementById("myleads-subtitle");
  const feedWrap = clone.getElementById("lead-feed-wrap");

  if (myLeads.length === 0 || _currentFeedIndex >= myLeads.length) {
    _currentFeedIndex = 0;
    if (window._clockTimer) clearInterval(window._clockTimer);

    if (subtitleEl)
      subtitleEl.textContent = adminView
        ? `// 0 remaining in this tab`
        : `// Queue clear`;

    if (feedWrap) {
      const sleepingBannerHTML =
        hiddenByTimezone > 0
          ? `<div style="background: var(--blue-light, #e0e7ff); color: var(--blue-dark, #3730a3); padding: 10px 16px; border-radius: 8px; display: inline-block; margin-bottom: 24px; font-size: 14px; font-weight: 600;">
            🌙 ${hiddenByTimezone} lead${hiddenByTimezone !== 1 ? "s" : ""} resting outside 8 AM - 8 PM dialing hours.
          </div><br>`
          : ``;

      feedWrap.innerHTML = `
        <div class="card" style="text-align:center; padding:60px 20px;">
          <div style="font-size:4rem; margin-bottom:20px;">☕</div>
          <h2 class="view-title">${adminView ? "Tab Clear!" : "Queue Clear!"}</h2>
          <p style="color:var(--text-3); margin-bottom:${hiddenByTimezone > 0 ? "16px" : "24px"};">No leads currently require action.</p>
          ${sleepingBannerHTML}
          <button class="btn-primary" onclick="this.innerHTML='Syncing...'; this.disabled=true; loadAllData();">Check for Updates</button>
        </div>`;
    }

    mainContent.appendChild(clone);
    SMS.loadConversation(null);
    return;
  }

  // ==========================================
  // 🚀 DYNAMIC QUICK REPLIES + NAME CAPITALIZATION
  // ==========================================
  const activeLead = myLeads[_currentFeedIndex];
  const qrContainer = clone.getElementById("sms-quick-reply-container");
  const smsInputBox = clone.getElementById("sms-input-box");
  const smsComposerWrapper = smsInputBox
    ? smsInputBox.closest("div[style*='padding: 16px 20px']")
    : null;

  if (smsComposerWrapper) smsComposerWrapper.style.display = "block";
  if (qrContainer) qrContainer.style.display = "flex";

  if (qrContainer && Config.smsTemplates) {
    Object.keys(Config.smsTemplates).forEach((key) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "btn-ghost-sm";
      btn.style.cssText =
        "background: #1e1e24; color: #f8fafc; padding: 4px 10px; border-radius: 14px; font-size: 11px; white-space: nowrap; border: 1px solid #2a2a32; transition: all 0.2s;";
      btn.textContent = "+ " + key.charAt(0).toUpperCase() + key.slice(1);

      btn.onclick = () => {
        let txt = Config.smsTemplates[key];

        // Office Number Prompt
        if (txt.includes("{OfficeNumber}")) {
          let savedOfficeNum = localStorage.getItem("RaimakAgentOfficeNumber");
          if (!savedOfficeNum) {
            savedOfficeNum = prompt(
              "Please enter your direct Office / Callback Number:\n(We will save this for your future texts)",
            );
            if (savedOfficeNum && savedOfficeNum.trim() !== "") {
              localStorage.setItem(
                "RaimakAgentOfficeNumber",
                savedOfficeNum.trim(),
              );
              const editBtn = document.getElementById("btn-edit-office-num");
              if (editBtn)
                editBtn.innerHTML = `⚙️ Office #: <span style="color:#00e676;">${savedOfficeNum.trim()}</span>`;
            } else {
              if (typeof UI !== "undefined" && UI.showToast)
                UI.showToast(
                  "Office number is required for this template.",
                  "error",
                );
              return;
            }
          }
          txt = txt.replace(/{OfficeNumber}/gi, savedOfficeNum);
        }

        // 🚀 NAME FORMATTER LOGIC (Forces Title Case: "JOHN" -> "John")
        if (activeLead) {
          const formatName = (str) => {
            if (!str) return "";
            const s = str.trim();
            return s.charAt(0).toUpperCase() + s.slice(1).toLowerCase();
          };

          const rawLeadName =
            activeLead.firstName ||
            (activeLead.name ? activeLead.name.split(" ")[0] : "");
          const cleanName = rawLeadName ? formatName(rawLeadName) : "there";

          const rawAgentName = window._agentName
            ? window._agentName.split(" ")[0]
            : "";
          const cleanAgent = rawAgentName
            ? formatName(rawAgentName)
            : "your Verizon specialist";

          const cleanBTN = activeLead.btn || activeLead.BTN || "your account";

          txt = txt
            .replace(/{FirstName}/gi, cleanName)
            .replace(/{AgentName}/gi, cleanAgent)
            .replace(/{BTN}/gi, cleanBTN);
        }

        SMS.insertQuickReply(txt);
      };
      qrContainer.appendChild(btn);
    });

    // Edit Office Number Button
    const editOfficeBtn = document.createElement("button");
    editOfficeBtn.id = "btn-edit-office-num";
    editOfficeBtn.type = "button";
    editOfficeBtn.className = "btn-ghost-sm";
    editOfficeBtn.style.cssText =
      "background: transparent; color: #94a3b8; padding: 4px 10px; border-radius: 14px; font-size: 11px; white-space: nowrap; border: 1px dashed #3f3f46; margin-left: auto; transition: all 0.2s; cursor: pointer;";

    const currentNum = localStorage.getItem("RaimakAgentOfficeNumber");
    editOfficeBtn.innerHTML = currentNum
      ? `⚙️ Office #: <span style="color:#00e676;">${currentNum}</span>`
      : `⚙️ Set Office #`;

    editOfficeBtn.onclick = () => {
      const existingNum = localStorage.getItem("RaimakAgentOfficeNumber") || "";
      const newNum = prompt(
        "Update your direct Office / Callback Number:",
        existingNum,
      );
      if (newNum !== null && newNum.trim() !== "") {
        localStorage.setItem("RaimakAgentOfficeNumber", newNum.trim());
        editOfficeBtn.innerHTML = `⚙️ Office #: <span style="color:#00e676;">${newNum.trim()}</span>`;
        if (typeof UI !== "undefined" && UI.showToast)
          UI.showToast("Office number updated successfully!", "success");
      }
    };
    qrContainer.appendChild(editOfficeBtn);
  }

  if (subtitleEl) {
    subtitleEl.textContent = `// ${myLeads.length} remaining · lead ${_currentFeedIndex + 1} of ${myLeads.length}`;
  }

  if (feedWrap) {
    feedWrap.innerHTML = "";
    feedWrap.appendChild(renderLeadFeedCard(myLeads));
  }

  mainContent.appendChild(clone);

  SMS.loadConversation(activeLead);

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

  // 4. Handle Active Lead State
  activeState.style.display = "block";

  // Badges & Name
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

  clone.getElementById("feed-lead-name").textContent = lead.name;

  // Cooloff Alert
  if (isCoolOff) {
    const alert = clone.getElementById("feed-cooloff-alert");
    alert.style.display = "block";
    alert.textContent = `⏱ This lead is in the ${Config.rules.coolOffDays}-day cool-off period — you can still update it if the customer reached out.`;
  }

  // ==========================================
  // 1. THE CALLBACK ALERT BADGE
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

      // Removed "Pending Order" install check
      callbackAlert.innerHTML = `📅 ACTION REQUIRED: Scheduled follow-up today at ${timeString}`;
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
  clone.getElementById("feed-btn").value =
    lead.btn || lead.BTN || lead.phone || "";
  clone.getElementById("feed-cbr").value = lead.cbr || lead.CBR || "";
  clone.getElementById("feed-mrc").value = lead.currentMRC || lead.mrc || "";

  // 🚀 NEW: VZ Custom Inputs
  clone.getElementById("feed-provider").value = lead.currentProvider || "";
  clone.getElementById("feed-lines").value = lead.numberOfLines || "";
  clone.getElementById("feed-quoted").value = lead.quotedAt || "";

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

  // Sold By Dropdown
  const soldBySelect = clone.getElementById("feed-sold-by");
  State.contractors.forEach((c) => {
    const option = document.createElement("option");
    option.value = c.name;
    option.textContent = c.name;
    soldBySelect.appendChild(option);
  });

  // THE DRAFT PEEK
  const draft = State.drafts[lead.id] || {};
  const activePhoneStatus =
    draft.phoneStatus !== undefined ? draft.phoneStatus : lead.phoneStatus;

  // 🚀 NEW: Phone Status Radios
  const phoneStatusContainer = clone.getElementById(
    "feed-phonestatus-container",
  );
  ["Paid Off", "Under Installments"].forEach((opt) => {
    const isChecked = activePhoneStatus === opt ? "checked" : "";
    phoneStatusContainer.innerHTML += `
      <label style="display:flex;align-items:center;gap:6px;cursor:pointer;font-size:13px;color:#1A2640;background:#F4F7FD;border:1px solid #D0DCF0;padding:8px 14px;border-radius:6px;">
        <input type="radio" name="feed-phonestatus" value="${opt}" ${isChecked} style="accent-color:#2563B0"> ${opt}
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

  // THE RESTORED LEGACY NOTES PARSER
  const pastNotesContainer = clone.getElementById("feed-past-notes-container");
  if (lead.notes && lead.notes.trim()) {
    pastNotesContainer.style.display = "block";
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
            <div style="margin-bottom:8px;padding-bottom:8px;border-bottom:1px solid #E8EFF8">
              <div style="display:flex;gap:8px;align-items:center;margin-bottom:3px">
                <span style="font-family:var(--font-mono);font-size:10px;color:#2563B0;font-weight:700;background:#E8F0FF;padding:1px 6px;border-radius:3px">${date}</span>
                ${agent ? `<span style="font-family:var(--font-mono);font-size:10px;color:#6B85B0">${escHtml(agent)}</span>` : ""}
              </div>
              <span style="font-size:13px;color:#1A2640">${escHtml(text)}</span>
            </div>`;
        }
        return `
          <div style="margin-bottom:8px;padding-bottom:8px;border-bottom:1px solid #E8EFF8">
            <div style="margin-bottom:3px">
              <span style="font-family:var(--font-mono);font-size:10px;color:#8EA5C8;background:#F4F7FD;padding:1px 6px;border-radius:3px">Legacy note — author unknown</span>
            </div>
            <span style="font-size:13px;color:#4A6080">${escHtml(line)}</span>
          </div>`;
      })
      .join("");
    pastNotesContainer.innerHTML = notesHtml;
  }

  // Save Button Action
  clone.getElementById("feed-save-btn").onclick = () => agentSaveAll(lead.id);

  // THE DRAFT MEMORY ENABLER
  const inputsToDraft = [
    { id: "feed-btn", key: "btn" },
    { id: "feed-cbr", key: "cbr" },
    { id: "feed-mrc", key: "mrc" },
    { id: "feed-notes", key: "notes" },
    { id: "feed-sold-by", key: "soldBy" },
    // 🚀 NEW: Draft bindings for the new inputs
    { id: "feed-provider", key: "currentProvider" },
    { id: "feed-lines", key: "numberOfLines" },
    { id: "feed-quoted", key: "quotedAt" },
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

  // 🚀 NEW: Radio button listener for Phone Status
  const allPhoneRadios = clone.querySelectorAll(
    'input[name="feed-phonestatus"]',
  );
  if (allPhoneRadios.length > 0) {
    allPhoneRadios.forEach((r) => {
      r.addEventListener("change", (e) =>
        updateLeadDraft(lead.id, "phoneStatus", e.target.value),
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

  // Standard callback mode for all Verizon statuses
  label.textContent = "Callback date and time";
  btn.disabled = false;
  btn.style.opacity = "1";
  btn.style.cursor = "pointer";
  dateInput.required = false;

  // Check memory! If they didn't manually open it before, slide it shut.
  if (wrap.dataset.manuallyOpened !== "true") {
    wrap.style.width = "0px";
    wrap.style.opacity = "0";
    wrap.style.overflow = "hidden";

    setTimeout(() => {
      if (wrap.style.width === "0px") dateInput.value = "";
    }, 300);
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

async function agentSaveAll(leadId) {
  const user = State.currentUser;
  window._sessionWorkedLeads = window._sessionWorkedLeads || new Map();
  window._sessionWorkedLeads.set(leadId, Date.now());
  const lead = State.leads.find((l) => l.id === leadId);
  if (!lead) return;

  const newStatus = _stagedStatus || lead.status;

  // 1. Grab UI Values
  const mrc = (document.getElementById("feed-mrc") || {}).value || "";
  const newNote = (document.getElementById("feed-notes") || {}).value || "";
  const cbr = (document.getElementById("feed-cbr") || {}).value || "";
  const btn = (document.getElementById("feed-btn") || {}).value || "";

  // 🚀 NEW: Grab Verizon fields instead of Products/AutoPay
  const currentProvider =
    (document.getElementById("feed-provider") || {}).value || "";
  const numberOfLines =
    (document.getElementById("feed-lines") || {}).value || "";
  const quotedAt = (document.getElementById("feed-quoted") || {}).value || "";

  const phoneStatusEl = document.querySelector(
    'input[name="feed-phonestatus"]:checked',
  );
  const phoneStatus = phoneStatusEl ? phoneStatusEl.value : "";

  const soldByEl = document.getElementById("feed-sold-by");
  const soldByName = soldByEl ? soldByEl.value : "";
  let rawCallbackDate =
    (document.getElementById("f-callback-date") || {}).value || "";

  // ==========================================
  // 🛑 THE BOUNCER: Prevent saving as "New"
  // ==========================================
  if (newStatus === "New") {
    return UI.showToast("Please update the lead status from 'New'.", "warning");
  }

  // Validation (Terminal Bypass)
  const isTerminal = Config.terminalStatuses.includes(newStatus);
  if (!isTerminal) {
    if (newStatus === Config.soldStatus && !soldByName)
      return UI.showToast("Select Sold By", "error");
  }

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
    const agentTag = user && user.name ? " - " + user.name : "";
    const stamped = `[${dateStamp}${agentTag}] ${newStatus} - ${newNote.trim()}`;
    notes = notes ? stamped + "\n" + notes : stamped;
  }

  // Activity Log Email Resolution
  const soldByContractor = soldByName
    ? State.contractors.find((c) => c.name === soldByName)
    : null;
  const soldByEmail = soldByContractor
    ? soldByContractor.email || soldByName
    : (user && user.email) || "";
  const activityEmail =
    newStatus === Config.soldStatus ? soldByEmail : (user && user.email) || "";

  // 2. Setup Payload for SharePoint
  const todayDate = new Date().toISOString().split("T")[0];
  const saveFields = {
    Status: newStatus,
    LastTouchedOn: todayDate,
    Notes: notes,
  };

  if (mrc) saveFields["MonthlyRecurringCharge_x0028_MRC"] = mrc;
  if (cbr) saveFields["CBR"] = cbr;
  if (btn) saveFields["BTN"] = btn;

  // 🚀 NEW: Payload append
  if (currentProvider) saveFields["CurrentProvider"] = currentProvider;
  if (numberOfLines) saveFields["NumberOfLines"] = numberOfLines;
  if (quotedAt) saveFields["QuotedAt"] = quotedAt;
  if (phoneStatus) saveFields["PhoneStatus"] = phoneStatus;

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
      Title: lead.name || "Unknown Lead",
      ActionType: "Status: " + newStatus,
      AgentEmail: activityEmail,
      Notes:
        notes +
        (newStatus === Config.soldStatus && soldByName
          ? ` [Sold by ${soldByName}]`
          : ""),
    };

    await Promise.all([
      Graph.updateLead(leadId, saveFields),
      Graph.logActivity(logEntry),
    ]);

    // LOCAL STATE: Fixed leadName mapping
    State.activityLog.push({
      id: "local-" + Date.now(),
      leadId: leadId,
      leadName: lead.name || "Unknown Lead",
      agent: activityEmail,
      agentEmail: activityEmail,
      action: "Status: " + newStatus,
      notes: notes,
      timestamp: new Date().toISOString(),
    });

    // 3. Update RAM (Optimistic UI)
    lead.status = newStatus;
    lead.notes = notes;
    if (mrc) lead.currentMRC = mrc;
    if (cbr) lead.cbr = cbr;
    if (btn) lead.btn = btn;

    // 🚀 NEW: Update RAM Drafts
    if (currentProvider) lead.currentProvider = currentProvider;
    if (numberOfLines) lead.numberOfLines = numberOfLines;
    if (quotedAt) lead.quotedAt = quotedAt;
    if (phoneStatus) lead.phoneStatus = phoneStatus;

    lead.callbackAt = rawCallbackDate || null;

    Points.awardPoints(newStatus, leadId);

    if (newStatus === "TDM") {
      UI.showToast("TDM — lead returned to admin queue.", "info");
    } else {
      UI.showToast("Saved!", "success");
    }

    // UI State
    _stagedStatus = null;
    _leadSaved = true;

    // Update Save Button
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

    // Show Next Row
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
function renderAssignLeads(savedFilters = null) {
  if (!isAdmin()) {
    navigate("myleads");
    return;
  }

  const { leads, contractors } = State;
  const isOptedOut = (l) => l.SMSOptOut === true || l.smsOptOut === true;

  let optedOutHiddenCount = 0;

  const unassigned = leads.filter(function (l) {
    const isValidLead = l && l.id && (l.name || l.phone || l.BTN || l.btn);
    if (!isValidLead) return false;
    if (l.assignedTo || Config.terminalStatuses.includes(l.status))
      return false;

    if (isOptedOut(l)) {
      optedOutHiddenCount++;
      return false;
    }
    return true;
  });

  const newPoolCount = unassigned.filter(
    (l) => (l.status || "New") === "New",
  ).length;
  const smsPoolCount = unassigned.filter(
    (l) => l.status === "SMS Contacted",
  ).length;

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

  const optOutNote =
    optedOutHiddenCount > 0 ? ` · ${optedOutHiddenCount} Opted Out hidden` : "";

  // ==========================================
  // 🎨 THE NEW LAYOUT RESTRUCTURE
  // ==========================================
  document.getElementById("main-content").innerHTML = `
    <div class="view-header" style="margin-bottom: 16px;">
      <div>
        <h1 class="view-title">Assign Leads</h1>
        <span class="view-subtitle">// ${newPoolCount} New · ${smsPoolCount} SMS Contacted (${unassigned.length} assignable${optOutNote})</span>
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
      
      <select id="bulk-lead-status-select" class="form-input" style="width: 210px;">
        <option value="new">New Leads Only</option>
        <option value="no_reply">No Reply (SMS Contacted)</option>
        <option value="all">All Unassigned (New + SMS)</option>
      </select>
      
      <select id="bulk-sort-select" class="form-input" style="width: 150px;">
        <option value="newest">Sort: Newest First</option>
        <option value="least_worked">Sort: Least Worked</option>
        <option value="most_worked">Sort: Most Worked</option>
      </select>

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

        <div style="display:flex; align-items:center; gap:12px; margin-left: auto;">
          <input type="number" id="bulk-agent-qty" class="form-input" min="1" max="${newPoolCount}" placeholder="Qty" style="width: 90px;">
          <span id="bulk-type-count" style="font-size: 13px; color: #6B85B0; white-space: nowrap;">of ${newPoolCount} available</span>
          <button class="btn-primary" onclick="bulkAssignToSelectedAgent()">Assign Leads</button>
        </div>
      </div>
    </div>

    <div class="card">
      <div class="card-header" style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px;">
        <div>
          <h2 class="card-title">Assign/Reassign Queue</h2>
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
          <thead><tr><th>Name</th><th>Type</th><th>BTN</th><th>Status</th><th style="text-align: right;">Assign To</th></tr></thead>
          <tbody id="assign-tbody"></tbody>
        </table>
      </div>
    </div>
  `;

  // 3. Internal Pointers
  let currentPage = 1;
  const itemsPerPage = 25;
  const typeSelect = document.getElementById("bulk-type-select");
  const stateSelect = document.getElementById("bulk-state-select");
  const batchSelect = document.getElementById("bulk-batch-select");
  const sortSelect = document.getElementById("bulk-sort-select");
  const statusSelect = document.getElementById("bulk-lead-status-select");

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
    const selectedStatusFilter = statusSelect ? statusSelect.value : "new";

    const filteredLeads = unassigned.filter(function (l) {
      let passesStatusFilter = true;
      if (selectedStatusFilter === "new") {
        passesStatusFilter = (l.status || "New") === "New";
      } else if (selectedStatusFilter === "no_reply") {
        passesStatusFilter = l.status === "SMS Contacted";
      }

      return (
        passesStatusFilter &&
        (selectedType === "all" ||
          (l.leadType &&
            l.leadType.toLowerCase() === selectedType.toLowerCase())) &&
        (selectedState === "all" ||
          (l.state && l.state.toUpperCase() === selectedState.toUpperCase())) &&
        (selectedBatch === "all" || l._batchId === selectedBatch)
      );
    });

    filteredLeads.sort((a, b) => {
      const countA = a.previousAgents
        ? a.previousAgents.split(",").filter((x) => x.trim()).length
        : 0;
      const countB = b.previousAgents
        ? b.previousAgents.split(",").filter((x) => x.trim()).length
        : 0;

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
          const prevArray = lead.previousAgents
            ? lead.previousAgents.split(",").filter((a) => a.trim() !== "")
            : [];
          const prevBadge =
            prevArray.length > 0
              ? `<span title="${escHtml(lead.previousAgents)}" style="font-size:10px; background:#f1f5f9; color:#64748b; padding:2px 6px; border-radius:4px; margin-left:8px; font-weight:600; cursor:help;">↺ ${prevArray.length} prev</span>`
              : "";

          return `
        <tr>
          <td>
            <div style="display:flex; flex-direction:column;">
              <div style="display:flex; align-items:center;">
                <span class="lead-name">${escHtml(lead.name)}</span>${prevBadge}
              </div>
            </div>
          </td>
          <td>${lead.leadType ? `<span class="lead-type-badge lead-type-${(lead.leadType || "").toLowerCase()}">${escHtml(lead.leadType)}</span>` : "—"}</td>
          <td class="td-mono">${escHtml(lead.BTN || lead.btn || lead.phone || "—")}</td>
          <td><span class="status-badge status-${lead.status
            .toLowerCase()
            .replace(/\s+/g, "-")
            .replace(/[^a-z0-9-]/g, "")}">${lead.status}</span></td>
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
  const triggers = [statusSelect, typeSelect, stateSelect, sortSelect];
  triggers.forEach(
    (el) =>
      el &&
      el.addEventListener("change", () => {
        currentPage = 1;
        updateTableAndMath();
      }),
  );

  // 🚀 AGENT READINESS LISTENER
  const agentSelect = document.getElementById("bulk-agent-select");
  const readinessBadge = document.getElementById("agent-readiness-badge");

  if (agentSelect && readinessBadge) {
    agentSelect.addEventListener("change", (e) => {
      const selectedAgent = e.target.value;

      if (!selectedAgent) {
        readinessBadge.style.display = "none";
        return;
      }

      const activeLeadsCount = State.leads.filter((lead) => {
        if (lead.assignedTo !== selectedAgent) return false;
        if (isOptedOut(lead)) return false;
        if (Config.terminalStatuses.includes(lead.status || "New"))
          return false;
        if (Graph.isInCoolOff(lead)) return false;

        if (lead.callbackAt) {
          const cbTime = new Date(lead.callbackAt).getTime();
          const nowTime = new Date().getTime();
          if (cbTime > nowTime) {
            return false;
          }
        }
        return true;
      }).length;

      readinessBadge.style.display = "inline-flex";

      if (activeLeadsCount === 0) {
        readinessBadge.textContent = "🟢 Ready for Leads";
        readinessBadge.style.backgroundColor = "rgba(16, 185, 129, 0.15)";
        readinessBadge.style.color = "#059669";
      } else {
        readinessBadge.textContent = `🔴 Not Ready (${activeLeadsCount} Active)`;
        readinessBadge.style.backgroundColor = "rgba(244, 63, 94, 0.15)";
        readinessBadge.style.color = "#E11D48";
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
      if (statusSelect) statusSelect.value = "new";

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
  if (savedFilters) {
    if (
      batchSelect &&
      [...batchSelect.options].some((o) => o.value === savedFilters.batch)
    ) {
      batchSelect.value = savedFilters.batch;
    }
    updateDynamicDropdowns();
    if (
      typeSelect &&
      [...typeSelect.options].some((o) => o.value === savedFilters.type)
    ) {
      typeSelect.value = savedFilters.type;
    }
    if (
      stateSelect &&
      [...stateSelect.options].some((o) => o.value === savedFilters.state)
    ) {
      stateSelect.value = savedFilters.state;
    }
    if (statusSelect && savedFilters.status) {
      statusSelect.value = savedFilters.status;
    }
    if (sortSelect && savedFilters.sort) {
      sortSelect.value = savedFilters.sort;
    }
  } else {
    updateDynamicDropdowns();
  }
  updateTableAndMath();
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

  const statusSelect = document.getElementById("bulk-lead-status-select");
  const selectedStatusFilter = statusSelect ? statusSelect.value : "new";

  if (!agentName) {
    UI.showToast("Please select an agent first.", "warning");
    return;
  }
  if (!qty || qty <= 0) {
    UI.showToast("Please enter a valid number of leads.", "warning");
    return;
  }

  const isOptedOut = (l) => l.SMSOptOut === true || l.smsOptOut === true;

  const unassigned = State.leads.filter(function (l) {
    const isValidLead = l && l.id && (l.name || l.phone || l.BTN || l.btn);
    const isAvailable =
      !l.assignedTo &&
      !isOptedOut(l) &&
      !Config.terminalStatuses.includes(l.status);
    return isValidLead && isAvailable;
  });

  const targetAgentLower = agentName.toLowerCase().trim();

  const validLeads = unassigned.filter(function (l) {
    let statusMatch = true;
    if (selectedStatusFilter === "new") {
      statusMatch = (l.status || "New") === "New";
    } else if (selectedStatusFilter === "no_reply") {
      statusMatch = l.status === "SMS Contacted";
    }

    const typeMatch =
      selectedType === "all" ||
      (l.leadType && l.leadType.toLowerCase() === selectedType.toLowerCase());
    const stateMatch =
      selectedState === "all" ||
      (l.state && l.state.toUpperCase() === selectedState.toUpperCase());
    const batchMatch = selectedBatch === "all" || l._batchId === selectedBatch;

    const prevList = (l.previousAgents || "")
      .split(",")
      .map((a) => a.toLowerCase().trim())
      .filter(Boolean);
    const agentMatch = !prevList.includes(targetAgentLower);

    return statusMatch && typeMatch && stateMatch && batchMatch && agentMatch;
  });

  validLeads.sort((a, b) => {
    const countA = a.previousAgents
      ? a.previousAgents.split(",").filter((x) => x.trim()).length
      : 0;
    const countB = b.previousAgents
      ? b.previousAgents.split(",").filter((x) => x.trim()).length
      : 0;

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

  const statusLabel = selectedStatusFilter === "no_reply" ? "No Reply " : "";
  const stateLabel = selectedState === "all" ? "" : `${selectedState} `;
  const typeLabel = selectedType === "all" ? "leads" : `${selectedType} leads`;
  const combinedLabel = `${statusLabel}${stateLabel}${typeLabel}`.trim();

  if (validLeads.length === 0) {
    UI.showToast(
      `${agentName} has no available ${combinedLabel} left to work with these filters!`,
      "warning",
    );
    return;
  }

  if (qty > validLeads.length) {
    UI.showToast(
      `Only ${validLeads.length} ${combinedLabel} available for ${agentName}.`,
      "warning",
    );
    return;
  }

  const leadsToAssign = validLeads.slice(0, qty);

  // Build SharePoint PATCH payloads up front
  const updates = leadsToAssign.map((lead) => {
    const wasSMSContacted = lead.status === "SMS Contacted";
    const fields = { Agent_x0020_Assigned: agentName };

    // 🚀 Convert ghosted blasts into fresh Agent Leads on assignment
    if (wasSMSContacted) {
      fields.Status = "New";
      fields.Lead_x0020_Type = "Agent Lead";
    }

    return {
      id: lead.id,
      fields,
      _lead: lead,
      _wasSMSContacted: wasSMSContacted,
    };
  });

  setLoading(true);
  try {
    let result;

    if (typeof Graph.batchUpdateLeads === "function") {
      // Native Graph $batch (20 items per HTTP request + automatic retry)
      result = await Graph.batchUpdateLeads(updates, {
        batchSize: 20,
        maxRetries: 3,
      });
    } else if (typeof window.runGraphBatch === "function") {
      // Throttled individual fallback
      result = await window.runGraphBatch(
        updates,
        async (u) => await Graph.updateLead(u.id, u.fields),
        { chunkSize: 4, delayMs: 350, maxRetries: 3 },
      );
    } else {
      // Self-contained throttled fallback
      const succeeded = [];
      const failed = [];
      for (let i = 0; i < updates.length; i += 4) {
        const chunk = updates.slice(i, i + 4);
        const settled = await Promise.allSettled(
          chunk.map((u) => Graph.updateLead(u.id, u.fields)),
        );
        settled.forEach((r, idx) => {
          if (r.status === "fulfilled") succeeded.push(chunk[idx]);
          else failed.push({ item: chunk[idx], error: r.reason });
        });
        if (i + 4 < updates.length) {
          await new Promise((r) => setTimeout(r, 350));
        }
      }
      result = { succeeded, failed };
    }

    const { succeeded, failed } = result;

    // Only mutate local state & LocalDB for leads SharePoint confirmed
    for (const u of succeeded) {
      u._lead.assignedTo = agentName;
      if (u._wasSMSContacted) {
        u._lead.status = "New";
        u._lead.leadType = "Agent Lead";
      }
      if (typeof LocalDB !== "undefined") {
        if (LocalDB.updateItem) await LocalDB.updateItem("leads", u._lead);
        else if (LocalDB.saveItems) await LocalDB.saveItems("leads", [u._lead]);
      }
    }

    if (failed.length === 0) {
      UI.showToast(
        `Successfully assigned ${succeeded.length} ${combinedLabel} to ${agentName}!`,
        "success",
      );
    } else {
      console.error("Partial Bulk Assign Failures:", failed);
      UI.showToast(
        `Assigned ${succeeded.length} ${combinedLabel} to ${agentName}, but ${failed.length} failed after retries.`,
        "warning",
      );
    }

    // Keep current filters locked on re-render
    renderAssignLeads({
      batch: selectedBatch,
      type: selectedType,
      state: selectedState,
      status: selectedStatusFilter,
      sort: selectedSort,
    });
  } catch (err) {
    console.error("Bulk Assign Error:", err);
    UI.showToast("Failed to assign leads: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

async function bulkAssignByQuantity() {
  const { leads, contractors } = State;
  const unassigned = leads.filter(function (l) {
    return !l.assignedTo && !Config.terminalStatuses.includes(l.status);
  });

  const plan = [];
  contractors.forEach(function (c) {
    const qty =
      parseInt((document.getElementById("qty-" + c.name) || {}).value || "0") ||
      0;
    if (qty > 0) plan.push({ agent: c.name, qty: qty });
  });

  if (!plan.length) {
    UI.showToast("Please enter a quantity for at least one agent.", "error");
    return;
  }

  const totalRequested = plan.reduce(function (s, p) {
    return s + p.qty;
  }, 0);
  if (totalRequested > unassigned.length) {
    UI.showToast(
      "Total (" +
        totalRequested +
        ") exceeds unassigned leads (" +
        unassigned.length +
        "). Reduce quantities.",
      "error",
    );
    return;
  }

  const summary = plan
    .map(function (p) {
      return p.qty + " → " + p.agent;
    })
    .join("\n");
  if (
    !confirm(
      "Assign leads by quantity?\n\n" +
        summary +
        "\n\nTotal: " +
        totalRequested +
        " leads",
    )
  )
    return;

  setLoading(true);
  try {
    let idx = 0;
    for (var p = 0; p < plan.length; p++) {
      for (var q = 0; q < plan[p].qty; q++) {
        if (idx >= unassigned.length) break;
        await Graph.assignAgent(unassigned[idx].id, plan[p].agent);
        idx++;
      }
    }
    UI.showToast(
      "Assigned " + totalRequested + " leads successfully!",
      "success",
    );
    await loadAllData();
    renderAssignLeads();
  } catch (err) {
    UI.showToast("Failed: " + err.message, "error");
  } finally {
    setLoading(false);
  }
}

// ============================================================
// CALLBACKS
// ============================================================
function renderCallBacks() {
  const mainContent = document.getElementById("main-content");
  mainContent.innerHTML = ""; // Clear existing screen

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
      <div class="animate-fade-up" style="padding: 60px 20px; text-align: center; color: #64748b;">
        <div style="font-size: 40px; margin-bottom: 16px;">📅</div>
        <h3 style="margin: 0 0 8px 0; color: #0a1a3f; font-size: 18px;">Pipeline Clear</h3>
        <p style="margin: 0; font-size: 14px;">You have no upcoming callbacks or installations scheduled.</p>
      </div>
    `;
  } else {
    // 6. Build the Table with Mobile-Responsive CSS injected
    let html = `
      <style>
        .cb-table-wrap { overflow-x: auto; -webkit-overflow-scrolling: touch; width: 100%; }
        .cb-table th, .cb-table td { padding: 14px 16px; }
        .cb-date-full { display: inline-block; }
        .cb-date-short { display: none; }
        .cb-actions { display: flex; gap: 12px; justify-content: flex-end; }
        
        /* Mobile Breakpoint Modifications */
        @media (max-width: 768px) {
          .cb-table th, .cb-table td { padding: 12px 10px; }
          .cb-table th { font-size: 10px !important; padding: 10px 8px; }
          .cb-date-full { display: none; }
          .cb-date-short { display: inline-block; }
          
          /* Stack the buttons and make them full width of the column */
          .cb-actions { flex-direction: column; align-items: stretch; gap: 6px; }
          .cb-actions button { width: 100%; justify-content: center; margin: 0 !important; }
        }
      </style>
      
      <div class="cb-table-wrap animate-fade-up">
        <table class="cb-table" style="width: 100%; border-collapse: collapse; text-align: left;">
          <thead>
            <tr style="background: #f8fafc; border-bottom: 1px solid #e2e8f0; font-size: 11px; color: #64748b; text-transform: uppercase; letter-spacing: 1px;">
              <th style="font-weight: 600;">Scheduled For</th>
              <th style="font-weight: 600;">Customer Info</th>
              <th style="font-weight: 600;">Status</th>
              <th style="font-weight: 600; text-align: right;">Action</th>
            </tr>
          </thead>
          <tbody>
    `;

    const today = new Date();
    today.setHours(0, 0, 0, 0);

    callbacks.forEach((l, index) => {
      // 1. Calculate the actual Action Date
      const actionDate = new Date(l.callbackAt);
      const isInstall = l.status === "Pending Order";

      if (isInstall) {
        actionDate.setDate(actionDate.getDate() + 1);
      }

      const actionMidnight = new Date(actionDate);
      actionMidnight.setHours(0, 0, 0, 0);

      let dateColor = "#1e293b";
      let dateWeight = "normal";
      let badge = "";

      // 2. Check the new action date against Today
      if (actionMidnight < today) {
        dateColor = "var(--red, #ef4444)";
        dateWeight = "bold";
        badge = `<span style="background: #fee2e2; color: #991b1b; padding: 2px 6px; border-radius: 4px; font-size: 10px; margin-left: 6px; font-weight: bold; white-space: nowrap;">OVERDUE</span>`;
      } else if (actionMidnight.getTime() === today.getTime()) {
        dateColor = "var(--blue, #2563B0)";
        dateWeight = "bold";
        badge = `<span style="background: #e0f2fe; color: #0369a1; padding: 2px 6px; border-radius: 4px; font-size: 10px; margin-left: 6px; font-weight: bold; white-space: nowrap;">TODAY</span>`;
      }

      // 3. Format strings for UI (Generating both Full and Short versions)
      const dateStrFull = actionDate.toLocaleDateString([], {
        weekday: "short",
        month: "short",
        day: "numeric",
      });
      const dateStrShort = actionDate.toLocaleDateString([], {
        month: "numeric",
        day: "numeric",
      }); // e.g., 7/15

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
        <tr class="animate-row-fade" style="border-bottom: 1px solid #f1f5f9; transition: background 0.2s; animation-delay: ${index * 0.05 + 0.1}s;" onmouseover="this.style.background='#f8fafc'" onmouseout="this.style.background='white'">
          
          <td style="font-size: 13px; color: ${dateColor}; font-weight: ${dateWeight};">
            <div style="display: flex; align-items: center; flex-wrap: wrap; font-size: 14px; gap: 4px;">
              <span class="cb-date-full">${dateStrFull} @ ${timeStr}</span>
              <span class="cb-date-short">${dateStrShort} @ ${timeStr}</span>
              ${badge}
            </div>
            <div class="cb-date-full" style="font-size: 11px; color: #64748b; margin-top: 4px; font-weight: normal; text-transform: uppercase;">${typeStrFull}</div>
            <div class="cb-date-short" style="font-size: 11px; color: #64748b; margin-top: 4px; font-weight: normal; text-transform: uppercase;">${typeStrShort}</div>
          </td>
          
          <td>
            <div style="font-size: 14px; font-weight: 600; color: #0a1a3f;">${escHtml(l.name || "Unknown")}</div>
            <div style="font-size: 12px; color: #64748b; margin-top: 2px; white-space: nowrap;">📞 ${escHtml(l.cbr || "No Phone Number")}</div>
          </td>
          
          <td>
            <span class="status-badge ${statusCls}">${l.status}</span>
          </td>
          
          <td style="padding: 16px; vertical-align: middle;">
            <div class="cb-actions">
              <button class="btn-secondary" style="min-width: 90px; justify-content: center; letter-spacing: 1px;" onclick="viewCallbackLead('${l.id}')">
                View
              </button>
              <button class="btn-primary" style="min-width: 90px; justify-content: center; letter-spacing: 1px;" onclick="workCallbackLead('${l.id}')">
                Work
              </button>
            </div>
          </td>
          
        </tr>
      `;
    });

    html += `</tbody></table></div>`;
    wrap.innerHTML = html;
  }

  // 7. Return the fully built DOM element for your router to mount!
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
// 📢 AUTOMATION & MASS MESSAGING CONTROLLER
// ============================================================
function renderAutomation() {
  if (!isAdmin() && !isContractorUser()) {
    UI.showToast(
      "Access Restricted: Automation is for Admins and Contractors only.",
      "error",
    );
    return switchView("myleads");
  }

  const mainContent = document.getElementById("main-content");
  mainContent.innerHTML = "";

  const template = document.getElementById("tmpl-automation");
  const clone = template.content.cloneNode(true);
  const isContractor = isContractorUser();

  // Hide the old status dropdown while keeping it in the DOM for Automation.filterAudience()
  const statusSelect = clone.getElementById("auto-filter-status");
  if (statusSelect) {
    statusSelect.innerHTML = `
      <option value="New">New</option>
      <option value="SMS Contacted">SMS Contacted</option>
      <option value="SMS Contacted 2">SMS Contacted 2</option>
    `;
    statusSelect.value = "New";
    statusSelect.style.display = "none";

    const statusLabel = clone.querySelector('label[for="auto-filter-status"]');
    if (statusLabel) statusLabel.style.display = "none";

    const parent = statusSelect.parentElement;
    if (
      parent &&
      parent.querySelectorAll("select, input, button").length === 1
    ) {
      parent.style.display = "none";
    }
  }

  // Locate the recipient table (and its scroll container if present)
  const tbody = clone.getElementById("auto-recipient-tbody");
  const table = tbody ? tbody.closest("table") : null;
  const tableContainer =
    (table && table.closest(".table-wrap")) || table || null;

  if (!isContractor) {
    // 1. Reset to Default Button
    const saveBtn = clone.querySelector(
      'button[onclick*="saveCurrentTemplate"]',
    );
    if (saveBtn && saveBtn.parentNode) {
      const resetBtn = document.createElement("button");
      resetBtn.className = "btn-ghost";
      resetBtn.style.cssText =
        "color: #f97316; margin-left: 8px; padding: 6px 12px; font-size: 13px;";
      resetBtn.innerHTML = `
        <svg width="14" height="14" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2" style="vertical-align: middle; margin-right: 4px; margin-top: -2px;">
          <path stroke-linecap="round" stroke-linejoin="round" d="M4 4v5h.582m15.356 2A8.001 8.001 0 004.582 9m0 0H9m11 11v-5h-.581m0 0a8.003 8.003 0 01-15.357-2m15.357 2H15" />
        </svg>
        Reset to Default
      `;
      resetBtn.onclick = () => Automation.resetCurrentTemplate();
      saveBtn.parentNode.insertBefore(resetBtn, saveBtn.nextSibling);
    }

    // 2. Inject 3-Step Bar above the table
    if (tableContainer && tableContainer.parentNode) {
      const stepBar = document.createElement("div");
      stepBar.id = "auto-wave-stepper";
      stepBar.style.cssText =
        "display:flex; align-items:center; gap:8px; flex-wrap:wrap; margin-bottom:10px; padding:8px 10px; border-radius:8px; background:rgba(148, 163, 184, 0.08); border:1px solid rgba(148, 163, 184, 0.2);";

      stepBar.innerHTML = `
        <button type="button" class="auto-wave-btn" data-wave="New" style="padding:6px 12px; border-radius:6px; font-size:12px; font-weight:700; cursor:pointer; transition:all 0.15s ease;">
          1. New <span class="wave-count" data-count-for="New" style="opacity:0.85; margin-left:4px;">(0)</span>
        </button>
        <span style="color:#64748b; font-size:12px;">&rarr;</span>
        <button type="button" class="auto-wave-btn" data-wave="SMS Contacted" style="padding:6px 12px; border-radius:6px; font-size:12px; font-weight:700; cursor:pointer; transition:all 0.15s ease;">
          2. SMS Contacted <span class="wave-count" data-count-for="SMS Contacted" style="opacity:0.85; margin-left:4px;">(0)</span>
        </button>
        <span style="color:#64748b; font-size:12px;">&rarr;</span>
        <button type="button" class="auto-wave-btn" data-wave="SMS Contacted 2" style="padding:6px 12px; border-radius:6px; font-size:12px; font-weight:700; cursor:pointer; transition:all 0.15s ease;">
          3. SMS Contacted 2 <span class="wave-count" data-count-for="SMS Contacted 2" style="opacity:0.85; margin-left:4px;">(0)</span>
        </button>
        <span id="auto-wave-cooldown-note" style="margin-left:auto; font-size:11px; color:#94a3b8; display:none;"></span>
      `;

      tableContainer.parentNode.insertBefore(stepBar, tableContainer);
    }
  }

  // 3. Inject Quick Quantity Bar (above table) & Pagination Bar (below table)
  if (tableContainer && tableContainer.parentNode) {
    const qtyBar = document.createElement("div");
    qtyBar.id = "auto-qty-bar";
    qtyBar.style.cssText =
      "display:flex; align-items:center; justify-content:space-between; gap:10px; flex-wrap:wrap; margin-bottom:10px; padding:8px 10px; border-radius:8px; background:rgba(37, 99, 235, 0.06); border:1px solid rgba(37, 99, 235, 0.2);";

    qtyBar.innerHTML = `
      <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
        <span style="font-size:12px; font-weight:700; color:var(--text-1, #cbd5e1);">Blast Qty:</span>
        <input type="number" id="auto-qty-input" class="form-input" min="1" placeholder="e.g. 250" style="width:110px; padding:5px 8px; height:auto; font-size:13px;">
        <button type="button" id="auto-qty-apply" class="btn-primary" style="padding:5px 12px; font-size:12px;">Select Qty</button>
        <button type="button" id="auto-qty-clear" class="btn-ghost" style="padding:5px 10px; font-size:12px; color:#94a3b8;">Clear</button>
      </div>
      <span id="auto-eligible-summary" style="font-family:var(--font-mono, monospace); font-size:12px; color:#94a3b8;">Showing 0 of 0 eligible</span>
    `;

    tableContainer.parentNode.insertBefore(qtyBar, tableContainer);

    const paginationBar = document.createElement("div");
    paginationBar.id = "auto-pagination-bar";
    paginationBar.style.cssText =
      "display:flex; align-items:center; justify-content:flex-end; gap:8px; padding:10px 0 4px 0;";

    paginationBar.innerHTML = `
      <button type="button" id="auto-prev-page" class="btn-secondary" style="padding:5px 12px; font-size:12px;">&larr; Prev</button>
      <span id="auto-page-indicator" style="font-family:var(--font-mono, monospace); font-size:12px; font-weight:600; min-width:85px; text-align:center;">Pg 1 / 1</span>
      <button type="button" id="auto-next-page" class="btn-secondary" style="padding:5px 12px; font-size:12px;">Next &rarr;</button>
    `;

    tableContainer.parentNode.insertBefore(
      paginationBar,
      tableContainer.nextSibling,
    );
  }

  mainContent.appendChild(clone);

  // 4. Wire up Quantity & Pagination Controls
  const qtyInput = document.getElementById("auto-qty-input");
  const qtyApplyBtn = document.getElementById("auto-qty-apply");
  const qtyClearBtn = document.getElementById("auto-qty-clear");
  const prevPageBtn = document.getElementById("auto-prev-page");
  const nextPageBtn = document.getElementById("auto-next-page");

  if (qtyApplyBtn) {
    qtyApplyBtn.addEventListener("click", () => Automation.selectByQuantity());
  }
  if (qtyInput) {
    qtyInput.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        Automation.selectByQuantity();
      }
    });
  }
  if (qtyClearBtn) {
    qtyClearBtn.addEventListener("click", () => Automation.clearSelection());
  }
  if (prevPageBtn) {
    prevPageBtn.addEventListener("click", () => Automation.changePage(-1));
  }
  if (nextPageBtn) {
    nextPageBtn.addEventListener("click", () => Automation.changePage(1));
  }

  // 5. Wire up 3-Step Bar (Admins Only)
  if (!isContractor) {
    const hiddenStatus = document.getElementById("auto-filter-status");
    const agentSelect = document.getElementById("auto-filter-agent");
    const stepButtons = document.querySelectorAll(".auto-wave-btn");
    const cooldownNote = document.getElementById("auto-wave-cooldown-note");

    const syncStepUI = () => {
      const counts = Automation.getStepCounts();
      const activeStep = hiddenStatus ? hiddenStatus.value : "New";

      stepButtons.forEach((btn) => {
        const step = btn.getAttribute("data-wave");
        const isActive = step === activeStep;
        const countSpan = btn.querySelector(".wave-count");
        if (countSpan && counts[step] !== undefined) {
          countSpan.textContent = `(${counts[step].toLocaleString()})`;
        }

        if (isActive) {
          btn.style.background = "#2563eb";
          btn.style.color = "#ffffff";
          btn.style.border = "1px solid #2563eb";
        } else {
          btn.style.background = "transparent";
          btn.style.color = "var(--text-1, #cbd5e1)";
          btn.style.border = "1px solid rgba(148, 163, 184, 0.3)";
        }
      });

      if (cooldownNote) {
        if (counts.coolingDown > 0) {
          const hrs = Config?.autoBlastCooldownHours ?? 48;
          cooldownNote.textContent = `${counts.coolingDown.toLocaleString()} waiting on ${hrs}h cooldown`;
          cooldownNote.style.display = "inline";
        } else {
          cooldownNote.style.display = "none";
        }
      }
    };

    Automation.refreshWaveUI = syncStepUI;

    stepButtons.forEach((btn) => {
      btn.addEventListener("click", () => {
        if (hiddenStatus) hiddenStatus.value = btn.getAttribute("data-wave");
        if (qtyInput) qtyInput.value = "";
        Automation.filterAudience();
      });
    });

    if (agentSelect) {
      agentSelect.addEventListener("change", () => {
        if (qtyInput) qtyInput.value = "";
        syncStepUI();
      });
    }
  } else {
    Automation.refreshWaveUI = null;
  }

  Automation.loadTemplate("initial");
  Automation.filterAudience();

  if (Automation.isBlastRunning) {
    const launchBtn = document.getElementById("btn-launch-campaign");
    if (launchBtn) {
      launchBtn.disabled = true;
      launchBtn.innerHTML = `<span>BLAST IN PROGRESS...</span>`;
    }
  }
}

const Automation = {
  isBlastRunning: false,
  selectedRecipients: new Set(),
  currentTemplateKey: "initial",
  filteredLeads: [],
  currentPage: 1,
  pageSize: 50,
  _smsIndexCache: null,

  // 1. Storage Helper
  getTemplates() {
    const saved = localStorage.getItem("RaimakSMSTemplates");
    return saved
      ? { ...Config.smsTemplates, ...JSON.parse(saved) }
      : { ...Config.smsTemplates };
  },

  // 2. Load Selected Preset into Editor
  loadTemplate(key) {
    this.currentTemplateKey = key || "initial";
    const templates = this.getTemplates();
    const textarea = document.getElementById("auto-template-body");

    if (textarea) {
      textarea.value = templates[this.currentTemplateKey] || "";

      // 🚀 THE CONTRACTOR UI LOCKDOWN
      if (typeof isContractorUser === "function" && isContractorUser()) {
        textarea.readOnly = true;
        textarea.style.backgroundColor = "#1a1a24";
        textarea.style.cursor = "not-allowed";
        textarea.style.opacity = "0.8";
        textarea.style.border = "1px solid #333";

        const postStatusEl = document.getElementById("auto-post-status");
        if (postStatusEl && postStatusEl.parentElement) {
          postStatusEl.parentElement.style.display = "none";
        }

        const statusSelect = document.getElementById("auto-filter-status");
        if (statusSelect) {
          statusSelect.innerHTML = '<option value="New">New</option>';
          statusSelect.value = "New";
          statusSelect.disabled = true;
        }
      } else {
        textarea.readOnly = false;
        textarea.style.backgroundColor = "";
        textarea.style.cursor = "text";
        textarea.style.opacity = "1";
        textarea.style.border = "";
      }

      if (typeof this.updatePreview === "function") this.updatePreview();
    }
  },

  // 3. Fast Cached SMS History Index (Prevents O(N*M) browser hangs)
  getSmsIndex() {
    const hist = Array.isArray(State?.smsHistory) ? State.smsHistory : [];
    const last = hist.length ? hist[hist.length - 1] : null;
    const cacheKey = `${hist.length}_${last?.id || ""}_${last?.timestamp || ""}`;

    if (this._smsIndexCache && this._smsIndexCache.key === cacheKey) {
      return this._smsIndexCache;
    }

    const inboundPhones = new Set();
    const lastOutboundMs = new Map();

    for (let i = 0; i < hist.length; i++) {
      const m = hist[i];
      const digits = String(m.cbr || "").replace(/\D/g, "");
      if (digits.length < 10) continue;
      const p10 = digits.slice(-10);

      const dir = (m.direction || "").toLowerCase();
      if (dir === "inbound") {
        inboundPhones.add(p10);
      } else if (dir === "outbound") {
        if (
          /fail|undeliver|error|reject|block|bounce/i.test(
            String(m.status || ""),
          )
        ) {
          continue;
        }
        const ts = m.timestamp ? new Date(m.timestamp).getTime() : NaN;
        if (!isNaN(ts)) {
          const prev = lastOutboundMs.get(p10) || 0;
          if (ts > prev) lastOutboundMs.set(p10, ts);
        }
      }
    }

    this._smsIndexCache = { key: cacheKey, inboundPhones, lastOutboundMs };
    return this._smsIndexCache;
  },

  getLeadPhones(lead) {
    const rawList = [lead.cbr, lead.CBR, lead.phone, lead.btn, lead.BTN];
    const phones = [];
    for (let i = 0; i < rawList.length; i++) {
      const d = String(rawList[i] || "").replace(/\D/g, "");
      if (d.length >= 10) {
        const p10 = d.slice(-10);
        if (!phones.includes(p10)) phones.push(p10);
      }
    }
    return phones;
  },

  hasLeadReplied(lead, smsIndex = null) {
    const idx = smsIndex || this.getSmsIndex();
    const phones = this.getLeadPhones(lead);
    for (let i = 0; i < phones.length; i++) {
      if (idx.inboundPhones.has(phones[i])) return true;
    }
    return false;
  },

  // 4. Status Progression Helper (Wave 1 -> Wave 2 -> Wave 3)
  getNextBlastStatus(currentStatus) {
    if (currentStatus === "SMS Contacted") return "SMS Contacted 2";
    if (currentStatus === "SMS Contacted 2") return "SMS Contacted 3";
    return "SMS Contacted";
  },

  // 5. Cooldown Shield (Instant O(1) lookup via SMS Index)
  isInSmsCooldown(lead, smsIndex = null) {
    const cooldownHours = Config?.autoBlastCooldownHours ?? 48;
    if (cooldownHours <= 0) return false;

    let lastTouchMs = lead.SMSLastContacted
      ? new Date(lead.SMSLastContacted).getTime()
      : NaN;

    if (isNaN(lastTouchMs)) {
      const idx = smsIndex || this.getSmsIndex();
      const phones = this.getLeadPhones(lead);
      let maxTs = 0;
      for (let i = 0; i < phones.length; i++) {
        const ts = idx.lastOutboundMs.get(phones[i]) || 0;
        if (ts > maxTs) maxTs = ts;
      }
      if (maxTs > 0) lastTouchMs = maxTs;
    }

    if (isNaN(lastTouchMs) || lastTouchMs <= 0) return false;
    return (Date.now() - lastTouchMs) / 3600000 < cooldownHours;
  },

  getUserContext() {
    const user = State.currentUser;
    const userName = ((user && user.name) || "").toLowerCase().trim();
    const userEmail = ((user && user.email) || "").toLowerCase().trim();
    const contractor = (State.contractors || []).find(
      (c) =>
        (c.email || "").toLowerCase().trim() === userEmail ||
        (c.name || "").toLowerCase().trim() === userName,
    );
    const agentName = contractor
      ? contractor.name.toLowerCase().trim()
      : userName;
    return { userName, userEmail, agentName };
  },

  // Shared counts for the 3-step bar (guaranteed to match filterAudience 1:1)
  getStepCounts() {
    const counts = {
      New: 0,
      "SMS Contacted": 0,
      "SMS Contacted 2": 0,
      coolingDown: 0,
    };

    const agentFilter =
      (document.getElementById("auto-filter-agent") || {}).value || "me";
    const { userName, userEmail, agentName } = this.getUserContext();
    const smsIndex = this.getSmsIndex();
    const leads = State.leads || [];

    for (let i = 0; i < leads.length; i++) {
      const l = leads[i];
      if (!l || !l.id) continue;
      if (l.SMSOptOut === true || l.smsOptOut === true) continue;
      if (l.verifiedYes === true) continue;
      if (l.SMSUnread === true || l.smsUnread === true) continue;
      if (l.status === "SMS Contacted 3") continue;
      if (Config.terminalStatuses && Config.terminalStatuses.includes(l.status))
        continue;

      const rawPhone = l.phone || l.cbr || l.CBR || "";
      if (String(rawPhone).replace(/\D/g, "").length < 10) continue;

      if (agentFilter === "me") {
        const assigned = (l.assignedTo || "").toLowerCase().trim();
        if (
          !assigned ||
          (assigned !== agentName &&
            assigned !== userName &&
            assigned !== userEmail)
        ) {
          continue;
        }
      }

      const st = l.status || "New";
      if (st === "New") {
        counts.New++;
      } else if (st === "SMS Contacted" || st === "SMS Contacted 2") {
        // Only count true no-replies after New
        if (this.hasLeadReplied(l, smsIndex)) continue;

        if (this.isInSmsCooldown(l, smsIndex)) {
          counts.coolingDown++;
        } else {
          counts[st]++;
        }
      }
    }

    return counts;
  },

  // 6. Save Custom Edits to localStorage
  saveCurrentTemplate() {
    if (typeof isContractorUser === "function" && isContractorUser()) {
      if (typeof UI !== "undefined" && UI.showToast) {
        UI.showToast("Contractors cannot edit master templates.", "error");
      }
      return;
    }

    const textarea = document.getElementById("auto-template-body");
    if (!textarea) return;

    const templates = this.getTemplates();
    templates[this.currentTemplateKey] = textarea.value;
    localStorage.setItem("RaimakSMSTemplates", JSON.stringify(templates));
    if (typeof UI !== "undefined" && UI.showToast)
      UI.showToast("Template saved successfully!", "success");
    this.updatePreview();
  },

  // 7. One-Click Merge Tag Inserter
  insertTag(tag) {
    if (typeof isContractorUser === "function" && isContractorUser()) return;

    const textarea = document.getElementById("auto-template-body");
    if (!textarea) return;

    const start = textarea.selectionStart;
    const end = textarea.selectionEnd;
    const text = textarea.value;

    textarea.value = text.substring(0, start) + tag + text.substring(end);
    textarea.focus();
    textarea.selectionStart = textarea.selectionEnd = start + tag.length;

    this.updatePreview();
  },

  // 8. Audience Filter (Fast + Paginated + No-Reply Shield)
  filterAudience() {
    const isContractor =
      typeof isContractorUser === "function" && isContractorUser();

    const statusFilter = isContractor
      ? "New"
      : (document.getElementById("auto-filter-status") || {}).value || "New";

    const agentFilter =
      (document.getElementById("auto-filter-agent") || {}).value || "me";

    const { userName, userEmail, agentName } = this.getUserContext();
    const smsIndex = this.getSmsIndex();

    const eligibleLeads = (State.leads || []).filter((l) => {
      if (!l || !l.id) return false;

      // TCPA, VIP, and active conversation shields
      if (l.SMSOptOut === true || l.smsOptOut === true) return false;
      if (l.verifiedYes === true) return false;
      if (l.SMSUnread === true || l.smsUnread === true) return false;

      // Hard cap: Never automate a 4th touch
      if (l.status === "SMS Contacted 3") return false;

      // Must have a valid phone number
      const rawPhone = l.phone || l.cbr || l.CBR || "";
      if (String(rawPhone).replace(/\D/g, "").length < 10) return false;

      // Ignore terminal statuses
      if (Config.terminalStatuses && Config.terminalStatuses.includes(l.status))
        return false;

      const leadStatus = l.status || "New";

      // Status Match
      if (statusFilter !== "all" && leadStatus !== statusFilter) return false;

      // Post-New shields: Exclude anyone who already replied + enforce cooldown
      if (leadStatus !== "New") {
        if (this.hasLeadReplied(l, smsIndex)) return false;
        if (this.isInSmsCooldown(l, smsIndex)) return false;
      }

      // Agent Match
      if (agentFilter === "me") {
        const assigned = (l.assignedTo || "").toLowerCase().trim();
        return (
          assigned &&
          (assigned === agentName ||
            assigned === userName ||
            assigned === userEmail)
        );
      }

      return true;
    });

    this.filteredLeads = eligibleLeads;
    this.currentPage = 1;
    this.selectedRecipients.clear();
    this.updateSelectionBadge();
    this.renderAudiencePage();

    if (typeof this.refreshWaveUI === "function") {
      this.refreshWaveUI();
    }
  },

  // 9. Paginated Table Renderer (Only builds 50 DOM rows at a time)
  renderAudiencePage() {
    const tbody = document.getElementById("auto-recipient-tbody");
    const selectAllCb = document.getElementById("auto-select-all");
    if (!tbody) return;

    const total = this.filteredLeads.length;
    const totalPages = Math.max(1, Math.ceil(total / this.pageSize));
    if (this.currentPage > totalPages) this.currentPage = totalPages;
    if (this.currentPage < 1) this.currentPage = 1;

    const startIdx = (this.currentPage - 1) * this.pageSize;
    const pageLeads = this.filteredLeads.slice(
      startIdx,
      startIdx + this.pageSize,
    );

    // Update pagination controls and eligible summary
    const pageIndicator = document.getElementById("auto-page-indicator");
    const prevBtn = document.getElementById("auto-prev-page");
    const nextBtn = document.getElementById("auto-next-page");
    const summaryEl = document.getElementById("auto-eligible-summary");
    const qtyInput = document.getElementById("auto-qty-input");

    if (pageIndicator) {
      pageIndicator.textContent = `Pg ${this.currentPage} / ${totalPages}`;
    }
    if (prevBtn) {
      prevBtn.disabled = this.currentPage === 1;
      prevBtn.style.opacity = this.currentPage === 1 ? "0.4" : "1";
    }
    if (nextBtn) {
      nextBtn.disabled = this.currentPage === totalPages;
      nextBtn.style.opacity = this.currentPage === totalPages ? "0.4" : "1";
    }
    if (summaryEl) {
      const showStart = total === 0 ? 0 : startIdx + 1;
      const showEnd = Math.min(startIdx + this.pageSize, total);
      summaryEl.textContent = `Showing ${showStart.toLocaleString()}-${showEnd.toLocaleString()} of ${total.toLocaleString()} eligible`;
    }
    if (qtyInput) {
      qtyInput.max = total;
    }

    if (!pageLeads.length) {
      if (selectAllCb) selectAllCb.checked = false;
      tbody.innerHTML = `<tr><td colspan="4" class="empty-state">No eligible recipients found matching filters.</td></tr>`;
      this.updatePreview();
      return;
    }

    tbody.innerHTML = pageLeads
      .map((lead) => {
        const idStr = String(lead.id);
        const isChecked = this.selectedRecipients.has(idStr);
        const phone = lead.phone || lead.cbr || lead.CBR || "—";
        const statusCls = `status-${(lead.status || "New")
          .toLowerCase()
          .replace(/\s+/g, "-")
          .replace(/[^a-z0-9-]/g, "")}`;

        return `
        <tr class="lead-row" onclick="Automation.toggleRowClick('${idStr}')" style="cursor: pointer;">
          <td style="text-align: center;" onclick="event.stopPropagation()">
            <input type="checkbox" class="lead-cb auto-recipient-cb" data-id="${idStr}" ${isChecked ? "checked" : ""} onchange="Automation.toggleRecipient('${idStr}', this.checked)">
          </td>
          <td><strong style="color: var(--text-1);">${escHtml(lead.name || "Unknown")}</strong></td>
          <td class="td-mono">${escHtml(phone)}</td>
          <td><span class="status-badge ${statusCls}">${escHtml(lead.status || "New")}</span></td>
        </tr>`;
      })
      .join("");

    if (selectAllCb) {
      selectAllCb.checked =
        pageLeads.length > 0 &&
        pageLeads.every((l) => this.selectedRecipients.has(String(l.id)));
    }

    this.updatePreview();
  },

  changePage(delta) {
    const totalPages = Math.max(
      1,
      Math.ceil(this.filteredLeads.length / this.pageSize),
    );
    const next = this.currentPage + delta;
    if (next >= 1 && next <= totalPages) {
      this.currentPage = next;
      this.renderAudiencePage();
    }
  },

  // 10. Quantity Quick-Selector (Selects first N eligible leads across all pages)
  selectByQuantity(silent = false) {
    const qtyInput = document.getElementById("auto-qty-input");
    const requested = qtyInput ? parseInt(qtyInput.value, 10) : 0;

    if (!requested || requested <= 0) {
      if (!silent && typeof UI !== "undefined" && UI.showToast) {
        UI.showToast("Enter a valid quantity greater than 0.", "warning");
      }
      return 0;
    }

    const available = this.filteredLeads.length;
    if (available === 0) {
      if (!silent && typeof UI !== "undefined" && UI.showToast) {
        UI.showToast("No eligible leads available to select.", "warning");
      }
      return 0;
    }

    let finalQty = Math.min(requested, available);

    if (typeof isContractorUser === "function" && isContractorUser()) {
      const remainingAllowed = Math.max(0, 300 - getMyContactsToday());
      if (finalQty > remainingAllowed) {
        finalQty = remainingAllowed;
      }
    }

    this.selectedRecipients.clear();
    for (let i = 0; i < finalQty; i++) {
      this.selectedRecipients.add(String(this.filteredLeads[i].id));
    }

    this.updateSelectionBadge();
    this.renderAudiencePage();

    if (!silent && typeof UI !== "undefined" && UI.showToast) {
      if (requested > available) {
        UI.showToast(
          `Selected all ${finalQty.toLocaleString()} available leads.`,
          "info",
        );
      } else {
        UI.showToast(
          `Selected first ${finalQty.toLocaleString()} leads for blast.`,
          "success",
        );
      }
    }

    return finalQty;
  },

  clearSelection() {
    this.selectedRecipients.clear();
    const qtyInput = document.getElementById("auto-qty-input");
    if (qtyInput) qtyInput.value = "";
    this.updateSelectionBadge();
    this.renderAudiencePage();
  },

  // 11. Selection Handlers
  toggleRecipient(id, checked) {
    const idStr = String(id);
    if (checked) {
      this.selectedRecipients.add(idStr);
    } else {
      this.selectedRecipients.delete(idStr);
    }
    this.updateSelectionBadge();
    this.updatePreview();
  },

  toggleRowClick(id) {
    const cb = document.querySelector(`.auto-recipient-cb[data-id="${id}"]`);
    if (!cb) return;
    cb.checked = !cb.checked;
    this.toggleRecipient(id, cb.checked);
  },

  // Header checkbox toggles ONLY the current visible page (50 leads)
  toggleSelectAll(checked) {
    const checkboxes = document.querySelectorAll(".auto-recipient-cb");
    checkboxes.forEach((cb) => {
      cb.checked = checked;
      const id = String(cb.getAttribute("data-id"));
      if (checked) {
        this.selectedRecipients.add(id);
      } else {
        this.selectedRecipients.delete(id);
      }
    });
    this.updateSelectionBadge();
    this.updatePreview();
  },

  updateSelectionBadge() {
    const countEl = document.getElementById("auto-selected-count");
    if (countEl) {
      countEl.textContent = `${this.selectedRecipients.size.toLocaleString()} Selected`;
    }
  },

  // 12. Live Personalization Preview & Character Counter
  updatePreview() {
    const textarea = document.getElementById("auto-template-body");
    const previewEl = document.getElementById("auto-message-preview");
    const charCountEl = document.getElementById("auto-char-count");
    if (!textarea || !previewEl) return;

    previewEl.style.whiteSpace = "pre-wrap";

    const rawText = textarea.value;

    if (charCountEl) {
      const len = rawText.length;
      const segments = Math.ceil(len / 160) || 1;
      charCountEl.textContent = `${len} chars (${segments} SMS)`;
    }

    const firstId = Array.from(this.selectedRecipients)[0];
    const sampleLead = (firstId &&
      (State.leads || []).find((l) => String(l.id) === String(firstId))) ||
      this.filteredLeads[0] || {
        name: "Michael McAlpine",
        firstName: "Michael",
        lastName: "McAlpine",
        btn: "727-555-0199",
        BTN: "727-555-0199",
      };

    const agentFirstName =
      State.currentUser && State.currentUser.name
        ? State.currentUser.name.trim().split(/\s+/)[0]
        : "Your Verizon Rep";

    const personalized = rawText
      .replace(
        /{FirstName}/g,
        sampleLead.firstName ||
          (sampleLead.name ? sampleLead.name.split(" ")[0] : "there"),
      )
      .replace(/{LastName}/g, sampleLead.lastName || "")
      .replace(
        /{BTN}/g,
        sampleLead.btn || sampleLead.BTN || sampleLead.phone || "your account",
      )
      .replace(/{AgentName}/g, agentFirstName);

    previewEl.textContent =
      personalized || "Type a template to generate preview...";
  },

  // 13. Mass Blast Launcher (Multi-Wave Progression)
  async launchMassBlast() {
    if (this.isBlastRunning) {
      UI.showToast(
        "A campaign is already running in the background!",
        "warning",
      );
      return;
    }

    // Convenience: if user typed a quantity and clicked Launch directly, auto-select it
    if (this.selectedRecipients.size === 0) {
      const qtyVal = parseInt(
        (document.getElementById("auto-qty-input") || {}).value,
        10,
      );
      if (qtyVal > 0) {
        this.selectByQuantity(true);
      }
    }

    const selectedIds = Array.from(this.selectedRecipients);
    if (!selectedIds.length) {
      UI.showToast(
        "Enter a quantity or check at least one recipient first.",
        "warning",
      );
      return alert("Enter a quantity or check at least one recipient first.");
    }

    if (isContractorUser()) {
      const dailyLimit = 300;
      const alreadyTextedToday = getMyContactsToday();

      if (alreadyTextedToday >= dailyLimit) {
        UI.showToast(
          `Daily limit of ${dailyLimit} reached. Great work today!`,
          "error",
        );
        return alert(
          `You have hit your daily outbound limit of ${dailyLimit} leads. Time to work your inbox!`,
        );
      }

      if (alreadyTextedToday + selectedIds.length > dailyLimit) {
        const remainingAllowed = dailyLimit - alreadyTextedToday;
        UI.showToast(
          `You can only send ${remainingAllowed} more messages today.`,
          "warning",
        );
        return alert(
          `You are trying to blast ${selectedIds.length} leads, but you only have ${remainingAllowed} texts left. Please lower your quantity.`,
        );
      }
    }

    const templateText =
      (document.getElementById("auto-template-body") || {}).value || "";
    if (!templateText.trim()) {
      UI.showToast("Template copy cannot be empty.", "error");
      return alert("Template copy cannot be empty.");
    }

    // Index leads by ID once for fast lookup during blast
    const leadMap = new Map();
    for (const l of State.leads || []) {
      leadMap.set(String(l.id), l);
    }

    const transitionCounts = {};
    selectedIds.forEach((id) => {
      const lead = leadMap.get(String(id));
      if (!lead || lead.status === "SMS Contacted 3") return;
      const nextSt = this.getNextBlastStatus(lead.status);
      transitionCounts[nextSt] = (transitionCounts[nextSt] || 0) + 1;
    });

    const transitionSummary = Object.entries(transitionCounts)
      .map(([st, cnt]) => `• ${cnt} -> "${st}"`)
      .join("\n");

    if (
      !confirm(
        `Launch SMS campaign to ${selectedIds.length.toLocaleString()} recipient(s)?\n\nMessages will send sequentially at 1.5-second intervals to adhere to carrier pacing.\n\nStatus updates:\n${transitionSummary}`,
      )
    ) {
      return;
    }

    this.isBlastRunning = true;
    let sentCount = 0;
    let failCount = 0;
    const total = selectedIds.length;
    const smsIndex = this.getSmsIndex();

    UI.showToast(
      `Campaign initiated for ${total.toLocaleString()} leads. You can safely navigate away.`,
      "info",
    );

    for (let i = 0; i < total; i++) {
      const lead = leadMap.get(String(selectedIds[i]));

      if (
        !lead ||
        lead.SMSOptOut === true ||
        lead.smsOptOut === true ||
        lead.verifiedYes === true ||
        lead.SMSUnread === true ||
        lead.smsUnread === true ||
        lead.status === "SMS Contacted 3" ||
        ((lead.status || "New") !== "New" &&
          this.hasLeadReplied(lead, smsIndex))
      ) {
        failCount++;
        continue;
      }

      const rawPhone =
        lead.cbr || lead.CBR || lead.phone || lead.btn || lead.BTN || "";
      const cleanPhone = String(rawPhone).replace(/\D/g, "");
      if (cleanPhone.length < 10) {
        failCount++;
        continue;
      }

      const agentFirstName =
        State.currentUser && State.currentUser.name
          ? State.currentUser.name.trim().split(/\s+/)[0]
          : "Your Verizon Rep";

      const personalizedBody = SMS.sanitizeForGSM7(
        templateText
          .replace(
            /{FirstName}/gi,
            lead.firstName || (lead.name ? lead.name.split(" ")[0] : "there"),
          )
          .replace(/{LastName}/gi, lead.lastName || "")
          .replace(
            /{BTN}/gi,
            lead.btn || lead.BTN || lead.phone || "your account",
          )
          .replace(/{AgentName}/gi, agentFirstName),
      );

      const activeLaunchBtn = document.getElementById("btn-launch-campaign");
      if (activeLaunchBtn) {
        activeLaunchBtn.disabled = true;
        activeLaunchBtn.innerHTML = `<span>SENDING (${i + 1}/${total})...</span>`;
      } else if ((i + 1) % 10 === 0) {
        UI.showToast(
          `Background Campaign: ${i + 1}/${total} messages processed...`,
          "info",
        );
      }

      try {
        const cbrToSend = cleanPhone.slice(-10);
        const nextStatus = this.getNextBlastStatus(lead.status);
        const nowIso = new Date().toISOString();

        await Graph.sendTextMessage(cbrToSend, personalizedBody);

        await Graph.updateLead(lead.id, {
          Status: nextStatus,
          SMSLastContacted: nowIso,
        });

        lead.status = nextStatus;
        lead.SMSLastContacted = nowIso;

        if (typeof LocalDB !== "undefined" && LocalDB.saveItems) {
          await LocalDB.saveItems("leads", [lead]);
        }

        sentCount++;

        if (Graph.logActivity) {
          await Graph.logActivity({
            LeadID: lead.id,
            Title: lead.name || "Unknown",
            ActionType: `Status: ${nextStatus}`,
            AgentEmail: State.currentUser?.email || "",
            Notes: `Campaign SMS sent: "${personalizedBody.slice(0, 50)}..." & Status updated to ${nextStatus}`,
          });
        }
      } catch (err) {
        console.error(`Failed sending campaign SMS to lead ${lead.id}:`, err);
        failCount++;
      }

      if (i < total - 1) {
        await new Promise((resolve) => setTimeout(resolve, 1500));
      }
    }

    this.isBlastRunning = false;
    this.selectedRecipients.clear();
    this._smsIndexCache = null;

    const finalLaunchBtn = document.getElementById("btn-launch-campaign");
    if (finalLaunchBtn) {
      finalLaunchBtn.disabled = false;
      finalLaunchBtn.innerHTML = "LAUNCH CAMPAIGN BLAST";
    }

    const qtyInput = document.getElementById("auto-qty-input");
    if (qtyInput) qtyInput.value = "";

    if (document.getElementById("auto-recipient-tbody")) {
      this.filterAudience();
    }

    if (sentCount > 0) {
      UI.showToast(
        `✅ Broadcast finished: ${sentCount} sent, ${failCount} skipped/failed.`,
        "success",
      );
    } else {
      UI.showToast(
        "⚠️ All campaign messages failed to send or were skipped.",
        "error",
      );
    }
  },

  resetCurrentTemplate() {
    if (typeof isContractorUser === "function" && isContractorUser()) return;

    const key = this.currentTemplateKey;
    if (!Config.smsTemplates || !Config.smsTemplates[key]) {
      if (typeof UI !== "undefined" && UI.showToast)
        UI.showToast(
          "No default configuration found for this preset.",
          "error",
        );
      return;
    }

    if (
      !confirm(
        `Are you sure you want to reset the "${key.toUpperCase()}" template?\n\nThis will permanently erase your custom edits and restore the master version.`,
      )
    ) {
      return;
    }

    const templates = this.getTemplates();
    templates[key] = Config.smsTemplates[key];
    localStorage.setItem("RaimakSMSTemplates", JSON.stringify(templates));

    const textarea = document.getElementById("auto-template-body");
    if (textarea) textarea.value = Config.smsTemplates[key];

    this.updatePreview();

    if (typeof UI !== "undefined" && UI.showToast) {
      UI.showToast(
        `✅ "${key.toUpperCase()}" template reset to default!`,
        "success",
      );
    }
  },
};

function renderLeads() {
  if (!isAdmin()) {
    navigate("myleads");
    return;
  }

  // 1. Security & Data Prep
  State.selectedLeads.clear();
  const contractors = State.contractors.map((c) => c.name);
  const isOptedOut = (l) => l.SMSOptOut === true || l.smsOptOut === true;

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

  // 3. Header (Live reference updated dynamically in updateTable)
  const leadsSubtitle = clone.getElementById("leads-subtitle");
  if (leadsSubtitle) {
    leadsSubtitle.textContent = `// ${State.leads.length} total`;
  }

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
          <option value="Contractor">Contractor Leads</option>
          <option value="MLR">MLR Leads</option>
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

      <button id="leads-unassign-noreplies" class="btn-ghost" style="padding: 6px; color: #f97316; margin-left: 4px;" title="Unassign All No Replies">
        <svg width="18" height="18" fill="none" viewBox="0 0 24 24" stroke="currentColor" stroke-width="2"><path stroke-linecap="round" stroke-linejoin="round" d="M13 7a4 4 0 11-8 0 4 4 0 018 0zM9 14a6 6 0 00-6 6v1h12v-1a6 6 0 00-6-6zM21 12h-6" /></svg>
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
  const unassignNoRepliesBtn = clone.querySelector("#leads-unassign-noreplies");

  if (batchFilter && State.filters.batch)
    batchFilter.value = State.filters.batch;
  if (stateFilter && State.filters.state)
    stateFilter.value = State.filters.state;
  if (typeFilter && State.filters.type) typeFilter.value = State.filters.type;
  if (sortFilter && State.filters.sort) sortFilter.value = State.filters.sort;

  // ==========================================
  // 🗑️ THE DELETE BATCH WORKFLOW ($BATCH 20)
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

      const cancelBtn = document.getElementById("cancelBatchDelBtn");
      cancelBtn.onclick = () => overlay.remove();

      document.getElementById("confirmBatchDelBtn").onclick = async () => {
        const confirmBtn = document.getElementById("confirmBatchDelBtn");
        cancelBtn.disabled = true;
        confirmBtn.style.opacity = "0.75";
        confirmBtn.disabled = true;
        confirmBtn.textContent = `Deleting 0 / ${leadsToDelete.length}...`;

        const updates = leadsToDelete.map((lead) => ({
          id: lead.id,
          fields: { Status: "Deleted" },
          _lead: lead,
        }));

        try {
          const { succeeded, failed } = await Graph.batchUpdateLeads(updates, {
            batchSize: 20,
            maxRetries: 3,
            onProgress: (done, total) => {
              confirmBtn.textContent = `Deleting ${done} / ${total}...`;
            },
          });

          const deletedIds = new Set(succeeded.map((u) => u.id));
          State.leads = State.leads.filter((l) => !deletedIds.has(l.id));

          if (typeof LocalDB !== "undefined" && LocalDB.deleteItem) {
            for (const id of deletedIds) {
              await LocalDB.deleteItem("leads", id);
            }
          }

          State.filters.batch = "all";

          overlay.remove();
          renderLeads();

          if (failed.length > 0) {
            console.error("Failed batch deletes:", failed);
            alert(
              `Deleted ${succeeded.length} leads, but ${failed.length} failed after retries. They remain on your screen.`,
            );
          } else if (typeof UI !== "undefined" && UI.showToast) {
            UI.showToast(`🗑️ Deleted ${succeeded.length} leads.`, "success");
          }
        } catch (error) {
          console.error("Catastrophic batch failure:", error);
          alert(
            "Network error: Could not process the batch. Check the console.",
          );
          cancelBtn.disabled = false;
          confirmBtn.textContent = "Wipe Leads";
          confirmBtn.style.opacity = "1";
          confirmBtn.disabled = false;
        }
      };
    });
  }

  // ==========================================
  // 🚀 BULK UNASSIGN NO REPLIES ($BATCH 20)
  // ==========================================
  if (unassignNoRepliesBtn) {
    unassignNoRepliesBtn.addEventListener("click", async () => {
      let baseLeads =
        typeof getFilteredLeads === "function"
          ? getFilteredLeads()
          : State.leads;

      const selectedBatch = batchFilter ? batchFilter.value : "all";
      const selectedState = stateFilter ? stateFilter.value : "all";
      const selectedType = typeFilter ? typeFilter.value : "all";

      const leadsToUnassign = baseLeads.filter((l) => {
        const batchMatch =
          selectedBatch === "all" || l._batchId === selectedBatch;
        const stateMatch =
          selectedState === "all" ||
          (l.state && l.state.toUpperCase() === selectedState.toUpperCase());
        const typeMatch =
          selectedType === "all" ||
          (l.leadType &&
            l.leadType.toLowerCase() === selectedType.toLowerCase());

        return (
          batchMatch &&
          stateMatch &&
          typeMatch &&
          !!l.assignedTo &&
          l.status === "SMS Contacted"
        );
      });

      if (leadsToUnassign.length === 0) {
        if (typeof UI !== "undefined" && UI.showToast) {
          UI.showToast(
            "No assigned 'SMS Contacted' leads match your current filters.",
            "warning",
          );
        } else {
          alert(
            "No assigned 'SMS Contacted' leads match your current filters.",
          );
        }
        return;
      }

      if (
        !confirm(
          `You are about to strip the assigned agent from ${leadsToUnassign.length} automated "SMS Contacted" leads in this view.\n\nThey will be sent back to the unassigned queue in batches of 20. Proceed?`,
        )
      ) {
        return;
      }

      unassignNoRepliesBtn.disabled = true;
      const originalHtml = unassignNoRepliesBtn.innerHTML;
      if (typeof setLoading === "function") setLoading(true);

      const updates = leadsToUnassign.map((lead) => ({
        id: lead.id,
        fields: { Agent_x0020_Assigned: "" },
        _lead: lead,
      }));

      try {
        const { succeeded, failed } = await Graph.batchUpdateLeads(updates, {
          batchSize: 20,
          maxRetries: 3,
          onProgress: (done, total) => {
            unassignNoRepliesBtn.innerHTML = `<span style="font-size:11px;font-weight:700;">${done}/${total}</span>`;
          },
        });

        const updatedLeads = succeeded.map((u) => {
          u._lead.assignedTo = "";
          return u._lead;
        });

        if (typeof LocalDB !== "undefined" && updatedLeads.length > 0) {
          if (LocalDB.saveItems) {
            await LocalDB.saveItems("leads", updatedLeads);
          } else if (LocalDB.updateItem) {
            for (const lead of updatedLeads) {
              await LocalDB.updateItem("leads", lead);
            }
          }
        }

        renderLeads();

        if (typeof UI !== "undefined" && UI.showToast) {
          if (failed.length === 0) {
            UI.showToast(
              `✅ Successfully unassigned ${succeeded.length} leads!`,
              "success",
            );
          } else {
            console.error("Failed unassigns:", failed);
            UI.showToast(
              `⚠️ Unassigned ${succeeded.length} leads, ${failed.length} failed after retries.`,
              "warning",
            );
          }
        }
      } catch (err) {
        console.error("Batch unassign failed:", err);
        if (typeof UI !== "undefined" && UI.showToast) {
          UI.showToast("Network error while unassigning leads.", "error");
        }
      } finally {
        unassignNoRepliesBtn.disabled = false;
        unassignNoRepliesBtn.innerHTML = originalHtml;
        if (typeof setLoading === "function") setLoading(false);
      }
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
    let filtered =
      typeof getFilteredLeads === "function" ? getFilteredLeads() : State.leads;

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

    // 📊 LIVE FILTERED NO REPLIES & OPT-OUT COUNTERS
    let noRepliesCount = 0;
    let optOutNoReplies = 0;
    let optOutCount = 0;
    for (let i = 0; i < filtered.length; i++) {
      const l = filtered[i];
      const optOut = isOptedOut(l);
      if (optOut) optOutCount++;
      if (l.status === "SMS Contacted") {
        if (optOut) optOutNoReplies++;
        else noRepliesCount++;
      }
    }

    if (leadsSubtitle) {
      const noReplyTitle =
        optOutNoReplies > 0
          ? `${noRepliesCount} workable SMS Contacted leads (${optOutNoReplies} additional SMS Contacted leads are opted out)`
          : `${noRepliesCount} workable SMS Contacted leads`;

      leadsSubtitle.innerHTML = `
        // ${total.toLocaleString()} of ${State.leads.length.toLocaleString()} shown
        <span title="${noReplyTitle}" style="display:inline-flex; align-items:center; background:rgba(249, 115, 22, 0.14); color:#ea580c; border:1px solid rgba(249, 115, 22, 0.3); padding:2px 8px; border-radius:12px; font-size:12px; font-weight:700; margin-left:8px; cursor:help;">
          No Replies: ${noRepliesCount.toLocaleString()}
        </span>
        ${
          optOutCount > 0
            ? `<span title="${optOutCount} leads in this view have SMSOptOut enabled" style="display:inline-flex; align-items:center; background:rgba(239, 68, 68, 0.12); color:#dc2626; border:1px solid rgba(239, 68, 68, 0.25); padding:2px 8px; border-radius:12px; font-size:12px; font-weight:700; margin-left:6px; cursor:help;">
                Opted Out: ${optOutCount.toLocaleString()}
              </span>`
            : ""
        }
      `;
    }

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
    State.filters.search = searchInput ? searchInput.value : "";
    State.filters.status = statusFilter ? statusFilter.value : "all";
    State.filters.assignedTo = agentFilter ? agentFilter.value : "all";
    State.filters.batch = batchFilter ? batchFilter.value : "all";
    State.filters.state = stateFilter ? stateFilter.value : "all";
    State.filters.type = typeFilter ? typeFilter.value : "all";
    State.filters.sort = sortFilter ? sortFilter.value : "newest";

    currentPage = 1;

    if (e && e.target === batchFilter) {
      updateDynamicDropdowns();
    }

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
      }, 300);
    });
  }
  if (statusFilter) statusFilter.addEventListener("change", handleFilterChange);
  if (agentFilter) agentFilter.addEventListener("change", handleFilterChange);
  if (batchFilter) batchFilter.addEventListener("change", handleFilterChange);
  if (stateFilter) stateFilter.addEventListener("change", handleFilterChange);
  if (typeFilter) typeFilter.addEventListener("change", handleFilterChange);
  if (sortFilter) sortFilter.addEventListener("change", handleFilterChange);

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

  if (typeof UI !== "undefined" && UI.showToast) {
    UI.showToast(`📄 Reading ${files.length} file(s)...`, "info");
  }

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
  await uploadLeadsToSharePoint(combinedCSVData, selectedLeadType);

  // Reset input so they can upload again later
  event.target.value = "";
}

// ==========================================
// 📄 1. THE CSV PARSER
// ==========================================
// The CSV Parser (Handles quotes and commas flawlessly)
function parseCSV(text) {
  const lines = text.split("\n").filter((line) => line.trim() !== "");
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

// 🚀 MERGED FEATURE: Smart CSV Field Lookup from Frontier LMS
/**
 * Smart CSV Field Lookup:
 * Hunts down a column value in a parsed CSV row regardless of UPPERCASE,
 * lowercase, or accidental leading/trailing spaces in the column header.
 */
function getCSVField(row, candidates) {
  if (!row || !candidates || !Array.isArray(candidates)) return "";

  // 1. Get all actual column header names present in this CSV row
  const rowKeys = Object.keys(row);

  for (const candidate of candidates) {
    // Clean our search term (e.g., "MRC" -> "mrc")
    const cleanCandidate = String(candidate).trim().toLowerCase();

    // 2. Search row keys case-insensitively
    const matchingKey = rowKeys.find(
      (key) => String(key).trim().toLowerCase() === cleanCandidate,
    );

    // 3. If we find a match and the cell isn't empty, return its trimmed value!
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
// 🚀 3. THE UPLOAD ENGINE (Verizon Version)
// ==========================================
async function uploadLeadsToSharePoint(csvData, leadType) {
  // ==========================================
  // 🛡️ 1. FLEXIBLE FIELD RESOLVER & CBR BOUNCER
  // ==========================================
  // We use the smarter getCSVField instead of the old getVal now!

  // Strips formatting and extracts the last 10 digits
  const cleanPhone = (str) => {
    const digits = String(str || "").replace(/\D/g, "");
    return digits.length >= 10 ? digits.slice(-10) : "";
  };

  const existingCBRs = new Set();
  (State.leads || []).forEach((lead) => {
    const num = cleanPhone(
      lead.CBR || lead.cbr || lead.phone || lead.BTN || lead.btn,
    );
    if (num) existingCBRs.add(num);
  });

  const validLeads = [];
  let duplicateCount = 0;

  csvData.forEach((row) => {
    // 🚀 MERGED: Support old headers AND new header (CUSTOMERCONTACTPHONE)
    const cbrRaw = getCSVField(row, [
      "CBR",
      "BTN",
      "Phone",
      "CUSTOMERCONTACTPHONE",
    ]);
    const cbrKey = cleanPhone(cbrRaw);

    // Skip if CBR is missing (<10 digits) or already exists in memory
    if (!cbrKey || existingCBRs.has(cbrKey)) {
      duplicateCount++;
    } else {
      validLeads.push(row);
      existingCBRs.add(cbrKey);
    }
  });

  const totalLeads = validLeads.length;

  if (totalLeads === 0) {
    if (typeof UI !== "undefined" && UI.showToast) {
      UI.showToast(
        `❌ Upload aborted: All ${csvData.length} leads are duplicates or lack valid 10-digit CBRs.`,
        "error",
      );
    }
    return;
  }

  if (typeof UI !== "undefined" && UI.showToast) {
    UI.showToast(
      `🚀 Starting batch upload of ${totalLeads} leads... (Skipped ${duplicateCount} duplicate/invalid rows)`,
      "info",
    );
  }

  // ==========================================
  // 🛑 2. HIJACK THE UI
  // ==========================================
  const importBtn = document.getElementById("importLeadsBtn");
  const originalBtnHTML = importBtn ? importBtn.innerHTML : "Import CSV";
  if (importBtn) {
    importBtn.disabled = true;
    importBtn.style.cursor = "not-allowed";
  }

  // ==========================================
  // 🔀 3. URL SETUP FOR BATCHING
  // ==========================================
  const host = Config.sharePoint.hostname;
  const sitePath = Config.sharePoint.sites.team;
  const listId = Config.sharePoint.lists.leadsList;
  const batchUrl = `${Config.sharePoint.graphBase}/$batch`;
  const relativeUploadUrl = `/sites/${host}:/${sitePath}:/lists/${listId}/items`;

  let successCount = 0;
  let failCount = 0;
  const batchSize = 20;

  // ==========================================
  // 📦 4. THE SELF-HEALING BATCH ENGINE
  // ==========================================
  let queue = [...validLeads];
  let processedCount = 0;

  while (queue.length > 0) {
    const chunk = queue.splice(0, batchSize);
    const currentBatchNum = Math.ceil(processedCount / batchSize) + 1;
    const totalBatches = Math.ceil(totalLeads / batchSize);

    if (importBtn) {
      importBtn.innerHTML = `⏳ Uploading... (${successCount}/${totalLeads} saved)`;
    }

    const batchRequests = chunk.map((row, index) => {
      // 🚀 MERGED: Support new headers (CUSTOMERNAME, CUSTOMERADDRESS, CITY, STATE, ZIP)
      const rawName = getCSVField(row, [
        "CUSTOMERNAME",
        "Name",
        "Customer Name",
      ]);

      let first = getCSVField(row, ["First Name", "FirstName"]);
      let last = getCSVField(row, ["Last Name", "LastName"]);

      // If they gave us CUSTOMERNAME instead of First/Last, split it up
      if (!first && rawName) {
        const nameParts = rawName.trim().split(" ");
        first = nameParts[0];
        last = nameParts.slice(1).join(" ");
      }

      const address = getCSVField(row, [
        "Address",
        "StreetAddress",
        "WorkAddress",
        "CUSTOMERADDRESS",
      ]);
      const city = getCSVField(row, ["City", "WorkCity", "CITY"]);
      const state = getCSVField(row, ["State", "STATE"]);
      const zip = getCSVField(row, ["Zip", "ZipCode", "ZIP"]);
      const btn = getCSVField(row, ["BTN", "Phone"]);
      const cbr = getCSVField(row, ["CBR", "CUSTOMERCONTACTPHONE"]);

      // 🧠 FRONTIER ACCOUNT HISTORY NOTE COMPILER
      const installDate = getCSVField(row, ["Install Date"]);
      const orderNum = getCSVField(row, [
        "OrderNumber",
        "Order Number",
        "ORDERNO",
      ]);
      const salesAgent = getCSVField(row, ["Sales Agent"]);
      const orderDate = getCSVField(row, ["Order Date", "ORDERCREATEDDATE"]);

      let compiledNote = "";
      const noteDetails = [];
      if (installDate) noteDetails.push(`Installed: ${installDate}`);
      if (orderNum) noteDetails.push(`Order #: ${orderNum}`);
      if (salesAgent) noteDetails.push(`Sold By: ${salesAgent}`);
      if (orderDate) noteDetails.push(`Ordered: ${orderDate}`);

      // Look for custom remarks in the new format
      const remarks = getCSVField(row, ["CUSTOMERREMARKS"]);
      if (remarks) noteDetails.push(`Remarks: ${remarks}`);

      if (noteDetails.length > 0) {
        compiledNote = `[Frontier Fiber Account] ${noteDetails.join(" | ")}`;
      }

      return {
        id: String(index), // Map ID directly to chunk array index
        method: "POST",
        url: relativeUploadUrl,
        headers: { "Content-Type": "application/json" },
        body: {
          fields: {
            Title: `${first} ${last}`.trim() || rawName || "Unknown Lead",
            FirstName: first,
            LastName: last,
            WorkAddress: address, // 🚀 Preserved VZ internal SharePoint name
            WorkCity: city, // 🚀 Preserved VZ internal SharePoint name
            State: state,
            Zip: zip,
            BTN: btn,
            CBR: cbr,
            Lead_x0020_Type: leadType,
            Agent_x0020_Assigned: "",
            Status: "New",
            Notes: compiledNote,
            SMSOptOut: false, // 💬 explicitly initialize SMS compliance
            SMSUnread: false, // 💬 explicitly initialize SMS unread badge
            LeadID: orderNum || "", // 🚀 Stores OrderNumber in custom LeadID column
          },
        },
      };
    });

    try {
      // Pass higher maxRetries so top-level HTTP throttling won't abort the batch
      const batchResponse = await Graph.apiFetch(batchUrl, {
        method: "POST",
        body: { requests: batchRequests },
        maxRetries: 10,
      });

      if (batchResponse && batchResponse.responses) {
        const throttledItems = [];

        batchResponse.responses.forEach((res) => {
          const originalRowIndex = parseInt(res.id, 10);
          const originalRow = chunk[originalRowIndex];

          if (res.status >= 200 && res.status < 300) {
            successCount++;
          } else if (res.status === 429 || res.status === 503) {
            // 🔄 INTERNAL THROTTLE: Re-queue this specific row to try again
            throttledItems.push(originalRow);
          } else {
            // Hard validation error (Choice field mismatch, required field missing, etc.)
            const errorMsg = res.body?.error?.message || "Unknown Graph Error";
            console.error(
              `❌ Row Rejection [Item #${res.id}]: "${errorMsg}"`,
              `| Failed Lead: ${getCSVField(originalRow, ["First Name", "FirstName", "CUSTOMERNAME"])} (${getCSVField(originalRow, ["CBR", "BTN", "CUSTOMERCONTACTPHONE"])})`,
              res.body,
            );
            failCount++;
          }
        });

        if (throttledItems.length > 0) {
          console.warn(
            `⚠️ SharePoint throttled ${throttledItems.length} items in batch. Re-queuing and pausing 3s...`,
          );
          queue.unshift(...throttledItems);
          await new Promise((resolve) => setTimeout(resolve, 3000));
        }
      }
    } catch (error) {
      console.error("❌ Critical batch error:", error);
      failCount += chunk.length;
      if (typeof UI !== "undefined" && UI.showToast) {
        UI.showToast(`⚠️ Network error on batch ${currentBatchNum}.`, "error");
      }
    }

    processedCount += chunk.length;

    // ⏱️ ANTI-429 THROTTLE: Conservative 400ms pause between batches
    if (queue.length > 0) {
      await new Promise((resolve) => setTimeout(resolve, 400));
    }
  }

  // ==========================================
  // ✅ 5. RESTORE THE UI & REPORT
  // ==========================================
  if (importBtn) {
    importBtn.disabled = false;
    importBtn.style.cursor = "pointer";
    importBtn.innerHTML = originalBtnHTML;
  }

  if (failCount === 0) {
    if (typeof UI !== "undefined" && UI.showToast) {
      UI.showToast(
        `✅ Upload complete! ${successCount} leads added.`,
        "success",
      );
    }
  } else {
    if (typeof UI !== "undefined" && UI.showToast) {
      UI.showToast(
        `⚠️ Finished: ${successCount} added, ${failCount} failed. Check DevTools console for exact row errors.`,
        "warning",
      );
    }
  }

  if (typeof loadAllData === "function") {
    await loadAllData();
  }
}
// ============================================================
//  DAILY REPORT (Admin only)
// ============================================================
async function renderDailyReport() {
  if (!isAdmin()) {
    navigate("myleads");
    return;
  }

  // 🎨 HELPER: Generates the "Stoplight" color shift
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

  document.getElementById("main-content").innerHTML = `
    <div class="view-header"><h1 class="view-title">Daily Report</h1></div>
    <div class="card"><div class="empty-state" style="padding:40px">Loading report...</div></div>`;

  try {
    const stats = await Graph.getDailyStats();
    const today = new Date().toLocaleDateString("en-GB", {
      weekday: "long",
      year: "numeric",
      month: "long",
      day: "numeric",
    });

    // Generate Agent Options for the dropdown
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
        <div class="kpi-card kpi-info">
          <span class="kpi-label">Active Agents</span>
          <span class="kpi-value">${stats.length}</span>
        </div>
        <div class="kpi-card kpi-neutral">
          <span class="kpi-label">Avg Contacts/Agent</span>
          <span class="kpi-value">${
            stats.length
              ? Math.round(
                  stats.reduce((s, a) => s + a.contacts, 0) / stats.length,
                )
              : 0
          }</span>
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
                        // Sort actions to find the most recent one
                        const last = a.actions.length
                          ? a.actions.sort(
                              (x, y) =>
                                new Date(y.timestamp) - new Date(x.timestamp),
                            )[0]
                          : null;

                        const statusColor = getDynamicColor(a.contacts);

                        return `<tr>
                        <td><span class="lead-name" style="font-weight:600;">${escHtml(a.agent)}</span></td>
                        <td style="text-align:center;">
                          <span class="td-mono" style="color:${statusColor}; font-size:1.1rem; font-weight:800;">${a.contacts}</span>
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
                  : `<tr><td colspan="5" class="empty-state">No activity today yet.</td></tr>`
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

async function exportDateRangeCSV() {
  const startVal = document.getElementById("export-start").value;
  const endVal = document.getElementById("export-end").value;
  const agentFilter = document.getElementById("export-agent").value;
  const btn = document.getElementById("btn-export-range");

  if (!startVal || !endVal)
    return UI.showToast("Select a date range.", "warning");

  // 🛑 THE FIX: Force Local Time by splitting the YYYY-MM-DD string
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
    // 1. Filter Logs by Date AND Agent
    let logs = (State.activityLog || []).filter((log) => {
      if (!log.timestamp) return false;
      const logDate = new Date(log.timestamp);
      const isWithinDate = logDate >= startObj && logDate <= endObj;

      if (!isWithinDate) return false;
      if (agentFilter !== "ALL") {
        return log.agentEmail === agentFilter || log.agent === agentFilter;
      }
      return true;
    });

    // 2. Generate a reference list of every date in the range
    const rangeDates = [];
    let curr = new Date(startObj);
    while (curr <= endObj) {
      rangeDates.push(curr.toLocaleDateString());
      curr.setDate(curr.getDate() + 1);
    }

    const agentData = {};

    // 3. Tally Data
    logs.forEach((log) => {
      const email = log.agentEmail || log.agent || "Unknown";
      const localDateStr = new Date(log.timestamp).toLocaleDateString();

      if (!agentData[email]) {
        agentData[email] = {
          agent: email,
          totalContacts: 0,
          totalSales: 0,
          dailyCounts: {},
          dailySales: {},
          daysWorked: new Set(),
          timestampsByDay: {},
        };
      }

      agentData[email].totalContacts++;
      agentData[email].dailyCounts[localDateStr] =
        (agentData[email].dailyCounts[localDateStr] || 0) + 1;

      if (
        log.action &&
        (log.action.includes("Sold") || log.action.includes("Sale"))
      ) {
        agentData[email].totalSales++;
        agentData[email].dailySales[localDateStr] =
          (agentData[email].dailySales[localDateStr] || 0) + 1;
      }

      agentData[email].daysWorked.add(localDateStr);
      if (!agentData[email].timestampsByDay[localDateStr])
        agentData[email].timestampsByDay[localDateStr] = [];
      agentData[email].timestampsByDay[localDateStr].push(
        new Date(log.timestamp).getTime(),
      );
    });

    // 4. Build CSV Rows (Block Format per Agent)
    const csvRows = [];

    // Global Header for the Base Stats
    csvRows.push(
      [
        "Agent",
        "Total Contacts",
        "Total Sales",
        "Overall Close Rate",
        "Days Logged In",
        "Avg Contacts/Active Day",
        "Avg Time Between Contacts",
      ].join(","),
    );

    // 5. Build Each Agent's Scorecard Block
    Object.values(agentData).forEach((data) => {
      const activeDays = data.daysWorked.size || 1;

      // Calculate Time Gaps (Ignoring lunch/breaks over 2hrs)
      let totalDiffMs = 0,
        diffCount = 0;
      Object.values(data.timestampsByDay).forEach((dayTimes) => {
        if (dayTimes.length > 1) {
          dayTimes.sort((a, b) => a - b);
          for (let i = 1; i < dayTimes.length; i++) {
            const diff = dayTimes[i] - dayTimes[i - 1];
            if (diff < 7200000) {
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

      const overallCloseRate =
        data.totalContacts > 0
          ? Math.round((data.totalSales / data.totalContacts) * 100) + "%"
          : "0%";

      // ROW 1: The Agent's Base Stats
      csvRows.push(
        [
          `"${data.agent}"`,
          data.totalContacts,
          data.totalSales,
          `"${overallCloseRate}"`,
          activeDays,
          (data.totalContacts / activeDays).toFixed(1),
          `"${avgTimeStr}"`,
        ].join(","),
      );

      // Filter out dates where this specific agent made 0 contacts
      const activeDatesOnly = rangeDates.filter(
        (dateStr) => (data.dailyCounts[dateStr] || 0) > 0,
      );

      if (activeDatesOnly.length > 0) {
        // Separates Base Stats from Date Headers
        csvRows.push("");

        // ROW 2: Date Headers
        csvRows.push(
          ["Date", ...activeDatesOnly.map((d) => `"${d}"`)].join(","),
        );

        // ROW 3: Contacts
        csvRows.push(
          ["Contacts", ...activeDatesOnly.map((d) => data.dailyCounts[d])].join(
            ",",
          ),
        );

        // ROW 4: Sales
        csvRows.push(
          [
            "Sales",
            ...activeDatesOnly.map((d) => data.dailySales[d] || 0),
          ].join(","),
        );

        // ROW 5: Close Rate
        csvRows.push(
          [
            "Close Rate",
            ...activeDatesOnly.map((d) => {
              const c = data.dailyCounts[d];
              const s = data.dailySales[d] || 0;
              return `"${Math.round((s / c) * 100)}%"`;
            }),
          ].join(","),
        );
      }

      // Pushing two empty strings creates a double line break between agents
      csvRows.push("", "");
    });

    if (csvRows.length === 1) {
      // Only headers generated
      if (btn) {
        btn.disabled = false;
        btn.textContent = "Download CSV";
      }
      return UI.showToast("No activity found.", "warning");
    }

    // 6. Download Trigger
    const csvContent = csvRows.join("\n");
    const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = `Report_${agentFilter}_${startVal}_to_${endVal}.csv`;
    a.click();
    URL.revokeObjectURL(url);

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

  // Force local time boundaries for exactly TODAY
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
  let todayLogs = (State.activityLog || []).filter((log) => {
    if (!log.timestamp) return false;
    const logDate = new Date(log.timestamp);
    return logDate >= startObj && logDate <= endObj;
  });

  const agentData = {};

  // 2. Tally Data (Using the same advanced math as the Date Range tool)
  todayLogs.forEach((log) => {
    const email = log.agentEmail || log.agent || "Unknown";

    if (!agentData[email]) {
      agentData[email] = {
        agent: email,
        totalContacts: 0,
        totalSales: 0,
        timestamps: [],
      };
    }

    agentData[email].totalContacts++;

    if (
      log.action &&
      (log.action.includes("Sold") || log.action.includes("Sale"))
    ) {
      agentData[email].totalSales++;
    }

    agentData[email].timestamps.push(new Date(log.timestamp).getTime());
  });

  // 3. Build CSV Rows
  const csvRows = [];

  // Global Header
  csvRows.push(
    [
      "Agent",
      "Contacts Today",
      "Sales Today",
      "Close Rate",
      "Avg Time Between Contacts",
      "Date",
    ].join(","),
  );

  // 4. Calculate Advanced Metrics per Agent
  Object.values(agentData).forEach((data) => {
    // Calculate Time Gaps (Ignoring lunch/breaks over 2hrs)
    let totalDiffMs = 0,
      diffCount = 0;
    if (data.timestamps.length > 1) {
      data.timestamps.sort((a, b) => a - b);
      for (let i = 1; i < data.timestamps.length; i++) {
        const diff = data.timestamps[i] - data.timestamps[i - 1];
        if (diff < 7200000) {
          totalDiffMs += diff;
          diffCount++;
        }
      }
    }

    let avgTimeStr = "—";
    if (diffCount > 0) {
      const avgMs = totalDiffMs / diffCount;
      avgTimeStr = `${Math.floor(avgMs / 60000)}m ${Math.floor((avgMs % 60000) / 1000)}s`;
    }

    const closeRate =
      data.totalContacts > 0
        ? Math.round((data.totalSales / data.totalContacts) * 100) + "%"
        : "0%";

    csvRows.push(
      [
        `"${data.agent}"`,
        data.totalContacts,
        data.totalSales,
        `"${closeRate}"`,
        `"${avgTimeStr}"`,
        `"${todayStr}"`,
      ].join(","),
    );
  });

  if (csvRows.length === 1) {
    return UI.showToast("No activity found for today.", "warning");
  }

  // 5. Download Trigger
  const csvContent = csvRows.join("\n");
  const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;

  // Format the filename safely (e.g. 5-29-2026)
  const safeDate = todayStr.replace(/\//g, "-");
  a.download = `raimak-daily-report-${safeDate}.csv`;

  a.click();
  URL.revokeObjectURL(url);

  UI.showToast("Daily report exported!", "success");
}

// ============================================================
//  TRIAGE INBOX CONTROLLER
// ============================================================

window._currentTriageTab = window._currentTriageTab || "inbox";

function renderTriage(tab = window._currentTriageTab) {
  window._currentTriageTab = tab;
  State.currentView = "triage";
  const main = document.getElementById("main-content");
  const tmpl = document.getElementById("tmpl-triage-inbox");

  // Re-build the DOM
  main.innerHTML = "";
  main.appendChild(tmpl.content.cloneNode(true));

  // 1. Update Tab Underlines & Colors
  const tabs = {
    inbox: document.getElementById("tab-triage-inbox"),
    yes: document.getElementById("tab-triage-yes"),
    no: document.getElementById("tab-triage-no"),
  };

  Object.keys(tabs).forEach((key) => {
    if (tabs[key]) {
      if (key === tab) {
        tabs[key].style.color = "#202020";
        tabs[key].style.borderBottomColor = "#38bdf8";
      } else {
        tabs[key].style.color = "#64748b";
        tabs[key].style.borderBottomColor = "transparent";
      }
    }
  });

  const triageList = document.getElementById("triage-list");
  const emptyState = document.getElementById("triage-empty");
  const countBadge = document.getElementById("triage-count-badge");

  // 2. Always fetch Inbox data to update the top-right Unread counter accurately
  const inboxQueue = getTriageInbox();
  if (countBadge) {
    countBadge.textContent = inboxQueue.length;
  }

  // 3. Fetch the specific queue for the tab you clicked
  let queue = [];
  if (tab === "inbox") {
    queue = inboxQueue;
  } else if (tab === "yes") {
    queue = getTriageSorted("Yes");
  } else if (tab === "no") {
    queue = getTriageSorted("Do Not Call");
  }

  // 4. Handle Empty State dynamically
  if (queue.length === 0) {
    emptyState.style.display = "block";
    const emptyTitle = document.getElementById("triage-empty-title");
    const emptyDesc = document.getElementById("triage-empty-desc");

    if (tab !== "inbox" && emptyTitle && emptyDesc) {
      emptyTitle.textContent = "No History";
      emptyDesc.textContent = "No leads have been sorted into this bucket yet.";
    }
    return;
  }

  // 5. Render the Cards
  queue.forEach((item, index) => {
    const card = document.createElement("div");
    card.className = "card triage-card";
    // Stagger the entrance animation slightly so they cascade in
    card.style.animationDelay = `${index * 0.05}s`;
    card.style.cssText = `
      padding: 20px; 
      border-left: 4px solid ${item.badgeColor}; 
      display: flex; flex-direction: column; gap: 16px; 
      background: #121216; border-radius: 10px; 
      border-top: 1px solid var(--border); border-right: 1px solid var(--border); border-bottom: 1px solid var(--border);
    `;

    // Always show View Profile and Copy Info
    let actionButtons = `
      <button class="btn btn-outline triage-btn" onclick="openLeadModal('${item.leadId}')" style="margin-right: auto; color: var(--text-2); border-color: #333;">
        View Profile
      </button>
      <button class="btn triage-btn" style="background: transparent; color: #cbd5e1; border: 1px solid #475569;" onclick="copyLeadForTeams('${item.leadId}')">
        Copy Info
      </button>
    `;

    // Only inject the action buttons if we are actively sorting the Inbox!
    if (tab === "inbox") {
      actionButtons += `
        <button class="btn triage-btn btn-no" style="background: transparent; color: #ff3b30; border: 1px solid #ff3b30;" onclick="confirmTriageStatus(event, '${item.leadId}', 'No')">
          Drop (NO)
        </button>
        <button class="btn triage-btn btn-follow" style="background: #38bdf8; color: #0f172a; border: none;" onclick="confirmTriageStatus(event, '${item.leadId}', 'Follow-up Scheduled')">
          Follow-up
        </button>
        <button class="btn triage-btn btn-yes" style="background: #00e676; color: #0a1a14; border: none;" onclick="confirmTriageStatus(event, '${item.leadId}', 'Yes')">
          Verify YES
        </button>
      `;
    }

    card.innerHTML = `
      <div style="display: flex; justify-content: space-between; align-items: flex-start;">
        <div style="flex: 1; padding-right: 16px;">
          <h3 style="margin: 0; font-size: 16px; color: #f8fafc; display: flex; align-items: center; gap: 8px;">
            ${item.name} 
            <span style="color: var(--text-2); font-size: 13px; font-weight: normal; font-family: var(--font-mono);">${item.cbr}</span>
          </h3>
          <div style="margin-top: 12px; padding: 14px; background: #0a0a0c; border: 1px solid #22222a; border-radius: 8px; color: #e2e8f0; font-size: 15px; line-height: 1.5;">
            "${item.message}"
          </div>
        </div>
        <div style="background: ${item.badgeColor}15; color: ${item.badgeColor}; padding: 6px 14px; border-radius: 20px; font-size: 11px; font-weight: 800; text-transform: uppercase; border: 1px solid ${item.badgeColor}30; letter-spacing: 0.5px; white-space: nowrap;">
          ${tab === "inbox" ? "AI: " : "STATUS: "} ${item.suggestedBucket}
        </div>
      </div>
      
      <div style="display: flex; gap: 12px; justify-content: flex-end; border-top: 1px solid var(--border); padding-top: 16px; margin-top: 4px;">
        ${actionButtons}
      </div>
    `;

    triageList.appendChild(card);
  });
}

// ============================================================
// 🧠 TRIAGE INBOX DATA BUILDER
// ============================================================
function getTriageInbox() {
  const user = State.currentUser;
  const userName = ((user && user.name) || "").toLowerCase().trim();
  const userEmail = ((user && user.email) || "").toLowerCase().trim();

  // Match the robust contractor lookup
  const contractor = (State.contractors || []).find((c) => {
    return (
      (c.email || "").toLowerCase().trim() === userEmail ||
      (c.name || "").toLowerCase().trim() === userName
    );
  });

  const agentName = contractor
    ? contractor.name.toLowerCase().trim()
    : userName;

  // 1. Filter: Leads with unread messages assigned strictly to this rep
  const unreadLeads = (State.leads || []).filter((l) => {
    // Must be unread to be in triage
    if (!l.SMSUnread && !l.smsUnread) return false;

    // Clean up the assigned string from SharePoint
    const assigned = (l.assignedTo || "")
      .toLowerCase()
      .replace(/\s+/g, " ")
      .trim();

    // 🚀 THE BULLETPROOF MATCHER
    // If no one is assigned, they don't see it.
    if (!assigned) return false;

    const matchesAgent =
      assigned === agentName || assigned === userName || assigned === userEmail;

    return matchesAgent;
  });

  // 2. Map: Format for the Triage UI Cards
  return unreadLeads.map((lead) => {
    let msgText =
      "New message received. Click 'View Profile' to read the chat.";

    // Dynamically pull the latest message from offline SMS cache
    const rawPhone = lead.cbr || lead.phone || lead.BTN || lead.btn || "";
    const cleanPhone = String(rawPhone).replace(/\D/g, "");

    if (cleanPhone.length >= 10) {
      const base10 = cleanPhone.slice(-10);
      const plus1 = "+1" + base10;
      const just1 = "1" + base10;
      const dashed = `${base10.slice(0, 3)}-${base10.slice(3, 6)}-${base10.slice(6)}`;
      const allowedFormats = [base10, plus1, just1, dashed];

      // Find all messages for this lead in RAM
      const leadMessages = (State.smsHistory || []).filter((m) =>
        allowedFormats.includes(m.cbr),
      );

      if (leadMessages.length > 0) {
        // Sort them newest first
        leadMessages.sort(
          (a, b) => new Date(b.timestamp) - new Date(a.timestamp),
        );

        // Grab the newest inbound message specifically
        const newestInbound = leadMessages.find(
          (m) => m.direction === "Inbound",
        );
        if (newestInbound && newestInbound.message) {
          msgText = newestInbound.message;
        } else if (leadMessages[0].message) {
          msgText = leadMessages[0].message; // Fallback to newest outbound
        }
      }
    }

    // 3. AI Classifier
    const bucket =
      typeof SMSBrain !== "undefined"
        ? SMSBrain.classifyText(msgText)
        : "Needs Follow-up";

    // 4. Apply Dopamine Colors
    let color = "#64748b"; // Default Gray
    if (bucket === "YES")
      color = "#00e676"; // Green
    else if (bucket === "NO" || bucket === "Do Not Contact")
      color = "#ff3b30"; // Red
    else if (bucket === "Needs Follow-up") color = "#38bdf8"; // Blue

    return {
      leadId: lead.id,
      name: lead.name || "Unknown Lead",
      cbr: lead.cbr || lead.phone || "---",
      message: msgText,
      suggestedBucket: bucket,
      badgeColor: color,
    };
  });
}
// 🚀 Optimistic Handler for rapid-fire sorting
async function confirmTriageStatus(event, leadId, bucketStatus) {
  // 1. Instantly grab the DOM elements synchronously before we await anything
  const cardElement = event.currentTarget.closest(".triage-card");
  const clickedBtn = event.currentTarget;

  let wantsAutoReply = false;
  const replyText =
    "Fantastic, a Verizon Specialist will give you a call shortly!";

  // 2. THE CUSTOM UI BLOCKER
  if (bucketStatus === "Yes" || bucketStatus === "Pending Order") {
    const userChoice = await promptTriageAutoReply();
    if (userChoice === null) return; // Abort if cancelled
    wantsAutoReply = userChoice;
  }

  // 3. Lock the button so they can't double-click it while Graph API saves
  if (clickedBtn) {
    clickedBtn.innerHTML = "Saving...";
    clickedBtn.disabled = true;
  }

  // 4. Trigger the slide-out animation
  if (cardElement) {
    cardElement.classList.add("card-cleared");
    const badge = document.getElementById("triage-count-badge");
    if (badge) badge.textContent = Math.max(0, parseInt(badge.textContent) - 1);
  }

  try {
    const finalStatus = bucketStatus === "No" ? "Do Not Call" : bucketStatus;

    // 5. Prepare the payload
    const updatePayload = {
      Status: finalStatus,
      SMSUnread: false,
    };

    // 🚀 THE VERIFIED FIX: Push the VIP flag to SharePoint
    if (bucketStatus === "Yes") {
      updatePayload["VerifiedYes"] = true;
    }

    // 6. Fire the update to Graph silently in the background
    await Graph.updateLead(leadId, updatePayload);

    // 7. Update local RAM safely
    const lead = State.leads.find((l) => l.id === leadId);
    if (lead) {
      lead.status = finalStatus;
      lead.SMSUnread = false;
      lead.smsUnread = false;

      // 🚀 THE VERIFIED FIX: Update RAM flag
      if (bucketStatus === "Yes") {
        lead.verifiedYes = true;
      }
    }

    // 8. FIRE THE AUTO-REPLY VIA TWILIO
    if (wantsAutoReply && lead) {
      const rawPhone =
        lead.cbr || lead.CBR || lead.phone || lead.btn || lead.BTN || "";
      const cleanCBR = String(rawPhone).replace(/\D/g, "");

      if (cleanCBR.length >= 10) {
        const targetNumber = cleanCBR.slice(-10);
        await Graph.sendTextMessage(targetNumber, replyText);

        if (typeof Graph.logActivity === "function") {
          await Graph.logActivity({
            LeadID: lead.id,
            Title: lead.name || "Unknown",
            ActionType: "SMS: Triage Auto-Reply",
            AgentEmail: State.currentUser ? State.currentUser.email : "",
            Notes: `Sent YES auto-reply: "${replyText}"`,
          });
        }
        if (typeof UI !== "undefined" && UI.showToast)
          UI.showToast("Auto-reply sent!", "success");
      } else {
        if (typeof UI !== "undefined" && UI.showToast)
          UI.showToast(
            "Cannot send SMS: No valid cell phone on file.",
            "error",
          );
      }
    }

    // 9. Clean up the DOM node after the CSS animation finishes (350ms)
    setTimeout(() => {
      if (cardElement && cardElement.parentNode) {
        cardElement.parentNode.removeChild(cardElement);
      }
      const remainingCards = document.querySelectorAll(
        ".triage-card:not(.card-cleared)",
      );
      if (remainingCards.length === 0) {
        const emptyEl = document.getElementById("triage-empty");
        if (emptyEl) emptyEl.style.display = "block";
      }
    }, 350);
  } catch (error) {
    console.error("Triage Error:", error);
    if (typeof UI !== "undefined" && UI.showToast)
      UI.showToast("Failed to sync status. It will reappear shortly.", "error");

    if (cardElement) {
      cardElement.classList.remove("card-cleared");
      const badge = document.getElementById("triage-count-badge");
      if (badge) badge.textContent = parseInt(badge.textContent) + 1;
      if (clickedBtn) {
        clickedBtn.innerHTML = "Verify YES";
        clickedBtn.disabled = false;
      }
    }
  }
}

function promptTriageAutoReply() {
  return new Promise((resolve) => {
    // 1. Prevent duplicate overlays if they double-click
    let overlay = document.getElementById("triage-autoreply-overlay");
    if (overlay) overlay.remove();

    // 2. Clone the template and mount it
    const tmpl = document.getElementById("tmpl-triage-autoreply-modal");
    if (!tmpl) {
      console.error("Missing tmpl-triage-autoreply-modal");
      return resolve(false); // Safety fallback
    }

    const clone = tmpl.content.cloneNode(true);
    document.body.appendChild(clone);
    overlay = document.getElementById("triage-autoreply-overlay");

    // 3. Map the buttons
    const btnCancel = document.getElementById("btn-triage-cancel");
    const btnNoText = document.getElementById("btn-triage-no-text");
    const btnSend = document.getElementById("btn-triage-send");

    // 🚀 THE CONTRACTOR LOCKDOWN: Hide the bypass buttons!
    if (typeof isContractorUser === "function" && isContractorUser()) {
      if (btnCancel) btnCancel.style.display = "none";
      if (btnNoText) btnNoText.style.display = "none";
      // Optionally rename the primary button so it's blatantly obvious
      if (btnSend) btnSend.textContent = "Send Auto-Reply & Verify";
    }

    // 4. Cleanup function to wipe it from the DOM
    const cleanup = () => {
      if (overlay) overlay.remove();
    };

    // User aborts the entire action (Card stays in Triage)
    if (btnCancel) {
      btnCancel.onclick = () => {
        cleanup();
        resolve(null);
      };
    }

    // User wants to verify, but SKIP the text (Card clears, no SMS)
    if (btnNoText) {
      btnNoText.onclick = () => {
        cleanup();
        resolve(false);
      };
    }

    // User wants to verify AND fire the text (Card clears, SMS fires)
    if (btnSend) {
      btnSend.onclick = () => {
        cleanup();
        resolve(true);
      };
    }
  });
}

function copyLeadForTeams(leadId) {
  const lead = State.leads.find((l) => l.id === leadId);
  if (!lead) return;

  const name = (lead.name || "UNKNOWN LEAD").toUpperCase();
  const btn = String(lead.btn || lead.BTN || lead.phone || "N/A").replace(
    /\D/g,
    "",
  );
  const cbr = String(lead.cbr || lead.CBR || "N/A").replace(/\D/g, "");

  // Format Address: "313 COLUMBIA DR, NORMAL IL 61761"
  let addressStr = "";
  if (lead.address) addressStr += lead.address.toUpperCase();
  if (lead.city)
    addressStr += (addressStr ? ", " : "") + lead.city.toUpperCase();
  if (lead.state) addressStr += " " + lead.state.toUpperCase();
  if (lead.zip) addressStr += " " + lead.zip;
  if (!addressStr.trim()) addressStr = "NO ADDRESS ON FILE";

  const textToCopy = `${name} - BTN ${btn} - CBR ${cbr} - ${addressStr}`;

  navigator.clipboard
    .writeText(textToCopy)
    .then(() => {
      if (typeof UI !== "undefined" && UI.showToast) {
        UI.showToast("Lead copied for Teams!", "success");
      } else {
        alert("Lead copied for Teams!");
      }
    })
    .catch((err) => {
      console.error("Clipboard failed:", err);
      if (typeof UI !== "undefined" && UI.showToast) {
        UI.showToast("Clipboard access denied.", "error");
      } else {
        alert("Clipboard access denied.");
      }
    });
}

function getTriageSorted(statusTarget) {
  const user = State.currentUser;
  const userName = ((user && user.name) || "").toLowerCase().trim();
  const userEmail = ((user && user.email) || "").toLowerCase().trim();

  const contractor = (State.contractors || []).find((c) => {
    return (
      (c.email || "").toLowerCase().trim() === userEmail ||
      (c.name || "").toLowerCase().trim() === userName
    );
  });

  const agentName = contractor
    ? contractor.name.toLowerCase().trim()
    : userName;

  const sortedLeads = (State.leads || []).filter((l) => {
    // 1. Must match the target status (Yes or Do Not Call)
    if (l.status !== statusTarget) return false;

    // 🚀 ADMIN OVERRIDE: Keep if admins should see all history, delete if they shouldn't
    if (typeof isAdmin === "function" && isAdmin()) return true;

    // 2. 🚀 THE BULLETPROOF MATCHER
    const assigned = (l.assignedTo || "")
      .toLowerCase()
      .replace(/\s+/g, " ")
      .trim();
    if (!assigned) return false;

    return (
      assigned === agentName || assigned === userName || assigned === userEmail
    );
  });

  // Sort them so the ones most recently modified are at the top
  sortedLeads.sort(
    (a, b) => new Date(b.modified || 0) - new Date(a.modified || 0),
  );

  return sortedLeads.map((lead) => {
    let msgText = lead.notes
      ? lead.notes.split("\n")[0]
      : "Sorted by a manual action or bulk workflow.";

    // Attempt to pull the actual text message that triggered this if available
    const rawPhone = lead.cbr || lead.phone || lead.BTN || lead.btn || "";
    const cleanPhone = String(rawPhone).replace(/\D/g, "");

    if (cleanPhone.length >= 10) {
      const base10 = cleanPhone.slice(-10);
      const plus1 = "+1" + base10;
      const just1 = "1" + base10;
      const dashed = `${base10.slice(0, 3)}-${base10.slice(3, 6)}-${base10.slice(6)}`;
      const allowedFormats = [base10, plus1, just1, dashed];

      const leadMessages = (State.smsHistory || []).filter((m) =>
        allowedFormats.includes(m.cbr),
      );

      if (leadMessages.length > 0) {
        leadMessages.sort(
          (a, b) => new Date(b.timestamp) - new Date(a.timestamp),
        );
        const newestInbound = leadMessages.find(
          (m) => m.direction === "Inbound",
        );
        if (newestInbound && newestInbound.message) {
          msgText = newestInbound.message;
        } else if (leadMessages[0].message) {
          msgText = leadMessages[0].message;
        }
      }
    }

    return {
      leadId: lead.id,
      name: lead.name || "Unknown Lead",
      cbr: lead.cbr || lead.phone || "---",
      message: msgText,
      suggestedBucket: statusTarget.toUpperCase(),
      badgeColor: statusTarget === "Yes" ? "#00e676" : "#ff3b30",
    };
  });
}
// ============================================================
//  RAIMAK TEAM (Admin only)
// ============================================================
function renderContractors() {
  if (!isAdmin()) {
    navigate("myleads");
    return;
  }
  const { contractors, leads } = State;
  const max = Config.rules.maxLeadsPerAgent;
  document.getElementById("main-content").innerHTML = `
    <div class="view-header">
      <h1 class="view-title">Raimak Team</h1>
      <span class="view-subtitle">// ${contractors.length} agents</span>
    </div>
    <div class="contractor-grid">
      ${contractors
        .map(function (c) {
          const count = leads.filter(function (l) {
            return (
              l.assignedTo === c.name &&
              !Config.terminalStatuses.includes(l.status)
            );
          }).length;
          const pct = Math.min(100, Math.round((count / max) * 100));
          const contacts = Graph.agentContactsToday(
            c.email || c.name,
            State.activityLog,
          );
          return `
          <div class="contractor-card">
            <div class="contractor-header">
              <div class="contractor-avatar">${c.name[0].toUpperCase()}</div>
              <div><div class="contractor-name">${escHtml(c.name)}</div><div class="contractor-role">${escHtml(c.role)}</div></div>
              <span class="status-dot ${c.active ? "dot-active" : "dot-inactive"}"></span>
            </div>
            <div class="contractor-email">${escHtml(c.email || "No email")}</div>
            <div class="load-label"><span>Lead Load</span><span class="${count >= max ? "text-danger" : ""}">${count}/${max}</span></div>
            <div class="load-bar-wrap"><div class="load-bar ${pct >= 100 ? "load-full" : pct >= 80 ? "load-high" : ""}" style="width:${pct}%"></div></div>
            <div class="load-label" style="margin-top:10px"><span>Contacts Today</span><span>${contacts}/${Config.rules.maxContactsPerDay}</span></div>
            <div class="load-bar-wrap"><div class="load-bar ${contacts >= Config.rules.maxContactsPerDay ? "load-full" : ""}" style="width:${Math.min(100, Math.round((contacts / Config.rules.maxContactsPerDay) * 100))}%"></div></div>
          </div>`;
        })
        .join("")}
    </div>`;
}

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

  // 1. EXTRACT UNIQUE DATA FOR DROPDOWNS
  const uniqueAgents = [
    ...new Set(
      // 🚀 UPGRADE: Cleanly extract the official names for the dropdown
      activityLog.map((e) => AgentDirectory.getName(e.agent)).filter(Boolean),
    ),
  ].sort();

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

// ============================================================
// 🪟 LEAD MODAL CONTROLLER (Updated for SMS & Triage)
// ============================================================

function openLeadModal(id) {
  // Removed isAdmin() lock so reps can use this from Triage
  const lead = State.leads.find((l) => l.id === id);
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

  // 1. Header & Unknown Sender Alert
  const titleEl = clone.getElementById("modal-title");
  if (lead && lead.name === "Unknown Sender") {
    titleEl.innerHTML = `⚠️ Resolve Unknown Sender`;
    titleEl.style.color = "#f59e0b";
  } else {
    titleEl.textContent = isEdit ? "Edit Lead Profile" : "New Lead";
  }

  const submitBtn = clone.getElementById("modal-submit-btn");
  submitBtn.textContent = isEdit ? "Save Changes" : "Add Lead";
  submitBtn.onclick = () => (isEdit ? submitEditLead() : submitAddLead());

  const safeVal = (val) => val || "";

  // 2. Populate Standard Text Inputs
  clone.getElementById("f-firstname").value = safeVal(lead?.firstName);
  clone.getElementById("f-lastname").value = safeVal(lead?.lastName);
  clone.getElementById("f-btn").value = safeVal(
    lead?.BTN || lead?.btn || lead?.phone,
  );
  clone.getElementById("f-cbr").value = safeVal(lead?.cbr);
  clone.getElementById("f-address").value = safeVal(lead?.address);
  clone.getElementById("f-city").value = safeVal(lead?.city);
  clone.getElementById("f-state").value = safeVal(lead?.state);
  clone.getElementById("f-zip").value = safeVal(lead?.zip);
  clone.getElementById("f-mrc").value = safeVal(lead?.currentMRC);

  // 🚀 NEW: Verizon Fields
  clone.getElementById("f-provider").value = safeVal(lead?.currentProvider);
  clone.getElementById("f-lines").value = safeVal(lead?.numberOfLines);
  clone.getElementById("f-quoted").value = safeVal(lead?.quotedAt);

  if (lead && lead.lastContacted) {
    clone.getElementById("f-lastcontacted").value =
      lead.lastContacted.split("T")[0];
  }

  // 3. SMS Opt-Out Compliance Toggle
  const optOutBox = clone.getElementById("f-sms-optout");
  if (optOutBox) {
    optOutBox.checked = !!(lead?.SMSOptOut || lead?.smsOptOut);
  }

  // 4. Populate Dropdowns dynamically
  const leadTypeSelect = clone.getElementById("f-leadtype");
  if (leadTypeSelect) {
    Config.leadTypes.forEach((t) => {
      const opt = document.createElement("option");
      opt.value = t;
      opt.textContent = t;
      if (lead && lead.leadType === t) opt.selected = true;
      leadTypeSelect.appendChild(opt);
    });
  }

  const statusSelect = clone.getElementById("f-status");
  if (statusSelect) {
    Config.leadStatuses.forEach((s) => {
      const opt = document.createElement("option");
      opt.value = s;
      opt.textContent = s;
      if ((lead?.status || "New") === s) opt.selected = true;
      statusSelect.appendChild(opt);
    });
  }

  const assignedSelect = clone.getElementById("f-assigned");
  if (assignedSelect) {
    contractors.forEach((c) => {
      const opt = document.createElement("option");
      opt.value = c;
      opt.textContent = c;
      if (lead && lead.assignedTo === c) opt.selected = true;
      assignedSelect.appendChild(opt);
    });
  }

  // 5. 🚀 NEW: Build Device Status Radios (Replaced AutoPay)
  const phoneStatusContainer = clone.getElementById("f-phonestatus-container");
  if (phoneStatusContainer) {
    ["Paid Off", "Under Installments"].forEach((opt) => {
      const isChecked = lead && lead.phoneStatus === opt ? "checked" : "";
      phoneStatusContainer.innerHTML += `
        <label style="display:flex;align-items:center;gap:6px;font-size:12px;cursor:pointer;color:#cbd5e1;">
          <input type="radio" name="f-phonestatus" value="${opt}" ${isChecked} style="accent-color:#0ea5e9;width:13px;height:13px">
          ${opt}
        </label>`;
    });
  }

  // 6. 📱 ASYNC SMS HISTORY FETCH
  const smsContainer = clone.getElementById("modal-sms-history");
  if (smsContainer) {
    if (lead && lead.cbr) {
      const cleanPhone = String(lead.cbr).replace(/\D/g, "");

      if (cleanPhone.length >= 10) {
        const cbrToFetch = cleanPhone.slice(-10);

        Graph.getLeadMessages(cbrToFetch)
          .then((msgs) => {
            if (msgs.length === 0) {
              smsContainer.innerHTML = `<div style="font-size:12px;color:#64748b;font-style:italic;">No SMS history found.</div>`;
            } else {
              smsContainer.innerHTML = msgs
                .map((m) => {
                  const isOut = m.direction === "Outbound";
                  const color = isOut ? "#38bdf8" : "#00e676";
                  const align = isOut ? "right" : "left";

                  let dateStr = "";
                  if (m.timestamp) {
                    const d = new Date(m.timestamp);
                    if (!isNaN(d)) {
                      dateStr =
                        d.toLocaleDateString([], {
                          month: "short",
                          day: "numeric",
                        }) +
                        " " +
                        d.toLocaleTimeString([], {
                          hour: "2-digit",
                          minute: "2-digit",
                        });
                    }
                  }

                  return `
                  <div style="margin-bottom:8px; text-align:${align};">
                    <span style="font-size:9px; color:#64748b; font-family:var(--font-mono); text-transform:uppercase;">${m.direction} · ${m.status || "Sent"} ${dateStr ? "· " + dateStr : ""}</span><br>
                    <div style="display:inline-block; background:rgba(255,255,255,0.05); border-left:3px solid ${color}; padding:6px 10px; border-radius:4px; font-size:12px; color:#e2e8f0; text-align:left; max-width:85%;">
                      ${escHtml(m.message)}
                    </div>
                  </div>
                `;
                })
                .join("");
              smsContainer.scrollTop = smsContainer.scrollHeight;
            }
          })
          .catch((err) => {
            smsContainer.innerHTML = `<div style="font-size:12px;color:#ff3b30;">Failed to load messages.</div>`;
          });
      } else {
        smsContainer.innerHTML = `<div style="font-size:12px;color:#64748b;font-style:italic;">Invalid phone number format.</div>`;
      }
    } else {
      smsContainer.innerHTML = `<div style="font-size:12px;color:#64748b;font-style:italic;">No CBR on file.</div>`;
    }
  }

  // 7. Notes History Parser
  const notesHistory = clone.getElementById("modal-notes-history");
  if (notesHistory) {
    if (lead && lead.notes && lead.notes.trim()) {
      const notesHtml = lead.notes
        .split("\n")
        .filter((l) => l.trim())
        .map((line) => {
          const match = line.match(
            /^\[(\d{2}\/\d{2}(?:\/\d{2})?)(.*?)\]\s*(.*)/,
          );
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
  }

  // 7.5. Inline SMS Sender Engine
  const modalSmsInput = clone.getElementById("modal-sms-input");
  const modalSmsSendBtn = clone.getElementById("modal-sms-send-btn");

  // 🚀 CONTRACTOR UI LOCKDOWN: Remove the custom text box entirely
  if (typeof isContractorUser === "function" && isContractorUser()) {
    if (modalSmsInput && modalSmsInput.parentElement) {
      modalSmsInput.parentElement.style.display = "none";
    }
  } else if (
    modalSmsInput &&
    modalSmsSendBtn &&
    lead &&
    (lead.cbr || lead.CBR)
  ) {
    modalSmsSendBtn.onclick = async () => {
      let text = modalSmsInput.value.trim();
      if (!text) return;

      if (typeof SMS !== "undefined" && SMS.sanitizeForGSM7) {
        text = SMS.sanitizeForGSM7(text);
      }

      modalSmsInput.value = "";
      modalSmsInput.disabled = true;
      modalSmsSendBtn.disabled = true;

      const liveSmsContainer = document.getElementById("modal-sms-history");
      if (liveSmsContainer) {
        const d = new Date();
        const dateStr =
          d.toLocaleDateString([], { month: "short", day: "numeric" }) +
          " " +
          d.toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });

        liveSmsContainer.insertAdjacentHTML(
          "beforeend",
          `
          <div style="margin-bottom:8px; text-align:right;">
            <span style="font-size:9px; color:#64748b; font-family:var(--font-mono); text-transform:uppercase;">Outbound · Sending... · ${dateStr}</span><br>
            <div style="display:inline-block; background:rgba(255,255,255,0.05); border-left:3px solid #38bdf8; padding:6px 10px; border-radius:4px; font-size:12px; color:#e2e8f0; text-align:left; max-width:85%;">
              ${escHtml(text)}
            </div>
          </div>
        `,
        );
        liveSmsContainer.scrollTop = liveSmsContainer.scrollHeight;
      }

      try {
        const rawCBR =
          lead.cbr || lead.CBR || lead.phone || lead.btn || lead.BTN || "";
        const cleanCBR = String(rawCBR).replace(/\D/g, "").slice(-10);
        await Graph.sendTextMessage(cleanCBR, text);
      } catch (err) {
        console.error("Modal SMS Error:", err);
        if (typeof UI !== "undefined" && UI.showToast)
          UI.showToast("Failed to send text.", "error");
      } finally {
        modalSmsInput.disabled = false;
        modalSmsSendBtn.disabled = false;
        modalSmsInput.focus();
      }
    };
  }

  // 7.6. Copy for Teams Button
  const copyBtn = clone.getElementById("modal-copy-teams-btn");
  if (copyBtn && lead) {
    copyBtn.onclick = () => copyLeadForTeams(lead.id);
  }

  // 8. Mount & Display
  modalContainer.appendChild(clone);
  const overlay = document.getElementById("modal-overlay");
  if (overlay) overlay.style.display = "flex";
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
