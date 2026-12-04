// Raimak LMS - App Configuration v3.0

const Config = {
  azure: {
    clientId: "ad1b153f-8b6a-4f1c-8ab2-58fcf03cf5c2",
    tenantId: "39e14190-0b23-4ecd-99f9-606ad1215881",
    redirectUri: window.location.origin + window.location.pathname,
  },

  sharePoint: {
    hostname: "raimak.sharepoint.com",
    sites: {
      leadship: "sites/RaimakLeadship",
      team: "TeamSite",
    },
    lists: {
      activityLog: "E3F03088-D099-47E7-B548-0FC4D727E93C",
      contractorList: "bd5df38a-9cb6-411d-87e8-3e79934213d3",
      leadsList: "D698470F-673E-474F-8EE7-D02D54814E31",
      agentScores: "242d56aa-dfcd-4399-919b-0ce608ec932c",
      agentScoresLedger: "7c6f1604-bd68-4ceb-9f0c-9271faf5e0b8",
      suspensionsList: "d30048fb-8f64-4ed9-9719-6fec2aaca9a9",
      rewardOrdersList: "06A1DC4C-F120-4BF6-9E53-F5ECE25A58BD",
      smsHistory: "a5add1b8-c36b-4f41-953b-df06099d82a8",
      vzlmsConfig: "08bd72de-270c-4df3-ac3c-f1a6be612b3b",
    },
    graphBase: "https://graph.microsoft.com/v1.0",
  },

  rules: {
    coolOffDays: 2,
    maxLeadsPerAgent: 99999,
    maxContactsPerDay: 99999,
    recycleAfterDays: 30,
    appVersion: "1.0",
  },

  // Pipeline statuses
  leadStatuses: [
    "New",
    "1st Contact",
    "2nd Contact",
    "3rd Contact",
    "Not Interested",
    "Do Not Call",
    "Already has VZ",
    "Sold",
    "Yes",
  ],

  // Terminal statuses — removed from agent queue, admin only
  terminalStatuses: [
    "3rd Contact",
    "Do Not Call",
    "Sold",
    "Not Interested",
    "FNQ",
    "Already has Fiber",
    "TDM",
    "D2D Lead",
  ],

  // TDM is kicked back to admin (D2D only)
  adminOnlyStatuses: ["TDM"],

  soldStatus: "Sold",

  // Lead types
  leadTypes: ["Contractor", "MLR", "Forced", "Agent Lead"],

  // Current products options — alphabetical
  currentProducts: [
    "Home Phone + Internet + VAS",
    "Internet",
    "Internet + Phone",
    "Internet + TV",
    "Internet + TV + Phone",
    "Internet + VAS",
    "Other",
    "Phone",
    "TV",
    "TV + Phone",
  ],

  leadSources: [
    "Web Form",
    "Referral",
    "Cold Call",
    "Email Campaign",
    "Social Media",
    "Trade Show",
    "Other",
  ],

  roles: {
    admins: [
      "m.mcalpine@raimak.com",
      "B.Hinesley@raimak.com",
      "S.Balleste@raimak.com",
      "N.Caldwell@raimak.com",
      "C.Scarrett@raimak.com",
      "J.Scroggins@raimak.com",
      "antoinette.bickel@raimak.com",
      "a.cooper@raimak.com",
    ],
  },

  contractorDomains: ["@buyfibernow.com"],

  scopes: ["Sites.ReadWrite.All", "User.Read"],

  salesFeedInterval: 45000,

  // 📱 Verizon Quick Message Templates
  smsTemplates: {
    initial:
      "Hi {FirstName}, this is {AgentName} on behalf of Frontier by Verizon! Do you currently use AT&T, T-Mobile, Spectrum Mobile, Xfinity Mobile, Boost, Cricket, or another wireless provider? As a Frontier customer, you may qualify for Verizon plans as low as $30/line, special switcher promotions, and discounts on new phones.\nReply YES if you'd like to see what Verizon offers are available for your account.\n\nReply STOP to opt out.",
    followup:
      "Hi {FirstName}, {AgentName} reaching back out on behalf of Frontier by Verizon. Bundling Verizon wireless with your Frontier service may qualify you for $15/mo off your Frontier bill, plus plans as low as $30/line.\n\nReply YES for a quick quote.\n\nReply STOP to opt out.",
    scheduling:
      "Hi {FirstName}, this is {AgentName} with Verizon. I have a few open slots this week to get your Verizon mobile lines activated and lock in your $15/mo Frontier discount. Does morning or afternoon work better for a quick call?\n\nReply STOP to opt out.",
    contact1:
      "Hi {FirstName},\nThis is {AgentName} with Frontier's Verizon Team. I'm reaching out because you have Frontier Fiber at home, which means you may qualify for extra savings on your cell phone service now that Frontier is part of Verizon. I'd be happy to get you a quick quote!\n\nFeel free to call me at {OfficeNumber} or just reply to this text.\n\nReply STOP to opt out.",
    contact2:
      "Hi {FirstName},\nThis is {AgentName} again with Frontier's Verizon Team! Just following up on my last message. As a Frontier Fiber customer, you may be able to save on your cell phone bill with Verizon. It only takes a few minutes to get a quote.\n\nCall me at {OfficeNumber} or reply here anytime!\n\nReply STOP to opt out.",
    contact3:
      "Hi {FirstName},\nThis is {AgentName} with Frontier's Verizon Team. I wanted to reach out one more time. Whenever you'd like to see what you could save on your cell phone service as a Frontier Fiber customer, I'm happy to help.\n\nJust call me at {OfficeNumber} or reply to this text. Have a wonderful day!\n\nReply STOP to opt out.",
    closing:
      "Thank you for bundling with Verizon, {FirstName}! Your mobile plan and $15/mo Frontier Fiber discount are locked in. If you ever have questions about your account ({BTN}), feel free to text this number back!\n\nReply STOP to opt out.",
  },
};
