/**
 * ProjectNEMO Gift Drive - form backend.
 * Saves every sign-up to this Google Sheet (one tab per type), emails the
 * person a receipt (with a shopping list for item donors), optionally emails
 * you a notification, and serves live progress to the website.
 *
 * Setup: see README.md > "Connect the form to a Google Sheet".
 */

// ===== ONE-TIME SETUP: run this once =====
// In the Apps Script editor, pick "setupEmail" in the function box at the top,
// click Run, and allow the permissions Google asks for. It saves your email so
// contact-form messages and help requests can be forwarded to you, and sends
// you a test email. Check the "Execution log" at the bottom for the result.
function setupEmail() {
  const to = HELP_ALERT_EMAIL || NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
  PropertiesService.getScriptProperties().setProperty("TEAM_EMAIL", to);
  MailApp.sendEmail({ to: to, subject: "Gift Drive test email", body: "It works. Contact-form messages and help requests from the gift drive site will be emailed to this address.", name: "Gift Drive contact form" });
  console.log("Saved " + to + " and sent a test email. Emails left today: " + MailApp.getRemainingDailyQuota());
}

// Who gets an email for each new sign-up. Leave "" to turn off.
const NOTIFY_EMAIL = "";

// Where contact-form messages and help requests are emailed.
// Leave "" to send them to the Google account that owns this script.
const HELP_ALERT_EMAIL = "inquiry@projectnemo.org";

// Email each person a receipt / shopping list after they sign up.
// Free Gmail accounts can send about 100 emails a day from Apps Script.
const SEND_RECEIPTS = true;
const FROM_NAME = "ProjectNEMO Gift Drive";
const CONTACT_EMAIL = "inquiry@projectnemo.org"; // replies go here
const SITE_URL = "https://giftdrive.projectnemo.org";
const ZELLE_QR_URL = SITE_URL + "/images/zelle-qr.png"; // shown in money receipts; "" to hide
const PAYMENT_LINK = ""; // fallback only: set paymentLink on the "Site: Settings" tab instead
const TAX_NOTE = "ProjectNEMO is not a registered 501(c)(3) nonprofit, so donations are not tax-deductible."; // fallback for taxNote
const RECEIPT_PREFIX = "GD26-";
const ITEM_NOTE = "Please keep everything together in one box or bag with your name on it. If you wrap gifts, don't write on the wrapping: put a sticky note on each one saying what's inside and which package it's for. Ordering online? Check the delivery date so everything arrives before your drop-off or pickup. We're counting on your pledge, so if anything changes, tell us right away (at least 3 days before your drop-off or pickup) so someone else can cover it."; // fallback for itemDonorNote // receipt numbers: GD26-0001, GD26-0002...

// Online stores for "where to buy" links. Keep in sync with `shops` in config.js.
const SHOPS = {
  target: ["Target", "https://www.target.com/s?searchTerm="],
  walmart: ["Walmart", "https://www.walmart.com/search?q="],
  amazon: ["Amazon", "https://www.amazon.com/s?k="],
  chewy: ["Chewy", "https://www.chewy.com/s?query="],
  tractor: ["Tractor Supply", "https://www.tractorsupply.com/tsc/search/"],
};

const TABS = {
  items: {
    name: "Item Donations",
    cols: ["Submitted", "First name", "Last name", "Email", "Phone", "Organization", "Contact pref",
           "Items", "Item count", "Est. cost", "Drop-off", "Wrapping", "Notes", "Items JSON", "Status",
           "Dropped off on", "Thank-you sent", "OK to thank by name", "Sponsor", "Business website"],
    row: (d) => [d.itemsSummary, d.itemCount, d.estimatedCost, d.dropoff, d.wrap, d.notes, JSON.stringify(d.items || []), "Pledged",
                 "", "", d.thankPublicly, d.sponsor || "", d.bizSite || ""],
  },
  money: {
    name: "Money Pledges",
    cols: ["Submitted", "First name", "Last name", "Email", "Phone", "Organization", "Contact pref",
           "Amount", "Allocation", "Notes", "Status",
           "Pledge code", "Received amount", "Received on", "Method", "Receipt no.", "Receipt sent", "OK to thank by name", "Sponsor", "Business website"],
    row: (d) => [d.amount, d.allocation, d.notes, "Pledged", d.code, "", "", "", "", "", d.thankPublicly, d.sponsor || "", d.bizSite || ""],
  },
  volunteer: {
    name: "Volunteers",
    cols: ["Submitted", "First name", "Last name", "Email", "Phone", "Organization", "Contact pref",
           "Roles", "Shifts", "Can drive", "Group size", "Service hours", "Notes", "Status", "Time offered"],
    row: (d) => [d.roles, d.shifts, d.canDrive, d.groupSize, d.serviceHours, d.notes, "Signed up", d.timeOffered],
  },
  // Private: never shown on the site or counted in progress.
  help: {
    name: "Help Requests",
    cols: ["Submitted", "First name", "Last name", "Email", "Phone", "Organization", "Contact pref",
           "For", "Area", "Adults", "Kids", "Kids' ages", "Needs", "Notes", "Status", "Volunteer notes"],
    row: (d) => [d.forWho, d.area, d.adults, d.kids, d.kidsAges, d.needs, d.notes, "New"],
  },
  // Contact form messages. Private; you get each one by email.
  contact: {
    name: "Messages",
    cols: ["Submitted", "First name", "Last name", "Email", "Phone", "Organization", "Contact pref", "Topic", "Message", "Status"],
    row: (d) => [d.topic, String(d.message || "").slice(0, 5000), "New"],
  },
};

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.type === "newsletter") return json(newsletterSignup(d));
    if (d.type === "zelleText") return json(zelleTextReceived(d));
    const tab = TABS[d.type];
    if (!tab) return json({ ok: false, error: "Unknown type" });
    if (d.type === "contact") {
      if (!d.firstName || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(d.email || "") || !d.message) return json({ ok: false, error: "Missing name, email or message" });
    } else if (d.type === "help") {
      if (!d.firstName || (!d.email && !d.phone) || !d.area) return json({ ok: false, error: "Missing name, contact or area" });
    } else if (!d.email || !d.firstName) {
      return json({ ok: false, error: "Missing name or email" });
    }

    const sheet = getTab(tab);
    if (d.type === "money") d.code = newPledgeCode(sheet, d.code);
    // Phone is saved as text (leading ' ) so the sheet keeps it exactly as typed.
    const phone = d.phone ? "'" + String(d.phone) : "";
    const base = [new Date(), d.firstName, d.lastName, d.email, phone, d.organization, d.contactPref];
    sheet.appendRow(base.concat(tab.row(d)).map(clean));
    if (d.newsletter === "Yes") {
      try { addSubscriber(d.firstName, d.lastName, d.email, "Gift Drive form (" + (d.nemo ? "ProjectNEMO gift" : tab.name) + ")"); }
      catch (err) { console.error("Newsletter add failed", err); }
    }

    if (d.type === "contact" || d.type === "help") {
      // Email it to you, and note on the row whether that worked.
      let status;
      try {
        status = "Sent " + fmtTime() + " to " + (d.type === "contact" ? forwardContactMessage(d) : alertHelpRequest(d));
      } catch (err) {
        status = "FAILED: " + String(err && err.message || err);
        console.error("Team email failed", err);
      }
      noteOnLastRow(sheet, "Emailed to you", status);
    } else if (NOTIFY_EMAIL) {
      MailApp.sendEmail(NOTIFY_EMAIL, `New ${tab.name.replace(/s$/, "")}: ${d.firstName} ${d.lastName}`,
        JSON.stringify(d, null, 2));
    }
    let receipt = false;
    if (SEND_RECEIPTS) {
      try { receipt = sendReceipt(d); } catch (err) { console.error("Receipt failed", err); }
    }
    return json({ ok: true, receipt: receipt, code: d.code || "" });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// ===== NEMO NEWSLETTER =====
// Sign-ups go to the private "Newsletter" tab. To take someone off the list,
// change their Status to Unsubscribed.
const NEWSLETTER_TAB = { name: "Newsletter", cols: ["Signed up", "First name", "Last name", "Email", "Source", "Status"] };

function newsletterSignup(d) {
  const email = String(d.email || "").trim();
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: false, error: "Please enter a valid email" };
  const isNew = addSubscriber(d.firstName, d.lastName, email, d.source || "Gift Drive website");
  if (isNew) {
    try { sendNewsletterWelcome(String(d.firstName || "").trim(), email); }
    catch (err) { console.error("Newsletter welcome failed", err); }
  }
  return { ok: true, already: !isNew };
}

// Adds someone to the list. Returns false if they were already on it.
function addSubscriber(first, last, email, source) {
  email = String(email || "").trim();
  const sheet = getTab(NEWSLETTER_TAB);
  const t = readTab(NEWSLETTER_TAB.name);
  const i = t.rows.findIndex((r) => String(t.get(r, "Email")).trim().toLowerCase() === email.toLowerCase());
  if (i >= 0) {
    if (String(t.get(t.rows[i], "Status")).toLowerCase() === "unsubscribed") {
      sheet.getRange(i + 2, t.col("Status") + 1).setValue("Subscribed");
      return true;
    }
    return false;
  }
  sheet.appendRow([new Date(), first || "", last || "", email, source || "", "Subscribed"].map(clean));
  return true;
}

function sendNewsletterWelcome(first, email) {
  const body = `<p>Hi ${h(first || "there")},</p>
    <p>Thanks for joining the ProjectNEMO newsletter! We'll send you updates on the Holiday Gift Drive, wildlife and community stories, and new ways to help. No spam, ever.</p>
    <p>In the meantime, see how the drive is going: ${link(SITE_URL, "giftdrive.projectnemo.org")}</p>
    <p style="color:#666;font-size:13px">Changed your mind? Just reply to this email with "unsubscribe" and we'll take you off the list.</p>`;
  sendToDonor({ to: email, subject: "Welcome to the ProjectNEMO newsletter", htmlBody: emailWrap(body, "general"), name: FROM_NAME, replyTo: replyTo(), kind: "general" });
}

// GET ?progress=1 > totals the website uses for progress bars / "still needed".
// Returns only totals, never names or contact info.
function doGet(e) {
  // ?content=1 > everything on the "Site:" tabs, plus progress, in one call
  if (e && e.parameter && e.parameter.content) {
    return json({ ok: true, content: siteContent(), progress: progress() });
  }
  return json(progress());
}

// Status "Canceled" (or "Cancelled") means skip this row.
const isCancelled = (v) => /^cancel+ed$/i.test(String(v || "").trim());

// ---------- site content (the green "Site:" tabs) ----------
const CONTENT_TABS = {
  settings: "Site: Settings", dates: "Site: Dates", dropoff: "Site: Drop-off times", shifts: "Site: Shifts",
  groups: "Site: Groups", items: "Site: Items", orgs: "Site: Organizations",
  thanks: "Site: Thank You",
};
// Older name of a tab, still read if the tab hasn't been renamed yet.
const OLD_TAB_NAMES = { "Site: Organizations": "Site: Organisations" };
const CACHE_KEY = "site-content-v1";

function siteContent() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(CACHE_KEY);
  if (hit) return JSON.parse(hit);
  const ss = SpreadsheetApp.getActive();
  const out = {};
  Object.keys(CONTENT_TABS).forEach((k) => {
    const sh = ss.getSheetByName(CONTENT_TABS[k]) || ss.getSheetByName(OLD_TAB_NAMES[CONTENT_TABS[k]] || "");
    out[k] = sh && sh.getLastRow() > 0 ? sh.getDataRange().getDisplayValues() : [];
  });
  try {
    out.thanks = withAutoThanks(out.thanks);
  } catch (err) {
    console.error("Auto thank-you list failed: " + err);
  }
  const text = JSON.stringify(out);
  if (text.length < 95000) cache.put(CACHE_KEY, text, 300); // 5 min; cleared on every edit
  return out;
}

// ---------- automatic "Our Crew" thank-you list ----------
// Everyone who ticked "OK to thank by name" and has actually given (money marked
// Received, or items marked Dropped off) is listed on the site automatically.
// Only first name and last initial are shown, never amounts.
// The "Site: Thank You" tab still works for extra names and changes: a row there
// with the same "Name shown" replaces the automatic one, and Level "Hide" removes it.
const THANKS_HEAD = ["Name shown", "Business (optional)", "Level", "Website (optional)", "Logo image link (optional)", "Sponsor (Yes = logo spot)"];

function thanksLevel(total, monthly) {
  if (monthly) return "Monthly";
  if (total >= 500) return "Whale";
  if (total >= 100) return "Shark";
  if (total >= 50) return "Sea Turtle";
  return "Starfish";
}

function shownName(first, last) {
  const f = String(first || "").trim();
  const words = String(last || "").trim().split(/\s+/).filter(Boolean);
  const initial = words.length ? words[words.length - 1].charAt(0).toUpperCase() + "." : "";
  return (f + " " + initial).trim();
}

function autoThanksPeople() {
  const people = {};
  const yes = (v) => /^y/i.test(String(v || "").trim());
  const add = (tab, r, value, monthly) => {
    const first = String(tab.get(r, "First name") || "").trim();
    if (!first || /^anonymous$/i.test(first)) return;
    const name = shownName(first, tab.get(r, "Last name"));
    const email = String(tab.get(r, "Email") || "").trim().toLowerCase();
    const key = email || name.toLowerCase();
    const p = people[key] || (people[key] = { name: name, total: 0, monthly: false, business: "", site: "", sponsor: false });
    p.total += value;
    if (monthly) p.monthly = true;
    if (yes(tab.get(r, "Sponsor"))) {
      p.sponsor = true;
      p.business = String(tab.get(r, "Organization") || "").trim() || p.business;
      p.site = String(tab.get(r, "Business website") || "").trim() || p.site;
    }
  };

  const money = readTab(TABS.money.name);
  money.rows.forEach((r) => {
    if (!yes(money.get(r, "OK to thank by name"))) return;
    const status = String(money.get(r, "Status") || "").trim().toLowerCase();
    if (status !== "received") return;
    const value = Number(String(money.get(r, "Received amount")).replace(/[^0-9.]/g, "")) || Number(money.get(r, "Amount")) || 0;
    add(money, r, value, /\(MONTHLY\)/i.test(String(money.get(r, "Allocation") || "")));
  });

  const items = readTab(TABS.items.name);
  items.rows.forEach((r) => {
    if (!yes(items.get(r, "OK to thank by name"))) return;
    const status = String(items.get(r, "Status") || "").trim().toLowerCase();
    if (!/^(dropped off|received|delivered|picked up)$/.test(status)) return;
    add(items, r, Number(String(items.get(r, "Est. cost")).replace(/[^0-9.]/g, "")) || 0, false);
  });

  return Object.keys(people).map((k) => people[k]);
}

function withAutoThanks(manual) {
  const rows = Array.isArray(manual) && manual.length ? manual.slice(1) : [];
  const taken = {};
  rows.forEach((r) => (taken[String(r[0] || "").trim().toLowerCase()] = true));
  const auto = autoThanksPeople()
    .filter((p) => !taken[p.name.toLowerCase()])
    .map((p) => [p.name, p.sponsor ? p.business : "", thanksLevel(p.total, p.monthly), p.sponsor ? p.site : "", "", p.sponsor ? "Yes" : ""]);
  const shown = rows.filter((r) => String(r[2] || "").trim().toLowerCase() !== "hide");
  return [THANKS_HEAD].concat(shown, auto);
}

// Runs automatically when someone edits the sheet, so changes show on the site right away.
function onEdit() {
  CacheService.getScriptCache().remove(CACHE_KEY);
}

// One value from the Settings tab (falls back to the constant above)
function setting(key, fallback) {
  try {
    const rows = siteContent().settings || [];
    const r = rows.find((x) => String(x[0]).trim() === key);
    return r && String(r[1]).trim() ? String(r[1]).trim() : fallback;
  } catch (_) {
    return fallback;
  }
}

// Donations to ProjectNEMO itself (not the gift drive) are kept out of the drive's totals.
const NEMO_ALLOCATION_PREFIX = "ProjectNEMO:";
const isNemoGift = (allocation) => String(allocation || "").indexOf(NEMO_ALLOCATION_PREFIX) === 0;

function progress() {
  const out = { ok: true, items: {}, money: 0, received: 0, spent: 0, volunteers: 0 };

  const itemSheet = SpreadsheetApp.getActive().getSheetByName(TABS.items.name);
  if (itemSheet && itemSheet.getLastRow() > 1) {
    const jsonCol = TABS.items.cols.indexOf("Items JSON");
    const statusCol = TABS.items.cols.indexOf("Status");
    itemSheet.getRange(2, 1, itemSheet.getLastRow() - 1, TABS.items.cols.length).getValues().forEach((r) => {
      if (isCancelled(r[statusCol])) return;
      try {
        JSON.parse(r[jsonCol] || "[]").forEach((x) => (out.items[x.id] = (out.items[x.id] || 0) + Number(x.qty || 0)));
      } catch (_) {}
    });
  }

  const money = readTab(TABS.money.name);
  money.rows.forEach((r) => {
    const status = String(money.get(r, "Status")).toLowerCase();
    if (isCancelled(status)) return;
    if (isNemoGift(money.get(r, "Allocation"))) return;
    out.money += Number(money.get(r, "Amount")) || 0;
    const got = Number(money.get(r, "Received amount")) || 0;
    out.received += got || (status === "received" ? Number(money.get(r, "Amount")) || 0 : 0);
  });

  const spending = readTab("Spending");
  spending.rows.forEach((r) => (out.spent += Number(spending.get(r, "Amount")) || 0));
  out.money = Math.round(out.money * 100) / 100;
  out.received = Math.round(out.received * 100) / 100;
  out.spent = Math.round(out.spent * 100) / 100;

  const volSheet = SpreadsheetApp.getActive().getSheetByName(TABS.volunteer.name);
  if (volSheet && volSheet.getLastRow() > 1) {
    const sizeCol = TABS.volunteer.cols.indexOf("Group size");
    volSheet.getRange(2, 1, volSheet.getLastRow() - 1, TABS.volunteer.cols.length).getValues()
      .forEach((r) => (out.volunteers += Number(r[sizeCol]) || 1));
  }

  return out;
}

// ---------- receipts ----------
function h(v) {
  return String(v == null ? "" : v).replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
function link(url, text) {
  return `<a href="${h(url)}" style="color:#8f5c1c;font-weight:600">${h(text)}</a>`;
}
function usd(n) {
  return "$" + Number(n || 0).toFixed(2);
}

function sendReceipt(d) {
  if (!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(d.email || "")) return false;
  const paymentLink = setting("paymentLink", PAYMENT_LINK);
  const sheetEmail = setting("contactEmail", CONTACT_EMAIL);
  const contactEmail = /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(sheetEmail) ? sheetEmail : CONTACT_EMAIL;
  const first = h(d.firstName);
  let subject, body;

  if (d.type === "items") {
    const rows = (d.shopping || []).slice(0, 150).map((it) => {
      const term = String(it.name || "").replace(/\(.*?\)/g, "").trim();
      const online = (it.shops || []).filter((k) => SHOPS[k])
        .map((k) => link(SHOPS[k][1] + encodeURIComponent(term), SHOPS[k][0])).join(" &middot; ");
      const nearby = (it.stores || []).slice(0, 5)
        .map((st) => link("https://www.google.com/maps/search/" + encodeURIComponent(st + " near me"), st)).join(" &middot; ");
      return `<tr><td style="padding:8px;border-top:1px solid #e8dcc8;vertical-align:top"><b>${h(it.qty)} &times;</b></td>
        <td style="padding:8px;border-top:1px solid #e8dcc8"><b>${h(it.name)}</b>
        ${it.brand ? `<br><span style="color:#56704e">Suggested: ${h(it.brand)}</span>` : ""}
        ${online ? `<br>Online: ${online}` : ""}${nearby ? `<br>Nearby: ${nearby}` : ""}</td></tr>`;
    }).join("");
    const pickup = String(d.dropoff || "").indexOf("PICKUP") === 0;
    subject = "Thank you for your Gift Drive pledge! Your shopping list";
    body = `<p>Hi ${first},</p>
      <p>Thank you for pledging to buy gifts for the ProjectNEMO Holiday Gift Drive! Here's your shopping list:
      <b>${h(d.itemCount)} items, about ${usd(d.estimatedCost)}</b>.</p>
      <table style="border-collapse:collapse;width:100%;max-width:640px">${rows}</table>
      <p><b>${pickup ? "Pickup" : "Drop-off"}:</b> ${h(d.dropoff)}<br><b>Wrapping:</b> ${h(d.wrap)}</p>
      <p>${pickup ? "We'll be in touch to arrange the pickup." : "We'll email you the drop-off address before your time slot."}
      Please buy new, unused items. When we receive them, we'll email you a thank-you listing what you gave.</p>
      <p style="background:#fff8ee;border:1px solid #d4913b;padding:10px 12px;border-radius:8px">${h(setting("itemDonorNote", ITEM_NOTE))}</p>
      <p style="color:#56704e">${h(setting("taxNote", TAX_NOTE))}</p>`;
  } else if (d.type === "money") {
    const things = (d.allocItems || []).slice(0, 80)
      .map((x) => `<li>${h(x.qty)} &times; ${h(x.label)} (${usd(x.qty * x.cost)})</li>`).join("");
    const paid = d.paidAlready === "Yes";
    const nemo = isNemoGift(d.allocation);
    subject = nemo ? (paid ? "Thank you for supporting ProjectNEMO" : "Your gift to ProjectNEMO")
      : paid ? "Thank you for your Gift Drive donation" : "Thank you for your Gift Drive pledge";
    body = `<p>Hi ${first},</p>
      <p>Thank you for ${paid ? "your" : "donating"} <b>${usd(d.amount)}</b> ${paid ? "gift " : ""}to ${nemo ? "ProjectNEMO" : "the ProjectNEMO Holiday Gift Drive"}.</p>
      ${nemo ? "<p>Your gift supports ProjectNEMO itself. 100% goes to future projects and NEMO initiatives. None of it pays wages or salaries.</p>"
        : `<p><b>Where it goes:</b> ${h(d.allocation)}</p>`}
      ${things ? `<p>Your donation will buy:</p><ul>${things}</ul>` : ""}
      ${paid ? `<p>You told us you've already sent it with Zelle. Your reference code is <b>${h(d.code)}</b>.</p>` : payOptionsHtml(d.amount, d.code, d.firstName + " " + d.lastName, paymentLink)}
      <p style="color:#56704e">${h(setting("taxNote", TAX_NOTE))}</p>
      <p>Once your payment arrives, we'll email you a receipt.</p>`;
  } else if (d.type === "help") {
    subject = "We received your request";
    body = `<p>Hi ${first},</p>
      <p>Thank you for reaching out to the ProjectNEMO Holiday Gift Drive. A volunteer will follow up if we can bring you a care package on our delivery days.</p>
      <p style="background:#fbeae8;padding:10px 12px;border-radius:8px"><b>In an emergency, call 911.</b> For shelter, food or other services, call or text <b>211</b>.
      Mental health crisis: call or text <b>988</b>. We're a volunteer gift drive: we can't provide medical care, emergency help, shelter or money,
      and we can't promise to reach every request.</p>`;
  } else if (d.type === "volunteer") {
    subject = "You're signed up to volunteer";
    body = `<p>Hi ${first},</p>
      <p>Thank you for volunteering with the ProjectNEMO Holiday Gift Drive!</p>
      <p><b>You'll help:</b> ${h(d.roles)}<br><b>Shifts:</b><br>${h(d.shifts).replace(/\n/g, "<br>")}</p>
      ${String(d.serviceHours).indexOf("Yes") === 0 ? "<p><b>Service hours:</b> we'll verify your hours. Bring any form that needs signing.</p>" : ""}
      <p>We'll email the location and details before your first shift. If you can't make it, please let us know at least 48 hours ahead.</p>`;
  } else return false;

  const kind = d.type === "volunteer" ? "volunteer" : (d.type === "money" || d.type === "items") ? "donations" : "general";
  sendToDonor({ to: d.email, subject: subject, htmlBody: emailWrap(body, kind), name: FROM_NAME, replyTo: contactEmail, kind: kind });
  return true;
}

// ---------- help requests ----------
// Emails the request to you (plain text; only goes to your own inbox).
function alertHelpRequest(d) {
  const to = teamEmail();
  if (!to) throw new Error("No email address to send to");
  const lines = [
    `For: ${d.forWho || ""}`, `Area: ${d.area || ""}`,
    `Adults: ${d.adults || "-"}   Kids: ${d.kids || "-"}   Kids' ages: ${d.kidsAges || "-"}`,
    `Needs: ${d.needs || "-"}`, `Notes: ${d.notes || "-"}`, "",
    `Contact: ${d.firstName} ${d.lastName || ""}  ${d.phone || ""}  ${d.email || ""}`, "",
    "Saved on the Help Requests tab of your Gift Drive sheet.",
  ];
  MailApp.sendEmail({ to: to, subject: `Gift Drive help request: ${String(d.area || "").slice(0, 60)}`, body: lines.join("\n"), name: "Gift Drive help requests" });
  return to;
}

// Sends a contact-form message to you. Hitting Reply answers the sender directly.
function forwardContactMessage(d) {
  const to = teamEmail();
  if (!to) throw new Error("No email address to send to");
  const body = [
    `From: ${d.firstName} ${d.lastName || ""} <${d.email}>${d.phone ? "  " + d.phone : ""}`,
    `Topic: ${d.topic || "-"}`, "", String(d.message || "").slice(0, 5000), "",
    "Saved on the Messages tab of your Gift Drive sheet.",
  ].join("\n");
  MailApp.sendEmail({ to: to, subject: `Gift Drive message: ${d.topic || "Contact form"}`, body: body, replyTo: d.email, name: "Gift Drive contact form" });
  return to;
}

// ---------- how to pay ----------
function payOptionsHtml(amount, code, name, paymentLink) {
  const amt = Number(amount || 0).toFixed(2);
  const note = encodeURIComponent(`Gift Drive ${code || ""}`.trim());
  const venmo = setting("venmo", "").replace(/^@/, "");
  const paypal = setting("paypalMe", "").replace(/^.*paypal\.me\//i, "");
  const zelle = setting("zelle", "");
  const opts = [];
  if (/^[A-Za-z0-9_-]{2,40}$/.test(venmo)) opts.push(`<li><b>Venmo:</b> ${link(`https://venmo.com/${venmo}?txn=pay&amount=${amt}&note=${note}`, "@" + venmo)}</li>`);
  if (/^[A-Za-z0-9]{2,40}$/.test(paypal)) opts.push(`<li><b>PayPal:</b> ${link(`https://paypal.me/${paypal}/${amt}`, "paypal.me/" + paypal)} (choose "Friends and Family" if you can)</li>`);
  if (zelle && zelle.length < 80) opts.push(`<li><b>Zelle:</b> ${h(zelle)}</li>`);
  if (ZELLE_QR_URL) opts.push(`<li><b>Zelle:</b> open your bank's app, choose Zelle and scan this code (put your pledge code in the memo):<br><img src="${ZELLE_QR_URL}" alt="Zelle QR code" width="200" style="margin-top:8px"></li>`);
  if (isTrustedPayLink(paymentLink)) opts.push(`<li>${link(paymentLink, setting("paymentLabel", "Pay online"))}</li>`);
  if (!opts.length) return "<p>We'll email you how to send your donation.</p>";
  return `<p><b>How to send ${usd(amount)}:</b></p><ul>${opts.join("")}</ul>
    ${code ? `<p>Your pledge code is <b>${h(code)}</b>. ${h(setting("payNote", "Please put it in the payment note so we can match it to you."))}</p>` : ""}`;
}

// The site makes the code itself (so donors don't wait), and it's kept unless it's already taken.
function newPledgeCode(sheet, wanted) {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  const used = new Set(readTab(sheet.getName()).rows.map((r) => String(r[TABS.money.cols.indexOf("Pledge code")])));
  if (/^GD-[A-HJ-NP-Z2-9]{4}$/.test(String(wanted || "")) && !used.has(wanted)) return wanted;
  let code;
  do {
    code = "GD-" + Array.from({ length: 4 }, () => chars[Math.floor(Math.random() * chars.length)]).join("");
  } while (used.has(code));
  return code;
}

// Reads a tab by its header names: { rows, get(row, header), col(header) }
function readTab(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return { sheet: sh, head: [], rows: [], get: () => "", col: () => -1 };
  const values = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  const head = values[0].map((x) => String(x).trim());
  return {
    sheet: sh, head: head, rows: values.slice(1),
    col: (hd) => head.indexOf(hd),
    get: (r, hd) => (head.indexOf(hd) >= 0 ? r[head.indexOf(hd)] : ""),
  };
}

// ---------- sheet menu: receipts & thank-yous ----------
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Gift Drive")
    .addItem("Send receipts for received money", "sendDonationReceipts")
    .addItem("Send thank-yous for dropped-off items", "sendItemThankYous")
    .addSeparator()
    .addItem("Send me a test email", "sendTestEmail")
    .addToUi();
}

const isEmail = (s) => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(String(s || "").trim());
function fmtDate(d) {
  return Utilities.formatDate(d instanceof Date ? d : new Date(), Session.getScriptTimeZone(), "MMMM d, yyyy");
}
function emailWrap(body, kind) {
  const from = senderFor(kind);
  return `<div style="font-family:Arial,sans-serif;color:#1a3c2a;line-height:1.5">${body}
    <p>Questions? Just reply to this email.</p>
    <table role="presentation" cellpadding="0" cellspacing="0" style="margin:24px 0 0;border-collapse:collapse"><tr>
      <td style="padding:0 14px 0 0;vertical-align:middle"><img src="${SITE_URL}/images/nemo-logo-email-v2.png" width="80" height="96" alt="ProjectNEMO" style="display:block;border:0"></td>
      <td style="vertical-align:middle;border-left:2px solid #d6e2cf;padding-left:14px">Warmly,<br><b>${teamName(kind)}</b><br>
        <span style="color:#56704e;font-size:13px">Nature &middot; Education &middot; Mission &middot; Outreach</span><br>
        <span style="font-size:13px">${link("mailto:" + from, from)}<br>${link(SITE_URL, SITE_URL.replace("https://", ""))}</span></td>
    </tr></table></div>`;
}
// ===== Emails to donors come from donate@projectnemo.org =====
// ===== Which address each email comes from =====
// general   = newsletter, help-request replies, anything else
// donations = pledge confirmations, receipts, thank-yous for items
// volunteer = volunteer sign-up confirmations
const SENDERS = {
  general: "giftdrive@projectnemo.org",
  donations: "donations@projectnemo.org",
  volunteer: "volunteer@projectnemo.org",
};
// How it sends, best first:
// 1. Brevo (brevo.com) if the Script Property BREVO_API_KEY is set, or Resend
//    (resend.com) if RESEND_API_KEY is set. Signed for projectnemo.org (DKIM), so
//    it lands in the inbox and shows the right address.
// 2. A Gmail "Send mail as" alias for that address, if this Gmail account has one.
// 3. Otherwise from this Gmail account, as before (replies still go to inquiry@).
function senderFor(kind) { return SENDERS[kind] || SENDERS.general; }
// The name people see in the From line and the signature, for each address.
const TEAM_NAMES = {
  general: "NEMO Gift Drive Team",
  donations: "NEMO Donations Team",
  volunteer: "NEMO Volunteering Team",
};
function teamName(kind) { return TEAM_NAMES[kind] || TEAM_NAMES.general; }

function gmailHasAlias(addr) {
  try {
    return GmailApp.getAliases().map((a) => a.toLowerCase()).indexOf(addr) >= 0;
  } catch (err) {
    return false;
  }
}

function sendToDonor(o) {
  const from = senderFor(o.kind);
  const name = teamName(o.kind);
  const props = PropertiesService.getScriptProperties();
  const brevo = props.getProperty("BREVO_API_KEY");
  if (brevo) {
    try {
      const res = UrlFetchApp.fetch("https://api.brevo.com/v3/smtp/email", {
        method: "post", contentType: "application/json", muteHttpExceptions: true,
        headers: { "api-key": brevo, accept: "application/json" },
        payload: JSON.stringify({ sender: { name: name, email: from }, to: [{ email: o.to }], subject: o.subject,
          htmlContent: o.htmlBody || undefined, textContent: o.body || undefined, replyTo: { email: from } }),
      });
      if (res.getResponseCode() < 300) return;
      console.error("Brevo refused the email, sending another way: " + res.getContentText().slice(0, 300));
    } catch (err) {
      console.error("Brevo failed, sending another way: " + err);
    }
  }
  const key = props.getProperty("RESEND_API_KEY");
  if (key) {
    try {
      const res = UrlFetchApp.fetch("https://api.resend.com/emails", {
        method: "post", contentType: "application/json", muteHttpExceptions: true,
        headers: { Authorization: "Bearer " + key },
        payload: JSON.stringify({ from: name + " <" + from + ">", to: [o.to], subject: o.subject,
          html: o.htmlBody || undefined, text: o.body || undefined, reply_to: from }),
      });
      if (res.getResponseCode() < 300) return;
      console.error("Resend refused the email, sending another way: " + res.getContentText().slice(0, 300));
    } catch (err) {
      console.error("Resend failed, sending another way: " + err);
    }
  }
  if (gmailHasAlias(from)) {
    GmailApp.sendEmail(o.to, o.subject, o.body || "", { htmlBody: o.htmlBody, name: name, from: from, replyTo: from });
    return;
  }
  MailApp.sendEmail({ to: o.to, subject: o.subject, body: o.body, htmlBody: o.htmlBody, name: name, replyTo: o.replyTo || replyTo() });
}

// Run from the editor to see how each kind of email will be sent right now.
function checkEmailSetup() {
  const props = PropertiesService.getScriptProperties();
  const via = props.getProperty("BREVO_API_KEY") ? "Brevo" : props.getProperty("RESEND_API_KEY") ? "Resend" : "";
  Object.keys(SENDERS).forEach((k) => {
    const a = SENDERS[k];
    console.log(k + " (" + a + "): " + (via ? via : gmailHasAlias(a) ? "Gmail alias" : "NOT SET UP, sends from " + Session.getEffectiveUser().getEmail()));
  });
}

// Run from the editor to email yourself one test from each address.
function sendTestFromEachAddress() {
  const me = Session.getEffectiveUser().getEmail();
  Object.keys(SENDERS).forEach((k) => sendToDonor({ to: me, kind: k, subject: "Test from " + SENDERS[k],
    htmlBody: emailWrap("<p>This is a test of the " + k + " sender. Check the From address and that it isn't in spam.</p>", k) }));
  console.log("Sent 3 tests to " + me);
}

function replyTo() {
  const e = setting("contactEmail", CONTACT_EMAIL);
  return isEmail(e) ? e : CONTACT_EMAIL;
}

// Emails a receipt for every row marked Received (or with a Received amount)
// that hasn't had one yet, then fills in Receipt no. and Receipt sent.
function sendDonationReceipts() { return sendReceiptsNow(true); }

// interactive = run from the sheet menu (asks first); false = automatic (no pop-ups).
function sendReceiptsNow(interactive) {
  const ui = interactive ? SpreadsheetApp.getUi() : null;
  const say = (m) => (ui ? ui.alert(m) : console.log(m));
  const t = readTab(TABS.money.name);
  const need = ["Email", "Amount", "Status", "Received amount", "Received on", "Method", "Receipt no.", "Receipt sent"];
  const missing = need.filter((x) => t.col(x) < 0);
  if (!t.rows.length) return say("No donations yet.");
  if (missing.length) return say("These columns are missing from Money Pledges: " + missing.join(", "));

  let next = 1 + Math.max(0, ...t.rows.map((r) => Number(String(t.get(r, "Receipt no.")).replace(RECEIPT_PREFIX, "")) || 0));
  const todo = [];
  t.rows.forEach((r, i) => {
    const status = String(t.get(r, "Status")).toLowerCase();
    const got = Number(t.get(r, "Received amount")) || 0;
    if (isCancelled(status) || t.get(r, "Receipt sent")) return;
    if (status !== "received" && !got) return;
    todo.push({ r, row: i + 2, amount: got || Number(t.get(r, "Amount")) || 0 });
  });
  if (!todo.length) return ui ? say("Nothing to send. Mark a donation's Status as Received (or fill in Received amount) first.") : 0;
  const noEmail = todo.filter((x) => !isEmail(t.get(x.r, "Email"))).length;
  if (ui) {
    const ok = ui.alert(`Send ${todo.length - noEmail} receipt(s)?` + (noEmail ? ` (${noEmail} skipped: no valid email)` : ""), ui.ButtonSet.YES_NO);
    if (ok !== ui.Button.YES) return;
  }
  if (MailApp.getRemainingDailyQuota() < todo.length) return say("Not enough email quota left today. Try again tomorrow.");

  const tax = setting("taxNote", TAX_NOTE);
  let sent = 0;
  todo.forEach((x) => {
    const email = String(t.get(x.r, "Email")).trim();
    if (!isEmail(email) || !(x.amount > 0)) return;
    const on = t.get(x.r, "Received on") instanceof Date ? t.get(x.r, "Received on") : new Date();
    const no = RECEIPT_PREFIX + String(next++).padStart(4, "0");
    const name = `${t.get(x.r, "First name")} ${t.get(x.r, "Last name")}`.trim();
    const method = t.get(x.r, "Method") || "&mdash;";
    const cell = (label, v) => `<tr><td style="padding:6px 12px 6px 0;color:#56704e">${label}</td><td style="padding:6px 0"><b>${h(v)}</b></td></tr>`;
    const alloc = String(t.get(x.r, "Allocation") || "Wherever needed most");
    const goesTo = isNemoGift(alloc) ? "future ProjectNEMO projects and initiatives (100% of it, never wages or salaries)"
      : /^wherever/i.test(alloc) ? "wherever it's needed most across the Holiday Gift Drive" : alloc.replace(/\s*\|\s*/g, "; ");
    const body = `<p>Hi ${h(t.get(x.r, "First name"))},</p>
      <p>Thank you for your ${usd(x.amount)} donation to ${isNemoGift(alloc) ? "ProjectNEMO" : "the ProjectNEMO Holiday Gift Drive"}! We've received it, and it will be going toward ${h(goesTo)}.</p>
      <p>We'll make sure to keep you updated on where it goes.</p>
      <table style="border-collapse:collapse">${cell("Receipt no.", no)}${cell("Date received", fmtDate(on))}${cell("Amount", usd(x.amount))}
        ${cell("Payment method", method)}${cell("Donor", name)}${cell("Designated for", t.get(x.r, "Allocation") || "Wherever needed most")}
        ${cell("Pledge code", t.get(x.r, "Pledge code") || "&mdash;")}</table>
      <p>No goods or services were given in exchange for this donation.</p>
      <p style="color:#56704e">${h(tax)}</p>
      <p>Please keep this email as your receipt. After the drive, we'll share what we bought and where it all went.</p>`;
    sendToDonor({ to: email, subject: `Receipt ${no}: your Gift Drive donation`, htmlBody: emailWrap(body, "donations"), name: FROM_NAME, replyTo: replyTo(), kind: "donations" });
    const sh = t.sheet;
    sh.getRange(x.row, t.col("Status") + 1).setValue("Received");
    sh.getRange(x.row, t.col("Received amount") + 1).setValue(x.amount);
    sh.getRange(x.row, t.col("Received on") + 1).setValue(on);
    sh.getRange(x.row, t.col("Receipt no.") + 1).setValue(no);
    sh.getRange(x.row, t.col("Receipt sent") + 1).setValue(new Date());
    sent++;
  });
  if (ui) ui.alert(`Sent ${sent} receipt(s).`);
  return sent;
}

// Emails a thank-you for every item pledge marked "Dropped off" that hasn't had one yet.
function sendItemThankYous() { return sendItemThankYousNow(true); }

// interactive = from the sheet menu (asks first); false = automatic, every 10 minutes.
function sendItemThankYousNow(interactive) {
  const ui = interactive ? SpreadsheetApp.getUi() : null;
  const say = (m) => (ui ? ui.alert(m) : console.log(m));
  const t = readTab(TABS.items.name);
  const missing = ["Email", "Items", "Status", "Dropped off on", "Thank-you sent"].filter((x) => t.col(x) < 0);
  if (!t.rows.length) return say("No item pledges yet.");
  if (missing.length) return say("These columns are missing from Item Donations: " + missing.join(", "));
  const todo = [];
  t.rows.forEach((r, i) => {
    if (String(t.get(r, "Status")).toLowerCase() !== "dropped off" || t.get(r, "Thank-you sent")) return;
    if (isEmail(t.get(r, "Email"))) todo.push({ r, row: i + 2 });
  });
  if (!todo.length) return ui ? say('Nothing to send. Set an item pledge\'s Status to "Dropped off" first.') : 0;
  if (ui && ui.alert(`Send ${todo.length} thank-you email(s)?`, ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  const tax = setting("taxNote", TAX_NOTE);
  todo.forEach((x) => {
    const on = t.get(x.r, "Dropped off on") instanceof Date ? t.get(x.r, "Dropped off on") : new Date();
    const items = h(t.get(x.r, "Items")).replace(/\n/g, "<br>");
    const body = `<p>Hi ${h(t.get(x.r, "First name"))},</p>
      <p>Thank you! We received your gifts for the ProjectNEMO Holiday Gift Drive on ${fmtDate(on)}, and they'll be going straight into care packages for people in our community.</p>
      <p><b>You gave:</b><br>${items}</p>
      <p>No goods or services were given in exchange for this donation.</p>
      <p style="color:#56704e">${h(tax)}</p>
      <p>Please keep this email for your records. After the drive, we'll share where everything went.</p>`;
    sendToDonor({ to: String(t.get(x.r, "Email")).trim(), subject: "Thank you: we received your gifts", htmlBody: emailWrap(body, "donations"), name: FROM_NAME, replyTo: replyTo(), kind: "donations" });
    t.sheet.getRange(x.row, t.col("Dropped off on") + 1).setValue(on);
    t.sheet.getRange(x.row, t.col("Thank-you sent") + 1).setValue(new Date());
  });
  if (ui) ui.alert(`Sent ${todo.length} thank-you email(s).`);
  return todo.length;
}

// Where contact-form messages and help requests go: the address set at the top,
// or the one saved when you last ran "Send me a test email" from the Gift Drive menu.
function teamEmail() {
  if (HELP_ALERT_EMAIL || NOTIFY_EMAIL) return HELP_ALERT_EMAIL || NOTIFY_EMAIL;
  const saved = PropertiesService.getScriptProperties().getProperty("TEAM_EMAIL");
  if (saved) return saved;
  try { return Session.getEffectiveUser().getEmail(); } catch (err) {
    throw new Error('No team email yet. In the sheet, run Gift Drive > "Send me a test email" once and approve the permission.');
  }
}

// ===== AUTOMATIC ZELLE MATCHING (Bank of America alerts in your Gmail) =====
// Run setupZelleMatching once from the editor. Every 10 minutes it reads new
// "you received money with Zelle" alerts, matches each payment to its form
// (pledge code, then email in the memo, then name + amount), marks it Received
// and emails the receipt. A payment with no form gets its own row. Every alert
// it reads is listed on the "Zelle Log" tab.
// It also emails the receipt for any Money Pledges row you mark Received yourself.
const ZELLE_ALERT_QUERY = 'from:bankofamerica.com zelle newer_than:30d';

function setupZelleMatching() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === "checkZellePayments")
    .forEach((t) => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("checkZellePayments").timeBased().everyMinutes(10).create();
  const n = checkZellePayments();
  console.log("Zelle matching is on and checks every 10 minutes. Alerts read just now: " + n);
}

function stopZelleMatching() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === "checkZellePayments")
    .forEach((t) => ScriptApp.deleteTrigger(t));
  console.log("Zelle matching is off.");
}

function checkZellePayments() {
  const props = PropertiesService.getScriptProperties();
  const done = new Set(JSON.parse(props.getProperty("ZELLE_DONE") || "[]"));
  const fresh = [];
  GmailApp.search(ZELLE_ALERT_QUERY, 0, 50).forEach((th) =>
    th.getMessages().forEach((m) => { if (!done.has(m.getId())) fresh.push(m); }));
  if (!fresh.length) {
    // Rows you marked Received / Dropped off by hand still get their email automatically.
    sendReceiptsNow(false);
    try { sendItemThankYousNow(false); } catch (err) { console.error("Item thank-yous failed", err); }
    return 0;
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const log = getTab({ name: "Zelle Log", cols: ["Checked", "Alert date", "Subject", "From (Zelle name)", "Amount", "Memo", "Result"] });
    fresh.forEach((m) => {
      const p = parseZelleAlert(m);
      let result;
      try {
        result = p ? recordZellePayment(p) : "Skipped: not a payment you received";
      } catch (err) {
        result = "ERROR: " + String(err && err.message || err);
      }
      log.appendRow([new Date(), m.getDate(), m.getSubject(), p ? p.name : "", p ? p.amount : "", p ? p.memo : "", result].map(clean));
      done.add(m.getId());
    });
    props.setProperty("ZELLE_DONE", JSON.stringify([...done].slice(-800)));
    sendReceiptsNow(false);
    try { sendItemThankYousNow(false); } catch (err) { console.error("Item thank-yous failed", err); }
  } finally {
    lock.releaseLock();
  }
  return fresh.length;
}

// Pulls the sender, amount and memo out of a "you received money" alert.
function parseZelleAlert(m) {
  const text = m.getPlainBody() || m.getBody().replace(/<[^>]+>/g, " ");
  return parseZelleText(m.getSubject() || "", text, m.getDate(), true);
}

// Works for both alert emails and text messages. Texts don't always say "Zelle".
function parseZelleText(subject, text, date, needZelle) {
  text = String(text || "").replace(/\u00a0/g, " ");
  const all = subject + "\n" + text;
  if (needZelle && !/zelle/i.test(all)) return null;
  if (!/(sent you|you received|you've received|you have received|received \$|deposited|money is waiting)/i.test(all)) return null;
  if (/\byou sent\b|payment (to|was sent to)\b/i.test(subject + "\n" + (needZelle ? "" : text))) return null;
  const amt = all.match(/\$\s?([\d,]+(?:\.\d{2})?)/);
  if (!amt) return null;
  const amount = Number(amt[1].replace(/,/g, ""));
  const nameRx = [
    /([A-Za-z][A-Za-z.'\- ]{1,60}?) sent you \$/,
    /received \$\s?[\d,]+(?:\.\d{2})?(?: with Zelle(?:\u00ae)?)? from ([A-Za-z][A-Za-z.'\- ]{1,60}?)\s*(?:\n|$|\.|,| on | via | with | to )/i,
    /\bfrom:?\s+([A-Z][A-Za-z.'\- ]{1,60}?)\s*(?:\n|$|\.|,| on | via | with )/,
    /\bsender:?\s*([A-Za-z][A-Za-z.'\- ]{1,60})/i,
  ];
  let name = "";
  for (const rx of nameRx) {
    const x = all.match(rx);
    if (x && !/bank of america|zelle/i.test(x[1])) { name = x[1].replace(/[\s.,]+$/, "").trim(); break; }
  }
  const memoM = text.match(/\b(?:memo|message|note)\s*[:\-]?\s*\n?\s*([^\n]{1,200})/i);
  const memo = memoM ? memoM[1].trim() : "";
  return { amount: amount, name: name, memo: memo, text: all, date: date || new Date() };
}

// ===== ZELLE TEXT MESSAGES (iPhone Shortcut) =====
// Bank of America sends Zelle alerts by text, so an iPhone Shortcut forwards each
// one here. Run setupZelleTexts once from the editor: it shows the secret key to
// paste into the Shortcut. Run it again any time to make a new key (the old one stops working).
function setupZelleTexts() {
  const key = Utilities.getUuid().replace(/-/g, "");
  PropertiesService.getScriptProperties().setProperty("ZELLE_TEXT_KEY", key);
  console.log("Your Shortcut key (keep it private): " + key);
}

function zelleTextReceived(d) {
  const key = PropertiesService.getScriptProperties().getProperty("ZELLE_TEXT_KEY");
  if (!key || String(d.key || "") !== key) return { ok: false, error: "Wrong key" };
  const text = String(d.text || "").slice(0, 2000);
  if (!text.trim()) return { ok: false, error: "No text" };
  const props = PropertiesService.getScriptProperties();
  const id = "sms:" + Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text));
  const done = new Set(JSON.parse(props.getProperty("ZELLE_DONE") || "[]"));
  if (done.has(id)) return { ok: true, result: "Already recorded" };
  const p = parseZelleText("", text, new Date(), false);
  let result;
  try {
    result = p ? recordZellePayment(p) : "Skipped: not a payment you received";
  } catch (err) {
    result = "ERROR: " + String(err && err.message || err);
  }
  const log = getTab({ name: "Zelle Log", cols: ["Checked", "Alert date", "Subject", "From (Zelle name)", "Amount", "Memo", "Result"] });
  log.appendRow([new Date(), new Date(), "Text: " + text.slice(0, 200), p ? p.name : "", p ? p.amount : "", p ? p.memo : "", result].map(clean));
  done.add(id);
  props.setProperty("ZELLE_DONE", JSON.stringify([...done].slice(-800)));
  try { sendReceiptsNow(false); } catch (err) { console.error("Receipts failed", err); }
  return { ok: true, result: result };
}

function recordZellePayment(p) {
  const t = readTab(TABS.money.name);
  const sheet = t.sheet || getTab(TABS.money);
  const open = t.rows.map((r, i) => ({ r: r, row: i + 2 })).filter((x) => {
    const st = String(t.get(x.r, "Status")).toLowerCase();
    return st !== "received" && !isCancelled(st) && !t.get(x.r, "Received amount");
  });
  const norm = (v) => String(v || "").toLowerCase().replace(/[^a-z ]/g, "").replace(/\s+/g, " ").trim();
  const newest = (list) => list.length ? list[list.length - 1] : null;
  const code = (p.memo + " " + p.text).toUpperCase().match(/GD-[A-Z0-9]{4}/);
  const email = ((p.memo + " " + p.text).match(/[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}/g) || [])
    .filter((e) => !/bankofamerica|zellepay|zelle\.com|example/i.test(e))[0] || "";
  let hit = null, how = "";
  if (code) { hit = open.find((x) => String(t.get(x.r, "Pledge code")).toUpperCase() === code[0]); how = "pledge code " + code[0]; }
  if (!hit && email) { hit = newest(open.filter((x) => String(t.get(x.r, "Email")).toLowerCase() === email.toLowerCase())); how = "email in the memo"; }
  if (!hit && p.name) {
    hit = newest(open.filter((x) => norm(t.get(x.r, "First name") + " " + t.get(x.r, "Last name")) === norm(p.name)
      && Math.abs((Number(t.get(x.r, "Amount")) || 0) - p.amount) < 0.01));
    how = "name and amount";
  }
  if (hit) {
    sheet.getRange(hit.row, t.col("Status") + 1).setValue("Received");
    sheet.getRange(hit.row, t.col("Received amount") + 1).setValue(p.amount);
    sheet.getRange(hit.row, t.col("Received on") + 1).setValue(p.date);
    sheet.getRange(hit.row, t.col("Method") + 1).setValue("Zelle");
    return "Matched by " + how + " (Money Pledges row " + hit.row + ")";
  }
  // No open form: add the payment so it still counts and can be thanked.
  const title = (w) => w.toLowerCase().replace(/\b[a-z]/g, (c) => c.toUpperCase());
  const parts = (p.name || "Unknown").trim().split(/\s+/);
  // A second payment with an already-paid pledge code: reuse that donor's name and email.
  const prev = code ? t.rows.find((r) => String(t.get(r, "Pledge code")).toUpperCase() === code[0]) : null;
  const first = prev ? t.get(prev, "First name") : title(parts[0]);
  const last = prev ? t.get(prev, "Last name") : title(parts.slice(1).join(" "));
  const mail = email || (prev ? t.get(prev, "Email") : "");
  const note = prev ? "Another Zelle payment for " + code[0] : "Zelle payment with no form";
  const row = [new Date(), first, last, mail, "", "", "",
    p.amount, prev ? t.get(prev, "Allocation") : "Wherever needed most", note + (p.memo ? " (memo: " + p.memo + ")" : ""), "Received",
    newPledgeCode(sheet), p.amount, p.date, "Zelle", "", "", "No"];
  sheet.appendRow(row.map(clean));
  return prev ? "Extra payment for " + code[0] + ", added as a new row" : "No matching form, so a new row was added" + (mail ? "" : " (no email in the memo, so no receipt)");
}

// ===== AUTOMATIC CARD PAYMENTS (Stripe) =====
// Run setupStripeSync once from the editor. Every 5 minutes it asks Stripe for new
// paid card donations, matches each one to its form (pledge code, then email, then
// name + amount), marks it Received and sets Method to "Card (Stripe)". A payment
// with no form gets its own row. Stripe already emails the card receipt, so the
// Sheet never sends a second one. Every payment it reads is listed on "Stripe Log".
// Needs a restricted Stripe key with "Checkout Sessions: Read", saved as the script
// property STRIPE_SECRET_KEY (Project Settings > Script Properties). Never put it in this file.
function setupStripeSync() {
  stopStripeSync();
  ScriptApp.newTrigger("checkStripePayments").timeBased().everyMinutes(5).create();
  const n = checkStripePayments();
  console.log("Stripe sync is on and checks every 5 minutes. New payments just now: " + n);
}

function stopStripeSync() {
  ScriptApp.getProjectTriggers()
    .filter((t) => t.getHandlerFunction() === "checkStripePayments")
    .forEach((t) => ScriptApp.deleteTrigger(t));
}

function checkStripePayments() {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty("STRIPE_SECRET_KEY");
  if (!key) { console.log("No STRIPE_SECRET_KEY script property yet."); return 0; }
  const done = new Set(JSON.parse(props.getProperty("STRIPE_DONE") || "[]"));
  const since = Math.floor(Date.now() / 1000) - 30 * 24 * 3600;
  const res = UrlFetchApp.fetch("https://api.stripe.com/v1/checkout/sessions?status=complete&limit=100&created[gte]=" + since, {
    headers: { Authorization: "Bearer " + key }, muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) throw new Error("Stripe said " + res.getResponseCode() + ": " + res.getContentText().slice(0, 300));
  // Oldest first, and only paid ones (bank payments show up once they clear).
  const fresh = (JSON.parse(res.getContentText()).data || [])
    .filter((x) => x.payment_status === "paid" && !done.has(x.id))
    .sort((a, b) => a.created - b.created);
  if (!fresh.length) return 0;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const log = getTab({ name: "Stripe Log", cols: ["Checked", "Paid on", "Name", "Email", "Amount", "Pledge code", "OK to thank by name", "Result"] });
    fresh.forEach((x) => {
      const p = stripePayment(x);
      let result;
      try { result = recordCardPayment(p); } catch (err) { result = "ERROR: " + String(err && err.message || err); }
      log.appendRow([new Date(), p.date, p.name, p.email, p.amount, p.code, p.thank, result].map(clean));
      done.add(x.id);
    });
    props.setProperty("STRIPE_DONE", JSON.stringify([...done].slice(-800)));
    CacheService.getScriptCache().remove(CACHE_KEY); // so Our Crew updates right away
  } finally {
    lock.releaseLock();
  }
  return fresh.length;
}

// The parts of a Stripe Checkout Session we use.
function stripePayment(x) {
  const cd = x.customer_details || {};
  const ask = (x.custom_fields || []).find((f) => /thank/i.test((f.label && f.label.custom) || f.key || ""));
  const said = ask ? String((ask.text && ask.text.value) || (ask.dropdown && ask.dropdown.value) || "") : "";
  return {
    amount: (x.amount_total || 0) / 100,
    date: new Date(x.created * 1000),
    name: String(cd.name || "").trim(),
    email: String(cd.email || x.customer_email || "").trim(),
    code: /^GD-[A-Z0-9]{4}$/i.test(x.client_reference_id || "") ? x.client_reference_id.toUpperCase() : "",
    thank: /^\s*y/i.test(said) ? "Yes" : said ? "No" : "",
  };
}

function recordCardPayment(p) {
  const t = readTab(TABS.money.name);
  const sheet = t.sheet || getTab(TABS.money);
  const open = t.rows.map((r, i) => ({ r: r, row: i + 2 })).filter((x) => {
    const st = String(t.get(x.r, "Status")).toLowerCase();
    return st !== "received" && !isCancelled(st) && !t.get(x.r, "Received amount");
  });
  const norm = (v) => String(v || "").toLowerCase().replace(/[^a-z ]/g, "").replace(/\s+/g, " ").trim();
  const newest = (list) => list.length ? list[list.length - 1] : null;
  // A donor who covered the card fee pays a bit more than they pledged.
  const sameAmount = (pledged) => [pledged, coverFeeDollars(pledged)].some((a) => Math.abs(a - p.amount) < 0.01);
  // Already entered by hand (same email, card, amount)? Leave it alone.
  const typed = t.rows.findIndex((r) => /stripe|card/i.test(String(t.get(r, "Method")))
    && p.email && String(t.get(r, "Email")).trim().toLowerCase() === p.email.toLowerCase()
    && Math.abs((Number(String(t.get(r, "Received amount")).replace(/[$,]/g, "")) || 0) - p.amount) < 0.01);
  if (typed >= 0) return "Already in Money Pledges (row " + (typed + 2) + ")";
  let hit = null, how = "";
  if (p.code) { hit = open.find((x) => String(t.get(x.r, "Pledge code")).toUpperCase() === p.code); how = "pledge code " + p.code; }
  if (!hit && p.email) { hit = newest(open.filter((x) => String(t.get(x.r, "Email")).trim().toLowerCase() === p.email.toLowerCase())); how = "email"; }
  if (!hit && p.name) {
    const nm = norm(p.name).replace(/^(mr|mrs|ms|miss|dr) /, "");
    hit = newest(open.filter((x) => norm(t.get(x.r, "First name") + " " + t.get(x.r, "Last name")) === nm
      && sameAmount(Number(t.get(x.r, "Amount")) || 0)));
    how = "name and amount";
  }
  if (hit) {
    const set = (h, v) => sheet.getRange(hit.row, t.col(h) + 1).setValue(v);
    set("Status", "Received");
    set("Received amount", p.amount);
    set("Received on", p.date);
    set("Method", "Card (Stripe)");
    if (!t.get(hit.r, "Receipt sent")) set("Receipt sent", "Stripe");
    if (p.thank === "Yes") set("OK to thank by name", "Yes");
    return "Matched by " + how + " (Money Pledges row " + hit.row + ")";
  }
  // No open form: add the payment so it still counts and can be thanked.
  const parts = (p.name || "Unknown").replace(/^(mr|mrs|ms|miss|dr)\.?\s+/i, "").trim().split(/\s+/);
  const row = [new Date(), parts[0], parts.length > 1 ? parts[parts.length - 1] : "", p.email, "", "", "",
    p.amount, "Wherever needed most", "Card payment with no form", "Received",
    newPledgeCode(sheet, p.code), p.amount, p.date, "Card (Stripe)", "", "Stripe", p.thank || "No"];
  sheet.appendRow(row.map(clean));
  return "No matching form, so a new row was added";
}

// What a donor pays to cover Stripe's 2.9% + 30c. Same math as the website.
function coverFeeDollars(d) { return Math.ceil((Math.round(d * 100) + 30) / (1 - 0.029)) / 100; }

// Payment links are only shown for well-known payment sites.
function isTrustedPayLink(u) {
  return /^https:\/\/([a-z0-9-]+\.)*(zeffy\.com|paypal\.com|paypal\.me|venmo\.com|givebutter\.com|gofundme\.com|donorbox\.org|givelively\.org|square\.link|squareup\.com|stripe\.com)(\/|$)/i.test(String(u || ""));
}

// Writes `value` into the named column of the newest row (adds the column if needed).
function noteOnLastRow(sheet, header, value) {
  const width = sheet.getLastColumn();
  const heads = sheet.getRange(1, 1, 1, width).getValues()[0].map(String);
  let col = heads.indexOf(header) + 1;
  if (!col) {
    col = width + 1;
    sheet.getRange(1, col).setValue(header).setFontWeight("bold");
  }
  sheet.getRange(sheet.getLastRow(), col).setValue(clean(value));
}
function fmtTime() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "MMM d, h:mm a");
}

// Gift Drive menu > "Send me a test email": checks that the script can email you.
function sendTestEmail() {
  const ui = SpreadsheetApp.getUi();
  const to = HELP_ALERT_EMAIL || NOTIFY_EMAIL || Session.getEffectiveUser().getEmail();
  // Remember it, so the website can forward messages without asking Google again.
  PropertiesService.getScriptProperties().setProperty("TEAM_EMAIL", to);
  try {
    MailApp.sendEmail({ to: to, subject: "Gift Drive test email " + fmtTime(), body: "If you can read this, the Gift Drive sheet can email you. Contact-form messages and help requests will arrive the same way.", name: "Gift Drive contact form" });
    ui.alert("Test email sent", "Sent to " + to + ".\n\nIt can take a minute. If it's not in your Inbox, check Spam and All Mail, and search Gmail for \"Gift Drive test email\". Mail you send to yourself sometimes skips the Inbox.\n\nEmails left today: " + MailApp.getRemainingDailyQuota(), ui.ButtonSet.OK);
  } catch (err) {
    ui.alert("Couldn't send", String(err && err.message || err) + "\n\nIf it mentions permission, run this again and approve the email permission.", ui.ButtonSet.OK);
  }
}

function getTab(tab) {
  const ss = SpreadsheetApp.getActive();
  let sheet = ss.getSheetByName(tab.name);
  if (!sheet) {
    sheet = ss.insertSheet(tab.name);
    sheet.appendRow(tab.cols);
    sheet.getRange(1, 1, 1, tab.cols.length).setFontWeight("bold");
    sheet.setFrozenRows(1);
    sheet.getRange("E2:E").setNumberFormat("@"); // phone column as plain text
  }
  return sheet;
}

// Stop spreadsheet formula injection (values starting with = + - @)
function clean(v) {
  if (typeof v === "string" && /^[=+\-@]/.test(v)) return "'" + v;
  return v === undefined ? "" : v;
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
