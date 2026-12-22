/*
 * QTP Email Signature - Outlook event-based add-in (Microsoft Graph version)
 *
 * On new emails, replies and forwards:
 *   1. Signs in silently as the current Outlook user (nested app authentication).
 *   2. Reads ONLY that user's own profile from Entra ID via Microsoft Graph (User.Read),
 *      including their region code (an on-premises extension attribute synced from AD).
 *   3. Builds the QTP signature in that region's language, with its banner.
 *      No region = plain English signature with no banner.
 *   4. Turns off the user's own Outlook signature and stamps X-QTP-Signature.
 *
 * Nothing about staff is stored in this file. If anything fails, the add-in does
 * nothing and the Exchange transport rule adds the signature as before.
 *
 * Settings (IDs, logo, regions, languages, banners, debug) are in build/config.js.
 * GitHub Actions builds this file plus Microsoft MSAL into launchevent.js.
 */

import { createNestablePublicClientApplication } from "@azure/msal-browser";

/* global Office, QTP_CONFIG */

var CONFIG = (typeof QTP_CONFIG !== "undefined" && QTP_CONFIG) || {};
var DEBUG = !!CONFIG.debug;
var ALLOWED_DOMAIN = "@qtponline.com";
var SIGNATURE_HEADER = "X-QTP-Signature";
var GRAPH_URL =
  "https://graph.microsoft.com/v1.0/me?$select=givenName,surname,displayName,jobTitle,businessPhones,mobilePhone,faxNumber,mail,onPremisesExtensionAttributes";

// Fallback wording if config.js has no language section
var DEFAULT_LANGUAGE = {
  greeting: "Best Regards,",
  labels: { email: "Email:", ext: "Ext.:", tel: "Tel:", mob: "Mob:" },
  website: "https://www.qtponline.com/",
  websiteText: "qtponline.com",
  banner: null,
  disclaimer:
    "This email and any attachments are for authorised use by the intended recipient(s) only. It may contain proprietary material, confidential information and/or be subject to legal privilege. It should not be copied, disclosed to, retained or used by any other party. If you are not an intended recipient then please promptly delete this email and any attachments and all copies, and inform the sender. Thank you.<br>" +
    "Original equipment manufacturer names and part numbers are quoted for reference purposes only and are not intended to infer that our replacement parts are used as original equipment. Please consider the environment before printing this email."
};

// ---------------------------------------------------------------------------
// Logging (only when debug is on)
// ---------------------------------------------------------------------------
function log(text, extra) {
  if (!DEBUG) return;
  if (extra !== undefined) console.log("QTP Signature: " + text, extra);
  else console.log("QTP Signature: " + text);
}

function note(item, text, always) {
  if ((!DEBUG && !always) || !item) return;
  try {
    item.notificationMessages.replaceAsync("qtpDebug", {
      type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
      message: ("QTP Signature: " + text).substring(0, 150),
      icon: "Icon.16x16",
      persistent: false
    });
  } catch (e) {}
}

// ---------------------------------------------------------------------------
// Sign-in and Graph lookup
// ---------------------------------------------------------------------------
var pcaPromise = null;

function getPca() {
  if (!pcaPromise) {
    pcaPromise = createNestablePublicClientApplication({
      auth: {
        clientId: CONFIG.clientId,
        authority: "https://login.microsoftonline.com/" + CONFIG.tenantId
      }
    }).catch(function (e) {
      pcaPromise = null; // allow a retry next time
      throw e;
    });
  }
  return pcaPromise;
}

async function getAccessToken(email) {
  var pca = await getPca();
  var request = { scopes: ["User.Read"] };

  var account = pca.getActiveAccount() || (pca.getAllAccounts() || [])[0];
  if (account) request.account = account;

  try {
    var result = await pca.acquireTokenSilent(request);
    return result.accessToken;
  } catch (e) {
    log("acquireTokenSilent failed, trying ssoSilent", e);
    var sso = await pca.ssoSilent({ scopes: ["User.Read"], loginHint: email });
    if (sso.account) pca.setActiveAccount(sso.account);
    return sso.accessToken;
  }
}

async function getProfile(email) {
  var token = await getAccessToken(email);
  var response = await fetch(GRAPH_URL, {
    headers: { Authorization: "Bearer " + token }
  });
  if (!response.ok) throw new Error("Graph returned " + response.status);
  return response.json();
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------
function esc(value) {
  return String(value || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function clean(value) {
  return String(value || "").trim();
}

function row(content, style) {
  return '<tr><td style="font-size:12pt;' + (style || "") + '">' + content + "</td></tr>";
}

// Only allow http(s) links and images from config
function safeUrl(url) {
  var u = clean(url);
  return /^https?:\/\//i.test(u) ? u : "";
}

// ---------------------------------------------------------------------------
// Region and language
// ---------------------------------------------------------------------------
function getRegionCode(g) {
  var attrName = CONFIG.regionAttribute || "extensionAttribute1";
  var attrs = g.onPremisesExtensionAttributes || {};
  var code = clean(attrs[attrName]).toUpperCase();
  var regions = CONFIG.regions || {};
  if (code && regions[code]) return code;
  if (code) log("unknown region code '" + code + "', using plain English signature");
  return ""; // no region: plain English signature, never a banner
}

function isActive(x) {
  if (!x) return false;
  var today = new Date().toISOString().slice(0, 10);
  if (x.from && today < x.from) return false;
  if (x.to && today > x.to) return false;
  return true;
}

function bannerIsActive(b) {
  if (!b || !safeUrl(b.image)) return false;
  var today = new Date().toISOString().slice(0, 10);
  if (b.from && today < b.from) return false;
  if (b.to && today > b.to) return false;
  return true;
}

function resolveStyle(regionCode, languageOverride) {
  var regions = CONFIG.regions || {};
  var languages = CONFIG.languages || {};
  var region = (regionCode && regions[regionCode]) || {};
  var langCode = clean(region.language) || "en";
  // Ribbon button: the user picked a language for this email
  if (languageOverride && languages[languageOverride]) langCode = languageOverride;
  var lang = languages[langCode] || languages.en || DEFAULT_LANGUAGE;

  var labels = lang.labels || DEFAULT_LANGUAGE.labels;
  var banner = null;
  if (regionCode) {
    // Only people with a region get promotional banners
    if (bannerIsActive(region.banner)) banner = region.banner;
    else if (bannerIsActive(lang.banner)) banner = lang.banner;
  }

  return {
    region: regionCode || "none",
    language: langCode,
    greeting: lang.greeting || DEFAULT_LANGUAGE.greeting,
    labels: {
      email: labels.email || "Email:",
      ext: labels.ext || "Ext.:",
      tel: labels.tel || "Tel:",
      mob: labels.mob || "Mob:",
      whatsapp: labels.whatsapp || "WhatsApp:"
    },
    website: safeUrl(lang.website) || DEFAULT_LANGUAGE.website,
    websiteText: lang.websiteText || DEFAULT_LANGUAGE.websiteText,
    disclaimer: lang.disclaimer || DEFAULT_LANGUAGE.disclaimer, // trusted HTML from config.js
    banner: banner,
    // French style: surname in capitals (set surnameUpper: true on the language)
    surnameUpper: lang.surnameUpper === true,
    // Notice text is for everyone (with or without a region)
    notice: (lang.notice && clean(lang.notice.text) && isActive(lang.notice)) ? clean(lang.notice.text) : "",
    // Seasonal greeting is also for everyone
    seasonal: (lang.seasonal && clean(lang.seasonal.text) && isActive(lang.seasonal)) ? clean(lang.seasonal.text) : ""
  };
}

// ---------------------------------------------------------------------------
// Signature template (same design as the transport rule)
// ---------------------------------------------------------------------------
function buildSignature(p, email, s) {
  var spacer =
    '<table cellpadding="0" cellspacing="0" border="0"><tr><td style="height:20px; line-height:20px; font-size:1px;">&nbsp;</td></tr></table>';
  var rows = "";

  var lastName = s.surnameUpper ? p.lastName.toUpperCase() : p.lastName;
  rows += row(esc(p.firstName) + " " + esc(lastName), " font-weight:bold; color:#1f3f95;");
  if (p.title) rows += row(esc(p.title), " font-weight:bold; color:#f4a11a;");
  rows += row("Quality Tractor Parts", " color:#1f3f95; font-weight:bold;");
  rows += row(
    "Units 5-7, Zone C, Mullingar Business Park, Mullingar, Co. Westmeath, Ireland. N91 ND3T",
    " color:#555555;"
  );
  rows += row(
    "<strong>" + esc(s.labels.email) + '</strong> <a href="mailto:' + esc(email) +
      '" style="color:#333333; text-decoration:none;">' + esc(email) + "</a>"
  );
  // Extra shared mailbox for this person (users section in config.js)
  var extraEmail = clean(s.extraEmail).toLowerCase();
  if (/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/.test(extraEmail)) {
    rows += row(
      "<strong>" + esc(s.labels.email) + '</strong> <a href="mailto:' + esc(extraEmail) +
        '" style="color:#333333; text-decoration:none;">' + esc(extraEmail) + "</a>"
    );
  }

  var phoneParts = [];
  if (p.ext) phoneParts.push("<strong>" + esc(s.labels.ext) + "</strong> " + esc(p.ext));
  if (p.phone) phoneParts.push("<strong>" + esc(s.labels.tel) + "</strong> " + esc(p.phone));
  if (phoneParts.length) rows += row(phoneParts.join(" | "));
  if (p.mobile) rows += row("<strong>" + esc(s.labels.mob) + "</strong> " + esc(p.mobile));
  if (p.whatsapp) {
    var waDigits = p.whatsapp.replace(/[^0-9]/g, "");
    var waText = esc(p.whatsapp);
    if (waDigits.length >= 8) {
      waText = '<a href="https://wa.me/' + waDigits + '" style="color:#333333; text-decoration:none;">' + waText + "</a>";
    }
    rows += row("<strong>" + esc(s.labels.whatsapp) + "</strong> " + waText);
  }

  rows += row(
    '<a href="' + esc(s.website) + '" style="color:#1f3f95; text-decoration:none; font-weight:bold;">' +
      esc(s.websiteText) + "</a>"
  );

  // Banner sits to the right of the contact details, vertically centred
  var bannerCell = "";
  if (s.banner) {
    var img =
      '<img src="' + esc(safeUrl(s.banner.image)) + '" alt="' + esc(s.banner.alt || "Quality Tractor Parts") +
      '" width="480" style="display:block; border:0; width:480px; max-width:480px; height:auto;">';
    var link = safeUrl(s.banner.link) || s.website;
    bannerCell =
      '<td style="padding-left:24px; vertical-align:middle;">' +
      '<a href="' + esc(link) + '">' + img + "</a>" +
      "</td>";
  }

  // Seasonal greeting: *text in stars* is shown in bold
  var seasonalHtml = "";
  if (s.seasonal) {
    var sColor = /^#[0-9a-fA-F]{3,6}$/.test(clean(CONFIG.seasonalColor)) ? clean(CONFIG.seasonalColor) : "#2b3990";
    var sText = esc(s.seasonal).replace(/\*([^*]+)\*/g, '<strong style="font-weight:800;">$1</strong>').replace(/\n/g, "<br>");
    seasonalHtml =
      '<table cellpadding="0" cellspacing="0" border="0"><tr>' +
      '<td style="padding-top:14px; font-family:Segoe UI, Arial, sans-serif; font-size:12pt; font-style:italic; font-weight:normal; color:' + sColor + ';">' +
      sText +
      "</td></tr></table>";
  }

  var noticeHtml = "";
  if (s.notice) {
    var color = /^#[0-9a-fA-F]{3,6}$/.test(clean(CONFIG.noticeColor)) ? clean(CONFIG.noticeColor) : "#c00000";
    noticeHtml =
      '<table cellpadding="0" cellspacing="0" border="0"><tr>' +
      '<td style="padding-top:12px; font-family:Segoe UI, Arial, sans-serif; font-size:12pt; font-weight:bold; color:' + color + ';">' +
      esc(s.notice).replace(/\n/g, "<br>") +
      "</td></tr></table>";
  }

  return (
    spacer +
    '<div style="font-family:Segoe UI, Arial, sans-serif; font-size:12pt; color:#333333;">' + esc(s.greeting) + "</div>" +
    spacer +
    '<table cellpadding="0" cellspacing="0" border="0" style="font-family:Segoe UI, Arial, sans-serif; font-size:13px; color:#333333;"><tr>' +
    '<td style="padding-right:18px; vertical-align:middle;">' +
    '<a href="' + esc(s.website) + '"><img src="' + esc(CONFIG.logoUrl) +
    '" alt="Quality Tractor Parts" width="110" style="display:block; border:0;"></a>' +
    "</td>" +
    '<td style="border-left:3px solid #1f3f95; padding-left:18px; vertical-align:middle;">' +
    '<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse; mso-table-lspace:0pt; mso-table-rspace:0pt;">' +
    rows + "</table>" +
    "</td>" +
    bannerCell +
    "</tr></table>" +
    seasonalHtml +
    noticeHtml +
    '<table cellpadding="0" cellspacing="0" border="0"><tr><td style="height:16px; line-height:20px; font-size:1px;">&nbsp;</td></tr></table>' +
    '<table cellpadding="0" cellspacing="0" border="0"><tr>' +
    '<td style="font-size:9pt; color:#888888; font-family:Aptos, Arial, sans-serif; border-top:1px solid #e0e0e0; padding-top:8px; line-height:1.15;">' +
    s.disclaimer +
    "</td>" +
    "</tr></table>"
  );
}

// ---------------------------------------------------------------------------
// Office helpers (promise wrappers)
// ---------------------------------------------------------------------------
function call(fn) {
  return new Promise(function (resolve) {
    try {
      fn(function (r) { resolve(r); });
    } catch (e) {
      resolve({ status: "failed", error: e });
    }
  });
}

// ---------------------------------------------------------------------------
// Event handler - new message, reply, reply all, forward
// ---------------------------------------------------------------------------
async function onNewMessageComposeHandler(event) {
  await applySignature(event, "");
}

// Ribbon menu "QTP Signature": switch the signature on this email to another language
async function qtpSignatureEnglish(event) { await applySignature(event, "en"); }
async function qtpSignatureGerman(event) { await applySignature(event, "de"); }
async function qtpSignatureFrench(event) { await applySignature(event, "fr"); }
async function qtpSignatureSpanish(event) { await applySignature(event, "es"); }

async function applySignature(event, languageOverride) {
  log("handler called" + (languageOverride ? " (language " + languageOverride + ")" : ""));
  var item;
  try {
    var mailbox = Office.context.mailbox;
    item = mailbox.item;
    var email = clean(mailbox.userProfile.emailAddress).toLowerCase();

    if (!CONFIG.clientId || !CONFIG.tenantId || CONFIG.clientId.indexOf("PASTE") === 0) {
      throw new Error("Client ID / Tenant ID not set");
    }
    if (email.slice(-ALLOWED_DOMAIN.length) !== ALLOWED_DOMAIN) {
      note(item, "not a QTP mailbox, skipped");
      event.completed();
      return;
    }

    // People who keep their own signature (users section in config.js: skip: true)
    var skipSettings = (CONFIG.users && CONFIG.users[email]) || {};
    if (skipSettings.skip === true) {
      note(item, "skipped for " + email + " (keeps own signature)");
      event.completed();
      return;
    }

    var g = await getProfile(email);
    log("profile loaded", g);

    // No job title in AD = service / shared account: add nothing
    if (!clean(g.jobTitle)) {
      note(item, "skipped for " + email + " (no job title in AD)");
      event.completed();
      return;
    }

    var person = {
      firstName: clean(g.givenName),
      lastName: clean(g.surname),
      title: clean(g.jobTitle),
      ext: clean(g.faxNumber),
      phone: clean((g.businessPhones || [])[0]),
      mobile: clean(g.mobilePhone),
      // WhatsApp number from an AD extension attribute (blank = not shown)
      whatsapp: clean((g.onPremisesExtensionAttributes || {})[CONFIG.whatsappAttribute || "extensionAttribute2"])
    };

    if (!person.firstName && !person.lastName) {
      var parts = clean(g.displayName).split(" ");
      person.firstName = parts.shift() || "";
      person.lastName = parts.join(" ");
    }
    if (!person.firstName && !person.lastName) {
      throw new Error("no name in Entra profile");
    }

    var style = resolveStyle(getRegionCode(g), languageOverride);
    var userSettings = (CONFIG.users && CONFIG.users[email]) || {};
    style.extraEmail = userSettings.extraEmail || "";
    log("region " + style.region + ", language " + style.language + (style.banner ? ", with banner" : ", no banner"));

    // users section in config.js can show a different address (e.g. a shared mailbox)
    var shownEmail = clean(userSettings.showEmail).toLowerCase();
    if (!/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/.test(shownEmail)) shownEmail = email;
    var html = buildSignature(person, shownEmail, style);

    if (item.disableClientSignatureAsync) {
      await call(function (cb) { item.disableClientSignatureAsync(cb); });
    }

    if (item.internetHeaders && item.internetHeaders.setAsync) {
      var headers = {};
      headers[SIGNATURE_HEADER] = "Applied";
      await call(function (cb) { item.internetHeaders.setAsync(headers, cb); });
    }

    var r = await call(function (cb) {
      item.body.setSignatureAsync(html, { coercionType: Office.CoercionType.Html }, cb);
    });

    if (r.status === Office.AsyncResultStatus.Failed) {
      log("signature failed", r.error);
      note(item, "signature failed - " + (r.error && r.error.message));
    } else {
      note(item, "signature added for " + email + " (region " + style.region + ", " + style.language + ")");
    }
  } catch (e) {
    // Any failure: add nothing. The transport rule will add the signature instead.
    log("error", e);
    // A ribbon button click always shows errors, so the user knows it didn't switch
    note(item, "error - " + (e && e.message), !!languageOverride);
  }
  event.completed();
}

// ---------------------------------------------------------------------------
// Register with Outlook
// ---------------------------------------------------------------------------
function registerHandler(source) {
  try {
    Office.actions.associate("onNewMessageComposeHandler", onNewMessageComposeHandler);
    Office.actions.associate("qtpSignatureEnglish", qtpSignatureEnglish);
    Office.actions.associate("qtpSignatureGerman", qtpSignatureGerman);
    Office.actions.associate("qtpSignatureFrench", qtpSignatureFrench);
    Office.actions.associate("qtpSignatureSpanish", qtpSignatureSpanish);
    log("handler registered (" + source + ")");
  } catch (e) {
    log("could not register handler", e);
  }
}

registerHandler("immediate");

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(function () {
    registerHandler("onReady");
  });
}
