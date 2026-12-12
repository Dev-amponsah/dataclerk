// DataClerk web app – email each person their own payslip from the user's Microsoft account (Outlook.com,
// Hotmail, Microsoft 365) through Microsoft Graph. Sign-in happens on Microsoft's own page; DataClerk never sees
// the password. Only the payslips are sent – to the addresses in the staff list – and only when the user presses Send.

const CLIENT_ID = "4b0fb6a7-208c-4203-9ab8-600e9481d0c3";     // the same app registration as the Windows app
const SCOPES = ["User.Read", "Mail.Send"];
let app = null;

function loadScript(src) {
  return new Promise((resolve, reject) => {
    if (window.msal) return resolve();
    const s = document.createElement("script");
    s.src = src; s.onload = resolve; s.onerror = () => reject(new Error("Signing in needs the internet. Connect and try again."));
    document.head.appendChild(s);
  });
}

export async function client() {
  if (app) return app;
  await loadScript("lib/msal-browser.min.js");
  app = new window.msal.PublicClientApplication({
    auth: { clientId: CLIENT_ID, authority: "https://login.microsoftonline.com/common",
            redirectUri: location.origin + location.pathname, navigateToLoginRequestUrl: false },
    cache: { cacheLocation: "localStorage" },
  });
  await app.initialize();
  const back = await app.handleRedirectPromise().catch(() => null);
  if (back?.account) app.setActiveAccount(back.account);
  else if (!app.getActiveAccount() && app.getAllAccounts().length) app.setActiveAccount(app.getAllAccounts()[0]);
  return app;
}

export function signedInAddress() {
  const account = app?.getActiveAccount();
  return account ? account.username : "";
}

/** Sign in on Microsoft's page. The page comes back to the app afterwards (it reloads). */
export async function signIn() {
  const a = await client();
  await a.loginRedirect({ scopes: SCOPES, prompt: "select_account" });
}

export async function signOut() {
  const a = await client();
  const account = a.getActiveAccount();
  if (account) await a.clearCache({ account });
  a.setActiveAccount(null);
}

async function token() {
  const a = await client();
  const account = a.getActiveAccount();
  if (!account) throw new Error("Sign in with Microsoft first.");
  try {
    return (await a.acquireTokenSilent({ scopes: SCOPES, account })).accessToken;
  } catch (e) {
    await a.acquireTokenRedirect({ scopes: SCOPES, account });
    throw new Error("Microsoft asked you to sign in again.");
  }
}

const toBase64 = (bytes) => {
  let text = "";
  for (let i = 0; i < bytes.length; i += 0x8000) text += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(text);
};
export const validEmail = (t) => /^[^\s@,;]+@[^\s@,;]+\.[A-Za-z]{2,}$/.test(String(t || "").trim());
export const fill = (text, values) => String(text).replace(/«\s*([^»]+?)\s*»|\{\{\s*([^}]+?)\s*\}\}/g,
  (_m, a, b) => values[(a || b).toLowerCase()] ?? "");

const NO_MAILBOX = "This Microsoft account has no Outlook mailbox, so it cannot send email. Sign out and sign in with an "
  + "Outlook, Hotmail, Live or work (Microsoft 365) address – or add a free Outlook.com address to this account at account.microsoft.com.";

/** Microsoft's error → plain words. */
function plainError(status, error) {
  const text = `${error?.code || ""} ${error?.message || ""}`;
  if (/MailboxNotEnabled|mailbox is either inactive|MailboxNotFound|ResourceNotFound|not.*mailbox/i.test(text) || status === 404) return NO_MAILBOX;
  if (/ErrorAccessDenied|Access is denied/i.test(text) || status === 403) return "Microsoft would not let this account send email. Sign out, sign in again and allow DataClerk to send email for you.";
  if (/SendAsDenied|ErrorSubmissionQuota|quota|spam|suspicious|blocked/i.test(text)) return "Microsoft has stopped this account from sending for now (new or rarely used accounts are often limited). Check the account's inbox for a message from Microsoft, or try again tomorrow.";
  if (status === 401) return "Your Microsoft sign-in has expired. Sign out and sign in again.";
  return error?.message || `Microsoft said no (${status}).`;
}

/** True when the signed-in address is one Microsoft hosts mail for (others may have no mailbox). */
export const microsoftMailbox = (address) => /@(outlook|hotmail|live|msn|passport)\./i.test(address || "") || !/@(gmail|googlemail|yahoo|ymail|icloud|me|aol|proton)\./i.test(address || "");

async function sendOne(accessToken, message) {
  for (let attempt = 0; attempt < 3; attempt++) {
    const response = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", {
      method: "POST", headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
      body: JSON.stringify({ message, saveToSentItems: true }),
    });
    if (response.status === 202) return "";
    if (response.status === 429 || response.status >= 500) {
      const wait = Number(response.headers.get("Retry-After") || 5);
      await new Promise((r) => setTimeout(r, Math.min(wait, 30) * 1000));
      continue;
    }
    const detail = await response.json().catch(() => ({}));
    return plainError(response.status, detail?.error);
  }
  return "Microsoft is busy – try again in a few minutes.";
}

/**
 * items: [{to, name, file: {name, bytes}, values}]; subject/body may use «Name», «Net Pay» …
 * report(done, total, item, error) after each one. Returns [{...item, status: "Sent"|"Not sent", error}].
 */
export async function sendAll(items, subject, body, report = () => {}, pause = 1200) {
  const accessToken = await token();
  const outcomes = [];
  for (const [i, item] of items.entries()) {
    let error = "";
    try {
      error = await sendOne(accessToken, {
        subject: fill(subject, item.values), body: { contentType: "Text", content: fill(body, item.values) },
        toRecipients: [{ emailAddress: { address: item.to.trim(), name: item.name || undefined } }],
        attachments: [{ "@odata.type": "#microsoft.graph.fileAttachment", name: item.file.name,
                        contentType: item.file.type || "application/pdf", contentBytes: toBase64(item.file.bytes) }],
      });
    } catch (e) {
      error = navigator.onLine === false ? "No internet connection." : (e.message || "Could not reach Microsoft.");
    }
    outcomes.push({ ...item, status: error ? "Not sent" : "Sent", error });
    report(i + 1, items.length, item, error);
    if (i < items.length - 1 && pause) await new Promise((r) => setTimeout(r, pause));
  }
  return outcomes;
}
