import { DEFAULT_CONFIG } from "./config.js";
import { analyzeForwardedEmail, moveTrailingSignatureAboveQuote } from "./parser.js";

const VERSION = "v1.0.4";
const PENDING_STORAGE_KEY = "replyClientPendingReply";
const PENDING_TTL_MS = 20000;

function callOfficeAsync(fn) {
  return new Promise((resolve, reject) => {
    fn((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value);
      } else {
        reject(new Error(result.error?.message || "Erreur Office.js inconnue"));
      }
    });
  });
}

function getBodyAsync(item, coercionType) {
  return callOfficeAsync((cb) => item.body.getAsync(coercionType, cb));
}

function setBodyAsync(item, html) {
  return callOfficeAsync((cb) =>
    item.body.setAsync(html, { coercionType: Office.CoercionType.Html }, cb),
  );
}

function getRecipientsAsync(field) {
  return callOfficeAsync((cb) => field.getAsync(cb));
}

function setRecipientsAsync(field, emails) {
  return callOfficeAsync((cb) => field.setAsync(emails, cb));
}

function getSubjectAsync(item) {
  return callOfficeAsync((cb) => item.subject.getAsync(cb));
}

function setSubjectAsync(item, subject) {
  return callOfficeAsync((cb) => item.subject.setAsync(subject, cb));
}

function displayReplyAllAsync(item) {
  if (typeof item.displayReplyAllFormAsync === "function") {
    return callOfficeAsync((cb) => item.displayReplyAllFormAsync("", cb));
  }
  item.displayReplyAllForm("");
  return Promise.resolve();
}

async function savePendingHandoff(payload) {
  const stamped = { ...payload, ts: Date.now() };
  try {
    if (typeof localStorage !== "undefined") {
      localStorage.setItem(PENDING_STORAGE_KEY, JSON.stringify(stamped));
    }
  } catch {
    // Ignore storage quota / sandbox restrictions
  }
  try {
    const roaming = Office.context?.roamingSettings;
    if (roaming) {
      roaming.set(PENDING_STORAGE_KEY, JSON.stringify(stamped));
      await callOfficeAsync((cb) => roaming.saveAsync(cb));
    }
  } catch {
    // Non-blocking fallback
  }
}

async function consumePendingHandoff() {
  const parseValid = (raw) => {
    if (!raw) return null;
    try {
      const parsed = typeof raw === "string" ? JSON.parse(raw) : raw;
      if (!parsed || typeof parsed.ts !== "number" || Date.now() - parsed.ts > PENDING_TTL_MS) {
        return null;
      }
      return parsed;
    } catch {
      return null;
    }
  };

  let found = null;
  try {
    if (typeof localStorage !== "undefined") {
      const raw = localStorage.getItem(PENDING_STORAGE_KEY);
      if (raw) {
        localStorage.removeItem(PENDING_STORAGE_KEY);
        found = parseValid(raw);
      }
    }
  } catch {
    // Ignore
  }

  try {
    const roaming = Office.context?.roamingSettings;
    if (roaming) {
      const rawRoaming = roaming.get(PENDING_STORAGE_KEY);
      if (rawRoaming) {
        roaming.remove(PENDING_STORAGE_KEY);
        await callOfficeAsync((cb) => roaming.saveAsync(cb)).catch(() => {});
        if (!found) {
          found = parseValid(rawRoaming);
        }
      }
    }
  } catch {
    // Ignore
  }

  return found;
}

function clampNotification(text, max = 145) {
  const s = String(text ?? "").trim();
  return s.length > max ? `${s.slice(0, max - 1)}…` : s;
}

async function showNotification(item, message, isError = false) {
  if (!item?.notificationMessages) return;
  const clamped = clampNotification(message);
  const infoPayload = {
    type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
    message: clamped,
    icon: "Icon.16x16",
    persistent: false,
  };
  const errorPayload = {
    type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
    message: clamped,
  };

  try {
    await callOfficeAsync((cb) =>
      item.notificationMessages.replaceAsync("replyClientStatus", isError ? errorPayload : infoPayload, cb),
    );
  } catch {
    if (!isError) {
      try {
        await callOfficeAsync((cb) =>
          item.notificationMessages.replaceAsync("replyClientStatus", errorPayload, cb),
        );
      } catch {
        // Ignore if notifications are unavailable in this host view
      }
    }
  }
}

function delay(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Applique la bascule vers le client sur un brouillon en mode composition :
 * met à jour À, Cc, Objet et retire le transfert du collègue tout en gardant
 * la zone de saisie, l'interligne natif et la signature en haut.
 */
async function applyComposeSwitch(item, preset = null) {
  const selfEmail = Office.context.mailbox.userProfile?.emailAddress || "";

  const [currentTo, currentSubject, htmlBody, textBody] = await Promise.all([
    getRecipientsAsync(item.to).catch(() => []),
    getSubjectAsync(item).catch(() => ""),
    getBodyAsync(item, Office.CoercionType.Html).catch(() => ""),
    getBodyAsync(item, Office.CoercionType.Text).catch(() => ""),
  ]);

  const colleagueEmails = preset?.colleagueEmail
    ? [preset.colleagueEmail]
    : (currentTo || []).map((r) => r?.emailAddress).filter(Boolean);

  const analysis = analyzeForwardedEmail({
    mode: "compose",
    htmlBody,
    textBody,
    currentSubject,
    selfEmail,
    colleagueEmails,
    config: DEFAULT_CONFIG,
  });

  const to = analysis.ok ? analysis.to : preset?.to || [];
  const cc = analysis.ok ? analysis.cc : preset?.cc || [];
  const bcc = analysis.ok ? analysis.bcc : preset?.bcc || [];
  const subject = analysis.ok ? analysis.subject : preset?.subject || "";
  const updatedHtml = analysis.ok ? analysis.htmlBody : htmlBody;

  if (to.length === 0) {
    const count = analysis.blocks?.length ?? 0;
    const hint =
      count === 0
        ? "Aucun bloc transféré (De:/From:) trouvé dans ce brouillon."
        : `Bloc transféré trouvé (${count}), mais aucune adresse e-mail client détectée.`;
    await showNotification(item, hint, true);
    return false;
  }

  const updates = [
    setRecipientsAsync(item.to, to),
    setRecipientsAsync(item.cc, cc),
  ];

  if (bcc.length > 0 && item.bcc) {
    updates.push(setRecipientsAsync(item.bcc, bcc));
  }

  if (subject && subject !== currentSubject) {
    updates.push(setSubjectAsync(item, subject));
  }

  if (updatedHtml && updatedHtml !== htmlBody) {
    updates.push(setBodyAsync(item, updatedHtml));
  }

  await Promise.all(updates);

  const summary =
    cc.length > 0
      ? `[${VERSION}] Client : ${to.join(", ")} | CC : ${cc.join(", ")}`
      : `[${VERSION}] Client : ${to.join(", ")}`;
  await showNotification(item, summary);
  return true;
}

/**
 * Mode Lecture : vérifie le mail transféré, enregistre le handoff, puis ouvre une
 * vraie réponse Outlook (displayReplyAllForm) afin de conserver le fil de discussion
 * avec le collègue, la signature avant le fil et l'interligne natif 1.0.
 * onNewMessageCompose prend immédiatement le relais pour basculer À/Cc/Objet/corps vers le client.
 */
export async function replyToClientFromRead(event) {
  const item = Office.context.mailbox.item;
  try {
    const selfEmail = Office.context.mailbox.userProfile?.emailAddress || "";
    const colleagueEmail = item.from?.emailAddress || "";

    const [htmlBody, textBody] = await Promise.all([
      getBodyAsync(item, Office.CoercionType.Html).catch(() => ""),
      getBodyAsync(item, Office.CoercionType.Text).catch(() => ""),
    ]);

    const analysis = analyzeForwardedEmail({
      mode: "read",
      htmlBody,
      textBody,
      currentSubject: item.subject || "",
      selfEmail,
      colleagueEmails: colleagueEmail ? [colleagueEmail] : [],
      config: DEFAULT_CONFIG,
    });

    if (!analysis.ok) {
      const count = analysis.blocks?.length ?? 0;
      const hint =
        count === 0
          ? `[${VERSION}] Aucun bloc transféré (De:/From:) trouvé dans ce mail.`
          : `[${VERSION}] Bloc transféré trouvé (${count}), mais aucune adresse client détectée.`;
      await showNotification(item, hint, true);
      return;
    }

    await savePendingHandoff({
      to: analysis.to,
      cc: analysis.cc,
      bcc: analysis.bcc,
      subject: analysis.subject,
      colleagueEmail,
    });

    await displayReplyAllAsync(item);
  } catch (err) {
    console.error("[replyToClientFromRead]", err);
    await showNotification(
      item,
      `[${VERSION}] Erreur ouverture réponse client : ${err.message}`,
      true,
    );
  } finally {
    if (event?.completed) event.completed();
  }
}

/**
 * Mode Composition : modifie le brouillon en cours (Répondre / Répondre à tous / Transférer)
 * pour cibler le client (+ CC d'origine + collègue en CC) et retirer le transfert du collègue.
 */
export async function replyToClientFromCompose(event) {
  const item = Office.context.mailbox.item;
  try {
    await applyComposeSwitch(item);
  } catch (err) {
    console.error("[replyToClientFromCompose]", err);
    await showNotification(
      item,
      `[${VERSION}] Erreur mise à jour brouillon : ${err.message}`,
      true,
    );
  } finally {
    if (event?.completed) event.completed();
  }
}

/**
 * Événement OnNewMessageCompose :
 * 1) Si le brouillon vient d'être ouvert par « Répondre au client » en mode lecture
 *    (flag TTL 20s dans localStorage / roamingSettings), applique automatiquement la bascule
 *    vers le client sur la vraie réponse Outlook (fil conservé, signature en haut, interligne natif).
 * 2) Sinon, ne fait rien sur les e-mails / réponses normaux.
 */
export async function onNewMessageCompose(event) {
  const item = Office.context.mailbox?.item;
  try {
    if (!item?.body) return;

    const pending = await consumePendingHandoff();
    if (pending) {
      // Laisse Outlook finir d'injecter la signature et le corps cité avant setBodyAsync
      const waitSteps = [250, 300, 350];
      for (let i = 0; i < waitSteps.length; i++) {
        await delay(waitSteps[i]);
        const html = await getBodyAsync(item, Office.CoercionType.Html).catch(() => "");
        if (html && (/appendonsend|divRplyFwdMsg|<hr\b/i.test(html) || i === waitSteps.length - 1)) {
          break;
        }
      }
      await applyComposeSwitch(item, pending);
      return;
    }

    // Compatibilité au cas où un ancien cache ouvrirait encore avec reply-client-start
    const htmlBody = await getBodyAsync(item, Office.CoercionType.Html).catch(() => "");
    const moved = moveTrailingSignatureAboveQuote(htmlBody, true);
    if (moved.hasMarker && moved.html !== htmlBody) {
      await setBodyAsync(item, moved.html);
    }
  } catch (err) {
    console.error("[onNewMessageCompose]", err);
  } finally {
    if (event?.completed) event.completed();
  }
}

function registerActions() {
  if (typeof globalThis !== "undefined") {
    globalThis.replyToClientFromRead = replyToClientFromRead;
    globalThis.replyToClientFromCompose = replyToClientFromCompose;
    globalThis.onNewMessageCompose = onNewMessageCompose;
  }
  if (typeof window !== "undefined") {
    window.replyToClientFromRead = replyToClientFromRead;
    window.replyToClientFromCompose = replyToClientFromCompose;
    window.onNewMessageCompose = onNewMessageCompose;
  }
  if (typeof Office !== "undefined" && Office.actions?.associate) {
    Office.actions.associate("replyToClientFromRead", replyToClientFromRead);
    Office.actions.associate("replyToClientFromCompose", replyToClientFromCompose);
    Office.actions.associate("onNewMessageCompose", onNewMessageCompose);
  }
}

// Register immediately at top level (required for ExecuteFunction / event runtimes on New Outlook)
registerActions();

if (typeof Office !== "undefined") {
  Office.initialize = function () {
    registerActions();
  };
  if (typeof Office.onReady === "function") {
    Office.onReady(() => {
      registerActions();
    });
  }
}
