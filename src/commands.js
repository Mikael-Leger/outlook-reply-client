import { DEFAULT_CONFIG } from "./config.js";
import { analyzeForwardedEmail } from "./parser.js";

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

function clampNotification(text, max = 145) {
  const s = String(text ?? "").trim();
  return s.length > max ? `${s.slice(0, max - 1)}…` : s;
}

async function showNotification(item, message, isError = false) {
  if (!item?.notificationMessages) return;
  const payload = isError
    ? {
        type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
        message: clampNotification(message),
      }
    : {
        type: Office.MailboxEnums.ItemNotificationMessageType.InformationalMessage,
        message: clampNotification(message),
        icon: "Icon.16x16",
        persistent: false,
      };

  try {
    await callOfficeAsync((cb) =>
      item.notificationMessages.replaceAsync("replyClientStatus", payload, cb),
    );
  } catch {
    // Non-blocking: some older hosts restrict notification banners
  }
}

/**
 * Mode Lecture : lit le mail transféré et ouvre un nouveau mail destiné au client (+ CC d'origine + collègue en CC).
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
      await showNotification(
        item,
        "Aucun e-mail client trouvé dans ce message transféré.",
        true,
      );
      return;
    }

    const formParams = {
      toRecipients: analysis.to,
      subject: analysis.subject,
      htmlBody: analysis.htmlBody,
    };
    if (analysis.cc.length > 0) {
      formParams.ccRecipients = analysis.cc;
    }
    if (analysis.bcc.length > 0) {
      formParams.bccRecipients = analysis.bcc;
    }

    Office.context.mailbox.displayNewMessageForm(formParams);

    if (analysis.truncated) {
      await showNotification(
        item,
        "Mail volumineux simplifié (limite 32 Ko). Pour tout garder, cliquez sur Répondre puis « Répondre au client ».",
      );
    }
  } catch (err) {
    console.error("[replyToClientFromRead]", err);
    await showNotification(
      item,
      `Impossible d'ouvrir la réponse client : ${err.message}`,
      true,
    );
  } finally {
    event.completed();
  }
}

/**
 * Mode Composition : modifie le brouillon en cours (Répondre / Répondre à tous / Transférer)
 * pour cibler le client (+ CC d'origine + collègue en CC) et retirer le transfert du collègue.
 */
export async function replyToClientFromCompose(event) {
  const item = Office.context.mailbox.item;
  try {
    const selfEmail = Office.context.mailbox.userProfile?.emailAddress || "";

    const [currentTo, currentSubject, htmlBody, textBody] = await Promise.all([
      getRecipientsAsync(item.to).catch(() => []),
      getSubjectAsync(item).catch(() => ""),
      getBodyAsync(item, Office.CoercionType.Html).catch(() => ""),
      getBodyAsync(item, Office.CoercionType.Text).catch(() => ""),
    ]);

    const colleagueEmails = (currentTo || [])
      .map((r) => r?.emailAddress)
      .filter(Boolean);

    const analysis = analyzeForwardedEmail({
      mode: "compose",
      htmlBody,
      textBody,
      currentSubject,
      selfEmail,
      colleagueEmails,
      config: DEFAULT_CONFIG,
    });

    if (!analysis.ok) {
      await showNotification(
        item,
        "Aucun e-mail client trouvé dans le corps de ce brouillon.",
        true,
      );
      return;
    }

    const updates = [
      setRecipientsAsync(item.to, analysis.to),
      setRecipientsAsync(item.cc, analysis.cc),
    ];

    if (analysis.bcc.length > 0 && item.bcc) {
      updates.push(setRecipientsAsync(item.bcc, analysis.bcc));
    }

    if (analysis.subject && analysis.subject !== currentSubject) {
      updates.push(setSubjectAsync(item, analysis.subject));
    }

    if (analysis.htmlBody && analysis.htmlBody !== htmlBody) {
      updates.push(setBodyAsync(item, analysis.htmlBody));
    }

    await Promise.all(updates);

    const summary =
      analysis.cc.length > 0
        ? `Client : ${analysis.to.join(", ")} | CC : ${analysis.cc.join(", ")}`
        : `Client : ${analysis.to.join(", ")}`;
    await showNotification(item, summary);
  } catch (err) {
    console.error("[replyToClientFromCompose]", err);
    await showNotification(
      item,
      `Impossible de mettre à jour le brouillon : ${err.message}`,
      true,
    );
  } finally {
    event.completed();
  }
}

// Register handlers with Office.js
if (typeof globalThis !== "undefined") {
  globalThis.replyToClientFromRead = replyToClientFromRead;
  globalThis.replyToClientFromCompose = replyToClientFromCompose;
}

if (typeof Office !== "undefined") {
  Office.onReady(() => {
    if (Office.actions?.associate) {
      Office.actions.associate("replyToClientFromRead", replyToClientFromRead);
      Office.actions.associate("replyToClientFromCompose", replyToClientFromCompose);
    }
  });
}
