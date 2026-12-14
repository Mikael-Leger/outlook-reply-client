import { DEFAULT_CONFIG } from "./config.js";
import { analyzeForwardedEmail, moveTrailingSignatureAboveQuote } from "./parser.js";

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

function displayNewMessageAsync(formParams) {
  const mailbox = Office.context.mailbox;
  if (typeof mailbox.displayNewMessageFormAsync === "function") {
    return callOfficeAsync((cb) => mailbox.displayNewMessageFormAsync(formParams, cb));
  }
  mailbox.displayNewMessageForm(formParams);
  return Promise.resolve();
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
      const count = analysis.blocks?.length ?? 0;
      const hint =
        count === 0
          ? "Aucun bloc transféré (De:/From:) trouvé dans ce mail."
          : `Bloc transféré trouvé (${count}), mais aucune adresse e-mail client détectée.`;
      await showNotification(item, hint, true);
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

    await displayNewMessageAsync(formParams);

    if (analysis.truncated) {
      await showNotification(
        item,
        "Mail volumineux simplifié (limite 32 Ko). Pour tout garder, clique sur Répondre puis « Répondre au client ».",
      );
    }
  } catch (err) {
    console.error("[replyToClientFromRead]", err);
    await showNotification(
      item,
      `Erreur ouverture réponse client : ${err.message}`,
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
      const count = analysis.blocks?.length ?? 0;
      const hint =
        count === 0
          ? "Aucun bloc transféré (De:/From:) trouvé dans ce brouillon."
          : `Bloc transféré trouvé (${count}), mais aucune adresse e-mail client détectée.`;
      await showNotification(item, hint, true);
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
      `Erreur mise à jour brouillon : ${err.message}`,
      true,
    );
  } finally {
    if (event?.completed) event.completed();
  }
}

function delay(ms) {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

/**
 * Événement OnNewMessageCompose : lorsqu'un brouillon vient d'être ouvert par
 * « Répondre au client » (mode lecture), déplace la signature ajoutée en bas
 * par Outlook juste au-dessus du fil cité. Ne fait rien sur les autres mails.
 */
export async function onNewMessageCompose(event) {
  const item = Office.context.mailbox?.item;
  try {
    if (!item?.body) return;

    const retryDelays = [0, 250, 350, 450];
    for (let i = 0; i < retryDelays.length; i++) {
      if (retryDelays[i] > 0) {
        await delay(retryDelays[i]);
      }

      const htmlBody = await getBodyAsync(item, Office.CoercionType.Html).catch(() => "");
      const isLastAttempt = i === retryDelays.length - 1;
      const result = moveTrailingSignatureAboveQuote(htmlBody, isLastAttempt);

      if (!result.hasMarker) {
        return;
      }

      if (result.moved) {
        await setBodyAsync(item, result.html);
        return;
      }

      if (isLastAttempt && result.html !== htmlBody) {
        await setBodyAsync(item, result.html);
      }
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
