/* Auto-generated classic script bundle for Outlook FunctionFile (no type="module"). */
(function () {
  "use strict";

const DEFAULT_CONFIG = {
  // "cc" | "bcc" | "remove"
  colleagueMode: "cc",
  // Retirer le message du collègue et l'en-tête de transfert du corps du mail
  stripColleagueMessage: true,
  // Marge de sécurité sous la limite de 32 Ko de displayNewMessageForm (mode lecture)
  maxReadHtmlBytes: 28000,
};



const EMAIL_REGEX = /[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}/g;

const HEADER_PATTERNS = [
  { key: "from", regex: /^(?:from|de|van|von|exp[eé]diteur|auteur)\s*:\s*(.*)$/i },
  { key: "to", regex: /^(?:to|[àa]|aan|an|para|destinataires?)\s*:\s*(.*)$/i },
  { key: "cc", regex: /^(?:cc|copie(?:\s+[àa])?|kopie)\s*:\s*(.*)$/i },
  { key: "subject", regex: /^(?:subject|objet|onderwerp|betreff|asunto|sujet)\s*:\s*(.*)$/i },
  { key: "date", regex: /^(?:sent|date|envoy[eé](?:\s+le)?|verzonden|gesendet|enviado|fecha)\s*:\s*(.*)$/i },
];

const INLINE_QUOTE_REGEX =
  /(?:^|\n)\s*(?:on\s+.+?,|le\s+.+?,|op\s+.+?,|am\s+.+?,)\s*([^<\n]*?)\s*<([a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,})>\s*(?:wrote|a\s+[eé]crit|schreef|schrieb|escribi[oó])\s*:/gi;

const SUBJECT_PREFIX_REGEX = /^(?:(?:re|fw|fwd|tr|rv|aw|sv|antw)\s*:\s*)+/i;
const FORWARD_SUBJECT_REGEX = /^(?:fw|fwd|tr|rv)\s*:/i;

const HTML_ENTITY_MAP = {
  nbsp: " ",
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
  agrave: "à",
  Agrave: "À",
  eacute: "é",
  Eacute: "É",
  egrave: "è",
  Egrave: "È",
  ecirc: "ê",
  ccedil: "ç",
  laquo: "«",
  raquo: "»",
};
function decodeHtmlEntities(str) {
  if (!str) return "";
  return str
    .replace(/&#x([0-9a-f]+);/gi, (_, hex) => String.fromCodePoint(parseInt(hex, 16)))
    .replace(/&#(\d+);/g, (_, dec) => String.fromCodePoint(parseInt(dec, 10)))
    .replace(/&([a-zA-Z]+);/g, (full, name) => HTML_ENTITY_MAP[name] ?? full);
}
function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}
function normalizeEmail(email) {
  return String(email ?? "").trim().toLowerCase();
}
function extractEmails(text) {
  if (!text) return [];
  const matches = String(text).match(EMAIL_REGEX) ?? [];
  const seen = new Set();
  const result = [];
  for (const raw of matches) {
    const cleaned = raw.replace(/[.,;:!?)]+$/, "");
    const key = cleaned.toLowerCase();
    if (!seen.has(key)) {
      seen.add(key);
      result.push(cleaned);
    }
  }
  return result;
}

/**
 * Converts HTML into line-oriented text while preserving mailto: targets
 * (crucial when Outlook/Gmail renders display names as mailto links without visible addresses).
 */
function htmlToStructuredText(html) {
  if (!html) return "";

  let s = String(html)
    .replace(/<!--[\s\S]*?-->/g, "")
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, "")
    .replace(/<script\b[^>]*>[\s\S]*?<\/script>/gi, "");

  // Preserve mailto: email addresses alongside visible anchor text
  s = s.replace(
    /<a\b[^>]*href\s*=\s*["']mailto:([^"'?]+)[^"']*["'][^>]*>([\s\S]*?)<\/a>/gi,
    (_, rawAddr, innerHtml) => {
      let addr = rawAddr;
      try {
        addr = decodeURIComponent(rawAddr);
      } catch {
        // Keep raw address if percent-decoding fails
      }
      addr = addr.trim();
      const visible = decodeHtmlEntities(innerHtml.replace(/<[^>]+>/g, " ")).replace(/\s+/g, " ").trim();
      if (!addr) return visible;
      if (visible.toLowerCase().includes(addr.toLowerCase())) {
        return visible;
      }
      return visible ? `${visible} &lt;${addr}&gt;` : addr;
    },
  );

  // Raw newlines in HTML source are whitespace, not visual line breaks
  s = s.replace(/\r?\n/g, " ");

  // Split inline bolded header labels if Outlook concatenated them without <br>
  s = s.replace(
    /(<(?:b|strong)\b[^>]*>\s*(?:from|de|van|von|sent|date|envoy[eé](?:\s+le)?|verzonden|gesendet|to|[àa]|aan|an|cc|copie(?:\s+[àa])?|subject|objet|onderwerp|betreff)\s*(?:&nbsp;|\s)*:)/gi,
    "\n$1",
  );

  // Turn block tags and breaks into newlines
  s = s
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(?:p|div|tr|li|h[1-6]|blockquote|table)>/gi, "\n")
    .replace(/<(?:hr|tr)\b[^>]*>/gi, "\n")
    .replace(/<[^>]+>/g, " ");

  s = decodeHtmlEntities(s)
    .replace(/\r\n?/g, "\n")
    .replace(/\u00a0/g, " ");

  return s
    .split("\n")
    .map((line) => line.replace(/[ \t]+/g, " ").trim())
    .join("\n")
    .replace(/\n{2,}/g, "\n\n");
}

function matchHeaderLine(line) {
  const cleaned = line
    .replace(/^(?:>\s*)+/, "")
    .replace(/^[*_]+|[*_]+$/g, "")
    .trim();

  if (!cleaned) return null;

  for (const { key, regex } of HEADER_PATTERNS) {
    const m = cleaned.match(regex);
    if (m) {
      // Avoid matching a random sentence starting with "A:" unless it's uppercase "À:" or contains an email/name separator
      if (key === "to" && /^a\s*:/i.test(cleaned) && !cleaned.includes("@") && !/[;,]/.test(m[1])) {
        return null;
      }
      return { key, value: m[1].trim() };
    }
  }
  return null;
}

/**
 * Finds all forwarded/quoted email header blocks in top-to-bottom order.
 */
function parseHeaderBlocks(text) {
  if (!text) return [];
  const lines = String(text).replace(/\r\n?/g, "\n").split("\n");
  const blocks = [];

  let i = 0;
  while (i < lines.length) {
    const first = matchHeaderLine(lines[i]);
    if (!first) {
      i++;
      continue;
    }

    const startLine = i;
    const fields = {
      from: [],
      to: [],
      cc: [],
      subject: null,
      date: null,
      rawFrom: "",
    };
    const seenKeys = new Set();
    let lastKey = null;
    let endLine = i;
    let blankRun = 0;

    const addValue = (key, value) => {
      seenKeys.add(key);
      if (key === "from") {
        fields.rawFrom = fields.rawFrom ? `${fields.rawFrom} ${value}` : value;
        fields.from.push(...extractEmails(value));
      } else if (key === "to") {
        fields.to.push(...extractEmails(value));
      } else if (key === "cc") {
        fields.cc.push(...extractEmails(value));
      } else if (key === "subject") {
        fields.subject = fields.subject ? `${fields.subject} ${value}` : value;
      } else if (key === "date") {
        fields.date = fields.date ? `${fields.date} ${value}` : value;
      }
    };

    addValue(first.key, first.value);
    lastKey = first.key;
    i++;

    while (i < lines.length) {
      const rawLine = lines[i];
      const trimmed = rawLine.replace(/^(?:>\s*)+/, "").trim();

      if (!trimmed) {
        blankRun++;
        // Allow at most 1 blank line inside a header block (Outlook HTML sometimes splits <p> tags)
        if (blankRun > 1) break;
        const nextMatch = i + 1 < lines.length ? matchHeaderLine(lines[i + 1]) : null;
        if (!nextMatch) break;
        i++;
        continue;
      }
      blankRun = 0;

      const h = matchHeaderLine(rawLine);
      if (h) {
        // A second "from" header means a brand new block started
        if (h.key === "from" && seenKeys.has("from")) {
          break;
        }
        addValue(h.key, h.value);
        lastKey = h.key;
        endLine = i;
        i++;
        continue;
      }

      // Wrapped continuation line for recipient fields (e.g., long To: or Cc: list)
      if ((lastKey === "to" || lastKey === "cc" || lastKey === "from") && extractEmails(trimmed).length > 0) {
        addValue(lastKey, trimmed);
        endLine = i;
        i++;
        continue;
      }

      break;
    }

    // Validate block: must contain "from" + at least one other header field
    if (seenKeys.has("from") && seenKeys.size >= 2) {
      blocks.push({
        startLine,
        endLine,
        from: dedupeEmails(fields.from),
        to: dedupeEmails(fields.to),
        cc: dedupeEmails(fields.cc),
        subject: fields.subject?.trim() || null,
        date: fields.date?.trim() || null,
        rawFrom: fields.rawFrom.trim(),
      });
    }
  }

  // Fallback for Gmail/Apple inline quote lines ("Le ..., Jean <jean@client.fr> a écrit :")
  if (blocks.length === 0) {
    for (const match of String(text).matchAll(INLINE_QUOTE_REGEX)) {
      const email = match[2];
      if (email) {
        blocks.push({
          startLine: -1,
          endLine: -1,
          from: [email],
          to: [],
          cc: [],
          subject: null,
          date: null,
          rawFrom: `${match[1]?.trim() ?? ""} <${email}>`.trim(),
          isInlineQuote: true,
        });
      }
    }
  }

  return blocks;
}

function dedupeEmails(list) {
  const seen = new Set();
  const out = [];
  for (const email of list) {
    const key = normalizeEmail(email);
    if (key && !seen.has(key)) {
      seen.add(key);
      out.push(email.trim());
    }
  }
  return out;
}

/**
 * Selects the client's header block (and colleague's wrapper block when in Compose mode).
 */
function selectClientBlock(blocks, { mode, selfEmail, colleagueEmails = [] }) {
  if (!blocks || blocks.length === 0) {
    return { clientBlock: null, colleagueBlock: null, colleagueEmail: colleagueEmails[0] ?? null };
  }

  const self = normalizeEmail(selfEmail);
  const colleagueSet = new Set(colleagueEmails.map(normalizeEmail).filter(Boolean));

  const isBlockFromColleague = (block) => {
    if (!block?.from?.length) return false;
    return block.from.every((e) => colleagueSet.has(normalizeEmail(e)));
  };

  const isBlockColleagueWrapper = (block) => {
    if (!block) return false;
    const looksForwarded = block.subject ? FORWARD_SUBJECT_REGEX.test(block.subject) : false;
    // Internal Exchange headers sometimes show display names only (no <email>) on the colleague wrapper
    if (!block.from?.length) {
      return Boolean(looksForwarded || (blocks.length >= 2 && blocks[1]?.from?.length > 0));
    }
    const toOrCcHasSelf =
      Boolean(self) &&
      (block.to.some((e) => normalizeEmail(e) === self) ||
        block.cc.some((e) => normalizeEmail(e) === self));
    const fromIsNotSelf = block.from.some((e) => normalizeEmail(e) !== self);
    return fromIsNotSelf && (toOrCcHasSelf || (isBlockFromColleague(block) && looksForwarded) || looksForwarded);
  };

  if (mode === "compose") {
    // In Compose mode, replying/forwarding the colleague's email wraps it as blocks[0],
    // while the client's forwarded email is blocks[1].
    if (blocks.length >= 2 && isBlockColleagueWrapper(blocks[0])) {
      const colleagueBlock = blocks[0];
      const colleagueEmail = colleagueBlock.from[0] ?? colleagueEmails[0] ?? null;
      const clientBlock =
        blocks
          .slice(1)
          .find((b) =>
            b.from.some(
              (e) => normalizeEmail(e) !== self && normalizeEmail(e) !== normalizeEmail(colleagueEmail),
            ),
          ) ?? blocks[1];
      return { clientBlock, colleagueBlock, colleagueEmail };
    }

    // Already cleaned or single forwarded block in compose
    const clientBlock = blocks.find((b) => b.from.length > 0) ?? blocks[0];
    const clientFromSet = new Set((clientBlock?.from ?? []).map(normalizeEmail));
    let colleagueEmail = colleagueEmails.find((e) => !clientFromSet.has(normalizeEmail(e))) ?? null;
    if (!colleagueEmail && self.includes("@")) {
      const selfDomain = self.split("@")[1];
      colleagueEmail =
        (clientBlock?.to ?? []).find(
          (e) => normalizeEmail(e) !== self && normalizeEmail(e).endsWith(`@${selfDomain}`),
        ) ?? null;
    }
    return { clientBlock, colleagueBlock: null, colleagueEmail };
  }

  // Read mode: blocks[0] is the forwarded client email
  const clientBlock =
    blocks.find((b) => b.from.some((e) => normalizeEmail(e) !== self && !colleagueSet.has(normalizeEmail(e)))) ??
    blocks.find((b) => b.from.length > 0) ??
    blocks[0];

  return {
    clientBlock,
    colleagueBlock: null,
    colleagueEmail: colleagueEmails[0] ?? null,
  };
}

/**
 * Computes To / Cc / Bcc arrays following Reply-All rules + colleague preference.
 */
function computeRecipients({ clientBlock, selfEmail, colleagueEmail, colleagueMode = DEFAULT_CONFIG.colleagueMode }) {
  const self = normalizeEmail(selfEmail);
  const colleague = normalizeEmail(colleagueEmail);

  const to = [];
  const toKeys = new Set();

  const pushTo = (email) => {
    const key = normalizeEmail(email);
    if (!key || key === self || toKeys.has(key)) return;
    toKeys.add(key);
    to.push(email.trim());
  };

  // Primary recipient: original client sender(s)
  for (const email of clientBlock?.from ?? []) {
    if (normalizeEmail(email) !== colleague) {
      pushTo(email);
    }
  }
  // Fallback if the only sender was the colleague (unusual edge case)
  if (to.length === 0) {
    for (const email of clientBlock?.from ?? []) {
      pushTo(email);
    }
  }

  // Other original To recipients (excluding self & colleague)
  for (const email of clientBlock?.to ?? []) {
    if (normalizeEmail(email) !== colleague) {
      pushTo(email);
    }
  }

  const cc = [];
  const ccKeys = new Set();
  const pushCc = (email) => {
    const key = normalizeEmail(email);
    if (!key || key === self || toKeys.has(key) || ccKeys.has(key)) return;
    ccKeys.add(key);
    cc.push(email.trim());
  };

  // Include colleague in CC if configured
  if (colleagueMode === "cc" && colleagueEmail) {
    pushCc(colleagueEmail);
  }

  // Keep all original CCs (excluding self, colleague if removed/bcc, and anyone already in To)
  for (const email of clientBlock?.cc ?? []) {
    if (colleagueMode !== "cc" && normalizeEmail(email) === colleague) continue;
    pushCc(email);
  }

  const bcc = [];
  if (colleagueMode === "bcc" && colleagueEmail && colleague !== self && !toKeys.has(colleague)) {
    bcc.push(colleagueEmail.trim());
  }

  return { to, cc, bcc };
}
function buildReplySubject(clientBlock, currentSubject) {
  const base = (clientBlock?.subject || currentSubject || "").trim();
  if (!base) return "";
  const stripped = base.replace(SUBJECT_PREFIX_REGEX, "").trim();
  return stripped ? `RE: ${stripped}` : base;
}

/**
 * Finds the start index in raw HTML of a given header block.
 */
function findHeaderStartIndexInHtml(html, targetBlock, searchFrom = 0) {
  if (!html || !targetBlock?.from?.length) return -1;

  const targetEmail = targetBlock.from[0].toLowerCase();
  const lowerHtml = html.toLowerCase();

  // Search for occurrences of the target email inside a header context (From:/De:/Van:/Von:)
  let pos = Math.max(0, searchFrom);
  while (pos < lowerHtml.length) {
    const emailIdx = lowerHtml.indexOf(targetEmail, pos);
    if (emailIdx === -1) break;

    // Look back up to 800 chars for the "From:" / "De:" header label
    const lookbackStart = Math.max(searchFrom, emailIdx - 800);
    const snippetBefore = html.slice(lookbackStart, emailIdx);

    // Find the LAST "From:"/"De:"/"Van:"/"Von:" label right before the email
    const labelMatches = [
      ...snippetBefore.matchAll(
        /(?:^|[\s>])(?:from|de|van|von|exp[eé]diteur|auteur)(?:\s|&nbsp;|<\/?(?:b|strong|span|font)\b[^>]*>)*:/gi,
      ),
    ];

    if (labelMatches.length > 0) {
      const lastLabel = labelMatches[labelMatches.length - 1];
      const labelPos = lookbackStart + lastLabel.index;

      // Walk back to include the enclosing header container (<div id="divRplyFwdMsg">, border-top div, <p>, <hr>, gmail_quote)
      const containerLookbackStart = Math.max(searchFrom, labelPos - 500);
      const beforeLabel = html.slice(containerLookbackStart, labelPos);

      // Prefer a preceding <hr ...> or Outlook/Gmail quote container wrapper
      const containerMatches = [
        ...beforeLabel.matchAll(
          /(?:<hr\b[^>]*>\s*)?(?:<div\b[^>]*(?:id\s*=\s*["']divRplyFwdMsg["']|class\s*=\s*["'][^"']*gmail_quote[^"']*["']|style\s*=\s*["'][^"']*border-top\s*:\s*solid[^"']*["'])[^>]*>)/gi,
        ),
      ];
      if (containerMatches.length > 0) {
        const lastContainer = containerMatches[containerMatches.length - 1];
        return containerLookbackStart + lastContainer.index;
      }

      // Check for a standalone <hr> or Gmail/Apple forward banner right before
      const bannerMatches = [
        ...beforeLabel.matchAll(
          /(?:<hr\b[^>]*>|<div\b[^>]*class\s*=\s*["'][^"']*gmail_attr[^"']*["'][^>]*>|-{4,}\s*(?:forwarded\s+message|message\s+transf[eé]r[eé])\s*-{4,}|(?:begin\s+forwarded\s+message|d[eé]but\s+du\s+message\s+r[eé]exp[eé]di[eé])\s*:)/gi,
        ),
      ];
      if (bannerMatches.length > 0) {
        const lastBanner = bannerMatches[bannerMatches.length - 1];
        // Back up to the opening tag of the line if banner text is inside a <div> or <p>
        const bannerPos = containerLookbackStart + lastBanner.index;
        const tagBefore = html.slice(Math.max(searchFrom, bannerPos - 120), bannerPos).match(/<(?:div|p)\b[^>]*>\s*$/i);
        return tagBefore ? bannerPos - tagBefore[0].length : bannerPos;
      }

      // Otherwise snap back to the opening <p>, <div>, <b>, or <strong> right before the label
      const openerMatch = beforeLabel.match(/(?:<(?:div|p|font|span|b|strong)\b[^>]*>\s*)+$/i);
      if (openerMatch) {
        return labelPos - openerMatch[0].length;
      }
      return labelPos;
    }

    pos = emailIdx + targetEmail.length;
  }

  return -1;
}

/**
 * Strips any stray Gmail/Apple forward banner line right at the start of the extracted client quote.
 */
function stripForwardBanner(htmlFragment) {
  return htmlFragment
    .replace(
      /^(\s*(?:<(?:div|p|span|font|br)\b[^>]*>\s*)*)(?:-{4,}\s*(?:forwarded\s+message|message\s+transf[eé]r[eé]|original\s+message|message\s+d'origine)\s*-{4,}|(?:begin\s+forwarded\s+message|d[eé]but\s+du\s+message\s+r[eé]exp[eé]di[eé])\s*:)\s*(?:<br\s*\/?>|<\/(?:div|p|span|font)>)?/i,
      "$1",
    )
    .trimStart();
}

/**
 * Balances excess closing </div> tags at the end of a sliced HTML fragment.
 */
function balanceTrailingDivClosers(fragment) {
  const opens = (fragment.match(/<div\b[^>]*>/gi) ?? []).length;
  const closes = (fragment.match(/<\/div>/gi) ?? []).length;
  let extra = closes - opens;
  let out = fragment;
  while (extra > 0) {
    const next = out.replace(/<\/div>(\s*)$/i, "$1");
    if (next === out) break;
    out = next;
    extra--;
  }
  return out;
}

const COMPOSE_TOP_HTML =
  '<div style="font-family:Aptos,Aptos_EmbeddedFont,Aptos_MSFontService,Calibri,Helvetica,sans-serif;font-size:12pt;color:#000000;line-height:normal;margin:0;"><br></div>';
const QUOTE_START_MARKER = '<div id="reply-client-start"></div>';
const QUOTE_END_MARKER = '<div id="reply-client-end"></div>';

function stripStyleTags(html) {
  return String(html || "").replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, "");
}

function splitHtmlEnvelope(html) {
  const bodyOpenMatch = html.match(/<body\b[^>]*>/i);
  const bodyCloseMatch = html.match(/<\/body>/i);
  if (bodyOpenMatch && bodyCloseMatch && bodyCloseMatch.index > bodyOpenMatch.index) {
    const innerStart = bodyOpenMatch.index + bodyOpenMatch[0].length;
    const innerEnd = bodyCloseMatch.index;
    return {
      prefix: html.slice(0, innerStart),
      body: html.slice(innerStart, innerEnd),
      suffix: html.slice(innerEnd),
    };
  }
  return { prefix: "", body: html, suffix: "" };
}

function ensureSizeLimit(html, maxBytes) {
  const encoder = new TextEncoder();
  if (encoder.encode(html).length <= maxBytes) {
    return { html, truncated: false };
  }

  // Pass 1: remove bloated <style>, comments, and embedded data: images
  let compact = html
    .replace(/<!--[\s\S]*?-->/g, "")
    .replace(/<style\b[^>]*>[\s\S]*?<\/style>/gi, "")
    .replace(/\s+class\s*=\s*["'][^"']*["']/gi, "")
    .replace(/src\s*=\s*["']data:image\/[^"']+["']/gi, 'src=""');

  if (encoder.encode(compact).length <= maxBytes) {
    return { html: compact, truncated: false };
  }

  // Pass 2: clean plain-text fallback wrapped in minimal HTML so displayNewMessageForm never fails
  const plain = htmlToStructuredText(compact);
  const note =
    '<div style="font-style:italic;margin:0 0 8px 0;">[Corps HTML volumineux simplifié — pour conserver la mise en forme complète et les pièces jointes, utilisez « Répondre » puis cliquez sur « Répondre au client ».]</div>';
  const headerOverhead =
    encoder.encode(`${COMPOSE_TOP_HTML}${QUOTE_START_MARKER}<hr>${note}<pre></pre>${QUOTE_END_MARKER}`).length + 250;
  const budget = Math.max(1000, maxBytes - headerOverhead);

  let safeText = escapeHtml(plain);
  while (encoder.encode(safeText).length > budget && safeText.length > 200) {
    safeText = safeText.slice(0, Math.floor(safeText.length * 0.8));
  }
  if (safeText.length < escapeHtml(plain).length) {
    safeText += "\n[...]";
  }

  return {
    html: `${COMPOSE_TOP_HTML}${QUOTE_START_MARKER}<hr style="display:inline-block;width:98%">${note}<div style="white-space:pre-wrap;font-family:Segoe UI,Arial,sans-serif;font-size:10.5pt;line-height:normal">${safeText}</div>${QUOTE_END_MARKER}`,
    truncated: true,
  };
}

/**
 * Cleans the forwarded email HTML for Read mode (creates the reply htmlBody).
 * Uses a single-spaced <div> (never <p>) and strips quoted <style> blocks to avoid 1.5x line spacing.
 * Wraps the quoted thread in markers so onNewMessageCompose can move Outlook's auto-signature above the thread.
 */
function buildReadReplyHtml(rawHtml, clientBlock, options = {}) {
  const stripColleagueMessage = options.stripColleagueMessage ?? DEFAULT_CONFIG.stripColleagueMessage;
  const maxBytes = options.maxReadHtmlBytes ?? DEFAULT_CONFIG.maxReadHtmlBytes;

  const { body } = splitHtmlEnvelope(rawHtml || "");
  let quoted = body;

  if (stripColleagueMessage && clientBlock) {
    const startIdx = findHeaderStartIndexInHtml(body, clientBlock, 0);
    if (startIdx !== -1) {
      quoted = balanceTrailingDivClosers(stripForwardBanner(body.slice(startIdx)));
    }
  }

  quoted = stripStyleTags(quoted);

  const hasLeadingHr = /^\s*<hr\b/i.test(quoted);
  const separator = hasLeadingHr ? "" : '<hr style="display:inline-block;width:98%" tabindex="-1">';
  const combined = `${COMPOSE_TOP_HTML}${QUOTE_START_MARKER}${separator}${quoted}${QUOTE_END_MARKER}`;

  return ensureSizeLimit(combined, maxBytes);
}

/**
 * Extracts a balanced <div ... id="Signature">...</div> block starting at `startIdx`.
 */
function extractBalancedDiv(html, startIdx) {
  const tagRegex = /<(\/?)div\b[^>]*>/gi;
  tagRegex.lastIndex = startIdx;
  let depth = 0;
  let match;
  while ((match = tagRegex.exec(html)) !== null) {
    if (match[1] === "/") {
      depth--;
      if (depth === 0) {
        return {
          start: startIdx,
          end: match.index + match[0].length,
          content: html.slice(startIdx, match.index + match[0].length),
        };
      }
    } else {
      depth++;
    }
  }
  return null;
}

function hasVisibleHtmlContent(fragment) {
  if (!fragment) return false;
  if (/<img\b/i.test(fragment)) return true;
  const visible = decodeHtmlEntities(fragment.replace(/<[^>]+>/g, " "))
    .replace(/\u00a0/g, " ")
    .trim();
  return visible.length > 0;
}

/**
 * Reorders a draft opened by displayNewMessageForm so Outlook's auto-appended signature
 * sits ABOVE the quoted client thread (right under the compose area) instead of at the bottom.
 */
function moveTrailingSignatureAboveQuote(rawHtml, stripMarkersIfEmpty = false) {
  if (!rawHtml || !/id\s*=\s*["']reply-client-start["']/i.test(rawHtml)) {
    return { hasMarker: false, moved: false, html: rawHtml };
  }

  const { prefix, body, suffix } = splitHtmlEnvelope(rawHtml);

  const startMatch = body.match(/<div\b[^>]*id\s*=\s*["']reply-client-start["'][^>]*>\s*<\/div>/i);
  if (!startMatch) {
    return { hasMarker: false, moved: false, html: rawHtml };
  }

  const startIdx = startMatch.index;
  const startEnd = startIdx + startMatch[0].length;
  const endMatch = body.match(/<div\b[^>]*id\s*=\s*["']reply-client-end["'][^>]*>\s*<\/div>/i);

  // Case 1: both start & end markers are present — anything Outlook appended after reply-client-end is the signature
  if (endMatch && endMatch.index >= startEnd) {
    const endIdx = endMatch.index;
    const endEnd = endIdx + endMatch[0].length;
    const topPart = body.slice(0, startIdx);
    const quotePart = body.slice(startEnd, endIdx);
    const trailing = body.slice(endEnd);

    if (hasVisibleHtmlContent(trailing)) {
      const reordered = `${prefix}${topPart}${trailing}<div id="appendonsend"></div>${quotePart}${suffix}`;
      return { hasMarker: true, moved: true, html: reordered };
    }

    if (stripMarkersIfEmpty) {
      const cleaned = `${prefix}${topPart}<div id="appendonsend"></div>${quotePart}${trailing}${suffix}`;
      return { hasMarker: true, moved: false, html: cleaned };
    }

    return { hasMarker: true, moved: false, html: rawHtml };
  }

  // Case 2: fallback if Outlook stripped reply-client-end but kept <div id="Signature"> after reply-client-start
  const afterStart = body.slice(startEnd);
  const sigOpenMatch = afterStart.match(/<div\b[^>]*id\s*=\s*["']Signature["'][^>]*>/i);
  if (sigOpenMatch) {
    const absSigStart = startEnd + sigOpenMatch.index;
    const sigBlock = extractBalancedDiv(body, absSigStart);
    if (sigBlock && hasVisibleHtmlContent(sigBlock.content)) {
      const topPart = body.slice(0, startIdx);
      const quoteWithoutSig = body.slice(startEnd, sigBlock.start) + body.slice(sigBlock.end);
      const reordered = `${prefix}${topPart}${sigBlock.content}<div id="appendonsend"></div>${quoteWithoutSig}${suffix}`;
      return { hasMarker: true, moved: true, html: reordered };
    }
  }

  if (stripMarkersIfEmpty) {
    const cleaned = `${prefix}${body.slice(0, startIdx)}<div id="appendonsend"></div>${body.slice(startEnd)}${suffix}`;
    return { hasMarker: true, moved: false, html: cleaned };
  }

  return { hasMarker: true, moved: false, html: rawHtml };
}

/**
 * Cleans the draft HTML in Compose mode:
 * preserves what the user already wrote + signature at the top,
 * removes the colleague's wrapper header & note, and keeps the client's original email below.
 */
function buildComposeReplyHtml(rawHtml, clientBlock, colleagueBlock, options = {}) {
  const stripColleagueMessage = options.stripColleagueMessage ?? DEFAULT_CONFIG.stripColleagueMessage;
  if (!stripColleagueMessage || !clientBlock) {
    return rawHtml;
  }

  const { prefix, body, suffix } = splitHtmlEnvelope(rawHtml || "");

  let colleagueEndSearchStart = 0;
  let cutStart = -1;

  // 1. Prefer Outlook's explicit <div id="appendonsend"></div> marker right after user's compose area + signature
  const appendMatch = body.match(/<div\b[^>]*id\s*=\s*["']appendonsend["'][^>]*>\s*<\/div>/i);
  if (appendMatch) {
    cutStart = appendMatch.index + appendMatch[0].length;
    colleagueEndSearchStart = cutStart;
  }

  // 2. Locate colleague wrapper block if present
  let colleagueStart = -1;
  if (colleagueBlock) {
    colleagueStart = findHeaderStartIndexInHtml(body, colleagueBlock, cutStart >= 0 ? cutStart : 0);
    if (colleagueStart !== -1) {
      if (cutStart === -1) {
        cutStart = colleagueStart;
      }
      const colleagueEmail = colleagueBlock.from[0]?.toLowerCase() ?? "";
      const colleagueEmailPos = colleagueEmail
        ? body.toLowerCase().indexOf(colleagueEmail, colleagueStart)
        : -1;
      colleagueEndSearchStart =
        colleagueEmailPos !== -1 ? colleagueEmailPos + colleagueEmail.length : colleagueStart + 20;
    }
  }

  // 3. Locate client block strictly AFTER the colleague block
  const clientStart = findHeaderStartIndexInHtml(body, clientBlock, colleagueEndSearchStart);
  if (clientStart === -1) {
    return rawHtml;
  }

  // If there was no appendonsend and no colleague block, check if there's an <hr> before clientStart
  if (cutStart === -1) {
    return rawHtml;
  }

  if (clientStart <= cutStart) {
    return rawHtml;
  }

  const topPart = body.slice(0, cutStart);
  const clientPart = stripStyleTags(balanceTrailingDivClosers(stripForwardBanner(body.slice(clientStart))));
  const hasLeadingHr = /^\s*<hr\b/i.test(clientPart);
  const separator = hasLeadingHr ? "" : '<hr style="display:inline-block;width:98%" tabindex="-1">';

  return `${prefix}${topPart}${separator}${clientPart}${suffix}`;
}

/**
 * End-to-end analysis for either Read or Compose mode.
 */
function analyzeForwardedEmail({
  mode,
  htmlBody,
  textBody,
  currentSubject,
  selfEmail,
  colleagueEmails = [],
  config = {},
}) {
  const mergedConfig = { ...DEFAULT_CONFIG, ...config };

  // Prefer structured text from HTML (preserves mailto: addresses!) with plain-text fallback
  const structuredFromHtml = htmlToStructuredText(htmlBody);
  let blocks = parseHeaderBlocks(structuredFromHtml);
  if (blocks.length === 0 && textBody) {
    blocks = parseHeaderBlocks(textBody);
  }

  const { clientBlock, colleagueBlock, colleagueEmail } = selectClientBlock(blocks, {
    mode,
    selfEmail,
    colleagueEmails,
  });

  if (!clientBlock || clientBlock.from.length === 0) {
    return {
      ok: false,
      reason: "no_client_found",
      blocks,
    };
  }

  const recipients = computeRecipients({
    clientBlock,
    selfEmail,
    colleagueEmail,
    colleagueMode: mergedConfig.colleagueMode,
  });

  if (recipients.to.length === 0) {
    return {
      ok: false,
      reason: "no_recipient_after_filtering",
      blocks,
      clientBlock,
    };
  }

  const subject = buildReplySubject(clientBlock, currentSubject);

  if (mode === "read") {
    const { html, truncated } = buildReadReplyHtml(htmlBody, clientBlock, mergedConfig);
    return {
      ok: true,
      to: recipients.to,
      cc: recipients.cc,
      bcc: recipients.bcc,
      subject,
      htmlBody: html,
      truncated,
      clientBlock,
      colleagueEmail,
    };
  }

  const updatedHtml = buildComposeReplyHtml(htmlBody, clientBlock, colleagueBlock, mergedConfig);
  return {
    ok: true,
    to: recipients.to,
    cc: recipients.cc,
    bcc: recipients.bcc,
    subject,
    htmlBody: updatedHtml,
    truncated: false,
    clientBlock,
    colleagueBlock,
    colleagueEmail,
  };
}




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
async function replyToClientFromRead(event) {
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
async function replyToClientFromCompose(event) {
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
async function onNewMessageCompose(event) {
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

})();
