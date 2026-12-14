import assert from "node:assert/strict";
import { describe, it } from "node:test";
import {
  analyzeForwardedEmail,
  buildReplySubject,
  htmlToStructuredText,
  moveTrailingSignatureAboveQuote,
  parseHeaderBlocks,
} from "../src/parser.js";

describe("Outlook Reply Client — parser & cleaner", () => {
  it("Mode lecture : Outlook FR avec divRplyFwdMsg, CC client et note du collègue", () => {
    const htmlBody = `
      <html><body>
        <div>Salut Mikael, tu peux t'occuper de ce client stp ? Merci !</div>
        <div><br></div>
        <hr style="display:inline-block;width:98%" tabindex="-1">
        <div id="divRplyFwdMsg" dir="ltr">
          <font face="Calibri, sans-serif" style="font-size:11pt">
            <b>De :</b> Jean Dupont &lt;jean.dupont@client.fr&gt;<br>
            <b>Envoyé :</b> jeudi 10 décembre 2026 14:22<br>
            <b>À :</b> Paul Collègue &lt;paul@boite.fr&gt;; Sophie Client &lt;sophie@client.fr&gt;<br>
            <b>Cc :</b> Compta Client &lt;compta@client.fr&gt;; Mikael &lt;mikael@boite.fr&gt;<br>
            <b>Objet :</b> Demande de devis #42
          </font>
        </div>
        <div>Bonjour Paul, pouvez-vous nous envoyer le devis mis à jour ?</div>
      </body></html>
    `;

    const res = analyzeForwardedEmail({
      mode: "read",
      htmlBody,
      textBody: "",
      currentSubject: "TR: Demande de devis #42",
      selfEmail: "mikael@boite.fr",
      colleagueEmails: ["paul@boite.fr"],
    });

    assert.equal(res.ok, true);
    assert.deepEqual(res.to, ["jean.dupont@client.fr", "sophie@client.fr"]);
    assert.deepEqual(res.cc, ["paul@boite.fr", "compta@client.fr"]);
    assert.deepEqual(res.bcc, []);
    assert.equal(res.subject, "RE: Demande de devis #42");
    assert.equal(res.truncated, false);
    assert.doesNotMatch(res.htmlBody, /tu peux t'occuper de ce client/i);
    assert.match(res.htmlBody, /pouvez-vous nous envoyer le devis/i);
    assert.match(res.htmlBody, /divRplyFwdMsg/);
  });

  it("Mode lecture : Outlook Classic avec liens mailto (sans email visible dans le texte)", () => {
    const htmlBody = `
      <div>Fyi, can you reply?</div>
      <div style="border:none;border-top:solid #E1E1E1 1.0pt;padding:3.0pt 0cm 0cm 0cm">
        <p class="MsoNormal">
          <b>From:</b> <a href="mailto:alice@external.io">Alice Martin</a><br>
          <b>Sent:</b> Thursday, December 10, 2026 10:00 AM<br>
          <b>To:</b> <a href="mailto:bob@company.com">Bob Colleague</a><br>
          <b>Cc:</b> <a href="mailto:cfo@external.io">CFO</a><br>
          <b>Subject:</b> Contract renewal
        </p>
      </div>
      <p>Hi Bob, let's renew our contract.</p>
    `;

    const res = analyzeForwardedEmail({
      mode: "read",
      htmlBody,
      textBody: "",
      currentSubject: "FW: Contract renewal",
      selfEmail: "me@company.com",
      colleagueEmails: ["bob@company.com"],
    });

    assert.equal(res.ok, true);
    assert.deepEqual(res.to, ["alice@external.io"]);
    assert.deepEqual(res.cc, ["bob@company.com", "cfo@external.io"]);
    assert.equal(res.subject, "RE: Contract renewal");
    assert.doesNotMatch(res.htmlBody, /Fyi, can you reply/i);
    assert.match(res.htmlBody, /let's renew our contract/i);
  });

  it("Mode composition (après Répondre) : garde la réponse et la signature, supprime le transfert du collègue", () => {
    const htmlBody = `
      <html><body>
        <div>Bonjour Jean, voici le devis mis à jour.</div>
        <div id="Signature">Cordialement, Mikael</div>
        <div id="appendonsend"></div>
        <hr style="display:inline-block;width:98%" tabindex="-1">
        <div id="divRplyFwdMsg" dir="ltr">
          <b>De :</b> Paul Collègue &lt;paul@boite.fr&gt;<br>
          <b>Envoyé :</b> jeudi 10 décembre 2026 15:00<br>
          <b>À :</b> Mikael &lt;mikael@boite.fr&gt;<br>
          <b>Objet :</b> TR: Question facture 99
        </div>
        <div>Salut Mikael, c'est un client sensible, réponds-lui gentiment !</div>
        <hr style="display:inline-block;width:98%" tabindex="-1">
        <div id="divRplyFwdMsg" dir="ltr">
          <b>De :</b> Jean Client &lt;jean@acme.fr&gt;<br>
          <b>Envoyé :</b> jeudi 10 décembre 2026 14:10<br>
          <b>À :</b> Paul Collègue &lt;paul@boite.fr&gt;<br>
          <b>Cc :</b> Direction &lt;dir@acme.fr&gt;<br>
          <b>Objet :</b> Question facture 99
        </div>
        <div>Bonjour, je ne comprends pas la ligne 3 de la facture 99.</div>
      </body></html>
    `;

    const res = analyzeForwardedEmail({
      mode: "compose",
      htmlBody,
      textBody: "",
      currentSubject: "RE: TR: Question facture 99",
      selfEmail: "mikael@boite.fr",
      colleagueEmails: ["paul@boite.fr"],
    });

    assert.equal(res.ok, true);
    assert.deepEqual(res.to, ["jean@acme.fr"]);
    assert.deepEqual(res.cc, ["paul@boite.fr", "dir@acme.fr"]);
    assert.equal(res.subject, "RE: Question facture 99");
    assert.match(res.htmlBody, /Bonjour Jean, voici le devis mis à jour/);
    assert.match(res.htmlBody, /Cordialement, Mikael/);
    assert.doesNotMatch(res.htmlBody, /client sensible/i);
    assert.doesNotMatch(res.htmlBody, /TR: Question facture 99/);
    assert.match(res.htmlBody, /ligne 3 de la facture 99/);
  });

  it("Mode composition (après Transférer, À vide) : détecte le collègue depuis le bloc 1 et le met en CC", () => {
    const htmlBody = `
      <div>Bonjour Jean, voici les pièces jointes.</div>
      <div id="appendonsend"></div>
      <hr style="display:inline-block;width:98%">
      <div id="divRplyFwdMsg">
        <b>De :</b> Paul &lt;paul@boite.fr&gt;<br>
        <b>Envoyé :</b> jeudi 10 décembre 2026 15:00<br>
        <b>À :</b> Mikael &lt;mikael@boite.fr&gt;<br>
        <b>Objet :</b> TR: Pièces jointes projet
      </div>
      <div>Voici le mail avec les PJ.</div>
      <hr style="display:inline-block;width:98%">
      <div id="divRplyFwdMsg">
        <b>De :</b> Jean &lt;jean@acme.fr&gt;<br>
        <b>Envoyé :</b> jeudi 10 décembre 2026 14:00<br>
        <b>À :</b> Paul &lt;paul@boite.fr&gt;<br>
        <b>Cc :</b> Assistante &lt;assist@acme.fr&gt;<br>
        <b>Objet :</b> Pièces jointes projet
      </div>
      <div>Ci-joint les plans.</div>
    `;

    const res = analyzeForwardedEmail({
      mode: "compose",
      htmlBody,
      textBody: "",
      currentSubject: "TR: TR: Pièces jointes projet",
      selfEmail: "mikael@boite.fr",
      colleagueEmails: [], // Vide après un clic sur Transférer
    });

    assert.equal(res.ok, true);
    assert.deepEqual(res.to, ["jean@acme.fr"]);
    assert.deepEqual(res.cc, ["paul@boite.fr", "assist@acme.fr"]);
    assert.equal(res.subject, "RE: Pièces jointes projet");
    assert.doesNotMatch(res.htmlBody, /Voici le mail avec les PJ/);
    assert.match(res.htmlBody, /Ci-joint les plans/);
  });

  it("Mode composition : idempotent si cliqué une deuxième fois (ne descend pas au fil encore plus ancien)", () => {
    const alreadyCleanedHtml = `
      <div>Bonjour Jean,</div>
      <div id="appendonsend"></div>
      <hr style="display:inline-block;width:98%">
      <div id="divRplyFwdMsg">
        <b>De :</b> Jean &lt;jean@acme.fr&gt;<br>
        <b>Envoyé :</b> jeudi 10 décembre 2026 14:00<br>
        <b>À :</b> Paul &lt;paul@boite.fr&gt;<br>
        <b>Cc :</b> Assistante &lt;assist@acme.fr&gt;<br>
        <b>Objet :</b> Projet Alpha
      </div>
      <div>Dernier message du client.</div>
      <hr>
      <div id="divRplyFwdMsg">
        <b>De :</b> Ancien Contact &lt;old@autre.fr&gt;<br>
        <b>Envoyé :</b> lundi 1 décembre 2026 09:00<br>
        <b>À :</b> Jean &lt;jean@acme.fr&gt;<br>
        <b>Objet :</b> Projet Alpha
      </div>
      <div>Message très ancien.</div>
    `;

    const res = analyzeForwardedEmail({
      mode: "compose",
      htmlBody: alreadyCleanedHtml,
      textBody: "",
      currentSubject: "RE: Projet Alpha",
      selfEmail: "mikael@boite.fr",
      colleagueEmails: ["jean@acme.fr"], // Déjà remplacé par le client !
    });

    assert.equal(res.ok, true);
    // Doit rester sur Jean (pas descendre vers old@autre.fr)
    assert.deepEqual(res.to, ["jean@acme.fr"]);
  });

  it("Gmail transféré : nettoie la bannière Forwarded message et extrait To/Cc", () => {
    const htmlBody = `
      <div dir="ltr">Regarde ça stp<br><br>
        <div class="gmail_quote">
          <div dir="ltr" class="gmail_attr">
            ---------- Forwarded message ---------<br>
            De : <strong class="gmail_sendername">Claire Client</strong> &lt;claire@client.be&gt;<br>
            Date: jeu. 10 déc. 2026 à 11:30<br>
            Subject: Besoin d'intervention<br>
            To: Collègue &lt;collegue@boite.be&gt;<br>
            Cc: Manager &lt;manager@client.be&gt;<br>
          </div>
          <br>
          <div>Pouvez-vous intervenir demain ?</div>
        </div>
      </div>
    `;

    const res = analyzeForwardedEmail({
      mode: "read",
      htmlBody,
      textBody: "",
      currentSubject: "Fwd: Besoin d'intervention",
      selfEmail: "moi@boite.be",
      colleagueEmails: ["collegue@boite.be"],
    });

    assert.equal(res.ok, true);
    assert.deepEqual(res.to, ["claire@client.be"]);
    assert.deepEqual(res.cc, ["collegue@boite.be", "manager@client.be"]);
    assert.equal(res.subject, "RE: Besoin d'intervention");
    assert.doesNotMatch(res.htmlBody, /Regarde ça stp/);
    assert.doesNotMatch(res.htmlBody, /Forwarded message/);
    assert.match(res.htmlBody, /Pouvez-vous intervenir demain/);
  });

  it("Néerlandais & Allemand : supporte Van/Aan/Onderwerp et Von/An/Betreff", () => {
    const nlText = `
      Kun je dit opvolgen?

      Van: Jan Klant <jan@klant.nl>
      Verzonden: donderdag 10 december 2026 09:15
      Aan: Collega <collega@bedrijf.nl>
      Cc: Info <info@klant.nl>
      Onderwerp: Offerte aanvraag
    `;
    const nlBlocks = parseHeaderBlocks(nlText);
    assert.equal(nlBlocks.length, 1);
    assert.deepEqual(nlBlocks[0].from, ["jan@klant.nl"]);
    assert.deepEqual(nlBlocks[0].cc, ["info@klant.nl"]);
    assert.equal(nlBlocks[0].subject, "Offerte aanvraag");

    const deText = `
      Von: Hans Kunde <hans@kunde.de>
      Gesendet: Donnerstag, 10. Dezember 2026 09:15
      An: Kollege <kollege@firma.de>
      Kopie: Buchhaltung <buch@kunde.de>
      Betreff: Rückfrage Rechnung
    `;
    const deBlocks = parseHeaderBlocks(deText);
    assert.equal(deBlocks.length, 1);
    assert.deepEqual(deBlocks[0].from, ["hans@kunde.de"]);
    assert.deepEqual(deBlocks[0].cc, ["buch@kunde.de"]);
    assert.equal(deBlocks[0].subject, "Rückfrage Rechnung");
  });

  it("Options colleagueMode = remove et bcc + déduplication insensible à la casse", () => {
    const htmlBody = `
      <div id="divRplyFwdMsg">
        <b>De :</b> Client &lt;Client@Acme.fr&gt;<br>
        <b>À :</b> Collègue &lt;PAUL@boite.fr&gt;<br>
        <b>Cc :</b> client@acme.fr; autre@acme.fr; AUTRE@acme.fr<br>
        <b>Objet :</b> Test
      </div>
    `;

    const removed = analyzeForwardedEmail({
      mode: "read",
      htmlBody,
      currentSubject: "TR: Test",
      selfEmail: "moi@boite.fr",
      colleagueEmails: ["paul@boite.fr"],
      config: { colleagueMode: "remove" },
    });
    assert.deepEqual(removed.to, ["Client@Acme.fr"]);
    assert.deepEqual(removed.cc, ["autre@acme.fr"]);
    assert.deepEqual(removed.bcc, []);

    const bcc = analyzeForwardedEmail({
      mode: "read",
      htmlBody,
      currentSubject: "TR: Test",
      selfEmail: "moi@boite.fr",
      colleagueEmails: ["paul@boite.fr"],
      config: { colleagueMode: "bcc" },
    });
    assert.deepEqual(bcc.to, ["Client@Acme.fr"]);
    assert.deepEqual(bcc.cc, ["autre@acme.fr"]);
    assert.deepEqual(bcc.bcc, ["paul@boite.fr"]);
  });

  it("Mode lecture : reste sous la limite de 32 Ko même avec un énorme corps HTML", () => {
    const hugeNoise = `<style>${".a{color:red}".repeat(2000)}</style>` + "<p>Blabla client</p>".repeat(3000);
    const htmlBody = `
      <div>Note interne</div>
      <div id="divRplyFwdMsg">
        <b>De :</b> Client &lt;client@grosmail.fr&gt;<br>
        <b>À :</b> Paul &lt;paul@boite.fr&gt;<br>
        <b>Objet :</b> Gros mail
      </div>
      ${hugeNoise}
    `;

    const res = analyzeForwardedEmail({
      mode: "read",
      htmlBody,
      currentSubject: "TR: Gros mail",
      selfEmail: "moi@boite.fr",
      colleagueEmails: ["paul@boite.fr"],
    });

    assert.equal(res.ok, true);
    assert.equal(res.truncated, true);
    assert.ok(new TextEncoder().encode(res.htmlBody).length <= 28000);
  });

  it("Mail non transféré : renvoie ok=false avec reason=no_client_found", () => {
    const res = analyzeForwardedEmail({
      mode: "read",
      htmlBody: "<div>Bonjour, on mange ensemble ce midi ?</div>",
      textBody: "Bonjour, on mange ensemble ce midi ?",
      currentSubject: "Déjeuner",
      selfEmail: "moi@boite.fr",
      colleagueEmails: ["paul@boite.fr"],
    });

    assert.equal(res.ok, false);
    assert.equal(res.reason, "no_client_found");
  });

  it("buildReplySubject nettoie les préfixes multiples TR:/FW:/RE:", () => {
    assert.equal(buildReplySubject({ subject: "TR: FW: RE: Devis 2026" }, ""), "RE: Devis 2026");
    assert.equal(buildReplySubject({ subject: null }, "Fwd: TR: Urgence"), "RE: Urgence");
  });

  it("htmlToStructuredText gère les <b>De</b> : séparés et les entités HTML", () => {
    const txt = htmlToStructuredText("<p><b>De</b>&nbsp;: Jean &lt;jean@test.fr&gt;<br><b>Objet</b> : Bonjour</p>");
    assert.match(txt, /De\s*:\s*Jean <jean@test.fr>/);
    assert.match(txt, /Objet\s*:\s*Bonjour/);
  });

  it("Mode lecture : utilise un <div> interligne simple (jamais <p>) et retire les <style> du mail cité", () => {
    const htmlBody = `
      <div>Note du collègue</div>
      <div id="divRplyFwdMsg">
        <b>De :</b> Client &lt;client@acme.fr&gt;<br>
        <b>À :</b> Paul &lt;paul@boite.fr&gt;<br>
        <b>Objet :</b> Interligne
      </div>
      <style>p, div { line-height: 1.5 !important; margin-bottom: 12pt; }</style>
      <div>Texte du client</div>
    `;

    const res = analyzeForwardedEmail({
      mode: "read",
      htmlBody,
      currentSubject: "TR: Interligne",
      selfEmail: "moi@boite.fr",
      colleagueEmails: ["paul@boite.fr"],
    });

    assert.equal(res.ok, true);
    assert.ok(!res.htmlBody.startsWith("<p>"));
    assert.match(res.htmlBody, /^<div[^>]*line-height:normal;margin:0;[^>]*><br><\/div>/);
    assert.doesNotMatch(res.htmlBody, /<style\b/i);
    assert.match(res.htmlBody, /id="reply-client-start"/);
    assert.match(res.htmlBody, /id="reply-client-end"/);
  });

  it("moveTrailingSignatureAboveQuote déplace la signature ajoutée en bas par Outlook au-dessus du fil", () => {
    const htmlWithSignatureAtBottom = `
      <html><body>
        <div style="line-height:normal;margin:0;"><br></div>
        <div id="reply-client-start"></div>
        <hr style="display:inline-block;width:98%">
        <div id="divRplyFwdMsg"><b>De :</b> Client &lt;client@acme.fr&gt;</div>
        <div>Tout le fil de discussion du client...</div>
        <div id="reply-client-end"></div>
        <div id="Signature"><div>Cordialement,<br><strong>Mikael</strong></div></div>
      </body></html>
    `;

    const res = moveTrailingSignatureAboveQuote(htmlWithSignatureAtBottom);
    assert.equal(res.hasMarker, true);
    assert.equal(res.moved, true);
    assert.doesNotMatch(res.html, /reply-client-start/);
    assert.doesNotMatch(res.html, /reply-client-end/);

    const sigIdx = res.html.indexOf('id="Signature"');
    const appendIdx = res.html.indexOf('id="appendonsend"');
    const hrIdx = res.html.indexOf("<hr");
    const quoteIdx = res.html.indexOf("Tout le fil de discussion du client");

    assert.ok(sigIdx > 0);
    assert.ok(sigIdx < appendIdx);
    assert.ok(appendIdx < hrIdx);
    assert.ok(hrIdx < quoteIdx);
  });

  it("moveTrailingSignatureAboveQuote ne touche pas aux e-mails normaux sans marqueur", () => {
    const normalDraft = '<div>Bonjour,</div><div id="Signature">Mikael</div>';
    const res = moveTrailingSignatureAboveQuote(normalDraft);
    assert.equal(res.hasMarker, false);
    assert.equal(res.moved, false);
    assert.equal(res.html, normalDraft);
  });
});
