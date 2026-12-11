# Répondre au client — Extension Outlook

Extension Outlook (Office.js) qui ajoute un bouton **« Répondre au client »** dans la barre d'actions en **mode lecture** et en **mode composition** (Nouveau Outlook bureau & Outlook Web).

Quand un collègue te transfère un e-mail client :
- **À** reçoit le client d'origine (+ les autres destinataires `À` du mail client hors toi et ton collègue),
- **Cc** reçoit ton collègue + tous les `Cc` d'origine du client (sans doublons, sans toi),
- **Objet** passe en `RE: <sujet d'origine>`,
- **Corps** retire le petit mot du collègue et l'en-tête de transfert pour ne citer que le mail du client.

## Déploiement sur GitHub Pages (zéro serveur local)

`manifest.xml` est pré-configuré pour `https://mikael-leger.github.io/outlook-reply-client`.

```bash
cd /home/mikael/projects/outlook-reply-client
gh repo create outlook-reply-client --public --source=. --remote=origin --push
gh api -X POST repos/Mikael-Leger/outlook-reply-client/pages -f source[branch]=main -f source[path]=/
```

Une fois la page `https://mikael-leger.github.io/outlook-reply-client/` en ligne (environ 30 secondes) :

1. Ouvre **[https://aka.ms/olksideload](https://aka.ms/olksideload)** dans ton navigateur.
2. Va dans **Mes compléments** → tout en bas **Compléments personnalisés** → **Ajouter à partir d'un fichier…**
3. Sélectionne `manifest.xml` (ou télécharge-le depuis la page GitHub Pages) et clique sur **Installer**.
4. Le bouton apparaît dans Outlook Web puis se synchronise automatiquement dans le **Nouveau Outlook bureau** (1 à 5 minutes / redémarrage d'Outlook).

> Pour changer d'URL d'hébergement : `npm run set-url https://mon-domaine.tld/chemin && npm run validate`

## Utilisation au quotidien

- **En mode lecture (1 clic)** : ouvre le mail transféré → icône **Applications** (4 carrés) ou **…** → **Répondre au client**. *(Astuce : épingle-le via Paramètres → Courrier → Personnaliser les actions.)*
- **En mode composition (gros mails ou pièces jointes)** :
  - Clique sur **Répondre** (ou **Transférer** pour garder les pièces jointes du mail d'origine),
  - Clique sur **Applications → Répondre au client** : `À`, `Cc`, `Objet` et le corps cité sont mis à jour sur place en gardant ta réponse et ta signature.

## Personnalisation

Modifie `src/config.js` puis `git commit && git push` (GitHub Pages se met à jour tout seul sans réimporter `manifest.xml`) :
- `colleagueMode`: `"cc"` (par défaut), `"bcc"` ou `"remove"`
- `stripColleagueMessage`: `true` (par défaut) ou `false`

## Développement local & tests

```bash
npm test                                    # Tests unitaires
npm run validate                            # Validation XSD Microsoft de manifest.xml
npm run set-url https://localhost:3000      # Basculer le manifest en local
npm start                                   # Serveur HTTPS local
```
