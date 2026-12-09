/* Outlook Keyword Guard: no message data is transmitted or stored. */
(function () {
  'use strict';
  const BLOCKED_WORDS = [
  'croissant',
  'pain au chocolat'];
  function getAsync(field) {
    return new Promise((resolve, reject) => {
      field.getAsync(function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value || '');
        else reject(new Error('Impossible de lire le contenu Outlook'));
      });
    });
  }
  function normalize(s) { return String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLocaleLowerCase('fr'); }
  function plainText(html) { return String(html).replace(/<[^>]*>/g, ' '); }
  async function checkBeforeSend(event) {
    try {
      const item = Office.context.mailbox.item;
      const [subject, body] = await Promise.all([
        getAsync(item.subject),
        new Promise((resolve, reject) => item.body.getAsync(Office.CoercionType.Text, r => {
          if (r.status === Office.AsyncResultStatus.Succeeded) resolve(r.value || '');
          else reject(new Error('Impossible de lire le corps'));
        }))
      ]);
      const content = normalize(subject + '\n' + body);
      const match = BLOCKED_WORDS.find(word => word && content.includes(normalize(word)));
      if (match) {
        event.completed({ allowEvent: false, errorMessage: 'Envoi bloque : le mot interdit "' + match + '" figure dans le message ou invitation. Corrige-le avant de renvoyer.' });
      } else {
        event.completed({ allowEvent: true });
      }
    } catch (err) {
      event.completed({ allowEvent: false, errorMessage: 'Controle impossible : ' + err.message + '. Envoi annule par precaution.' });
    }
  }
  Office.onReady(() => {
    Office.actions.associate('checkBeforeSend', checkBeforeSend);
  });
})();
