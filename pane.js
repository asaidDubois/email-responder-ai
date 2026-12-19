'use strict';
(() => {
  const samples = Object.freeze({
    meeting: { subject: '[PILOTE OUTLOOK] Horaire de jeudi', from: 'Camille', body: 'Es-tu disponible jeudi à 10 h pour notre réunion?\n\nPeux-tu aussi confirmer si on se parle en visioconférence?', template: 'Je te reviens pour confirmer l’heure de la réunion de jeudi et le format de la rencontre.' },
    guide: { subject: '[PILOTE OUTLOOK] Guide de démarrage', from: 'Alex', body: 'Peux-tu relire le guide de démarrage avant mardi?\n\nVeux-tu que je t’envoie aussi la liste de vérification?', template: 'Je te reviens pour la relecture du guide et la liste de vérification.' },
  });
  const el = id => document.getElementById(id);
  const status = text => { el('status').textContent = text; };
  const normalize = text => text.normalize('NFC').replace(/\s+/gu, ' ').trim();
  const item = () => office?.context?.mailbox?.item;
  const validId = id => typeof id === 'string' && id.length > 0;
  const sameItem = (id, subject) => validId(id) && item()?.itemId === id && item()?.subject === subject;
  let office = null, mode = 'starting', loaded = null, request = 0;
  const toHtml = text => '<div>' + text.replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])).replace(/\r\n|\r|\n/g, '<br>') + '</div>';
  function reset() {
    request++; loaded = null;
    for (const id of ['message', 'output', 'confirm']) el(id).hidden = true;
    for (const id of ['subject', 'message']) el(id).textContent = '';
    for (const id of ['idea', 'draft']) el(id).value = '';
    el('idea').disabled = el('generate').disabled = true;
    el('reply').disabled = false;
  }
  function hasReply() {
    return !!(office?.context?.requirements?.isSetSupported('Mailbox', '1.9') && typeof item()?.displayReplyFormAsync === 'function');
  }
  function show(sample, body, id = null) {
    loaded = { sample, id };
    el('subject').textContent = sample.subject;
    el('message').textContent = body;
    el('message').hidden = false;
    el('idea').disabled = el('generate').disabled = false;
    status(mode === 'outlook' ? 'Courriel fictif vérifié.' : 'Mode navigateur. Aucun accès à Outlook.');
  }
  function demo() {
    mode = 'demo';
    reset(); el('demo-controls').hidden = false; el('load').hidden = true;
    const sample = samples[el('example').value];
    show(sample, sample.body);
  }
  el('example').addEventListener('change', () => {
    if ((el('idea').value || el('draft').value) && !window.confirm('Changer d’exemple efface ton idée et ton brouillon. Continuer?')) {
      el('example').value = Object.keys(samples).find(key => samples[key] === loaded?.sample) || 'meeting'; return;
    }
    demo();
  });
  el('load').addEventListener('click', () => {
    if ((el('idea').value || el('draft').value) && !window.confirm('Recharger efface ton idée et ton brouillon. Continuer?')) return;
    reset();
    const current = item();
    const sample = Object.values(samples).find(candidate => current?.subject === candidate.subject);
    if (!sample || !validId(current?.itemId) || !current?.body || current.itemType !== office.MailboxEnums.ItemType.Message) {
      status('Ouvre l’un des deux courriels fictifs de test. Le corps de ce message n’a pas été lu.'); return;
    }
    const id = current.itemId, stamp = request;
    const options = office.MailboxEnums.BodyMode?.HostConfig ? { bodyMode: office.MailboxEnums.BodyMode.HostConfig } : {};
    status('Lecture du courriel fictif…');
    try {
      current.body.getAsync(office.CoercionType.Text, options, result => {
        if (stamp !== request) return;
        if (!sameItem(id, sample.subject)) { reset(); status('Le message a changé. Charge-le de nouveau.'); return; }
        if (result.status !== office.AsyncResultStatus.Succeeded || typeof result.value !== 'string') {
          status('Outlook n’a pas fourni le corps du courriel.'); return;
        }
        if (normalize(result.value) !== normalize(sample.body)) {
          status('Le texte ne correspond pas au courriel fictif attendu. Outlook peut avoir inclus du texte cité ou un fil. Aucun brouillon créé.'); return;
        }
        show(sample, result.value, id);
      });
    } catch (_) { status('Impossible de lire le courriel avec cette version d’Outlook.'); }
  });
  function generate() {
    if (!loaded || (mode === 'outlook' && !sameItem(loaded.id, loaded.sample.subject))) {
      reset(); status('Le message a changé. Charge-le de nouveau.'); return;
    }
    const idea = el('idea').value.trim();
    const sentence = idea ? idea.charAt(0).toLocaleUpperCase('fr-CA') + idea.slice(1) : '';
    el('draft').value = `Bonjour ${loaded.sample.from},\n\nMerci pour ton message.\n\n${sentence ? sentence + (/[.!?…]$/.test(sentence) ? '' : '.') + '\n\n' : ''}${loaded.sample.template}\n\nBonne journée!`;
    el('output').hidden = false; el('confirm').hidden = true;
    el('reply').hidden = mode !== 'outlook' || !hasReply();
    el('hint').textContent = mode === 'outlook' && !hasReply() ? 'Cette version ne permet pas au pilote d’ouvrir la réponse. Tu peux copier ton brouillon manuellement.' : 'Tu peux modifier ce texte. Il ne sera pas envoyé par le complément.';
    el('draft').focus(); status('Brouillon simulé prêt.');
  }
  el('generate').addEventListener('click', () => { if (!el('output').hidden && el('draft').value) { el('confirm').hidden = false; el('cancel').focus(); } else generate(); });
  el('replace').addEventListener('click', generate);
  el('cancel').addEventListener('click', () => { el('confirm').hidden = true; el('draft').focus(); });
  el('idea').addEventListener('input', () => { el('confirm').hidden = true; });
  el('reply').addEventListener('click', () => {
    if (mode !== 'outlook' || !loaded || !sameItem(loaded.id, loaded.sample.subject) || !hasReply()) {
      status('La réponse n’a pas été ouverte. Vérifie le courriel de test actif.'); return;
    }
    const text = el('draft').value.trim();
    if (!text || text.length > 5000) { status('Le brouillon est vide ou trop long.'); return; }
    const html = toHtml(text);
    if (new TextEncoder().encode(html).length > 32000) { status('Le brouillon est trop long pour Outlook.'); return; }
    const stamp = request;
    el('reply').disabled = true;
    try {
      item().displayReplyFormAsync({ htmlBody: html }, result => {
        if (stamp !== request) return;
        el('reply').disabled = false;
        status(result.status === office.AsyncResultStatus.Succeeded ? 'Réponse ouverte dans Outlook. Aucun envoi.' : 'Outlook n’a pas ouvert la réponse. Tu peux copier ton brouillon manuellement.');
      });
    } catch (_) { el('reply').disabled = false; status('Outlook n’a pas ouvert la réponse.'); }
  });
  const timeout = setTimeout(() => { if (mode === 'starting') demo(); }, 1500);
  if (window.Office?.onReady) {
    window.Office.onReady(info => {
      clearTimeout(timeout);
      if (info.host !== window.Office.HostType.Outlook) { if (mode === 'starting') demo(); return; }
      office = window.Office; mode = 'outlook'; reset();
      el('demo-controls').hidden = true; el('load').hidden = false;
      status('Ouvre un courriel fictif, puis charge-le dans le volet.');
    });
  } else { clearTimeout(timeout); demo(); }
})();
