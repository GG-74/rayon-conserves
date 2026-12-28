/**
 * Rayon conserves : reçoit le stock du téléphone et l'écrit dans ce classeur,
 * et envoie les mails préparés dans l'application.
 * Le script n'a accès qu'à ce classeur ; il ne peut pas lire les mails.
 * @OnlyCurrentDoc
 */
const SITE = 'https://gg-74.github.io/rayon-conserves/'
const CONSIGNES = {stop: 'Arrêter les commandes', baisse: 'Réduire les commandes', commander: 'À commander', date: 'Date courte, à écouler', info: 'À signaler'}
const OPERATIONS = {entree: 'Entrée', sortie: 'Mise en rayon', perte: 'Casse', compte: 'Comptage', mail: 'Mail aux responsables', mailcasse: 'Mail de casse', mailecart: 'Message sur un produit', import: 'Ajout depuis Drive'}

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Rayon conserves').addItem('Relier un téléphone', 'relier').addToUi()
}

/** Crée une nouvelle clé et affiche le lien à ouvrir sur le téléphone. L'ancien lien cesse de marcher. */
function relier() {
  const url = PropertiesService.getScriptProperties().getProperty('url')
  if (!url) throw new Error('Ouvrez une fois l’adresse de l’application Web, puis recommencez.')
  const cle = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '')
  PropertiesService.getScriptProperties().setProperty('cle', cle)
  const lien = SITE + '#drive=' + Utilities.base64EncodeWebSafe(JSON.stringify({url: url, cle: cle})).replace(/=+$/, '')
  preparer()
  const f = feuille('Connexion')
  f.clear()
  // Plusieurs lignes vides au-dessus : sur téléphone, la barre du titre peut cacher les premières.
  f.getRange(12, 1, 3, 1).setValues([['Ouvrez ce lien sur votre téléphone, dans Chrome :'], [lien], ['Ce lien est secret. Cet onglet disparaît dès que le téléphone est relié.']])
  f.getRange(13, 1).setFontSize(18)
  f.setColumnWidth(1, 700)
  SpreadsheetApp.getActive().setActiveSheet(f)
}

/** Largeurs lisibles, et retrait de la première feuille si elle est vide. */
function preparer() {
  const s = SpreadsheetApp.getActive(), stock = feuille('Stock'), h = feuille('Historique')
  ;[120, 280, 140, 90, 120, 80, 140, 180, 220, 140].forEach((l, i) => stock.setColumnWidth(i + 1, l))
  ;[90, 70, 200, 280, 120, 70, 70].forEach((l, i) => h.setColumnWidth(i + 1, l))
  s.getSheets().forEach(f => { if (/^(Feuille|Sheet) ?1$/.test(f.getName()) && !f.getLastRow()) s.deleteSheet(f) })
}

/** Seule une vraie visite connaît l'adresse publiée (/exec) : on la note pour relier(). */
function doGet() {
  const url = ScriptApp.getService().getUrl()
  if (/\/exec$/.test(url)) PropertiesService.getScriptProperties().setProperty('url', url)
  return ContentService.createTextOutput('Rayon conserves')
}

function doPost(e) {
  let r
  const verrou = LockService.getScriptLock()
  try {
    verrou.waitLock(20000)
    r = traiter(JSON.parse(e.postData.contents))
  } catch (x) {
    r = {ok: false, erreur: 'interne'}
  } finally {
    verrou.releaseLock()
  }
  return ContentService.createTextOutput(JSON.stringify(r)).setMimeType(ContentService.MimeType.JSON)
}

function traiter(d) {
  const props = PropertiesService.getScriptProperties()
  const cle = props.getProperty('cle')
  if (!cle || !d || d.cle !== cle) return {ok: false, erreur: 'cle'}
  if (d.action === 'mail') return envoyerMail(d)
  const garde = lireSauvegarde()
  if (d.action === 'importer') return {ok: true, produits: lireImport().filter(l => !l.ajoute)}
  if (d.action === 'lire') return {ok: true, sauvegarde: garde}
  if (d.action !== 'ecrire' || !d.docs || typeof d.docs !== 'object' || !d.appareil) return {ok: false, erreur: 'demande'}
  const produits = [], jours = []
  Object.keys(d.docs).forEach(k => {
    if (k.indexOf('produits/') === 0) produits.push(d.docs[k])
    if (k.indexOf('mouvements/') === 0) jours.push(d.docs[k])
  })
  const ancien = garde ? Object.keys(garde.docs).filter(k => k.indexOf('produits/') === 0).length : 0
  if (!d.force && ancien) {
    if (props.getProperty('appareil') !== d.appareil) return {ok: false, erreur: 'autre', produits: ancien, date: garde.date}
  }
  ecrireStock(produits)
  ecrireHistorique(jours)
  ecrireSignalements(jours, produits)
  const date = new Date().toISOString()
  ecrireSauvegarde({format: 'rayon-conserves-1', date: date, docs: d.docs})
  props.setProperty('appareil', String(d.appareil))
  const c = SpreadsheetApp.getActive().getSheetByName('Connexion')
  if (c) SpreadsheetApp.getActive().deleteSheet(c)
  return {ok: true, date: date, produits: produits.length, nouveaux: suivreImport(produits, date)}
}

/**
 * Envoie un mail relu dans l'application. Le texte reste celui de la personne : seule la présentation change.
 * Un paragraphe qui commence par le nom d'un produit devient un cadre, avec son code-barres à la place du numéro.
 * Pas de tableau ni de couleur imposée : en mode sombre, le texte d'un tableau peut rester noir.
 */
function envoyerMail(d) {
  const a = Array.isArray(d.a) ? d.a.map(String) : [], codes = Array.isArray(d.codes) ? d.codes : []
  const objet = String(d.objet || '').replace(/[\r\n]+/g, ' ').trim().slice(0, 200), corps = String(d.texte || '')
  if (!a.length || a.length > 10 || !a.every(m => /^[^\s@,;<>"]+@[^\s@,;<>"]+\.[^\s@,;<>"]+$/.test(m)) || !objet || !corps.trim() || corps.length > 20000 || codes.length > 40 || !/^[\w-]{8,60}$/.test(d.id)) return {ok: false, erreur: 'mail'}
  if (!codes.every(c => /^\d{4,18}$/.test(c.code) && /^iVBOR[A-Za-z0-9+/=]+$/.test(c.png))) return {ok: false, erreur: 'mail'}
  // Même envoi répété après une coupure de réseau : le mail ne part qu'une fois.
  const memoire = CacheService.getScriptCache()
  if (memoire.get('mail-' + d.id)) return {ok: true, deja: true}
  if (MailApp.getRemainingDailyQuota() < a.length) return {ok: false, erreur: 'quota'}
  const html = v => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
  const images = {}, places = {}
  const image = c => {
    places[c.code] = true
    images['c' + c.code] = Utilities.newBlob(Utilities.base64Decode(c.png), 'image/png', c.code + '.png')
    return '<div style="margin:10px 0 4px"><img src="cid:c' + c.code + '" width="339" alt="Code-barres ' + c.code + '" style="display:block;max-width:100%;height:auto;background:#ffffff"></div>'
  }
  const liste = v => (Array.isArray(v) ? v : []).map(x => String(x).trim())
  const noms = liste(d.noms), titres = liste(d.titres)
  const ligne = (l, style) => {
    // Un produit présent sous deux motifs a son code-barres dans chaque cadre.
    const c = codes.filter(x => l.trim() === 'Code-barres : ' + x.code || !places[x.code] && new RegExp('(^|\\D)' + x.code + '(\\D|$)').test(l))
    const seul = c.length === 1 && l.trim() === 'Code-barres : ' + c[0].code
    return (seul ? '' : '<div' + (style ? ' style="' + style + '"' : '') + '>' + html(l) + '</div>') + c.map(image).join('')
  }
  let page = corps.split(/\r?\n(?:[ \t]*\r?\n)+/).map(b => {
    const l = b.split(/\r?\n/), t = l[0].trim()
    if (l.length === 1 && titres.indexOf(t) >= 0) return '<div style="margin:28px 0 12px;padding-bottom:6px;border-bottom:3px solid #b3261b;font-size:20px;font-weight:bold">' + html(t.replace(/\s*:$/, '')) + '</div>'
    if (noms.indexOf(t) < 0) return '<div style="margin:0 0 16px">' + l.map(x => ligne(x)).join('') + '</div>'
    return '<div style="max-width:390px;margin:0 0 18px;border:1px solid #9a9a9a;border-radius:8px;padding:14px 16px">' +
      l.map((x, i) => ligne(x, i === 0 ? 'font-size:18px;font-weight:bold;line-height:1.3' : /^(En stock|Quantité|En rayon|Il en faudrait) :/.test(x) ? 'margin-top:6px;font-size:18px;font-weight:bold' : '')).join('') + '</div>'
  }).join('')
  page += codes.filter(c => !places[c.code]).map(c => '<div>' + html(c.nom) + ' (' + c.code + ')</div>' + image(c)).join('')
  MailApp.sendEmail({to: a.join(','), subject: objet, body: corps, htmlBody: '<div style="font-family:Arial,sans-serif;font-size:15px;line-height:1.5">' + page + '</div>', inlineImages: images})
  memoire.put('mail-' + d.id, '1', 21600)
  return {ok: true}
}

function feuille(nom) {
  const s = SpreadsheetApp.getActive()
  return s.getSheetByName(nom) || s.insertSheet(nom)
}

/** Un texte qui commence comme une formule reste un texte. */
function texte(v) {
  v = String(v === undefined || v === null ? '' : v)
  return /^[=+\-@']/.test(v) ? "'" + v : v
}

function tableau(f, titres, lignes) {
  f.clearContents()
  const n = titres.length
  if (f.getMaxRows() < lignes.length + 1) f.insertRowsAfter(f.getMaxRows(), lignes.length + 1 - f.getMaxRows())
  titres.forEach((t, i) => { if (t === 'Code-barres' || t === 'Jour') f.getRange(1, i + 1, lignes.length + 1, 1).setNumberFormat('@') })
  f.getRange(1, 1, lignes.length + 1, n).setValues([titres].concat(lignes))
  f.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#b3261b').setFontColor('#ffffff')
  f.setFrozenRows(1)
}

function ecrireStock(produits) {
  produits.sort((a, b) => String(a.nom).localeCompare(String(b.nom), 'fr'))
  tableau(feuille('Stock'), ['Code-barres', 'Produit', 'Marque', 'Format', 'Emplacement', 'Quantité', 'Date la plus courte', 'Consigne', 'Précision', 'Modifié le', 'Signalé', 'Signalé le', 'À recompter (relevé du)'],
    produits.map(p => [texte(p.code), texte(p.nom), texte(p.marque), texte(p.format), texte(p.place), Number(p.qte) || 0, p.date ? new Date(p.date + 'T12:00:00') : '', CONSIGNES[p.consigne] || '', texte(p.note), p.maj ? new Date(p.maj) : '', p.consigne ? (p.signale ? 'Oui' : 'Non') : '', p.consigne && p.signale ? new Date(p.signale) : '', p.releve ? new Date(p.releve + 'T12:00:00') : '']))
  if (produits.length) feuille('Stock').getRange(2, 12, produits.length, 2).setNumberFormat('dd/MM/yyyy')
}

/** Les jours reçus sont réécrits ; les jours plus anciens déjà dans la feuille sont gardés. */
function ecrireHistorique(jours) {
  const f = feuille('Historique'), recus = {}
  jours.forEach(j => { recus[j.jour] = true })
  const vieux = f.getLastRow() > 1 ? f.getRange(2, 1, f.getLastRow() - 1, 7).getValues().filter(l => l[0] && !recus[String(l[0])]).map(l => l.map(v => typeof v === 'string' ? texte(v) : v)) : []
  const neufs = []
  jours.forEach(j => Object.keys(j.items || {}).forEach(k => {
    const m = j.items[k], q = Number(m.n) || 0
    neufs.push([j.jour, new Date(m.at), (OPERATIONS[m.op] || '') + (m.motif ? ' (' + m.motif + ')' : '') + (m.annule ? ', annulé' : ''), texte(m.nom), texte(m.code), /^mail/.test(m.op) ? '' : m.op === 'sortie' || m.op === 'perte' ? -q : q, /^mail/.test(m.op) ? '' : Number(m.apres) || 0])
  }))
  const lignes = neufs.concat(vieux).sort((a, b) => a[0] === b[0] ? new Date(b[1]) - new Date(a[1]) : a[0] < b[0] ? 1 : -1)
  tableau(f, ['Jour', 'Heure', 'Opération', 'Produit', 'Code-barres', 'Boîtes', 'Reste'], lignes)
  if (lignes.length) f.getRange(2, 2, lignes.length, 1).setNumberFormat('HH:mm')
}

/** Une ligne par produit et par mail envoyé. Les lignes déjà écrites ne sont jamais modifiées ni retirées. */
function ecrireSignalements(jours, produits) {
  const titres = ['Signalé le', 'Produit', 'Marque', 'Code-barres', 'Raison', 'Précision', 'Boîtes en stock', 'Signalé']
  const f = feuille('Signalements'), n = titres.length, connus = {}, neufs = []
  if (!f.getLastRow()) {
    tableau(f, titres, [])
    ;[130, 280, 140, 130, 190, 240, 120, 80].forEach((l, i) => f.setColumnWidth(i + 1, l))
  }
  const cle = (date, code) => Math.round(new Date(date).getTime() / 1000) + ' ' + code
  if (f.getLastRow() > 1) f.getRange(2, 1, f.getLastRow() - 1, n).getValues().forEach(l => { connus[cle(l[0], l[3])] = connus[cle(l[0], l[3]) + ' ' + l[4]] = true })
  jours.forEach(j => Object.keys(j.items || {}).forEach(k => {
    const m = j.items[k]
    if (m.op !== 'mail' && m.op !== 'mailecart' || m.annule) return
    const quand = new Date(Math.floor(Number(m.at) / 1000) * 1000)
    // Les premiers mails notés n'avaient pas le détail : on le retrouve par la date portée par chaque produit.
    const detail = m.op === 'mailecart' ? m.ecarts || [] : Array.isArray(m.produits) ? m.produits : produits.filter(p => p.consigne && Math.abs(p.signale - m.at) < 60000)
    detail.forEach(p => {
      const c = cle(quand, p.code) + (p.raison ? ' ' + p.raison : '')
      if (connus[c]) return
      connus[c] = true
      if (m.op === 'mailecart') {
        // Les tout premiers messages ne signalaient que des stocks faux, sans raison écrite.
        const vu = p.raison ? p.detail : p.reel === null || p.reel === undefined ? '' : 'Affiché ' + p.affiche + ', en rayon ' + p.reel
        const q = p.raison ? p.qte : p.reel
        neufs.push([quand, texte(p.nom), texte(p.marque), texte(p.code), texte(p.raison || (vu ? 'Stock faux' : 'Message')), texte([vu, p.note].filter(Boolean).join('. ')), q === null || q === undefined ? '' : Number(q), 'Oui'])
        return
      }
      neufs.push([quand, texte(p.nom), texte(p.marque), texte(p.code), p.consigne === 'info' ? 'Pour information' : CONSIGNES[p.consigne] || '', texte(p.note), Number(p.qte) || 0, 'Oui'])
    })
  }))
  if (!neufs.length) return
  neufs.sort((a, b) => b[0] - a[0])
  f.insertRowsAfter(1, neufs.length)
  f.getRange(2, 4, neufs.length, 1).setNumberFormat('@')
  f.getRange(2, 1, neufs.length, n).setFontWeight('normal').setBackground(null).setFontColor(null).setValues(neufs)
  f.getRange(2, 1, neufs.length, 1).setNumberFormat('dd/MM/yyyy HH:mm')
}

/**
 * Onglet facultatif « À importer » : Code-barres, Produit, Marque, Format, Quantité, Relevé du, Ajouté le.
 * Le téléphone propose ces produits, et la dernière colonne est remplie quand il les a.
 */
function lireImport() {
  const f = SpreadsheetApp.getActive().getSheetByName('À importer')
  if (!f || f.getLastRow() < 2) return []
  return f.getRange(2, 1, f.getLastRow() - 1, 7).getValues().map((l, i) => ({
    ligne: i + 2, code: String(l[0]).trim(), nom: String(l[1]).trim(), marque: String(l[2]).trim(), format: String(l[3]).trim(), qte: Math.max(0, Math.round(Number(l[4]) || 0)),
    releve: l[5] && typeof l[5] === 'object' ? Utilities.formatDate(l[5], SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd') : /^\d{4}-\d\d-\d\d$/.test(l[5]) ? l[5] : '', ajoute: !!l[6]
  })).filter(l => /^\d{4,18}$/.test(l.code) && l.nom)
}

function suivreImport(produits, date) {
  const presents = {}
  produits.forEach(p => { presents[p.code] = true })
  let reste = 0
  lireImport().forEach(l => {
    if (l.ajoute) return
    if (presents[l.code]) SpreadsheetApp.getActive().getSheetByName('À importer').getRange(l.ligne, 7, 1, 1).setValues([[new Date(date)]])
    else reste++
  })
  return reste
}

/** Copie complète, découpée car une cellule contient au plus 50 000 caractères. */
function ecrireSauvegarde(s) {
  const f = feuille('Sauvegarde'), t = JSON.stringify(s), l = []
  for (let i = 0; i < t.length; i += 40000) l.push(['|' + t.slice(i, i + 40000)])
  f.clearContents()
  if (f.getMaxRows() < l.length) f.insertRowsAfter(f.getMaxRows(), l.length - f.getMaxRows())
  f.getRange(1, 1, l.length, 1).setNumberFormat('@').setValues(l)
  f.hideSheet()
}

function lireSauvegarde() {
  const f = SpreadsheetApp.getActive().getSheetByName('Sauvegarde')
  if (!f || !f.getLastRow()) return null
  return JSON.parse(f.getRange(1, 1, f.getLastRow(), 1).getValues().map(l => String(l[0]).slice(1)).join(''))
}
