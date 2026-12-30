/* Bondline for Word: side panel. MIT License. */
(() => {
const $ = i => document.getElementById(i), NS = 'urn:bondline:drawings';
const say = (t, bad) => { $('msg').textContent = t; $('msg').className = bad ? 'bad' : ''; };
const busy = b => { for (const i of ['bNew', 'bEdit', 'bBack']) $(i).disabled = b; };
let dlg = null, job = null; // job: {edit, mark, keep, width}

// The drawings of this document, kept in one custom XML part
async function readStore(c) {
  const l = c.document.customXmlParts.getByNamespace(NS); l.load('items'); await c.sync(); if (!l.items.length) return {part: null, xml: ''};
  const xs = l.items.map(p => p.getXml()); await c.sync(); return {part: l.items[0], xml: xs[0].value, all: xs.map(x => x.value).join('')};
}
async function addCode(c, id, code) {
  const {part, xml, all} = await readStore(c), d = `<d>[Bondline edit code: ${id}.${code}]</d>`; if (all && all.includes(`: ${id}.`)) return;
  const at = xml.lastIndexOf('</'); if (part && at > 0) part.setXml(xml.slice(0, at) + d + xml.slice(at)); else { if (part) part.delete(); c.document.customXmlParts.add(`<drawings xmlns="${NS}">${d}</drawings>`); }
  await c.sync();
}
const newMark = id => `_Bondline_${id}_${Date.now().toString(36).slice(-6)}${Math.floor(Math.random() * 1296).toString(36)}`; // a leading _ makes a bookmark hidden

async function readPicture() {
  return Word.run(async c => {
    const s = c.document.getSelection(), l = s.inlinePictures; l.load('items/altTextDescription,items/width'); await c.sync();
    if (l.items.length > 1) throw new Error('Several pictures are selected. Click just one, then try again.');
    const pic = l.items[0], rg = pic ? pic.getRange('Whole') : s, m = {edit: 1, pics: [], ole: [], alt: pic?.altTextDescription || ''}; let anchored = false;
    try {
      const o = rg.getOoxml(); await c.sync(); const x = new DOMParser().parseFromString(o.value, 'text/xml');
      for (const p of x.getElementsByTagNameNS('*', 'part')) { const n = p.getAttribute('pkg:name') || '', b = p.getElementsByTagNameNS('*', 'binaryData')[0]?.textContent; if (b && /\/media\/.*\.(png|jpe?g)$/i.test(n)) m.pics.push(b); if (b && /\/embeddings\//i.test(n)) m.ole.push(b); if (/\/word\/document\.xml$/.test(n)) anchored = p.getElementsByTagNameNS('*', 'anchor').length > 0; }
    } catch { /* fall back to the picture alone */ }
    if (pic && !m.pics.length) { const b = pic.getBase64ImageSrc(); await c.sync(); m.pics.push(b.value); }
    if (!pic && !m.ole.length) throw new Error(anchored ? 'That picture floats over the text. In Word, choose Layout Options, In Line with Text, then try again.' : 'No drawing is selected. Click a drawing in the document first.');
    const bk = rg.getBookmarks(true, false); await c.sync(); const old = bk.value.map(n => /^_Bondline_([A-Z0-9]{6})_/.exec(n)).find(Boolean); if (old && !m.ole.length) m.id = old[1];
    const mark = old ? bk.value.find(n => n.startsWith(old[0])) : newMark('XXXXXX'); if (!old) rg.insertBookmark(mark);
    m.lib = (await readStore(c)).all || ''; await c.sync(); return {m, job: {edit: true, mark, keep: !!m.ole.length, width: pic ? pic.width : 0}};
  });
}

async function put(r) {
  return Word.run(async c => {
    const D = c.document; let at = null, lost = false;
    if (job.mark) { at = D.getBookmarkRangeOrNullObject(job.mark); at.load('isNullObject'); await c.sync(); if (at.isNullObject) { at = null; lost = true; } }
    let pic = null; if (at && !job.keep) { pic = at.inlinePictures.getFirstOrNullObject(); pic.load('isNullObject,width'); await c.sync(); if (pic.isNullObject) { pic = null; lost = true; } }
    await addCode(c, r.id, r.code); // first, so the document never holds a picture without its drawing
    const k = pic && r.w0 ? pic.width / r.w0 : Math.min(1, 468 / r.w), scale = Math.abs(k - 1) < .02 ? 1 : k;
    const n = pic ? pic.insertInlinePictureFromBase64(r.png, 'Replace') : (at ? at.getRange('After') : D.getSelection().getRange('End')).insertInlinePictureFromBase64(r.png, 'Start');
    n.lockAspectRatio = false; n.width = r.w * scale; n.height = r.h * scale; n.lockAspectRatio = true; n.altTextTitle = ''; n.altTextDescription = r.alt; await c.sync();
    
    // The picture is in. Nothing after this may report a failure, or a second try would add it twice.
    for (const f of [() => n.getRange('Whole').insertBookmark(newMark(r.id)), () => { if (at) D.deleteBookmark(job.mark); }, () => n.select('End')]) try { f(); await c.sync(); } catch { /* only a shortcut is lost: the drawing can still be matched by its look */ }
    return job.keep ? 'Added an editable copy after the ChemDraw object. Delete the original when you’re happy with it.' : pic ? 'Updated the drawing.' : lost ? 'The old picture was gone, so I put the drawing at your cursor.' : 'Added the drawing.';
  });
}

const send = o => { const t = JSON.stringify(o), n = Math.ceil(t.length / 60000); for (let i = 0; i < n; i++) dlg.messageChild(JSON.stringify({i, n, s: t.slice(i * 60000, (i + 1) * 60000)})); };
function open(first) {
  const got = []; busy(true); $('bBack').hidden = true; say('Opening the editor...');
  Office.context.ui.displayDialogAsync(new URL('index.html?word=1', location.href).href, {height: 85, width: 80}, a => {
    if (a.status !== Office.AsyncResultStatus.Succeeded) { busy(false); return say(a.error.code === 12007 ? 'The editor is already open.' : 'Word couldn’t open the editor window. ' + a.error.message, true); }
    dlg = a.value; say('The editor is open in its own window. Leave this panel open.');
    dlg.addEventHandler(Office.EventType.DialogMessageReceived, async e => {
      const p = JSON.parse(e.message); if (p.i === 0) got.length = 0; got[p.i] = p.s; if (got.filter(x => x !== undefined).length < p.n) return; const r = JSON.parse(got.join('')); got.length = 0;
      if (r.ready) return send(first);
      try { const t = await put(r); dlg.close(); dlg = null; busy(false); say(t); } catch (err) { send({err: 'Word didn’t accept the picture: ' + (err.message || err) + ' Your drawing is still here.'}); }
    });
    dlg.addEventHandler(Office.EventType.DialogEventReceived, () => { dlg = null; busy(false); $('bBack').hidden = false; say('You closed the editor without putting the drawing in Word.'); });
  });
}
$('bNew').onclick = () => { job = {edit: false}; open({edit: 0}); };
$('bEdit').onclick = async () => { busy(true); say('Reading the drawing...'); try { const r = await readPicture(); job = r.job; open(r.m); } catch (e) { busy(false); say(e.message || String(e), true); } };
$('bBack').onclick = () => open({recover: 1, edit: job?.edit ? 1 : 0});
Office.onReady(i => {
  if (i.host !== Office.HostType.Word) return say('This page is the side panel for Microsoft Word. Open it from the Bondline button in Word.', true);
  const has = (s, v) => Office.context.requirements.isSetSupported(s, v); if (!has('WordApi', '1.4') || !has('DialogApi', '1.2')) return say('This version of Word is too old for the add-in. It needs Microsoft 365, Office 2024 or Word on the web.', true);
  busy(false); say('Ready.');
});
})();
