'use strict';
const part = id => document.getElementById(id);
let snapshot = null, selected = new Set(), busy = false;
const sheetName = 'Événements';
const invalid = 'Sélectionnez une seule cellule de données de la colonne « Thématique » dans la feuille « Événements ».';
const formError = 'Cette cellule contient une formule. Le complément ne la remplacera pas.';
function text(v) { return String(v ?? ''); }
function keepUnique(items) { return [...new Set(items)]; }
function currentChoices(raw, options) {
  const tokens = raw.split(',').map(s => s.trim());
  const known = options.map(label => ({label, parts:label.split(',').map(s => s.trim())})).sort((a,b) => b.parts.length-a.parts.length);
  const matchesAt = i => known.find(x => x.parts.every((p,j) => p === tokens[i+j]));
  const out = [];
  for (let i=0; i<tokens.length;) {
    const hit = matchesAt(i);
    if (hit) { out.push(hit.label); i += hit.parts.length; }
    else { let j=i+1; while (j<tokens.length && !matchesAt(j)) j++; const past=tokens.slice(i,j).filter(Boolean).join(', '); if (past) out.push(past); i=j; }
  }
  return keepUnique(out);
}
function show(message) { part('msg').textContent = message; }
function state() {
  part('load').disabled = busy;
  part('apply').disabled = busy || !snapshot;
  part('group').hidden = !snapshot;
  part('group').disabled = busy;
  part('target').hidden = !snapshot;
}
async function readTarget(ctx) {
  const w = ctx.workbook, c = w.getSelectedRange(), s = w.worksheets.getActiveWorksheet();
  c.load('rowIndex,columnIndex,rowCount,columnCount,address,values,formulas,valueTypes'); s.load('name');
  await ctx.sync();
  if (s.name !== sheetName || c.rowCount !== 1 || c.columnCount !== 1) throw new Error(invalid);
  const t = s.tables.getItem('Tableau1');
  const themes = t.columns.getItem('Thématique').getDataBodyRange();
  const titles = t.columns.getItem('Événement').getDataBodyRange();
  const dates = t.columns.getItem('Date').getDataBodyRange();
  themes.load('rowIndex,columnIndex,rowCount');
  await ctx.sync();
  const i=c.rowIndex-themes.rowIndex;
  if (i<0 || i>=themes.rowCount || c.columnIndex!==themes.columnIndex) throw new Error(invalid);
  if (c.valueTypes[0][0]==='Error' || /^=/.test(text(c.formulas[0][0]))) throw new Error(formError);
  const title=titles.getCell(i,0), date=dates.getCell(i,0), list=w.worksheets.getItem('Listes').getRange('A2:A18');
  title.load('text'); date.load('values'); list.load('values,valueTypes');
  await ctx.sync();
  const options=keepUnique(list.values.flatMap(([value],j) => list.valueTypes[j][0]==='String' && value.trim() ? [value.trim()] : []));
  if (!options.length) throw new Error('Aucune thématique trouvée dans la feuille « Listes ».');
  return {c, stamp:{address:c.address, raw:text(c.values[0][0]), title:title.text[0][0], date:date.values[0][0], options}};
}
function render() {
  const box=part('options'); box.replaceChildren();
  if (!snapshot) return;
  part('target').textContent=snapshot.address+(snapshot.title ? ' — '+snapshot.title : '');
  for (const label of keepUnique([...snapshot.options,...selected])) {
    const row=document.createElement('label'), input=document.createElement('input');
    input.type='checkbox'; input.checked=selected.has(label);
    input.addEventListener('change',()=> input.checked ? selected.add(label) : selected.delete(label));
    row.append(input,document.createTextNode(label+(snapshot.options.includes(label) ? '' : ' (déjà saisi, hors liste)')));
    box.append(row);
  }
}
function message(error) {
  const known=[invalid,formError,'Aucune thématique trouvée dans la feuille « Listes ».','La cellule, son contenu ou la liste a changé. Rechargez la cellule avant de réessayer.'];
  return known.includes(error.message) ? error.message : 'Excel n’a pas pu terminer l’action. Vérifiez la sélection, puis rechargez la cellule.';
}
async function load() {
  if (busy) return;
  busy=true; snapshot=null; state(); show('Chargement…');
  try {
    snapshot=await Excel.run(async ctx => (await readTarget(ctx)).stamp);
    selected=new Set(currentChoices(snapshot.raw,snapshot.options));
    render(); show('Cochez les thématiques, puis appliquez les choix.');
  } catch(e) { snapshot=null; show(message(e)); }
  finally { busy=false; state(); }
}
async function apply() {
  if (!snapshot || busy) return;
  busy=true; state();
  const next=[...selected];
  if (!next.length && snapshot.raw && !window.confirm('Effacer les thématiques de cette cellule ?')) { busy=false; state(); return; }
  try {
    const value=next.join(', ');
    await Excel.run(async ctx => {
      const {c,stamp}=await readTarget(ctx);
      if (JSON.stringify(stamp)!==JSON.stringify(snapshot)) throw new Error('La cellule, son contenu ou la liste a changé. Rechargez la cellule avant de réessayer.');
      if (value) {
        if (/^[=+\-@']/.test(value)) c.values=[["'"+value]]; else c.values=[[value]];
      } else c.clear(Excel.ClearApplyTo.contents);
      await ctx.sync();
    });
    snapshot.raw=value; render(); show(value ? 'Thématiques enregistrées.' : 'Thématiques effacées.');
  } catch(e) { snapshot=null; show(message(e)); }
  finally { busy=false; state(); }
}
if (typeof Office==='undefined') show('Ouvrez ce volet depuis Excel.');
else Office.onReady(info => {
  if (info.host!==Office.HostType.Excel) { show('Ouvrez ce volet depuis Excel.'); return; }
  part('load').addEventListener('click',load); part('apply').addEventListener('click',apply);
  show('Sélectionnez une cellule « Thématique » dans Excel.'); state();
});
