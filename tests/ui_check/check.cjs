// Headless check of the UI (bc_compare/ui) with a stub window.pywebview.api.
// Not shipped; not run by pytest.
//
//   python tests/ui_check/make_fixture.py FIXTURE.json
//   node tests/ui_check/check.cjs FIXTURE.json [SCREENSHOT_DIR]
//
// The stub's `comparar` returns the fixture: real render_views output on a
// factory document pair. The check clicks a change, follows the sync
// scrolling, switches to Redline, comments a selection (offsets compared
// with Python's redline_text), re-renders with the numbering option, and
// exports (arguments captured by the stub).
"use strict";
const fs = require("fs");
const path = require("path");
const assert = require("assert");
const { chromium } = require("playwright");

const fixture = JSON.parse(fs.readFileSync(process.argv[2], "utf-8"));
const shots = process.argv[3];
const UI = path.resolve(__dirname, "..", "..", "bc_compare", "ui");
const BASE = "http://bc-compare.local/";
const TYPES = { ".html": "text/html", ".css": "text/css", ".js": "application/javascript" };

function stub(fx) {
  const calls = [];
  window.__calls = calls;
  const res = (v) => new Promise((r) => setTimeout(() => r(v), 30));
  window.pywebview = {
    api: {
      escolher_arquivo: () => res({ ok: false, cancelado: true }),
      recentes: () => res([
        { original: "C:\\Contratos\\NDA_Fornecedor_v2.docx", modificado: "C:\\Contratos\\NDA_Fornecedor_v3.docx" },
        { original: "C:\\Contratos\\Template_Servicos_2025.docx", modificado: "C:\\Contratos\\Template_Servicos_2026.docx" }
      ]),
      comparar: (o, m, keep) => { calls.push(["comparar", o, m, keep]); return res(fx); },
      visualizar: (keep) => {
        calls.push(["visualizar", keep]);
        return res({ ok: true, views: keep ? fx.views_numeracao : fx.views });
      },
      exportar: (autor, keep, comentarios) => {
        calls.push(["exportar", autor, keep, comentarios]);
        return res({ ok: true, caminho: "C:\\Contratos\\Contrato_Servicos_v4_revisado - redline.docx" });
      }
    }
  };
}

// Select characters [a, b) of the text of `selector` (text nodes only) and
// release the mouse as a user would.
async function selectText(page, selector, needle, endSelector, endNeedle) {
  await page.evaluate(([sel, n, esel, en]) => {
    function point(root, text) {
      const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
      let node;
      while ((node = w.nextNode())) {
        const i = node.data.indexOf(text);
        if (i >= 0) { return [node, i]; }
      }
      throw new Error("text not found: " + text);
    }
    const [n1, i1] = point(document.querySelector(sel), n);
    const [n2, i2] = esel ? point(document.querySelector(esel), en) : [n1, i1 + n.length];
    const r = document.createRange();
    r.setStart(n1, i1);
    r.setEnd(n2, esel ? i2 + en.length : i2);
    const s = window.getSelection();
    s.removeAllRanges();
    s.addRange(r);
    document.dispatchEvent(new MouseEvent("mouseup", { bubbles: true }));
  }, [selector, needle, endSelector, endNeedle]);
  await page.waitForTimeout(50);
}

(async () => {
  const browser = await chromium.launch();
  const page = await browser.newPage({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 2 });
  const errors = [];
  page.on("pageerror", (e) => errors.push(String(e)));
  page.on("console", (m) => { if (m.type() === "error") { errors.push(m.text()); } });
  const external = [];
  await page.route("**/*", (route) => {
    const url = route.request().url();
    if (!url.startsWith(BASE)) { external.push(url); return route.abort(); }
    const file = path.join(UI, decodeURIComponent(new URL(url).pathname));
    route.fulfill({ body: fs.readFileSync(file), contentType: TYPES[path.extname(file)] });
  });
  await page.addInitScript(stub, fixture);
  await page.goto(BASE + "index.html");

  // --- start screen
  await page.waitForSelector("#recentes:not([hidden])");
  assert.strictEqual(await page.isDisabled("#comparar"), true);
  await page.evaluate(() => {
    BC.definirArquivo("original", "C:\\Contratos\\Contrato_Servicos_v3.docx");
  });
  assert.strictEqual(await page.isDisabled("#comparar"), true);
  assert.match(await page.textContent("#zona-original .zona-estado"), /Carregado/);
  if (shots) { await page.screenshot({ path: path.join(shots, "1-inicio.png") }); }
  // Recents fill both zones; swap exchanges them.
  await page.click("#recentes-lista button >> nth=0");
  assert.strictEqual(await page.textContent("#zona-modificado .zona-nome"), "NDA_Fornecedor_v3.docx");
  await page.click("#inverter");
  assert.strictEqual(await page.textContent("#zona-original .zona-nome"), "NDA_Fornecedor_v3.docx");
  await page.evaluate(() => {
    BC.definirArquivo("original", "C:\\Contratos\\Contrato_Servicos_v3.docx");
    BC.definirArquivo("modificado", "C:\\Contratos\\Contrato_Servicos_v4_revisado.docx");
  });
  assert.strictEqual(await page.isDisabled("#comparar"), false);

  // --- compare
  await page.click("#comparar");
  await page.waitForSelector("#tela-comparacao:not([hidden])");
  assert.strictEqual(await page.textContent("#total"), fixture.alteracoes.length + " no total");
  const items = await page.$$("#lista .item");
  assert.strictEqual(items.length, fixture.alteracoes.length);
  // Filters and search.
  await page.click('.pilula[data-tipo="replace"]');
  assert.strictEqual((await page.$$("#lista .item")).length, fixture.resumo.replace);
  await page.click('.pilula[data-tipo="todas"]');
  await page.fill("#busca", "quarenta");
  assert.strictEqual((await page.$$("#lista .item")).length, 1);
  await page.fill("#busca", "");

  // The list shows only what changed.
  const frag = async (pred) => {
    const c = fixture.alteracoes.find(pred);
    return page.textContent(`#lista .item[data-id="${c.id}"] .item-trecho`);
  };
  assert.strictEqual(await frag((c) => c.kind === "replace" && c.new_text.includes("45 (quarenta")),
    "30 (trinta) → 45 (quarenta e cinco)");
  assert.strictEqual(await frag((c) => c.kind === "delete"),
    "…o valor devido , sem prejuízo de perdas e danos");
  assert.strictEqual(await page.textContent('.pilula[data-tipo="delete"]'), "Removidas 1");
  // Legend follows the numbering option.
  assert.match(await page.textContent("#legenda-numeracao"), /comparada como texto/);

  // Click the "30 → 45 dias" change: highlighted on both sides.
  const prazo = fixture.alteracoes.find((c) => c.kind === "replace" && c.new_text.includes("45 (quarenta"));
  await page.click(`#lista .item[data-id="${prazo.id}"]`);
  assert.ok(await page.$(`#doc-original .hl[data-change="${prazo.id}"]`), "original highlight");
  assert.ok(await page.$(`#doc-modificado .hl[data-change="${prazo.id}"]`), "modified highlight");
  assert.match(await page.textContent("#posicao"), new RegExp("^" + prazo.id + " de "));
  // Keyboard: next change.
  await page.keyboard.press("ArrowDown");
  assert.match(await page.textContent("#posicao"), new RegExp("^" + (prazo.id + 1) + " de "));
  await page.keyboard.press("ArrowUp");

  // Synchronized scrolling: the original pane follows the modified pane.
  await page.setViewportSize({ width: 1440, height: 520 });
  await page.evaluate(() => { document.getElementById("rolagem-modificado").scrollTop = 0; });
  await page.waitForTimeout(80);
  const before = await page.evaluate(() => document.getElementById("rolagem-original").scrollTop);
  await page.evaluate(() => { document.getElementById("rolagem-modificado").scrollTop = 400; });
  await page.waitForTimeout(80);
  const after = await page.evaluate(() => document.getElementById("rolagem-original").scrollTop);
  assert.ok(after > before + 100, `original pane followed (${before} -> ${after})`);
  await page.setViewportSize({ width: 1440, height: 900 });
  await page.click(`#lista .item[data-id="${prazo.id}"]`);
  await page.waitForTimeout(80);
  if (shots) { await page.screenshot({ path: path.join(shots, "2-lado-a-lado.png") }); }

  // --- redline
  await page.click("#aba-redline");
  await page.waitForSelector("#vista-redline:not([hidden])");
  // Every paragraph's DOM text matches Python's redline_text (offset contract).
  const mismatches = await page.evaluate((rtext) => {
    const bad = [];
    document.querySelectorAll("#doc-redline p[data-uid]").forEach((p) => {
      const w = document.createTreeWalker(p, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT, {
        acceptNode: (n) => (n.nodeType === 1 && n.classList.contains("num"))
          ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT
      });
      let t = "", n;
      while ((n = w.nextNode())) { t += n.nodeType === 3 ? n.data : (n.tagName === "BR" ? "\n" : ""); }
      const want = rtext[p.dataset.uid].replace(/\uFFFC/g, "◻");
      if (t !== want || t.length !== Number(p.dataset.rtextLen)) { bad.push(p.dataset.uid); }
    });
    return bad;
  }, fixture.rtext);
  assert.deepStrictEqual(mismatches, []);

  // Note references show their number; the marker glyph is not visible.
  const nota = await page.$eval("#doc-redline sup.nota", (e) => ({
    n: e.dataset.n, after: getComputedStyle(e, "::after").content,
    glyph: getComputedStyle(e.firstElementChild).fontSize
  }));
  assert.deepStrictEqual(nota, { n: "1", after: '"1"', glyph: "0px" });

  // A selection across two paragraphs is refused.
  await selectText(page, `#doc-redline p[data-uid="${prazo.uid}"]`, "A CONTRATANTE",
    `#doc-redline p[data-uid="m:body:5"]`, "Em caso");
  assert.strictEqual(await page.isVisible("#flutuante-aviso"), true);
  assert.strictEqual(await page.textContent("#flutuante-aviso"),
    "Selecione um trecho dentro de um único parágrafo.");
  assert.strictEqual(await page.isVisible("#comentar"), false);
  // Header: not commentable.
  await selectText(page, '#doc-redline section[data-story^="header"] p', "Contrato");
  assert.match(await page.textContent("#flutuante-aviso"), /cabeçalhos/);

  // Comment on "dias contados" (after the inserted/deleted words and a tab-free run).
  const trecho = "dias contados";
  await selectText(page, `#doc-redline p[data-uid="${prazo.uid}"]`, trecho);
  assert.strictEqual(await page.isVisible("#comentar"), true);
  await page.click("#comentar");
  await page.fill("#texto-comentario", "Confirmar o novo prazo com o financeiro.");
  await page.click('#form-comentario button[type="submit"]');
  await page.waitForSelector("#comentarios .comentario");
  assert.match(await page.textContent("#comentarios .comentario"), /Confirmar o novo prazo/);
  assert.strictEqual(await page.textContent(`#doc-redline mark.coment`), trecho);

  // A second comment on a paragraph with a tab, inside text after the tab.
  const equipe = Object.keys(fixture.rtext).find((u) => u.startsWith("m:") && fixture.rtext[u].includes("\t"));
  await selectText(page, `#doc-redline p[data-uid="${equipe}"]`, "equipe técnica");
  await page.click("#comentar");
  await page.fill("#texto-comentario", "Definir a qualificação mínima.");
  await page.keyboard.press("Control+Enter");
  assert.strictEqual((await page.$$("#comentarios .comentario")).length, 2);

  // Edit then delete the second comment.
  await page.click("#comentarios .comentario >> nth=1 >> text=Editar");
  await page.fill("#comentarios .comentario >> nth=1 >> textarea", "Qualificação mínima: engenheiro sênior.");
  await page.click("#comentarios .comentario >> nth=1 >> text=Salvar");
  assert.match(await page.textContent("#comentarios .comentario >> nth=1"), /engenheiro sênior/);
  await page.click("#comentarios .comentario >> nth=1 >> text=Excluir");
  assert.strictEqual((await page.$$("#comentarios .comentario")).length, 1);
  assert.strictEqual((await page.$$("#doc-redline mark.coment")).length, 1);

  // Triple click selects a whole clause: one comment over its full text.
  const pagamentos = Object.keys(fixture.rtext).find(
    (u) => u.startsWith("m:body:") && fixture.rtext[u].includes("Os pagamentos serão"));
  await page.click(`#doc-redline p[data-uid="${pagamentos}"]`, { clickCount: 3 });
  await page.waitForTimeout(50);
  assert.strictEqual(await page.isVisible("#flutuante-aviso"), false, "triple click refused");
  assert.strictEqual(await page.isVisible("#comentar"), true);
  await page.click("#comentar");
  await page.fill("#texto-comentario", "Cláusula inteira.");
  await page.keyboard.press("Control+Enter");
  assert.strictEqual((await page.$$("#comentarios .comentario")).length, 2);

  // Re-render with "Manter numeração automática": the comment mark stays.
  await page.check("#manter-numeracao");
  await page.waitForTimeout(100);
  assert.match(await page.textContent("#legenda-numeracao"), /mantida no redline/);
  assert.strictEqual(await page.textContent('#doc-redline mark.coment[data-comentario="1"]'), trecho);
  await page.uncheck("#manter-numeracao");
  await page.waitForTimeout(100);

  // Author and export arguments.
  await page.fill("#autor", "Jurídico");
  assert.strictEqual(await page.textContent("#autor-previa"), "Jurídico");
  await page.click("#exportar");
  await page.waitForSelector("#banner:not([hidden])");
  assert.match(await page.textContent("#banner-texto"), /Redline salvo em/);
  const exp = (await page.evaluate(() => window.__calls)).find((c) => c[0] === "exportar");
  assert.strictEqual(exp[1], "Jurídico");
  assert.strictEqual(exp[2], false);
  assert.strictEqual(exp[3].length, 2);
  const c = exp[3][0];
  assert.deepStrictEqual(Object.keys(c).sort(), ["end", "start", "texto", "uid"]);
  assert.strictEqual(c.uid, prazo.uid);
  assert.strictEqual(fixture.rtext[c.uid].slice(c.start, c.end), trecho);
  const whole = exp[3][1];
  assert.deepStrictEqual([whole.uid, whole.start, whole.end],
    [pagamentos, 0, fixture.rtext[pagamentos].length]);
  await page.click("#banner-fechar");
  // Keep one comment for the screenshot.
  await page.click("#comentarios .comentario >> nth=1 >> text=Excluir");

  await page.click("#comentarios .comentario");
  await page.waitForTimeout(80);
  if (shots) { await page.screenshot({ path: path.join(shots, "3-redline.png") }); }

  assert.deepStrictEqual(errors, [], "no page errors");
  assert.deepStrictEqual(external, [], "no external requests");
  await browser.close();
  console.log("UI check OK:", fixture.alteracoes.length, "changes; comment",
    JSON.stringify(c));
})().catch((e) => { console.error(e); process.exit(1); });
