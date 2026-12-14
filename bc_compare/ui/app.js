/* BC Compare — interface (pywebview js_api: window.pywebview.api).
 *
 * Strings that come from the user or from the documents are always set with
 * textContent / DOM APIs. innerHTML is used only for the view fragments made
 * by render.render_views, which are escaped on the Python side.
 */
(function () {
  "use strict";

  var TIPOS = [
    { tipo: "todas", pilula: "Todas" },
    { tipo: "insert", pilula: "Inseridas", rotulo: "Inserido", cartao: "Inserções" },
    { tipo: "delete", pilula: "Removidas", rotulo: "Removido", cartao: "Remoções" },
    { tipo: "replace", pilula: "Alteradas", rotulo: "Alterado", cartao: "Alterações" },
    { tipo: "move", pilula: "Movidas", rotulo: "Movido", cartao: "Movimentações" },
    { tipo: "renumber", pilula: "Numeração", rotulo: "Numeração", cartao: "Renumerações" }
  ];
  var MSG_UM_PARAGRAFO = "Selecione um trecho dentro de um único parágrafo.";
  var MSG_NAO_COMENTAVEL = "Não é possível comentar em cabeçalhos e rodapés.";

  var estado = {
    arquivos: { original: null, modificado: null },
    alteracoes: [],
    filtro: "todas",
    busca: "",
    visiveis: [],      // filtered changes, in list order
    atual: null,       // id of the selected change
    aba: "lado",
    comentarios: [],   // {id, uid, start, end, texto, trecho}
    proximoComentario: 1,
    pendente: null,    // selection waiting for "Comentar": {uid, start, end, trecho}
    editando: null,    // id of the comment being edited in the side panel
    ocupado: false
  };

  function $(id) { return document.getElementById(id); }

  function api() {
    return window.pywebview && window.pywebview.api;
  }

  function nomeDe(caminho) {
    return String(caminho || "").split(/[\\/]/).pop();
  }

  function el(tag, classe, texto) {
    var e = document.createElement(tag);
    if (classe) { e.className = classe; }
    if (texto !== undefined && texto !== null) { e.textContent = texto; }
    return e;
  }

  function semAcento(s) {
    return String(s || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase();
  }

  function encurtar(s, n) {
    s = String(s || "").replace(/\s+/g, " ").trim();
    return s.length > n ? s.slice(0, n - 1) + "…" : s;
  }

  // --- banner / overlay -------------------------------------------------------

  function mostrarErro(msg) { mostrarBanner(msg, false); }

  function mostrarBanner(msg, sucesso) {
    $("banner-texto").textContent = msg;
    $("banner").classList.toggle("sucesso", !!sucesso);
    $("banner").hidden = false;
  }

  function fecharBanner() { $("banner").hidden = true; }

  function ocupado(sim, texto) {
    estado.ocupado = sim;
    $("sobreposicao-texto").textContent = texto || "Comparando…";
    $("sobreposicao").hidden = !sim;
  }

  // --- start screen -----------------------------------------------------------

  function definirArquivo(zona, caminho) {
    if (zona !== "original" && zona !== "modificado") { return; }
    estado.arquivos[zona] = caminho || null;
    atualizarZonas();
  }

  function atualizarZonas() {
    ["original", "modificado"].forEach(function (zona) {
      var z = $("zona-" + zona), caminho = estado.arquivos[zona];
      z.classList.toggle("carregada", !!caminho);
      z.querySelector(".zona-nome").textContent = caminho ? nomeDe(caminho) : "Solte o arquivo aqui";
      z.querySelector(".zona-estado").textContent = caminho ? "✓ Carregado" : ".docx, .doc ou .pdf";
      z.title = caminho || "Clique para escolher o arquivo";
    });
    $("comparar").disabled = !(estado.arquivos.original && estado.arquivos.modificado);
  }

  function escolher(zona) {
    var a = api();
    if (!a || estado.ocupado) { return; }
    a.escolher_arquivo().then(function (r) {
      if (r && r.ok) { definirArquivo(zona, r.caminho); }
      else if (r && r.erro) { mostrarErro(r.erro); }
    });
  }

  function inverterArquivos() {
    var o = estado.arquivos.original;
    estado.arquivos.original = estado.arquivos.modificado;
    estado.arquivos.modificado = o;
    atualizarZonas();
  }

  function carregarRecentes() {
    var a = api();
    if (!a) { return; }
    a.recentes().then(function (lista) {
      var alvo = $("recentes-lista");
      alvo.textContent = "";
      (lista || []).forEach(function (par, i) {
        if (i) { alvo.appendChild(el("span", "sep", "·")); }
        var b = el("button", "botao-link", nomeDe(par.original) + " × " + nomeDe(par.modificado));
        b.type = "button";
        b.title = par.original + "\n" + par.modificado;
        b.addEventListener("click", function () {
          definirArquivo("original", par.original);
          definirArquivo("modificado", par.modificado);
        });
        alvo.appendChild(b);
      });
      $("recentes").hidden = !(lista && lista.length);
    });
  }

  function ligarZona(zona) {
    var z = $("zona-" + zona);
    z.addEventListener("click", function () { escolher(zona); });
    ["dragenter", "dragover"].forEach(function (tipo) {
      z.addEventListener(tipo, function (e) {
        e.preventDefault();
        z.classList.add("arrastando");
      });
    });
    z.addEventListener("dragleave", function () { z.classList.remove("arrastando"); });
    z.addEventListener("drop", function (e) {
      e.preventDefault();
      z.classList.remove("arrastando");
      // pywebview gives the full path to the Python drop handler (app.py),
      // which calls BC.definirArquivo; use it here too when it is exposed.
      var files = e.dataTransfer && e.dataTransfer.files;
      if (files && files.length && files[0].pywebviewFullPath) {
        definirArquivo(zona, files[0].pywebviewFullPath);
      }
    });
  }

  // --- comparing --------------------------------------------------------------

  function comparar() {
    var a = api(), o = estado.arquivos.original, m = estado.arquivos.modificado;
    if (!a || !o || !m || estado.ocupado) { return; }
    fecharBanner();
    ocupado(true, "Comparando…");
    a.comparar(o, m, $("manter-numeracao").checked).then(function (r) {
      ocupado(false);
      if (!r || !r.ok) {
        mostrarErro((r && r.erro) || "Não foi possível comparar os documentos.");
        return;
      }
      mostrarComparacao(r);
      carregarRecentes();
    }, function (err) {
      ocupado(false);
      mostrarErro("Erro inesperado ao comparar: " + err);
    });
  }

  function mostrarComparacao(r) {
    estado.alteracoes = r.alteracoes || [];
    estado.atual = null;
    estado.filtro = "todas";
    estado.busca = "";
    estado.comentarios = [];
    estado.proximoComentario = 1;
    estado.editando = null;
    $("busca").value = "";
    $("nome-original").textContent = r.nomes[0];
    $("nome-modificado").textContent = r.nomes[1];
    $("titulo-original").textContent = r.nomes[0];
    $("titulo-modificado").textContent = r.nomes[1];
    aplicarVistas(r.views);
    montarResumo(r.resumo || {});
    montarFiltros();
    montarLista();
    montarComentarios();
    $("tela-inicio").hidden = true;
    $("tela-comparacao").hidden = false;
    mudarAba("lado");
    $("rolagem-original").scrollTop = 0;
    $("rolagem-modificado").scrollTop = 0;
    $("rolagem-redline").scrollTop = 0;
  }

  function aplicarVistas(views) {
    $("doc-original").innerHTML = views.original;
    $("doc-modificado").innerHTML = views.modified;
    $("doc-redline").innerHTML = views.redline;
    indexarAncoras();
    estado.comentarios.forEach(marcarComentario);
    if (estado.atual !== null) { destacar(estado.atual); }
  }

  function novaComparacao() {
    if (estado.comentarios.length &&
        !window.confirm("Os comentários desta comparação serão descartados. Continuar?")) {
      return false;
    }
    esconderFlutuante();
    $("tela-comparacao").hidden = true;
    $("tela-inicio").hidden = false;
    return true;
  }

  // --- summary cards ----------------------------------------------------------

  function montarResumo(resumo) {
    var alvo = $("resumo");
    alvo.textContent = "";
    TIPOS.slice(1).forEach(function (t) {
      var c = el("div", "cartao");
      c.dataset.tipo = t.tipo;
      c.appendChild(el("div", "cartao-num", String(resumo[t.tipo] || 0)));
      c.appendChild(el("div", "cartao-rotulo", t.cartao));
      alvo.appendChild(c);
    });
    var total = el("div", "cartao");
    total.appendChild(el("div", "cartao-num", String(resumo.total || 0)));
    total.appendChild(el("div", "cartao-rotulo", "Total"));
    alvo.appendChild(total);
  }

  // --- change list ------------------------------------------------------------

  function contar(tipo) {
    if (tipo === "todas") { return estado.alteracoes.length; }
    return estado.alteracoes.filter(function (c) { return c.kind === tipo; }).length;
  }

  function montarFiltros() {
    var alvo = $("filtros");
    alvo.textContent = "";
    TIPOS.forEach(function (t) {
      var n = contar(t.tipo);
      var b = el("button", "pilula" + (estado.filtro === t.tipo ? " ativa" : ""), t.pilula + " " + n);
      b.type = "button";
      b.dataset.tipo = t.tipo;
      b.setAttribute("aria-pressed", estado.filtro === t.tipo ? "true" : "false");
      b.disabled = n === 0 && t.tipo !== "todas";
      b.addEventListener("click", function () {
        estado.filtro = t.tipo;
        montarFiltros();
        montarLista();
      });
      alvo.appendChild(b);
    });
    var total = estado.alteracoes.length;
    $("total").textContent = total === 1 ? "1 no total" : total + " no total";
  }

  // What changed (render.changes_json "trechos"): only the changed words,
  // with del/ins/mov styling and a little plain context.
  function trecho(c) {
    var d = el("div", "item-trecho");
    var classes = { del: "del", ins: "ins", mov: "mov", eq: "contexto" };
    (c.trechos || []).forEach(function (t) {
      d.appendChild(el("span", classes[t.tipo] || "contexto", t.texto));
    });
    d.title = d.textContent;
    return d;
  }

  function montarLista() {
    var termo = semAcento(estado.busca.trim());
    estado.visiveis = estado.alteracoes.filter(function (c) {
      if (estado.filtro !== "todas" && c.kind !== estado.filtro) { return false; }
      if (!termo) { return true; }
      return semAcento(c.old_text + " " + c.new_text + " " + c.location).indexOf(termo) >= 0;
    });
    var lista = $("lista");
    lista.textContent = "";
    estado.visiveis.forEach(function (c) {
      var tipo = TIPOS.filter(function (t) { return t.tipo === c.kind; })[0];
      var li = el("li", "item" + (c.id === estado.atual ? " ativo" : ""));
      li.dataset.id = c.id;
      var rot = el("span", "item-tipo", tipo ? tipo.rotulo : c.kind);
      rot.dataset.tipo = c.kind;
      var corpo = el("div", "item-corpo");
      corpo.appendChild(el("div", "item-local", c.location));
      corpo.appendChild(trecho(c));
      li.appendChild(rot);
      li.appendChild(corpo);
      li.addEventListener("click", function () { irPara(c.id); });
      lista.appendChild(li);
    });
    if (!estado.visiveis.length) {
      lista.appendChild(el("li", "lista-vazia",
        estado.alteracoes.length ? "Nenhuma alteração encontrada." :
          "Nenhuma alteração: os documentos têm o mesmo texto."));
    }
    atualizarPosicao();
  }

  function atualizarPosicao() {
    var i = indiceAtual(), n = estado.visiveis.length;
    $("posicao").textContent = n ? (i >= 0 ? (i + 1) + " de " + n : n + (n === 1 ? " alteração" : " alterações")) : "";
    $("anterior").disabled = !n;
    $("proxima").disabled = !n;
  }

  function indiceAtual() {
    for (var i = 0; i < estado.visiveis.length; i++) {
      if (estado.visiveis[i].id === estado.atual) { return i; }
    }
    return -1;
  }

  function mover(passo) {
    var n = estado.visiveis.length;
    if (!n) { return; }
    var i = indiceAtual();
    i = i < 0 ? (passo > 0 ? 0 : n - 1) : Math.min(n - 1, Math.max(0, i + passo));
    irPara(estado.visiveis[i].id);
  }

  function alteracao(id) {
    return estado.alteracoes.filter(function (c) { return c.id === id; })[0];
  }

  function irPara(id) {
    estado.atual = id;
    Array.prototype.forEach.call($("lista").children, function (li) {
      var ativo = Number(li.dataset.id) === id;
      li.classList.toggle("ativo", ativo);
      if (ativo) { li.scrollIntoView({ block: "nearest" }); }
    });
    atualizarPosicao();
    destacar(id);
    rolarAte(id);
  }

  // Elements of change `id` in one document: its marked spans, else its
  // paragraph (anchor uid).
  function alvos(doc, c) {
    var marcados = Array.prototype.filter.call(
      doc.querySelectorAll('[data-change="' + c.id + '"]'),
      function (e) { return e.tagName !== "TR"; });
    if (marcados.length) { return { elementos: marcados, paragrafo: false }; }
    var p = doc.querySelector('p[data-uid="' + CSS.escape(c.uid) + '"]');
    return { elementos: p ? [p] : [], paragrafo: true };
  }

  function destacar(id) {
    document.querySelectorAll(".documento .hl").forEach(function (e) { e.classList.remove("hl"); });
    document.querySelectorAll(".documento .hl-p").forEach(function (e) { e.classList.remove("hl-p"); });
    var c = alteracao(id);
    if (!c) { return; }
    ["doc-original", "doc-modificado", "doc-redline"].forEach(function (d) {
      var a = alvos($(d), c);
      a.elementos.forEach(function (e) { e.classList.add(a.paragrafo ? "hl-p" : "hl"); });
    });
  }

  function topoEm(rolagem, e) {
    return e.getBoundingClientRect().top - rolagem.getBoundingClientRect().top + rolagem.scrollTop;
  }

  function rolarPara(rolagem, e) {
    var alvo = Math.max(0, topoEm(rolagem, e) - rolagem.clientHeight / 3);
    definirRolagem(rolagem, alvo);
  }

  function rolarAte(id) {
    var c = alteracao(id);
    if (!c) { return; }
    if (estado.aba === "redline") {
      var r = alvos($("doc-redline"), c).elementos[0];
      if (r) { rolarPara($("rolagem-redline"), r); }
      return;
    }
    var mod = alvos($("doc-modificado"), c).elementos[0];
    var ori = alvos($("doc-original"), c).elementos[0];
    if (mod) { rolarPara($("rolagem-modificado"), mod); }
    if (ori) { rolarPara($("rolagem-original"), ori); }
    if (mod && !ori) { sincronizar("modificado"); }
    if (ori && !mod) { sincronizar("original"); }
  }

  // --- synchronized scrolling -------------------------------------------------
  // Each pane follows the other through the paragraphs present in both
  // (same data-uid), proportionally inside the nearest one.

  var ancoras = { original: [], modificado: [] };   // aligned element lists
  var esperado = { original: null, modificado: null };

  function indexarAncoras() {
    var porUid = {};
    $("doc-original").querySelectorAll("p[data-uid]").forEach(function (p) {
      porUid[p.dataset.uid] = p;
    });
    ancoras.original = [];
    ancoras.modificado = [];
    $("doc-modificado").querySelectorAll("p[data-uid]").forEach(function (p) {
      var o = porUid[p.dataset.uid];
      if (o) {
        ancoras.modificado.push(p);
        ancoras.original.push(o);
      }
    });
  }

  function rolagemDe(lado) {
    return $(lado === "original" ? "rolagem-original" : "rolagem-modificado");
  }

  function definirRolagem(rolagem, valor) {
    var max = rolagem.scrollHeight - rolagem.clientHeight;
    valor = Math.max(0, Math.min(max, Math.round(valor)));
    var lado = rolagem.id === "rolagem-original" ? "original" :
      rolagem.id === "rolagem-modificado" ? "modificado" : null;
    if (lado && Math.abs(rolagem.scrollTop - valor) >= 1) { esperado[lado] = valor; }
    rolagem.scrollTop = valor;
  }

  function sincronizar(origem) {
    var destino = origem === "original" ? "modificado" : "original";
    var de = rolagemDe(origem), para = rolagemDe(destino);
    var lista = ancoras[origem], alvo = ancoras[destino];
    if (!lista.length || de.offsetParent === null) { return; }
    var topo = de.scrollTop;
    // Last anchor whose top is at or above the top of the viewport.
    var lo = 0, hi = lista.length - 1, k = -1;
    while (lo <= hi) {
      var mid = (lo + hi) >> 1;
      if (topoEm(de, lista[mid]) <= topo) { k = mid; lo = mid + 1; } else { hi = mid - 1; }
    }
    var valor;
    if (k < 0) {
      valor = topo * (topoEm(para, alvo[0]) / Math.max(1, topoEm(de, lista[0])));
    } else {
      var a = topoEm(de, lista[k]);
      var b = k + 1 < lista.length ? topoEm(de, lista[k + 1]) : de.scrollHeight;
      var fracao = (topo - a) / Math.max(1, b - a);
      var a2 = topoEm(para, alvo[k]);
      var b2 = k + 1 < alvo.length ? topoEm(para, alvo[k + 1]) : para.scrollHeight;
      valor = a2 + fracao * (b2 - a2);
    }
    definirRolagem(para, valor);
  }

  function ligarRolagem(lado) {
    var r = rolagemDe(lado);
    r.addEventListener("scroll", function () {
      if (esperado[lado] !== null && Math.abs(r.scrollTop - esperado[lado]) < 2) {
        esperado[lado] = null;   // our own programmatic scroll
        return;
      }
      esperado[lado] = null;
      sincronizar(lado);
    });
  }

  // --- tabs -------------------------------------------------------------------

  function mudarAba(aba) {
    estado.aba = aba;
    var redline = aba === "redline";
    $("aba-lado").classList.toggle("ativa", !redline);
    $("aba-redline").classList.toggle("ativa", redline);
    $("aba-lado").setAttribute("aria-selected", String(!redline));
    $("aba-redline").setAttribute("aria-selected", String(redline));
    $("vista-lado").hidden = redline;
    $("vista-redline").hidden = !redline;
    $("lateral-lado").hidden = redline;
    $("lateral-redline").hidden = !redline;
    $("barra-dica").textContent = redline ? "Selecione um trecho do texto para comentar" :
      "Rolagem sincronizada entre os dois lados";
    esconderFlutuante();
    if (estado.atual !== null) { rolarAte(estado.atual); }
  }

  // --- redline: comment offsets -----------------------------------------------
  // Offsets follow render.py's contract: every text character is one
  // redline character, <br> is one ("\n"), text inside .num is not counted.

  function unidades(p) {
    var lista = [];
    var w = document.createTreeWalker(p, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT, {
      acceptNode: function (n) {
        if (n.nodeType === 1 && n.classList.contains("num")) { return NodeFilter.FILTER_REJECT; }
        return NodeFilter.FILTER_ACCEPT;
      }
    });
    var n;
    while ((n = w.nextNode())) {
      if (n.nodeType === 3) { lista.push(n); }
      else if (n.tagName === "BR") { lista.push(n); }
    }
    return lista;
  }

  function textoRedline(p) {
    return unidades(p).map(function (u) { return u.nodeType === 3 ? u.data : "\n"; }).join("");
  }

  // Character offset in `p` of the boundary point (node, offset).
  function deslocamento(p, node, offset) {
    var r = document.createRange();
    r.setStart(p, 0);
    r.setEnd(node, offset);
    var total = 0;
    unidades(p).forEach(function (u) {
      if (!r.intersectsNode(u)) { return; }
      if (u.nodeType === 3) {
        var ini = u === r.startContainer ? r.startOffset : 0;
        var fim = u === r.endContainer ? r.endOffset : u.data.length;
        total += Math.max(0, fim - ini);
      } else {
        total += 1;
      }
    });
    return total;
  }

  // True when no text character or line break lies between two boundary
  // points of the redline (number labels and headings do not count).
  function semTexto(n1, o1, n2, o2) {
    var r = document.createRange();
    try {
      r.setStart(n1, o1);
      r.setEnd(n2, o2);
    } catch (e) {
      return false;
    }
    var w = document.createTreeWalker($("doc-redline"), NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT, {
      acceptNode: function (n) {
        if (n.nodeType === 1 && (n.classList.contains("num") || n.tagName === "H3")) {
          return NodeFilter.FILTER_REJECT;
        }
        return NodeFilter.FILTER_ACCEPT;
      }
    });
    var n;
    while ((n = w.nextNode())) {
      if (!r.intersectsNode(n)) { continue; }
      if (n.nodeType === 3) {
        var a = n === r.startContainer ? r.startOffset : 0;
        var b = n === r.endContainer ? r.endOffset : n.data.length;
        if (b > a) { return false; }
      } else if (n.tagName === "BR") {
        return false;
      }
    }
    return true;
  }

  function lerSelecao() {
    var sel = window.getSelection();
    if (!sel || sel.rangeCount === 0 || sel.isCollapsed) { return null; }
    var r = sel.getRangeAt(0), doc = $("doc-redline");
    if (!doc.contains(r.commonAncestorContainer)) { return null; }
    function paragrafo(n) {
      var e = n.nodeType === 1 ? n : n.parentElement;
      return e ? e.closest("p[data-uid]") : null;
    }
    var p1 = paragrafo(r.startContainer), p2 = paragrafo(r.endContainer);
    var ini0 = [r.startContainer, r.startOffset], fim0 = [r.endContainer, r.endOffset];
    // A triple click ends the range at the start of the next block (or
    // starts it at the end of the previous one): clamp to the paragraph
    // when no counted character lies outside it.
    if (p1 && p1 !== p2 && semTexto(p1, p1.childNodes.length, r.endContainer, r.endOffset)) {
      p2 = p1;
      fim0 = [p1, p1.childNodes.length];
    } else if (p2 && p1 !== p2 && semTexto(r.startContainer, r.startOffset, p2, 0)) {
      p1 = p2;
      ini0 = [p2, 0];
    }
    if (!p1 || p1 !== p2) { return { erro: MSG_UM_PARAGRAFO, rect: r.getBoundingClientRect() }; }
    var secao = p1.closest("section.story");
    if (!secao || secao.dataset.commentable !== "true") {
      return { erro: MSG_NAO_COMENTAVEL, rect: r.getBoundingClientRect() };
    }
    var ini = deslocamento(p1, ini0[0], ini0[1]);
    var fim = deslocamento(p1, fim0[0], fim0[1]);
    var texto = textoRedline(p1);
    fim = Math.min(fim, texto.length);
    if (fim <= ini) { return null; }  // only the clause number was selected
    return {
      uid: p1.dataset.uid, start: ini, end: fim, trecho: texto.slice(ini, fim),
      rect: r.getBoundingClientRect()
    };
  }

  // Wrap characters [start, end) of the comment's paragraph in <mark>s.
  function marcarComentario(c) {
    var p = $("doc-redline").querySelector('p[data-uid="' + CSS.escape(c.uid) + '"]');
    if (!p) { return; }
    var pos = 0;
    unidades(p).forEach(function (u) {
      if (u.nodeType !== 3) { pos += 1; return; }
      var ini = pos, fim = pos + u.data.length;
      pos = fim;
      var a = Math.max(ini, c.start), b = Math.min(fim, c.end);
      if (a >= b) { return; }
      var alvo = u;
      if (a > ini) { alvo = alvo.splitText(a - ini); }
      if (b < fim) { alvo.splitText(b - a); }
      var m = el("mark", "coment");
      m.dataset.comentario = c.id;
      m.title = c.texto;
      alvo.parentNode.insertBefore(m, alvo);
      m.appendChild(alvo);
    });
  }

  function desmarcarComentario(id) {
    $("doc-redline").querySelectorAll('mark[data-comentario="' + id + '"]').forEach(function (m) {
      var pai = m.parentNode;
      while (m.firstChild) { pai.insertBefore(m.firstChild, m); }
      pai.removeChild(m);
      pai.normalize();
    });
  }

  // --- redline: floating button and form ----------------------------------------

  function posicionarFlutuante(rect) {
    var f = $("flutuante");
    f.hidden = false;
    var w = f.offsetWidth, h = f.offsetHeight;
    var x = Math.min(window.innerWidth - w - 8, Math.max(8, rect.left + rect.width / 2 - w / 2));
    var y = rect.bottom + 8;
    if (y + h > window.innerHeight - 8) { y = Math.max(8, rect.top - h - 8); }
    f.style.left = x + "px";
    f.style.top = y + "px";
  }

  function esconderFlutuante() {
    $("flutuante").hidden = true;
    $("flutuante").classList.remove("com-form");
    $("form-comentario").hidden = true;
    estado.pendente = null;
  }

  function aoSelecionar() {
    if (estado.aba !== "redline" || !$("form-comentario").hidden) { return; }
    var s = lerSelecao();
    if (!s) { esconderFlutuante(); return; }
    estado.pendente = s.erro ? null : s;
    $("comentar").hidden = !!s.erro;
    $("flutuante-aviso").hidden = !s.erro;
    $("flutuante-aviso").textContent = s.erro || "";
    posicionarFlutuante(s.rect);
  }

  function abrirForm() {
    if (!estado.pendente) { return; }
    var rect = estado.pendente.rect;
    $("comentar").hidden = true;
    $("flutuante-aviso").hidden = true;
    $("form-trecho").textContent = encurtar(estado.pendente.trecho, 60);
    $("texto-comentario").value = "";
    $("form-comentario").hidden = false;
    $("flutuante").classList.add("com-form");
    posicionarFlutuante(rect);
    $("texto-comentario").focus();
  }

  function adicionarComentario(e) {
    if (e) { e.preventDefault(); }
    var texto = $("texto-comentario").value.trim();
    var s = estado.pendente;
    if (!s) { esconderFlutuante(); return; }
    if (!texto) { $("texto-comentario").focus(); return; }
    var c = {
      id: estado.proximoComentario++, uid: s.uid, start: s.start, end: s.end,
      texto: texto, trecho: s.trecho
    };
    estado.comentarios.push(c);
    marcarComentario(c);
    window.getSelection().removeAllRanges();
    esconderFlutuante();
    montarComentarios();
  }

  function montarComentarios() {
    var lista = $("comentarios");
    lista.textContent = "";
    var n = estado.comentarios.length;
    $("total-comentarios").textContent = n ? String(n) : "";
    $("comentarios-vazio").hidden = n > 0;
    $("legenda-comentario").hidden = n === 0;
    estado.comentarios.forEach(function (c) {
      var li = el("li", "comentario");
      li.dataset.id = c.id;
      li.appendChild(el("div", "comentario-trecho", "“" + encurtar(c.trecho, 80) + "”"));
      if (estado.editando === c.id) {
        var rotulo = el("label", "campo");
        var area = el("textarea");
        area.rows = 3;
        area.maxLength = 5000;
        area.value = c.texto;
        area.setAttribute("aria-label", "Editar comentário");
        rotulo.appendChild(area);
        li.appendChild(rotulo);
        var acoes = el("div", "form-acoes");
        var cancelar = el("button", "botao-secundario botao-pequeno", "Cancelar");
        cancelar.type = "button";
        cancelar.addEventListener("click", function (e) {
          e.stopPropagation();
          estado.editando = null;
          montarComentarios();
        });
        var salvar = el("button", "botao-primario botao-pequeno", "Salvar");
        salvar.type = "button";
        salvar.addEventListener("click", function (e) {
          e.stopPropagation();
          var t = area.value.trim();
          if (!t) { area.focus(); return; }
          c.texto = t;
          $("doc-redline").querySelectorAll('mark[data-comentario="' + c.id + '"]')
            .forEach(function (m) { m.title = t; });
          estado.editando = null;
          montarComentarios();
        });
        area.addEventListener("click", function (e) { e.stopPropagation(); });
        acoes.appendChild(cancelar);
        acoes.appendChild(salvar);
        li.appendChild(acoes);
        lista.appendChild(li);
        setTimeout(function () { area.focus(); }, 0);
        return;
      }
      li.appendChild(el("p", "comentario-texto", c.texto));
      var botoes = el("div", "comentario-acoes");
      var editar = el("button", "botao-link", "Editar");
      editar.type = "button";
      editar.addEventListener("click", function (e) {
        e.stopPropagation();
        estado.editando = c.id;
        montarComentarios();
      });
      var excluir = el("button", "botao-link", "Excluir");
      excluir.type = "button";
      excluir.addEventListener("click", function (e) {
        e.stopPropagation();
        desmarcarComentario(c.id);
        estado.comentarios = estado.comentarios.filter(function (x) { return x !== c; });
        montarComentarios();
      });
      botoes.appendChild(editar);
      botoes.appendChild(excluir);
      li.appendChild(botoes);
      li.addEventListener("click", function () { mostrarComentario(c.id); });
      lista.appendChild(li);
    });
  }

  function mostrarComentario(id) {
    var marcas = $("doc-redline").querySelectorAll('mark[data-comentario="' + id + '"]');
    document.querySelectorAll("mark.coment.ativo").forEach(function (m) { m.classList.remove("ativo"); });
    marcas.forEach(function (m) { m.classList.add("ativo"); });
    if (marcas.length) { rolarPara($("rolagem-redline"), marcas[0]); }
  }

  // --- numbering option and export ----------------------------------------------

  function atualizarLegenda() {
    $("legenda-numeracao").textContent = $("manter-numeracao").checked ?
      "A numeração automática do Word é mantida no redline" :
      "A numeração automática das cláusulas é comparada como texto";
  }

  function mudarNumeracao() {
    var a = api();
    atualizarLegenda();
    if (!a) { return; }
    ocupado(true, "Atualizando…");
    a.visualizar($("manter-numeracao").checked).then(function (r) {
      ocupado(false);
      if (r && r.ok) { aplicarVistas(r.views); }
      else { mostrarErro((r && r.erro) || "Não foi possível atualizar a visualização."); }
    }, function (err) {
      ocupado(false);
      mostrarErro("Erro inesperado ao atualizar a visualização: " + err);
    });
  }

  function exportar() {
    var a = api();
    if (!a || estado.ocupado) { return; }
    fecharBanner();
    var comentarios = estado.comentarios.map(function (c) {
      return { uid: c.uid, start: c.start, end: c.end, texto: c.texto };
    });
    ocupado(true, "Gerando o redline…");
    a.exportar($("autor").value, $("manter-numeracao").checked, comentarios).then(function (r) {
      ocupado(false);
      if (r && r.ok) { mostrarBanner("Redline salvo em " + r.caminho, true); }
      else if (r && r.erro) { mostrarErro(r.erro); }
    }, function (err) {
      ocupado(false);
      mostrarErro("Erro inesperado ao exportar: " + err);
    });
  }

  // --- wiring -----------------------------------------------------------------

  function editando(alvo) {
    return alvo && (alvo.tagName === "INPUT" || alvo.tagName === "TEXTAREA" || alvo.isContentEditable);
  }

  function ligar() {
    $("banner-fechar").addEventListener("click", fecharBanner);
    ligarZona("original");
    ligarZona("modificado");
    $("inverter").addEventListener("click", inverterArquivos);
    $("comparar").addEventListener("click", comparar);
    $("nova").addEventListener("click", novaComparacao);
    $("inverter-comparacao").addEventListener("click", function () {
      if (!novaComparacao()) { return; }
      inverterArquivos();
      comparar();
    });
    $("aba-lado").addEventListener("click", function () { mudarAba("lado"); });
    $("aba-redline").addEventListener("click", function () { mudarAba("redline"); });
    $("exportar").addEventListener("click", exportar);
    $("anterior").addEventListener("click", function () { mover(-1); });
    $("proxima").addEventListener("click", function () { mover(1); });
    $("busca").addEventListener("input", function () {
      estado.busca = this.value;
      montarLista();
    });
    $("autor").addEventListener("input", function () {
      $("autor-previa").textContent = this.value.trim() || "BC Compare";
    });
    $("manter-numeracao").addEventListener("change", mudarNumeracao);
    ligarRolagem("original");
    ligarRolagem("modificado");

    var redline = $("rolagem-redline");
    document.addEventListener("mouseup", function () { setTimeout(aoSelecionar, 0); });
    redline.addEventListener("keyup", function (e) { if (e.shiftKey) { aoSelecionar(); } });
    redline.addEventListener("scroll", function () {
      if ($("form-comentario").hidden) { esconderFlutuante(); }
    });
    document.addEventListener("mousedown", function (e) {
      if (!$("flutuante").hidden && !$("flutuante").contains(e.target) &&
          $("form-comentario").hidden) {
        esconderFlutuante();
      }
    });
    // Keep the selection when pressing "Comentar".
    $("comentar").addEventListener("mousedown", function (e) { e.preventDefault(); });
    $("comentar").addEventListener("click", abrirForm);
    $("cancelar-comentario").addEventListener("click", esconderFlutuante);
    $("form-comentario").addEventListener("submit", adicionarComentario);
    $("texto-comentario").addEventListener("keydown", function (e) {
      if (e.key === "Enter" && (e.ctrlKey || e.metaKey)) { adicionarComentario(e); }
    });

    document.addEventListener("keydown", function (e) {
      if (e.key === "Escape") {
        if (!$("flutuante").hidden) { esconderFlutuante(); return; }
        if (!$("banner").hidden) { fecharBanner(); return; }
      }
      if ($("tela-comparacao").hidden || editando(e.target) || e.altKey || e.ctrlKey || e.metaKey) {
        return;
      }
      if (e.key === "ArrowDown") { e.preventDefault(); mover(1); }
      else if (e.key === "ArrowUp") { e.preventDefault(); mover(-1); }
    });
    // Dropping a file outside the zones must not open it in the window.
    ["dragover", "drop"].forEach(function (t) {
      window.addEventListener(t, function (e) { e.preventDefault(); });
    });
    window.addEventListener("resize", function () {
      if (!$("tela-comparacao").hidden && estado.aba === "lado") { sincronizar("modificado"); }
    });
    atualizarZonas();
    atualizarLegenda();
  }

  window.BC = { definirArquivo: definirArquivo, mostrarErro: mostrarErro };

  ligar();
  if (api()) { carregarRecentes(); }
  else { window.addEventListener("pywebviewready", carregarRecentes); }
})();
