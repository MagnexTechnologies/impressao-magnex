/* Página de impressão do suplemento "Impressão Magnex": mesmo formato da impressão do Outlook, com o logo da Magnex à direita. */
(function () {
  "use strict";

  var pedacos = [];
  var recebidos = 0;
  var mostrado = false;

  function status(t) { var s = document.getElementById("status"); if (s) { s.textContent = t; } }

  function falarComOutlook(obj) {
    try { Office.context.ui.messageParent(JSON.stringify(obj)); } catch (e) { /* fora do Outlook */ }
  }

  function formatarEndereco(a) {
    if (!a) { return ""; }
    if (a.nome && a.email && a.nome !== a.email) { return a.nome + " <" + a.email + ">"; }
    return a.email || a.nome || "";
  }

  function linhaMeta(tabela, rotulo, valor) {
    if (!valor) { return; }
    var tr = document.createElement("tr");
    var th = document.createElement("th"); th.textContent = rotulo;
    var td = document.createElement("td"); td.textContent = valor;
    tr.appendChild(th); tr.appendChild(td); tabela.appendChild(tr);
  }

  /* Data no formato da impressão do Outlook: "Qua, 16/12/2026 19:43" */
  function dataOutlook(d) {
    if (isNaN(d.getTime())) { return ""; }
    var dias = ["Dom", "Seg", "Ter", "Qua", "Qui", "Sex", "Sáb"];
    function dois(n) { return (n < 10 ? "0" : "") + n; }
    return dias[d.getDay()] + ", " + dois(d.getDate()) + "/" + dois(d.getMonth() + 1) + "/" + d.getFullYear() +
      " " + dois(d.getHours()) + ":" + dois(d.getMinutes());
  }

  function tamanho(bytes) {
    if (!bytes) { return "0 KB"; }
    if (bytes < 1024 * 1024) { return Math.max(1, Math.round(bytes / 1024)) + " KB"; }
    return (bytes / (1024 * 1024)).toFixed(1).replace(".", ",") + " MB";
  }

  /* Linha de anexos como no Outlook: "1 anexo (18 KB)" e os nomes abaixo */
  function mostrarAnexos(lista) {
    var caixa = document.getElementById("anexos");
    if (!lista.length) { return; }
    var total = lista.reduce(function (s, a) { return s + (a.tamanho || 0); }, 0);
    var qtd = document.createElement("div"); qtd.className = "qtd";
    qtd.innerHTML = '<svg viewBox="0 0 16 16" aria-hidden="true"><path fill="none" stroke="#424242" stroke-width="1.3" ' +
      'd="M11 5.5 6.2 10.3a1.3 1.3 0 0 1-1.8-1.8l5.3-5.3a2.4 2.4 0 0 1 3.4 3.4l-5.6 5.6a3.5 3.5 0 0 1-5-5L7 2.3"/></svg>';
    var txt = document.createElement("span");
    txt.textContent = lista.length + (lista.length === 1 ? " anexo" : " anexos") + " (" + tamanho(total) + ")";
    qtd.appendChild(txt);
    var nomes = document.createElement("div"); nomes.className = "nomes";
    nomes.textContent = lista.map(function (a) { return a.nome + ";"; }).join(" ");
    caixa.appendChild(qtd); caixa.appendChild(nomes);
  }

  /* Remove tudo o que pode executar código no HTML do e-mail. */
  function limparHtml(html) {
    var doc = new DOMParser().parseFromString(html, "text/html");
    var proibidos = "script,iframe,frame,frameset,object,embed,applet,form,input,button,select,textarea,base,meta,link,noscript";
    Array.prototype.forEach.call(doc.querySelectorAll(proibidos), function (el) { el.remove(); });
    Array.prototype.forEach.call(doc.querySelectorAll("*"), function (el) {
      Array.prototype.slice.call(el.attributes).forEach(function (at) {
        var nome = at.name.toLowerCase();
        var valor = (at.value || "").replace(/[\s\u0000-\u001f]/g, "").toLowerCase();
        if (nome.indexOf("on") === 0) { el.removeAttribute(at.name); return; }
        if ((nome === "href" || nome === "src" || nome === "xlink:href" || nome === "action" || nome === "formaction") &&
            (valor.indexOf("javascript:") === 0 || valor.indexOf("vbscript:") === 0 ||
             (valor.indexOf("data:") === 0 && valor.indexOf("data:image/") !== 0))) {
          el.removeAttribute(at.name);
        }
      });
    });
    Array.prototype.forEach.call(doc.querySelectorAll("a[href]"), function (a) { a.setAttribute("target", "_blank"); a.setAttribute("rel", "noopener noreferrer"); });
    var frag = document.createDocumentFragment();
    Array.prototype.forEach.call(doc.head.querySelectorAll("style"), function (st) { frag.appendChild(document.importNode(st, true)); });
    Array.prototype.forEach.call(doc.body.childNodes, function (n) { frag.appendChild(document.importNode(n, true)); });
    return frag;
  }

  function esperarImagens(limiteMs) {
    var imgs = Array.prototype.slice.call(document.images);
    var espera = Promise.all(imgs.map(function (img) {
      if (img.complete) { return Promise.resolve(); }
      return new Promise(function (r) { img.addEventListener("load", r); img.addEventListener("error", r); });
    }));
    return Promise.race([espera, new Promise(function (r) { setTimeout(r, limiteMs); })]);
  }

  function mostrar(dados) {
    if (mostrado) { return; }
    mostrado = true;
    try { window.localStorage.removeItem("magnexImprimirDados"); } catch (e) { /* nada */ }
    document.title = dados.assunto ? dados.assunto : "E-mail Magnex";
    document.getElementById("assunto").textContent = dados.assunto || "(sem assunto)";
    var meta = document.getElementById("meta");
    linhaMeta(meta, "De", formatarEndereco(dados.de));
    if (dados.data) { linhaMeta(meta, "Data", dataOutlook(new Date(dados.data))); }
    linhaMeta(meta, "Para", (dados.para || []).map(formatarEndereco).join("; "));
    linhaMeta(meta, "Cc", (dados.cc || []).map(formatarEndereco).join("; "));
    mostrarAnexos(dados.anexos || []);
    document.getElementById("corpo").appendChild(limparHtml(dados.corpo || ""));
    var btn = document.getElementById("btnImprimir");
    btn.disabled = false;
    status("Preparando a impressão...");
    esperarImagens(4000).then(function () {
      status("Pronto. Se a janela de impressão não abrir, use o botão Imprimir.");
      window.print();
    });
  }

  function receber(arg) {
    var msg;
    try { msg = JSON.parse(arg.message); } catch (e) { return; }
    if (msg.tipo !== "pedaco") { return; }
    if (pedacos[msg.i] === undefined) { recebidos++; }
    pedacos[msg.i] = msg.dados;
    if (recebidos === msg.total) {
      try { mostrar(JSON.parse(pedacos.join(""))); }
      catch (e) { status("Não consegui montar o e-mail para impressão."); }
    }
  }

  function lerDoArmazenamento() {
    try {
      var t = window.localStorage.getItem("magnexImprimirDados");
      if (t) { window.localStorage.removeItem("magnexImprimirDados"); mostrar(JSON.parse(t)); return true; }
    } catch (e) { /* sem acesso */ }
    return false;
  }

  document.addEventListener("DOMContentLoaded", function () {
    document.getElementById("btnImprimir").addEventListener("click", function () { window.print(); });
    document.getElementById("btnFechar").addEventListener("click", function () {
      falarComOutlook({ tipo: "fechar" });
      window.close();
    });
  });

  Office.onReady(function () {
    var temMensagemFilho = Office.context.requirements &&
      Office.context.requirements.isSetSupported("DialogApi", "1.2");
    if (temMensagemFilho) {
      Office.context.ui.addHandlerAsync(Office.EventType.DialogParentMessageReceived, receber, function () {
        falarComOutlook({ tipo: "pronto" });
      });
      setTimeout(function () { if (!mostrado) { lerDoArmazenamento(); } }, 5000);
    } else if (!lerDoArmazenamento()) {
      status("Abra esta página pelo botão Imprimir com logo, dentro do Outlook.");
    }
  });
})();
