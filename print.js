/* Página de impressão do suplemento "Imprimir com logo" (Magnex). */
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
    if (dados.data) {
      var d = new Date(dados.data);
      linhaMeta(meta, "Enviado", d.toLocaleString("pt-BR", { dateStyle: "full", timeStyle: "short" }));
    }
    linhaMeta(meta, "Para", (dados.para || []).map(formatarEndereco).join("; "));
    linhaMeta(meta, "Cc", (dados.cc || []).map(formatarEndereco).join("; "));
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
