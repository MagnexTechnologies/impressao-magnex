/* Suplemento "Impressão Magnex": coleta o e-mail aberto e abre a página de impressão. */
(function () {
  "use strict";

  var TAMANHO_PEDACO = 20000;

  function avisar(texto) {
    try {
      Office.context.mailbox.item.notificationMessages.replaceAsync("magnexImprimir", {
        type: Office.MailboxEnums.ItemNotificationMessageType.ErrorMessage,
        message: String(texto).slice(0, 150)
      });
    } catch (e) { /* sem aviso disponível */ }
  }

  function promessa(fn) {
    return new Promise(function (resolve, reject) {
      fn(function (r) {
        if (r.status === Office.AsyncResultStatus.Succeeded) { resolve(r.value); }
        else { reject(r.error || new Error("Falha ao ler o e-mail")); }
      });
    });
  }

  function endereco(a) {
    if (!a) { return null; }
    return { nome: a.displayName || "", email: a.emailAddress || "" };
  }

  function limparCid(id) {
    return String(id || "").replace(/^<|>$/g, "").toLowerCase();
  }

  function imagensIncorporadas(item) {
    var anexos = (item.attachments || []).filter(function (a) { return a.isInline; });
    if (!anexos.length || typeof item.getAttachmentContentAsync !== "function") {
      return Promise.resolve({});
    }
    var mapa = {};
    return Promise.all(anexos.map(function (a) {
      return promessa(function (cb) { item.getAttachmentContentAsync(a.id, cb); })
        .then(function (conteudo) {
          if (conteudo && conteudo.format === Office.MailboxEnums.AttachmentContentFormat.Base64) {
            var tipo = a.contentType || "image/png";
            var uri = "data:" + tipo + ";base64," + conteudo.content;
            if (a.contentId) { mapa[limparCid(a.contentId)] = uri; }
            if (a.name) { mapa[limparCid(a.name)] = uri; }
          }
        })
        .catch(function () { /* ignora imagem que não abriu */ });
    })).then(function () { return mapa; });
  }

  function trocarCids(html, mapa) {
    return html.replace(/cid:([^"'\s>)]+)/gi, function (tudo, id) {
      var chave = limparCid(decodeURIComponent(id));
      return mapa[chave] || mapa[chave.split("@")[0]] || tudo;
    });
  }

  function coletar() {
    var item = Office.context.mailbox.item;
    return Promise.all([
      promessa(function (cb) { item.body.getAsync(Office.CoercionType.Html, cb); }),
      imagensIncorporadas(item)
    ]).then(function (r) {
      var data = item.dateTimeCreated;
      return {
        assunto: item.subject || "",
        de: endereco(item.from),
        para: (item.to || []).map(endereco),
        cc: (item.cc || []).map(endereco),
        data: data ? new Date(data).toISOString() : "",
        anexos: (item.attachments || []).filter(function (a) { return !a.isInline; })
          .map(function (a) { return { nome: a.name || "", tamanho: a.size || 0 }; }),
        corpo: trocarCids(r[0] || "", r[1])
      };
    });
  }

  function abrirPagina(dados, evento) {
    var texto = JSON.stringify(dados);
    try { window.localStorage.setItem("magnexImprimirDados", texto); } catch (e) { /* sem espaço */ }
    var url = new URL("print.html", window.location.href).href;
    var finalizado = false;
    function finalizar() {
      if (finalizado) { return; }
      finalizado = true;
      try { window.localStorage.removeItem("magnexImprimirDados"); } catch (e) { /* nada */ }
      evento.completed();
    }

    // 1a tentativa: janela própria (no Outlook novo/web o Office pede "Permitir").
    // Se o navegador bloquear a janela (12011), tenta de novo dentro do Outlook.
    function abrir(opcoes, ultimaTentativa) {
      Office.context.ui.displayDialogAsync(url, opcoes, function (res) {
        if (res.status !== Office.AsyncResultStatus.Succeeded) {
          var codigo = res.error && res.error.code;
          if (!ultimaTentativa && (codigo === 12011 || codigo === 12009)) {
            abrir({ height: 90, width: 70, displayInIframe: true }, true);
            return;
          }
          avisar("Não consegui abrir a página de impressão (" + codigo + ").");
          finalizar();
          return;
        }
        ligar(res.value);
      });
    }

    function ligar(janela) {
      janela.addEventHandler(Office.EventType.DialogMessageReceived, function (arg) {
        var msg;
        try { msg = JSON.parse(arg.message); } catch (e) { return; }
        if (msg.tipo === "pronto" && typeof janela.messageChild === "function") {
          var total = Math.ceil(texto.length / TAMANHO_PEDACO) || 1;
          for (var i = 0; i < total; i++) {
            janela.messageChild(JSON.stringify({
              tipo: "pedaco", i: i, total: total,
              dados: texto.slice(i * TAMANHO_PEDACO, (i + 1) * TAMANHO_PEDACO)
            }));
          }
        } else if (msg.tipo === "fechar") {
          janela.close();
          finalizar();
        }
      });
      janela.addEventHandler(Office.EventType.DialogEventReceived, function () { finalizar(); });
    }

    abrir({ height: 90, width: 70 }, false);
  }

  function imprimirComLogo(evento) {
    coletar()
      .then(function (dados) { abrirPagina(dados, evento); })
      .catch(function (erro) {
        avisar("Não consegui ler este e-mail: " + (erro && erro.message ? erro.message : erro));
        evento.completed();
      });
  }

  Office.onReady(function () {
    if (Office.actions && typeof Office.actions.associate === "function") {
      Office.actions.associate("imprimirComLogo", imprimirComLogo);
    }
  });
  window.imprimirComLogo = imprimirComLogo;
})();
