# Suplemento "Imprimir com logo" (Magnex)

Botão para o Outlook novo e o Outlook na web. Ele abre o e-mail numa página com o logo da Magnex no topo de cada folha, com assunto, De, Enviado, Para e Cc, e já chama a impressão.

## O que tem na pasta

- manifest.xml: arquivo que se instala no Outlook.
- commands.html e commands.js: leem o e-mail aberto (só leitura) quando o botão é clicado.
- print.html, print.js e print.css: página de impressão com o logo.
- index.html: página simples de informação.
- assets/: logo e ícones do botão.

## 1. Publicar a pasta num endereço https

O Outlook só carrega suplementos de um endereço https. Qualquer hospedagem de site estático serve, por exemplo:

- GitHub Pages (gratuito com repositório público; aqui só há código e o logo).
- Azure Static Web Apps (plano gratuito).
- Um servidor web da Magnex com HTTPS.

Publique o conteúdo desta pasta como está, mantendo a subpasta assets.

## 2. Endereço no manifest.xml

O manifest.xml já aponta para https://magnex-admin.github.io/imprimir-com-logo (repositório imprimir-com-logo da conta magnex-admin, com GitHub Pages ligado). Se publicar em outro lugar, troque esse endereço em todo o arquivo, sem barra no final.

## 3. Testar só na sua conta

1. No Outlook novo, abra a área de suplementos (Aplicativos > Adicionar aplicativos, ou Obter suplementos).
2. Vá em Meus suplementos > Suplementos personalizados > Adicionar um suplemento personalizado > Adicionar do arquivo.
3. Escolha o manifest.xml e confirme.
4. Abra um e-mail e procure o botão Imprimir com logo em Aplicativos ou nos três pontinhos da mensagem.
5. Na janela de impressão, em Mais configurações, desmarque Cabeçalhos e rodapés para tirar data e link das margens.

Os nomes dos menus podem variar um pouco com a versão do Outlook.

## 4. Liberar para a equipe (depois do teste)

No Centro de administração do Microsoft 365: Configurações > Aplicativos integrados > Carregar aplicativos personalizados, envie o manifest.xml e escolha quem recebe. Pode levar algumas horas para o botão aparecer para todos.

## Observações

- Permissão pedida: ler o item aberto (ReadItem). Nada é enviado para fora; o e-mail é montado só na janela de impressão.
- Imagens incorporadas no e-mail (como logos de assinatura) são incluídas. Imagens externas aparecem se o computador tiver acesso a elas.
- Scripts e atributos que executam código no HTML do e-mail são removidos antes de exibir.
