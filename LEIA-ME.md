# Impressão Magnex (suplemento do Outlook)

Botão "Imprimir com logo" para o Outlook novo e o Outlook na web. Imprime o e-mail no mesmo formato da impressão do Outlook (assunto, De, Data, Para, Cc, anexos e corpo), com o logo da Magnex à direita no topo.

## Arquivos

- manifest.xml: arquivo que se instala no Outlook (não precisa ser publicado no site).
- commands.html / commands.js: leem o e-mail aberto (só leitura).
- print.html / print.js / print.css: página de impressão.
- index.html: página de informação.
- assets/: logo e ícones. Se quiser o ícone do Outlook ao lado da palavra "Outlook", coloque um arquivo assets/outlook.png; sem ele, aparece só o texto.

## 1. Publicar no GitHub Pages

1. Envie todos os arquivos (com a pasta assets) para o repositório impressao-magnex da conta MagnexTechnologies.
2. No repositório: Settings > Pages > Source: Deploy from a branch > main / (root) > Save.
3. Em alguns minutos o site fica em https://magnextechnologies.github.io/impressao-magnex.

## 2. Endereço

O manifest.xml já aponta para https://magnextechnologies.github.io/impressao-magnex. Se o endereço mudar, troque em todo o arquivo (Ctrl+H).

## 3. Testar e liberar

- Teste na sua conta: Outlook > Aplicativos > Adicionar aplicativos > Meus suplementos > Adicionar um suplemento personalizado > Adicionar do arquivo.
- Libere para a equipe: Centro de administração do M365 > Configurações > Aplicativos integrados. Como o Id do suplemento é o mesmo da versão antiga, dá para atualizar o existente com o manifest novo.
- Na janela de impressão, em Mais configurações, desmarque Cabeçalhos e rodapés para tirar data e link das margens.

## 4. Apagar o repositório antigo

Só depois que a versão nova funcionar: GitHub > repositório magnex-admin/imprimir-com-logo (conta errada) > Settings > Danger Zone > Delete this repository.
