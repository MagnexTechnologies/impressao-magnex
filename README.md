# Impressão Magnex

Suplemento do Outlook que adiciona o botão **Imprimir com logo**. Ele imprime o e-mail aberto no mesmo formato da impressão nativa do Outlook, com o logo da Magnex no topo, à direita.

Funciona no Outlook novo (Windows) e no Outlook na web.

## Como usar

1. Abra o e-mail no Outlook.
2. Clique em **Aplicativos > Imprimir com logo** (ou nos três pontinhos da mensagem).
3. A página de impressão abre e já chama a janela de impressão. Para salvar em PDF, escolha **Salvar como PDF** como impressora.
4. Em **Mais configurações**, desmarque **Cabeçalhos e rodapés** para tirar a data e o link das margens.

## O que sai na impressão

- Linha do topo com "Outlook" à esquerda e o logo da Magnex à direita
- Assunto em negrito
- De, Data, Para e Cc
- Quantidade, tamanho e nomes dos anexos
- Corpo do e-mail, incluindo imagens incorporadas (como logos de assinatura)

## Arquivos

| Arquivo | Função |
| --- | --- |
| `manifest.xml` | Define o suplemento e o botão. É o arquivo instalado no Microsoft 365. |
| `commands.html` / `commands.js` | Leem o e-mail aberto (somente leitura) quando o botão é clicado. |
| `print.html` / `print.js` / `print.css` | Montam a página de impressão. |
| `index.html` | Página de informação do suplemento. |
| `assets/` | Logo da Magnex e ícones do botão. |

Para mostrar o ícone do Outlook ao lado da palavra "Outlook", basta adicionar um arquivo `assets/outlook.png`. Sem ele, aparece só o texto.

## Hospedagem

Os arquivos são publicados pelo GitHub Pages deste repositório:

https://magnextechnologies.github.io/impressao-magnex/

O Pages está configurado em **Settings > Pages > Deploy from a branch > main / (root)**. O repositório precisa ser público para o Pages funcionar no plano gratuito. Ele não guarda senhas, chaves nem dados de e-mail.

## Instalação na organização

O suplemento é distribuído pelo **Centro de administração do Microsoft 365 > Configurações > Aplicativos integrados > Suplementos**, para **Todos**, no modo **Fixo**.

## Como atualizar

1. Altere os arquivos e faça commit e push na branch `main`. O GitHub Pages publica sozinho em 1 ou 2 minutos.
2. Se mudou JS ou CSS, aumente o número `?v=` nas linhas `<script>` e `<link>` de `print.html` e `commands.html`, para o Outlook não usar a versão em cache.
3. Se mudou o `manifest.xml` (endereço, nome, ícones ou permissões), aumente a `<Version>` e envie o arquivo em **Aplicativos integrados > Imprimir com logo > Atualizar suplemento**. A atualização pode levar algumas horas para chegar a todos.

## Segurança

- Permissão pedida: **ReadItem** (ler só o e-mail aberto).
- Nada é enviado para servidores externos. O e-mail é montado só na janela de impressão de quem clicou.
- Scripts e atributos que executam código no HTML do e-mail são removidos antes de exibir.

## Histórico

- **1.1.0.0** (12/2026): layout igual à impressão do Outlook, lista de anexos e migração para o repositório `MagnexTechnologies/impressao-magnex`.
- **1.0.0.0**: primeira versão, hospedada em `magnex-admin/imprimir-com-logo`.

Dúvidas: TI da Magnex.
