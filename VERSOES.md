# Site Grupo ISOLEV — Controle de versões

Formato **MAJOR.MINOR.PATCH** (ex.: 1.2.3):

- **MAJOR** (1.x.x → 2.0.0): site refeito ou mudança grande de layout.
- **MINOR** (1.0.x → 1.1.0): seção ou recurso novo (nova página, novo bloco, formulário etc.).
- **PATCH** (1.0.0 → 1.0.1): ajustes e correções (textos, fotos, links, números).

Cada versão publicada fica marcada no GitHub como **Release** com a tag `v1.0.1`, `v1.1.0` etc.
Para voltar a uma versão anterior: Releases → escolher a versão → baixar o código → subir de novo.

| Versão | Data | O que mudou |
|---|---|---|
| 1.1.1 | 30/11/2026 | Novo visual dos e-mails do Trabalhe conosco (confirmação ao candidato e aviso ao RH): logo da ISOLEV embutida, resumo do envio, próximos passos e rodapé com contato; layout que funciona no Outlook, Gmail e celular. |
| 1.1.0 | 30/11/2026 | Nova página Trabalhe conosco (/trabalhe-conosco): formulário com currículo, guardado no Blob privado (contêiner curriculos, apagado após 12 meses) e enviado ao rh@ pela caixa nao-responda@, com confirmação ao candidato. Nova página Política de Privacidade (/privacidade). Links antigos do Wix redirecionados. Primeira função (pasta api). Botão Trabalhe conosco também no menu do topo e num cartão na seção Contato. Rolagem mais leve: mosaico sem máscaras (cada foto é uma imagem própria), parallax movendo um único bloco, animações paradas quando a seção sai da tela e cabeçalho sem desfoque. Menu em gaveta também em telas de 761 a 1279 px (antes o menu quebrava em duas linhas). |
| 1.0.3 | 30/11/2026 | Fabricantes: rolagem refeita sem a rolagem nativa do navegador (que travava no iPhone). Roda sozinha, acompanha o dedo ao arrastar, ganha embalo ao soltar e para enquanto se segura. Área de toque maior. |
| 1.0.2 | 30/11/2026 | Celular: a página não escorrega mais para os lados ao rolar (menu lateral e imagens contidos na tela). Fabricantes: continuam rodando sozinhos, mas agora dá para arrastar com o dedo (ou mouse) e param enquanto você segura. |
| 1.0.1 | 30/11/2026 | Botões "Portfólio" passam a abrir o PORTFOLIO-ISOLEV-NOV26-R1.pdf. Versão marcada no código (meta "versao"). Criado este controle de versões. |
| 1.0.0 | 30/11/2026 | Site inicial: novo layout institucional, mosaico animado com parallax, versão celular, publicação automática no Azure Static Web Apps. |

## Como registrar uma nova versão

1. Fazer as alterações e salvar no GitHub com a mensagem começando pela versão, ex.: `v1.0.2 — troca da foto do Rochaverá`.
2. Acrescentar uma linha no topo da tabela acima.
3. Atualizar a versão no `index.html` (linha `<meta name="versao" ...>`).
4. Em **Releases → Draft a new release**, criar a tag `v1.0.2` na branch `main`, título `v1.0.2 — resumo`, e publicar.

## Manutenção programada

- **Segredo do envio de e-mail** (app "Site ISOLEV - envio de e-mail"): vence em **nov/2028**. Renovar e atualizar `GRAPH_CLIENT_SECRET` no Static Web App.
- **SAS do contêiner de currículos**: vence em **nov/2031**. Gerar outro e atualizar `CV_SAS`.
