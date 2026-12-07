# Atendimento · instalação (uma vez, cerca de 15 minutos, custo zero)

O Atendimento é o sistema dos clientes **avulsos**. Os mensalistas continuam no Hub de pedidos.

```
Cliente (celular)            Você (Hub › Atendimento)
wilsonamorim.com.br/         painel.wilsonamorim.com.br/
  atendimento/ (Comece)        atendimento/
  atendimento/cliente/?c=…        │
          │                       │
          └──── API (Apps Script) ┘ ── Planilha "Atendimento · Base"
                    │                 Drive: pasta por cliente
                    └── Telegram (avisos insistentes)
```

## 1. Planilha e API

1. Crie uma planilha nova no Google Drive chamada **Atendimento · Base**.
2. Menu **Extensões › Apps Script**. Apague o conteúdo e cole todo o arquivo `apps-script/Codigo.gs`. Salve.
3. No seletor de funções, escolha **instalar** e clique em **Executar**. Autorize o acesso (Planilhas, Drive, Documentos e serviços externos, por causa do Telegram).
4. Em **Executar › Registro de execução** aparecem duas senhas: a sua (`wa-…`) e a da advogada (`adv-…`). Guarde as duas.
5. **Implantar › Nova implantação › App da Web**: Executar como **Eu**, Quem pode acessar **Qualquer pessoa**. Copie a URL que termina em `/exec`.

## 2. Ligar o site e o painel

Cole a URL `/exec` em dois arquivos:

- `paginas/atendimento/config.js` → `window.ATD_API = 'https://script.google.com/…/exec';`
- `painel/atendimento/config.js` → a mesma linha.

Publique os dois repositórios (GitHub Pages), como já é feito com o site e o painel.

## 3. Avisos insistentes no Telegram (grátis)

1. No Telegram, fale com **@BotFather**, envie `/newbot`, dê um nome e copie o token.
2. No painel: **Atendimento › Configurações**, cole o token e salve.
3. Abra o seu robô no Telegram, envie "oi" e clique em **Testar**.

A cada pedido chega uma mensagem com os botões **✓ Visto** e **Abrir painel**. Sem o "Visto", o aviso se repete a cada 10 minutos, fora do horário de silêncio (21h às 7h, ajustável).

## 4. Procuração automática (registro de marca)

1. Peça à advogada o modelo da procuração em **Google Docs**.
2. Troque os dados variáveis pelos marcadores: `{{RAZAO}} {{DOC}} {{ENDERECO}} {{PROPRIETARIO}} {{CPF}} {{ESTADO_CIVIL}} {{EMAIL}} {{TELEFONE}} {{MARCA}} {{CIDADE_DATA}}`.
3. Copie o ID do documento (o trecho longo da URL, entre `/d/` e `/edit`) e cole em **Configurações › ID do modelo de procuração**.
4. Envie à advogada o endereço `painel.wilsonamorim.com.br/atendimento/` e a senha `adv-…`. Ela vê só os registros de marca.

> Confirmado com a advogada: a procuração pode ser assinada digitalmente (gov.br ou certificado ICP-Brasil).

## 5. WhatsApp Business (respostas rápidas)

Em **Configurações** do painel há a lista de links prontos. Salve como respostas rápidas, por exemplo:

| Atalho | Mensagem |
|---|---|
| `/comece` | Olá! Preparei tudo em um só lugar para você entender como funciona e pedir o orçamento: wilsonamorim.com.br/atendimento/ |
| `/site` | Para o orçamento do seu site: wilsonamorim.com.br/atendimento/?s=site#orcamento |
| `/capa` | Para o orçamento da capa do seu livro: wilsonamorim.com.br/atendimento/?s=capa#orcamento |
| `/marca` | Para proteger a sua marca: wilsonamorim.com.br/atendimento/?s=registro#orcamento |

Use também a **mensagem de saudação** do WhatsApp Business com o link `/comece`.

## 6. Fonte FF Clan Pro no site

As páginas já chamam a FF Clan Pro pelos arquivos `atendimento/fontes/clan-news.woff2`, `clan-medium.woff2`, `clan-bold.woff2` e `clan-black.woff2`. Coloque esses arquivos lá **somente se a sua licença permitir uso na web** (webfont). Sem eles, as páginas usam a Manrope, gratuita e parecida.

## Como mudar textos, perguntas e etapas

Tudo fica em um arquivo só: `paginas/atendimento/servicos.js` (serviços, o que inclui, briefings, mensagens de WhatsApp de cada etapa, prazo de 6 meses). Mudou ali, muda no site, no link do cliente e no painel.

## Onde ficam os dados

- **Planilha Atendimento · Base:** abas clientes, projetos, eventos, respostas, pagamentos, arquivos, comunicados.
- **Drive:** pasta "Atendimento · Clientes avulsos", com uma subpasta por cliente e projeto (Briefing, Comprovantes, Registro, Entrega).
- **Entrega:** coloque os arquivos finais na subpasta **Entrega** do cliente e avance o projeto para "Entrega". O link fica público por 6 meses, o cliente recebe lembrete 30 dias antes e depois o compartilhamento é encerrado. Nada é apagado.
