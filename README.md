# Live Web Viewer para PowerPoint (MVP)

Este projeto implementa um MVP de visualização de páginas web ao vivo no PowerPoint, com foco em uso corporativo.

## Arquitetura geral

A solução usa duas superfícies de add-in para atender ao cenário completo:

1. **Task Pane Add-in (`manifest.xml`)**
   - Painel lateral para inserir URL HTTPS, validar, pré-visualizar e salvar a configuração.
2. **Content Add-in (`manifest-content.xml`)**
   - Componente inserido no slide para renderizar o website em `iframe` durante edição e slideshow.

### Fluxo de dados

- Chave compartilhada: `liveWebViewer.url`
- Persistência: `Office.context.document.settings`
- O task pane grava; o content add-in lê periodicamente e atualiza a renderização.

## Funcionalidades do MVP

### 1) Task Pane

- Campo de URL
- Botão **Visualizar**
- Validação de HTTPS obrigatória
- Mensagens amigáveis de erro
- Pré-visualização em iframe
- Botão **Atualizar página**

### 2) Slide Content

- Renderização em iframe
- Placeholder/status de carregamento
- Fallback informativo para bloqueio por `X-Frame-Options`/`CSP`
- Refresh manual opcional

### 3) Segurança e boas práticas

- Apenas `https://`
- Sem armazenamento de credenciais
- `iframe sandbox` habilitado
- Estrutura pronta para whitelist corporativa (`src/shared/urlPolicy.js`)

## Estrutura do projeto

```text
.
├── manifest.xml
├── manifest-content.xml
├── package.json
├── assets/
└── src/
    ├── shared/
    │   └── urlPolicy.js
    ├── taskpane/
    │   ├── commands.html
    │   ├── taskpane.html
    │   ├── taskpane.css
    │   └── taskpane.js
    └── content/
        ├── content.html
        ├── content.css
        └── content.js
```

## Como o iframe é integrado ao slide

A integração ocorre no **Content Add-in** (`manifest-content.xml`), cujo `SourceLocation` aponta para `src/content/content.html`.
Essa página contém o `iframe` que ocupa a área do add-in no slide e continua visível no modo apresentação.

> Observação: alguns domínios bloqueiam incorporação por política de segurança (`X-Frame-Options` ou `frame-ancestors` via CSP). O MVP exibe fallback para esse caso.

## Teste local (PowerPoint Desktop e Web)

### Pré-requisitos

- Node.js LTS
- Certificado HTTPS local confiável
- PowerPoint Desktop (Windows/Mac) ou PowerPoint Web

### 1) Suba o servidor local

```bash
npm run start
```

O script espera certificados em:

- `certs/localhost.pem`
- `certs/localhost-key.pem`

### 2) Faça sideload dos manifests

- Upload de `manifest.xml` (task pane)
- Upload de `manifest-content.xml` (viewer no slide)

### 3) Cenários de validação sugeridos

1. URL inválida (`abc`) ⇒ erro amigável.
2. URL HTTP (`http://`) ⇒ bloqueio por segurança.
3. URL HTTPS permitida ⇒ renderiza no painel e no slide.
4. URL HTTPS com bloqueio de embed ⇒ fallback informativo.
5. Slideshow ⇒ conteúdo permanece visível.

## Publicação no repositório

### Publicar commit local

```bash
git add .
git commit -m "Improve MVP with shared URL policy and publish scripts"
```

### Publicar no remoto

```bash
git remote add origin <URL_DO_REPOSITORIO>
git push -u origin <SUA_BRANCH>
```

Se o remoto já existir:

```bash
git push
```
