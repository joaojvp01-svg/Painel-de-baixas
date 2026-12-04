# Painel de Baixas & Entregas

Dashboard de logística (React + Vite). Duas telas:
- `/` — painel gerencial completo (upload dos relatórios, KPIs, comparativos)
- `/parceiro/:slug` — tela individual de cada transportadora (gerada automaticamente a partir do nome dela)

## Como os dados são compartilhados

Os dados carregados no painel gerencial ficam salvos num banco de dados (Upstash Redis, plano
gratuito) através de uma função serverless da própria Vercel (`/api/data`). Isso significa que
**qualquer pessoa que abrir o link — gerencial ou de qualquer parceiro — vê a mesma versão mais
recente dos dados**, não importa o navegador ou computador.

Para isso funcionar, você precisa criar uma conta gratuita no Upstash e configurar duas variáveis
de ambiente na Vercel — veja o passo 4 abaixo. **Sem isso, o upload continua funcionando, mas os
dados não ficam salvos entre uma visita e outra.**

## Passo a passo — GitHub

1. Instale o [Git](https://git-scm.com/downloads) e crie uma conta no [GitHub](https://github.com) se ainda não tiver.
2. Crie um repositório novo em github.com → botão **New repository** → dê um nome (ex: `painel-logistica`) → **não** marque "Add a README" → **Create repository**.
3. No seu computador, dentro da pasta deste projeto, rode:
   ```bash
   git init
   git add .
   git commit -m "Primeira versão do painel"
   git branch -M main
   git remote add origin https://github.com/SEU-USUARIO/painel-logistica.git
   git push -u origin main
   ```
   (troque `SEU-USUARIO` e o nome do repositório pelos seus)

## Passo a passo — Vercel

1. Crie uma conta em [vercel.com](https://vercel.com) — dá pra entrar direto com a conta do GitHub.
2. No painel da Vercel, clique em **Add New → Project**.
3. Selecione o repositório `painel-logistica` (a Vercel pede permissão para ler seus repositórios do GitHub na primeira vez).
4. **Antes de clicar em Deploy**, configure o banco de dados compartilhado (veja a seção abaixo) e adicione as variáveis de ambiente. Se preferir, pode fazer isso depois do primeiro deploy também — só vai precisar redeployar.
5. A Vercel detecta sozinha que é um projeto **Vite** — não precisa mudar Build Command (`npm run build`) nem Output Directory (`dist`).
6. Clique em **Deploy** e aguarde (1-2 minutos).
7. Ao terminar, você tem um link tipo `https://painel-logistica.vercel.app` — esse é o painel gerencial.
8. Os links de cada parceiro ficam em `https://painel-logistica.vercel.app/parceiro/NOME-DA-TRANSPORTADORA` — pegue o link certo direto na aba **"Portal do Parceiro"** dentro do painel (tem botão de copiar).

## Configurando o banco de dados compartilhado (Upstash — gratuito)

1. Crie uma conta grátis em [upstash.com](https://upstash.com) (dá pra entrar com GitHub).
2. No painel da Upstash, clique em **Create Database**.
   - Nome: qualquer um (ex: `painel-logistica`)
   - Tipo: **Regional** (mais barato/simples que Global, e é suficiente aqui)
   - Região: escolha uma perto de onde a Vercel vai hospedar (ex: `us-east-1` se a Vercel estiver nos EUA — a região exata não é crítica para este uso)
   - Clique em **Create**
3. Na página do banco criado, role até **REST API** e copie dois valores:
   - `UPSTASH_REDIS_REST_URL`
   - `UPSTASH_REDIS_REST_TOKEN`
4. Na Vercel, entre no seu projeto → **Settings → Environment Variables** e adicione as duas:
   - Nome: `UPSTASH_REDIS_REST_URL` — Valor: (o que você copiou)
   - Nome: `UPSTASH_REDIS_REST_TOKEN` — Valor: (o que você copiou)
   - Marque para os três ambientes (Production, Preview, Development)
5. Vá em **Deployments**, abra os "..." do último deploy e clique em **Redeploy** (as variáveis de ambiente só entram em vigor num novo deploy).

Pronto — a partir daí, todo upload feito no painel gerencial fica visível para qualquer pessoa que
acessar o link, seja o painel gerencial ou a tela de um parceiro específico.

## Atualizando os dados (sem planilha)

O botão **Atualizar dados** (canto superior direito do painel gerencial) abre a tela de atualização:

1. **Relatórios de baixas** — envie os arquivos `Baixas MM.AA.xlsx` (aba HBMDM), os mesmos que iam
   para a pasta da rede. Pode selecionar vários de uma vez. Enviar um arquivo com o **mesmo nome**
   substitui a versão anterior (igual a sobrescrever na pasta).
2. **Relatório de veículos** — qualquer planilha com as colunas `Placa` e `Transportadora`
   (e, se tiver, `Motorista`). Substitui o cadastro e recalcula todas as notas.

O site repete a lógica do Power Query da planilha Controle_de_Baixas: uma linha por NF (se houver
linha com entrega realizada, vale ela), cálculo de Dias até a entrega, Dias em Aberto, Mês da Rota,
SLA, Prazo de Entrega e transportadora pela placa.

- **Primeira vez:** envie todos os relatórios mensais da pasta de uma vez, depois o de veículos.
- **Dia a dia:** envie só o relatório do mês que foi atualizado.
- **Recalcular painel:** atualiza os dias em aberto para a data de hoje sem enviar arquivo.
- **Baixar planilha** (topo do painel e tela de atualização): gera `Status_Atual_Baixas_AAAA-MM-DD.xlsx`,
  versão enxuta da antiga aba "Status Atual" — uma linha por NF, 20 colunas, cabeçalho congelado e filtro.
  Pedido, entregador, data e motivo de devolução aparecem para relatórios enviados a partir desta versão.
- A lixeira ao lado de cada relatório remove aquele arquivo da base (dá para reenviar depois).

Os relatórios ficam guardados compactados no Upstash (~300 KB por mês), em chaves
`logistics-dashboard:baixas-file:*`, `baixas-files`, `baixas-veiculos` e `baixas-summary`.

## Atualizações futuras

Sempre que você editar o código e quiser publicar de novo:
```bash
git add .
git commit -m "Descrição da mudança"
git push
```
A Vercel publica automaticamente a cada `push` na branch `main`.

## Rodando localmente antes de publicar (opcional)

A função `/api/data` só funciona hospedada na Vercel (ou com `vercel dev`, que simula o ambiente
da Vercel localmente). Rodando só com `npm run dev`, o upload vai falhar ao tentar salvar — isso é
esperado, é só para conferir a interface antes de publicar.

```bash
npm install
npm run dev
```
Abre em `http://localhost:5173`.
