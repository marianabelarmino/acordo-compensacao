# Acordo de Compensação de Horas — projeto para publicar

Este é o mesmo protótipo que testamos no Claude, agora como um projeto de verdade
que você pode colocar num link público (`algo.vercel.app`), acessível por qualquer
pessoa, sem precisar de conta no Claude.

O que mudou em relação ao protótipo: os dados agora são salvos de verdade num banco
de dados (Supabase, gratuito), em vez de ficarem só dentro do Claude.

## O que ainda é "protótipo" mesmo depois de publicado

Antes de seguir, alguns pontos importantes de honestidade:

- **Login/senha**: continuam sendo verificados dentro do próprio site (não é uma
  autenticação real tipo Microsoft 365). Qualquer pessoa que souber uma senha entra.
- **Segurança dos dados**: para simplificar, liberei leitura/escrita geral no banco
  (veja `supabase/schema.sql`). Isso significa que, tecnicamente, alguém que abrir o
  código do site e souber usar ferramentas de desenvolvedor consegue ler/alterar os
  dados sem passar pela tela de login. Para um piloto controlado com o time isso é
  aceitável; para dados sensíveis de verdade (com 300 pessoas), o próximo passo é
  trocar por Supabase Auth ou pela integração com Microsoft 365 já descrita no
  documento de especificação.
- **Assinatura eletrônica**: continua simulada (sem validade jurídica real).

Ou seja: isso é um degrau real acima do protótipo (funciona fora do Claude, os dados
não se perdem, qualquer um pode acessar pelo link) — mas ainda não é o sistema
"blindado" para produção em larga escala que descrevemos no documento de
especificação. Para isso, o caminho continua sendo o time de TI ou um desenvolvedor
usando aquele documento como base.

## Passo a passo para publicar

### 1. Criar o banco de dados (Supabase — gratuito)

1. Acesse https://supabase.com e crie uma conta gratuita.
2. Clique em "New project". Dê um nome (ex: `acordo-compensacao`) e uma senha de
   banco (guarde essa senha, mas ela não será usada neste guia).
3. Espere o projeto ser criado (~2 minutos).
4. No menu lateral, abra **SQL Editor** → **New query**.
5. Abra o arquivo `supabase/schema.sql` deste projeto, copie todo o conteúdo, cole
   no editor e clique em **Run**.
6. No menu lateral, vá em **Settings** → **API**. Copie dois valores:
   - **Project URL**
   - **anon public key**

### 2. Configurar o projeto localmente

1. Instale o [Node.js](https://nodejs.org) (versão 18 ou mais recente), se ainda não tiver.
2. Abra um terminal na pasta deste projeto e rode:
   ```
   npm install
   ```
3. Copie o arquivo `.env.example` para um novo arquivo chamado `.env`:
   ```
   cp .env.example .env
   ```
4. Abra o `.env` e cole os dois valores que você copiou do Supabase:
   ```
   VITE_SUPABASE_URL=https://seu-projeto.supabase.co
   VITE_SUPABASE_ANON_KEY=sua-chave-anon-aqui
   ```
5. Teste localmente:
   ```
   npm run dev
   ```
   Abra o link que aparecer (algo como `http://localhost:5173`) e confirme que o
   login funciona e os dados salvam (recarregue a página — os dados devem continuar
   lá, confirmando que está gravando no Supabase e não só na memória do navegador).

### 3. Publicar no ar (Vercel — gratuito)

1. Suba este projeto para um repositório no GitHub (crie uma conta gratuita em
   https://github.com se não tiver, crie um novo repositório, e suba os arquivos —
   pelo GitHub Desktop é o jeito mais simples se você não usa terminal para isso).
2. Acesse https://vercel.com e crie uma conta gratuita (pode entrar direto com o
   GitHub).
3. Clique em **Add New → Project**, escolha o repositório que você acabou de criar.
4. Antes de clicar em Deploy, abra **Environment Variables** e adicione as mesmas
   duas variáveis do `.env`:
   - `VITE_SUPABASE_URL`
   - `VITE_SUPABASE_ANON_KEY`
5. Clique em **Deploy**. Em cerca de 1 minuto, a Vercel te dá um link público, por
   exemplo `acordo-compensacao.vercel.app` — esse é o link que você compartilha com
   todo mundo, sem precisar de Claude nem de conta em nada.

### Contas de teste (as mesmas do protótipo)

Depois de publicado, os primeiros logins ainda são os de demonstração — vale trocar
as senhas assim que possível pela própria tela de "Gestores" / "Diretoria" no painel
do RH:

- RH: `rh` / `RH2026`
- Diretor(a) Geral: `diretor.geral` / `trocar123`
- Diretora Administrativa: `diretora.administrativa` / `trocar123`
- Diretor Pedagógico: `diretor.pedagogico` / `trocar123`
- Gestores: `daniela.galhera` e `marcos.lima` / `trocar123`

## Dúvidas / próximos passos

Se quiser evoluir a segurança (login real, RLS travado por papel) ou trocar a
assinatura simulada por um provedor de verdade (Clicksign, Autentique, D4Sign),
volte ao documento de especificação técnica — ele já mapeia exatamente esses
próximos passos.
