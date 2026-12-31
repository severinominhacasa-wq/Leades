# Leades

Painel de gestão de leads e clientes em formato de planilha, ligado ao projeto Supabase `crm-mrv`.

## O que está incluído

- Login pelo Supabase Auth, sem cadastro público.
- Abas separadas para Leads e Clientes.
- Grade editável: nome, telefone, e-mail, origem, etapa, prioridade, interesse, próximo passo e observações.
- Busca e filtros por etapa, prioridade e origem.
- Importação de Excel `.xlsx` com prévia, conferência de duplicados e confirmação antes de gravar.
- Exportação da visão atual e download de modelo Excel.
- Reaproveitamento das tabelas existentes `public.clients` e `public.leads`; nenhuma tabela nova é criada.
- Alterações feitas pelo cliente Supabase usando a chave publicável e as políticas RLS existentes.

## Desenvolvimento local

1. Use Node.js 22.13 ou superior.
2. Copie `.env.example` para `.env.local`.
3. Execute `npm install`.
4. Execute `npm run dev`.

## Variáveis

- `VITE_SUPABASE_URL`
- `VITE_SUPABASE_PUBLISHABLE_KEY`

Use a chave publicável. Nunca coloque `service_role` ou uma chave secreta no navegador.

## Modelo de importação

A primeira aba do arquivo precisa ter cabeçalhos na primeira linha. Cabeçalhos aceitos:

- Obrigatório: `Nome` (ou `Nome completo`, `Cliente`, `Nome do cliente`).
- Cliente: `E-mail`, `Telefone`, `Origem`, `Observações`, `Não contatar`.
- Lead opcional: `Etapa`, `Prioridade`, `Interesse`, `Próximo passo`.

A linha sem dados de lead cria/atualiza apenas o cliente. Se houver campos de lead, o painel atualiza o lead mais recente daquele cliente ou cria um novo quando não existir.

A importação aceita até 500 linhas por arquivo e 12 MB por arquivo, com limites de descompressão do XLSX. Células vazias não apagam valores existentes. Linhas ambíguas, repetidas ou que só coincidem pelo nome ficam marcadas para revisão e são ignoradas até a confirmação. Nenhum registro é apagado.

## Segurança

- Não há cadastro público de usuários.
- Consultas e alterações usam as políticas RLS de `clients` e `leads`.
- O `owner_id` vem da sessão autenticada; não é preenchido pelo usuário na planilha.
- O painel não oferece exclusão permanente; o campo "Não contatar" pode ser ajustado sem apagar o histórico.
