# Custo Variável 1.2 no Painel KM

O serviço continua usando a raiz do repositório e os mesmos comandos do Painel KM. O arquivo principal de dependências inclui os pacotes do Custo. A aplicação privada tem sessão própria e atende apenas a rota `/custo` e suas subrotas.

## Testes antes de publicar

Use Python 3.11 ou superior em um ambiente virtual na raiz do repositório. Os testes usam dados fictícios, SQLite temporário e respostas simuladas do Supabase.

```sh
pip install -r requirements.txt
python -m pip check
python -m unittest acop_online.test_custo -v
gunicorn --check-config app:app
```

A publicação automática acompanha a ramificação principal. Atualizar a ramificação de teste não ativa o módulo no serviço em produção.

## Ativação no Render após autorização

1. Mantenha os comandos de instalação `pip install -r requirements.txt` e de inicialização `gunicorn app:app`. Para a primeira publicação, deixe `CUSTO_ATIVO` ausente ou igual a `0`. Verifique a página inicial, o histórico e os downloads do painel.
2. Confira se a tabela `public.custo_meses` já existe. Só execute `acop_online/custo.sql` em uma instalação nova. A tabela usa uma linha por competência com dados compactados, revisão e indicador de aprovação. Não grava os anexos originais. O histórico público e seu armazenamento continuam separados.
3. Preserve `ADMIN_TOKEN`, `SUPABASE_URL`, `SUPABASE_SECRET_KEY` e as demais configurações do painel. Gere no servidor um segredo aleatório exclusivo com pelo menos 32 caracteres para `CUSTO_SESSION_SECRET`. Deixe `CUSTO_LOCAL` ausente. Nunca coloque senhas ou chaves no Git.
4. Para ativar, defina `CUSTO_ATIVO=1` e aplique a configuração com uma nova implantação. Se faltar configuração, o botão ficará oculto e a rota privada retornará HTTP 503. Com o módulo desligado, a rota retorna HTTP 404.
5. Em HTTPS, entre em `/custo/` com seu nome e a senha administrativa. O nome é declarado pelo responsável. A versão atual pressupõe um único aprovador. No Render, ao iniciar cada processo com o módulo ativo, uma consulta de leitura com limite zero verifica a tabela antes de atender requisições. A consulta usa tempos curtos de conexão e leitura. Se ela falhar, a inicialização continua. O log registra apenas o resultado. Depois de entrar, consulte `/custo/verificar` para verificar a conexão de leitura sem gravar registros. Esse teste não verifica escrita.
6. Valide a importação, a recusa e a aprovação com dados de teste em ambiente isolado. Uma proposta pendente não muda o painel de aprovados. Os downloads do Custo usam a rota privada. A importação aprovada substitui a competência inteira. Guarde uma cópia antes de substituir o mês. O histórico de decisões do programa local não é transferido.

Para desativar o Custo, defina `CUSTO_ATIVO=0` e aplique a configuração. Se necessário, restaure a versão anterior do serviço. Preserve a tabela e seus dados.
