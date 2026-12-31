# Custo Variável 1.2

O módulo funciona no serviço Flask existente e reutiliza km_processor.py e detailed_report.py do painel. A tela de programação exige autenticação e mantém as propostas fora da versão aprovada. A visão privada do Painel KM consulta apenas o Custo aprovado. O histórico público e o bucket do Painel KM permanecem separados.

## Preparação

- Use a pasta que contém app.py, requirements.txt e acop_online. Teste em uma ramificação separada. Não envie planilhas, pastas de dados ou arquivos de credenciais.
- Em um ambiente virtual, instale as dependências e rode os testes.

      python -m pip install -r requirements.txt -r acop_online/requirements.txt
      python -m unittest acop_online.test_custo -v
      python -m gunicorn --check-config acop_online.entry:app

- No projeto Supabase usado pelo painel, confira o backup e a existência de public.custo_meses. Se for uma instalação nova, aplique acop_online/custo.sql no editor SQL. Se a tabela existir, compare estrutura e permissões antes de aplicar qualquer alteração. O banco recebe uma linha por competência com controle de versão e dados compactados. O anexo original não é salvo nesse módulo.
- Preserve no servidor ADMIN_TOKEN, SUPABASE_URL e SUPABASE_SECRET_KEY. Crie CUSTO_SESSION_SECRET com um segredo aleatório exclusivo de pelo menos 32 caracteres e mantenha CUSTO_LOCAL ausente. Defina CUSTO_ATIVO=1 somente após preparar o banco e a configuração. Não coloque valores secretos no Git.
- No serviço Render que usa o painel, preserve as opções atuais de inicialização. Para a estrutura deste repositório, acrescente o segundo arquivo de dependências ao comando de instalação e troque app:app por acop_online.entry:app no comando de inicialização.

      pip install -r requirements.txt -r acop_online/requirements.txt
      gunicorn acop_online.entry:app --timeout 180

## Conferência e retorno

1. Confira a página inicial e os downloads do Painel KM. Em HTTPS, abra /custo/ com a senha administrativa do servidor. O nome é declarado pelo responsável. Essa versão pressupõe um único aprovador. Não compartilhe o acesso administrativo.
2. Depois do login, /custo/verificar consulta a estrutura da tabela sem gravar dados. Teste importação, recusa, aprovação e exportação em um ambiente de teste. Confirme que as decisões persistem depois de reiniciar.
3. Exporte o mês completo do programa local para importar no serviço. A importação aprovada substitui a competência inteira. Guarde uma cópia antes de substituir uma versão vigente. O histórico local de decisões não é transferido.
4. Para desativar o módulo, defina CUSTO_ATIVO=0 e reinicie. Para desfazer a integração, retome os comandos e a versão anteriores do serviço. Preserve a tabela e seus dados.
