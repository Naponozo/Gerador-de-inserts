Automatizando a carga de dados: do Excel para scripts PL/SQL em segundos

Desenvolvi um agente em Python que transforma planilhas Excel em scripts PL/SQL (.cor) prontos para execução no Oracle, eliminando a montagem manual de INSERTs.

Como funciona:
O agente lê todas as planilhas de uma pasta, trata cada aba como uma tabela e gera, linha a linha, um bloco PL/SQL completo por tabela, com controle de transação (COMMIT/ROLLBACK) e tratamento de exceções.

O que ele resolve:
✅ Remove linhas duplicadas antes de gerar o script
✅ Se um registro já existe no banco, ignora e segue para o próximo INSERT
✅ Se a tabela não existe, avisa e continua com as demais
✅ Se um registro depende de uma tabela pai (chave estrangeira), guarda o INSERT e tenta de novo no final, sem exigir ordem nas planilhas
✅ Converte datas para TO_DATE e interpreta sysdate como função, não como texto
✅ Ao final, mostra um resumo por tabela: inseridos, duplicados, sem pai e erros

Resultado: menos retrabalho, menos erro manual e mais rastreabilidade em cada carga.

Também empacotei a ferramenta em um executável com um .bat, para que qualquer pessoa da equipe use sem precisar instalar Python.

Tecnologias: Python, openpyxl, Oracle PL/SQL, PyInstaller.

#Python #Oracle #PLSQL #Automação #Excel #DadosDeTecnologia #Produtividade
