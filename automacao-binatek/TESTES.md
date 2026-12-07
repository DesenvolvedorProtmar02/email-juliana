# Relatório de testes

Execução em 7 de dezembro de 2026, no Windows com Node.js v26.13.1, npm 11.20.0, Windows PowerShell e Outlook clássico 16.0.0.20326.

| Verificação | Resultado observado |
| --- | --- |
| Inspeção inicial | O registro do Windows apontou para `Office16\OUTLOOK.EXE`. A classe `Outlook.Application` estava registrada e o COM abriu a pasta padrão `Drafts`. |
| Planilha | O leitor abriu `contatos-teste.xlsx` e confirmou seis registros, incluindo os telefones, os planos e os endereços `@binatek.invalid`. A aba foi renderizada e o arquivo salvo passou nas verificações de formato e fórmulas. |
| HTML e UTF-8 | Foram gerados seis HTMLs distintos. O teste conferiu as quatro variáveis, os valores opcionais, os acentos, as tabelas, o CSS responsivo, os links, os dois arquivos de imagem remotos e a ausência de scripts. Também conferiu o tratamento de caracteres especiais nos campos personalizados. |
| Validação | Foram identificados endereços inválidos, campos obrigatórios vazios, domínios fora de `.invalid` e duplicados com espaços ou maiúsculas. |
| Processamento e persistência | Com respostas do Outlook simuladas, o teste interrompeu o lote entre contatos, reabriu o histórico SQLite, confirmou que o contato já processado não entrou de novo na fila e registrou uma falha por destinatário. |
| Interface local | No Chrome, foram testados o carregamento da amostra, o upload do arquivo, os contadores, a troca de contato na prévia, a conexão com o Outlook, o histórico e o layout estreito. O GIF e a imagem do WhatsApp carregaram na prévia. A API recusou solicitações de criação sem o cabeçalho local ou com origem externa. |
| Integração COM | O Outlook confirmou os campos **Para**, **Assunto** e **HTMLBody** das seis mensagens em memória, incluindo a saudação e os links de imagem. O teste também conferiu a chave de deduplicação e a ausência de identificador de mensagem salva. |

`npm.cmd test` terminou com **4 testes aprovados**. `npm.cmd run test:outlook` confirmou **6 de 6 mensagens em memória**.

A gravação efetiva em **Rascunhos**, a busca de um rascunho já salvo e a renderização na janela do Outlook ficaram para a revisão manual descrita no [README](README.md). Durante os testes foram gravados **zero rascunhos** e enviados **zero e-mails**.
