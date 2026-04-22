Tem a opção de observações e de registrar quando foi enviado mensagem no whats, é importante que o sistema consiga tratar isso para os usuarios do app antigo


# Verificacao e Envio de XML por Backup Firebird

Este projeto automatiza a primeira etapa do processo mensal de envio de XML.

O script principal de processamento agora fica em [processo/XML.py](/c:/Users/Admin/Desktop/xml/processo/XML.py). Ele percorre todas as bases em `processo/BasesZip`, restaura os backups Firebird, verifica se existem bloqueios de envio no periodo analisado, identifica o e-mail do contador e, quando a base estiver liberada, monta o pacote de envio com XMLs e PDF.

O monitor web e separado do processamento e roda em Node.js por meio de [monitor.js](/c:/Users/Admin/Desktop/xml/monitor.js).

Tambem existe a automacao do portal em [baixar_backups.py](/c:/Users/Admin/Desktop/xml/baixar_backups.py), que encaminha a execucao para [processo/baixar_backups.py](/c:/Users/Admin/Desktop/xml/processo/baixar_backups.py). Hoje ela faz login no portal, abre `Cadastro de Clientes`, percorre os codigos da planilha e registra em `processo/codigos_empresas_mes_atual.txt` as empresas cujo campo de data pertence ao mes atual.

## Objetivo

Hoje o fluxo atende estes pontos:

- analisar todas as bases presentes em `processo/BasesZip`
- verificar bloqueios de envio no mes passado
- localizar o e-mail do contador no banco
- indicar quais bases exigem contato
- gerar uma planilha consolidada
- montar e enviar um pacote de teste para as bases aptas

## Fluxo atual

Ao executar o script, ele:

1. procura todos os `.zip` na pasta `processo/BasesZip`
2. descompacta os arquivos em `tempBD`
3. localiza os `.FBK`
4. restaura cada backup para `.FDB`
5. consulta NFe e NFCe no periodo do mes passado
6. busca o e-mail do contador em `T004_CA_EMAIL_EXPORTACOES`
7. atualiza o progresso no terminal e em `processo/monitor_data/status.json`
8. gera a planilha `processo/relatorio_xml_mes_passado.xlsx`
9. para cada base apta, extrai os XMLs do banco
10. monta o pacote com pastas `NFe` e `NFCe`
11. gera um PDF no estilo "Relatorio Geral da Empresa"
12. cria um `.zip` final para envio
13. envia o pacote para o e-mail de teste

## Estrutura esperada

```text
xml/
|-- static/
|-- templates/
|-- processo/
|   |-- BasesZip/
|   |-- codigos_empresas_mes_atual.txt
|   |-- baixar_backups.py
|   |-- monitor_data/
|   |   |-- backups_debug/
|   |-- saida_envio/
|   |-- tempBD/
|   |-- relatorio_xml_mes_passado.xlsx
|   |-- XML.py
|-- baixar_backups.py
|-- monitor.js
|-- package.json
|-- XML.py
|-- README.md
```

O arquivo [XML.py](/c:/Users/Admin/Desktop/xml/XML.py) na raiz ficou apenas como atalho para executar [processo/XML.py](/c:/Users/Admin/Desktop/xml/processo/XML.py).
O arquivo [baixar_backups.py](/c:/Users/Admin/Desktop/xml/baixar_backups.py) na raiz faz o mesmo para [processo/baixar_backups.py](/c:/Users/Admin/Desktop/xml/processo/baixar_backups.py).

## Requisitos

- Windows
- Python 3
- Node.js 22+
- Brave Browser instalado
- Firebird 2.5 instalado
- `gbak.exe` e `isql.exe` em:

```text
C:\Program Files\Firebird\Firebird_2_5\bin
```

- bibliotecas Python:

```powershell
python -m pip install openpyxl selenium fdb reportlab rich pymupdf
```

`pymupdf` nao e obrigatorio para o fluxo principal, mas pode ser util para validar visualmente os PDFs gerados.
`rich` e usado para a barra de progresso bonita no terminal.

## Execucao rapida

Para o uso normal, abra dois terminais na pasta do projeto.

### Terminal 1 - processamento

```powershell
python .\XML.py
```

### Terminal 2 - monitor web em Node

```powershell
node .\monitor.js
```

Ou, se preferir:

```powershell
npm start
```

## Como rodar manualmente

No PowerShell, dentro da pasta do projeto:

```powershell
python .\XML.py
```

Durante a execucao:

- o terminal mostra uma barra de progresso com `rich`
- o arquivo `processo/monitor_data/status.json` e atualizado em tempo quase real

## Automacao do portal

O script `baixar_backups.py` cuida da etapa de acesso ao portal. Apesar do nome historico, ele ainda nao baixa os arquivos de backup automaticamente; hoje ele faz a navegacao inicial no sistema e a triagem dos codigos de empresa.

### Como executar

No PowerShell, dentro da pasta do projeto:

```powershell
python .\baixar_backups.py
```

### O que ele faz hoje

- abre o portal configurado em `PORTAL_URL`
- solicita login e senha no terminal
- inicia o Brave com perfil temporario do Selenium
- conclui o login e aguarda a area principal do portal
- abre `Cadastro de Clientes`
- percorre os codigos vindos de `empresas todos.xlsx`
- seleciona cada empresa, abre a aba de dados e le a data do cadastro
- grava em `processo/codigos_empresas_mes_atual.txt` apenas os codigos que pertencem ao mes atual

### Arquivos usados e saidas

- planilha padrao: `empresas todos.xlsx`
- arquivo de saida: `processo/codigos_empresas_mes_atual.txt`
- diagnosticos em falha: `processo/monitor_data/backups_debug`

Quando ocorre erro no portal, a automacao salva:

- um `.txt` com contexto da falha
- um `.html` com o DOM capturado
- um `.png` com screenshot da tela atual

### Variaveis de ambiente uteis

```powershell
$env:PORTAL_URL="http://192.168.1.11:8078/"
$env:PLANILHA_EMPRESAS_PATH="C:\\Users\\Admin\\Desktop\\xml\\empresas todos.xlsx"
$env:BRAVE_PATH="C:\\Program Files\\BraveSoftware\\Brave-Browser\\Application\\brave.exe"
python .\baixar_backups.py
```

## Monitor web

O projeto agora tambem possui um monitor web em:

- [monitor.js](/c:/Users/Admin/Desktop/xml/monitor.js)
- [package.json](/c:/Users/Admin/Desktop/xml/package.json)

Ele le o arquivo:

- `processo/monitor_data/status.json`

Esse arquivo e atualizado automaticamente pelo `XML.py` durante a execucao.

O monitor e somente leitura: ele exibe o andamento e disponibiliza os arquivos gerados para consulta no navegador.
Ele nao executa o processamento; apenas mostra o status gravado pelo `XML.py`.
Agora ele tambem possui um botao para iniciar o processamento direto pelo navegador.

### Como subir o monitor

Em outro terminal, dentro da pasta do projeto:

```powershell
node .\monitor.js
```

Ou, se preferir:

```powershell
npm start
```

O monitor usa apenas modulos nativos do Node, entao nao precisa de `npm install`.

## Inicializacao automatica no Windows

Para deixar o monitor subindo sozinho pelo Agendador de Tarefas quando voce entrar no Windows, use um destes arquivos na raiz do projeto:

```text
instalar_monitor_inicializacao.cmd
remover_monitor_inicializacao.cmd
```

Se preferir via PowerShell:

```powershell
powershell -ExecutionPolicy Bypass -File .\service\install_monitor_task.ps1 -StartNow
```

Esse instalador cria a tarefa `XML Monitor Web`, dispara o `monitor.js` em segundo plano e grava logs em:

```text
processo\monitor_data\service_logs
```

Arquivos principais de log:

- `monitor_service.log`
- `monitor_stdout.log`
- `monitor_stderr.log`

Observacao importante:

- a tarefa foi configurada para iniciar no **logon do usuario atual**, que e a forma mais estavel para este projeto porque ele usa Node, subprocessos Python e acesso a caminho de rede como `\\suporte7\...`

## BD interno de empresas enviadas

O monitor agora mantem um banco SQLite proprio em:

- `processo/monitor_data/controle_envios_xml.db`

Esse banco guarda, por competencia mensal, quais empresas ja tiveram o envio marcado no monitor. Ele pode receber registros de tres origens:

- `Gerenciador`: quando o monitor encontra o envio no `T003_REGISTROS`
- `Monitor`: quando o envio para a contabilidade conclui com status `ENVIADO`
- `Manual`: quando voce marca a empresa manualmente no popup da verificacao

### Como fazer o registro manual

1. clique em `Verificar backup do mes`
2. espere a grade de empresas abrir
3. selecione as empresas que ja foram enviadas fora do monitor
4. clique em `Registrar envio manual`

Se precisar desfazer apenas os lancamentos manuais, use o botao `Remover manual` no mesmo popup.

O site fica disponivel em:

- `http://SEU_IP:8081`

Exemplo:

- `http://192.168.0.25:8081`

Por padrao, o monitor usa a porta `8081`, porque a porta `101` costuma ser bloqueada em navegadores com `ERR_UNSAFE_PORT`.

Se quiser alterar a porta:

```powershell
$env:MONITOR_PORT="3001"
node .\monitor.js
```

### O que o monitor mostra

- status atual da execucao
- barra de progresso
- botao para iniciar o processamento
- periodo analisado
- totais gerais
- bases analisadas
- documentos com bloqueio
- envios gerados
- link para abrir o XLSX
- links para ZIP e PDF dos pacotes aptos

### Acesso pela rede

Para outras pessoas acessarem pelo navegador:

- seu computador precisa estar ligado
- o `monitor.js` precisa estar em execucao
- o `XML.py` precisa ter sido executado ao menos uma vez para gerar `processo/monitor_data/status.json`
- a porta configurada do monitor precisa estar liberada no firewall do Windows
- se o acesso for fora da rede local, tambem sera preciso configurar roteador/NAT

## Periodo analisado

O script usa automaticamente o mes passado.

Exemplo:

- se a data atual for `2026-04-03`
- o periodo analisado sera de `2026-03-01` ate `2026-03-31`

No PDF, as datas sao exibidas no formato `dd-mm-aaaa`.

## Regras de status

### NFe

Os status considerados sao:

- `AUTORIZADA`
- `CANCELADA`
- `EM DIGITACAO`
- `INUTILIZADA`
- `DENEGADA`

Bloqueia o envio quando existir:

- `EM DIGITACAO`

### NFCe

Os status considerados sao:

- `AUTORIZADA`
- `AGUARDANDO`
- `CANCELADA`
- `EM DIGITACAO`
- `INUTILIZADA`

Bloqueia o envio quando existir:

- `EM DIGITACAO`
- `AGUARDANDO`

## E-mail do contador

O script detecta a tabela `T004_FAZENDA` ou `T004_FAZENDAS` e busca:

- `T004_CA_EMAIL_EXPORTACOES`

Tambem utiliza dados da empresa para o PDF, quando disponiveis:

- `T004_CA_NOME`
- `T004_CA_RAZAO_SOCIAL`
- `T004_CA_CNPJ`

## Regra de acao recomendada

- `Entrar em contato com o cliente/contador`
  quando existe bloqueio e ha e-mail do contador
- `Entrar em contato com o cliente e validar email do contador`
  quando existe bloqueio e nao ha e-mail do contador
- `Pode seguir com o envio do XML`
  quando nao existe bloqueio e ha e-mail do contador
- `Sem bloqueios, mas falta email do contador`
  quando nao existe bloqueio e nao ha e-mail do contador

## Saidas geradas

O script gera:

- `processo/relatorio_xml_mes_passado.txt`
- `processo/relatorio_xml_mes_passado.xlsx`
- pasta `processo/saida_envio`

### Planilha Excel

A planilha possui:

- aba `Resumo`
- aba `Detalhes`

Na aba `Resumo`, cada base mostra:

- quantidades de NFe
- quantidades de NFCe
- e-mail do contador
- acao recomendada

Na aba `Detalhes`, aparecem apenas os documentos que bloqueiam o envio no periodo analisado.

### Pacote de envio

Somente as bases com acao `Pode seguir com o envio do XML` seguem para empacotamento e envio.

Para cada base apta, o script cria:

- uma pasta em `processo/saida_envio/<base>/`
- um pacote `.zip`
- um PDF com resumo visual da empresa

Estrutura do pacote:

```text
Pacote_XML_<base>.zip
|-- NFe/
|-- NFCe/
|-- Relatorio_<base>.pdf
```

### PDF

O PDF foi desenhado no estilo de relatorio operacional, com:

- cabecalho azul escuro
- faixa dourada
- dados da empresa
- panorama em cartoes
- tabela simples com o conteudo do envio

Ele mostra:

- codigo da base
- nome da empresa
- razao social
- CNPJ
- data/hora de geracao
- periodo analisado
- totais principais do envio
- tabela `Conteudo do envio` com os ZIPs de `NFe` e `NFCe`

Ele nao mostra:

- cartao de bloqueios
- secao `Resumo operacional`
- linha `PDF | Relatorio geral do envio | 1`

## Envio de e-mail de teste

Hoje o envio esta em modo de teste.

As bases aptas sao enviadas para:

- `lucas26dirbal@gmail.com`

O corpo do e-mail e simples e o anexo principal e o `.zip` com os XMLs e o PDF.

## Configuracao SMTP

O envio pode usar estas variaveis de ambiente:

```powershell
$env:SMTP_HOST="smtp.seu-servidor.com"
$env:SMTP_PORT="587"
$env:SMTP_USER="seu-usuario"
$env:SMTP_PASSWORD="sua-senha"
$env:SMTP_SENDER="remetente@dominio.com"
$env:SMTP_USE_TLS="yes"
$env:EMAIL_DESTINO_TESTE="lucas26dirbal@gmail.com"
```

## Observacoes

- por padrao, o `XML.py` limpa no inicio de cada execucao as pastas `processo/tempBD` e `processo/saida_envio`, alem dos relatorios antigos
- os `.zip` em `processo/BasesZip` nao sao apagados automaticamente, porque sao a entrada do processamento
- se quiser preservar os artefatos antigos em uma execucao especifica, use `LIMPAR_PROCESSADOS_ANTERIORES=no`
- todas as bases em `processo/BasesZip` sao analisadas
- somente as bases aptas seguem para envio
- o monitor web usa Node.js e nao depende de servidor Python
- a automacao `baixar_backups.py` depende do portal estar acessivel na rede local
- o diagnostico HTML/PNG/TXT do portal fica em `processo/monitor_data/backups_debug`

## Proximos passos naturais

- baixar os backups automaticamente a partir da tela de cadastro
- trocar o destinatario de teste pelo e-mail real do contador
- separar visualmente bases prontas, bloqueadas e sem e-mail
- permitir periodo manual para testes fora do mes passado
