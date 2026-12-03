# Controle de Abastecimento de Diesel

Aplicação web integrada em uma única pasta de projeto: React + TypeScript no navegador, API Express e banco SQLite persistente no servidor. Os dados operacionais não são salvos no `localStorage` e não há registros fictícios pré-carregados.

## Requisitos

- Node.js 22 LTS ou superior, com npm.
- Windows, Linux ou macOS.

## Executar em desenvolvimento

```powershell
npm install
npm run dev
```

O Vite abre a interface em `http://localhost:5173` e encaminha `/api` para `http://localhost:3001`. Em outro terminal, inicie a API:

```powershell
npm start
```

Se a API estiver em outra porta, defina `API_PROXY_TARGET` antes de iniciar o Vite (por exemplo, `http://localhost:3002`).

Para validar e executar testes:

```powershell
npm run check
npm test
npm run build
```

Após o build, `npm start` serve a interface compilada e a API em `http://localhost:3001`.

## Instalador para Windows

Em um computador Windows com Node.js e npm, gere o instalador com:

```powershell
npm install
npm run installer:win
```

O instalador fica na pasta `release`. No computador de destino, basta executar o instalador e abrir **Controle de Abastecimento** pelo atalho criado; não é necessário instalar Node.js. Para executar a versão desktop diretamente durante o desenvolvimento, use `npm run desktop`.

O aplicativo grava os dados em SQLite no computador, em `%LOCALAPPDATA%\ControleAbastecimento`. Cada operação é confirmada no banco automaticamente. Fechar e reabrir o aplicativo, ou instalar uma atualização, mantém usuários, estoque e históricos. A desinstalação não remove essa pasta de dados; preserve-a para continuar usando o banco ou faça uma cópia de segurança antes de qualquer manutenção do computador.

No aplicativo desktop, a sessão é encerrada ao iniciar o programa novamente; será necessário fazer login após cada reabertura. Isso não remove usuários nem dados operacionais.

Se houver um banco antigo em `data\diesel.sqlite` na pasta do projeto, a primeira inicialização no Windows o copia para a pasta local do usuário sem apagar o original.

## Primeiro acesso

No primeiro acesso, crie a conta administradora com usuário e senha numérica de exatamente 4 dígitos. Não existe senha padrão. Senhas de contas existentes permanecem válidas após atualizações. Como um PIN curto é menos seguro que uma senha longa, escolha um código único e proteja o acesso ao computador. Depois:

1. Em **Controle do tanque**, registre o saldo físico inicial; sua conta será associada automaticamente como responsável. O tanque começa sem saldo configurado, não com um valor de demonstração.
2. Ao registrar o primeiro abastecimento de uma placa, o veículo será criado automaticamente.
3. Comece a registrar abastecimentos.

Perfis: Administrador (gestão, entradas, ajustes, cancelamentos e usuários), Operador (registro de abastecimento) e Consulta (leitura de históricos e relatórios). Ações administrativas e alterações relevantes geram registros de auditoria.

## Persistência e migrations

- No instalador Windows, banco padrão: `%LOCALAPPDATA%\ControleAbastecimento\diesel.sqlite`. Em outros ambientes, o banco padrão é `data/diesel.sqlite`; diretório e arquivo podem ser redefinidos com `DATA_DIRECTORY` e `DATABASE_PATH`.
- O schema inicial versionado está em `server/migrations/001_initial.sql`. Tabelas e índices são criados sem apagar dados preexistentes.
- SQLite usa WAL, gravações síncronas e chaves estrangeiras. Backups devem incluir o banco e seus arquivos WAL/SHM após parar a aplicação ou por um procedimento de backup consistente.
- Os dados são gravados no SQLite local, não no navegador. Fechar apenas a aba não apaga os dados; ao iniciar novamente o servidor com a mesma pasta de dados, usuários, estoque e históricos são carregados.
- Alterações confirmadas são enviadas por eventos em tempo real aos navegadores autenticados conectados à mesma instância do servidor. Em uma hospedagem com várias instâncias, será necessário configurar um serviço compartilhado de publicação de eventos.
- Para encerrar o servidor localmente, use `Ctrl+C` no terminal. O servidor fecha a conexão SQLite de forma limpa antes de sair.
- O aplicativo desktop Windows escuta somente em uma porta local do próprio computador; não disponibiliza a API para outros computadores da rede.
- A capacidade inicial é 5.000 L; o alerta de estoque baixo inicia em 1.000 L e pode ser alterado por um administrador.
- O segredo de sessão é aleatório e persistido em `data/.jwt-secret` quando `JWT_SECRET` não está definido. Esses arquivos de operação estão excluídos do Git.
- Para futuras alterações estruturais, crie migrations SQL incrementais e aplique-as em transação; faça backup antes de atualizar uma instalação com dados.

## Regras de negócio implementadas

- Registro de abastecimento e baixa de estoque ocorrem na mesma transação SQLite. Estoque insuficiente, saldo inicial ausente e leituras inválidas bloqueiam a operação.
- Entrada/ajuste não pode exceder 5.000 L ou deixar saldo negativo. Cada movimentação identifica o funcionário responsável e o usuário autenticado.
- Na tela **Nível do tanque**, o botão **Histórico de Lançamentos**, ao lado de **Editar estoque**, abre uma tela com o saldo inicial, as entradas e os ajustes registrados, incluindo data, volume, saldos anterior e posterior e justificativa.
- Reinicialização da bomba requer perfil administrador, leitura final menor que a inicial, volume manual e justificativa registrados.
- KM final menor que KM inicial é bloqueado. KM inicial abaixo do último abastecimento gera aviso e fica sinalizado no registro.
- Abastecimentos não são apagados. Cancelamento autorizado exige justificativa e responsável e cria uma movimentação compensatória rastreável.
- A média km/l aparece somente em intervalos entre dois abastecimentos marcados como tanque cheio; os litros das medições intermediárias são somados.
- A exportação do histórico oferece planilha compatível com Excel (`.xls`) e formato Flat OpenDocument (`.fods`), que pode ser aberto no LibreOffice Calc; ambos incluem a quilometragem informada no abastecimento. A impressão usa a visualização de impressão do navegador.
- A aba **Configuração** reúne as opções de aparência claro/escuro e, para administradores, o reset geral na seção recolhida **Zona de perigo**. O reset exige confirmação, remove também usuários e auditoria, reinicia o tanque e retorna à criação do primeiro administrador; não pode ser desfeito.

## Preparação para produção

Esta aplicação foi criada sem um sistema legado ou serviço de nuvem disponível para integração. O SQLite persistente é apropriado para implantação controlada em uma única instância; não configure múltiplos servidores web independentes apontando para o mesmo arquivo de banco. Para uso simultâneo distribuído, alta disponibilidade ou operação multiunidade, migre para PostgreSQL e adapte transações/migrations.

Antes de disponibilizar fora da rede local: publique atrás de HTTPS, defina `NODE_ENV=production` e um `JWT_SECRET` forte, restrinja acesso à máquina e à pasta `data`, defina rotina monitorada de backups/restauração, revise políticas de senha e sessão com a equipe de TI e valide os dados reais de frota/funcionários. A aplicação não integra com SSO, Supabase, cadastro legado, bomba eletrônica ou emissão fiscal.
