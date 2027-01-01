# Checklist de Validação Final no Windows — Clinic Tools (Shared Workflow — Etapas 1, 2 e 3)

Este guia reúne os comandos e verificações necessários para validar no **Windows com Microsoft Excel desktop** todas as alterações da branch `feature/clinic-tools-shared-workflow` (Etapas 1, 2 e 3 integradas), **sem acessar ou modificar a pasta `data` real da clínica**.

> **Regra obrigatória de proteção dos dados:**
> - Utilize **exclusivamente** uma pasta temporária isolada (ex.: `C:\Temp\clinic_tools_validation`), perfil Electron separado (`--user-data-dir`) e dados **100% fictícios**.
> - **Nunca** aponte o executável de teste para a pasta `data` de produção nem para planilhas reais de pacientes.
> - **Não** faça merge na `main` nem substitua o executável do computador da clínica antes de concluir todo este checklist.

---

## 1. Pré-requisitos no Windows

- **Node.js**: versão `^22.22.2`, `^24.15.0` ou `>=26.0.0` (compatível com `package-lock.json` e `node-gyp@13.2.0`).
- **Git** instalado e autenticado para acessar `Juliacsou/clinic_tools`.
- **Microsoft Excel desktop** instalado (necessário para validar arquivos `.xlsx` abertos no Excel e o fluxo `.xls` via COM dos relatórios Weekly/Monthly).

Confira a versão do Node e atualize a branch de revisão (sem alterar `main`):

```powershell
node -v
git fetch origin
git checkout feature/clinic-tools-shared-workflow
git pull --ff-only origin feature/clinic-tools-shared-workflow
git rev-parse --short HEAD
```

---

## 2. Validação automatizada e build portátil no Windows

### 2.1 Rodar preflight, auditoria e suíte completa (incluindo teste COM do Excel)

Você pode executar o script `VALIDAR_SEM_BUILD.bat` ou rodar manualmente no PowerShell:

```powershell
node scripts\preflight.js
npm ci --no-fund
node scripts\audit-gate.js
npm run test:all
```

Confirme especificamente:
- [ ] `Preflight: PASS`
- [ ] `Politica de auditoria: PASS` (`0` alertas em dependências de produção; alertas `moderate` apenas em ferramentas de build).
- [ ] Todas as **18 suítes** do `npm run test:all` aprovadas, incluindo `test:shared-workflow` (integração Etapas 1+2+3).
- [ ] Em `tests\monthly-physical-excel.test.js`, o teste **`Monthly physical .xls COM`** executou com Microsoft Excel real e passou (não ficou em `SKIP`).

### 2.2 Gerar o executável portátil de teste

Execute `BUILD_WINDOWS.bat` ou:

```powershell
npm run build:portable
```

Confirme:
- [ ] Arquivo gerado em `dist\VHLC Clinic Tools.exe`.

---

## 3. Preparação do ambiente 100% isolado para testar o EXE

No PowerShell, crie diretórios temporários separados para o executável, o perfil Electron (`userData`) e planilhas externas fictícias:

```powershell
$root = "C:\Temp\clinic_tools_validation"
New-Item -ItemType Directory -Force "$root\app", "$root\userData", "$root\external", "$root\pdfs", "$root\other_data" | Out-Null
Copy-Item "dist\VHLC Clinic Tools.exe" "$root\app\VHLC Clinic Tools.exe" -Force
```

Inicie o executável portátil **sempre** com `--user-data-dir` apontando para o perfil isolado:

```powershell
& "$root\app\VHLC Clinic Tools.exe" --user-data-dir="$root\userData"
```

Antes de gravar qualquer dado, verifique no aplicativo:
- [ ] Em **Settings**, o `Data Folder` exibido está dentro de `C:\Temp\clinic_tools_validation\...` (NUNCA a pasta real da clínica).
- [ ] Nenhuma planilha externa de produção está conectada em Settings.

---

## 4. Checklist funcional integrado (dados fictícios)

### 4.1 Identificação de usuário (Etapa 3)
- [ ] Ao abrir o EXE, aparece a tela inicial com apenas dois botões: **Julia** e **Jessica**.
- [ ] `Julia` **não** é selecionada automaticamente.
- [ ] Após selecionar **Jessica**, o nome aparece discretamente no topo da interface com botão para trocar de usuário.
- [ ] Ao fechar e abrir novamente o EXE (com o mesmo `--user-data-dir`), a tela de seleção de usuário volta a ser exibida.

### 4.2 Initial Contact — Campos Administrativos (Etapa 1) e Família Independente (Etapa 2)
- [ ] Seção separada **Administrative Information** exibe `First Name`, `Last Name`, `Birth Sex`, `Exam Doctor`, `Vision Therapist`, `PC Type / Request` e `Scheduling Notes`.
- [ ] Campos de exame e PC aparecem apenas quando pertinentes ao tipo de consulta selecionado (ex.: Young Child sem PC não exibe campos de PC).
- [ ] Os 6 campos de cartão de crédito continuam ausentes da interface; fluxo de depósito via Weave permanece intacto.
- [ ] Script oficial (variantes **Standard**, **Concussion** e **Amblyopia**) está com texto, títulos e ordem exatamente preservados.
- [ ] **Cadastro familiar (3 membros fictícios)**:
  - [ ] Membro 1 (VDE com `PC Type / Request = Virtual Requested` e `Scheduling Notes` preenchido).
  - [ ] Adicionar Membro 2 (Young Child sem PC): confirmar cópia inicial de `Parent Name`, `Phone` e `Email` do Membro 1; editar `Parent Name`/`Phone` e apagar `Email` intencionalmente; confirmar que o Membro 1 permanece intacto.
  - [ ] Com Membro 2 ativo, adicionar Membro 3 (VIP com `PC Type / Request = In-Person`): confirmar que `Parent Name`, `Phone` e `Email` vêm do **Membro 1** e `scriptVariant` é herdado do paciente ativo (**Membro 2**).
  - [ ] Alterar `Phone` do Membro 1 após criar os demais: Membro 2 e Membro 3 preservam seus contatos próprios; `Date` e `Referral Source` continuam sincronizados entre os 3 membros.
- [ ] **Geração de PDFs oficiais** em `C:\Temp\clinic_tools_validation\pdfs`:
  - [ ] Abrir os 3 PDFs gerados: layout oficial de 3 páginas preservado; cada PDF traz os dados do respectivo paciente; **nenhum campo administrativo** (`Vision Therapist`, `PC Type / Request`, `Scheduling Notes`, `Birth Sex`) nem campos de cartão aparecem preenchidos no PDF.

### 4.3 New Patient Setup — Handoff Jessica -> Julia (Etapas 1, 2 e 3)
- [ ] Como **Jessica**, enviar Membro 1 e Membro 2 para **New Patient Setup** e Membro 3 para **Schedule Incomplete**.
- [ ] Trocar para **Julia**: abrir Membro 1 em **New Patient Setup**.
  - [ ] Conferir todos os 7 campos administrativos exibidos, destaque visual de `Scheduling Notes` e funcionamento dos botões individuais de copiar para o Crystal.
  - [ ] Marcar `Add Patient to Crystal`, `Schedule Patient on Crystal` e `Send Initial Email` e salvar: confirmar preservação dos campos administrativos e registro de `Created By = Jessica` + passos do checklist = `Julia`.
  - [ ] Desmarcar `Send Initial Email`, salvar e remarcar como **Jessica**: confirmar limpeza apenas desse passo ao desmarcar e novo registro como `Jessica` ao remarcar.
  - [ ] Em Membro 2, limpar intencionalmente `Birth Sex` e `Scheduling Notes`, salvar e reabrir: confirmar que permanecem vazios (sem ressurreição do sidecar).

### 4.4 Schedule Incomplete, Referrals, Waitlist e Exam Cancellations (Etapa 3)
- [ ] **Schedule Incomplete**: como `Julia`, marcar Membro 3 como `No Answer`; trocar para `Jessica`, marcar como `Scheduled` e concluir o envio para **New Patient Setup** (confirmar preservação dos campos administrativos, contatos independentes e autoria de cada status).
- [ ] **Referrals**: como `Jessica`, cadastrar referral fictício; como `Julia`, registrar 1º contato; como `Jessica`, editar apenas o comentário do 1º contato e confirmar na planilha que `1st Contact By` continua `Julia`. Testar `Call Referring Dr.`, `Thank You Letter`, `Reason for Not Booking`, remoção deliberada + novo registro.
- [ ] **Waitlist**: conectar uma cópia fictícia da planilha de Waitlist em `C:\Temp\clinic_tools_validation\external`; adicionar paciente em `Testings` como `Jessica` e em `PC's` como `Julia`; editar linha de `Jessica` como `Julia` e confirmar que `Added By` permanece `Jessica`.
- [ ] **Exam Cancellations**: criar cancelamento como `Jessica`, registrar 1º contato como `Julia`, editar comentário como `Jessica` (preservando `1st Contact By = Julia`) e marcar `Will Not Reschedule` como `Julia`.

### 4.5 Migração de pasta legada fictícia, Microsoft Excel desktop e bloqueio de arquivo
- [ ] Preparar uma pasta fictícia (`C:\Temp\clinic_tools_validation\legacy_data`) com planilhas no formato anterior (sem colunas da Etapa 1/3, contendo fórmulas e uma coluna extra ou sem título à direita) e selecioná-la em **Settings**.
- [ ] Confirmar leitura de todas as telas **antes** da primeira gravação sem alterar os arquivos no disco.
- [ ] Realizar gravações em cada módulo (e repetir pelo menos uma segunda gravação por módulo) e abrir os `.xlsx` no **Microsoft Excel desktop**:
  - [ ] O Excel abre todos os arquivos normalmente, sem mensagens de corrupção ou reparo.
  - [ ] Dados antigos, fórmulas, estilos, cabeçalhos antigos e colunas sem título/extras estão 100% preservados em suas posições originais.
  - [ ] Novas colunas foram acrescentadas somente à direita, sem duplicação após múltiplas gravações.
  - [ ] Registros históricos ficaram com colunas de autoria vazias (sem atribuição retroativa).
  - [ ] Backups foram criados nas pastas de backup correspondentes.
- [ ] **Teste de arquivo bloqueado**: manter uma planilha aberta no Microsoft Excel desktop e tentar salvar no aplicativo -> confirmar mensagem de erro clara, sem sobrescrita silenciosa e sem corromper o arquivo.

### 4.6 Não-regressão: Reports, Payment Tracking e Settings de pasta
- [ ] **Payment Tracking**: confirmar que os registros fictícios do Initial Contact foram salvos normalmente e sem adição de colunas de auditoria.
- [ ] **Weekly Reports e Monthly Reports**: importar CSVs fictícios e testar preview/exportação para planilha fictícia (incluindo `.xls` via COM no Windows).
- [ ] **Settings — Pasta de dados**:
  - [ ] Testar seleção/cópia para `C:\Temp\clinic_tools_validation\other_data`.
  - [ ] Fechar o app, renomear temporariamente a pasta selecionada e reabrir o app: confirmar que o aplicativo informa que a pasta está indisponível e **não** cria silenciosamente uma nova pasta nem sobrescreve a configuração. Restaurar o nome da pasta e reabrir normalmente.

---

## 5. Limpeza após a validação

Encerre o aplicativo de teste e o Excel, e remova a pasta temporária:

```powershell
Remove-Item -Recurse -Force "C:\Temp\clinic_tools_validation"
```

Somente após todos os itens acima passarem no Windows e receberem aprovação final é que deve ser feito o merge para `main` e a atualização no computador da clínica.
