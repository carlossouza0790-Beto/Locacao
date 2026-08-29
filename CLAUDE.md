# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Overview

**HBS Loc** ("HBSLoc" / "HBS Locação") is a Visual Basic 6.0 desktop MDI application for
equipment-rental management (locação), by Hibridus Tecnologia. Code, identifiers and UI are in
Brazilian Portuguese. This folder (`C:\VB6\Fontes\Locacao\LocaçãoNewHomologacao`) is the complete
project source, used for homologation (staging). Absolute paths like `C:\VB6\Fontes\Locacao\...` are hardcoded throughout the source
and the `.ini` files.

There is no test suite, no CI, and no package manager. The build is the VB6 IDE.

## Build / run / deploy

- **Open project:** `HBSLoc.vbp` in the VB6 IDE (`C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE`).
- **Compile from CLI:**
  ```
  "C:\Program Files (x86)\Microsoft Visual Studio\VB98\VB6.EXE" /make HBSLoc.vbp
  ```
  Produces `HBS Loc.exe`. `MajorVer.MinorVer.RevisionVer` in `HBSLoc.vbp` auto-increments on each make
  (`AutoIncrementVer=1`).
- **Run:** `"HBS Loc.exe"` (needs `Inicializador.ini` beside it, plus all COM deps registered).
- **Deploy:** the `.bat` files copy `HBSLOC.EXE` to a shared folder (`\\servidor\Users\Public\HBSLoc\`
  or `C:\Users\Public\HBSLoc\`). `HBSLoc.bat` pulls the latest exe from the public share and launches it.
- **COM registration:** `registraBoletoDLL.bat` / `desregistraBoletoDLL.bat` register `BoletoDLL.dll`
  (a .NET assembly exposed via `regasm` + `BoletoDLL.tlb`). Other OCX/DLL dependencies (see the
  "Missing Dependency" list in `HBSLoc.PDM`) must be registered on the machine: `MSCOMCTL.OCX`,
  `mcpbarv2/mcbuttonsv102/mctopbanner.ocx`, `ActiveDate.ocx`, `SimpleCombo.ocx`, `mciconmenu.ocx`,
  `Zuardina.dll`, `actskin4.ocx`, `FM20.DLL`, `MSWINSCK.OCX`, `MSHFLXGD.OCX`, `craxdrt9.dll`, etc.

## What is actually part of the app

**Only files listed in `HBSLoc.vbp` are compiled** (74 forms, 12 standard modules, 1 class
`JSONBAG.CLS`, 1 UserControl `LynxGrid.ctl`; startup object is the MDI form `HBSLoc` in
`MDI_HBSLoc.frm`). All of those files are present in this folder.

The directory also holds **many `.frm` / `.bas` files that are NOT in the project** — old generations
and manual backups. Do not treat them as live code. Examples: `Empresas.frm`,
`MDI_GestaoEmpresarial.frm`, `MDI_GestaoLocadora.frm`, `Cadastro_Agencias.frm`, the `Estoque_*.frm`
and many `Tabela_*.frm`, anything with ` - Copia`, `(1)`, or a date suffix
(`Faturamento_Faturar - Copia.frm`, `Faturamento_Faturar05062026.frm`), and `.bas` such as
`Bas_ControleAcessos.bas`, `Bas_Boleto.bas`, `Bas_Imagens.bas`. **Always check `HBSLoc.vbp` before
editing a module or form.**

Paired files: every `.frm` has a binary `.frx` (form resources) — never hand-edit `.frx`; edit the
`.frm` through the VB6 IDE. Per-form `.log` files are VB6 control-load error logs.

Source files are Windows-1252 encoded; accented characters show as mojibake in UTF-8 tooling —
preserve the existing byte encoding when editing.

## Architecture

### Standard modules (shared state + logic)
`Bas_Function.bas` (~200 KB — the bulk of business logic and helpers), `Bas_Subs.bas`,
`Bas_Validations.bas`, `Bas_Connection.bas` (ADO connection globals), `Bas_Definitions.bas`
(global constants + app-wide state), `Bas_INI.bas` (typed globals mirroring the INI),
`Bas_Impressao.bas` (Crystal Reports printing), `BasBoletos.bas`, `NFeAPI.bas`, `Bas_APIs.bas`,
`base64Convert.bas`, `Bas_SSTabColor.bas`.

There are no domain classes — global state lives in module-level `Public` variables. Key ones:
`CnnConexao` / `CnnConexaoImagem` (ADO connections), `EmpresaID` / `Empresa*` (current company),
`idUsuario` / `NomeUsuario` (logged-in user), `Ini*` (all config), `Flag*` (feature toggles).

### Data access
- **Microsoft Access `.mdb`** via ADO + `Microsoft.Jet.OLEDB.4.0`, client-side cursors
  (`adUseClient`). No ORM — inline SQL strings with ADO `Recordset` / `Command` throughout.
- Two databases: main (`IniPathDataBase`) and an images DB (`IniPathDataBaseImagem`), both located
  from `Inicializador.ini` `[Path]`. On startup the app prompts to relocate the `.mdb` if the
  configured path is missing (`F_...` code in `Bas_Function.bas`).
- Named Access queries prefixed `SP_Return...` / `SPInsert_...` are used like stored procedures and
  take `PARAMETERS`. Their definitions are catalogued in `Atualizacoes Locacao.txt` and the many
  `SP_*.txt` / `*.txt` snippet files (reference only — not loaded at runtime).

### Configuration
`Inicializador.ini` (INI beside the exe), read via `GetPrivateProfileString` (`F_ReadINI`) into the
typed `Ini*` globals in `Bas_INI.bas`. Sections include `[Path]`, `[Register]`, `[Report*]`,
`[Email]`, `[NF]`, `[BOLETOS]`, `[Color]`. Alternate copies exist per customer
(`Inicializador - Cliente.ini`, `Inicializadorpesaranovosclient.ini`).

### External integrations
- **Reports:** Crystal Reports 9 (`CRAXDRT`, `crviewer9.dll`); `.rpt` templates live in the external
  `StructureReport` path.
- **Boletos (bank slips):** Tecnospeed `BoletoX.ocx` + `cobrancabancaria.tecnospeed.com.br`, plus the
  local `BoletoDLL` COM component.
- **NF-e / NFS-e:** REST API `nfe.ns.eti.br` via `MSXML2.ServerXMLHTTP` (`NFeAPI.bas`).
- **ZapSign (contract e-signature):** writes a `Token:...;Contrato:...` instruction `.txt` into the
  ZapSign path, then `Shell()`s the bundled **`LocacaoApi.exe`** — a .NET 8 console app; only its
  binaries (`LocacaoApi.*`) ship in this folder, the source is not in this repo.
- **WhatsApp:** Z-API (`api.z-api.io`) send-text / send-document.
- **Lookups:** CEP via `viacep.com.br` / `opencep.com`; CNPJ via `receitaws.com.br`.
- **Mobile module:** exports `*Mobile.txt` dumps (`ClientesMobile.txt`, `EquipamentosMobile.txt`, …)
  to a webservice URL when `FlagModuloMObile` is set.

### Custom UserControl
`LynxGrid.ctl` is a project-local grid control used across forms. `ucCards.ctl` / `UcCalendar.ctl`
are dashboard widgets (`ucCards` is in the vbp).

## Conventions

- `Option Explicit` in every module.
- Naming: public functions `F_Name`, public subs `S_Name`, INI-backed globals `IniName`, module
  state `pName`, ADO objects `Cnn*` / `rst*` / `cmd*`, feature toggles `Flag*` / `IniFlag*`.
- Section banners written as `Rem *** TITLE ***`.
- Error handling: `On Error GoTo err<Name>` with a label near the end of the routine; some paths use
  the `cErrResume*` constants from `Bas_Definitions.bas`.
- Portuguese for identifiers, messages, comments, and table/column names.
