# Suporte Técnico — Coletor de Informações (`Suporte-v3.vbs`)

Script em **VBScript (WSH/WMI)** desenvolvido para agilizar atendimentos de suporte técnico e *help desk* no Windows. Com apenas um duplo clique, ele coleta dados essenciais do computador, usuário, rede (identificando se o IP é **Fixo** ou **Dinâmico/DHCP**), hardware e sistema, exibindo tudo em uma janela visual limpa com o **IP principal destacado em fonte grande** e botões de cópia rápida.

Esta versão foi **endurecida (hardened)** para ambientes corporativos, incluindo proteção contra sequestro de binários, isolamento de arquivos temporários, validação contra *reparse points* e *fallback* automático para `MsgBox` caso o `mshta.exe` seja bloqueado por políticas de segurança ou EDR.

---

## 📋 Informações Coletadas

### 1. Identificação e Sistema
* **Nome do Computador** (`Hostname`)
* **Domínio ou Grupo de Trabalho** (detectado automaticamente via WMI)
* **Usuário conectado** (obtido via API `WScript.Network`, sem confiar em `%USERNAME%`)
* **Sistema Operacional** (edição, arquitetura 32/64 bits e número de *Build*)
* **Memória RAM** (total em MB/GB e memória física livre)
* **Último Logon** (com 3 níveis de fallback via WMI para funcionar em domínio Active Directory, sessões locais ou RDP)

### 2. Configurações de Rede
* **Endereço IP Principal em destaque** (cartão escuro no topo com fonte `28px` em negrito)
* **Tipo de IP:** identifica automaticamente se é **Fixo (Estático)** ou **Dinâmico (DHCP)** com selo visual colorido
* **Servidor DHCP** (quando aplicável)
* **IPv4 e IPv6** listados separadamente por adaptador ativo (sem duplicações)
* **Máscara de Rede**
* **Gateway Padrão** (identificando a placa de rede principal)
* **Servidores DNS**
* **Endereço MAC**

### 3. Hardware e Diagnóstico
* **Fabricante e Modelo** do equipamento (evitando repetição do nome da marca)
* **Número de Série / Service Tag** (via BIOS)
* **Processador (CPU)**
* **Espaço em Disco** de todas as unidades locais fixas (espaço livre, total e percentual)
* **Última Inicialização (Boot)** e **Tempo de Atividade (*Uptime*)**
* **Data e Hora da Coleta**

---

## ✨ Recursos e Diferenciais

* **Janela Visual Nativa (HTA):** utiliza o `mshta.exe` nativo do Windows para exibir uma interface organizada em cartões, sem limite de caracteres e com o **IP principal em fonte `28px`** (e `19px` por adaptador).
* **Botões de Cópia Rápida:**
  * **Copiar IP:** copia apenas o endereço IP principal para a área de transferência.
  * **Copiar Relatório:** copia o diagnóstico completo em texto formatado, pronto para colar (`Ctrl+V`) em chamados ou chats.
* **Fallback Automático para `MsgBox`:** se o `mshta.exe` estiver desabilitado ou bloqueado por EDR/Defender ASR, o script exibe automaticamente uma janela `MsgBox` compacta (respeitando o limite de caracteres do Windows) com opção de copiar o relatório completo.
* **Compatível com Terminal (`cscript`):** ao ser executado via linha de comando, imprime o relatório diretamente no console sem abrir janelas pop-up.
* **Acentuação Blindada:** escrito em **ASCII puro** utilizando `ChrW()` para caracteres acentuados, evitando erros de exibição (`Ã©`, `Ã§`, etc.) independentemente de o arquivo ser salvo em **UTF-8** ou **ANSI** no Bloco de Notas.

---

## 🔒 Controles de Segurança Aplicados

A versão endurecida do `Suporte-v2.vbs` implementa boas práticas defensivas para reduzir a superfície de ataque local:

* **Caminhos absolutos via API Win32:** resolve `mshta.exe`, `cmd.exe` e `clip.exe` diretamente via `GetSpecialFolder(1)` (`System32`), evitando sequestro de executável (*Binary Planting* / *CWD Hijacking*) e manipulação de `PATH` ou `%SystemRoot%`.
* **Pasta temporária exclusiva e sem sobrescrita:** cria uma subpasta aleatória em `%TEMP%` por execução, grava com `Overwrite = False`, verifica se não há *reparse points* (symlinks/junctions) e remove a pasta inteira ao encerrar.
* **Proteção contra TOCTOU em contas privilegiadas:** desativa automaticamente a interface HTA (caindo para `MsgBox`) caso o script seja executado sob conta `SYSTEM`/serviço ou apontando para `\Windows\Temp`.
* **Escapamento HTML e JavaScript estático:** todos os dados coletados do WMI passam por `HtmlEncode()` e nenhum valor dinâmico é interpolado dentro de `<script>` ou `onclick`.
* **Fallback de cópia endurecido:** no modo `MsgBox`, utiliza `cmd.exe /d /c` (desativando chaves `AutoRun`), valida ausência de metacaracteres de shell e invoca `clip.exe` pelo caminho absoluto.
* **Operação 100% somente leitura:** realiza apenas consultas `Select` no WMI, sem alterar registro, serviços ou configurações de rede.

---

## 🚀 Como Usar

### Modo Visual (Recomendado para usuários finais)
1. Dê um **duplo clique** no arquivo `Suporte-v2.vbs`.
2. Aguarde alguns segundos enquanto o script consulta o WMI.
3. Visualize o IP em destaque no topo ou clique em **Copiar IP** / **Copiar Relatório** para enviar ao suporte.

### Modo Console (Para técnicos e automação)
Abra o Prompt de Comando (`cmd`) e execute:

```cmd
cscript //nologo Suporte-v2.vbs
```

Para salvar o resultado diretamente em um arquivo de texto:

```cmd
cscript //nologo Suporte-v2.vbs > diagnostico.txt
```

---

## ⚙️ Requisitos e Configuração

* **Sistema Operacional:** Windows 7, 8, 10 ou 11 (ou Windows Server).
* **Permissões:** funciona com conta de usuário padrão (não exige elevação de administrador).
* **Dependências:** nenhuma externa (usa apenas recursos nativos do Windows: WSH, WMI e MSHTA).

### Personalização rápida (no início do `Suporte-v2.vbs`)
* **Desativar HTA (usar somente `MsgBox`):** altere `Const ALLOW_HTA_UI = True` para `False` caso o EDR/antivírus corporativo gere alertas ao tentar invocar o `mshta.exe`.
* **Tamanho da fonte do IP:** ajuste `font-size: 28px;` na classe `.ip-hero-value` (IP principal no topo) ou `font-size: 19px;` na classe `.ip-big` (IPv4 por adaptador).

---

## 🔄 Evolução do Projeto (`v1` vs `v2 Endurecida`)

| Aspecto | v1 (`Suporte.vbs`) | v2 Endurecida (`Suporte-v2.vbs`) |
| :--- | :--- | :--- |
| **Exibição de IP** | Repetia `IPAddress(0)` em vários pop-ups | Exibe IPv4 e IPv6 sem duplicação em janela única |
| **Tipo de IP** | Não informava | Identifica **Fixo (Estático)** ou **Dinâmico (DHCP)** |
| **Dados do Sistema** | Apenas usuário, hostname e IP | SO, RAM, Domínio, Último Logon, CPU, Disco, Tag e Uptime |
| **Interface** | Múltiplos `WScript.Echo` | Janela HTA com IP em `28px`, botões de cópia e fallback `MsgBox` |
| **Acentuação** | Sem tratamento | 100% ASCII puro com `ChrW()` (imune a erro de UTF-8/ANSI) |
| **Segurança** | Sem validação de variáveis/erros | Caminhos absolutos em `System32`, temp exclusivo, JS estático e API `WScript.Network` |
