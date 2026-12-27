Option Explicit

'==============================================================================
' Script: Suporte-v3.vbs (Versao Endurecida / Hardened)
' Descricao: Coleta informacoes completas do computador, usuario, rede (com
'            identificacao de IP Fixo ou Dinamico/DHCP), hardware e sistema.
'            Mantem a janela visual com o IP em destaque (via HTA) aplicando
'            controles de seguranca defensiva e fallback automatico para MsgBox.
'
' Controles de seguranca aplicados:
'   - Caminhos absolutos via API do Windows (GetSpecialFolder(1) = System32),
'     imunes a manipulacao de PATH ou %SystemRoot%.
'   - Subpasta temporaria exclusiva com nome aleatorio (sem sobrescrita /
'     Overwrite=False) e validacao contra reparse points / links simbolicos.
'   - Bloqueio automatico de HTA em pastas temporarias compartilhadas ou
'     execucao como conta SYSTEM (mitigacao de TOCTOU / escalada de privilegio).
'   - Identidade do usuario/computador via WScript.Network (Win32 API) em vez
'     de confiar em variaveis de ambiente (%USERNAME%).
'   - cmd.exe /d /c com caminho absoluto para clip.exe e validacao estrita
'     contra metacaracteres de shell (apenas no fallback de MsgBox).
'   - Escapamento HTML completo e ausencia de dados dinamicos dentro de <script>.
'   - Codigo 100% ASCII puro com acentuacao via ChrW() (funciona em UTF-8/ANSI).
'==============================================================================

' Altere para False caso o EDR/Defender ASR do ambiente bloqueie mshta.exe
' e voce prefira abrir diretamente o MsgBox sem tentar a janela visual.
Const ALLOW_HTA_UI = True

Dim objShell, objWMIService, objFSO, objNetwork
Dim strComputer, strCompName, strUserName, strUserDomain
Dim strDomain, strDomainLabel, strOSName, strOSArch, strOSBuild
Dim strRAMInfo, strLastLogon, strManufacturer, strModel, strModelDisplay
Dim strSerialNumber, strCPU, strDiskFull, strDiskCompact, strDiskHTML
Dim strUptime, strLastBoot, strNetFull, strNetCompact, strNetHTML
Dim strMainIP, strMainIPType, strMainAdapter, blnMainIsFixed
Dim strFullReport, strMsgReport, strPromptQuestion, strNowBR
Dim dtBoot, dtLastLogon

strComputer = "."
Set objShell   = CreateObject("WScript.Shell")
Set objFSO     = CreateObject("Scripting.FileSystemObject")
Set objNetwork = CreateObject("WScript.Network")

' Identidade via Win32 API (nao confia em %USERNAME% / %COMPUTERNAME%)
strCompName   = Trim(objNetwork.ComputerName)
strUserName   = Trim(objNetwork.UserName)
strUserDomain = Trim(objNetwork.UserDomain)

On Error Resume Next
Set objWMIService = GetObject("winmgmts:{impersonationLevel=impersonate}!\\" & strComputer & "\root\cimv2")
If Err.Number <> 0 Then
    MsgBox FmtPT("N{a~}o foi poss{i'}vel conectar ao servi{c,}o WMI local.") & vbCrLf & "Erro: " & Err.Description, _
           vbCritical, _
           FmtPT("Erro - Suporte T{e'}cnico")
    WScript.Quit 1
End If
On Error GoTo 0

'------------------------------------------------------------------------------
' 1. Informacoes do Computador, Dominio, Fabricante e Modelo
'------------------------------------------------------------------------------
strDomain       = strUserDomain
strDomainLabel  = FmtPT("Dom{i'}nio")
strManufacturer = FmtPT("N{a~}o identificado")
strModel        = FmtPT("N{a~}o identificado")

Dim colCS, objCS, dblTotalPhysBytes
dblTotalPhysBytes = 0

On Error Resume Next
Set colCS = objWMIService.ExecQuery("Select Name, Domain, PartOfDomain, Manufacturer, Model, TotalPhysicalMemory From Win32_ComputerSystem")
For Each objCS In colCS
    If Not IsNull(objCS.Name) And Trim(objCS.Name) <> "" Then strCompName = Trim(objCS.Name)
    If Not IsNull(objCS.Domain) And Trim(objCS.Domain) <> "" Then strDomain = Trim(objCS.Domain)
    If Not IsNull(objCS.PartOfDomain) Then
        If objCS.PartOfDomain Then
            strDomainLabel = FmtPT("Dom{i'}nio")
        Else
            strDomainLabel = "Grupo de Trabalho"
        End If
    End If
    If Not IsNull(objCS.Manufacturer) And Trim(objCS.Manufacturer) <> "" Then strManufacturer = Trim(objCS.Manufacturer)
    If Not IsNull(objCS.Model) And Trim(objCS.Model) <> "" Then strModel = Trim(objCS.Model)
    If Not IsNull(objCS.TotalPhysicalMemory) Then dblTotalPhysBytes = CDbl(objCS.TotalPhysicalMemory)
Next
On Error GoTo 0

strModelDisplay = FormatModelName(strManufacturer, strModel)

'------------------------------------------------------------------------------
' 2. Sistema Operacional, Memoria RAM, Ultimo Boot e Uptime
'------------------------------------------------------------------------------
strOSName   = FmtPT("N{a~}o identificado")
strOSArch   = ""
strOSBuild  = ""
strRAMInfo  = FmtPT("N{a~}o identificada")
strLastBoot = FmtPT("N{a~}o dispon{i'}vel")
strUptime   = FmtPT("N{a~}o dispon{i'}vel")
dtBoot      = Null

Dim colOS, objOS, dblVisKB, dblFreeKB, dblTotalMB, dblTotalGB, dblFreeGB
On Error Resume Next
Set colOS = objWMIService.ExecQuery("Select Caption, OSArchitecture, BuildNumber, TotalVisibleMemorySize, FreePhysicalMemory, LastBootUpTime From Win32_OperatingSystem")
For Each objOS In colOS
    If Not IsNull(objOS.Caption) Then strOSName = Trim(objOS.Caption)
    If Not IsNull(objOS.OSArchitecture) Then strOSArch = Trim(objOS.OSArchitecture)
    If Not IsNull(objOS.BuildNumber) Then strOSBuild = Trim(objOS.BuildNumber)

    If Not IsNull(objOS.TotalVisibleMemorySize) Then
        dblVisKB   = CDbl(objOS.TotalVisibleMemorySize)
        dblTotalMB = Round(dblVisKB / 1024, 0)
        dblTotalGB = dblVisKB / 1048576
        If Not IsNull(objOS.FreePhysicalMemory) Then
            dblFreeKB = CDbl(objOS.FreePhysicalMemory)
            dblFreeGB = dblFreeKB / 1048576
            strRAMInfo = CLng(dblTotalMB) & " MB (" & FormatNumber(dblTotalGB, 2) & " GB | Livre: " & FormatNumber(dblFreeGB, 2) & " GB)"
        Else
            strRAMInfo = CLng(dblTotalMB) & " MB (" & FormatNumber(dblTotalGB, 2) & " GB)"
        End If
    ElseIf dblTotalPhysBytes > 0 Then
        dblTotalMB = Round(dblTotalPhysBytes / 1048576, 0)
        dblTotalGB = dblTotalPhysBytes / 1073741824
        strRAMInfo = CLng(dblTotalMB) & " MB (" & FormatNumber(dblTotalGB, 2) & " GB)"
    End If

    dtBoot = WmiDateToLocalDate(objOS.LastBootUpTime)
    If Not IsNull(dtBoot) Then
        strLastBoot = FormatDateTimeBR(dtBoot)
        strUptime   = FormatUptime(dtBoot, Now)
    End If
Next
On Error GoTo 0

If strOSArch <> "" Then strOSName = strOSName & " (" & strOSArch & ")"
If strOSBuild <> "" Then strOSName = strOSName & " - Build " & strOSBuild

'------------------------------------------------------------------------------
' 3. Ultimo Logon do Usuario
'------------------------------------------------------------------------------
dtLastLogon = GetLastLogonDate(objWMIService, strUserName)
If Not IsNull(dtLastLogon) Then
    strLastLogon = FormatDateTimeBR(dtLastLogon)
Else
    strLastLogon = FmtPT("N{a~}o dispon{i'}vel")
End If

'------------------------------------------------------------------------------
' 4. Numero de Serie (Service Tag / BIOS) e Processador (CPU)
'------------------------------------------------------------------------------
strSerialNumber = FmtPT("N{a~}o identificado")
strCPU          = FmtPT("N{a~}o identificado")

Dim colBIOS, objBIOS, colCPU, objCPU
On Error Resume Next
Set colBIOS = objWMIService.ExecQuery("Select SerialNumber From Win32_BIOS")
For Each objBIOS In colBIOS
    If Not IsNull(objBIOS.SerialNumber) And Trim(objBIOS.SerialNumber) <> "" Then
        strSerialNumber = Trim(objBIOS.SerialNumber)
    End If
Next

Set colCPU = objWMIService.ExecQuery("Select Name From Win32_Processor")
For Each objCPU In colCPU
    If Not IsNull(objCPU.Name) And Trim(objCPU.Name) <> "" Then
        strCPU = CollapseSpaces(Trim(objCPU.Name))
        Exit For
    End If
Next
On Error GoTo 0

'------------------------------------------------------------------------------
' 5. Espaco em Disco (Unidades Locais Fixas)
'------------------------------------------------------------------------------
Call CollectDiskInfo(objWMIService, strDiskFull, strDiskCompact, strDiskHTML)

'------------------------------------------------------------------------------
' 6. Configuracoes de Rede (Texto Completo, Compacto e HTML com IP em destaque)
'------------------------------------------------------------------------------
strMainIP      = FmtPT("Sem IP ativo")
strMainIPType  = FmtPT("N{a~}o identificado")
strMainAdapter = FmtPT("Nenhum adaptador ativo")
blnMainIsFixed = False

Call CollectNetworkInfo(objWMIService, strNetFull, strNetCompact, strNetHTML, _
                        strMainIP, strMainIPType, strMainAdapter, blnMainIsFixed)

strNowBR = FormatDateTimeBR(Now)

'------------------------------------------------------------------------------
' 7. Montagem do Relatorio Completo (Console e Area de Transferencia)
'------------------------------------------------------------------------------
strFullReport = ""
strFullReport = strFullReport & "========================================================" & vbCrLf
strFullReport = strFullReport & FmtPT("            INFORMA{C,}{O~}ES PARA SUPORTE T{E'}CNICO") & vbCrLf
strFullReport = strFullReport & "========================================================" & vbCrLf
strFullReport = strFullReport & "Nome do Computador: " & strCompName & vbCrLf
strFullReport = strFullReport & strDomainLabel & ": " & strDomain & vbCrLf
strFullReport = strFullReport & FmtPT("Usu{a'}rio: ") & strUserName & vbCrLf
strFullReport = strFullReport & "Sistema Operacional: " & strOSName & vbCrLf
strFullReport = strFullReport & FmtPT("Mem{o'}ria RAM: ") & strRAMInfo & vbCrLf
strFullReport = strFullReport & FmtPT("{U'}ltimo Logon: ") & strLastLogon & vbCrLf
strFullReport = strFullReport & vbCrLf
strFullReport = strFullReport & "--- REDE ---" & vbCrLf
strFullReport = strFullReport & strNetFull & vbCrLf
strFullReport = strFullReport & "--- HARDWARE E SISTEMA ---" & vbCrLf
strFullReport = strFullReport & "Fabricante / Modelo: " & strModelDisplay & vbCrLf
strFullReport = strFullReport & FmtPT("N{u'}mero de S{e'}rie (Tag): ") & strSerialNumber & vbCrLf
strFullReport = strFullReport & "Processador (CPU): " & strCPU & vbCrLf
strFullReport = strFullReport & strDiskFull
strFullReport = strFullReport & FmtPT("{U'}ltima Inicializa{c,}{a~}o: ") & strLastBoot & vbCrLf
strFullReport = strFullReport & "Tempo de Atividade (Uptime): " & strUptime & vbCrLf
strFullReport = strFullReport & "Data e Hora da Coleta: " & strNowBR & vbCrLf
strFullReport = strFullReport & "========================================================"

'------------------------------------------------------------------------------
' 8. Exibicao (Console via cscript, Janela HTA endurecida ou Fallback MsgBox)
'------------------------------------------------------------------------------
If IsCScript() Then
    WScript.Echo strFullReport
Else
    Dim blnShown
    blnShown = False

    If ALLOW_HTA_UI And IsSafeForHTA() Then
        blnShown = ShowSupportWindowHTA()
    End If

    If Not blnShown Then
        ' Fallback seguro para MsgBox caso HTA esteja desativado ou bloqueado
        strMsgReport = ""
        strMsgReport = strMsgReport & FmtPT("INFORMA{C,}{O~}ES PARA SUPORTE T{E'}CNICO") & vbCrLf
        strMsgReport = strMsgReport & "----------------------------------------" & vbCrLf
        strMsgReport = strMsgReport & "IP Principal: " & strMainIP & " (" & strMainIPType & ")" & vbCrLf
        strMsgReport = strMsgReport & "Computador: " & strCompName & vbCrLf
        strMsgReport = strMsgReport & strDomainLabel & ": " & strDomain & vbCrLf
        strMsgReport = strMsgReport & FmtPT("Usu{a'}rio: ") & strUserName & vbCrLf
        strMsgReport = strMsgReport & "SO: " & strOSName & vbCrLf
        strMsgReport = strMsgReport & "RAM: " & strRAMInfo & vbCrLf
        strMsgReport = strMsgReport & FmtPT("{U'}ltimo Logon: ") & strLastLogon & vbCrLf
        strMsgReport = strMsgReport & vbCrLf
        strMsgReport = strMsgReport & "[ REDE ]" & vbCrLf
        strMsgReport = strMsgReport & strNetCompact & vbCrLf
        strMsgReport = strMsgReport & "[ HARDWARE E SISTEMA ]" & vbCrLf
        strMsgReport = strMsgReport & "Modelo: " & strModelDisplay & " | Tag: " & strSerialNumber & vbCrLf
        strMsgReport = strMsgReport & "CPU: " & strCPU & vbCrLf
        strMsgReport = strMsgReport & strDiskCompact
        strMsgReport = strMsgReport & "Boot: " & strLastBoot & " | Uptime: " & strUptime & vbCrLf
        strMsgReport = strMsgReport & "Coleta: " & strNowBR

        strPromptQuestion = vbCrLf & vbCrLf & FmtPT("Copiar relat{o'}rio completo para a {a'}rea de transfer{e^}ncia?")
        strMsgReport = FitForMsgBox(strMsgReport, 1000 - Len(strPromptQuestion))

        Dim intResp
        intResp = MsgBox(strMsgReport & strPromptQuestion, _
                         vbYesNo + vbInformation, _
                         FmtPT("Suporte T{e'}cnico - ") & strCompName)
        If intResp = vbYes Then
            If CopyToClipboard(strFullReport) Then
                MsgBox FmtPT("Informa{c,}{o~}es copiadas com sucesso!") & vbCrLf & _
                       "Use Ctrl+V para colar no chamado ou chat de suporte.", _
                       vbInformation, _
                       FmtPT("Suporte T{e'}cnico")
            Else
                MsgBox FmtPT("N{a~}o foi poss{i'}vel copiar automaticamente para a {a'}rea de transfer{e^}ncia."), _
                       vbExclamation, _
                       FmtPT("Suporte T{e'}cnico")
            End If
        End If
    End If
End If

'==============================================================================
' CONTROLES DE SEGURANCA (CAMINHOS, TEMP EXCLUSIVO E VALIDACAO)
'==============================================================================

Function GetSystem32Path()
    ' GetSpecialFolder(1) chama a API Win32 GetSystemDirectory (imune a %SystemRoot%)
    GetSystem32Path = objFSO.GetSpecialFolder(1).Path
End Function

Function IsReparsePoint(strPath)
    On Error Resume Next
    IsReparsePoint = True
    If objFSO.FolderExists(strPath) Then
        IsReparsePoint = ((objFSO.GetFolder(strPath).Attributes And 1024) <> 0)
    ElseIf objFSO.FileExists(strPath) Then
        IsReparsePoint = ((objFSO.GetFile(strPath).Attributes And 1024) <> 0)
    End If
    If Err.Number <> 0 Then IsReparsePoint = True
    On Error GoTo 0
End Function

Function IsSafeForHTA()
    On Error Resume Next
    IsSafeForHTA = False

    ' Evita abrir HTA sob contas de servico/SYSTEM ou em \Windows\Temp compartilhado
    Dim strLowerUser, strBaseTemp
    strLowerUser = LCase(Trim(strUserName))
    If strLowerUser = "" Or strLowerUser = "system" Or Right(strLowerUser, 1) = "$" Then Exit Function

    strBaseTemp = objFSO.GetSpecialFolder(2).Path
    If InStr(1, strBaseTemp, "\windows\temp", vbTextCompare) > 0 Then Exit Function

    IsSafeForHTA = True
    On Error GoTo 0
End Function

Function CreateSecureTempDir()
    On Error Resume Next
    CreateSecureTempDir = ""

    Dim strBaseTemp, strRandName, strDir, intAttempt
    strBaseTemp = objFSO.GetSpecialFolder(2).Path
    If strBaseTemp = "" Or Not objFSO.FolderExists(strBaseTemp) Then Exit Function

    Randomize
    For intAttempt = 1 To 5
        strRandName = "sup_" & Replace(objFSO.GetTempName(), ".", "") & "_" & RandomHex(12)
        strDir = objFSO.BuildPath(strBaseTemp, strRandName)
        If Not objFSO.FolderExists(strDir) And Not objFSO.FileExists(strDir) Then
            Err.Clear
            objFSO.CreateFolder strDir
            If Err.Number = 0 And objFSO.FolderExists(strDir) And Not IsReparsePoint(strDir) Then
                CreateSecureTempDir = strDir
                Exit Function
            End If
        End If
    Next
    On Error GoTo 0
End Function

Sub CleanupSecureTempDir(strDir)
    On Error Resume Next
    If strDir <> "" And objFSO.FolderExists(strDir) Then
        If Not IsReparsePoint(strDir) Then
            objFSO.DeleteFolder strDir, True
        End If
    End If
    On Error GoTo 0
End Sub

Function RandomHex(intLength)
    Dim strChars, i, strRes
    strChars = "0123456789abcdef"
    strRes = ""
    For i = 1 To intLength
        strRes = strRes & Mid(strChars, Int(Rnd() * 16) + 1, 1)
    Next
    RandomHex = strRes
End Function

Function HasUnsafeShellChars(strVal)
    Dim strBad, i
    HasUnsafeShellChars = True
    If strVal = "" Then Exit Function
    strBad = "&|<>^%!""`;" & vbCr & vbLf & Chr(0)
    For i = 1 To Len(strBad)
        If InStr(1, strVal, Mid(strBad, i, 1), vbBinaryCompare) > 0 Then Exit Function
    Next
    HasUnsafeShellChars = False
End Function

'==============================================================================
' JANELA VISUAL HTA ENDURECIDA (IP EM FONTE GRANDE E BOTOES DE COPIA)
'==============================================================================

Function ShowSupportWindowHTA()
    On Error Resume Next
    ShowSupportWindowHTA = False

    Dim strMshta, strTempDir, strHtaFile, objFile, strHtml, strBadgeClass, intExit
    strMshta = objFSO.BuildPath(GetSystem32Path(), "mshta.exe")
    If Not objFSO.FileExists(strMshta) Or IsReparsePoint(strMshta) Then Exit Function

    strTempDir = CreateSecureTempDir()
    If strTempDir = "" Then Exit Function

    strHtaFile = objFSO.BuildPath(strTempDir, "ui_" & RandomHex(8) & ".hta")

    If blnMainIsFixed Then
        strBadgeClass = "badge-fixed"
    Else
        strBadgeClass = "badge-dhcp"
    End If

    strHtml = ""
    strHtml = strHtml & "<!DOCTYPE html>" & vbCrLf
    strHtml = strHtml & "<html><head>" & vbCrLf
    strHtml = strHtml & "<meta http-equiv=""Content-Type"" content=""text/html; charset=utf-16"">" & vbCrLf
    strHtml = strHtml & "<meta http-equiv=""x-ua-compatible"" content=""ie=9"">" & vbCrLf
    strHtml = strHtml & "<title>" & HtmlEncode(FmtPT("Suporte T{e'}cnico - ") & strCompName) & "</title>" & vbCrLf
    strHtml = strHtml & "<HTA:APPLICATION ID=""AppSuporte"" APPLICATIONNAME=""SuporteTecnico"" " & _
                        "BORDER=""dialog"" BORDERSTYLE=""normal"" CAPTION=""yes"" " & _
                        "MAXIMIZEBUTTON=""no"" MINIMIZEBUTTON=""yes"" SCROLL=""auto"" " & _
                        "SHOWINTASKBAR=""yes"" SINGLEINSTANCE=""no"" SYSMENU=""yes"" />" & vbCrLf
    strHtml = strHtml & "<style>" & vbCrLf
    strHtml = strHtml & "body { font-family: 'Segoe UI', Tahoma, sans-serif; font-size: 13px; background: #F3F6FA; color: #1F2937; margin: 0; padding: 14px; }" & vbCrLf
    strHtml = strHtml & ".ip-hero { background: #0F172A; color: #F8FAFC; border-radius: 8px; padding: 14px 16px; margin-bottom: 12px; border-left: 5px solid #10B981; }" & vbCrLf
    strHtml = strHtml & ".ip-hero-label { font-size: 11px; text-transform: uppercase; letter-spacing: 1px; color: #94A3B8; margin-bottom: 4px; }" & vbCrLf
    strHtml = strHtml & ".ip-hero-value { font-family: Consolas, 'Courier New', monospace; font-size: 28px; font-weight: bold; color: #6EE7B7; letter-spacing: 0.5px; line-height: 1.15; }" & vbCrLf
    strHtml = strHtml & ".ip-hero-meta { margin-top: 8px; font-size: 12px; color: #CBD5E1; }" & vbCrLf
    strHtml = strHtml & ".badge-fixed { display: inline-block; background: #D97706; color: #FFFFFF; font-weight: bold; font-size: 11px; padding: 2px 8px; border-radius: 4px; margin-right: 8px; }" & vbCrLf
    strHtml = strHtml & ".badge-dhcp  { display: inline-block; background: #059669; color: #FFFFFF; font-weight: bold; font-size: 11px; padding: 2px 8px; border-radius: 4px; margin-right: 8px; }" & vbCrLf
    strHtml = strHtml & ".card { background: #FFFFFF; border: 1px solid #DCE3EC; border-radius: 8px; padding: 11px 14px; margin-bottom: 10px; }" & vbCrLf
    strHtml = strHtml & ".card-title { font-size: 12px; font-weight: bold; text-transform: uppercase; letter-spacing: 0.6px; color: #0F4C81; border-bottom: 1px solid #E5E7EB; padding-bottom: 5px; margin-bottom: 8px; }" & vbCrLf
    strHtml = strHtml & "table.info { width: 100%; border-collapse: collapse; }" & vbCrLf
    strHtml = strHtml & "table.info td { padding: 3px 4px; vertical-align: top; word-break: break-word; }" & vbCrLf
    strHtml = strHtml & "table.info td.lbl { width: 165px; font-weight: 600; color: #4B5563; white-space: nowrap; }" & vbCrLf
    strHtml = strHtml & ".adapter-box { border: 1px solid #E5E7EB; border-radius: 6px; padding: 8px 10px; margin-bottom: 8px; background: #FAFCFF; }" & vbCrLf
    strHtml = strHtml & ".adapter-title { font-weight: bold; color: #111827; margin-bottom: 5px; }" & vbCrLf
    strHtml = strHtml & ".tag-main { background: #DBEAFE; color: #1E40AF; font-size: 11px; font-weight: bold; padding: 1px 6px; border-radius: 3px; margin-left: 6px; }" & vbCrLf
    strHtml = strHtml & ".ip-big { font-family: Consolas, 'Courier New', monospace; font-size: 19px; font-weight: bold; color: #047857; }" & vbCrLf
    strHtml = strHtml & ".mono { font-family: Consolas, 'Courier New', monospace; font-size: 12px; }" & vbCrLf
    strHtml = strHtml & ".actions { text-align: right; margin-top: 12px; }" & vbCrLf
    strHtml = strHtml & ".btn { font-family: 'Segoe UI', Tahoma, sans-serif; font-size: 13px; padding: 7px 14px; border-radius: 5px; border: 1px solid #CBD5E1; background: #FFFFFF; color: #1F2937; cursor: pointer; margin-left: 6px; }" & vbCrLf
    strHtml = strHtml & ".btn:hover { background: #F1F5F9; }" & vbCrLf
    strHtml = strHtml & ".btn-primary { background: #0F4C81; border-color: #0F4C81; color: #FFFFFF; font-weight: 600; }" & vbCrLf
    strHtml = strHtml & ".btn-primary:hover { background: #165D9C; }" & vbCrLf
    strHtml = strHtml & ".btn-ip { background: #059669; border-color: #059669; color: #FFFFFF; font-weight: 600; }" & vbCrLf
    strHtml = strHtml & ".btn-ip:hover { background: #047857; }" & vbCrLf
    strHtml = strHtml & "#statusMsg { float: left; font-size: 12px; font-weight: 600; color: #059669; padding-top: 7px; }" & vbCrLf
    strHtml = strHtml & "</style>" & vbCrLf
    ' Script estatico: nenhum dado dinamico e interpolado em JavaScript
    strHtml = strHtml & "<script type=""text/javascript"">" & vbCrLf
    strHtml = strHtml & "window.onload = function() {" & vbCrLf
    strHtml = strHtml & "  try {" & vbCrLf
    strHtml = strHtml & "    var w = 650, h = 720;" & vbCrLf
    strHtml = strHtml & "    if (screen.availHeight < h + 40) h = screen.availHeight - 50;" & vbCrLf
    strHtml = strHtml & "    window.resizeTo(w, h);" & vbCrLf
    strHtml = strHtml & "    window.moveTo(Math.max(0, (screen.availWidth - w) / 2), Math.max(0, (screen.availHeight - h) / 2));" & vbCrLf
    strHtml = strHtml & "  } catch(e) {}" & vbCrLf
    strHtml = strHtml & "};" & vbCrLf
    strHtml = strHtml & "function copyField(fieldId, msgId) {" & vbCrLf
    strHtml = strHtml & "  try {" & vbCrLf
    strHtml = strHtml & "    var val = document.getElementById(fieldId).value;" & vbCrLf
    strHtml = strHtml & "    var okMsg = document.getElementById(msgId).value;" & vbCrLf
    strHtml = strHtml & "    window.clipboardData.setData('Text', val);" & vbCrLf
    strHtml = strHtml & "    document.getElementById('statusMsg').innerText = okMsg;" & vbCrLf
    strHtml = strHtml & "  } catch(e) {" & vbCrLf
    strHtml = strHtml & "    document.getElementById('statusMsg').innerText = document.getElementById('msgErr').value;" & vbCrLf
    strHtml = strHtml & "  }" & vbCrLf
    strHtml = strHtml & "}" & vbCrLf
    strHtml = strHtml & "</script>" & vbCrLf
    strHtml = strHtml & "</head><body>" & vbCrLf

    ' Destaque principal do IP em fonte grande
    strHtml = strHtml & "<div class=""ip-hero"">" & vbCrLf
    strHtml = strHtml & "  <div class=""ip-hero-label"">" & HtmlEncode(FmtPT("Endere{c,}o IP Principal")) & "</div>" & vbCrLf
    strHtml = strHtml & "  <div class=""ip-hero-value"">" & HtmlEncode(strMainIP) & "</div>" & vbCrLf
    strHtml = strHtml & "  <div class=""ip-hero-meta""><span class=""" & strBadgeClass & """>" & HtmlEncode(strMainIPType) & "</span>" & _
                        HtmlEncode(strMainAdapter) & "</div>" & vbCrLf
    strHtml = strHtml & "</div>" & vbCrLf

    ' Card: Identificacao do Computador
    strHtml = strHtml & "<div class=""card"">" & vbCrLf
    strHtml = strHtml & "  <div class=""card-title"">" & HtmlEncode(FmtPT("Identifica{c,}{a~}o e Sistema")) & "</div>" & vbCrLf
    strHtml = strHtml & "  <table class=""info"">" & vbCrLf
    strHtml = strHtml & HtmlRow("Nome do Computador:", strCompName)
    strHtml = strHtml & HtmlRow(strDomainLabel & ":", strDomain)
    strHtml = strHtml & HtmlRow(FmtPT("Usu{a'}rio:"), strUserName)
    strHtml = strHtml & HtmlRow("Sistema Operacional:", strOSName)
    strHtml = strHtml & HtmlRow(FmtPT("Mem{o'}ria RAM:"), strRAMInfo)
    strHtml = strHtml & HtmlRow(FmtPT("{U'}ltimo Logon:"), strLastLogon)
    strHtml = strHtml & "  </table>" & vbCrLf
    strHtml = strHtml & "</div>" & vbCrLf

    ' Card: Rede
    strHtml = strHtml & "<div class=""card"">" & vbCrLf
    strHtml = strHtml & "  <div class=""card-title"">" & HtmlEncode(FmtPT("Configura{c,}{o~}es de Rede")) & "</div>" & vbCrLf
    strHtml = strHtml & strNetHTML & vbCrLf
    strHtml = strHtml & "</div>" & vbCrLf

    ' Card: Hardware e Sistema
    strHtml = strHtml & "<div class=""card"">" & vbCrLf
    strHtml = strHtml & "  <div class=""card-title"">" & HtmlEncode(FmtPT("Hardware e Diagn{o'}stico")) & "</div>" & vbCrLf
    strHtml = strHtml & "  <table class=""info"">" & vbCrLf
    strHtml = strHtml & HtmlRow("Fabricante / Modelo:", strModelDisplay)
    strHtml = strHtml & HtmlRow(FmtPT("N{u'}mero de S{e'}rie (Tag):"), strSerialNumber)
    strHtml = strHtml & HtmlRow("Processador (CPU):", strCPU)
    strHtml = strHtml & strDiskHTML
    strHtml = strHtml & HtmlRow(FmtPT("{U'}ltima Inicializa{c,}{a~}o:"), strLastBoot)
    strHtml = strHtml & HtmlRow("Tempo de Atividade:", strUptime)
    strHtml = strHtml & HtmlRow("Data e Hora da Coleta:", strNowBR)
    strHtml = strHtml & "  </table>" & vbCrLf
    strHtml = strHtml & "</div>" & vbCrLf

    ' Campos ocultos com dados escapados (sem dados dinamicos em JS)
    strHtml = strHtml & "<textarea id=""rawReport"" style=""display:none;"">" & HtmlEncode(strFullReport) & "</textarea>" & vbCrLf
    strHtml = strHtml & "<textarea id=""rawIP"" style=""display:none;"">" & HtmlEncode(strMainIP) & "</textarea>" & vbCrLf
    strHtml = strHtml & "<input type=""hidden"" id=""msgIpOk"" value=""" & HtmlEncode(FmtPT("IP copiado!")) & """>" & vbCrLf
    strHtml = strHtml & "<input type=""hidden"" id=""msgRepOk"" value=""" & HtmlEncode(FmtPT("Relat{o'}rio copiado! Use Ctrl+V.")) & """>" & vbCrLf
    strHtml = strHtml & "<input type=""hidden"" id=""msgErr"" value=""" & HtmlEncode(FmtPT("Erro ao copiar.")) & """>" & vbCrLf

    ' Barra de botoes
    strHtml = strHtml & "<div class=""actions"">" & vbCrLf
    strHtml = strHtml & "  <span id=""statusMsg""></span>" & vbCrLf
    strHtml = strHtml & "  <button class=""btn btn-ip"" onclick=""copyField('rawIP','msgIpOk')"">Copiar IP</button>" & vbCrLf
    strHtml = strHtml & "  <button class=""btn btn-primary"" onclick=""copyField('rawReport','msgRepOk')"">" & HtmlEncode(FmtPT("Copiar Relat{o'}rio")) & "</button>" & vbCrLf
    strHtml = strHtml & "  <button class=""btn"" onclick=""window.close()"">Fechar</button>" & vbCrLf
    strHtml = strHtml & "</div>" & vbCrLf

    strHtml = strHtml & "</body></html>"

    ' Overwrite = False impede sobrescrever arquivo pre-criado; Unicode = True (UTF-16 LE)
    Err.Clear
    Set objFile = objFSO.CreateTextFile(strHtaFile, False, True)
    If Err.Number = 0 Then
        objFile.Write strHtml
        objFile.Close

        If Err.Number = 0 And Not IsReparsePoint(strHtaFile) Then
            intExit = objShell.Run("""" & strMshta & """ """ & strHtaFile & """", 1, True)
            If Err.Number = 0 And intExit = 0 Then ShowSupportWindowHTA = True
        End If
    End If

    CleanupSecureTempDir strTempDir
    On Error GoTo 0
End Function

Function HtmlRow(strLabel, strValue)
    HtmlRow = "    <tr><td class=""lbl"">" & HtmlEncode(strLabel) & "</td><td>" & HtmlEncode(strValue) & "</td></tr>" & vbCrLf
End Function

Function HtmlRowClass(strLabel, strValue, strCssClass)
    HtmlRowClass = "    <tr><td class=""lbl"">" & HtmlEncode(strLabel) & "</td><td class=""" & strCssClass & """>" & HtmlEncode(strValue) & "</td></tr>" & vbCrLf
End Function

Function HtmlEncode(strText)
    Dim s
    s = CStr(strText)
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    s = Replace(s, "'", "&#39;")
    HtmlEncode = s
End Function

'==============================================================================
' FUNCOES AUXILIARES DE COLETA E FORMATACAO
'==============================================================================

Function FmtPT(strText)
    Dim s
    s = strText
    s = Replace(s, "{a'}", ChrW(225))
    s = Replace(s, "{A'}", ChrW(193))
    s = Replace(s, "{a`}", ChrW(224))
    s = Replace(s, "{A`}", ChrW(192))
    s = Replace(s, "{a^}", ChrW(226))
    s = Replace(s, "{A^}", ChrW(194))
    s = Replace(s, "{a~}", ChrW(227))
    s = Replace(s, "{A~}", ChrW(195))
    s = Replace(s, "{c,}", ChrW(231))
    s = Replace(s, "{C,}", ChrW(199))
    s = Replace(s, "{e'}", ChrW(233))
    s = Replace(s, "{E'}", ChrW(201))
    s = Replace(s, "{e^}", ChrW(234))
    s = Replace(s, "{E^}", ChrW(202))
    s = Replace(s, "{i'}", ChrW(237))
    s = Replace(s, "{I'}", ChrW(205))
    s = Replace(s, "{o'}", ChrW(243))
    s = Replace(s, "{O'}", ChrW(211))
    s = Replace(s, "{o^}", ChrW(244))
    s = Replace(s, "{O^}", ChrW(212))
    s = Replace(s, "{o~}", ChrW(245))
    s = Replace(s, "{O~}", ChrW(213))
    s = Replace(s, "{u'}", ChrW(250))
    s = Replace(s, "{U'}", ChrW(218))
    FmtPT = s
End Function

Function FitForMsgBox(strText, intMaxLen)
    Dim strNotice, intCut, intPos
    If Len(strText) <= intMaxLen Then
        FitForMsgBox = strText
        Exit Function
    End If

    strNotice = vbCrLf & FmtPT("(... texto reduzido na janela; clique em Sim para copiar completo)")
    intCut = intMaxLen - Len(strNotice)
    If intCut < 100 Then intCut = 100

    intPos = InStrRev(Left(strText, intCut), vbCrLf)
    If intPos > 0 Then
        FitForMsgBox = Left(strText, intPos - 1) & strNotice
    Else
        FitForMsgBox = Left(strText, intCut) & strNotice
    End If
End Function

Function FormatModelName(strMfg, strMod)
    Dim strFirstWord
    If strMfg = "" Or InStr(1, strMfg, FmtPT("N{a~}o identificado"), vbTextCompare) > 0 Then
        FormatModelName = strMod
        Exit Function
    End If
    If strMod = "" Or InStr(1, strMod, FmtPT("N{a~}o identificado"), vbTextCompare) > 0 Then
        FormatModelName = strMfg
        Exit Function
    End If

    strFirstWord = Split(Trim(strMfg), " ")(0)
    If Left(LCase(Trim(strMod)), Len(strFirstWord)) = LCase(strFirstWord) Then
        FormatModelName = Trim(strMod)
    Else
        FormatModelName = Trim(strMfg) & " " & Trim(strMod)
    End If
End Function

Sub CollectNetworkInfo(objWMI, ByRef strFullOut, ByRef strCompactOut, ByRef strHtmlOut, _
                       ByRef strOutMainIP, ByRef strOutMainType, ByRef strOutMainAdapter, ByRef blnOutMainFixed)
    On Error Resume Next
    Dim colNet, objNet, intCount, i, blnHasMain, blnHasGw, blnIsFixed
    Dim strAdapterDesc, strIPv4, strMask, strIPv6, strIPType, strDHCPServer
    Dim strGateway, strGatewayV4, strDNS, strMAC, strTagPrincipal, strTagHtml

    strFullOut    = ""
    strCompactOut = ""
    strHtmlOut    = ""
    intCount      = 0
    blnHasMain    = False

    Set colNet = objWMI.ExecQuery("Select Description, IPAddress, IPSubnet, DefaultIPGateway, DNSServerSearchOrder, DHCPEnabled, DHCPServer, MACAddress From Win32_NetworkAdapterConfiguration Where IPEnabled = TRUE")

    For Each objNet In colNet
        If IsArray(objNet.IPAddress) Then
            strIPv4 = ""
            strMask = ""
            strIPv6 = ""

            For i = LBound(objNet.IPAddress) To UBound(objNet.IPAddress)
                If InStr(objNet.IPAddress(i), ":") = 0 Then
                    If strIPv4 <> "" Then strIPv4 = strIPv4 & ", "
                    strIPv4 = strIPv4 & objNet.IPAddress(i)

                    If IsArray(objNet.IPSubnet) Then
                        If i <= UBound(objNet.IPSubnet) Then
                            If strMask <> "" Then strMask = strMask & ", "
                            strMask = strMask & objNet.IPSubnet(i)
                        End If
                    End If
                Else
                    If strIPv6 <> "" Then strIPv6 = strIPv6 & ", "
                    strIPv6 = strIPv6 & objNet.IPAddress(i)
                End If
            Next

            If strIPv4 <> "" Or strIPv6 <> "" Then
                intCount = intCount + 1

                If Not IsNull(objNet.Description) And Trim(objNet.Description) <> "" Then
                    strAdapterDesc = Trim(objNet.Description)
                Else
                    strAdapterDesc = FmtPT("Adaptador sem descri{c,}{a~}o")
                End If

                strDHCPServer = ""
                blnIsFixed    = False
                If IsNull(objNet.DHCPEnabled) Then
                    strIPType = FmtPT("N{a~}o identificado")
                ElseIf objNet.DHCPEnabled Then
                    strIPType = FmtPT("Din{a^}mico (DHCP)")
                    If Not IsNull(objNet.DHCPServer) And Trim(objNet.DHCPServer) <> "" Then
                        strDHCPServer = Trim(objNet.DHCPServer)
                    End If
                Else
                    strIPType  = FmtPT("Fixo (Est{a'}tico)")
                    blnIsFixed = True
                End If

                strGateway      = FmtPT("N{a~}o definido")
                strGatewayV4    = ""
                strTagPrincipal = ""
                strTagHtml      = ""
                blnHasGw        = False
                If IsArray(objNet.DefaultIPGateway) Then
                    blnHasGw        = True
                    strGateway      = Join(objNet.DefaultIPGateway, ", ")
                    strTagPrincipal = " [Principal]"
                    strTagHtml      = "<span class=""tag-main"">Principal</span>"
                    For i = LBound(objNet.DefaultIPGateway) To UBound(objNet.DefaultIPGateway)
                        If InStr(objNet.DefaultIPGateway(i), ":") = 0 Then
                            If strGatewayV4 <> "" Then strGatewayV4 = strGatewayV4 & ", "
                            strGatewayV4 = strGatewayV4 & objNet.DefaultIPGateway(i)
                        End If
                    Next
                End If
                If strGatewayV4 = "" Then strGatewayV4 = strGateway

                If IsArray(objNet.DNSServerSearchOrder) Then
                    strDNS = Join(objNet.DNSServerSearchOrder, ", ")
                Else
                    strDNS = FmtPT("N{a~}o definido")
                End If

                If Not IsNull(objNet.MACAddress) And Trim(objNet.MACAddress) <> "" Then
                    strMAC = Trim(objNet.MACAddress)
                Else
                    strMAC = FmtPT("N{a~}o dispon{i'}vel")
                End If

                ' Define o IP principal para o destaque no topo da janela
                If (blnHasGw And Not blnHasMain) Or intCount = 1 Then
                    If strIPv4 <> "" Then
                        strOutMainIP = strIPv4
                    Else
                        strOutMainIP = strIPv6
                    End If
                    strOutMainType    = strIPType
                    strOutMainAdapter = strAdapterDesc
                    blnOutMainFixed   = blnIsFixed
                    If blnHasGw Then blnHasMain = True
                End If

                ' Texto completo (Copia / Console)
                If strFullOut <> "" Then strFullOut = strFullOut & vbCrLf
                strFullOut = strFullOut & "Adaptador " & intCount & ": " & strAdapterDesc & strTagPrincipal & vbCrLf
                If strIPv4 <> "" Then strFullOut = strFullOut & FmtPT("  Endere{c,}o IP (IPv4): ") & strIPv4 & vbCrLf
                If strIPv6 <> "" Then strFullOut = strFullOut & FmtPT("  Endere{c,}o IP (IPv6): ") & strIPv6 & vbCrLf
                strFullOut = strFullOut & "  Tipo de IP: " & strIPType & vbCrLf
                If strDHCPServer <> "" Then strFullOut = strFullOut & "  Servidor DHCP: " & strDHCPServer & vbCrLf
                If strMask <> "" Then strFullOut = strFullOut & FmtPT("  M{a'}scara de Rede: ") & strMask & vbCrLf
                strFullOut = strFullOut & FmtPT("  Gateway Padr{a~}o: ") & strGateway & vbCrLf
                strFullOut = strFullOut & "  Servidores DNS: " & strDNS & vbCrLf
                strFullOut = strFullOut & FmtPT("  Endere{c,}o MAC: ") & strMAC & vbCrLf

                ' Texto compacto (Fallback MsgBox)
                If strCompactOut <> "" Then strCompactOut = strCompactOut & vbCrLf
                strCompactOut = strCompactOut & "Adaptador " & intCount & ": " & strAdapterDesc & strTagPrincipal & vbCrLf
                If strIPv4 <> "" Then
                    strCompactOut = strCompactOut & "  IPv4: " & strIPv4 & " | " & strIPType & vbCrLf
                ElseIf strIPv6 <> "" Then
                    strCompactOut = strCompactOut & "  IPv6: " & strIPv6 & " | " & strIPType & vbCrLf
                End If
                If strDHCPServer <> "" Then strCompactOut = strCompactOut & "  DHCP: " & strDHCPServer & vbCrLf
                If strMask <> "" Then
                    strCompactOut = strCompactOut & FmtPT("  M{a'}scara: ") & strMask & " | Gateway: " & strGatewayV4 & vbCrLf
                Else
                    strCompactOut = strCompactOut & "  Gateway: " & strGatewayV4 & vbCrLf
                End If
                strCompactOut = strCompactOut & "  DNS: " & strDNS & " | MAC: " & strMAC & vbCrLf

                ' Bloco HTML do adaptador (com IP em fonte maior)
                strHtmlOut = strHtmlOut & "<div class=""adapter-box"">" & vbCrLf
                strHtmlOut = strHtmlOut & "  <div class=""adapter-title"">Adaptador " & intCount & ": " & HtmlEncode(strAdapterDesc) & strTagHtml & "</div>" & vbCrLf
                strHtmlOut = strHtmlOut & "  <table class=""info"">" & vbCrLf
                If strIPv4 <> "" Then strHtmlOut = strHtmlOut & HtmlRowClass(FmtPT("Endere{c,}o IP (IPv4):"), strIPv4, "ip-big")
                strHtmlOut = strHtmlOut & HtmlRow("Tipo de IP:", strIPType)
                If strDHCPServer <> "" Then strHtmlOut = strHtmlOut & HtmlRowClass("Servidor DHCP:", strDHCPServer, "mono")
                If strMask <> "" Then strHtmlOut = strHtmlOut & HtmlRowClass(FmtPT("M{a'}scara de Rede:"), strMask, "mono")
                strHtmlOut = strHtmlOut & HtmlRowClass(FmtPT("Gateway Padr{a~}o:"), strGateway, "mono")
                strHtmlOut = strHtmlOut & HtmlRowClass("Servidores DNS:", strDNS, "mono")
                strHtmlOut = strHtmlOut & HtmlRowClass(FmtPT("Endere{c,}o MAC:"), strMAC, "mono")
                If strIPv6 <> "" Then strHtmlOut = strHtmlOut & HtmlRowClass(FmtPT("Endere{c,}o IP (IPv6):"), strIPv6, "mono")
                strHtmlOut = strHtmlOut & "  </table>" & vbCrLf
                strHtmlOut = strHtmlOut & "</div>" & vbCrLf
            End If
        End If
    Next

    If intCount = 0 Then
        strFullOut    = "Nenhum adaptador de rede ativo encontrado." & vbCrLf
        strCompactOut = strFullOut
        strHtmlOut    = "<div>Nenhum adaptador de rede ativo encontrado.</div>"
    End If

    On Error GoTo 0
End Sub

Sub CollectDiskInfo(objWMI, ByRef strFullOut, ByRef strCompactOut, ByRef strHtmlOut)
    On Error Resume Next
    Dim colDisks, objDisk
    Dim dblSizeGB, dblFreeGB, dblPctFree, strVal

    strFullOut    = ""
    strCompactOut = ""
    strHtmlOut    = ""
    Set colDisks = objWMI.ExecQuery("Select DeviceID, Size, FreeSpace From Win32_LogicalDisk Where DriveType = 3")

    For Each objDisk In colDisks
        If Not IsNull(objDisk.Size) And Not IsNull(objDisk.FreeSpace) Then
            If CDbl(objDisk.Size) > 0 Then
                dblSizeGB  = CDbl(objDisk.Size) / 1073741824
                dblFreeGB  = CDbl(objDisk.FreeSpace) / 1073741824
                dblPctFree = (dblFreeGB / dblSizeGB) * 100

                strVal = FormatNumber(dblFreeGB, 1) & " GB livres de " & _
                         FormatNumber(dblSizeGB, 1) & " GB (" & _
                         FormatNumber(dblPctFree, 1) & "% livre)"

                strFullOut = strFullOut & FmtPT("Espa{c,}o em Disco (") & objDisk.DeviceID & "): " & strVal & vbCrLf
                strCompactOut = strCompactOut & "Disco (" & objDisk.DeviceID & "): " & _
                                FormatNumber(dblFreeGB, 1) & " / " & _
                                FormatNumber(dblSizeGB, 1) & " GB livres (" & _
                                FormatNumber(dblPctFree, 1) & "%)" & vbCrLf
                strHtmlOut = strHtmlOut & HtmlRow(FmtPT("Espa{c,}o em Disco (") & objDisk.DeviceID & "):", strVal)
            End If
        End If
    Next

    If strFullOut = "" Then
        strFullOut    = FmtPT("Espa{c,}o em Disco: N{a~}o dispon{i'}vel") & vbCrLf
        strCompactOut = strFullOut
        strHtmlOut    = HtmlRow(FmtPT("Espa{c,}o em Disco:"), FmtPT("N{a~}o dispon{i'}vel"))
    End If

    On Error GoTo 0
End Sub

Function GetLastLogonDate(objWMI, strUser)
    On Error Resume Next
    Dim colProfiles, objProfile, colSessions, objSession, colProcs, objProc
    Dim dtCandidate, dtBest, strProfileUser, arrParts

    dtBest = Null

    ' Tentativa 1: Win32_NetworkLoginProfile (preciso em ambientes de dominio AD)
    Set colProfiles = objWMI.ExecQuery("Select Name, LastLogon From Win32_NetworkLoginProfile")
    For Each objProfile In colProfiles
        If Not IsNull(objProfile.Name) And Not IsNull(objProfile.LastLogon) Then
            strProfileUser = Trim(objProfile.Name)
            If InStr(strProfileUser, "\") > 0 Then
                arrParts = Split(strProfileUser, "\")
                strProfileUser = arrParts(UBound(arrParts))
            End If
            If LCase(strProfileUser) = LCase(strUser) Then
                dtCandidate = WmiDateToLocalDate(objProfile.LastLogon)
                If Not IsNull(dtCandidate) Then
                    If IsNull(dtBest) Then
                        dtBest = dtCandidate
                    ElseIf dtCandidate > dtBest Then
                        dtBest = dtCandidate
                    End If
                End If
            End If
        End If
    Next

    ' Tentativa 2: Win32_LogonSession (Logon Interativo = 2, RDP = 10, Cache = 11)
    If IsNull(dtBest) Then
        Set colSessions = objWMI.ExecQuery("Select StartTime From Win32_LogonSession Where LogonType = 2 Or LogonType = 10 Or LogonType = 11")
        For Each objSession In colSessions
            dtCandidate = WmiDateToLocalDate(objSession.StartTime)
            If Not IsNull(dtCandidate) Then
                If IsNull(dtBest) Then
                    dtBest = dtCandidate
                ElseIf dtCandidate > dtBest Then
                    dtBest = dtCandidate
                End If
            End If
        Next
    End If

    ' Tentativa 3 (Fallback): Inicio da sessao grafica (explorer.exe)
    If IsNull(dtBest) Then
        Set colProcs = objWMI.ExecQuery("Select CreationDate From Win32_Process Where Name = 'explorer.exe'")
        For Each objProc In colProcs
            dtCandidate = WmiDateToLocalDate(objProc.CreationDate)
            If Not IsNull(dtCandidate) Then
                If IsNull(dtBest) Then
                    dtBest = dtCandidate
                ElseIf dtCandidate > dtBest Then
                    dtBest = dtCandidate
                End If
            End If
        Next
    End If

    GetLastLogonDate = dtBest
    On Error GoTo 0
End Function

Function WmiDateToLocalDate(strWmiDate)
    On Error Resume Next
    WmiDateToLocalDate = Null
    If IsNull(strWmiDate) Then Exit Function
    strWmiDate = Trim(CStr(strWmiDate))
    If strWmiDate = "" Or InStr(strWmiDate, "*") > 0 Then Exit Function

    Dim objDateTime
    Set objDateTime = CreateObject("WbemScripting.SWbemDateTime")
    objDateTime.Value = strWmiDate
    If Err.Number = 0 Then
        WmiDateToLocalDate = objDateTime.GetVarDate(True)
    Else
        Err.Clear
        If Len(strWmiDate) >= 14 Then
            WmiDateToLocalDate = DateSerial(CInt(Mid(strWmiDate, 1, 4)), CInt(Mid(strWmiDate, 5, 2)), CInt(Mid(strWmiDate, 7, 2))) + _
                                 TimeSerial(CInt(Mid(strWmiDate, 9, 2)), CInt(Mid(strWmiDate, 11, 2)), CInt(Mid(strWmiDate, 13, 2)))
        End If
    End If
    On Error GoTo 0
End Function

Function FormatDateTimeBR(dtVal)
    FormatDateTimeBR = Right("0" & Day(dtVal), 2) & "/" & _
                       Right("0" & Month(dtVal), 2) & "/" & _
                       Year(dtVal) & " " & _
                       Right("0" & Hour(dtVal), 2) & ":" & _
                       Right("0" & Minute(dtVal), 2)
End Function

Function FormatUptime(dtStart, dtEnd)
    Dim lngTotalMin, lngDays, lngHours, lngMins
    lngTotalMin = DateDiff("n", dtStart, dtEnd)
    If lngTotalMin < 0 Then lngTotalMin = 0

    lngDays  = Int(lngTotalMin / 1440)
    lngHours = Int((lngTotalMin Mod 1440) / 60)
    lngMins  = lngTotalMin Mod 60

    If lngDays > 0 Then
        FormatUptime = lngDays & "d " & Right("0" & lngHours, 2) & "h " & Right("0" & lngMins, 2) & "m"
    Else
        FormatUptime = Right("0" & lngHours, 2) & "h " & Right("0" & lngMins, 2) & "m"
    End If
End Function

Function CollapseSpaces(strInput)
    Dim strRes
    strRes = strInput
    Do While InStr(strRes, "  ") > 0
        strRes = Replace(strRes, "  ", " ")
    Loop
    CollapseSpaces = strRes
End Function

Function IsCScript()
    IsCScript = (InStr(1, LCase(WScript.FullName), "cscript.exe") > 0)
End Function

Function CopyToClipboard(strText)
    On Error Resume Next
    Dim strSysDir, strCmdExe, strClipExe, strTempDir, strTempFile
    Dim objFile, strCmdLine, intExitCode
    CopyToClipboard = False

    strSysDir  = GetSystem32Path()
    strCmdExe  = objFSO.BuildPath(strSysDir, "cmd.exe")
    strClipExe = objFSO.BuildPath(strSysDir, "clip.exe")

    If Not objFSO.FileExists(strCmdExe) Or IsReparsePoint(strCmdExe) Then Exit Function
    If Not objFSO.FileExists(strClipExe) Or IsReparsePoint(strClipExe) Then Exit Function
    If HasUnsafeShellChars(strCmdExe) Or HasUnsafeShellChars(strClipExe) Then Exit Function

    strTempDir = CreateSecureTempDir()
    If strTempDir = "" Then Exit Function

    strTempFile = objFSO.BuildPath(strTempDir, "clip_" & RandomHex(8) & ".txt")
    If HasUnsafeShellChars(strTempFile) Then
        CleanupSecureTempDir strTempDir
        Exit Function
    End If

    ' Overwrite = False (impede sobrescrita); Unicode = True (UTF-16 LE com BOM)
    Err.Clear
    Set objFile = objFSO.CreateTextFile(strTempFile, False, True)
    If Err.Number = 0 Then
        objFile.Write strText
        objFile.Close

        If Err.Number = 0 And Not IsReparsePoint(strTempFile) Then
            ' /d desativa chaves AutoRun do cmd.exe; caminhos absolutos em System32
            strCmdLine  = """" & strCmdExe & """ /d /c """"" & strClipExe & """ < """ & strTempFile & """"""
            intExitCode = objShell.Run(strCmdLine, 0, True)
            If Err.Number = 0 And intExitCode = 0 Then CopyToClipboard = True
        End If
    End If

    CleanupSecureTempDir strTempDir
    On Error GoTo 0
End Function