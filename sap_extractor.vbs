' sap_extractor.vbs
Option Explicit

Function GetEnvVar(nombre, default_val)
    Dim s : Set s = CreateObject("WScript.Shell")
    Dim v : v = s.ExpandEnvironmentStrings("%" & nombre & "%")
    If v = "%" & nombre & "%" Then
        GetEnvVar = default_val
    Else
        GetEnvVar = v
    End If
End Function

Dim SAP_USUARIO  : SAP_USUARIO  = GetEnvVar("SAP_USUARIO",  "JESPINOSAP")
Dim SAP_PASSWORD : SAP_PASSWORD = GetEnvVar("SAP_PASSWORD", "")
Dim SAP_MANDANTE : SAP_MANDANTE = "400"
Dim SAP_LOGON_EXE : SAP_LOGON_EXE = "C:\Program Files (x86)\SAP\FrontEnd\SapGui\saplogon.exe"

' FECHA DE AYER — siempre procesa el dia anterior
Dim hoy : hoy = "20260418"     ' ← la fecha que quiero
'Dim ayer_dt : ayer_dt = Now - 1
'Dim hoy     : hoy     = Year(ayer_dt) & Right("0" & Month(ayer_dt), 2) & Right("0" & Day(ayer_dt), 2)
'Esta es para filtrar por la fecha que se va a consultar, aqui esta para consultar la fecha de ayer -1



Dim fso : Set fso = CreateObject("Scripting.FileSystemObject")
Dim ruta_salida

If WScript.Arguments.Count > 0 Then
    ruta_salida = WScript.Arguments(0)
Else
    Dim carpeta_default : carpeta_default = fso.BuildPath( _
        fso.GetParentFolderName(WScript.ScriptFullName), "descargas_sap")
    If Not fso.FolderExists(carpeta_default) Then fso.CreateFolder(carpeta_default)
    ruta_salida = fso.BuildPath(carpeta_default, "sap_crudo_" & hoy & ".xlsx")
End If

WScript.Echo "[SAP] Fecha ayer  : " & hoy
WScript.Echo "[SAP] Guardando   : " & ruta_salida

If SAP_PASSWORD = "" Then
    WScript.Echo "[ERROR] Variable SAP_PASSWORD no configurada."
    WScript.Quit 1
End If

WScript.Echo "[SAP] Abriendo SAP Logon..."
Dim sh : Set sh = CreateObject("WScript.Shell")
sh.Run """" & SAP_LOGON_EXE & """", 1, False
WScript.Sleep 6000

Dim SapGuiAuto, application, connection, session
Dim intentos : intentos = 0

Do While intentos < 8
    On Error Resume Next
    Set SapGuiAuto  = GetObject("SAPGUI")
    Set application = SapGuiAuto.GetScriptingEngine
    On Error GoTo 0
    If IsObject(application) Then Exit Do
    WScript.Echo "[SAP] Esperando scripting engine... intento " & (intentos + 1)
    WScript.Sleep 3000
    intentos = intentos + 1
Loop

If Not IsObject(application) Then
    WScript.Echo "[ERROR] No se pudo conectar al SAP GUI Scripting Engine."
    WScript.Quit 1
End If

WScript.Echo "[SAP] Conectando a PRD..."
Set connection = application.OpenConnection("PRD [PRODUCTIVO]", True)
WScript.Sleep 3000

If Not IsObject(connection) Then
    WScript.Echo "[ERROR] No se pudo abrir conexion PRD."
    WScript.Quit 1
End If

Set session = connection.Children(0)

If IsObject(WScript) Then
    WScript.ConnectObject session,     "on"
    WScript.ConnectObject application, "on"
End If

WScript.Echo "[SAP] Verificando sesion..."
session.findById("wnd[0]").maximize

Dim ya_logueado : ya_logueado = False
On Error Resume Next
    session.findById("wnd[0]/usr/txtRSYST-BNAME")
    If Err.Number <> 0 Then ya_logueado = True
    Err.Clear
On Error GoTo 0

If Not ya_logueado Then
    WScript.Echo "[SAP] Iniciando sesion como " & SAP_USUARIO & "..."
    session.findById("wnd[0]/usr/txtRSYST-MANDT").text = SAP_MANDANTE
    session.findById("wnd[0]/usr/txtRSYST-BNAME").text = SAP_USUARIO
    session.findById("wnd[0]/usr/pwdRSYST-BCODE").text = SAP_PASSWORD
    session.findById("wnd[0]").sendVKey 0
    WScript.Sleep 3000

    On Error Resume Next
    Dim popup : Set popup = session.findById("wnd[1]")
    If IsObject(popup) Then
        WScript.Echo "[SAP] Sesion multiple - continuando..."
        popup.findById("usr/radMULTI_LOGON_OPT2").select
        popup.findById("tbar[0]/btn[0]").press
        WScript.Sleep 3000
    End If
    On Error GoTo 0
    WScript.Echo "[SAP] Login OK"
Else
    WScript.Echo "[SAP] Sesion ya activa"
End If

WScript.Echo "[SAP] Navegando a LT23..."
session.findById("wnd[0]/tbar[0]/okcd").text = "LT23"
session.findById("wnd[0]").sendVKey 0
WScript.Sleep 1500

WScript.Echo "[SAP] Configurando columnas..."
session.findById("wnd[0]/tbar[1]/btn[16]").press
WScript.Sleep 1000

session.findById("wnd[0]/tbar[1]/btn[17]").press
WScript.Sleep 1000
session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").currentCellColumn = "TEXT"
session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").selectedRows = "0"
session.findById("wnd[1]/usr/cntlALV_CONTAINER_1/shellcont/shell").doubleClickCurrentCell
WScript.Sleep 1000

Dim tree_path : tree_path = _
    "wnd[0]/usr/ssub%_SUBSCREEN_%_SUB%_CONTAINER:SAPLSSEL:2001" & _
    "/ssubSUBSCREEN_CONTAINER2:SAPLSSEL:2000" & _
    "/cntlSUB_CONTAINER/shellcont/shellcont/shell/shellcont[1]/shell"

Dim tree : Set tree = session.findById(tree_path)
tree.expandNode      "         66"
tree.selectNode      "         73"
tree.topNode       = "         66"
tree.doubleClickNode "         73"
tree.unselectNode    "         73"
tree.selectNode      "        182"
tree.topNode       = "        179"
tree.doubleClickNode "        182"

session.findById("wnd[0]/usr/radT1_QUITA").select

Dim sub_path : sub_path = _
    "wnd[0]/usr/ssub%_SUBSCREEN_%_SUB%_CONTAINER:SAPLSSEL:2001" & _
    "/ssubSUBSCREEN_CONTAINER2:SAPLSSEL:2000" & _
    "/ssubSUBSCREEN_CONTAINER:SAPLSSEL:1106/"

session.findById(sub_path & "ctxt%%DYN001-LOW").text = "3000"
session.findById(sub_path & "ctxt%%DYN002-LOW").text = "3001"
session.findById("wnd[0]/usr/ctxtT1_LGNUM").text = "CED"

WScript.Echo "[SAP] Estableciendo fecha ayer: " & hoy
session.findById("wnd[0]/usr/ctxtBDATU-LOW").setFocus
session.findById("wnd[0]/usr/ctxtBDATU-LOW").caretPosition = 0
session.findById("wnd[0]").sendVKey 4
WScript.Sleep 500
session.findById("wnd[1]/usr/cntlCONTAINER/shellcont/shell").selectionInterval = hoy & "," & hoy

session.findById("wnd[0]/usr/ctxtBDATU-HIGH").setFocus
session.findById("wnd[0]/usr/ctxtBDATU-HIGH").caretPosition = 0
session.findById("wnd[0]").sendVKey 4
WScript.Sleep 500
session.findById("wnd[1]/usr/cntlCONTAINER/shellcont/shell").selectionInterval = hoy & "," & hoy

WScript.Echo "[SAP] Ejecutando reporte..."
session.findById("wnd[0]/tbar[1]/btn[8]").press
WScript.Sleep 4000

WScript.Echo "[SAP] Seleccionando campos..."
session.findById("wnd[0]/tbar[1]/btn[32]").press
WScript.Sleep 1000

session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 3
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 6
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 9
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 12
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 15
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 18
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 21
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 24
WScript.Sleep 500

session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").getAbsoluteRow(29).selected = True
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").getAbsoluteRow(30).selected = True
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").getAbsoluteRow(32).selected = True

session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 27
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 33
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 36
session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").verticalScrollbar.position = 42
WScript.Sleep 500

session.findById("wnd[1]/usr/tblSAPLSKBHTC_FIELD_LIST").getAbsoluteRow(48).selected = True

session.findById("wnd[1]/usr/btnAPP_WL_SING").press
WScript.Sleep 500
session.findById("wnd[1]/tbar[0]/btn[0]").press
WScript.Sleep 1000

WScript.Echo "[SAP] Exportando..."
session.findById("wnd[0]/mbar/menu[0]/menu[1]/menu[1]").select
WScript.Sleep 1000

session.findById("wnd[1]/tbar[0]/btn[0]").press
WScript.Sleep 500

session.findById("wnd[1]/usr/ctxtDY_PATH").setFocus
session.findById("wnd[1]/usr/ctxtDY_PATH").caretPosition = 0
session.findById("wnd[1]").sendVKey 4
WScript.Sleep 500

session.findById("wnd[2]/usr/ctxtDY_PATH").setFocus
session.findById("wnd[2]/usr/ctxtDY_PATH").caretPosition = 0
session.findById("wnd[2]").sendVKey 4
WScript.Sleep 500

Dim carpeta_dest : carpeta_dest = fso.GetParentFolderName(ruta_salida)
session.findById("wnd[3]/usr/ctxtDY_PATH").text = carpeta_dest
session.findById("wnd[3]/tbar[0]/btn[0]").press
WScript.Sleep 500

session.findById("wnd[2]/tbar[0]/btn[0]").press
WScript.Sleep 500

session.findById("wnd[1]/usr/ctxtDY_FILENAME").text = fso.GetFileName(ruta_salida)
session.findById("wnd[1]/tbar[0]/btn[0]").press
WScript.Sleep 3000

If fso.FileExists(ruta_salida) Then
    WScript.Echo "[SAP] Archivo guardado OK: " & ruta_salida
    WScript.Quit 0
Else
    WScript.Echo "[ERROR] Archivo no encontrado: " & ruta_salida
    WScript.Quit 1
End If