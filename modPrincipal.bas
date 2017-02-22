Attribute VB_Name = "modPrincipal"
Option Explicit
'Option Base 0
Dim sQuery As String
Public fabrica As String
Public fabrica_desc As String
Public oAsistencia5 As Object


Declare Function DeleteFile Lib "kernel32" Alias "DeleteFileA" (ByVal lpFileName As String) As Long
Public Const CB_FINDSTRING = &H14C
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long

'Private Declare Function CreateProcessA Lib "kernel32" (ByVal lpApplicationName As Long, ByVal lpCommandLine As String, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As Long, lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long

Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long

Const BlockSize = 100000 'This size can be experimented with for
                         'performance and reliability.


Global Ruta_Logo_Empresa As String
Global Num_Ruc_Empresa As String
Global Direccion_Empresa As String
Global DSN_Empresa As String
Global DSN_Seguridad As String
Global Ruta0_Empresa As String
Global Fecha_Hora_Conexion As String

'Public vusu As String
'Public vemp As String
'Public vper As String
'Public vemp1 As String
'Public vpas As String
'Public vNomFor As String
'Public vRuta As String


Dim iLanguage As Integer
'Public oMDIParent As Object

Public cn As ADODB.Connection
Public sDllName As String
Public oFormObjDLL As Object
Public objFormDLL As Object

' Constantes de la Aplicación
Public Const M_NUEVO As String = "NUEVO"
Public Const M_EDITAR As String = "EDITAR"
Public Const M_ELIMINAR As String = "ELIMINAR"

' Tipo de Dato Message
Type RegMessage
    StringParm As String
    Cancel As Boolean
End Type

' Variable Publica
Public Message As RegMessage


' Registro Detalle Pedido
Type RegDetallePedido
    IdArticulo As String * 8
    Nombre As String * 35
    precio As Currency
    Cantidad As Integer
    Cancel As Boolean
    Accion As String * 6
End Type

' Variable Detalle Pedido
Public DetPedido As RegDetallePedido, cServidor As String

'Public cConnect As String
'Public cSEGURIDAD As String

'Public bCargaConexion As Boolean

Public Const cCLASS_TG_PURORD As String = "Visuales.clsTG_PurOrd"
    
Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpbuffer As String, ByVal nSize As Long) As Long
Declare Function GetcomputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpbuffer As String, nSize As Long) As Long

Public Const kCHR_BOLD_IN As String = "E"
Public Const kCHR_BOLD_OUT As String = "F"

Public Const kKEY_SEPARATOR As String = "-+-"
'Estructura de cada elemento del arreglo para los mensajes
Public Type Message
    Tipo As TypeMsg
    Code As CodeMsg
    Description As String
    HelpID As Integer
    Tag As Variant
End Type
'Ubound del arreglo (mayor codemsg  -1)
Public Const kMESSAGE_COUNT = 123
'Public aMessage(kMESSAGE_COUNT) As Message

'Constantes para Tipo de Mensajes
'Public Enum TypeMsg
'    kTYPEMSG_INFORMATION = 1
'    kTYPEMSG_QUESTION = 2
'    kTYPEMSG_WARNING = 3
'    kTYPEMSG_ERROR = 4
'    kTYPEMSG_FIELD = 5
'End Enum

'Constantes publicas para Codigo de Mensajes
Public Const kMESSAGE_PROVEEDOR_PASADOS As String = ""
Public Const kMESSAGE_PROVEEDOR_PENDIENTES As String = ""



Public Sub InitMessages()


End Sub
'Public Sub FormSet(ByRef FormMe As Form)
'    Dim oControl As Control
'    Dim oDiccionario As Object
'    Dim vbuff As Variant
'    Dim sUserActions As String
'    Set oDiccionario = Nothing
'    Centrar_form FormMe
'    'IdiomaEtiquetas FormMe
'End Sub

'Public Function ControlSet(ByVal clsColect As Object, ByRef oControl As Variant, ByRef sFieldName As String) As Variant
'    Dim ofield As LibraryVB.clsRecord
'    Dim oMensaje As clsMessages
'    Dim oCode As CodeMsg
'    Dim aMess(4) As Variant
'
'    ControlSet = ""
'
'    If Not (clsColect.Item(sFieldName) Is Nothing) Then
'        Set ofield = clsColect.Item(sFieldName)
'
'        If TypeOf oControl Is TextBox Then
'            oControl.MaxLength = Int(ofield.Length)
'            If oControl.Text = "" Then
'                If Not IsNull(ofield.Default) Then
'                    If VarType(ofield.Default) = vbString And (ofield.Default <> "" Or ofield.Default <> " ") Then
'                        oControl.Text = ofield.Default
'                    End If
'                End If
'
'            End If
'            If oControl.Text <> "" Then
'                ControlSet = StrZero(Val(oControl.Text), oControl.MaxLength)
'            Else
'                ControlSet = oControl.Text
'            End If
'            oControl.Text = ofield.Default
'            Dim sLenx As String, iPosDec As Integer, iDecPart As Integer
'
'            sLenx = CStr(ofield.Length)
'            iPosDec = InStr(sLenx, ".")
'
'            If iPosDec > 0 Then
'                iDecPart = Mid(sLenx, iPosDec + 1)
'                oControl.DecimalNumber = iDecPart
'            End If
'            oControl.Text = ofield.Default
'
'            'if ofield.
'        ElseIf TypeOf oControl Is ComboBox Then
'            If oControl.ListIndex >= 0 Then
'                ControlSet = StrZero(oControl.ItemData(oControl.ListIndex), ofield.Length)
'            End If
''        ElseIf TypeOf oControl Is MSForms.ComboBox Then
''            If oControl.ListIndex >= 0 Then
''                ControlSet = oControl.Value
''            End If
'        Else
'
'            Set oMensaje = New clsMessages
'            oCode = kMSG_ERR_MISSING_TYPEOF
'
'            oMensaje.Codigo = oCode
'            oMensaje.AttribName = sFieldName
'            'Call LoadMessage(aMess, CInt(oCode))
'            Call oMensaje.ShowMesage(iLanguage)
'
'        End If
'
'        Exit Function
'
'    Else
'        oCode = kMSG_ERR_INCORRECT_VALIDFIELD
'        Set oMensaje = New clsMessages
'        oMensaje.Codigo = CInt(oCode)
'        oMensaje.AttribName = sFieldName
'        'Call LoadMessage(aMess, CInt(oCode))
'        Call oMensaje.ShowMesage(iLanguage)
'
'    End If
'
'End Function


Public Function SeekInTag(ByVal sTag As String, ByVal sValue As String) As Boolean
    SeekInTag = False
    
    Select Case InStr(sTag, sValue)
    Case Is = 0
        SeekInTag = False
    Case Is > 0
        SeekInTag = True
    Case Else
        SeekInTag = True
    End Select
    
End Function



Public Sub LoadRutas(ByVal vnewvalue As Variant)
    
End Sub

Public Sub LoadConnectSeguridad(ByVal vnewvalue As String)
    If Not bCargaConexion Then
        'cSEGURIDAD = "Provider=sqloledb;Server=Server02;Database=Seguridad;UID=sa;pwd=;"
        'cSEGURIDAD = "Provider=sqloledb;Server=HIALPESA1;Database=SEGURIDAD;Integrated Security=SSPI;"
        'cSEGURIDAD = "Provider=sqloledb;Server=SERVIDOR;Database=Seguridad;UID=sa;pwd=;"
        'cSEGURIDAD = "Provider=sqloledb;Server=RGSSERVER01;Database=Seguridad_lIVES;UID=sa;pwd=;"
        'Set B_db = Nothing
        'B_db.Open cSEGURIDAD
    End If
End Sub

Function FixNulos2(wtexto As Variant, wTipo As Integer)
   If IsNull(wtexto) Or Len(Trim(wtexto)) = 0 Then
      Select Case wTipo
        Case 2, 3, 4, 5
           wtexto = 0
        Case 7
           wtexto = Empty '(" Empty 'Format$("", "mm/dd/yyyy")
        Case 8
           wtexto = ""
        Case 11
           wtexto = False
      End Select
   End If
   FixNulos2 = wtexto
End Function


Public Function SetData(ByVal sData As Variant, Optional iMaxLen As Integer) As String
    Dim iLen As String
    sData = FixNulos(sData, vbString)
    If IsMissing(iMaxLen) Then
        SetData = sData
    Else
        iLen = Len(sData)
            
        If iLen <= iMaxLen Then
            SetData = RPad(sData, iMaxLen)
        Else
            SetData = Mid(sData, 1, iMaxLen)
        End If
    End If
End Function
Public Function UnloadForm(ByRef forma As Form)
    Dim oControl As Control
    For Each oControl In forma.Controls
'        If TypeOf oControl Is TreeFlexGrid.TreeGrid Then
'            If Not oControl.RefObject Is Nothing Then
'                Set oControl.RefObject = Nothing
'            End If
'            oControl.Term
'
'        End If
'        If TypeOf oControl Is ActionsButton Then
'            oControl.Term
'        End If
    Next
End Function


Function GetCommandLine(Optional MaxArgs)
    'Declare variables.
    Dim Argarray()
    
    Dim c, cmdLine, CmdLnLen, InArg, i, NumArgs
    'See if MaxArgs was provided.
    If IsMissing(MaxArgs) Then MaxArgs = 10
    'Make array of the correct size.
    ReDim Argarray(MaxArgs)
    NumArgs = 0: InArg = False
    'Get command line arguments.
    cmdLine = Command()
    CmdLnLen = Len(cmdLine)
    'Go thru command line one character
    'at a time.
    For i = 1 To CmdLnLen
        c = Mid(cmdLine, i, 1)

        'Test for space or tab.
        If (c <> " " And c <> vbTab) Then
            'Neither space nor tab.
            'Test if already in argument.
            If Not InArg Then
            'New argument begins.
            'Test for too many arguments.
                If NumArgs = MaxArgs Then Exit For
                NumArgs = NumArgs + 1
                InArg = True
            End If
            'Concatenate character to current argument.
            Argarray(NumArgs) = Argarray(NumArgs) & c
        Else
            'Found a space or tab.

            'Set InArg flag to False.
            InArg = False
        End If
    Next i
    'Resize array just enough to hold arguments.
    ReDim Preserve Argarray(NumArgs)
    'Return Array in Function name.
    GetCommandLine = Argarray()
End Function

Public Function NetDate() As Date
Shell "NET TIME \\SERVERNT /SET /YES", vbHide

NetDate = Now
End Function

Public Sub MailingFile2(ByRef SendFile As String, ParamArray Recipients() As Variant)

    Dim obj As Object
    Dim omail As Object
    Dim i As Integer
    
    Set obj = CreateObject("Outlook.Application")
    Set omail = obj.CreateItem(0)
    omail.Subject = " "
    If Not IsEmpty(Recipients) Then
        For i = 0 To UBound(Recipients)
            omail.Recipients.Add (Recipients(i))
        Next
    End If
    omail.Attachments.Add (SendFile)
    omail.Display
    
    Set omail = Nothing
    Set obj = Nothing
End Sub

Public Function Mapi_SendMail(sFileName As String, ParamArray Recipients() As Variant)
    Dim oForm As Object
    Dim sRecipients As String
    'Set oForm = New frmSendMail
    Load oForm
    If Not oForm.bError Then
        oForm.FileName = sFileName
        oForm.Recipients = Recipients
        oForm.MAPIMessages1.MsgSubject = "" 'sSubject
        oForm.Load2
    End If
    Unload oForm
    Set oForm = Nothing
End Function


Public Sub MailingFile(ByRef SendFile As String, ParamArray Recipients() As Variant)
On Error GoTo hand
    Dim obj As Object
    Dim omail As Object
    Dim i As Integer
    
    Set obj = CreateObject("Outlook.Application")
    Set omail = obj.CreateItem(0)
    omail.Subject = " "
    If Not IsEmpty(Recipients) Then
        For i = 0 To UBound(Recipients)
            omail.Recipients.Add (Recipients(i))
        Next
    End If
    omail.Attachments.Add (SendFile)
    omail.Display
    
    Set omail = Nothing
    Set obj = Nothing
Exit Sub
hand:
ErrorHandler Err, "MailingFile"
End Sub
Public Sub MailingFileP(ByRef SendFile As String, ParamArray Recipients() As Variant)

    Dim obj As Object
    Dim omail As Object
    Dim i As Integer
    
    Set obj = CreateObject("Outlook.Application")
    Set omail = obj.CreateItem(0)
    omail.Subject = "Items Stock Criticos"

    If Not IsEmpty(Recipients) Then
        For i = 0 To UBound(Recipients)
            omail.Recipients.Add (Recipients(i))
        Next
    End If
    omail.Attachments.Add (SendFile)
    omail.Send
    Set omail = Nothing
    Set obj = Nothing
End Sub

Public Function SystemDirectory() As String
    Dim KeyName$
    Dim keylen&
    Dim iNull
            
    keylen& = 2000
    KeyName$ = String$(keylen, 0)
    
    GetSystemDirectory KeyName$, keylen&
    
    iNull = InStr(KeyName, Chr(0))
    SystemDirectory = Mid(KeyName$, 1, iNull - 1) + "\"
    'GetcomputerName keyname$, keylen&
End Function

'Public Sub RBSToExcel(ByRef rbsData As RBS.clsRecordSet)
'On Error Resume Next
'    Dim i As Integer
'    Dim sTitle As String
'    Dim irow As Long
'    Dim iRowAll As Long
'    Dim iColAll As Long
'    Dim iColumn As Long
'    Dim iCharColumn As Long
'
'    Dim sRange As String
'    Dim oExcel As Object
'    If Not IsEmpty(rbsData.Buffer) Then
'        Set oExcel = CreateObject("Excel.Application") ' New Excel.Application
'
'        oExcel.Workbooks.Add
'        oExcel.Sheets(1).Name = "AllData"
'
'        iCharColumn = 64
'        iColumn = 1
'        For iColAll = 1 To rbsData.Count
'            With oExcel
'             sRange = Trim(Str(iColumn))
'             .Sheets("AllData").Range(Chr(iCharColumn + iColAll) & sRange) = "" & rbsData(iColAll).Name
'            End With
'        Next
'        iColumn = 1
'        For iRowAll = 0 To rbsData.RecordCount - 1 ' .Rows - 1
'            iCharColumn = 64
'            iColumn = iColumn + 1
'            For iColAll = 1 To rbsData.Count
'                With oExcel
'                 sRange = Trim(Str(iColumn))
'                 .Sheets("AllData").Range(Chr(iCharColumn + iColAll) & sRange) = "" & rbsData(iColAll).Value
'                End With
'            Next
'            rbsData.MoveNext
'        Next iRowAll
'        oExcel.Visible = True
'        Set oExcel = Nothing
'    Else
'        'Mensaje kMSG_INF_DATA_NOTFOUND
'    End If
'End Sub


Public Function ToUpper(KeyAscii As Integer) As String

    ToUpper = Asc(UCase(Chr(KeyAscii)))
End Function

Public Function RestoreRowSSDBGrid(ByRef grid As Object, ByVal irow As Variant, Optional ByVal iRows As Variant)
    If IsMissing(iRows) Then
        iRows = grid.Rows
    End If
    If grid.Rows = iRows Then
        grid.Bookmark = irow
    Else
        grid.Bookmark = 0
        grid.FirstRow = 0
    End If
    
    
End Function



'Public Sub RBSToSSDBGrid(ByRef oData As Object, ByRef pBuff As Variant, ByRef ssDBGrid As Object)  'As SSDataWidgets_B.ssDbGrid)
'On Error Resume Next
'Dim rsBuff As RBS.clsRecordSet
'Dim iContador As Long
'Dim nCols As Integer
'Dim iVerif As Integer
'Dim temp As String
'Dim NVEZ As Boolean
'Dim X%
'Dim total1 As Long
'Dim Y%
'Dim i As Long
'Dim ic As Long
'
' ssDBGrid.FieldSeparator = "~"
' Set rsBuff = New RBS.clsRecordSet
' Set rsBuff.refObject = oData
'
' rsBuff.Buffer = pBuff
' ssDBGrid.Redraw = False
' nCols = rsBuff.Count
'
' ic = ssDBGrid.Cols
' If ssDBGrid.Cols < nCols Then
'    For i = nCols To ic + 1 Step -1
'       ssDBGrid.Columns.Add ssDBGrid.Cols    ' "Column" & i, 500, False, Nothing, "Column" & i
'       ssDBGrid.Columns(ssDBGrid.Cols - 1).Name = rsBuff(ssDBGrid.Cols).Name
'       ssDBGrid.Columns(ssDBGrid.Cols - 1).Caption = rsBuff(ssDBGrid.Cols).Name
'    Next i
' End If
'
' For Y = 0 To ssDBGrid.Cols - 1
'   If ssDBGrid.Columns(Y).DataType = 5 Or ssDBGrid.Columns(Y).DataType = 6 Or ssDBGrid.Columns(Y).DataType = 9 Then
'      ssDBGrid.Columns(Y).TagVariant = 0
'   End If
' Next
'
' NVEZ = True
'
'
' X = 0
' Do While Not rsBuff.EOF
'   temp = ""
'   For iContador = 0 To nCols - 1
'      If NVEZ Then
''        If Mid(ssDBGrid.Columns(iContador).Caption, 1, 1) = "*" Then
''            ssDBGrid.Columns(iContador).Caption = oColeccion(rsBuff(iContador + 1).Name).Description ' .DescripCorta
''
''            Select Case oColeccion(rsBuff(iContador + 1).Name).TypeField
''            Case "Alfabético/Alfanumérico"
''                ssDBGrid.Columns(iContador).DataType = 8
''            Case "Decimal/Moneda"
''                ssDBGrid.Columns(iContador).DataType = 5
''            Case "Fecha"
''                ssDBGrid.Columns(iContador).DataType = 7
''            End Select
''        End If
'      End If
'      ssDBGrid.Columns(iContador).Locked = True
'      ssDBGrid.Columns(iContador).CaptionAlignment = 0 'ssColCapAlignLeftJustify
'      ssDBGrid.Columns(iContador).Style = 4 'ssStyleButton
'      temp = temp & FixNulos(rsBuff(iContador + 1), vbString)
'      If iContador < nCols - 1 Then
'         temp = temp & "~"
'      End If
'
'      If iContador >= FixNulos(ssDBGrid.TagVariant, vbLong) Then
'            ssDBGrid.Columns(iContador).DataType = 5
'            ssDBGrid.Columns(iContador).Alignment = 1
'      End If
'
'      'ssDbgrid.Columns(iContador).DataType = 5
'      If ssDBGrid.Columns(iContador).DataType = 5 Or ssDBGrid.Columns(iContador).DataType = 6 Or ssDBGrid.Columns(iContador).DataType = 9 Or iContador > FixNulos(ssDBGrid.TagVariant, vbLong) Then
'        If Val(FixNulos(rsBuff(iContador + 1), vbDouble)) > 0 Then
'            ssDBGrid.Columns(iContador).TagVariant = Val(ssDBGrid.Columns(iContador).TagVariant) + FixNulos(rsBuff(iContador + 1), vbDouble)
'        End If
'      End If
'   Next
'   NVEZ = False
'   ssDBGrid.AddItem temp
'  rsBuff.MoveNext
'  X = X + 1
' Loop
' ssDBGrid.AllowDragDrop = True
' ssDBGrid.RowHeight = 300 ' SSDBGrid.RowHeight * 1.25
' ssDBGrid.Refresh
'
' ssDBGrid.Redraw = True
' Set rsBuff.refObject = Nothing
' Set rsBuff = Nothing
'
'End Sub
'
'Public Sub RBSToSSDBGridOC(ByRef oData As Object, ByRef ssDBGrid As Object)  'As SSDataWidgets_B.ssDbGrid)
'On Error Resume Next
'Dim rsBuff As RBS.clsRecordSet
'Dim iContador As Long
'Dim nCols As Integer
'Dim iVerif As Integer
'Dim temp As String
'Dim NVEZ As Boolean
'Dim X%
'Dim total1 As Long
'Dim Y%
'Dim i As Long
'Dim ic As Long
'
' ssDBGrid.FieldSeparator = "~"
' Set rsBuff = New RBS.clsRecordSet
' Set rsBuff.refObject = oData
'
' 'rsBuff.Buffer = pBuff
' ssDBGrid.Redraw = False
' nCols = rsBuff.Count
'
' ic = ssDBGrid.Cols
'
' If ssDBGrid.Cols < nCols Then
'    For i = nCols To ic + 1 Step -1
'       ssDBGrid.Columns.Add ssDBGrid.Cols    ' "Column" & i, 500, False, Nothing, "Column" & i
'       ssDBGrid.Columns(ssDBGrid.Cols - 1).Name = rsBuff(ssDBGrid.Cols).Name
'       ssDBGrid.Columns(ssDBGrid.Cols - 1).Caption = rsBuff(ssDBGrid.Cols).Name
'    Next i
' End If
'
' For Y = 0 To ssDBGrid.Cols - 1
'   If ssDBGrid.Columns(Y).DataType = 5 Or ssDBGrid.Columns(Y).DataType = 6 Or ssDBGrid.Columns(Y).DataType = 9 Then
'      ssDBGrid.Columns(Y).TagVariant = 0
'   End If
' Next
'
' NVEZ = True
'
'
' X = 0
' Do While Not rsBuff.EOF
'   temp = ""
'   For iContador = 0 To nCols - 1
'      If NVEZ Then
''        If Mid(ssDBGrid.Columns(iContador).Caption, 1, 1) = "*" Then
''            ssDBGrid.Columns(iContador).Caption = oColeccion(rsBuff(iContador + 1).Name).Description ' .DescripCorta
''
''            Select Case oColeccion(rsBuff(iContador + 1).Name).TypeField
''            Case "Alfabético/Alfanumérico"
''                ssDBGrid.Columns(iContador).DataType = 8
''            Case "Decimal/Moneda"
''                ssDBGrid.Columns(iContador).DataType = 5
''            Case "Fecha"
''                ssDBGrid.Columns(iContador).DataType = 7
''            End Select
''        End If
'      End If
'      ssDBGrid.Columns(iContador).Locked = True
'      ssDBGrid.Columns(iContador).CaptionAlignment = 0 'ssColCapAlignLeftJustify
'      ssDBGrid.Columns(iContador).Style = 4 'ssStyleButton
'      temp = temp & FixNulos(rsBuff(iContador + 1), vbString)
'      If iContador < nCols - 1 Then
'         temp = temp & "~"
'      End If
'
'      If iContador >= FixNulos(ssDBGrid.TagVariant, vbLong) Then
'            ssDBGrid.Columns(iContador).DataType = 5
'            ssDBGrid.Columns(iContador).Alignment = 1
'      End If
'
'      'ssDbgrid.Columns(iContador).DataType = 5
'      If ssDBGrid.Columns(iContador).DataType = 5 Or ssDBGrid.Columns(iContador).DataType = 6 Or ssDBGrid.Columns(iContador).DataType = 9 Or iContador > FixNulos(ssDBGrid.TagVariant, vbLong) Then
'        If Val(FixNulos(rsBuff(iContador + 1), vbDouble)) > 0 Then
'            ssDBGrid.Columns(iContador).TagVariant = Val(FixNulos(ssDBGrid.Columns(iContador).TagVariant, vbDouble)) + Val(FixNulos(rsBuff(iContador + 1), vbDouble))
'        End If
'      End If
'   Next
'   NVEZ = False
'   ssDBGrid.AddItem temp
'  rsBuff.MoveNext
'  X = X + 1
' Loop
' ssDBGrid.AllowDragDrop = True
' ssDBGrid.RowHeight = 300 ' SSDBGrid.RowHeight * 1.25
' ssDBGrid.Refresh
'
' ssDBGrid.Redraw = True
' Set rsBuff.refObject = Nothing
' Set rsBuff = Nothing
'
'End Sub

Public Sub ADODBToSSDBGrid(ByVal rsBuff As ADODB.Recordset, ByRef ssDBGrid As Object)  'As SSDataWidgets_B.ssDbGrid)
On Error Resume Next
Dim iContador As Long
Dim nCols As Integer
Dim iVerif As Integer
Dim temp As String
Dim NVEZ As Boolean
Dim x%
Dim total1 As Long
Dim y%
Dim i As Long
Dim ic As Long
 
 ssDBGrid.FieldSeparator = "~"
 'Set rsBuff = New RBS.clsRecordSet
 'Set rsBuff.refObject = oData

 'rsBuff.Buffer = pBuff
 ssDBGrid.Redraw = False
 
 'nCols = RsBuff.Count
 nCols = rsBuff.Fields.Count

' ic = ssDBGrid.Cols
' If ssDBGrid.Cols < nCols Then
'    For i = nCols To ic + 1 Step -1
'       ssDBGrid.Columns.Add ssDBGrid.Cols    ' "Column" & i, 500, False, Nothing, "Column" & i
'       ssDBGrid.Columns(ssDBGrid.Cols - 1).Name = rsBuff(ssDBGrid.Cols).Name
'       ssDBGrid.Columns(ssDBGrid.Cols - 1).Caption = rsBuff(ssDBGrid.Cols).Name
'    Next i
' End If
'
' For y = 0 To ssDBGrid.Cols - 1
'   If ssDBGrid.Columns(y).DataType = 5 Or ssDBGrid.Columns(y).DataType = 6 Or ssDBGrid.Columns(y).DataType = 9 Then
'      ssDBGrid.Columns(y).TagVariant = 0
'   End If
' Next

 NVEZ = True


 x = 0
 Do While Not rsBuff.EOF
   temp = ""
   For iContador = 0 To nCols - 1
      ssDBGrid.Columns(iContador).Locked = True
      ssDBGrid.Columns(iContador).CaptionAlignment = 0 'ssColCapAlignLeftJustify
      ssDBGrid.Columns(iContador).Style = 4 'ssStyleButton
      temp = temp & FixNulos(rsBuff(iContador).Value, vbString)
      If iContador < nCols - 1 Then
         temp = temp & "~"
      End If

      If iContador >= FixNulos(ssDBGrid.TagVariant, vbLong) Then
            ssDBGrid.Columns(iContador).DataType = 5
            ssDBGrid.Columns(iContador).Alignment = 1
      End If

      'ssDbgrid.Columns(iContador).DataType = 5
      If ssDBGrid.Columns(iContador).DataType = 5 Or ssDBGrid.Columns(iContador).DataType = 6 Or ssDBGrid.Columns(iContador).DataType = 9 Or iContador > FixNulos(ssDBGrid.TagVariant, vbLong) Then
        If Val(FixNulos(rsBuff(iContador).Value, vbDouble)) > 0 Then
            ssDBGrid.Columns(iContador).TagVariant = Val(ssDBGrid.Columns(iContador).TagVariant) + FixNulos(rsBuff(iContador).Value, vbDouble)
        End If
      End If
   Next
   NVEZ = False
   ssDBGrid.AddItem temp
  rsBuff.MoveNext
  x = x + 1
 Loop
 ssDBGrid.AllowDragDrop = True
 ssDBGrid.RowHeight = 300 ' SSDBGrid.RowHeight * 1.25
 ssDBGrid.Refresh

 ssDBGrid.Redraw = True
 'RsBuff.Close
 'Set RsBuff = Nothing

End Sub

Public Sub ADODBToSSDBGridOC(ByVal rsBuff As ADODB.Recordset, ByRef ssDBGrid As Object)  'As SSDataWidgets_B.ssDbGrid)
On Error Resume Next
Dim iContador As Long
Dim nCols As Integer
Dim iVerif As Integer
Dim temp As String
Dim NVEZ As Boolean
Dim x%
Dim total1 As Long
Dim y%
Dim i As Long
Dim ic As Long
 
 ssDBGrid.FieldSeparator = "~"
 ssDBGrid.Redraw = False
 nCols = rsBuff.Fields.Count

 NVEZ = True


 x = 0
 Do While Not rsBuff.EOF
   temp = ""
   For iContador = 0 To nCols - 1
      'ssDBGrid.Columns(iContador).Locked = True
      'ssDBGrid.Columns(iContador).CaptionAlignment = 0 'ssColCapAlignLeftJustify
      'ssDBGrid.Columns(iContador).Style = 4 'ssStyleButton
      temp = temp & FixNulos(rsBuff(iContador).Value, vbString)
      If iContador < nCols - 1 Then
         temp = temp & "~"
      End If

      'If iContador >= FixNulos(ssDBGrid.TagVariant, vbLong) Then
      '      ssDBGrid.Columns(iContador).DataType = 5
      '      ssDBGrid.Columns(iContador).Alignment = 1
      'End If

      'ssDbgrid.Columns(iContador).DataType = 5
      'If ssDBGrid.Columns(iContador).DataType = 5 Or ssDBGrid.Columns(iContador).DataType = 6 Or ssDBGrid.Columns(iContador).DataType = 9 Or iContador > FixNulos(ssDBGrid.TagVariant, vbLong) Then
      '  If Val(FixNulos(RsBuff(iContador).Value, vbDouble)) > 0 Then
      '      ssDBGrid.Columns(iContador).TagVariant = Val(ssDBGrid.Columns(iContador).TagVariant) + FixNulos(RsBuff(iContador).Value, vbDouble)
      '  End If
      'End If
   Next
   NVEZ = False
   ssDBGrid.AddItem temp
  rsBuff.MoveNext
  x = x + 1
  
  
 Loop
 
 ssDBGrid.AllowDragDrop = True
 ssDBGrid.RowHeight = 300 ' SSDBGrid.RowHeight * 1.25
 ssDBGrid.Refresh

 ssDBGrid.Redraw = True
 'RsBuff.Close
 'Set RsBuff = Nothing

End Sub

Public Sub SSDBGridTOTALES(ByRef ssDBGrid As Object)  'SSDataWidgets_B.SSDBGrid)
On Error Resume Next
Dim iContador As Long
Dim temp As String
Dim x%
Dim y%


 ssDBGrid.Redraw = False
 temp = ""
 For y = 0 To ssDBGrid.Cols - 1
    temp = temp & FixNulos(ssDBGrid.Columns(y).TagVariant, vbString)
    If y < ssDBGrid.Cols - 1 Then
       temp = temp & "~"
    End If
 Next
 ssDBGrid.AddItem temp
 ssDBGrid.Refresh

 If ssDBGrid.Rows > 1 Then
  ssDBGrid.Row = 0
 End If

 ssDBGrid.Redraw = True

End Sub


Public Sub SSDBGridSetGrid(ByRef ssDBGrid As Object)
    Dim i As Long
    Dim n As Long
    
    ssDBGrid.Col = 0
    ssDBGrid.SplitterPos = 0
    ssDBGrid.SplitterVisible = False
    ssDBGrid.RemoveAll
    ssDBGrid.Refresh
    ssDBGrid.Redraw = False
    n = ssDBGrid.Cols
    If Not IsEmpty(ssDBGrid.TagVariant) Then
        If n > ssDBGrid.TagVariant Then
            For i = n To ssDBGrid.TagVariant + 1 Step -1
                ssDBGrid.Columns.Remove ssDBGrid.Cols - 1
            Next
        End If
    End If
    ssDBGrid.Redraw = True
    ssDBGrid.Refresh
End Sub


Public Sub SSDBGridSetGrid0(ByRef ssDBGrid As Object)
ssDBGrid.TagVariant = ssDBGrid.Cols
End Sub
Public Function Ancho_Columnas(ByVal fform As Form, ByVal dcontainer As Object, ByVal scadena As String)
Dim xPos As Integer
Dim xPos1 As Integer
Dim i As Integer

xPos = 1
xPos1 = 1
i = 0
Dim A As Integer
 While InStr(xPos1, scadena, ",") > 0
   xPos1 = InStr(xPos, scadena, ",") + 1
   dcontainer.Columns(i).Width = (CInt(Mid(scadena, xPos, xPos1 - xPos - 1)) * 100) + 50
   xPos = xPos1
   i = i + 1
 Wend
End Function
Public Sub DActivaControles(ByVal fform As Form, ByVal TipOpe As Variant, ByVal Scontroles As String)
Dim xEnabled As Boolean
Dim xbackColor As Variant


If TipOpe = "A" Then
xEnabled = True
xbackColor = &H80000005
Else
xEnabled = False
xbackColor = &H8000000B
End If
Dim ctl As Control
 For Each ctl In fform.Controls
  If InStr(UCase(Scontroles), UCase(ctl.Name)) > 0 Then
      If InStr("V/I", TipOpe) > 0 Then
       If TipOpe = "V" Then
         ctl.Visible = True
       Else
         ctl.Visible = False
       End If
      Else
      ctl.Enabled = xEnabled
      If UCase(Mid(ctl.Name, 1, 3)) <> "CMD" Then
      ctl.BackColor = xbackColor
      End If
      End If
  End If
 Next ctl
End Sub
Public Sub Limpia_Campos(ByVal fform As Form, ByVal Scontroles As String)
Dim ctl As Control
 For Each ctl In fform.Controls
  If InStr(UCase(Scontroles), UCase(ctl.Name)) > 0 Then
      ctl.Text = ""
  End If
 Next ctl
End Sub


Public Sub ReCarga_DBCombos(ByVal fform As Form, ByRef rs As ADODB.Recordset)
With fform
.dbcboCategoria.ListField = "NOMBRE"
.dbcboCategoria.BoundColumn = "CODCAT"
.dbcboCategoria.BoundText = rs!Categoria

.dbcboUnidad.ListField = "NOMBRE"
.dbcboUnidad.BoundColumn = "CODUNI"
.dbcboUnidad.BoundText = rs!Unidad
End With
End Sub
Public Function Maximo(ByVal stabla As String, _
ByVal sCampo As String, ByVal scondi As String, ByVal conn As ADODB.Connection, ByVal sTipo As String, ByVal ilargo As Integer)
Dim RS1 As ADODB.Recordset
Dim sQuery As String
Dim A As Variant
Dim B As Variant

Set RS1 = New ADODB.Recordset

RS1.ActiveConnection = cn
RS1.CursorType = adOpenStatic
If scondi = "" Then
 scondi = "1<2"
End If
If sTipo = "S" Then
    sQuery = "select len(" & sCampo & ")" & ",max(" & sCampo & ") from " & stabla & " where " & scondi & " group by len(" & sCampo & ")"
    RS1.Open sQuery
    If Not RS1.EOF Then
    A = RS1(1) + 1
    B = RS1(0)
    A = Ceros(A, B, "0")
    Else
    A = Ceros("1", ilargo, "0")
    End If
Else
    sQuery = "select max(" & sCampo & ") from " & stabla & " where " & scondi
    RS1.Open sQuery
    A = RS1(1)
    If IsNull(A) Then
    A = 1
    End If
End If
Maximo = A
Set RS1 = Nothing
End Function
Public Function Ceros(ByVal scadena As String, ByVal iLen As Integer, ByVal schar As String)
Dim i As Long
Ceros = scadena
If iLen < 2 Then Exit Function
For i = 1 To iLen - 1
Ceros = schar & Ceros
Next i
End Function

Public Function Maximo1(ByVal stabla As String, _
ByVal sCampo As String, ByVal scondi As String, ByVal conn As ADODB.Connection, ByVal scampo1 As String, ByVal ilargo As Integer)
Dim RS1 As ADODB.Recordset
Dim sQuery As String
Dim A As String
Dim B As String
Dim c As String

Set RS1 = New ADODB.Recordset
RS1.ActiveConnection = cn
RS1.CursorType = adOpenStatic
If scondi = "" Then
scondi = "1<2"
End If
sQuery = "select  max(" & scampo1 & "),max(" & sCampo & ") from " & stabla & " where " & scondi
RS1.Open sQuery
    A = LTrim(RTrim(RS1(0)))
    B = ilargo - Len(A)
    c = LTrim(RTrim(Str(RS1(1) + 1)))
    If IsNull(A) Then
    A = A & Ceros("1", ilargo, "0")
    Else
    A = A & LTrim(RTrim(Ceros(c, B, "0")))
    End If
Maximo1 = A
Set RS1 = Nothing
End Function
Public Sub Carga_Categorias(ByVal fform As Form, ByVal Datag As Object, ByRef rs As ADODB.Recordset)
Dim sQuery As String
sQuery = "SELECT COD_MOTATR AS CODIGO,DES_MOTATR AS DESCRIPCION FROM TG_MOTATR"
'Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.ActiveConnection = cn
rs.CursorType = adOpenStatic
rs.Open sQuery
With fform
Set Datag.DataSource = rs
Set .txtIdCategoria.DataSource = rs
.txtIdCategoria.DataField = "CODIGO"
Set .txtNombre.DataSource = rs
.txtNombre.DataField = "DESCRIPCION"
End With
'Set rs = Nothing
End Sub

 


Function StrZero(nDato As Variant, nZeros As Integer)
   Dim wdato As String, wAncho As Integer, wDatoOk As String
   Dim tdato As Variant
   Dim i As Integer
   If TypeName(nDato) = "String" Then
    If nDato = "" Then
     StrZero = ""
     Exit Function
    Else
     tdato = Val(nDato)
    End If
   Else
    tdato = nDato
   End If
   If IsNumeric(tdato) Then
    wdato = Trim(Str(tdato))
   Else
    wdato = Trim(tdato)
   End If
   wAncho = Len(wdato)
   If wAncho < nZeros Then
      For i = 1 To nZeros - wAncho
      wDatoOk = wDatoOk + "0"
      Next i
      wDatoOk = wDatoOk + wdato
   Else
      wDatoOk = wdato
   End If
   StrZero = wDatoOk
End Function

'Public Sub errores(sCodigo As Long)
'Dim oCode As CodeMsg
'Dim oMessage As clsMessages
'Dim aMess(4) As Variant
'Dim sMess As String
'Dim iPos As Integer
'
'    Select Case sCodigo
'        Case "9999"
'            oCode = kMESSAGE_ERR_CODIGO_YA_REGISTRADO
'            Set oMessage = New clsMessages
'            oMessage.Codigo = oCode
'            Call LoadMessage(aMess, oCode)
'            Call oMessage.ShowMesage(iLanguage)
'            'Aviso "El Código ya ha sido registrado.  ", 1
'
''        Case -2147217900, -2147211505
''            oCode = kMSG_ERR_REGISTRO_TIENE_TRANSAC_RELACIONADAS
''            Set omessage = New clsMessages
''            omessage.Codigo = oCode
''            Call LoadMessage(amess, oCode)
''            Call omessage.ShowMesage(iLanguage)
'
'            'Aviso "No se puede efectuar la operación debido a que el registro ha sido asignado a otras Tablas", 1
'        Case Else
'            sMess = Err.Description
'            iPos = InStr(1, sMess, "SERVER]", 1)
'            If iPos > 0 Then
'                sMess = Mid(sMess, iPos + 7)
'            End If
'            oCode = kMESSAGE_ERR_HA_OCURRIDO_IMPREVISTO
'            Set oMessage = New clsMessages
'            oMessage.Codigo = oCode
'            'oMessage.AddText = Chr(13) & " El mensaje de Error es : " & Err.Number
'            oMessage.OptionalText = Chr(13) & sMess   ' Err.Description
'            Call LoadMessage(aMess, oCode)
'            Call oMessage.ShowMesage(iLanguage)
'
'            'Aviso "Ha ocurrido un imprevisto !!!  " & Chr(13) & _
'            'Chr(13) & "El mensaje de Error es : " & Err.Description & _
'            'Chr(13) & "El Nro. de Error es : " & Err.Number, 1
'    End Select
'
'Set oMessage = Nothing
'End Sub



Public Sub LoadMessage(ByRef aMess As Variant, ByVal iIndex As Integer)
aMess(0) = aMessage(iIndex).Tipo
aMess(1) = aMessage(iIndex).Code
If iLanguage = 1 Then
        aMess(2) = aMessage(iIndex).Description
    Else
        aMess(2) = aMessage(iIndex).Description
    End If
aMess(3) = aMessage(iIndex).HelpID
aMess(4) = aMessage(iIndex).Tag
End Sub






'Public Function get_botones1(ByVal f As Form, ByVal Vcod_perfil As Variant, ByVal vcod_empresa As Variant, ByVal fname As Variant)
'Dim RS1 As ADODB.Recordset
'Set RS1 = New ADODB.Recordset
'Dim sQuery As String
'sQuery = "Sp_funciones3 '" & Vcod_perfil & "','" & vcod_empresa & "','" & fname & "'"
'RS1.ActiveConnection = cSEGURIDAD
'RS1.CursorType = adOpenStatic
'RS1.Open sQuery
'Dim Scad As String
'Dim ICONT As Integer
'If Not (RS1.BOF And RS1.EOF) Then
'    'For j = 1 To rs1.RecordCount
'           ICONT = 1
'           While Not RS1.EOF
'            If ICONT = 1 Then
'                Scad = LTrim(RTrim(RS1!nom_corto))
'            Else
'                Scad = Scad + "/" + LTrim(RTrim(RS1!nom_corto))
'            End If
'            RS1.MoveNext
'            ICONT = ICONT + 1
'           Wend
'         'Boton_Enabled rs1!nom_corto, f
'End If
'get_botones1 = Scad
'End Function
Public Sub IdiomaEtiquetas(ByVal oForm As Object)
On Error GoTo hand
Dim ctl As Control
iLanguage = CInt(GetSetting("Visuales", "Settings", "Language", "1"))
If iLanguage <> "1" Then
  oForm.Caption = oForm.Tag
End If
'For Each ctl In oForm.Controls
'    If Not TypeOf ctl Is TextBox And Not TypeOf ctl Is FunctionsButtons.FunctButt _
'     And Not TypeOf ctl Is Mantenimientos.MantFunc And Not TypeOf ctl Is ComboBox _
'     And Not TypeOf ctl Is DataCombo _
'     And Not TypeOf ctl Is DTPicker And Not TypeOf ctl Is MaskEdBox And Not TypeOf ctl Is LinkLabel Then
'        If iLanguage <> "1" Then
'            ctl.Caption = ctl.Tag
'        End If
'    Else
'        If TypeOf ctl Is FunctionsButtons.FunctButt _
'            Or TypeOf ctl Is Mantenimientos.MantFunc Then
'            ctl.Language = iLanguage
'        End If
'    End If
'Next ctl
'Exit Sub
hand:
ErrorHandler Err, "IdiomaEtiquetas"
End Sub
'Public Sub IdiomaEtiquetas1(ByVal oForm As Object)
'Dim ctl As Control
''LoadConnectEmpresa ""
'If iLanguage <> "1" Then
'  oForm.Caption = oForm.Tag
'End If
'For Each ctl In oForm.Controls
'    If Not TypeOf ctl Is TextBox And Not TypeOf ctl Is FunctionsButtons.FunctButt _
'     And Not TypeOf ctl Is Mantenimientos.MantFunc And Not TypeOf ctl Is ComboBox _
'      And Not TypeOf ctl Is DataCombo And Not TypeOf ctl Is Image Then
'        If iLanguage <> "1" Then
'            ctl.Caption = ctl.Tag
'        End If
'    Else
'        If TypeOf ctl Is FunctionsButtons.FunctButt _
'            Or TypeOf ctl Is Mantenimientos.MantFunc Then
'            ctl.Language = iLanguage
'        End If
'    End If
'Next ctl
'End Sub

Sub Centrar_form(ByRef Formulario As Form)
    Formulario.Left = (Screen.Width - Formulario.Width) / 2
    Formulario.Top = (6945 - Formulario.Height) / 2
End Sub



Public Sub ComboBoxToComboBox(ByRef lstOrigen As Object, ByRef lstDestino As Object, ByVal iModal As Integer)
'iModal 0 Pasa item actual
'       1 Pasa todos los items
Dim i As Long
Dim j As Long

If iModal = 0 Then
    If lstOrigen.ListIndex <> -1 Then
        lstDestino.AddItem ""
        For i = 0 To 0 ' lstOrigen.ColumnCount - 1
            
            lstDestino.List(lstDestino.ListCount - 1) = lstOrigen.List(lstOrigen.ListIndex)
        Next
        lstOrigen.RemoveItem lstOrigen.ListIndex
    End If
Else
    For j = 0 To lstOrigen.ListCount - 1
        If RTrim(lstOrigen.List(j)) <> "" Then
            lstDestino.AddItem ""
            For i = 0 To 0  ' lstOrigen.ColumnCount - 1
                lstDestino.List(lstDestino.ListCount - 1) = lstOrigen.List(j)
            Next
        End If
    Next
    
    For j = lstOrigen.ListCount - 1 To 0 Step -1
        lstOrigen.RemoveItem j
    Next
End If
End Sub


'Public Function GetRecordset(ByVal Connect As String, ByVal SQL As String) As Object 'ADOR.Recordset
'  On Error GoTo ehGetRecordset
'  Dim objADORs As Object ' New ADODB.RecordSet '
'  Dim objAdoCn As Object ' New ADODB.Connection '
'
'
'  Set objADORs = CreateObject("ADODB.Recordset") 'New ADODB.RecordSet '
'  Set objAdoCn = CreateObject("ADODB.Connection") ' New ADODB.Connection  '
'  objAdoCn.CursorLocation = 3
'  objAdoCn.Open Connect
'  objAdoCn.CommandTimeout = 900
'  objADORs.Open SQL, objAdoCn, 3, 4 ', 4  'adOpenStatic= 3 ,  adLockBatchOptimistic = 4  (orignal)  'cambio desde 24/07/2000 ' 1 adLockReadOnly , ' 4 adCmdStoredProc
'  Set GetRecordset = objADORs
'  Set GetRecordset.ActiveConnection = objAdoCn
'  Set objADORs.ActiveConnection = Nothing
'  objAdoCn.Close
'  Set objAdoCn = Nothing
'
'Exit Function
'ehGetRecordset:
'  Err.Raise Err.Number, Err.Source, Err.Description
'  MsgBox Err.Description
'End Function



Public Function Refresh(ByRef rsData As Object, ByRef vBuffer As Variant) As Variant

Dim n As Integer
Dim i As Integer

If Not rsData Is Nothing Then
 n = rsData.Fields.Count - 1
 ReDim vBuffer(n, iMaxEnumField)
 For i = 0 To n
   vBuffer(i, IName) = rsData.Fields(i).Name
   vBuffer(i, iActualSize) = rsData.Fields(i).ActualSize
   vBuffer(i, iAttributes) = rsData.Fields(i).Attributes
   vBuffer(i, iDefinedSize) = rsData.Fields(i).DefinedSize
   vBuffer(i, iNumericScale) = rsData.Fields(i).NumericScale
   'vbuffer(i, iOriginalValue) = rsData.Fields(i).OriginalValue
   vBuffer(i, iOriginalValue) = rsData.Fields(i).Value
   vBuffer(i, iPrecision) = rsData.Fields(i).Precision
   vBuffer(i, iType) = rsData.Fields(i).Type
   vBuffer(i, iUnderlyingValue) = rsData.RecordCount 'rsData.Fields(i).UnderlyingValue
   vBuffer(i, iValue) = rsData.Fields(i).Value
 Next i
End If
End Function

'Public Function ExecuteSQL(ByVal Connect As String, ByVal SQL As String) As Long
'  'this function executes and SQL string and returns the number of records affected
'  On Error GoTo ehExecuteSQL
'  Dim objAdoCn As Object ' New ADODB.Connection
'
'  Set objAdoCn = CreateObject("ADODB.Connection")    'ADO must be registered locally ' New ADODB.Connection  '
'  objAdoCn.Open Connect                 'open connection
'  objAdoCn.CommandTimeout = 900
'
'  objAdoCn.Execute SQL, ExecuteSQL, 128  'recordsetAffected is returned
'  objAdoCn.Close
'  Set objAdoCn = Nothing
'
'Exit Function
'ehExecuteSQL:
' 'MsgBox Err.Description
'  'if transactions is not committed, it will be rolled back
'  ExecuteSQL = -2                         '-2 indicates error condition
'  Err.Raise Err.Number, "ExecuteSQL", Err.Description
'End Function



'Public Function VBsprintf(ByRef InString As String, ParamArray aInValues()) As String
'Dim OutString As String
'Dim ThisChar As String
'Dim IndexString As Integer
'Dim IndexValues As Integer
'Dim iNotchar As Integer
'Dim vValor As Variant
'Dim strCadena As String
'
'OutString = ""
'IndexValues = 0
'
'
'For IndexString = 1 To Len(InString)
' ThisChar = Mid(InString, IndexString, 1)
'
'
'' If Asc(ThisChar) = 39 Then
''    MsgBox "llego "
'' End If
' If ThisChar <> "$" Then
'    OutString = OutString & ThisChar
' Else
'   If VarType(aInValues(IndexValues)) = vbString Then
'        vValor = aInValues(IndexValues)
'        If Len(vValor) >= 2 Then
'            If Mid(vValor, 1, 1) <> Chr(39) Then
'                vValor = NotChar(vValor)
'            End If
'           '09/02/2000 2:08 pm
'           strCadena = Mid(vValor, 2, Len(vValor) - 2)
'           If InStr(strCadena, Chr(34)) Or InStr(strCadena, Chr(39)) Then
'              strCadena = NotChar(strCadena)
'              vValor = Chr(39) & strCadena & Chr(39)
'           End If
'        End If
'   Else
'        vValor = CStr(aInValues(IndexValues))
'        vValor = NotChar(vValor)
'   End If
'
'   OutString = OutString + vValor
'   IndexValues = IndexValues + 1
' End If
'Next
'
'VBsprintf = OutString
'
'End Function



Private Function NotChar(ByVal vValor As String) As String
Dim i As Integer
Dim sReturn As String

If InStr(vValor, Chr(34)) Or InStr(vValor, Chr(39)) Then
    For i = 1 To Len(vValor)
        If Asc(Mid(vValor, i, 1)) <> 39 And Asc(Mid(vValor, i, 1)) <> 34 Then
            sReturn = sReturn + Mid(vValor, i, 1)
        End If
    Next
Else
   sReturn = vValor
End If
NotChar = sReturn
End Function

Public Sub Mensaje(ByVal oCodeMsg As CodeMsg)
Dim aMess(4)
Dim amensaje As clsMessages
Set amensaje = New clsMessages

amensaje.Codigo = oCodeMsg
LoadMessage aMess, amensaje.Codigo
amensaje.ShowMesage (iLanguage)

End Sub

Public Sub BuscarComboD(MyCombo As Object, MyKey)
    On Error Resume Next
    MyCombo.ListIndex = -1
    If MyCombo.ListCount > 0 Then
        If RTrim(MyKey) <> "" Then
            MyCombo.Value = MyKey
        End If
    End If
End Sub


Public Sub ComboBoxToComboBox1(oSource As Object, oTarget As Object, Optional bAll As Boolean = False)
Dim i As Integer
Dim j As Integer
Dim ix As Integer
Dim iRows As Integer
Dim iCols As Integer

iRows = oSource.ListCount - 1
iCols = oSource.ColumnCount - 1
If oTarget.ColumnCount <= iCols Then
 oTarget.ColumnCount = iCols + 1
End If
oTarget.ColumnWidths = oSource.ColumnWidths
ix = oTarget.ListCount
'otarget.



For i = 0 To iRows 'To Step -1
 If (oSource.Selected(i) = True) Or (bAll = True) Then
  oTarget.AddItem '""
  For j = 0 To iCols
   'oTarget.Column(j, ix) = oSource.Column(j, i)
   oTarget.Column(j, oTarget.ListCount - 1) = "" & oSource.Column(j, i)
  Next j
  ix = ix + 1
  
 End If
Next i

For i = iRows To 0 Step -1
    If (oSource.Selected(i) = True) Or (bAll = True) Then
        oSource.RemoveItem (i)
    End If
Next

End Sub



Public Function ASearch(avArray As Variant, _
                        vSearchFor As Variant, iIndice As Integer, _
                        Optional base As Variant) As Integer
                        
    ' Control de Parametro opcional
    
    
    Dim iIndex As Integer
    Dim iMaxLen As Integer
    
    ' Valor de retorno si no se encuentra el elemento
    ASearch = -1

    
    iMaxLen = UBound(avArray, 2)
    
    ' Inicio de busqueda del elemento
    For iIndex = 0 To iMaxLen
    
        If avArray(iIndice, iIndex) = vSearchFor Then
        
            ASearch = iIndex
            Exit Function
        
        End If
        
    Next

End Function

Public Function ASearchNew(avArray As Variant, _
                        vSearchFor As Variant, iIndice As Integer, _
                        Optional base As Variant) As Integer
                        
    ' Control de Parametro opcional
    
    
    Dim iIndex As Integer
    Dim iMaxLen As Integer
    
    ' Valor de retorno si no se encuentra el elemento
    ASearchNew = -1

    
    iMaxLen = UBound(avArray, 1)
    
    ' Inicio de busqueda del elemento
    For iIndex = 0 To iMaxLen
    
        If avArray(iIndex, iIndice) = vSearchFor Then
        
            ASearchNew = iIndex
            Exit Function
        
        End If
        
    Next

End Function





'Public Function EjecBatch(Fichero$) As Boolean
'    Dim valor As Long
'    Dim Comienzo As STARTUPINFO
'    Dim Proceso As PROCESS_INFORMATION
'    Comienzo.cb = Len(Comienzo)
'    valor = CreateProcessA(0&, Fichero$, 0&, 0&, 1&, &H20&, 0&, 0&, Comienzo, Proceso)
'    valor = WaitForSingleObject(Proceso.hProcess, -1&)
'    If valor = -1 Then
'        EjecBatch = False
'        MsgBox "El proceso " & Fichero$ & " no ha podido ser lanzado con éxito." & vbCrLf & "Asegúrese que el programa existe o el path es correcto.", 16, "Ejecución Batch"
'    Else
'        valor = CloseHandle(Proceso.hProcess)
'        EjecBatch = True
'    End If
'End Function

Public Function Redondear(dblnToR As Double, Optional intCntDec As Integer) As Double
       Dim dblPot As Double
       Dim dblF As Double
       If dblnToR < 0 Then
          dblF = -0.5
        Else
          dblF = 0.5
       End If
       dblPot = 10 ^ intCntDec
       Redondear = Fix(dblnToR * dblPot * (1 + 1E-16) + dblF) / dblPot
End Function

Public Sub EjecutaOpcionDLL(ByRef objFormDLL As Object, ByVal sNameOpcion As String, perfil As String, empresa As String, ByRef FormMe As Object, ByVal bEjecutaFunctionParent As Boolean)
On Error GoTo EjecutaOpcionMenu
    Dim oFormObjDLL  As Object
    Dim rutexe As String
    Dim nomfor As String
    Dim cod_padre As String
    Dim des_opcion As String
    Dim tDllName As String
    Dim Sopcion As String
    Dim lValDev As Long
    Dim Nivel As Integer
    Dim Tipo As String
    Dim icono As String
    Dim ReadmeDoc As String
    
    On Error GoTo EjecutaOpcionMenu
    Get_Datos_form sNameOpcion, rutexe, nomfor, Nivel, Tipo, icono, cod_padre, des_opcion

    Sopcion = Tipo
    
    tDllName = rutexe
    
    If Sopcion = "C" Or Sopcion = "P" Or Sopcion = "M" Then
                
        Set oFormObjDLL = Nothing
        sDllName = tDllName
        If objFormDLL Is Nothing Then
            Set objFormDLL = CreateObject(sDllName & ".clsForm")
        End If
        
                        
        Set oFormObjDLL = objFormDLL.GetForm(nomfor)
        If Not (oFormObjDLL Is Nothing) Then
            objFormDLL.Cod_Empresa = empresa
            objFormDLL.UserName = vusu
            objFormDLL.Cod_Perfil = vper
            objFormDLL.Rutas = vRuta
            objFormDLL.Cod_Opcion = sNameOpcion
            objFormDLL.ConnectEmpresa = cCONNECT
            objFormDLL.ConnectSeguridad = cSEGURIDAD
            objFormDLL.Language = iLanguage
            objFormDLL.Parent = FormMe
'            Set objFormDLL.Parent = Nothing
            If bEjecutaFunctionParent Then
                FormMe.CargaValores oFormObjDLL
            End If
            
            On Error GoTo EjecutaOpcionMenu
            If Sopcion = "M" Then
                oFormObjDLL.Show
            Else
                oFormObjDLL.Show vbModal
            End If
            
            Set oFormObjDLL = Nothing
        End If
    End If
     Exit Sub
EjecutaOpcionMenu:
    ErrorHandler Err, "EjecutaOpcionMenu"
    Set oFormObjDLL = Nothing
End Sub

Public Function Get_Datos_form(ByVal Sopcion As String, ByRef rutexe As String, ByRef nomfor As String, ByRef Nivel As Integer, ByRef Tipo As String, ByRef icono As String, ByRef cod_padre As String, ByRef des_opcion As String)
    Dim iCount As Integer
    Dim mRs As ADODB.Recordset
    
    sQuery = "SELECT isnull(RUTEXE,''),isnull(nomfor,''),isnull(nivel,0),isnull(tipo,''),isnull(icono,''),isnull(cod_padre,''),isnull(des_opcion,'') FROM SEG_OPCIONES  WHERE COD_OPCION='" & Sopcion & "'"
    Set mRs = New ADODB.Recordset
    mRs.ActiveConnection = conn
    mRs.CursorType = adOpenStatic
    mRs.Open sQuery
    iCount = mRs.RecordCount
    If iCount > 0 Then
       rutexe = mRs(0)
       nomfor = mRs(1)
       Nivel = mRs(2)
       Tipo = mRs(3)
       icono = mRs(4)
       cod_padre = mRs(5)
       des_opcion = mRs(6)
    End If
    Set mRs = Nothing
End Function

Sub Informa(ByVal Mens As String, Optional ByVal amensaje As clsMessages)
If Mens <> "" Then
    Dim rpta As Byte
    rpta = MsgBox(Mens, vbInformation, "Informa")
    Exit Sub
End If
Dim aMess(4)
LoadMessage aMess, amensaje.Codigo
amensaje.ShowMesage (iLanguage)
End Sub
'Public Function ComputerName() As String
'    Dim KeyName$
'    Dim keylen&
'    Dim iNull
'
'    keylen& = 2000
'    KeyName$ = String$(keylen, 0)
'
'    GetcomputerName KeyName$, keylen&
'
'    iNull = InStr(KeyName, Chr(0))
'    ComputerName = Mid(KeyName$, 1, iNull - 1)
'End Function



'Public Function CargarRecordSetDesconectado(ByVal ssql As String, ByVal cConnect As String) As ADODB.Recordset
'Dim rsBD As ADODB.Recordset
'Dim rsGridEx As ADODB.Recordset
'Dim ofield As Object
'Dim oCon As ADODB.Connection
'
'    Set oCon = New ADODB.Connection
'
'    oCon.CursorLocation = adUseClient
'    oCon.Open cConnect
'    oCon.CommandTimeout = 900
'
'    Set rsBD = New ADODB.Recordset
'    Set rsBD.ActiveConnection = oCon
'
'    rsBD.CursorLocation = adUseClient
'    rsBD.CursorType = adOpenStatic
'
'    rsBD.Open ssql
'
'    Set rsGridEx = New ADODB.Recordset
'    rsGridEx.CursorLocation = adUseClient
'    Set rsGridEx.ActiveConnection = Nothing
'
'    For Each ofield In rsBD.Fields
'        rsGridEx.Fields.Append ofield.Name, ofield.Type, ofield.DefinedSize, adFldIsNullable
'        rsGridEx.Fields(ofield.Name).NumericScale = rsBD.Fields(ofield.Name).NumericScale
'        rsGridEx.Fields(ofield.Name).DefinedSize = rsBD.Fields(ofield.Name).DefinedSize
'        rsGridEx.Fields(ofield.Name).Precision = rsBD.Fields(ofield.Name).Precision
'    Next
'    rsGridEx.Open
'
'    If rsBD.RecordCount Then
'        rsBD.MoveFirst
'        Do While Not rsBD.EOF
'            rsGridEx.AddNew
'            For Each ofield In rsBD.Fields
'                rsGridEx.Fields(ofield.Name).Value = FixData(rsBD.Fields(ofield.Name).Value, rsBD.Fields(ofield.Name))
'            Next
'            rsGridEx.Update
'            rsBD.MoveNext
'        Loop
'    End If
'
'    Set CargarRecordSetDesconectado = rsGridEx
'
'End Function

Function FixData(wtexto As Variant, ofield As ADODB.FIELD)
   If IsNull(wtexto) Or Len(Trim(wtexto)) = 0 Then
   
      Select Case ofield.Type
        Case adBigInt, adCurrency, adDecimal, adDouble, adInteger, adNumeric, adSingle
            wtexto = 0
        Case adBoolean
            wtexto = False
        Case adDate
            wtexto = Empty
        Case adChar, adVarChar
            wtexto = ""
      End Select
   End If
   FixData = wtexto
End Function

'Public Function SetGeneralGridEX(ByRef GridEx As GridEX20.GridEx, ByVal iFixsCols As Integer, ByVal iTipoColorBack As Integer)
'
'    If iFixsCols > 0 Then
'        GridEx.FrozenColumns = iFixsCols
'    End If
'
'    If iTipoColorBack = 1 Then
'        GridEx.BackColor = &H80000018
'        GridEx.BackColorBkg = &H80000018
'        GridEx.GridLines = jgexGLVertical
'        GridEx.GridLineStyle = jgexGLSSmallDots
'    Else
'        GridEx.BackColor = &H80000005
'        GridEx.BackColorBkg = &H80000005
'        GridEx.GridLines = jgexGLBoth
'        GridEx.GridLineStyle = jgexGLSSmallDots
'    End If
'
'End Function

