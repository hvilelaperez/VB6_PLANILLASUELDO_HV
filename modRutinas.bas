Attribute VB_Name = "modRutinas"
Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpbuffer As String, ByVal nSize As Long) As Long
Declare Function GetcomputerName Lib "kernel32" Alias "GetComputerNameA" (ByVal lpbuffer As String, nSize As Long) As Long

Public Const CB_FINDSTRING = &H14C
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long

Private Declare Function CreateProcessA Lib "kernel32" (ByVal lpApplicationName As Long, ByVal lpCommandLine As String, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As Long, lpStartupInfo As STARTUPINFO, lpProcessInformation As PROCESS_INFORMATION) As Long

Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
' Declaracion de API
Declare Function DeleteFile& Lib "kernel32" Alias "DeleteFileA" (ByVal lpFileName As String)

Private Type STARTUPINFO
    cb As Long
    lpReserved As String
    lpDesktop As String
    lpTitle As String
    dwX As Long
    dwY As Long
    dwXSize As Long
    dwYSize As Long
    dwXCountChars As Long
    dwYCountChars As Long
    dwFillAttribute As Long
    dwFlags As Long
    wShowWindow As Integer
    cbReserved2 As Integer
    lpReserved2 As Long
    hStdInput As Long
    hStdOutput As Long
    hStdError As Long
End Type

Private Type PROCESS_INFORMATION
    hProcess As Long
    hThread As Long
    dwProcessID As Long
    dwThreadID As Long
End Type

Public Const Deshabilitado = &H8000000A
Public Const TODOS = "<TODOS>"
'Public Enum TipoRep
'    Observaciones = 1
'End Enum
Public ilin As Double

Public Sub Busca_Opcion(strCampo1 As String, strCampo2 As String, strTabla As String, TxtCod As TextBox, txtDes As TextBox, Opcion As Integer, frmME As Form)

On Error GoTo Fin

Dim rstAux As ADODB.Recordset, strSQL As String

    strSQL = "Select " & strCampo1 & " AS Cod," & strCampo2 & " as Descripcion from " & strTabla

    TxtCod = Trim(TxtCod)
    txtDes = Trim(txtDes)
    Select Case Opcion
    Case 1: strSQL = strSQL & strCampo1 & " like '%" & TxtCod & "%'"
    Case 2: strSQL = strSQL & strCampo2 & " like '%" & txtDes & "%'"
    End Select
    TxtCod = ""
    txtDes = ""
    With frmBusqGeneral
        Set .oPARENT = frmME
        .sQuery = strSQL
        .Cargar_Datos
        
        frmME.Codigo = ""
        Set rstAux = .DGridLista.ADORecordset
        If rstAux.RecordCount > 1 Then
          .Show vbModal
        Else
          frmME.Codigo = ".."
        End If
        
        If frmME.Codigo <> "" And rstAux.RecordCount > 0 Then
            TxtCod = Trim(rstAux!Cod)
            txtDes = Trim(rstAux!Descripcion)
            Select Case Opcion
            Case 1: SendKeys "{TAB}": SendKeys "{TAB}"
            Case 2: SendKeys "{TAB}"
            End Select
        Else
            SendKeys "{TAB}"
        End If
        
    End With
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
Exit Sub
Resume
Fin:
On Error Resume Next
    Unload frmBusqGeneral
    Set frmBusqGeneral = Nothing
    rstAux.Close
    Set rstAux = Nothing
    MsgBox Err.Description & ", No se puede Continuar", vbExclamation + vbOKOnly, _
    "Búsqueda de Descuento (" & Opcion & ")"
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

Function FixNulos(wtexto As Variant, wTipo As Integer)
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
   FixNulos = wtexto
End Function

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

Function Ceros(Texto As String) As String
On Error Resume Next
Ceros = Format(Texto, "0####")
End Function


Public Function ComputerName() As String
    Dim KeyName$
    Dim keylen&
    Dim iNull
            
    keylen& = 2000
    KeyName$ = String$(keylen, 0)
    
    GetcomputerName KeyName$, keylen&
    
    iNull = InStr(KeyName, Chr(0))
    ComputerName = Mid(KeyName$, 1, iNull - 1)
End Function

Function DevuelveFechaServidor() As Date
On Error GoTo hand
    DevuelveFechaServidor = DevuelveCampo("select getdate()", cCONNECT)
Exit Function
hand:
ErrorHandler Err, "DevuelveFechaServidor"
End Function


Function ExisteCampo(pCampo As String, pTabla As String, pValor As Variant, Conexion As String, Optional pEsStringValor As Boolean = True) As Boolean
On Error GoTo hand

If pEsStringValor Then
    If DevuelveCampo("select count(" & pCampo & ") from " & pTabla & " where " & pCampo & " = '" & pValor & "'", Conexion) > 0 Then
        ExisteCampo = True
    Else
        ExisteCampo = False
    End If
Else
    If DevuelveCampo("select count(" & pCampo & ") from " & pTabla & " where " & pCampo & " = " & pValor, Conexion) > 0 Then
        ExisteCampo = True
    Else
        ExisteCampo = False
    End If
End If
Exit Function
hand:
ErrorHandler Err, "ExisteCampo"
ExisteCampo = False
End Function

Public Sub FormSet(ByRef FormMe As Form)
    Dim oControl As Control
    Dim oDiccionario As Object
    Dim vbuff As Variant
    Dim sUserActions As String
    Set oDiccionario = Nothing
    Conecta
End Sub

Sub Conecta()
    Set CadConn = Nothing
    CadConn.ConnectionString = cCONNECT
    CadConn.Open
End Sub

Public Function DevuelveMes(ByRef pMes As String, pIdioma As String) As Variant
On Error GoTo hand
    DevuelveMes = DevuelveCampo("select dbo.uf_nombre_mes('" & Format(CInt(pMes), "0#") & "','" & pIdioma & "'", cCONNECT)
    Exit Function
hand:
    ErrorHandler Err, "DevuelveMes"
End Function

Public Function DevuelveCampo(pQuerySql As String, pConexion As String) As Variant
On Error GoTo DevuelveCampoError
    Dim rstBuscaCampo As New ADODB.Recordset

   ' Set rstBuscaCampo.ActiveConnection = pConexion
    rstBuscaCampo.CursorLocation = adUseClient
    
    rstBuscaCampo.Open pQuerySql, pConexion, adOpenKeyset, adLockOptimistic

    If rstBuscaCampo.RecordCount > 0 Then
        DevuelveCampo = rstBuscaCampo(0)
    Else
        DevuelveCampo = ""
    End If
    Set rstBuscaCampo = Nothing
Exit Function
DevuelveCampoError:
    ErrorHandler Err, "Funcion DevuelveCampo"
    Err.Clear
    DevuelveCampo = ""
    Set rstBuscaCampo = Nothing
End Function

Sub CargaPictureBox(ByRef PictureBox As PictureBox, ByVal RutaImagen As String, ByVal RutaNoImagen As String)
    On Error GoTo SALTO_ERROR
    
'    MsgBox "RutaNoImagen : " & RutaNoImagen & vbNewLine & _
'           "RutaImagen   : " & RutaImagen
    
    'CARGA UNA IMAGEN EN EL PICTUREBOX DESDE UNA RUTA DE UNA IMAGEN
    If ExisteArchivo(RutaImagen) = True Then
        PictureBox.AutoRedraw = True
        PictureBox.PaintPicture LoadPicture(RutaImagen), 0, 0, PictureBox.ScaleWidth, PictureBox.ScaleHeight
    Else
        PictureBox.AutoRedraw = True
        PictureBox.PaintPicture LoadPicture(RutaNoImagen), 0, 0, PictureBox.ScaleWidth, PictureBox.ScaleHeight
    End If
    Exit Sub
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, "CargaPictureBox"
End Sub

Function ExisteArchivo(ByVal FileNa As String) As Boolean
    Dim FRes As String
    FRes = Dir$(FileNa)
    If FRes = "" Then ExisteArchivo = False Else ExisteArchivo = True
End Function

Public Function DevuelveCampo1(pQuerySql As String, pConexion As String) As Variant
On Error GoTo DevuelveCampoError
    Dim rstBuscaCampo As New ADODB.Recordset

   ' Set rstBuscaCampo.ActiveConnection = pConexion
    rstBuscaCampo.CursorLocation = adUseClient
    rstBuscaCampo.Open pQuerySql, pConexion, adOpenKeyset, adLockOptimistic

    If rstBuscaCampo.RecordCount > 0 Then
        DevuelveCampo1 = rstBuscaCampo(1)
    Else
        DevuelveCampo1 = ""
    End If
    Set rstBuscaCampo = Nothing
Exit Function
DevuelveCampoError:
    ErrorHandler Err, "Funcion DevuelveCampo"
    Err.Clear
    DevuelveCampo1 = ""
    Set rstBuscaCampo = Nothing
End Function

'-------------------------------------------------------------
' Function  : EjecutarQuery()
' Propósito : Ejecutar una sentencia SQL Query
' Input     : pQuery: SQL Query
'             pCursorType: ADO Cursor Type
' Output    : ADO Recordset obtenido
'-------------------------------------------------------------
Public Function EjecutarQuery(ByVal pQuery As String, _
                              ByVal pCursorType As ADODB.CursorTypeEnum) _
                              As ADODB.Recordset
   Dim adoRs As ADODB.Recordset
   Dim adoRsUltimo As ADODB.Recordset

   Set adoRs = New ADODB.Recordset
   With adoRs
      .ActiveConnection = g_cnnConexion
      .CursorLocation = adUseClient
      .CursorType = pCursorType
      .LockType = adLockOptimistic
      .Open pQuery
   End With

   ' Se obtiene el ultimo resultado de Recordset
   Do While Not (adoRs Is Nothing)
      Set adoRsUltimo = adoRs
      Set adoRs = adoRsUltimo.NextRecordset
   Loop
   Set adoRs = adoRsUltimo

   Set EjecutarQuery = adoRs

End Function


'Sub FormateaGrid(pGrid As MSDataGridLib.DataGrid)
'On Error GoTo hand
'        pGrid.MarqueeStyle = dbgHighlightRow
'        pGrid.HeadFont.Bold = True
'        pGrid.Refresh
'        pGrid.BackColor = -2147483624
'Exit Sub
'hand:
'ErrorHandler Err, "FormateaGrid"
'End Sub

Sub LlenaCombo(objObjeto As Object, strQuery As String, Conexion As String)
On Error GoTo LlenaComboError
    Dim rstBuscaCampo As New ADODB.Recordset
    
    rstBuscaCampo.CursorLocation = adUseClient
    rstBuscaCampo.Open strQuery, Conexion, adOpenDynamic, adLockOptimistic
        objObjeto.Clear
    If rstBuscaCampo.RecordCount > 0 Then

        With rstBuscaCampo
            If rstBuscaCampo.Fields.Count = 2 Then
                Do While Not .EOF
                    objObjeto.AddItem IIf(IsNull(rstBuscaCampo(0)), "", rstBuscaCampo(0)) & Space(3) & IIf(IsNull(rstBuscaCampo(1)), "", rstBuscaCampo(1))
                    .MoveNext
                Loop
            Else
                Do While Not .EOF
                    objObjeto.AddItem IIf(IsNull(rstBuscaCampo(0)), "", rstBuscaCampo(0))
                    .MoveNext
                Loop
            End If
        End With
    End If
Set rstBuscaCampo = Nothing
Exit Sub
LlenaComboError:
    ErrorHandler Err, "Procedimiento LlenaCombo"
    Err.Clear
    Set rstBuscaCampo = Nothing
End Sub


Sub LlenaCombo_plantilla(objObjeto As Object, strQuery As String, Conexion As String)
On Error GoTo LlenaComboError
    Dim rstBuscaCampo As New ADODB.Recordset
    
    rstBuscaCampo.CursorLocation = adUseClient
    rstBuscaCampo.Open strQuery, Conexion, adOpenDynamic, adLockOptimistic
        objObjeto.Clear
    If rstBuscaCampo.RecordCount > 0 Then

        With rstBuscaCampo
            If rstBuscaCampo.Fields.Count = 2 Then
                Do While Not .EOF
                    objObjeto.AddItem IIf(IsNull(rstBuscaCampo(0)), "", rstBuscaCampo(0)) & Space(10) & IIf(IsNull(rstBuscaCampo(1)), "", rstBuscaCampo(1))
                    .MoveNext
                Loop
            Else
                Do While Not .EOF
                    objObjeto.AddItem IIf(IsNull(rstBuscaCampo(0)), "", rstBuscaCampo(0))
                    .MoveNext
                Loop
            End If
        End With
    End If
Set rstBuscaCampo = Nothing
Exit Sub
LlenaComboError:
    ErrorHandler Err, "Procedimiento LlenaCombo"
    Err.Clear
    Set rstBuscaCampo = Nothing
End Sub

Sub BuscaCombo(strTexto As String, intPos As Integer, combo As ComboBox)
    Dim intCont As Integer
combo.ListIndex = -1
If Len(Trim(strTexto)) = 0 Then Exit Sub
For intCont = 0 To combo.ListCount - 1
    If Trim(strTexto) = Trim(Mid(combo.List(intCont), intPos, Len(strTexto))) Then
        combo.ListIndex = intCont
        Exit For
    End If
Next
End Sub

Sub BuscaCombo1(strTexto As String, intPos As Integer, combo As ComboBox)
    Dim intCont As Integer
    Dim Encontro As Boolean
    Encontro = False
    If intPos = 1 Then
        For intCont = 0 To combo.ListCount - 1
            If strTexto = Mid(combo.List(intCont), 1, Len(strTexto)) Then
                combo.ListIndex = intCont
                Encontro = True
                Exit For
            End If
        Next
    Else
        For intCont = 0 To combo.ListCount - 1
            If strTexto = Right(combo.List(intCont), Len(strTexto)) Then
                combo.ListIndex = intCont
                Encontro = True
                Exit For
            End If
        Next
    End If
    If Encontro = False Then
        combo.ListIndex = -1
    End If
End Sub

Sub BuscaCampo(pRs_Lista As ADODB.Recordset, pCampo As String, pValor As String)
On Error GoTo hand
    Dim pIndice As Integer
    Dim pRs_Prov As New ADODB.Recordset
    
    If Not pRs_Lista.EOF And Not pRs_Lista.BOF Then
        Set pRs_Prov = pRs_Lista.Clone
        pIndice = 0
        pRs_Prov.MoveFirst
        While Not pRs_Prov.EOF
            If Mid(pRs_Prov(pCampo).Value, 1, Len(pValor)) = pValor Then
                pRs_Lista.MoveFirst
                pRs_Lista.Move (pIndice)
                
                pRs_Prov.Close
                Set pRs_Prov = Nothing
                
                Exit Sub
            End If
            pIndice = pIndice + 1
            pRs_Prov.MoveNext
        Wend
    End If
    pRs_Prov.Close
    Set pRs_Prov = Nothing

Exit Sub
hand:
ErrorHandler Err, "BuscaCampo"
pRs_Prov.Close
Set pRs_Prov = Nothing
End Sub


Sub Main()
'FrmMantAlmacen.Show
'frmClaOrdComp.Show
'FrmMantTipMOv.Show
'FrmMovAlmacen.Show
End Sub

'-------------------------------------------------------------
' Procedure : SoloNumeros()
' Propósito : Funcion que permite el ingreso de solo numeros
'             sobre un control Textbox
' Input     : pTextbox: Control Textbox,
'             pKeyAscii: La tecla ingresada,
'             pConDecimales: Si se usa o no decimales,
'             pNumDecimales: Numero de Decimales permitidos,
'             pNumEntero: Numero de Enteros permitidos
'-------------------------------------------------------------
Public Sub SoloNumeros(ByVal pTextbox As TextBox, _
                       ByRef pKeyAscii As Integer, _
                       Optional ByVal pConDecimales As Boolean, _
                       Optional ByVal pNumDecimales As Integer, _
                       Optional ByVal pNumEnteros As Integer)
   If pNumEnteros = 0 Then pNumEnteros = 10
   If pKeyAscii = 8 Then
      If pConDecimales And pTextbox.SelStart > 0 Then
         If Mid(pTextbox, pTextbox.SelStart, 1) = "." Then
            If Len(Mid(pTextbox, 1, pTextbox.SelStart - 1)) >= pNumEnteros And Len(Mid(pTextbox, pTextbox.SelStart + 1)) > 0 Then pKeyAscii = 0
         End If
      End If
      Exit Sub
   End If
   If pKeyAscii = 46 Then
      If pConDecimales Then
         If InStr(1, pTextbox, ".") > 0 Then
            pKeyAscii = 0
         Else
            If Len(Mid(pTextbox, pTextbox.SelStart + 1)) > pNumDecimales Then pKeyAscii = 0
            If pTextbox.SelStart > 0 Then If Len(Mid(pTextbox, 1, pTextbox.SelStart - 1)) >= pNumEnteros Then pKeyAscii = 0
         End If
      Else
         pKeyAscii = 0
      End If
   Else
      If Not (pKeyAscii >= 48 And pKeyAscii <= 57) Then pKeyAscii = 0
      If pKeyAscii = 39 Or pKeyAscii = 13 Then
         pKeyAscii = 0
      End If
      
      Dim iPos As Integer
      iPos = InStr(1, pTextbox, ".")
      If iPos > 0 And pConDecimales Then _
         If Len(Mid(pTextbox, iPos)) > pNumDecimales Then _
            If InStr(pTextbox.SelStart + 1, pTextbox, ".") = 0 Then pKeyAscii = 0
            
      If pTextbox.SelStart < iPos Or iPos = 0 Then
         If pNumEnteros > 0 Then
            If InStr(pTextbox.SelStart + 1, pTextbox, ".") > 0 Then
               If Len(Mid(pTextbox, 1, InStr(pTextbox.SelStart + 1, pTextbox, ".") - 1)) >= pNumEnteros Then pKeyAscii = 0
            Else
               If Len(pTextbox) >= pNumEnteros Then pKeyAscii = 0
            End If
         End If
      End If
   End If
End Sub



'-------------------------------------------------------------
' Procedure : ErrorHandler()
' Propósito : Manejo de Excepciones Genérico
' Input     : pErr: Objeto Error VB,
'             pProcedure: Nombre del Procedimiento
'-------------------------------------------------------------
Public Sub ErrorHandler(ByVal pErr As ErrObject, ByVal pProcedure As String)
   Dim sMsg As String
   
   Screen.MousePointer = vbDefault
   sMsg = pProcedure & " : " & Chr(13) & _
          "Descripción : " & pErr.Description
          Err.Clear
   MsgBox sMsg, vbExclamation, App.Title
End Sub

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

Public Sub SSDBGridSetGrid0(ByRef ssDBGrid As Object)
ssDBGrid.TagVariant = ssDBGrid.Cols
End Sub


'Funciones para el Grid del Janus
'-----------------------------------
Public Sub RefreshGridEx(ByRef prmGridEx As GridEx)
    prmGridEx.Rebind
    prmGridEx.HoldFields
End Sub

Public Sub InitGridEx(ByRef prmGridEx As GridEx, SSQL As String)
On Error GoTo Err_InitGridEx
'    prmGridEx.LoadLayout App.Path & "\" & prmGridEx.Name & ".txt"
    prmGridEx.DatabaseName = cCONNECT
    prmGridEx.RecordSource = SSQL
    RefreshGridEx prmGridEx
    Exit Sub
Err_InitGridEx:
    Resume Next
End Sub

Public Sub ReleaseGridEx(ByRef prmGridEx As GridEx)
    prmGridEx.SaveLayout App.Path & "\" & prmGridEx.Name & ".txt"
End Sub


'Funciones para el DataGrid
'Sub FormateaGrid(pGrid As MSDataGridLib.DataGrid)
'On Error GoTo hand
 '       pGrid.MarqueeStyle = dbgHighlightRow
        'pGrid.HeadFont.Bold = True
        'pGrid.Refresh
        'pGrid.BackColor = -2147483624
'Exit Sub
'hand:
'ErrorHandler Err, "FormateaGrid"
'End Sub


Public Sub errores(sCodigo As Long)
Dim oCode As CodeMsg
Dim oMessage As clsMessages
Dim aMess(4) As Variant
Dim sMess As String
Dim iPos As Integer

    Select Case sCodigo
        Case "9999"
            oCode = KMESSAGE_ERR_CODIGO_YA_REGISTRADO
            Set oMessage = New clsMessages
            oMessage.Codigo = oCode
            Call LoadMessage(aMess, oCode)
            Call oMessage.ShowMesage(iLanguage)
            'Aviso "El Código ya ha sido registrado.  ", 1

'        Case -2147217900, -2147211505
'            oCode = KMESSAGE_ERR_REGISTRO_TIENE_TRANSAC_RELACIONADAS
'            Set omessage = New clsMessages
'            omessage.Codigo = oCode
'            Call LoadMessage(amess, oCode)
'            Call omessage.ShowMesage(iLanguage)

            'Aviso "No se puede efectuar la operación debido a que el registro ha sido asignado a otras Tablas", 1
        Case Else
            sMess = Err.Description
            iPos = InStr(1, sMess, "SERVER]", 1)
            If iPos > 0 Then
                sMess = Mid(sMess, iPos + 7)
            End If
            oCode = KMESSAGE_ERR_HA_OCURRIDO_IMPREVISTO
            Set oMessage = New clsMessages
            oMessage.Codigo = oCode
            'oMessage.AddText = Chr(13) & " El mensaje de Error es : " & Err.Number
            oMessage.OptionalText = Chr(13) & sMess  ' Err.Description
            Call LoadMessage(aMess, oCode)
            Call oMessage.ShowMesage(iLanguage)

            'Aviso "Ha ocurrido un imprevisto !!!  " & Chr(13) & _
            'Chr(13) & "El mensaje de Error es : " & Err.Description & _
            'Chr(13) & "El Nro. de Error es : " & Err.Number, 1
    End Select

Set oMessage = Nothing
End Sub


Public Function GetRecordset(ByVal Connect As String, ByVal SQL As String) As Object 'ADOR.Recordset
On Error GoTo ehGetRecordset
  Dim objADORs As Object ' New ADODB.RecordSet '
  Dim objAdoCn As Object ' New ADODB.Connection '
 
  Set objADORs = CreateObject("ADODB.Recordset") 'New ADODB.RecordSet '
  Set objAdoCn = CreateObject("ADODB.Connection") ' New ADODB.Connection  '
  objAdoCn.CursorLocation = 3
  objAdoCn.Open Connect
  objAdoCn.CommandTimeout = 900
  objADORs.Open SQL, objAdoCn, 3, 4 ', 4  'adOpenStatic= 3 ,  adLockBatchOptimistic = 4  (orignal)  'cambio desde 24/07/2000 ' 1 adLockReadOnly , ' 4 adCmdStoredProc
  Set GetRecordset = objADORs
  Set GetRecordset.ActiveConnection = objAdoCn
  Set objADORs.ActiveConnection = Nothing
  objAdoCn.Close
  Set objAdoCn = Nothing
 
Exit Function
ehGetRecordset:
  Err.Raise Err.Number, Err.Source, Err.Description
  MsgBox Err.Description
End Function


Public Function ExecuteSQL(ByVal Connect As String, ByVal SQL As String) As Long
  'this function executes and SQL string and returns the number of records affected
  On Error GoTo ehExecuteSQL
  Dim objAdoCn As Object ' New ADODB.Connection

  Set objAdoCn = CreateObject("ADODB.Connection")    'ADO must be registered locally ' New ADODB.Connection  '
  objAdoCn.Open Connect                 'open connection
  objAdoCn.CommandTimeout = 900
  
  objAdoCn.Execute SQL, ExecuteSQL, 128  'recordsetAffected is returned
  objAdoCn.Close
  Set objAdoCn = Nothing

Exit Function
ehExecuteSQL:
 'MsgBox Err.Description
  'if transactions is not committed, it will be rolled back
  ExecuteSQL = -2                         '-2 indicate|s error condition
  Err.Raise Err.Number, "ExecuteSQL", Err.Description
End Function

Public Function VBsprintf(ByRef InString As String, ParamArray aInValues()) As String
Dim OutString As String
Dim ThisChar As String
Dim IndexString As Integer
Dim IndexValues As Integer
Dim iNotchar As Integer
Dim vValor As Variant
Dim strCadena As String

OutString = ""
IndexValues = 0


For IndexString = 1 To Len(InString)
 ThisChar = Mid(InString, IndexString, 1)
 
 
' If Asc(ThisChar) = 39 Then
'    MsgBox "llego "
' End If
 If ThisChar <> "$" Then
    OutString = OutString & ThisChar
 Else
   If VarType(aInValues(IndexValues)) = vbString Then
        vValor = aInValues(IndexValues)
        If Len(vValor) >= 2 Then
            If Mid(vValor, 1, 1) <> Chr(39) Then
                vValor = NotChar(vValor)
            End If
           '09/02/2000 2:08 pm
           strCadena = Mid(vValor, 2, Len(vValor) - 2)
           If InStr(strCadena, Chr(34)) Or InStr(strCadena, Chr(39)) Then
              strCadena = NotChar(strCadena)
              vValor = Chr(39) & strCadena & Chr(39)
           End If
        End If
   Else
        vValor = CStr(aInValues(IndexValues))
        vValor = NotChar(vValor)
   End If
   
   OutString = OutString + vValor
   IndexValues = IndexValues + 1
 End If
Next

VBsprintf = OutString

End Function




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


Function StrZero1(nDato As Long, nZeros As Integer)
   Dim wdato As String, wAncho As Integer, wDatoOk As String
   Dim i As Integer
 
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
   StrZero1 = wDatoOk
End Function


Public Sub SelectionText(cltSel As Object)
 cltSel.SelStart = 0
 cltSel.SelLength = Len(cltSel.Text)
End Sub


Public Sub Mensajes(ByVal oCodeMsg As CodeMsg)
Dim aMess(4)
Dim amensaje As clsMessages
Set amensaje = New clsMessages

amensaje.Codigo = oCodeMsg
LoadMessage aMess, amensaje.Codigo
amensaje.ShowMesage (iLanguage)

End Sub


Public Sub Aviso(Mensaje As String, Tipo As Integer)
    Select Case Tipo
        Case 1
            MsgBox Mensaje, vbExclamation, "Aviso"
        Case 2
            MsgBox Mensaje, vbInformation + vbMsgBoxRight, "Mensaje"
        Case 3
            MsgBox Mensaje, vbCritical, "Error Grave"
    End Select
End Sub

Public Function CargarRecordSetDesconectado(ByVal SSQL As String, ByVal cCONNECT As String) As ADODB.Recordset
Dim rsBD As ADODB.Recordset
Dim rsGridEx As ADODB.Recordset
Dim ofield As Object
Dim oCon As ADODB.Connection
    
    Set oCon = New ADODB.Connection
    
    oCon.CursorLocation = adUseClient
    oCon.Open cCONNECT
    oCon.CommandTimeout = 3600
    
    Set rsBD = New ADODB.Recordset
    Set rsBD.ActiveConnection = oCon
     
    rsBD.CursorLocation = adUseClient
    rsBD.CursorType = adOpenStatic
    
    rsBD.Open SSQL
    
    Set rsGridEx = New ADODB.Recordset
    rsGridEx.CursorLocation = adUseClient
    Set rsGridEx.ActiveConnection = Nothing
    rsGridEx.Source = SSQL
    
    For Each ofield In rsBD.Fields
        rsGridEx.Fields.Append ofield.Name, ofield.Type, ofield.DefinedSize, adFldIsNullable
        rsGridEx.Fields(ofield.Name).NumericScale = rsBD.Fields(ofield.Name).NumericScale
        rsGridEx.Fields(ofield.Name).DefinedSize = rsBD.Fields(ofield.Name).DefinedSize
        rsGridEx.Fields(ofield.Name).Precision = rsBD.Fields(ofield.Name).Precision
    Next
    rsGridEx.Source = rsBD.Source
    rsGridEx.Open
       
    If rsBD.RecordCount Then
        rsBD.MoveFirst
        Do While Not rsBD.EOF
            rsGridEx.AddNew

            For Each ofield In rsBD.Fields
              rsGridEx.Fields(ofield.Name).Value = FixData(rsBD.Fields(ofield.Name).Value, rsBD.Fields(ofield.Name))
        
            Next
            rsGridEx.Update
            rsBD.MoveNext
        Loop
    End If
    
    Set CargarRecordSetDesconectado = rsGridEx
    
End Function

Public Function SetGeneralGridEX(ByRef GridEx As GridEX20.GridEx, ByVal iFixsCols As Integer, ByVal iTipoColorBack As Integer)

    If iFixsCols > 0 Then
        GridEx.FrozenColumns = iFixsCols
    End If
    
    If iTipoColorBack = 1 Then
        GridEx.BackColor = &H80000018
        GridEx.BackColorBkg = &H80000018
        GridEx.GridLines = jgexGLVertical
        GridEx.GridLineStyle = jgexGLSSmallDots
    Else
        GridEx.BackColor = &H80000005
        GridEx.BackColorBkg = &H80000005
        GridEx.GridLines = jgexGLBoth
        GridEx.GridLineStyle = jgexGLSSmallDots
    End If
    
End Function

Public Function LPad(InString As String, _
                        NumChar As Integer, _
                        Optional Char As Variant) As String
                        
    Dim WithThisChar As String
    Dim StringChar As String
    Dim iIndex As Integer
    
    StringChar = ""
    WithThisChar = IIf(IsMissing(Char), Space$(1), Char)
    
    For iIndex = 1 To NumChar - Len(InString)
        StringChar = StringChar + WithThisChar
    Next
    
    LPad = StringChar + InString

End Function

Public Function RPad(ByVal InString As Variant, _
                        ByVal iNumChar As Integer, _
                        Optional Char As Variant) As String
                        
    Dim WithThisChar As String
    Dim StringChar As String
    Dim iIndex As Integer
    
    If IsNull(InString) Then
        InString = ""
    Else
        InString = CStr(InString)
    End If
    
    StringChar = ""
    WithThisChar = IIf(IsMissing(Char), Space$(1), Char)
    
    For iIndex = 1 To iNumChar - Len(InString)
        StringChar = StringChar + WithThisChar
    Next
    
    RPad = Left(InString + StringChar, iNumChar)

End Function

Function Repl(cCar As String, nVeces As Integer)
    Dim cTotal As String, i As Integer
    cTotal = ""
    For i = 1 To nVeces
      cTotal = cTotal + cCar
    Next i
    Repl = cTotal
End Function

'Sub Informa(ByVal Mens As String, Optional ByVal amensaje As clsMessages)
'If Mens <> "" Then
'    Dim rpta As Byte
'    rpta = MsgBox(Mens, vbInformation, "Informa")
'    Exit Sub
'End If
'Dim aMess(4)
'LoadMessage aMess, amensaje.Codigo
'amensaje.ShowMesage(iLanguage)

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
Sub AVANZA(ByVal Tecla As Integer)
    Select Case Tecla
        Case 13, 40: SendKeys "{TAB}", True
        Case 38: SendKeys "+{TAB}", True
    End Select
End Sub
Public Function ExecuteCommandSQL(ByVal Connect As String, ByVal SQL As String) As Long
On Error GoTo errorx
Dim oCn As Object
  
  Set oCn = CreateObject("ADODB.Connection")
  oCn.Open Connect
  oCn.CommandTimeout = 900
  
  oCn.Execute SQL, ExecuteCommandSQL, 128
  oCn.Close
  Set oCn = Nothing
  
Exit Function
errorx:
  ExecuteCommandSQL = -2
  Err.Raise Err.Number, "ExecuteCommandSQL", Err.Description
End Function

Public Sub Graba_Dbf(strSQL As String)
On Error GoTo ErrTransmitir

    Dim SSQL As String
    Dim oCampo As ADODB.FIELD
    Dim mRs As New ADODB.Recordset
    Dim Rs_DATOSDBF As New ADODB.Recordset
    Dim sDBFCONTABHIAL As String
    Dim sError As String
    Dim cCONNECTDBF As String
    
    Set mRs = GetRecordset(cCONNECT, strSQL)
    
    'sDBFCONTABHIAL = "c:\"
    sDBFCONTABHIAL = DevuelveCampo("SELECT Ruta_Planilla FROM cn_control_ventas", cCONNECT)
    'sDBFCONTABHIAL = "K:\OFICINA\CONT2005"
    cCONNECTDBF = "Driver={Microsoft dBASE Driver (*.dbf)};DriverID=277;DEFAULTDIR= $;Database=$"
    cCONNECTDBF = VBsprintf(cCONNECTDBF, sDBFCONTABHIAL, sDBFCONTABHIAL)
    
    Rs_DATOSDBF.LockType = adLockOptimistic
    Rs_DATOSDBF.ActiveConnection = cCONNECTDBF
    SSQL = "SELECT * FROM COMM0706.DBF"
    Rs_DATOSDBF.Open SSQL
    
    
    '  sSQL = "UPDATE CLI_EXP SET NOM_CLI='" & Trim(MRS!NOM_CLI) & "',DIR_CLI='" & Trim(MRS!DIR_CLI) & "',TELEFO='" & Trim(MRS!TELEFO) _
              & "' WHERE COD_CLI ='" & Trim(MRS!COD_CLI) & "'"

     ' Rs_DATOSDBF_UPDATE.Open sSQL

    
    'GRABAMOS  COMMP
    
    If Not mRs.EOF Then
        Do While Not mRs.EOF
            Rs_DATOSDBF.AddNew
            For Each oCampo In mRs.Fields
                
                ''Rs_DATOSDBF.Fields(oCampo.Name).Value = Trim(oCampo.Value)
                'If Rs_DATOSDBF.Fields(oCampo.Name).Value = "COMPROB" Then
                If oCampo.Name = "COMPROB" Then
                    Rs_DATOSDBF.Fields(oCampo.Name).Value = "   1"
                
                Else
                    
                    Rs_DATOSDBF.Fields(oCampo.Name).Value = Trim(oCampo.Value)
                End If
            Next
            Rs_DATOSDBF.Update
            mRs.MoveNext
        Loop
        
        Rs_DATOSDBF.Close
        
    End If
    
    Exit Sub
    
    Resume
    
ErrTransmitir:
    
       
    If Err.Number = -2147467259 Then
        Resume Next
    End If
    
    Screen.MousePointer = vbDefault

    ErrorHandler Err, "TRANSMISION A DBF"
End Sub

Sub Plin(ByVal Text)
    If IsNull(Text) Then
       Text = ""
    End If
     Print #1, Text
    ilin = ilin + 1
End Sub

Public Function AlExp(Exp As Variant, Longitud As Long) As String
On Error GoTo Fin
Dim bEsString As Boolean
    'Alinear Expresion
    bEsString = False
    Select Case VarType(Exp)
    Case vbInteger Or vbLong 'Or vbDouble
        AlExp = Format(Exp, "#,###,##0")
    Case vbDecimal 'Or vbDouble Or vbSingle
        AlExp = Format(Exp, "#,###,##0.00")
    Case vbDouble
        AlExp = Format(Exp, "#,###,##0.00")
    Case vbString
        bEsString = True
        AlExp = Exp
    Case Else
        AlExp = ""
    End Select
    If bEsString Then
        AlExp = Left(AlExp & Space(200), Longitud)
    Else
        AlExp = Right(Space(200) & AlExp, Longitud)
    End If
Exit Function
Fin:
End Function

Public Sub Mensaje(ByVal oCodeMsg As CodeMsg)
Dim aMess(4)
Dim amensaje As clsMessages
Set amensaje = New clsMessages

    amensaje.Codigo = oCodeMsg
    LoadMessage aMess, amensaje.Codigo
    amensaje.ShowMesage (iLanguage)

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
    
End Function

Public Sub SombreaTexto(Text As TextBox)
    Text.SetFocus
    Text.SelStart = 0
    Text.SelLength = Len(Text)
End Sub
