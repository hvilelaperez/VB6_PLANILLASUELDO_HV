VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmMuestraFoto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   10800
   ClientLeft      =   45
   ClientTop       =   375
   ClientWidth     =   11085
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   10800
   ScaleWidth      =   11085
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox pctFoto 
      BackColor       =   &H00808080&
      Height          =   10590
      Left            =   105
      MouseIcon       =   "frmMuestraFoto.frx":0000
      MousePointer    =   99  'Custom
      ScaleHeight     =   10530
      ScaleWidth      =   10800
      TabIndex        =   0
      ToolTipText     =   "Cargar Imagen"
      Top             =   105
      Width           =   10860
      Begin MSComDlg.CommonDialog CommonDialog1 
         Left            =   0
         Top             =   0
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
      End
   End
   Begin VB.Shape Shape1 
      BackStyle       =   1  'Opaque
      BorderWidth     =   2
      FillStyle       =   7  'Diagonal Cross
      Height          =   10770
      Left            =   30
      Top             =   30
      Width           =   11025
   End
End
Attribute VB_Name = "frmMuestraFoto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Public sFoto As String
Public sNoFoto As String

Public oPARENT As Object

Private Archivo As String
Public sOpcion As String
Public sCarga As String
Public sDni As String
Public sRuta As String

'Private ARCHIVOORIGEN As String
Public sRutaFoto As String
Public Sub Cargar()
    sOpcion = 0
    CargaPictureBox pctFoto, sFoto, sNoFoto
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' el 1 signifiga q cargo una imagen
    On Error Resume Next

    If sOpcion = "1" Then

        If MsgBox("Desea cargar esta foto al trabajador", vbQuestion + vbYesNo, Me.Caption) = vbYes Then
            If ExisteArchivo(sRuta & Trim(sDni) & ".JPG") = True Then
                'si existe una foto la elimino
                Kill sRuta & Trim(sDni) & ".JPG"
            End If
            'copio la foto en la ruta de digitalizaciones de documentos
            FileCopy sRutaFoto, sRuta & Trim(sDni) & ".JPG"
        End If
    
    End If
    
End Sub

Private Sub pctFoto_Click()
    On Error GoTo SALTO_ERROR
    
    
    If sCarga = "1" Then
    
        CommonDialog1.DialogTitle = "Seleccione un archivo "
        CommonDialog1.Filter = "Archivo jpg|*.jpg|Archivos gif|*.gif|Archivos png|*.png"
        'dialogBuscar.InitDir = ruta
        CommonDialog1.FileName = ""
        CommonDialog1.CancelError = False
        CommonDialog1.ShowOpen
        Archivo = CommonDialog1.FileName
        If Archivo = "" Then
            MsgBox "Ningun Archivo Seleccionado", vbInformation, "Mensaje"
            Exit Sub
        End If
    '    If Left(Archivo, 2) <> "\\" Then
    '        ARCHIVOORIGEN = "\\" & ComputerName & "\" & Left(Archivo, 1) & Right(Archivo, Len(Archivo) - 2)
    '    End If
        'CARGA Y AJUSTA LA FOTO AL TAMAÑO DEL PICTUREBOX
        CargaPictureBox pctFoto, Archivo, ""
    '    pctFotoEstCli.AutoRedraw = True
    '    pctFotoEstCli.PaintPicture LoadPicture(Archivo), 0, 0, pctFotoEstCli.ScaleWidth, pctFotoEstCli.ScaleHeight
        sRutaFoto = Archivo
        sOpcion = "1"
        MsgBox "Imagen Cargada Correctamente...", vbInformation, Me.Caption
    
    End If
    
    Exit Sub
    
SALTO_ERROR:
    MsgBox Err.Description, vbCritical, Me.Caption


    
End Sub
