VERSION 5.00
Object = "{53A95C1B-ED4B-46C8-880A-B248CE857C32}#1.1#0"; "funcbutt.ocx"
Begin VB.Form frmCodigoTrab 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impresion de Codigos de Trabajador"
   ClientHeight    =   2115
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4440
   Icon            =   "frmCodigoTrab.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2115
   ScaleWidth      =   4440
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Código de Barra del Trabajador"
      Height          =   1095
      Left            =   120
      TabIndex        =   1
      Top             =   120
      Width           =   4095
      Begin VB.TextBox TXTBARRA 
         Height          =   375
         Left            =   480
         TabIndex        =   2
         Top             =   360
         Width           =   3135
      End
   End
   Begin FunctionsButtons.FunctButt FunctButt1 
      Height          =   510
      Left            =   960
      TabIndex        =   0
      Top             =   1440
      Width           =   2700
      _ExtentX        =   4339
      _ExtentY        =   900
      Custom          =   $"frmCodigoTrab.frx":014A
      Orientacion     =   0
      Style           =   0
      Language        =   0
      TypeImageList   =   0
      ControlWidth    =   1155
      ControlHeigth   =   490
      ControlSeparator=   110
   End
End
Attribute VB_Name = "frmCodigoTrab"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub FunctButt1_ActionClick(ByVal Index As Integer, ByVal ActionType As Integer, ByVal ActionName As String)
    Select Case ActionName
        Case "IMPRIMIR"
        
            Call Imprimir
            Unload Me
            
        Case "CANCELAR"
            Unload Me
    End Select
End Sub

Sub Imprimir()

Printer.Print " "
Printer.Print "   ^XA"
Printer.Print "   ^PRC"
Printer.Print "   ^XA"
Printer.Print "   ^PRC"
Printer.Print "   ^LH0,0^FS"
Printer.Print "   ^LL280"
Printer.Print "   ^MD0"
Printer.Print "   ^MNY"
Printer.Print "   ^FWR"
Printer.Print "   ^LH0,0^FS"
Printer.Print "   ^BY3,3.0^FO163,144^B3N,N,107,Y,Y^FR^FD" & Trim(TXTBARRA.Text) & "^FS"
Printer.Print "   ^PQ1,0,0,N"
Printer.Print "   ^XZ"
Printer.Print "   ^XZ"
Printer.Print " "
Printer.EndDoc

End Sub
