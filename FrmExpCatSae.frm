VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form FrmExpCatSae 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5400
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7455
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5400
   ScaleWidth      =   7455
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2325
      MouseIcon       =   "FrmExpCatSae.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "FrmExpCatSae.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4470
      Width           =   855
   End
   Begin VB.CommandButton cmdImportar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Importar"
      Default         =   -1  'True
      Height          =   735
      Left            =   1020
      MouseIcon       =   "FrmExpCatSae.frx":0FD4
      MousePointer    =   99  'Custom
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   4470
      Width           =   945
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   120
      Top             =   780
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   7455
      DesignHeight    =   5400
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   150
      OleObjectBlob   =   "FrmExpCatSae.frx":12DE
      Top             =   1320
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Importar Cátalogo de Artículos de SAE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   435
      Left            =   510
      TabIndex        =   2
      Top             =   240
      Width           =   6195
   End
End
Attribute VB_Name = "FrmExpCatSae"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim mi_conexion As ADODB.Connection
Dim mi_recordset As ADODB.Recordset
Dim Query As String
Dim mi_comando As Command
Dim Error As Boolean
Dim registro As Integer

Private Sub cmdImportar_Click()



End Sub

Private Sub cmdSalir_Click()
  Unload Me
End Sub

Private Sub Form_Load()
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If

    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    Exit Sub
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub


