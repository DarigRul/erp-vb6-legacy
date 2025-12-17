VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form RepFactDesglozadas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Facturas Desglosadas"
   ClientHeight    =   3090
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3090
   ScaleWidth      =   4680
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.DTPicker DTPicker2 
      CausesValidation=   0   'False
      Height          =   375
      Left            =   1800
      TabIndex        =   5
      Top             =   1320
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      Format          =   176553985
      CurrentDate     =   40199
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      CausesValidation=   0   'False
      Height          =   375
      Left            =   1800
      TabIndex        =   4
      Top             =   720
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   661
      _Version        =   393216
      CalendarBackColor=   16777215
      Format          =   176553985
      CurrentDate     =   40199
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Vista Previa"
      Default         =   -1  'True
      Height          =   495
      Index           =   0
      Left            =   600
      TabIndex        =   1
      Top             =   2160
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   495
      Index           =   1
      Left            =   2520
      TabIndex        =   0
      Top             =   2160
      Width           =   1215
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   3960
      OleObjectBlob   =   "RepFactDesglozadas.frx":0000
      Top             =   2280
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Indique el Rango de Fecha a imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   240
      TabIndex        =   6
      Top             =   120
      Width           =   4215
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Final"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   240
      TabIndex        =   3
      Top             =   1320
      Width           =   1575
   End
   Begin VB.Label TituloTipoDocto 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Inicial"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   240
      TabIndex        =   2
      Top             =   720
      Width           =   1575
   End
End
Attribute VB_Name = "RepFactDesglozadas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Command1_Click(Index As Integer)

    Select Case Index

        Case 0

            If DTPicker2.value < DTPicker1.value Then
                MsgBox "La fecha final es menor a la fecha inicial", Box_Exclamacion

                Exit Sub

            End If
      
            'Inicia el proceso de impresión
      
            ImprimirDocumento Me, 1, "'" & Format(DTPicker1.value, "yyyymmdd") & "','" & Format(DTPicker2.value, "yyyymmdd") & "'"
      
            Unload Me

        Case 1
      
            Unload Me
    End Select

End Sub

Private Sub Form_Load()
    Aplicar_skin Me
  
    DTPicker1.MinDate = "01/01/2006"
    DTPicker1.MaxDate = "31/12/9999"
    DTPicker2.MinDate = "01/01/2006"
    DTPicker2.MaxDate = "31/12/9999"
    DTPicker1.value = "01/" & Month(Now()) & "/" & year((Now()))
    DTPicker2.value = Format(Now(), "dd/mm/yyyy")
  
    Me.Caption = "Facturas Desglosadas"
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set RepFactDesglozadas = Nothing
End Sub
