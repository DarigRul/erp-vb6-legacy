VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirActRealizadasSastres 
   ClientHeight    =   4920
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5025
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
   LockControls    =   -1  'True
   ScaleHeight     =   4920
   ScaleWidth      =   5025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      Caption         =   "Actividad"
      Height          =   795
      Left            =   810
      TabIndex        =   9
      Top             =   900
      Width           =   3405
      Begin VB.ComboBox combo1 
         Height          =   315
         Index           =   1
         Left            =   150
         TabIndex        =   10
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Sastre"
      Height          =   795
      Left            =   810
      TabIndex        =   7
      Top             =   1860
      Width           =   3405
      Begin VB.ComboBox combo1 
         Height          =   315
         Index           =   0
         Left            =   150
         TabIndex        =   8
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Fecha Final"
      Height          =   795
      Left            =   2580
      TabIndex        =   5
      Top             =   2850
      Width           =   1635
      Begin MSComCtl2.DTPicker FechaFinal 
         Height          =   345
         Left            =   180
         TabIndex        =   6
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   176750593
         CurrentDate     =   40795
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Fecha Inicial"
      Height          =   795
      Left            =   810
      TabIndex        =   3
      Top             =   2850
      Width           =   1635
      Begin MSComCtl2.DTPicker FechaInicial 
         Height          =   345
         Left            =   180
         TabIndex        =   4
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   176750593
         CurrentDate     =   40795
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1462
      MouseIcon       =   "frmImprimirActRealizadasSastres.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirActRealizadasSastres.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3960
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2707
      MouseIcon       =   "frmImprimirActRealizadasSastres.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirActRealizadasSastres.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3960
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   420
      Top             =   3690
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5025
      DesignHeight    =   4920
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   -30
      OleObjectBlob   =   "frmImprimirActRealizadasSastres.frx":1FA8
      Top             =   3720
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Actividades Realizadas X Sastre"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   360
      Left            =   45
      TabIndex        =   2
      Top             =   210
      Width           =   4935
   End
End
Attribute VB_Name = "frmImprimirActRealizadasSastres"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim usersesion     As New Procesos

Dim mi_conexion    As ADODB.Connection

Dim mi_recordset   As ADODB.Recordset

Dim Query          As String

Dim mi_comando     As Command

Dim Error          As Boolean

Dim registro       As Integer

Dim vnNumSastre    As Integer

Dim vnNumActividad As Integer

Private Sub combo1_Click(Index As Integer)

    Select Case Index
    
        Case 0 'Sastres
            vnNumSastre = Combo1(Index).ItemData(Combo1(Index).ListIndex)
  
        Case 1 'Actividades
            vnNumActividad = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End Select

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cmdImprimir_Click()

    Dim FechaI       As String

    Dim FechaF       As String

    Dim vsparametros As String
  
    If FechaInicial.value > FechaFinal.value Then
        MsgBox "Rango incorrecto de fechas", Box_Exclamacion, "Uniformes Altima"

        Exit Sub

    End If
  
    FechaI = Format(FechaInicial.value, "yyyymmdd")
    FechaF = Format(FechaFinal.value, "yyyymmdd")
  
    vsparametros = vnNumActividad & "," & vnNumSastre & ", '" & FechaI & "', '" & FechaF & "'"
  
    Call ImprimirDocumento(Me, 65, vsparametros)
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Aplicar_skin Me
  
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
     
    xQuery = "Execute FechasRealizadasSastres"
    Error = False
    Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
     
    If Not mi_recordset.EOF Then
        FechaInicial = Format(mi_recordset.Fields("FechaInicial"), "dd/mm/yyyy")
        FechaFinal = Format(mi_recordset.Fields("FechaFinal"), "dd/mm/yyyy")
    Else
        FechaInicial = Now
        FechaFinal = Now
    End If
    
    Call LlenaCombos(0) 'Llena combo sastres
    Call LlenaCombos(1) 'Llena combo actividades
     
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub LlenaCombos(pIndice As Integer)

    Select Case pIndice

        Case 0 'Sastres
            vnNumSastre = 0
            xQuery = "Execute ComboSastres"

        Case 1 'Actividades
            vnNumActividad = 0
            xQuery = "Execute ComboActividades"
    End Select

    With Combo1(pIndice)
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
        
        .AddItem "TODOS"
        .ItemData(.NewIndex) = 0
        
        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
        
        Combo1(pIndice).ListIndex = 0
        
    End With

End Sub

