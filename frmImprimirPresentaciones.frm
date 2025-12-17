VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirPresentaciones 
   ClientHeight    =   6885
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5145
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
   ScaleHeight     =   6885
   ScaleWidth      =   5145
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   "Gerente"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   1080
      TabIndex        =   11
      Top             =   5100
      Width           =   3015
      Begin VB.ComboBox cmbGerente 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   270
         Width           =   2775
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Modelo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   1080
      TabIndex        =   9
      Top             =   1950
      Width           =   3015
      Begin VB.ComboBox cmbModelo 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   270
         Width           =   2775
      End
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2745
      MouseIcon       =   "frmImprimirPresentaciones.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirPresentaciones.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   6000
      Width           =   855
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1455
      MouseIcon       =   "frmImprimirPresentaciones.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirPresentaciones.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   6000
      Width           =   945
   End
   Begin VB.Frame FechaInicial 
      Caption         =   "Fecha Inicial"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   600
      TabIndex        =   3
      Top             =   900
      Width           =   1905
      Begin MSComCtl2.DTPicker FechaI 
         Height          =   345
         Left            =   240
         TabIndex        =   7
         Top             =   360
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   609
         _Version        =   393216
         Format          =   176357377
         CurrentDate     =   40784
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Agentes"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2235
      Left            =   1080
      TabIndex        =   1
      Top             =   2790
      Width           =   3015
      Begin VB.ListBox lstAgentes 
         Height          =   1635
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   2
         Top             =   390
         Width           =   2655
      End
   End
   Begin VB.Frame Frame6 
      Caption         =   "Fecha Final"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   915
      Left            =   2640
      TabIndex        =   0
      Top             =   870
      Width           =   1875
      Begin MSComCtl2.DTPicker FechaF 
         Height          =   345
         Left            =   180
         TabIndex        =   8
         Top             =   390
         Width           =   1485
         _ExtentX        =   2619
         _ExtentY        =   609
         _Version        =   393216
         Format          =   176357377
         CurrentDate     =   40784
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   210
      Top             =   150
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5145
      DesignHeight    =   6885
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   4560
      OleObjectBlob   =   "frmImprimirPresentaciones.frx":1FA8
      Top             =   120
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión de Presentaciones"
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
      Left            =   720
      TabIndex        =   6
      Top             =   270
      Width           =   3705
   End
End
Attribute VB_Name = "frmImprimirPresentaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim usersesion           As New Procesos

Dim mi_conexion          As ADODB.Connection

Dim mi_recordset         As ADODB.Recordset

Dim Query                As String

Dim mi_comando           As Command

Dim Error                As Boolean

Dim vsListaAgentes       As String

Dim vnEstatusSeguimiento As Integer

Private Sub cmdImprimir_Click()

    Dim vsparametros As String

    Dim FechaInicial As String

    Dim FechaFinal   As String
  
    Call AsignaListaAgentes
  
    If vsListaAgentes = "" Then
        MsgBox "Selecciona por lo menos un agente.", vbOKOnly + vbInformation, "Aviso"

        Exit Sub

    End If
  
    If FechaI.value > FechaF.value Then
        MsgBox "La fecha inicial debe ser mayor o igual que la fecha final.", vbOKOnly + vbInformation, "Aviso"

        Exit Sub

    End If
  
    FechaInicial = FechaI.value
    FechaFinal = FechaF.value
  
    FechaInicial = Mid$(FechaInicial, 7, 4) & Mid$(FechaInicial, 4, 2) & Mid$(FechaInicial, 1, 2)
    FechaFinal = Mid$(FechaFinal, 7, 4) & Mid$(FechaFinal, 4, 2) & Mid$(FechaFinal, 1, 2)
  
    vsparametros = "'" & FechaInicial & "', '"
    vsparametros = vsparametros & FechaFinal & "', '"
    vsparametros = vsparametros & Trim$(cmbModelo.Text) & "', "
    vsparametros = vsparametros & vsListaAgentes & ", '"
    vsparametros = vsparametros & Trim$(cmbGerente.Text) & "'"
  
    ImprimirDocumento Me, 36, vsparametros
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Aplicar_skin Me
  
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    Call LlenaListaAgentes
    Call LlenaComboModelos
    Call LlenaComboGerentes
    
    FechaI.value = Now()
    FechaF.value = FechaI.value
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
    
End Sub

Private Sub LlenaListaAgentes()
  
    Query = "Exec ListadoAgentes"
  
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False, False)
  
    lstAgentes.Clear
  
    lstAgentes.AddItem "TODOS"
    lstAgentes.ItemData(lstAgentes.NewIndex) = 0
  
    Do While Not mi_recordset.EOF
        lstAgentes.AddItem mi_recordset("NombreAgente").value
        lstAgentes.ItemData(lstAgentes.NewIndex) = mi_recordset.Fields("AgenteID")

        If mi_recordset.Fields("AgenteId") = LstCatProspectosVenta.vnAgenteID Then lstAgentes.Selected(lstAgentes.ListCount - 1) = True
        mi_recordset.MoveNext
    Loop

End Sub

Private Sub LlenaComboModelos()
  
    Query = "Exec ComboModelos"
  
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False, False)
  
    cmbModelo.Clear
    cmbModelo.AddItem "TODAS"
  
    Do While Not mi_recordset.EOF
        cmbModelo.AddItem mi_recordset.Fields("Modelo")
        mi_recordset.MoveNext
    Loop
  
    cmbModelo.ListIndex = 0
  
End Sub

Private Sub LlenaComboGerentes()
  
    Query = "Exec ComboGerentes"
  
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False, False)
  
    Do While Not mi_recordset.EOF
        cmbGerente.AddItem mi_recordset.Fields("Descripcion")
        mi_recordset.MoveNext
    Loop
  
    cmbGerente.ListIndex = 0
  
End Sub

Private Sub MarcaAgentes(pnElemento As Integer)

    Dim vnCont   As Integer

    Dim vbActivo As Boolean
  
    If pnElemento = 0 Then
        vbActivo = lstAgentes.Selected(0)

        For vnCont = 1 To lstAgentes.ListCount - 1
            lstAgentes.Selected(vnCont) = vbActivo
        Next vnCont

    Else
        vbActivo = True

        For vnCont = 1 To lstAgentes.ListCount - 1

            If Not (lstAgentes.Selected(vnCont)) Then
                vbActivo = False

                Exit For

            End If

        Next vnCont

        lstAgentes.Selected(0) = vbActivo
    End If

End Sub

Private Sub lstAgentes_ItemCheck(Item As Integer)
    Call MarcaAgentes(Item)
End Sub

Private Sub GeneraListaAgentes()

    Dim vCont As Integer

    vsListaAgentes = ""
  
    For vCont = 1 To lstAgentes.ListCount - 1

        If lstAgentes.Selected(vCont) Then vsListaAgentes = vsListaAgentes & lstAgentes.ItemData(vCont) & ","
    Next vCont
  
    If Trim$(vsListaAgentes) <> "" Then
        vsListaAgentes = Trim$(vsListaAgentes)
        vsListaAgentes = Left$(vsListaAgentes, Len(vsListaAgentes) - 1)
    Else
        vsListaAgentes = "-1"
    End If

End Sub

Private Sub AsignaListaAgentes()

    Dim vCont As Integer
  
    vsListaAgentes = ""
  
    For vCont = 1 To lstAgentes.ListCount - 1

        If lstAgentes.Selected(vCont) Then vsListaAgentes = vsListaAgentes & lstAgentes.ItemData(vCont) & ","
    Next vCont
  
    If Trim$(vsListaAgentes) <> "" Then
        vsListaAgentes = Trim$(vsListaAgentes)
        vsListaAgentes = Left$(vsListaAgentes, Len(vsListaAgentes) - 1)
        vsListaAgentes = "'" & vsListaAgentes & "'"
    End If
  
End Sub
