VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirProspectosVenta 
   ClientHeight    =   4830
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6195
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
   ScaleHeight     =   4830
   ScaleWidth      =   6195
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame6 
      Caption         =   "Año Final"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   3150
      TabIndex        =   13
      Top             =   960
      Width           =   2625
      Begin VB.ComboBox cmbAnioFinal 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         ItemData        =   "frmImprimirProspectosVenta.frx":0000
         Left            =   90
         List            =   "frmImprimirProspectosVenta.frx":0002
         Style           =   2  'Dropdown List
         TabIndex        =   14
         Top             =   300
         Width           =   2370
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "Estatus"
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
      Left            =   3150
      TabIndex        =   11
      Top             =   2520
      Width           =   2625
      Begin VB.ComboBox cmbEstatus 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         ItemData        =   "frmImprimirProspectosVenta.frx":0004
         Left            =   90
         List            =   "frmImprimirProspectosVenta.frx":0006
         Style           =   2  'Dropdown List
         TabIndex        =   12
         Top             =   300
         Width           =   2295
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
      Left            =   60
      TabIndex        =   9
      Top             =   2520
      Width           =   2955
      Begin VB.ListBox lstAgentes 
         Height          =   1635
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   10
         Top             =   390
         Width           =   2655
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Mes Final"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   3150
      TabIndex        =   7
      Top             =   1740
      Width           =   2625
      Begin VB.ComboBox cmbMesFinal 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         ItemData        =   "frmImprimirProspectosVenta.frx":0008
         Left            =   90
         List            =   "frmImprimirProspectosVenta.frx":000A
         Style           =   2  'Dropdown List
         TabIndex        =   8
         Top             =   300
         Width           =   2340
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Mes Inicial"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   240
      TabIndex        =   5
      Top             =   1740
      Width           =   2625
      Begin VB.ComboBox cmbMesInicial 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         ItemData        =   "frmImprimirProspectosVenta.frx":000C
         Left            =   90
         List            =   "frmImprimirProspectosVenta.frx":000E
         Style           =   2  'Dropdown List
         TabIndex        =   6
         Top             =   300
         Width           =   2340
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Año Inicial"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   240
      TabIndex        =   2
      Top             =   960
      Width           =   2625
      Begin VB.ComboBox cmbAnioInicial 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         ItemData        =   "frmImprimirProspectosVenta.frx":0010
         Left            =   90
         List            =   "frmImprimirProspectosVenta.frx":0012
         Style           =   2  'Dropdown List
         TabIndex        =   3
         Top             =   300
         Width           =   2370
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   3435
      MouseIcon       =   "frmImprimirProspectosVenta.frx":0014
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirProspectosVenta.frx":031E
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3510
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   4725
      MouseIcon       =   "frmImprimirProspectosVenta.frx":0FE8
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirProspectosVenta.frx":12F2
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3510
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   60
      Top             =   60
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   6195
      DesignHeight    =   4830
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   5580
      OleObjectBlob   =   "frmImprimirProspectosVenta.frx":1FBC
      Top             =   60
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión de Prospectos de Venta"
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
      Left            =   705
      TabIndex        =   4
      Top             =   270
      Width           =   4365
   End
End
Attribute VB_Name = "frmImprimirProspectosVenta"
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

Dim vsAnio               As String

Dim vnAnioInicial        As Integer

Dim vnAnioFinal          As Integer

Dim vnMesInicial         As Integer

Dim vnMesFinal           As Integer

Dim vsFechaInicial       As String

Dim vsFechaFinal         As String

Dim vsListaAgentes       As String

Dim vnEstatusSeguimiento As Integer

Dim vbAgentes            As Boolean

Private Sub cmbAnioFinal_Click()
    vnAnioFinal = Val(cmbAnioFinal.Text)
    'Call GeneraFechas
End Sub

Private Sub cmbAnioInicial_Click()
    vnAnioInicial = Val(cmbAnioInicial.Text)
    'Call GeneraFechas
End Sub

Private Sub cmbEstatus_Click()

    If Trim$(cmbEstatus.Text) = "" Then
        vnEstatusSeguimiento = 0
    Else
        vnEstatusSeguimiento = cmbEstatus.ItemData(cmbEstatus.ListIndex)
    End If

End Sub

Private Sub cmbMesFinal_Click()
    vnMesFinal = cmbMesFinal.ItemData(cmbMesFinal.ListIndex)
    'Call GeneraFechas
End Sub

Private Sub cmbMesInicial_Click()
    vnMesInicial = cmbMesInicial.ItemData(cmbMesInicial.ListIndex)
    'Call GeneraFechas
End Sub

Private Sub cmdImprimir_Click()

    Dim vsparametros As String
  
    'Call GeneraFechas
    Call AsignaListaAgentes
  
    If vsListaAgentes = "" Then
        MsgBox "Selecciona por lo menos un agente.", vbOKOnly + vbInformation, "Aviso"

        Exit Sub

    End If
  
    If vnMesInicial > vnMesFinal Then
        MsgBox "El rango de meses no es correcto.", vbOKOnly + vbInformation, "Aviso"

        Exit Sub

    End If
  
    If vnAnioInicial > vnAnioFinal Then
        MsgBox "El rango de años no es correcto.", vbOKOnly + vbInformation, "Aviso"

        Exit Sub

    End If
  
    vsparametros = vsListaAgentes & ", " & vnAnioInicial & ", " & vnAnioFinal & ", " & vnMesInicial & ", " & vnMesFinal & ", " & vnEstatusSeguimiento
  
    ImprimirDocumento Me, 21, vsparametros
  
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
    
    Call LlenaAnios
    Call LlenaMeses
    vbAgentes = False
    Call LlenaListaAgentes
    lstAgentes.Selected(0) = False
    vbAgentes = True
    
    Call LlenaEstatusSeguimiento
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub LlenaAnios()
  
    Query = "Exec ListadoAniosProspectosVenta"
  
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False, False)
  
    Do While Not mi_recordset.EOF
        cmbAnioInicial.AddItem mi_recordset("Anio").value
        cmbAnioFinal.AddItem mi_recordset("Anio").value
        mi_recordset.MoveNext
    Loop
  
    If cmbAnioInicial.ListCount > 0 Then
        cmbAnioInicial.ListIndex = 0
        cmbAnioFinal.ListIndex = 0
    End If
  
End Sub

Private Sub LlenaMeses()

    Dim vnCont As Integer
  
    For vnCont = 1 To 12

        Select Case vnCont

            Case 1
                cmbMesInicial.AddItem "Enero"
                cmbMesFinal.AddItem "Enero"

            Case 2
                cmbMesInicial.AddItem "Febrero"
                cmbMesFinal.AddItem "Febrero"

            Case 3
                cmbMesInicial.AddItem "Marzo"
                cmbMesFinal.AddItem "Marzo"

            Case 4
                cmbMesInicial.AddItem "Abril"
                cmbMesFinal.AddItem "Abril"

            Case 5
                cmbMesInicial.AddItem "Mayo"
                cmbMesFinal.AddItem "Mayo"

            Case 6
                cmbMesInicial.AddItem "Junio"
                cmbMesFinal.AddItem "Junio"

            Case 7
                cmbMesInicial.AddItem "Julio"
                cmbMesFinal.AddItem "Julio"

            Case 8
                cmbMesInicial.AddItem "Agosto"
                cmbMesFinal.AddItem "Agosto"

            Case 9
                cmbMesInicial.AddItem "Septiembre"
                cmbMesFinal.AddItem "Septiembre"

            Case 10
                cmbMesInicial.AddItem "Octubre"
                cmbMesFinal.AddItem "Octubre"

            Case 11
                cmbMesInicial.AddItem "Noviembre"
                cmbMesFinal.AddItem "Noviembre"

            Case 12
                cmbMesInicial.AddItem "Diciembre"
                cmbMesFinal.AddItem "Diciembre"
        End Select

        cmbMesInicial.ItemData(cmbMesInicial.NewIndex) = vnCont
        cmbMesFinal.ItemData(cmbMesInicial.NewIndex) = vnCont
    Next vnCont
  
    cmbMesInicial.ListIndex = 0
    cmbMesFinal.ListIndex = 11
  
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
  
    lstAgentes.Enabled = LstCatProspectosVenta.vbGerente
  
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

Private Sub LlenaEstatusSeguimiento()
  
    Query = "Exec ListadoEstatusSeguimiento " & oDatosCatalogo.Empresa
  
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False)
  
    cmbEstatus.Clear
  
    cmbEstatus.AddItem ("TODOS")
    cmbEstatus.ItemData(cmbEstatus.NewIndex) = 0
  
    If mi_recordset.EOF And mi_recordset.BOF Then
        MsgBox "No existen estatus de seguimiento.", vbOKOnly + vbExclamation

        Exit Sub

    End If
  
    Do While Not mi_recordset.EOF
        cmbEstatus.AddItem (mi_recordset.Fields("Descripcion"))
        cmbEstatus.ItemData(cmbEstatus.NewIndex) = mi_recordset.Fields("EstatusSeguimientoID")
        mi_recordset.MoveNext
    Loop
  
    cmbEstatus.ListIndex = 0
  
End Sub

Private Sub MarcaAgentes(pnElemento As Integer)

    Dim vnCont   As Integer

    Dim vbActivo As Boolean
  
    If vbAgentes Then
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
