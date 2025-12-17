VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form ImprimirPreinventario 
   ClientHeight    =   4890
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4980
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
   ScaleHeight     =   4890
   ScaleWidth      =   4980
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      Caption         =   " Almacén "
      Height          =   795
      Left            =   780
      TabIndex        =   7
      Top             =   1800
      Width           =   3405
      Begin VB.ComboBox cmbAlmacen 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Left            =   150
         TabIndex        =   8
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   " Familia de Artículos "
      Height          =   795
      Left            =   788
      TabIndex        =   5
      Top             =   2760
      Width           =   3405
      Begin VB.ComboBox cmbFamiliasArts 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Left            =   150
         TabIndex        =   6
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2708
      MouseIcon       =   "ImprimirPreinventario.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "ImprimirPreinventario.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   3960
      Width           =   855
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1418
      MouseIcon       =   "ImprimirPreinventario.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "ImprimirPreinventario.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3960
      Width           =   945
   End
   Begin VB.Frame Frame1 
      Caption         =   " Imprimir Altas apartir del ... "
      Height          =   795
      Left            =   788
      TabIndex        =   0
      Top             =   840
      Width           =   3405
      Begin MSComCtl2.DTPicker FechaAltas 
         Height          =   345
         Left            =   1140
         TabIndex        =   1
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   176488449
         CurrentDate     =   40795
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   780
      Top             =   4230
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4980
      DesignHeight    =   4890
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   210
      OleObjectBlob   =   "ImprimirPreinventario.frx":1FA8
      Top             =   4200
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión del PreInventario"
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
      Left            =   90
      TabIndex        =   4
      Top             =   180
      Width           =   4785
   End
End
Attribute VB_Name = "ImprimirPreinventario"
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

Dim vAlmacenId     As Integer

Dim vFamArticuloId As Integer

Private Sub cmbAlmacen_Click()
    vAlmacenId = cmbAlmacen.ItemData(cmbAlmacen.ListIndex)
    Call LlenaFamiliasArticulos(vAlmacenId)
End Sub

Private Sub cmbFamiliasArts_Click()
    vFamArticuloId = cmbFamiliasArts.ItemData(cmbFamiliasArts.ListIndex)
End Sub

Private Sub cmdImprimir_Click()

    Dim Fecha        As String

    Dim vsparametros As String
  
    Fecha = Format(FechaAltas.value, "yyyymmdd")

    vsparametros = "'" & Fecha & "'," & vAlmacenId & "," & vFamArticuloId

    Call ImprimirDocumento(Me, 42, vsparametros)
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
     
    xQuery = "Execute FechaPreInventario"
    Error = False
    Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
     
    If Not mi_recordset.EOF Then
        FechaAltas = Format(mi_recordset.Fields("FechaInicial"), "dd/mm/yyyy")
    Else
        FechaAltas = Now
    End If
     
    vAlmacenId = 0
    vFamArticuloId = 0
     
    Call LlenaAlmacenes
    Call LlenaFamiliasArticulos(0)
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reajuste de Controles"
    Err.Clear
End Sub

Private Sub Form_Unload(Cancel As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Cierra la conexion con la base de datos y quita la referencia en la memoria

    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If
  
    Set ImprimirPreinventario = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaAlmacenes()
    xQuery = "Execute ComboAlmacenes"
  
    With cmbAlmacen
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

        Else
            cmdImprimir.Enabled = False
            cmbAlmacen.Enabled = False
            cmbFamiliasArts.Enabled = False
        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
        
        cmbAlmacen.ListIndex = 0
        
    End With

End Sub

Private Sub LlenaFamiliasArticulos(pNumAlmacen As Integer)
    xQuery = "Execute ComboFamArticulosPorAlmacen " & pNumAlmacen
  
    With cmbFamiliasArts
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
        
        .AddItem "TODAS"
        .ItemData(.NewIndex) = 0
        
        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

            cmbFamiliasArts.Enabled = True
        Else
            cmbFamiliasArts.Enabled = False
        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
        
        cmbFamiliasArts.ListIndex = 0
        
    End With

End Sub

