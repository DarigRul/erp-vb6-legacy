VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form frmEtiquetas 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5760
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5700
   ClipControls    =   0   'False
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
   ScaleHeight     =   5760
   ScaleWidth      =   5700
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Height          =   735
      Left            =   2220
      MouseIcon       =   "frmEtiquetas.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmEtiquetas.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   4860
      Width           =   1245
   End
   Begin VB.Frame fraEspeciales 
      Caption         =   "Especiales"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2805
      Left            =   1230
      TabIndex        =   5
      Top             =   1920
      Visible         =   0   'False
      Width           =   3285
      Begin VB.ComboBox cmbComposicion 
         Height          =   315
         Left            =   1050
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   2340
         Width           =   2145
      End
      Begin VB.ComboBox cmbCantidad 
         Height          =   315
         Left            =   1050
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   1980
         Width           =   2145
      End
      Begin VB.TextBox txtCompForro 
         Height          =   285
         Left            =   1050
         MaxLength       =   10
         TabIndex        =   15
         Top             =   1650
         Width           =   1695
      End
      Begin VB.TextBox txtCveForro 
         Height          =   285
         Left            =   1050
         MaxLength       =   7
         TabIndex        =   13
         Top             =   1320
         Width           =   1695
      End
      Begin VB.TextBox txtCompTela 
         Height          =   285
         Left            =   1050
         MaxLength       =   100
         TabIndex        =   11
         Top             =   990
         Width           =   1695
      End
      Begin VB.TextBox txtCveTela 
         Height          =   285
         Left            =   1050
         MaxLength       =   7
         TabIndex        =   9
         Top             =   660
         Width           =   1695
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiNoPedido 
         Height          =   255
         Left            =   90
         OleObjectBlob   =   "frmEtiquetas.frx":0FD4
         TabIndex        =   7
         Top             =   360
         Width           =   915
      End
      Begin VB.TextBox txtPedidoEspecial 
         Height          =   285
         Left            =   1050
         MaxLength       =   15
         TabIndex        =   6
         Top             =   330
         Width           =   1695
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiClaveTela 
         Height          =   255
         Left            =   90
         OleObjectBlob   =   "frmEtiquetas.frx":1048
         TabIndex        =   8
         Top             =   690
         Width           =   915
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   90
         OleObjectBlob   =   "frmEtiquetas.frx":10BC
         TabIndex        =   10
         Top             =   1020
         Width           =   915
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   90
         OleObjectBlob   =   "frmEtiquetas.frx":1130
         TabIndex        =   12
         Top             =   1350
         Width           =   915
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   90
         OleObjectBlob   =   "frmEtiquetas.frx":11A6
         TabIndex        =   14
         Top             =   1680
         Width           =   915
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   210
         OleObjectBlob   =   "frmEtiquetas.frx":121C
         TabIndex        =   17
         Top             =   2040
         Width           =   765
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   255
         Left            =   90
         OleObjectBlob   =   "frmEtiquetas.frx":128C
         TabIndex        =   21
         Top             =   2370
         Width           =   975
      End
   End
   Begin VB.Frame fraPedido 
      Caption         =   "Pedido"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   825
      Left            =   1980
      TabIndex        =   4
      Top             =   1950
      Width           =   1755
      Begin VB.TextBox txtPedido 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   210
         TabIndex        =   18
         Top             =   330
         Width           =   1365
      End
   End
   Begin VB.Frame FraTipoDe 
      Caption         =   "Tipo de Etiquetas"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   945
      Left            =   1230
      TabIndex        =   1
      Top             =   870
      Width           =   3285
      Begin VB.OptionButton optTipo 
         Caption         =   "Especiales"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   1
         Left            =   1590
         TabIndex        =   3
         Top             =   390
         Width           =   1365
      End
      Begin VB.OptionButton optTipo 
         Caption         =   "Pedido"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   330
         TabIndex        =   2
         Top             =   390
         Value           =   -1  'True
         Width           =   1275
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   90
      OleObjectBlob   =   "frmEtiquetas.frx":1302
      Top             =   450
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión de Etiquetas"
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
      Left            =   960
      TabIndex        =   0
      Top             =   210
      Width           =   3735
   End
End
Attribute VB_Name = "frmEtiquetas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim vsQuery      As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim registro     As Integer

Private Sub cmdImprimir_Click()

    Dim vnPedidoID   As Integer

    Dim vsparametros As String
  
    If optTipo(0).value = True Then
        Call usersesion.Consulta("Exec BuscarPedido '" & Trim$(txtPedido.Text) & "'", mi_conexion, mi_recordset, False)
    
        If mi_recordset.EOF And mi_recordset.BOF Then
            MsgBox "No existe el Pedido", Box_Exclamacion, "Aviso."
        Else
            vnPedidoID = mi_recordset.Fields("PedidoID")
            Call ImprimirDocumento(Me, 24, vnPedidoID & " , 5, 'A'")
            Call ImprimirDocumento(Me, 24, vnPedidoID & " , 5, 'R'")
        End If

    Else
    
        vsparametros = ""
    
        'If ValidaDatos Then
      
        vsparametros = ""
      
        vsparametros = vsparametros & "'" & Trim$(txtPedidoEspecial.Text) & "', "
        vsparametros = vsparametros & "'" & Trim$(txtCveTela.Text) & "', "
        vsparametros = vsparametros & "'" & Trim$(txtCompTela.Text) & "', "
        vsparametros = vsparametros & "'" & Trim$(txtCveForro.Text) & "', "
        vsparametros = vsparametros & "'" & Trim$(txtCompForro.Text) & "', "
        vsparametros = vsparametros & cmbComposicion.ItemData(cmbComposicion.ListIndex) & ", "
        vsparametros = vsparametros & cmbCantidad.ItemData(cmbCantidad.ListIndex) & ", "
        vsparametros = vsparametros & "5"
      
        Call ImprimirDocumento(Me, 25, vsparametros & ",'A'")
        Call ImprimirDocumento(Me, 25, vsparametros & ",'R'")
        'End If
    End If
  
End Sub

Private Sub Form_Load()
    Aplicar_skin Me
  
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
  
    Call LlenaCantidades
    Call LlenaComboComposiciones
  
    Call optTipo_Click(0)
  
End Sub

Private Sub LlenaCantidades()

    Dim vnCant As Integer
  
    cmbCantidad.Clear
  
    For vnCant = 8 To 200 Step 8
        cmbCantidad.AddItem (vnCant & " etiq. " & IIf(vnCant Mod 40 = 0, vnCant \ 40 & " hoja(s)", ""))
        cmbCantidad.ItemData(cmbCantidad.NewIndex) = vnCant
    Next vnCant
  
    cmbCantidad.ListIndex = 0
  
End Sub

Private Sub LlenaComboComposiciones()
  
    Call usersesion.Consulta("ComboFamComposicionTelas", mi_conexion, mi_recordset, False)
  
    cmbComposicion.Clear
  
    Do While Not mi_recordset.EOF

        If Len(Trim$(mi_recordset.Fields("Descripcion"))) > 1 Then
            cmbComposicion.AddItem (mi_recordset.Fields("Descripcion"))
            cmbComposicion.ItemData(cmbComposicion.NewIndex) = mi_recordset.Fields("CampoID")
        End If

        mi_recordset.MoveNext
    Loop
  
    cmbComposicion.ListIndex = 0
  
End Sub

Private Sub optTipo_Click(Index As Integer)

    If optTipo(0).value = True Then
        FraPedido.Visible = True
        fraEspeciales.Visible = False
        Me.Height = 4230
        cmdImprimir.Top = 2940
    Else
        FraPedido.Visible = False
        fraEspeciales.Visible = True
        Me.Height = 6375
        cmdImprimir.Top = 4920
    End If

End Sub

Private Function ValidaDatos() As Boolean
    ValidaDatos = False
  
    If txtCveTela.Text = "" Then
        MsgBox "Captura la clave de tela", Box_Exclamacion, "Aviso"
        txtCveTela.SetFocus

        Exit Function

    End If
  
    If txtCompTela.Text = "" Then
        MsgBox "Captura la composición de tela", Box_Exclamacion, "Aviso"
        txtCompTela.SetFocus

        Exit Function

    End If
  
    If txtPedidoEspecial.Text = "" Then
        MsgBox "Captura el No. de Pedido", Box_Exclamacion, "Aviso"
        txtPedidoEspecial.SetFocus

        Exit Function

    End If
  
    If txtPedidoEspecial.Text = "" Then
        MsgBox "Captura el No. de Pedido", Box_Exclamacion, "Aviso"
        txtPedidoEspecial.SetFocus

        Exit Function

    End If
  
    If txtPedidoEspecial.Text = "" Then
        MsgBox "Captura el No. de Pedido", Box_Exclamacion, "Aviso"
        txtPedidoEspecial.SetFocus

        Exit Function

    End If
  
End Function
