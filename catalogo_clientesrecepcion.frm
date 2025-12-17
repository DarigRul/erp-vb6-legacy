VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_CLIENTESMARKETING 
   BackColor       =   &H00C8BDA8&
   Caption         =   "CATALOGO DE CLIENTES RECEPCION"
   ClientHeight    =   8370
   ClientLeft      =   60
   ClientTop       =   600
   ClientWidth     =   11400
   Icon            =   "catalogo_clientesrecepcion.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   Picture         =   "catalogo_clientesrecepcion.frx":038A
   ScaleHeight     =   8370
   ScaleWidth      =   11400
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   360
      Picture         =   "catalogo_clientesrecepcion.frx":39803
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   74
      Top             =   480
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H80000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   8160
      TabIndex        =   73
      Top             =   7560
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Baja"
      Height          =   735
      Left            =   240
      MouseIcon       =   "catalogo_clientesrecepcion.frx":39C9D
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_clientesrecepcion.frx":39FA7
      Style           =   1  'Graphical
      TabIndex        =   72
      ToolTipText     =   "Dar de Baja un Registro"
      Top             =   4320
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   240
      MouseIcon       =   "catalogo_clientesrecepcion.frx":3A2B1
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_clientesrecepcion.frx":3A5BB
      Style           =   1  'Graphical
      TabIndex        =   71
      ToolTipText     =   "Agregar un Registro"
      Top             =   390
      Width           =   855
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   3
      Left            =   11040
      MouseIcon       =   "catalogo_clientesrecepcion.frx":3AA55
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_clientesrecepcion.frx":3AD5F
      Style           =   1  'Graphical
      TabIndex        =   70
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   1920
      Width           =   495
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   2
      Left            =   10440
      MouseIcon       =   "catalogo_clientesrecepcion.frx":3B1A1
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_clientesrecepcion.frx":3B4AB
      Style           =   1  'Graphical
      TabIndex        =   69
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   1920
      Width           =   495
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   0
      Left            =   9240
      MouseIcon       =   "catalogo_clientesrecepcion.frx":3B8ED
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_clientesrecepcion.frx":3BBF7
      Style           =   1  'Graphical
      TabIndex        =   68
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   1920
      Width           =   495
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   1
      Left            =   9840
      MouseIcon       =   "catalogo_clientesrecepcion.frx":3C039
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_clientesrecepcion.frx":3C343
      Style           =   1  'Graphical
      TabIndex        =   67
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   1920
      Width           =   495
   End
   Begin VB.Frame Frame3 
      Caption         =   "Dirección del Cliente"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2055
      Left            =   1320
      TabIndex        =   54
      Top             =   1320
      Width           =   7695
      Begin VB.TextBox txtDel 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1440
         TabIndex        =   60
         Top             =   1440
         Width           =   3255
      End
      Begin VB.TextBox txtDireccion 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1440
         TabIndex        =   59
         Top             =   480
         Width           =   3255
      End
      Begin VB.TextBox txtNoInte 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   5520
         TabIndex        =   58
         Top             =   480
         Width           =   1335
      End
      Begin VB.TextBox txtCol 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1440
         TabIndex        =   57
         Top             =   960
         Width           =   3255
      End
      Begin VB.TextBox txtCP 
         Alignment       =   1  'Right Justify
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   5520
         TabIndex        =   56
         Top             =   960
         Width           =   855
      End
      Begin VB.TextBox txtEstado 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   5520
         TabIndex        =   55
         Top             =   1440
         Width           =   2055
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3C785
         TabIndex        =   61
         Top             =   480
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   4800
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3C801
         TabIndex        =   62
         Top             =   480
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel7 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3C871
         TabIndex        =   63
         Top             =   960
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3C8DF
         TabIndex        =   64
         Top             =   1440
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   255
         Left            =   4800
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3C95B
         TabIndex        =   65
         Top             =   960
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   4800
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3C9BF
         TabIndex        =   66
         Top             =   1440
         Width           =   1335
      End
   End
   Begin VB.Frame Frame4 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   1320
      TabIndex        =   49
      Top             =   120
      Width           =   7695
      Begin VB.TextBox txtNoCliente 
         Alignment       =   2  'Center
         BackColor       =   &H00808080&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000005&
         Height          =   285
         Left            =   1320
         TabIndex        =   51
         Top             =   480
         Width           =   735
      End
      Begin VB.TextBox txtNombre 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   3000
         TabIndex        =   50
         Top             =   480
         Width           =   4575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel13 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3CA2B
         TabIndex        =   52
         Top             =   480
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel12 
         Height          =   255
         Left            =   2280
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3CAA1
         TabIndex        =   53
         Top             =   480
         Width           =   735
      End
   End
   Begin VB.Frame Frame5 
      Caption         =   "Datos del Cliente"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4215
      Left            =   1320
      TabIndex        =   36
      Top             =   3600
      Width           =   5655
      Begin VB.TextBox txtTel 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1680
         TabIndex        =   42
         Top             =   480
         Width           =   2175
      End
      Begin VB.TextBox txtFax 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1680
         TabIndex        =   41
         Top             =   1440
         Width           =   1455
      End
      Begin VB.TextBox txtEmail 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1680
         TabIndex        =   40
         Top             =   1920
         Width           =   3015
      End
      Begin VB.TextBox txtCCuentas 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1800
         TabIndex        =   39
         Top             =   2400
         Visible         =   0   'False
         Width           =   1695
      End
      Begin VB.TextBox txtCCompras 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   1680
         TabIndex        =   38
         Top             =   960
         Width           =   3015
      End
      Begin VB.TextBox txtComentarios 
         BackColor       =   &H80000004&
         Height          =   1005
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   37
         Top             =   2760
         Width           =   4575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel11 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3CB0D
         TabIndex        =   43
         Top             =   480
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel10 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3CB85
         TabIndex        =   44
         Top             =   960
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel9 
         Height          =   255
         Left            =   960
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3CC05
         TabIndex        =   45
         Top             =   1440
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel8 
         Height          =   255
         Left            =   960
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3CC6B
         TabIndex        =   46
         Top             =   1920
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3CCD5
         TabIndex        =   47
         Top             =   2400
         Width           =   1575
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Contacto Cuentas:"
         Height          =   255
         Index           =   1
         Left            =   2760
         TabIndex        =   48
         Top             =   120
         Visible         =   0   'False
         Width           =   1455
      End
   End
   Begin VB.Frame Frame6 
      Caption         =   "Datos del Pedido"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4215
      Left            =   7080
      TabIndex        =   24
      Top             =   3600
      Width           =   4335
      Begin VB.ComboBox cmbAgente 
         BackColor       =   &H80000004&
         Height          =   315
         Left            =   600
         TabIndex        =   26
         ToolTipText     =   "Selecciona el Agente de Ventas"
         Top             =   840
         Width           =   3495
      End
      Begin VB.TextBox txtFCAnterior 
         BackColor       =   &H80000004&
         Height          =   285
         Left            =   600
         TabIndex        =   25
         Top             =   2160
         Width           =   3015
      End
      Begin MSComCtl2.DTPicker DTPicker8 
         Height          =   375
         Left            =   600
         TabIndex        =   27
         Top             =   3000
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   661
         _Version        =   393216
         MouseIcon       =   "catalogo_clientesrecepcion.frx":3CD5B
         Format          =   173735936
         CurrentDate     =   36161
         MinDate         =   31048
      End
      Begin MSComCtl2.DTPicker DTPicker7 
         Height          =   375
         Left            =   2640
         TabIndex        =   28
         Top             =   1680
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         OLEDropMode     =   1
         Format          =   173735937
         CurrentDate     =   36161
         MinDate         =   31049
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel17 
         Height          =   255
         Left            =   600
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3D1AD
         TabIndex        =   29
         Top             =   480
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel16 
         Height          =   255
         Left            =   600
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3D219
         TabIndex        =   30
         Top             =   1320
         Width           =   2295
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel15 
         Height          =   255
         Left            =   600
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3D297
         TabIndex        =   31
         Top             =   1800
         Width           =   2055
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel14 
         Height          =   255
         Left            =   600
         OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3D329
         TabIndex        =   32
         Top             =   2640
         Width           =   2415
      End
      Begin VB.Label Label27 
         Caption         =   "Label27"
         Height          =   255
         Left            =   2040
         TabIndex        =   35
         Top             =   3840
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Label Label25 
         Height          =   255
         Left            =   4560
         TabIndex        =   34
         Top             =   3000
         Visible         =   0   'False
         Width           =   855
      End
      Begin VB.Line Line1 
         X1              =   600
         X2              =   3600
         Y1              =   1680
         Y2              =   1680
      End
      Begin VB.Label Label23 
         Height          =   255
         Left            =   5160
         TabIndex        =   33
         Top             =   3720
         Width           =   735
      End
   End
   Begin VB.Frame Frame7 
      Caption         =   "MATENIMIENTO"
      Height          =   735
      Left            =   1320
      TabIndex        =   11
      Top             =   6720
      Visible         =   0   'False
      Width           =   11175
      Begin VB.TextBox Text36 
         Height          =   285
         Left            =   360
         TabIndex        =   17
         Top             =   360
         Width           =   1335
      End
      Begin VB.TextBox Text37 
         Height          =   285
         Left            =   2160
         TabIndex        =   16
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox Text38 
         Height          =   285
         Left            =   3840
         TabIndex        =   15
         Top             =   360
         Width           =   1575
      End
      Begin VB.TextBox Text39 
         Height          =   285
         Left            =   5760
         TabIndex        =   14
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox Text40 
         Height          =   285
         Left            =   7440
         TabIndex        =   13
         Top             =   360
         Width           =   1455
      End
      Begin VB.TextBox Text41 
         Height          =   285
         Left            =   9240
         TabIndex        =   12
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label Label66 
         Caption         =   "Clave de Usuario"
         Height          =   255
         Left            =   360
         TabIndex        =   23
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label Label67 
         Caption         =   "Fecha de Alta"
         Height          =   255
         Left            =   2160
         TabIndex        =   22
         Top             =   120
         Width           =   1095
      End
      Begin VB.Label Label19 
         Caption         =   "Clave Usuario Baja"
         Height          =   255
         Left            =   3840
         TabIndex        =   21
         Top             =   120
         Width           =   1575
      End
      Begin VB.Label Label20 
         Caption         =   "Fecha Baja"
         Height          =   255
         Left            =   5880
         TabIndex        =   20
         Top             =   120
         Width           =   975
      End
      Begin VB.Label Label21 
         Caption         =   "Clave Usuari Cambio"
         Height          =   255
         Left            =   7440
         TabIndex        =   19
         Top             =   120
         Width           =   1575
      End
      Begin VB.Label Label22 
         Caption         =   "Fecha Cambio"
         Height          =   255
         Left            =   9240
         TabIndex        =   18
         Top             =   120
         Width           =   1575
      End
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   240
      MouseIcon       =   "catalogo_clientesrecepcion.frx":3D3A9
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_clientesrecepcion.frx":3D6B3
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Salir de la Ventana"
      Top             =   6870
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   240
      MouseIcon       =   "catalogo_clientesrecepcion.frx":3D9BD
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_clientesrecepcion.frx":3DCC7
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Guardar un Registro"
      Top             =   3000
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   240
      MouseIcon       =   "catalogo_clientesrecepcion.frx":3E18E
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_clientesrecepcion.frx":3E498
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Modificar un Registro"
      Top             =   1710
      Width           =   855
   End
   Begin VB.CommandButton cmdBusquedaClientes 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Busqueda Avanzada"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   240
      MouseIcon       =   "catalogo_clientesrecepcion.frx":3E8EE
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_clientesrecepcion.frx":3EBF8
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5640
      Width           =   855
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   10080
      TabIndex        =   0
      Text            =   "Text2"
      Top             =   7800
      Visible         =   0   'False
      Width           =   255
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   1095
      Left            =   7200
      TabIndex        =   1
      Top             =   7080
      Visible         =   0   'False
      Width           =   1680
      _ExtentX        =   2963
      _ExtentY        =   1931
      _Version        =   393216
      TabOrientation  =   1
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      WordWrap        =   0   'False
      BackColor       =   -2147483646
      TabCaption(0)   =   "_"
      TabPicture(0)   =   "catalogo_clientesrecepcion.frx":3EF02
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).ControlCount=   0
      Begin VB.TextBox Text13 
         BackColor       =   &H80000000&
         Height          =   285
         Left            =   6720
         TabIndex        =   2
         Top             =   -330
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Label14"
         Height          =   255
         Left            =   5280
         TabIndex        =   6
         Top             =   -330
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Label18"
         Height          =   255
         Left            =   3840
         TabIndex        =   5
         Top             =   -330
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.Label Label37 
         Caption         =   "Label37"
         Height          =   255
         Left            =   2640
         TabIndex        =   4
         Top             =   -330
         Visible         =   0   'False
         Width           =   615
      End
      Begin VB.Label Label36 
         Caption         =   "Label36"
         Height          =   255
         Left            =   1920
         TabIndex        =   3
         Top             =   -330
         Visible         =   0   'False
         Width           =   615
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "catalogo_clientesrecepcion.frx":3EF1E
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   77
      Top             =   8100
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "21/05/2021"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   14446
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "08:17 a.m."
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   360
      Picture         =   "catalogo_clientesrecepcion.frx":3F152
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   75
      Top             =   3120
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   360
      Picture         =   "catalogo_clientesrecepcion.frx":3F45C
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   76
      Top             =   1920
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Image Image1 
      Height          =   1035
      Left            =   9240
      Picture         =   "catalogo_clientesrecepcion.frx":3F8B2
      Stretch         =   -1  'True
      Top             =   480
      Width           =   2265
   End
End
Attribute VB_Name = "CATALOGO_CLIENTESMARKETING"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim mi_comando         As Command

'ist071009 Dim mi_conexion As Connection
'ist071009 Dim mi_recordset As Recordset
Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Private NameConecction As String

Dim Query              As String

Dim Editotext          As Integer

Private Sub cmdAgregar_Click()
   
    Dim ElRecordset As String
          
    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
 
        MsgBox ("****  Favor de verificar que el cliente no exista en la base de datos y                                                 evitar duplicidad ****"), vbExclamation, "ADVERTENCIA"

        Dim fBale As BClient

        Set fBale = New BClient
        'llama la pantalla del busqueda avanzada
      
        Call fBale.Cargar(NameConecction)
        '
        'Añadir nuevo registro
        'Consulta que selecciona el ultimo No. de cliente & _
        ' y le suma uno para el nuevo numero

        If NameConecction = "NO" Then
                      
            Set mi_recordset = New ADODB.Recordset
            
            'ist071009
            '            Query = "SELECT MAX(NumCliente)+1 AS MAXIMO FROM TClientes"
            '
            '            With mi_recordset
            '                .ActiveConnection = mi_conexion
            '                .CursorLocation = adUseClient
            '                .CursorType = adOpenForwardOnly
            '                .LockType = adLockReadOnly
            '                .Source = Query
            '            End With
            '            mi_recordset.Open Options:=adCmdText
            
            Call usersesion.Consulta("Execute Consulta1", mi_conexion, mi_recordset, False, False)
        
            txtNoCliente = mi_recordset("MAXIMO").value
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Se cambiar de nombre este botón y la imagen
            cmdAgregar.Caption = "Cancelar"
            cmdAgregar.Picture = Picture3.Picture
            cmdAgregar.ToolTipText = "Cancelar"
            'Cambiar las propiedades de los controles
            HabilitaControles
            cmdModificar.Enabled = False
            CmdEliminar.Enabled = False
            CmdGuardar.Enabled = True
            CmdCerrar.Enabled = False
            cmdBusquedaClientes.Enabled = False
            cmdControles(0).Enabled = False
            cmdControles(1).Enabled = False
            cmdControles(2).Enabled = False
            cmdControles(3).Enabled = False
            '   txtFCAnterior.Visible = False
                        
            LlenaCmbAgente
                
            txtNombre.Text = ""
            txtDireccion.Text = ""
            txtNoInte.Text = ""
            txtCol.Text = ""
            txtCP.Text = 0
            txtDel.Text = ""
            txtEstado.Text = ""
            txtTel.Text = ""
            txtFax.Text = ""
            txtCCuentas.Text = ""
            txtCCompras.Text = ""
            txtFCAnterior.Text = ""
            txtEmail.Text = ""
            cmbAgente.Text = ""
            ' DTPicker8.Value = Date
                
        Else
            
        End If
          
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"

        'Cambiar las propiedades de los controles
    
        txtNoCliente.Text = ""
        InhabilitaControles
    
        OcultarControles

        cmdBusquedaClientes.Enabled = True
        cmdModificar.Enabled = True
        CmdEliminar.Enabled = True
        CmdGuardar.Enabled = False
        CmdCerrar.Enabled = True
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True
    
        LlenaCmbAgente
        txtDireccion.Text = ""
        txtNoInte.Text = ""
        txtCol.Text = ""
        txtCP.Text = 0
        txtDel.Text = ""
        txtEstado.Text = ""
        txtTel.Text = ""
        txtFax.Text = ""
        txtCCuentas.Text = ""
        txtCCompras.Text = ""
        txtEmail.Text = ""
        cmbAgente.Text = ""
        cmbAgente.Clear
      
        LlenaCmbAgente
 
        'Consulta para traer a los clientes de la bd existentes
        Set mi_recordset = New ADODB.Recordset

        On Error Resume Next
       
        'ist071009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT  C.NumCliente, C.NomCliente, C.Calle, C.Interior, C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado, C.Telefono, C.Observaciones, C.CCompras, C.Fax, C.Email, C.Contacto, C.NumAgente, FCotizacion, C.FCAnterior, C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente FROM TAgentes as A, TClientes as C WHERE A.NumAgente=C.NumAgente Order By C.NumCliente"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta2", mi_conexion, mi_recordset, False, False)
        
        'Si hay registros
        If mi_recordset.RecordCount > 0 Then
            'Entra a los procedimiento
        
            llenados
        
            mi_recordset.Close
            Set mi_recordset = Nothing
        
        End If
    End If

End Sub

Private Sub cmdControles_Click(Index As Integer)
    MoverRegistro (Index)

    If mi_recordset.RecordCount > 0 Then llenados
    mi_recordset.Close
    Set mi_recordset = Nothing
   
    '  cmbResultado.Refresh
End Sub

Private Sub cmdEliminar_Click()

    If txtNoCliente.Text = "" Then
        MsgBox "Introduce un numero de Cliente a dar de baja", vbExclamation + vbOKOnly
        txtNoCliente.SetFocus
    Else
        'Consulta para saber si el cliente no esta dado de baja
        Set mi_recordset = New ADODB.Recordset
    
        'ist071009
        '        Query = "SELECT NumCliente, Observaciones" & _
        '        " FROM TClientes" & _
        '        " WHERE NumCliente = " & txtNoCliente.Text & "" & _
        '        "AND FBaja= '01/01/1999'"
        '        mi_recordset.ActiveConnection = mi_conexion
        '        mi_recordset.CursorLocation = adUseClient
        '        mi_recordset.CursorType = adOpenForwardOnly
        '        mi_recordset.LockType = adLockReadOnly
        '        mi_recordset.Source = Query
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta3 " & txtNoCliente.Text, mi_conexion, mi_recordset, False, False)

        'Si no esta no esta dado de baja
        If Not mi_recordset.EOF Then
           
            mi_recordset.Close
            Set mi_recordset = Nothing
                
            If MsgBox("¿Esta seguro que desea dar de baja al Cliente?" & vbCrLf & "", vbExclamation + vbYesNo, "Aviso") = vbYes Then
              
                'motivos por los cuales quiere dar de baja al cliente
                Dim motivos As String

                Dim Salte   As Integer, registro As Integer
                
                Do
                    motivos = InputBox("¿Cual es el motivo para dar de baja el cliente?", "Uniformes Altima")
                     
                    If StrPtr(motivos) = 0 Then
                        Salte = 0
                        'MsgBox "Ud. presiono Cancelar"
                    Else

                        If Len(motivos) > 1 Then
                            Salte = 1
                        ElseIf Len(motivos) <= 1 Then
                            Salte = 2
                        End If
                    End If
            
                Loop Until Salte = 0 Or Salte = 1
    
                If Trim(motivos) = "" Then
                    MsgBox "Se ha cancelado la acción.", vbExclamation, "Uniformes Altima"
                Else
                    
                    Text36.Text = "Recepcion"
                    Text39 = Date & " " & Time
                
                    ' On Error Resume Next
                    'ist071009
                    '                    Query = "UPDATE TClientes" & _
                    '                     " SET FBaja='" & Date & " " & Time & "'" & _
                    '                     ", Observaciones='" & motivos & "'" & _
                    '                     ", CUBaja='Recepcion'" & _
                    '                     " WHERE NumCliente = " & txtNoCliente.Text & ""
                    '
                    '                     mi_conexion.Execute Query, registro, adCmdText
                     
                    XSQL = "Execute Agregar1 "
                    XSQL = XSQL & "" & txtNoCliente.Text & ","
                    XSQL = XSQL & "'" & Date & " " & Time & "',"
                    XSQL = XSQL & "'" & motivos & "',"
                    XSQL = XSQL & "'Recepcion'"
                    '                     mi_conexion.Execute XSQL, registro, adCmdText
                     
                    Set mi_comando = New ADODB.Command
                    registro = 0
                    Call usersesion.ActualizarDatos(XSQL, mi_conexion, mi_comando, registro, False)
                     
                    If registro > 0 Then
                        MsgBox "El cliente: " & txtNombre & " fue dado de baja correctamente", vbInformation, "Uniformes Altima"
                    End If
                 
                End If
            End If
       
        Else
        
            MsgBox "El cliente ya fue DADO DE BAJA por el siguiente motivo:" & vbCrLf & vbCrLf & txtComentarios, vbInformation + vbOKOnly
           
            mi_recordset.Close
            Set mi_recordset = Nothing
        End If
    End If
    
End Sub

Private Sub cmdGuardar_Click()

    'Set mi_recordset = New Recordset
    Dim i As Integer
        
    'Consulta para saber si el cliente no esta dado de baja
    Set mi_recordset = New ADODB.Recordset

    'IST071009
    '     With mi_recordset
    '           .ActiveConnection = mi_conexion
    '           .CursorLocation = adUseClient
    '           .CursorType = adOpenForwardOnly
    '           .LockType = adLockReadOnly
    '           .Source = "SELECT FBaja, Observaciones" & _
    '           " FROM TClientes" & _
    '           " WHERE NumCliente=" & txtNoCliente & ""
    '           .Open Options:=adCmdText
    '     End With
     
    Call usersesion.Consulta("Execute Consulta4 " & txtNoCliente, mi_conexion, mi_recordset, False, False)

    Set Label27.DataSource = mi_recordset
    Label27.DataField = "FBaja"
    Label27 = Label27

    If Label27 = "" Or Label27 = "01/01/1999" Then
        '**************Datos obligatorios **********************

        If txtNombre.Text = "" Then
            MsgBox "Proporcione El Nombre del Cliente", vbInformation + vbOKOnly
            txtNombre.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
        
        ElseIf txtDireccion.Text = "" Then
            MsgBox "Proporcione la Calle", vbInformation + vbOKOnly
            txtDireccion.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf txtCol.Text = "" Then
            MsgBox "Proporcione la Colonia", vbInformation + vbOKOnly
            txtCol.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf txtDel.Text = "" Then
            MsgBox "Proporcione la Delegacion o Municipio", vbInformation + vbOKOnly
            txtDel.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf txtEstado.Text = "" Then
            MsgBox "Proporcione el Estado", vbInformation + vbOKOnly
            txtEstado.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf txtTel.Text = "" Then
            MsgBox "Proporcione el Telefono del Cliente", vbInformation + vbOKOnly
            txtTel.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
   
        ElseIf cmbAgente.Text = "" Then
            MsgBox "Seleccione un Agente de Ventas", vbInformation + vbOKOnly
            cmbAgente.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub
    
        ElseIf txtCCompras.Text = "" Then
            MsgBox "Proporcione La Persona en Contacto", vbInformation + vbOKOnly
            txtCCompras.SetFocus
            cmdAgregar.Caption = "Cancelar"

            Exit Sub

        End If

        'llenado de los datos que quedan vacios

        If txtNoInte.Text = "" Then
            txtNoInte.Text = "."
        End If
        
        If txtCP.Text = "" Then
            txtCP.Text = 0
        End If
        
        If txtFax.Text = "" Then
            txtFax.Text = "."
        End If
        
        If txtEmail.Text = "" Then
            txtEmail.Text = "@"
        End If
        
        If txtComentarios.Text = "" Then
            txtComentarios.Text = "."
        End If
        
        If txtCCompras.Text = "" Then
            txtCCompras.Text = "."
        End If
        
        If Text13.Text = "" Then
            cmbAgente_Click
        End If
       
        If Text36.Text = "" Then
            Text36 = "RECEPCION"
        End If
                
        If Text37 = "" Then
            Text37.Text = "S/F"
        End If
    
        If Text40 = "" Then
            Text40 = "RECEPCION"
        End If
               
        If Text41 = "" Then
            Text41.Text = "" & Date & " " & Time
        End If
        
        If Text39 = "" Then
            Text39.Text = "01/01/1999"
        End If
                
        If Text3 = "" Then
            Text3.Text = "01/01/1999"
        End If

        If Label25 = "" Then
            Label25 = DTPicker8
        End If

        Text37 = Date & " " & Time  ' FORMATO DE LA FEHCA DE ALTA
    
        'Si el botón agregar esta editable
        If cmdAgregar.Enabled = True Then

            Dim registro As Integer

            Set mi_comando = New ADODB.Command
        
            '  On Error Resume Next
            'ist071009
            '        Query = "INSERT INTO TClientes (NumCliente" & _
            '        ", NomCliente, Calle, Interior, Colonia" & _
            '        ", CodigoPostal, DelMpio, Estado, Telefono" & _
            '        ", Contacto, CCompras, Fax, Email, Observaciones, NumAgente" & _
            '        ", FAlta, FCotizacion, FCAnterior, FCambios, CUAlta, CUCambio, FBaja, FReactivacion)" & _
            '        "  VALUES(" & txtNoCliente.Text & ",'" & txtNombre.Text & "'" & _
            '        ",'" & txtDireccion.Text & "','" & txtNoInte.Text & "'" & _
            '        ",'" & txtCol.Text & "','" & txtCP.Text & "'" & _
            '        ",'" & txtDel.Text & "', '" & txtEstado.Text & "'" & _
            '        ",'" & txtTel.Text & "', '" & txtCCompras.Text & "'" & _
            '        ",'" & txtCCompras.Text & "','" & txtFax.Text & "'" & _
            '        ",'" & txtEmail & "', '" & txtComentarios.Text & "'," & Text13 & "" & _
            '        ",'" & Text37 & "','" & DTPicker8 & "', '" & DTPicker7 & "','" & Text41 & "','" & Text36 & "', '" & Text40 & "','" & Text39 & "', '" & Text3 & "')"
        
            XSQL = "Execute Agregar2 "
            'XSQL = XSQL & "" & txtNoCliente.Text & ","
            XSQL = XSQL & "'" & txtNombre.Text & "',"
            XSQL = XSQL & "'" & txtDireccion.Text & "',"
            XSQL = XSQL & "'" & txtNoInte.Text & "',"
            XSQL = XSQL & "'" & txtCol.Text & "',"
            XSQL = XSQL & "'" & txtCP.Text & "',"
            XSQL = XSQL & "'" & txtDel.Text & "',"
            XSQL = XSQL & "'" & txtEstado.Text & "',"
            XSQL = XSQL & "'" & txtTel.Text & "',"
            XSQL = XSQL & "'" & txtCCompras.Text & "',"
            XSQL = XSQL & "'" & txtCCompras.Text & "',"
            XSQL = XSQL & "'" & txtFax.Text & "',"
            XSQL = XSQL & "'" & txtEmail & "',"
            XSQL = XSQL & "'" & txtComentarios.Text & "',"
            XSQL = XSQL & "" & Text13 & ","
            XSQL = XSQL & "'" & Text37 & "',"
            XSQL = XSQL & "'" & DTPicker8 & "',"
            XSQL = XSQL & "'" & DTPicker7 & "',"
            XSQL = XSQL & "'" & Text41 & "',"
            XSQL = XSQL & "'" & Text36 & "',"
            XSQL = XSQL & "'" & Text40 & "',"
            XSQL = XSQL & "'" & Text39 & "',"
            XSQL = XSQL & "'" & Text3 & "'"
        
            '        mi_comando.ActiveConnection = mi_conexion
            '        mi_comando.CommandText = XSQL
            '        mi_comando.CommandType = adCmdText
            '        mi_comando.Execute registro
        
            registro = 0
            Call usersesion.InsertarDatos(XSQL, mi_conexion, mi_comando, registro, False)
        
            '        Dim Registro As Integer
            '       Set mi_comando = New ADODB.Command
            '
            '      '  On Error Resume Next
            '        query = "INSERT INTO TClientes (NumCliente" & _
            '        ", NomCliente, Calle, Interior, Colonia" & _
            '        ", CodigoPostal, DelMpio, Estado, Telefono" & _
            '        ", Contacto, CCompras, Fax, Email, ObCotizacion, NumAgente" & _
            '        ", FAlta, FCotizacion, FCAnterior, FCambios, CUAlta, CUCambio)" & _
            '        "  VALUES(" & txtNoCliente.Text & ",'" & txtNombre.Text & "'" & _
            '        ",'" & txtDireccion.Text & "','" & txtNoInte.Text & "'" & _
            '        ",'" & txtCol.Text & "','" & txtCP.Text & "'" & _
            '        ",'" & txtDel.Text & "', '" & txtEstado.Text & "'" & _
            '        ",'" & txtTel.Text & "', '" & txtCCompras.Text & "'" & _
            '        ",'" & txtCCompras.Text & "','" & txtFax.Text & "'" & _
            '        ",'" & txtEmail & "', '" & txtComentarios.Text & "'," & Text13 & "" & _
            '        ",'" & Text37 & "','" & DTPicker8 & "', '" & DTPicker7 & "','" & Text41 & "','" & Text36 & "', '" & Text40 & "')"
            '        mi_comando.ActiveConnection = mi_conexion
            '        mi_comando.CommandText = query
            '        mi_comando.CommandType = adCmdText
            '        mi_comando.Execute Registro
        
            'Se agrega una razon social ficticia y una razon 99
            'ist071009
            '        Query = "INSERT INTO TClientesFac(NumCliente" & _
            '        ", NoRazonSocial, RazSocial, RFC, Calle1" & _
            '        ", Interior1, Colonia1, CodigoPostal1" & _
            '        ", DelMpio1, Estado1)" & _
            '        " VALUES (" & txtNoCliente.Text & ",1,'.','.'" & _
            '        ",'" & txtDireccion.Text & "','" & txtNoInte.Text & "'" & _
            '        ",'" & txtCol.Text & "','" & txtCP.Text & "'" & _
            '        ",'" & txtDel.Text & "','" & txtEstado.Text & "')"
        
            Query = "Execute Agregar3 "
            Query = Query & "" & txtNoCliente.Text & ","
            Query = Query & "1,"
            Query = Query & "'.',"
            Query = Query & "'.',"
            Query = Query & "'" & txtDireccion.Text & "',"
            Query = Query & "'" & txtNoInte.Text & "',"
            Query = Query & "'" & txtCol.Text & "',"
            Query = Query & "'" & txtCP.Text & "',"
            Query = Query & "'" & txtDel.Text & "',"
            Query = Query & "'" & txtEstado.Text & "'"
        
            '        With mi_comando
            '        .ActiveConnection = mi_conexion
            '        .CommandText = Query
            '        .CommandType = adCmdText
            '        End With
            '        mi_comando.Execute registro
        
            registro = 0
            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)

            'ist071009
            '        Query = "INSERT INTO TClientesFac(NumCliente" & _
            '        ", NoRazonSocial, RazSocial, RFC, Calle1" & _
            '        ", Interior1, Colonia1, CodigoPostal1" & _
            '        ", DelMpio1, Estado1)" & _
            '        " VALUES (" & txtNoCliente.Text & ",99" & _
            '        ",'Sin Razon Social','.','.','.','.',0" & _
            '        ",'.','.')"
        
            Query = "Execute Agregar3 "
            Query = Query & "" & txtNoCliente.Text & ","
            Query = Query & "99,"
            Query = Query & "'Sin Razon Social',"
            Query = Query & "'.',"
            Query = Query & "'.',"
            Query = Query & "'.',"
            Query = Query & "'.',"
            Query = Query & "0,"
            Query = Query & "'.',"
            Query = Query & "'.'"
        
            '        With mi_comando
            '        .ActiveConnection = mi_conexion
            '        .CommandText = Query
            '        .CommandType = adCmdText
            '        End With
            '        mi_comando.Execute registro
        
            registro = 0
            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
        
            'Se agrega un sucursal ficticia
            'ist071009
            '        Query = "INSERT INTO TClientesSuc(NumCliente, NoSucursal" & _
            '        ", Sucursal, CalleS, InteriorS, ColoniaS" & _
            '        ", CodigoPS, DelMpioS, EstadoS, TelefonoS" & _
            '        ", FaxS, ContactoS)" & _
            '        " VALUES (" & txtNoCliente.Text & ",1,'.'" & _
            '        ",'" & txtDireccion.Text & "','" & txtNoInte.Text & "'" & _
            '        ",'" & txtCol.Text & "','" & txtCP.Text & "'" & _
            '        ",'" & txtDel.Text & "', '" & txtEstado.Text & "'" & _
            '        ",'" & txtTel.Text & "','" & txtFax.Text & "'" & _
            '        ", '" & txtCCompras.Text & "')"
        
            Query = "Execute Agregar4 "
            Query = Query & "" & txtNoCliente.Text & ","
            Query = Query & "1,"
            Query = Query & "'.',"
            Query = Query & "'" & txtDireccion.Text & "',"
            Query = Query & "'" & txtNoInte.Text & "',"
            Query = Query & "'" & txtCol.Text & "',"
            Query = Query & "'" & txtCP.Text & "',"
            Query = Query & "'" & txtDel.Text & "',"
            Query = Query & "'" & txtEstado.Text & "',"
            Query = Query & "'" & txtTel.Text & "',"
            Query = Query & "'" & txtFax.Text & "',"
            Query = Query & "'" & txtCCompras.Text & "'"
        
            '        With mi_comando
            '        .ActiveConnection = mi_conexion
            '        .CommandText = Query
            '        .CommandType = adCmdText
            '        End With
            '        mi_comando.Execute registro
        
            registro = 0
            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)

            MsgBox ("**** El Registro se Guardo Satifactoriamente ****")
         
        Else
                 
            'Comando para actualizar un registro
            Set mi_comando = New ADODB.Command
            
            'ist081009
            '            Query = "Update TClientes" & _
            '            " SET NomCliente ='" & txtNombre.Text & "'" & _
            '            ", Calle='" & txtDireccion.Text & "'" & _
            '            ", Interior='" & txtNoInte.Text & "'" & _
            '            ", Colonia='" & txtCol.Text & "'" & _
            '            ", CodigoPostal='" & txtCP.Text & "'" & _
            '            ", DelMpio='" & txtDel.Text & "'" & _
            '            ", Estado='" & txtEstado.Text & "'" & _
            '            ", Telefono='" & txtTel.Text & "'" & _
            '            ", CCompras='" & txtCCompras.Text & "'" & _
            '            ", Contacto='" & txtCCompras.Text & "'" & _
            '            ", Fax='" & txtFax.Text & "'" & _
            '            ", Email='" & txtEmail.Text & "'" & _
            '            ", Observaciones='" & txtComentarios & "'" & _
            '            ", FCambios= '" & Date & " " & Time & "', CUCambio='" & Text40 & "'" & _
            '            " WHERE NumCliente =" & txtNoCliente & ""
            
            Query = "Execute Actualizar1 "
            Query = Query & "" & txtNoCliente & ","
            Query = Query & "'" & txtNombre.Text & "',"
            Query = Query & "'" & txtDireccion.Text & "',"
            Query = Query & "'" & txtNoInte.Text & "',"
            Query = Query & "'" & txtCol.Text & "',"
            Query = Query & "'" & txtCP.Text & "',"
            Query = Query & "'" & txtDel.Text & "',"
            Query = Query & "'" & txtEstado.Text & "',"
            Query = Query & "'" & txtTel.Text & "',"
            Query = Query & "'" & txtCCompras.Text & "',"
            Query = Query & "'" & txtCCompras.Text & "',"
            Query = Query & "'" & txtFax.Text & "',"
            Query = Query & "'" & txtEmail.Text & "',"
            Query = Query & "'" & txtComentarios & "',"
            Query = Query & "'" & Date & " " & Time & "',"
            Query = Query & "'" & Text40 & "'"
            
            '            mi_comando.ActiveConnection = mi_conexion
            '            mi_comando.CommandText = Query
            '            mi_comando.CommandType = adCmdText
            '            mi_comando.Execute registro
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                
            If registro > 0 Then
                MsgBox "**** Se  Actualizaron los datos ****", vbInformation + vbOKOnly
                cmdModificar.Caption = "&Modificar"
                cmdModificar.Picture = Picture2.Picture
                cmdModificar.ToolTipText = "Modificar un Registro"
            End If

            'Cambiar las propiedades de los controles
            txtNombre.Text = ""
            txtDireccion.Text = ""
            txtNoInte.Text = ""
            txtCol.Text = ""
            txtCP.Text = 0
            txtDel.Text = ""
            txtEstado.Text = ""
            txtTel.Text = ""
            txtFax.Text = ""
            txtCCuentas.Text = ""
            txtEmail.Text = ""
            cmbAgente.Text = ""
        
            'Consulta para traer a los clientes de la bd existentes

            ''Cambiar las propiedades de los controles
            InhabilitaControles
            OcultarControles
            cmdAgregar.Caption = "&Agregar"
            cmdModificar.Caption = "&Modificar"
            cmdAgregar.Enabled = True
            cmdModificar.Enabled = True
            CmdEliminar.Enabled = True
            CmdCerrar.Enabled = True
            cmdControles(0).Enabled = True
            cmdControles(1).Enabled = True
            cmdControles(2).Enabled = True
            cmdControles(3).Enabled = True

        End If

        cmdModificar.Caption = "&Modificar"
        txtNombre.Text = ""
        txtDireccion.Text = ""
        txtNoInte.Text = ""
        txtCol.Text = ""
        txtCP.Text = 0
        txtDel.Text = ""
        txtEstado.Text = ""
        txtTel.Text = ""
        txtFax.Text = ""
        txtCCuentas.Text = ""
        txtCCompras.Text = ""
        txtEmail.Text = ""
        cmbAgente.Text = ""
   
        Set mi_recordset = New ADODB.Recordset

        'ist081009
        'With mi_recordset
        '    .ActiveConnection = mi_conexion
        '    .CursorLocation = adUseClient
        '    .CursorType = adOpenStatic
        '    .LockType = adLockOptimistic
        '    .Source = "SELECT  C.NumCliente, C.NomCliente" & _
        '    ", C.Calle, C.Interior, C.CodigoPostal, C.Colonia" & _
        '    ", C.DelMpio, C.Estado, C.Telefono, C.Observaciones" & _
        '    ", C.Fax, C.Email, C.Contacto, C.CCompras, C.NumAgente" & _
        '    ", C.FCotizacion, C.FCAnterior, C.Fcambios,C.CUCambio, C.CUBaja, C.FBaja, C.FReactivacion" & _
        '    ", A.NombreAgente" & _
        '    " FROM TAgentes as A, TClientes as C" & _
        '    " WHERE A.NumAgente=C.NumAgente" & _
        '    " AND C.NumCliente=" & txtNoCliente.Text & "" & _
        '    " ORDER BY C.NumCliente"
        '    .Open Options:=adCmdText
        'End With

        Call usersesion.Consulta("Execute Consulta5 " & txtNoCliente.Text, mi_conexion, mi_recordset, False, False)
       
        'Si hay registros
        If mi_recordset.RecordCount > 0 Then
            'Entra a los procedimiento
        
            llenados
        
            mi_recordset.Close
            Set mi_recordset = Nothing
        
        End If
    
        InhabilitaControles
        OcultarControles
        'OcultarControlesS
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdModificar.Caption = "&Modificar"
        cmdBusquedaClientes.Enabled = False
        cmdAgregar.Enabled = True
        cmdModificar.Enabled = True
        CmdEliminar.Enabled = True
        CmdGuardar.Enabled = False
        CmdCerrar.Enabled = True
        cmdBusquedaClientes.Enabled = True
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True

    Else
         
        MsgBox "El cliente fue dado de BAJA por el siguiete motivo:" & vbCrLf & vbCrLf & mi_recordset("Observaciones").value, vbInformation + vbOKOnly
              
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If MsgBox("¿Desea reactivar el Cliente?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                 
            'On Error Resume Next
            'ist081009
            '                 Query = "UPDATE TClientes" & _
            '                 " SET FBaja='01/01/1999'" & _
            '                 ", FReactivacion='" & Label27 & "'" & _
            '                 ", FCambios= '" & Date & " " & Time & "'" & _
            '                 ", Observaciones='.'" & _
            '                 " WHERE NumCliente = " & txtNoCliente & "" & _
            '                 " "
                 
            Query = "Execute Actualizar2 "
            Query = Query & "" & txtNoCliente & ","
            Query = Query & "'01/01/1999',"
            Query = Query & "'" & Label27 & "',"
            Query = Query & "'" & Date & " " & Time & "',"
            Query = Query & "'.'"
                 
            '                 mi_conexion.Execute Query, registro, adCmdText
                  
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                
            cmdGuardar_Click
        Else

            cmdModificar.Caption = "&Modificar"
            cmdModificar.Picture = Picture2.Picture
            cmdModificar.ToolTipText = "Modificar un registro"
            Editotext = 0
            'Cambiar propiedades de los controles
            InhabilitaControles
            
            OcultarControles
            ' OcultarControlesS
            cmdAgregar.Enabled = True
            cmdModificar.Enabled = True
            CmdEliminar.Enabled = True
            CmdCerrar.Enabled = True
            CmdGuardar.Enabled = False
            cmdBusquedaClientes.Enabled = True
            cmdControles(0).Enabled = True
            cmdControles(1).Enabled = True
            cmdControles(2).Enabled = True
            cmdControles(3).Enabled = True
            txtNombre.Text = ""
            txtDireccion.Text = ""
            txtNoInte.Text = ""
            txtCol.Text = ""
            txtCP.Text = 0
            txtDel.Text = ""
            txtEstado.Text = ""
            txtTel.Text = ""
            txtFax.Text = ""
            txtCCuentas.Text = ""
            txtCCompras.Text = ""
            txtFCAnterior.Text = ""
            txtEmail.Text = ""
            cmbAgente.Text = ""
            '  cmbAgente.Clear
    
            LlenaCmbAgente
  
            'se vueve a realizar la consulta para buscar a algun cliente
            Set mi_recordset = New ADODB.Recordset
        
            'ist081009
            '        With mi_recordset
            '            .ActiveConnection = mi_conexion
            '            .CursorLocation = adUseClient
            '            .CursorType = adOpenStatic
            '            .LockType = adLockOptimistic
            '            .Source = "SELECT  C.NumCliente, C.NomCliente" & _
            '            ", C.Calle, C.Interior, C.CodigoPostal" & _
            '            ", C.Colonia, C.DelMpio, C.Estado, C.Telefono" & _
            '            ", C.Observaciones, C.Fax, C.Email, C.Contacto, C.CCompras " & _
            '            ", C.FCotizacion, C.FCAnterior, C.NumAgente, C.FCotizacion, C.FCAnterior, C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente" & _
            '            " FROM TAgentes as A, TClientes as C" & _
            '            " WHERE A.NumAgente=C.NumAgente" & _
            '            " ORDER BY C.NumCliente"
            '            .Open Options:=adCmdText
            '        End With
        
            Call usersesion.Consulta("Execute Consulta6", mi_conexion, mi_recordset, False, False)
                
            'Entra a los procedimiento
     
            If mi_recordset.RecordCount > 0 Then
                llenados
                mi_recordset.Close
                Set mi_recordset = Nothing
      
            End If

        End If
    End If

End Sub

Private Sub cmdModificar_Click()

    ' verifica antes  para ver si activaron el txtNoCliente es una busqueda avanzada o
    If Editotext = 1 Then
        If cmdBusquedaClientes.Enabled = True Then
            MsgBox ("Aprieta el boton Busqueda Avanzada"), vbCritical, "Uniformes Altima"

            Exit Sub

        Else
        End If
    End If
    
    'Si el botón de Modificar no dice Cancelar
    If Left(cmdModificar.Caption, 10) = "&Modificar" Then
        'Cambiar el nombre del boton e imagen
        cmdModificar.Caption = "Cancelar"
        cmdModificar.Picture = Picture3.Picture
        cmdModificar.ToolTipText = "Cancelar"
    
        'Cambiar propiedades de los controles
        cmdAgregar.Enabled = False
        CmdEliminar.Enabled = False
        CmdCerrar.Enabled = False
        CmdGuardar.Enabled = True
        cmdControles(0).Enabled = False
        cmdControles(1).Enabled = False
        cmdControles(2).Enabled = False
        cmdControles(3).Enabled = False
        HabilitaControles
        ' cmbAgente.Enabled = True
        cmdBusquedaClientes.Enabled = False
        cmbAgente.Locked = True
        txtNombre.SelLength = Len(txtNombre.Text)
        txtNombre.SetFocus
              
        'En otro caso si el botón de Modificar esta editable
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambia el nombre del boton e imagen
        cmdModificar.Caption = "&Modificar"
        cmdModificar.Picture = Picture2.Picture
        cmdModificar.ToolTipText = "Modificar un registro"
        Editotext = 0
        'Cambiar propiedades de los controles
        InhabilitaControles
            
        OcultarControles
        cmdAgregar.Enabled = True
        cmdModificar.Enabled = True
        CmdEliminar.Enabled = True
        CmdCerrar.Enabled = True
        CmdGuardar.Enabled = False
        cmdBusquedaClientes.Enabled = True
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True
        txtNombre.Text = ""
        txtDireccion.Text = ""
        txtNoInte.Text = ""
        txtCol.Text = ""
        txtCP.Text = 0
        txtDel.Text = ""
        txtEstado.Text = ""
        txtTel.Text = ""
        txtFax.Text = ""
        txtCCuentas.Text = ""
        txtCCompras.Text = ""
        txtFCAnterior.Text = ""
        txtEmail.Text = ""
        cmbAgente.Text = ""
        '  cmbAgente.Clear
    
        LlenaCmbAgente
  
        'se vueve a realizar la consulta para buscar a algun cliente
        Set mi_recordset = New ADODB.Recordset
        
        'ist081009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT  C.NumCliente, C.NomCliente" & _
        '            ", C.Calle, C.Interior, C.CodigoPostal" & _
        '            ", C.Colonia, C.DelMpio, C.Estado, C.Telefono" & _
        '            ", C.Observaciones, C.Fax, C.Email, C.Contacto, C.CCompras " & _
        '            ", C.FCotizacion, C.FCAnterior, C.NumAgente, C.FCotizacion, C.FCAnterior, C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente" & _
        '            " FROM TAgentes as A, TClientes as C" & _
        '            " WHERE A.NumAgente=C.NumAgente" & _
        '            " ORDER BY C.NumCliente"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta7", mi_conexion, mi_recordset, False, False)
                
        'Entra a los procedimiento
     
        If mi_recordset.RecordCount > 0 Then
            llenados
            mi_recordset.Close
            Set mi_recordset = Nothing
      
        End If
    End If

End Sub

Private Sub cmdBusquedaClientes_Click()
    ''Muestra la pantalla la lista de clientes existentes en la bd
     
    If Editotext = 0 Then

        'If MsgBox("Va a Buscar un Cliente") = vbNo Then
        Dim fBClient As BClient

        Set fBClient = New BClient
        'llama la pantalla del busqueda avanzada

        Call fBClient.Cargar("SI")

        If NameConecction = "NO" Then
          
            Set mi_recordset = New ADODB.Recordset

            'ist081009
            '            Query = "SELECT MAX(NumCliente)+1 AS MAXIMO FROM TClientes"
            '
            '            With mi_recordset
            '                .ActiveConnection = mi_conexion
            '                .CursorLocation = adUseClient
            '                .CursorType = adOpenForwardOnly
            '                .LockType = adLockReadOnly
            '                .Source = Query
            '            End With
            '            mi_recordset.Open Options:=adCmdText
            
            Call usersesion.Consulta("Execute Consulta8", mi_conexion, mi_recordset, False, False)

            txtNoCliente = mi_recordset("MAXIMO").value
            mi_recordset.Close
            Set mi_recordset = Nothing

            'Se cambiar de nombre este botón y la imagen
            cmdAgregar.Caption = "Cancelar"
            cmdAgregar.Picture = Picture3.Picture
            cmdAgregar.ToolTipText = "Cancelar"
            
            'Cambiar las propiedades de los controles
               
            HabilitaControles
            cmdModificar.Enabled = False
            CmdEliminar.Enabled = False
            cmdBusquedaClientes.Enabled = False
            cmdControles(0).Enabled = False
            cmdControles(1).Enabled = False
            cmdControles(2).Enabled = False
            cmdControles(3).Enabled = False
            CmdGuardar.Enabled = True

            LlenaCmbAgente

            txtNombre.Text = ""
            txtDireccion.Text = ""
            txtNoInte.Text = ""
            txtCol.Text = ""
            txtCP.Text = 0
            txtDel.Text = ""
            txtEstado.Text = ""
            txtTel.Text = ""
            txtFax.Text = ""
            txtCCuentas.Text = ""
            txtCCompras.Text = ""
            txtEmail.Text = ""
            cmbAgente.Text = ""
        Else
                
        End If

        'Consulta para traer a los clientes de la bd existentes

        Set mi_recordset = New ADODB.Recordset

        On Error Resume Next

        'ist081009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT C.NumCliente, C.NomCliente, C.Calle, C.Interior, C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado, C.Telefono, C.Observaciones, C.Fax, C.Email, C.Contacto, C.CCompras, C.llamada1, C.llamada2, C.llamada3, C.FInicial, C.FFinal, C.NoPersonas, C.NoUniformesPersona, C.FPresentacion, C.Resultado C.NumAgente, C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente FROM TAgentes as A, TClientes as C WHERE A.NumAgente=C.NumAgente Order By C.NumCliente"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta9", mi_conexion, mi_recordset, False, False)

        'Si hay registros
        If mi_recordset.RecordCount > 0 Then
            'Entra a los procedimiento

            mi_recordset.Close
            Set mi_recordset = Nothing

        End If
       
    Else
        '//////////////////////////////////////////////////////////////////////////
    
        If txtNoCliente <> "" Then

            'Si la opcion Buscar X No. de cliente esta Activada
            If IsNumeric(txtNoCliente) Then
                'Consulta para saber si Existe el Cliente
                Set mi_recordset = New ADODB.Recordset
        
                'ist081009
                '            With mi_recordset
                '                .ActiveConnection = mi_conexion
                '                .CursorLocation = adUseClient
                '                .CursorType = adOpenStatic
                '                .LockType = adLockOptimistic
                '                .Source = "SELECT  C.NumCliente, C.NomCliente, C.Calle, C.Interior" & _
                '                ", C.Colonia, C.CodigoPostal, C.DelMpio, C.Estado, C.Telefono, C.CUBaja, C.FBaja, C.FReactivacion" & _
                '                ", C.Contacto, C.CCompras, C.Fax, C.Email" & _
                '                ", C.Observaciones,  C.NumAgente" & _
                '                ", C.FAlta, C.FCotizacion, C.FCAnterior" & _
                '                ", C.Fcambios,  A.NombreAgente" & _
                '                " FROM TAgentes as A, TClientes as C " & _
                '                " WHERE A.NumAgente=C.NumAgente" & _
                '                " AND C.NumCliente=" & txtNoCliente & ""
                '                .Open Options:=adCmdText
                '
                '            End With
            
                Call usersesion.Consulta("Execute Consulta10 " & txtNoCliente, mi_conexion, mi_recordset, False, False)
            
                'Si no esta el registro
                If mi_recordset.BOF Then
                    MsgBox "El cliente que busca no existe", vbCritical, "Error al realizar la busqueda"
                    mi_recordset.Close
                Else
                    'si esta el registro, entra a los procedimiento
                
                    llenados
                    '    Check1.Value = False
                    mi_recordset.Close
              
                    'Cambiar el nombre del boton e imagen
                    cmdModificar.Caption = "Cancelar"
                    cmdModificar.Picture = Picture3.Picture
                    cmdModificar.ToolTipText = "Cancelar"
        
                    'Cambiar propiedades de los controles
                    HabilitaControles
                    cmbAgente.Locked = True
                    cmdAgregar.Enabled = False
                    CmdEliminar.Enabled = False
                    CmdCerrar.Enabled = False
                    CmdGuardar.Enabled = True
                    cmdControles(0).Enabled = False
                    cmdControles(1).Enabled = False
                    cmdControles(2).Enabled = False
                    cmdControles(3).Enabled = False
                    cmdBusquedaClientes.Enabled = False
                    txtNombre.SelLength = Len(txtNombre.Text)
                    txtNombre.SetFocus
        
                End If

            Else
                'el usuario no introdujo un valor numerico
                MsgBox "El cliente debe ser numerico", vbCritical, "Error al realizar la busqueda"
                txtNoCliente = 1
            End If

        Else
            'Si la opcion Buscar X Nombre de Agente esta Activada
            '    If Option3.Value = True Then
            'Consulta para saber si Existe el Agente
            Set mi_recordset = New ADODB.Recordset
                
            'ist081009
            '                With mi_recordset
            '                    .ActiveConnection = mi_conexion
            '                    .CursorLocation = adUseClient
            '                    .CursorType = adOpenStatic
            '                    .LockType = adLockOptimistic
            '                    .Source = "SELECT C.NumCliente, C.NomCliente, C.Calle, C.Interior, C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado, C.Telefono, C.Fax, C.Email, C.Contacto, C.Observaciones, C.NumAgente, C.FCotizacion, C.FCAnterior,C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente FROM TAgentes as A, TClientes as C WHERE C.NomCliente LIKE '" & txtNoCliente & "%'"
            '                    .Open Options:=adCmdText
            '                End With
                
            Call usersesion.Consulta("Execute Consulta11 '" & txtNoCliente & "'", mi_conexion, mi_recordset, False, False)
                
            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El cliente que busca no existe", vbCritical, "Error al realizar la busqueda"
                '       Check1.Value = False
                mi_recordset.Close
                       
            Else
                'si esta el registro, entra a los procedimiento
                mi_recordset.Close
                   
                'End If
            End If
        End If
       
    End If

End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Unload Me
End Sub

Public Sub MoverRegistro(ByVal Button As Integer)
    Set mi_recordset = New ADODB.Recordset

    'ist081009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT DISTINCT(C.NumCliente), C.NomCliente, C.Calle, C.Interior, C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado, C.Telefono, C.CCompras, C.Fax, C.Email, C.Contacto, C.NumAgente,  C.Observaciones,  C.FInicial, C.FFinal, C.FPresentacion,C.FAlta, C.FCotizacion, FCAnterior,C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente FROM TAgentes as A, TClientes as C WHERE  C.NumAgente=A.NumAgente ORDER BY C.NumCliente"
    '        .Open Options:=adCmdText
    '    End With

    Call usersesion.Consulta("Execute Consulta12", mi_conexion, mi_recordset, False, False)

    mi_recordset.Find "NumCliente=" & Trim(txtNoCliente.Text) & ""
    
    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento
    
    Select Case Button

        Case 0: mi_recordset.MoveFirst

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast

        Case 3: mi_recordset.MoveLast
    End Select

End Sub

Public Sub llenados()

    On Error Resume Next

    txtNoCliente = mi_recordset("NumCliente").value
    txtNombre = mi_recordset("NomCliente").value
    
    txtDireccion = mi_recordset("Calle").value
    txtNoInte = mi_recordset("Interior").value
    txtCol = mi_recordset("Colonia").value
    txtCP = mi_recordset("CodigoPostal").value
    txtDel = mi_recordset("DelMpio").value
    txtEstado = mi_recordset("Estado").value
    txtTel = mi_recordset("Telefono").value
    txtFax = mi_recordset("Fax").value
    txtCCuentas = mi_recordset("Contacto").value
    txtCCompras = mi_recordset("CCompras").value
    txtEmail = mi_recordset("Email").value
    cmbAgente = mi_recordset("NombreAgente").value
    txtComentarios = mi_recordset("Observaciones").value
    DTPicker8 = mi_recordset("FCotizacion").value
    DTPicker8.Refresh
    Label25 = mi_recordset("FCotizacion").value
    txtFCAnterior = mi_recordset("FCAnterior").value
    txtFCAnterior = Format(txtFCAnterior, "long Date")
    Text36 = mi_recordset("Conseguido").value
    Text37 = mi_recordset("FAlta").value
    Text38 = mi_recordset("CUBaja").value
    Text39 = mi_recordset("FBaja").value
    Text40 = mi_recordset("CUCambio").value
    Text41 = mi_recordset("Fcambios").value
    Text3 = mi_recordset("FReactivacion").value
    
    
        Dim mi_record As New ADODB.Recordset
        Set mi_record = New ADODB.Recordset
        
            Call usersesion.Consulta("SELECT * FROM TCierrePed  WHERE NomCliente = '" & mi_recordset("NomCliente").value & "' and statuscierre = 'Cerrado' ", mi_conexion, mi_record, False, False)
        If Not mi_record.EOF Then
    MsgBox "El cliente  " & mi_recordset("NomCliente").value & " cuenta con historial de pedidos y no se puede modificar la razón social", Box_Error
                 txtNombre.Enabled = False
         Else
         txtNombre.Enabled = True
         End If
 
       
End Sub

Public Sub LlenaCmbAgente()

    'Procedimiento que llena el combo de los agentes
    With cmbAgente
        'Crear Recordset
        Set mi_recordset = New ADODB.Recordset
        
        'ist081009
        '        With mi_recordset   'Abrir Recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT NombreAgente" & _
        '            " FROM TAgentes" & _
        '            " ORDER BY NumAgente;"
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta13", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            Me.cmbAgente.AddItem mi_recordset("NombreAgente").value
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close   'Cerrar Recordset
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub cmbAgente_Click()
    Set mi_recordset = New ADODB.Recordset
        
    'ist081009
    '        With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT NumAgente" & _
    '            " FROM TAgentes" & _
    '            " WHERE NombreAgente='" & cmbAgente.Text & "'"
    '            .Open Options:=adCmdText
    '        End With
        
    Call usersesion.Consulta("Execute Consulta14 '" & cmbAgente.Text & "'", mi_conexion, mi_recordset, False, False)
        
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "NumAgente"
    Text13.Text = Label14
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
End Sub

Private Sub Command1_Click()
    'CLIENTE.Show
    'Ale.Hide

End Sub

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo & _
     a la resolucion de su pantalla
    Ajusta Me
    
    Aplicar_skin Me
    
    'Establece la conexion con la bd
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    'ist081009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist081009 mi_conexion.Open
      
    Call usersesion.conecta(mi_conexion, False)
    
    'Consulta para traer a los clientes de la bd existentes Cuando se Abra la pantalla
    LlenaCmbAgente
 
    Set mi_recordset = New ADODB.Recordset
    
    'ist081009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT DISTINCT(C.NumCliente)" & _
    '        ",C.NomCliente, C.Calle, C.Interior " & _
    '        ",C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado " & _
    '        ",C.Telefono, C.Observaciones, C.CCompras, C.Fax, C.Email, C.Contacto " & _
    '        ",C.Contacto, C.NumAgente " & _
    '        ",C.Observaciones,  C.FAlta, C.CUBaja, C.FBaja, C.FReactivacion" & _
    '        ", A.NombreAgente " & _
    '        " FROM TAgentes as A, TClientes as C" & _
    '        " WHERE C.NumCliente= C.NumCliente" & _
    '        " AND C.NumAgente=A.NumAgente" & _
    '        " ORDER BY C.NumCliente"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta15", mi_conexion, mi_recordset, False, False)
    
    'Si hay registros
    If mi_recordset.RecordCount > 0 Then
        'Entra a los procedimientos
        'llenados
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If
         
    ' inhabilitar opciones
    InhabilitaControles
    txtNombre.MaxLength = 150
    txtDireccion.MaxLength = 200
    txtNoInte.MaxLength = 20
    txtCol.MaxLength = 200
    txtCP.MaxLength = 5
    txtDel.MaxLength = 100
    txtEstado.MaxLength = 100
    txtTel.MaxLength = 50
    txtFax.MaxLength = 50
    txtCCuentas.MaxLength = 50
    txtCCompras.MaxLength = 50
    txtEmail.MaxLength = 50
    cmdBusquedaClientes.Enabled = True
    CmdGuardar.Enabled = False
    cmdAgregar.Enabled = True
    CmdEliminar.Enabled = True
    CmdCerrar.Enabled = True
    cmdControles(0).Enabled = True
    cmdControles(1).Enabled = True
    cmdControles(2).Enabled = True
    cmdControles(3).Enabled = True
    
End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo & _
     a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set CATALOGO_CLIENTESMARKETING = Nothing
    Unload BUSQUEDA_CLIENTES
    Set BUSQUEDA_CLIENTES = Nothing
End Sub

Sub InhabilitaControles()
    txtNoCliente.Locked = False
    txtNombre.Locked = True
    txtDireccion.Locked = True
    txtNoInte.Locked = True
    txtCol.Locked = True
    txtCP.Locked = True
    txtDel.Locked = True
    txtEstado.Locked = True
    txtTel.Locked = True
    txtFax.Locked = True
    txtCCuentas.Locked = True
    txtCCompras.Locked = True
    txtEmail.Locked = True
    cmbAgente.Locked = True
    txtComentarios.Locked = True
    DTPicker7.Visible = False
    DTPicker8.Enabled = False
    txtFCAnterior.Locked = True
End Sub

Sub HabilitaControles()
    txtNombre.Locked = False
    'txtNombre.SetFocus
    txtDireccion.Locked = False
    txtNoInte.Locked = False
    txtCol.Locked = False
    txtCP.Locked = False
    txtDel.Locked = False
    txtEstado.Locked = False
    txtTel.Locked = False
    txtFax.Locked = False
    txtCCuentas.Locked = False
    txtCCompras.Locked = False
    txtEmail.Locked = False
    cmbAgente.Locked = False
    txtComentarios.Locked = False
    DTPicker7.Visible = False
    DTPicker8.Enabled = False
    txtFCAnterior.Visible = True
    txtFCAnterior.Enabled = False
    txtNoCliente.Locked = True
    txtFCAnterior.Enabled = False
    
End Sub

Private Sub cmbAgente_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cmbResultado_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtCCompras_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtDel_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtCCuentas_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtCol_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtCP_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtDireccion_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtEmail_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtFax_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtNoCliente_Validate(Cancel As Boolean)
    
    Editotext = 1

End Sub

Private Sub txtNoInte_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub txtTel_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Public Sub campo()

    Dim ElRecordset As String
     
    If Left(cmdModificar.Caption, 10) = "&Modificar" Then
        cmdModificar.Caption = "Cancelar"
        cmdModificar.Picture = Picture3.Picture
        cmdModificar.ToolTipText = "Cancelar"
      
        Set mi_recordset = New ADODB.Recordset
        
        'Cambiar propiedades de los controles
        'txtNoCliente.Enabled = False
        cmdAgregar.Enabled = False
        CmdEliminar.Enabled = False
        CmdCerrar.Enabled = False
        CmdGuardar.Enabled = True
        cmdControles(0).Enabled = False
        cmdControles(1).Enabled = False
        cmdControles(2).Enabled = False
        cmdControles(3).Enabled = False
        HabilitaControles
        cmbAgente.Locked = True
        cmdBusquedaClientes.Enabled = False
        txtNombre.SelLength = Len(txtNombre.Text)
        '   txtNombre.SetFocus
            
        Dim fBale As BClient

        Set fBale = New BClient
        'llama la pantalla del busqueda avanzada
      
        Call fBale.Cargar1(NameConecction)

        If NameConecction = "NO" Then
                                 
        Else
            
        End If
        
    ElseIf vbYes Then
        ''
        ''
 
        'Se cambia el nombre del boton e imagen
        cmdModificar.Caption = "&Modificar"
        cmdModificar.Picture = Picture2.Picture
        cmdModificar.ToolTipText = "Modificar un registro"
    
        'Cambiar propiedades de los controles
        InhabilitaControles
            
        OcultarControles
        cmdAgregar.Enabled = True
        cmdModificar.Enabled = True
        CmdEliminar.Enabled = True
        CmdCerrar.Enabled = True
        CmdGuardar.Enabled = False
        cmdBusquedaClientes.Enabled = True
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True
        txtNombre.Text = ""
        txtDireccion.Text = ""
        txtNoInte.Text = ""
        txtCol.Text = ""
        txtCP.Text = 0
        txtDel.Text = ""
        txtEstado.Text = ""
        txtTel.Text = ""
        txtFax.Text = ""
        txtCCuentas.Text = ""
        txtCCompras.Text = ""
        txtFCAnterior.Text = ""
        txtEmail.Text = ""
        '  cmbAgente.Text = ""
        '  cmbAgente.Clear
    
        LlenaCmbAgente
  
        'se vueve a realizar la consulta para buscar a algun cliente
        Set mi_recordset = New ADODB.Recordset
        
        'ist081009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT  C.NumCliente, C.NomCliente" & _
        '            ", C.Calle, C.Interior, C.CodigoPostal" & _
        '            ", C.Colonia, C.DelMpio, C.Estado, C.Telefono" & _
        '            ", C.Observaciones, C.Fax, C.Email, C.Contacto, C.CCompras " & _
        '            ", C.FCotizacion, C.FCAnterior, C.NumAgente, C.FCotizacion, C.FCAnterior, C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente" & _
        '            " FROM TAgentes as A, TClientes as C" & _
        '            " WHERE A.NumAgente=C.NumAgente" & _
        '            " ORDER BY C.NumCliente"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta16", mi_conexion, mi_recordset, False, False)
                
        'Entra a los procedimiento
     
        If mi_recordset.RecordCount > 0 Then
            llenados
            mi_recordset.Close
            Set mi_recordset = Nothing
      
        End If
    End If

End Sub

Public Sub MoverRegistro1()
  
    Set mi_recordset = New ADODB.Recordset

    'ist081009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT DISTINCT(C.NumCliente), C.NomCliente, C.Calle, C.Interior, C.CodigoPostal, C.Colonia, C.DelMpio, C.Estado, C.Telefono, C.CCompras, C.Fax, C.Email, C.Contacto, C.NumAgente,  C.Observaciones,  C.FInicial, C.FFinal, C.FPresentacion,C.FAlta, C.FCotizacion, FCAnterior, C.CUBaja, C.FBaja, C.FReactivacion, A.NombreAgente FROM TAgentes as A, TClientes as C WHERE  C.NumAgente=A.NumAgente ORDER BY C.NumCliente"
    '        .Open Options:=adCmdText
    '    End With

    Call usersesion.Consulta("Execute Consulta17", mi_conexion, mi_recordset, False, False)
    
    Dim registro As String
      
    ' On Error Resume Next
    mi_recordset.Find "NumCliente=" & Trim(txtNoCliente.Text) & ""
    
    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento
    
    Select Case registro

        Case 0: mi_recordset.MoveFirst

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast

        Case 3: mi_recordset.MoveLast
    End Select

End Sub

