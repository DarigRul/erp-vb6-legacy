VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form USUARIOS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Usuarios"
   ClientHeight    =   10440
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14730
   Icon            =   "frmusuarios.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   10440
   ScaleWidth      =   14730
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      ItemData        =   "frmusuarios.frx":0A02
      Left            =   3960
      List            =   "frmusuarios.frx":0A04
      Style           =   2  'Dropdown List
      TabIndex        =   91
      Top             =   360
      Width           =   2175
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmusuarios.frx":0A06
      MousePointer    =   99  'Custom
      Picture         =   "frmusuarios.frx":0D10
      Style           =   1  'Graphical
      TabIndex        =   45
      ToolTipText     =   "Salir de la Ventana"
      Top             =   7080
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmusuarios.frx":101A
      MousePointer    =   99  'Custom
      Picture         =   "frmusuarios.frx":1324
      Style           =   1  'Graphical
      TabIndex        =   44
      ToolTipText     =   "Eliminar un Registro"
      Top             =   5880
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmusuarios.frx":1790
      MousePointer    =   99  'Custom
      Picture         =   "frmusuarios.frx":1A9A
      Style           =   1  'Graphical
      TabIndex        =   42
      ToolTipText     =   "Buscar un Registro"
      Top             =   3480
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmusuarios.frx":1FDD
      MousePointer    =   99  'Custom
      Picture         =   "frmusuarios.frx":22E7
      Style           =   1  'Graphical
      TabIndex        =   41
      ToolTipText     =   "Guardar un Registro"
      Top             =   2280
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmusuarios.frx":27AE
      MousePointer    =   99  'Custom
      Picture         =   "frmusuarios.frx":2AB8
      Style           =   1  'Graphical
      TabIndex        =   40
      ToolTipText     =   "Agregar un Registro"
      Top             =   1080
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmusuarios.frx":2F52
      MousePointer    =   99  'Custom
      Picture         =   "frmusuarios.frx":325C
      Style           =   1  'Graphical
      TabIndex        =   43
      ToolTipText     =   "Modificar un Registro"
      Top             =   4680
      Width           =   855
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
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
      IMEMode         =   3  'DISABLE
      Left            =   7560
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   360
      Width           =   1815
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   240
      Picture         =   "frmusuarios.frx":36B2
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   49
      Top             =   1200
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   240
      Picture         =   "frmusuarios.frx":3B4C
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   51
      Top             =   4920
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   240
      Picture         =   "frmusuarios.frx":3FA2
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   50
      Top             =   2400
      Visible         =   0   'False
      Width           =   540
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmusuarios.frx":42AC
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   79
      Top             =   10170
      Width           =   14730
      _ExtentX        =   25982
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "07/11/2015"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   20320
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "05:53 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      Caption         =   "Permisos"
      Height          =   6975
      Left            =   1080
      TabIndex        =   48
      Top             =   960
      Width           =   9375
      Begin VB.CheckBox Check80 
         BackColor       =   &H00000000&
         Caption         =   "Fam. Géneros"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   105
         Top             =   4800
         Width           =   1395
      End
      Begin VB.CheckBox Check79 
         BackColor       =   &H00000000&
         Caption         =   "Gerentes"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   104
         Top             =   5940
         Width           =   1395
      End
      Begin VB.CheckBox Check78 
         BackColor       =   &H00000000&
         Caption         =   "Precios"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   103
         Top             =   5700
         Width           =   1395
      End
      Begin VB.CheckBox Check77 
         BackColor       =   &H00000000&
         Caption         =   "Fam. Composiciones"
         ForeColor       =   &H00B4C4D0&
         Height          =   435
         Left            =   120
         TabIndex        =   102
         Top             =   5280
         Width           =   1395
      End
      Begin VB.CheckBox Check76 
         BackColor       =   &H00000000&
         Caption         =   "Fam. Prendas"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   101
         Top             =   5040
         Width           =   1395
      End
      Begin VB.CheckBox Check75 
         BackColor       =   &H00000000&
         Caption         =   "Configuración Comprobantes Fiscales Digitales"
         ForeColor       =   &H00B4C4D0&
         Height          =   855
         Left            =   120
         TabIndex        =   100
         Top             =   3960
         Width           =   1395
      End
      Begin VB.CheckBox Check74 
         BackColor       =   &H00000000&
         Caption         =   "Pagos"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   99
         Top             =   1080
         Width           =   2055
      End
      Begin VB.CheckBox Check73 
         BackColor       =   &H00000000&
         Caption         =   "Pedidos Vs. Facturación"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   98
         Top             =   3720
         Width           =   2775
      End
      Begin VB.CheckBox Check72 
         BackColor       =   &H00000000&
         Caption         =   "Saldos por Cliente"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   97
         Top             =   3480
         Width           =   2775
      End
      Begin VB.CheckBox Check71 
         BackColor       =   &H00000000&
         Caption         =   "Control de Expedientes"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   96
         Top             =   3240
         Width           =   2775
      End
      Begin VB.CheckBox Check70 
         BackColor       =   &H00000000&
         Caption         =   "Resumen de Prendas Especiales"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   95
         Top             =   3000
         Width           =   2775
      End
      Begin VB.CheckBox Check69 
         BackColor       =   &H00000000&
         Caption         =   "Resumen de Prendas Facturadas"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   94
         Top             =   2760
         Width           =   2775
      End
      Begin VB.CheckBox Check68 
         BackColor       =   &H00000000&
         Caption         =   "Facturas Desglosadas"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   93
         Top             =   2520
         Width           =   2055
      End
      Begin VB.CheckBox Check67 
         BackColor       =   &H00000000&
         Caption         =   "Impuestos"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   92
         Top             =   3720
         Width           =   1395
      End
      Begin VB.CheckBox Check66 
         BackColor       =   &H00000000&
         Caption         =   "Liberación de Pedidos"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   90
         Top             =   3720
         Width           =   2055
      End
      Begin VB.CheckBox Check65 
         BackColor       =   &H00000000&
         Caption         =   "Pedidos X Vencer"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   89
         Top             =   3480
         Width           =   2055
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "frmusuarios.frx":44E0
         TabIndex        =   81
         Top             =   360
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   1320
         OleObjectBlob   =   "frmusuarios.frx":4550
         TabIndex        =   80
         Top             =   120
         Width           =   7815
      End
      Begin VB.CheckBox Check64 
         BackColor       =   &H00000000&
         Caption         =   "Hrs. X Cortador"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   78
         Top             =   3240
         Width           =   2055
      End
      Begin VB.CheckBox Check63 
         BackColor       =   &H00000000&
         Caption         =   "Hoja de Tonos"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   77
         Top             =   3000
         Width           =   2055
      End
      Begin VB.CheckBox Check62 
         BackColor       =   &H00000000&
         Caption         =   "Avances Produccion"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   76
         Top             =   2760
         Width           =   2055
      End
      Begin VB.CheckBox Check61 
         BackColor       =   &H00000000&
         Caption         =   "Rutas"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   75
         Top             =   3240
         Width           =   1395
      End
      Begin VB.CheckBox Check60 
         BackColor       =   &H00000000&
         Caption         =   "Procesos"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   74
         Top             =   3000
         Width           =   1395
      End
      Begin VB.CheckBox Check59 
         BackColor       =   &H00000000&
         Caption         =   "C Marketing"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   73
         Top             =   1320
         Width           =   1395
      End
      Begin VB.CheckBox Check58 
         BackColor       =   &H00000000&
         Caption         =   "C Recepcion"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   72
         Top             =   1080
         Width           =   1395
      End
      Begin VB.CheckBox Check56 
         BackColor       =   &H00000000&
         Caption         =   "Carga Producción"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   71
         Top             =   2040
         Width           =   2055
      End
      Begin VB.CheckBox Check55 
         BackColor       =   &H00000000&
         Caption         =   "Programa Produccion"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   70
         Top             =   2520
         Width           =   2055
      End
      Begin VB.CheckBox Check54 
         BackColor       =   &H00000000&
         Caption         =   "Captura Hrs."
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   69
         Top             =   2280
         Width           =   2055
      End
      Begin VB.CheckBox Check53 
         BackColor       =   &H00000000&
         Caption         =   "Explosión Archivos"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   68
         Top             =   1560
         Width           =   2055
      End
      Begin VB.CheckBox Check52 
         BackColor       =   &H00000000&
         Caption         =   "Ruta Estandar"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   67
         Top             =   1320
         Width           =   2055
      End
      Begin VB.CheckBox Check51 
         BackColor       =   &H00000000&
         Caption         =   "Generar Calendario"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   66
         Top             =   1800
         Width           =   2055
      End
      Begin VB.CheckBox Check48 
         BackColor       =   &H00000000&
         Caption         =   "Copia de Pedido"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   65
         Top             =   1800
         Width           =   1935
      End
      Begin VB.CheckBox Check49 
         BackColor       =   &H00000000&
         Caption         =   "O.P. Muestras"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   64
         Top             =   1080
         Width           =   2055
      End
      Begin VB.CheckBox Check50 
         BackColor       =   &H00000000&
         Caption         =   "Muestras"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   63
         Top             =   5520
         Width           =   2055
      End
      Begin VB.CheckBox Check46 
         BackColor       =   &H00000000&
         Caption         =   "Prendas"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   62
         Top             =   6420
         Width           =   1335
      End
      Begin VB.CheckBox Check47 
         BackColor       =   &H00000000&
         Caption         =   "Fichas Tec"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   61
         Top             =   6660
         Width           =   1335
      End
      Begin VB.CheckBox Check45 
         BackColor       =   &H00000000&
         Caption         =   "Notas de Crédito"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   60
         Top             =   2280
         Width           =   2055
      End
      Begin VB.CheckBox Check44 
         BackColor       =   &H00000000&
         Caption         =   "Notas de Crédito"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   59
         Top             =   1320
         Width           =   2055
      End
      Begin VB.CheckBox Check40 
         BackColor       =   &H00000000&
         Caption         =   "Identificación del Pedido"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   58
         Top             =   5040
         Width           =   2055
      End
      Begin VB.CheckBox Check41 
         BackColor       =   &H00000000&
         Caption         =   "Tallas del Personal"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   57
         Top             =   5280
         Width           =   2055
      End
      Begin VB.CheckBox Check42 
         BackColor       =   &H00000000&
         Caption         =   "Etiquetas"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   56
         Top             =   6000
         Width           =   2055
      End
      Begin VB.CheckBox Check43 
         BackColor       =   &H00000000&
         Caption         =   "Control de Bultos"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   55
         Top             =   6240
         Width           =   2055
      End
      Begin VB.CheckBox Check39 
         BackColor       =   &H00000000&
         Caption         =   "Parcialidades"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   39
         Top             =   2040
         Width           =   2055
      End
      Begin VB.CheckBox Check38 
         BackColor       =   &H00000000&
         Caption         =   "Facturas"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   38
         Top             =   1800
         Width           =   2055
      End
      Begin VB.CheckBox Check37 
         BackColor       =   &H00000000&
         Caption         =   "Parcialidades"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   37
         Top             =   840
         Width           =   2055
      End
      Begin VB.CheckBox Check36 
         BackColor       =   &H00000000&
         Caption         =   "Facturas"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   6240
         TabIndex        =   36
         Top             =   600
         Width           =   2055
      End
      Begin VB.CheckBox Check35 
         BackColor       =   &H00000000&
         Caption         =   "Ayuda Visual"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   35
         Top             =   5760
         Width           =   2055
      End
      Begin VB.CheckBox Check34 
         BackColor       =   &H00000000&
         Caption         =   "Ordenes de Producción"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   34
         Top             =   6480
         Width           =   2055
      End
      Begin VB.CheckBox Check33 
         BackColor       =   &H00000000&
         Caption         =   "Expedientes Recibidos"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   33
         Top             =   4800
         Width           =   2055
      End
      Begin VB.CheckBox Check32 
         BackColor       =   &H00000000&
         Caption         =   "Talla del Personal"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   32
         Top             =   840
         Width           =   2055
      End
      Begin VB.CheckBox Check30 
         BackColor       =   &H00000000&
         Caption         =   "Ayuda Visual"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   30
         Top             =   6480
         Width           =   1935
      End
      Begin VB.CheckBox Check29 
         BackColor       =   &H00000000&
         Caption         =   "Especial Montos X Sucursal"
         ForeColor       =   &H00B4C4D0&
         Height          =   435
         Left            =   1800
         TabIndex        =   29
         Top             =   6120
         Width           =   1935
      End
      Begin VB.CheckBox Check28 
         BackColor       =   &H00000000&
         Caption         =   "Especial Montos X R. Social"
         ForeColor       =   &H00B4C4D0&
         Height          =   495
         Left            =   1800
         TabIndex        =   28
         Top             =   5640
         Width           =   1935
      End
      Begin VB.CheckBox Check27 
         BackColor       =   &H00000000&
         Caption         =   "Especial X Montos"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   27
         Top             =   5400
         Width           =   1935
      End
      Begin VB.CheckBox Check26 
         BackColor       =   &H00000000&
         Caption         =   "General X Sucursal"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   26
         Top             =   5160
         Width           =   1935
      End
      Begin VB.CheckBox Check25 
         BackColor       =   &H00000000&
         Caption         =   "General X R. Social"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   25
         Top             =   4920
         Width           =   1935
      End
      Begin VB.CheckBox Check24 
         BackColor       =   &H00000000&
         Caption         =   "General"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   24
         Top             =   4680
         Width           =   1935
      End
      Begin VB.CheckBox Check23 
         BackColor       =   &H00000000&
         Caption         =   "Especial X Sucursal"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   23
         Top             =   4440
         Width           =   1935
      End
      Begin VB.CheckBox Check22 
         BackColor       =   &H00000000&
         Caption         =   "Especial X R. Social"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   22
         Top             =   4200
         Width           =   1935
      End
      Begin VB.CheckBox Check21 
         BackColor       =   &H00000000&
         Caption         =   "Especial"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   21
         Top             =   3960
         Width           =   1935
      End
      Begin VB.CheckBox Check20 
         BackColor       =   &H00000000&
         Caption         =   "Normal X Sucursal"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   20
         Top             =   3720
         Width           =   1935
      End
      Begin VB.CheckBox Check19 
         BackColor       =   &H00000000&
         Caption         =   "Normal X R. Social"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   19
         Top             =   3480
         Width           =   1935
      End
      Begin VB.CheckBox Check18 
         BackColor       =   &H00000000&
         Caption         =   "Normal"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   18
         Top             =   3240
         Width           =   1935
      End
      Begin VB.CheckBox Check17 
         BackColor       =   &H00000000&
         Caption         =   "Pedido X Sucursal"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   17
         Top             =   2760
         Width           =   1935
      End
      Begin VB.CheckBox Check16 
         BackColor       =   &H00000000&
         Caption         =   "Pedido X R. Social"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   16
         Top             =   2520
         Width           =   1935
      End
      Begin VB.CheckBox Check15 
         BackColor       =   &H00000000&
         Caption         =   "Pedido X Cliente"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   15
         Top             =   2280
         Width           =   1935
      End
      Begin VB.CheckBox Check14 
         BackColor       =   &H00000000&
         Caption         =   "Totales X R. Social"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   14
         Top             =   1560
         Width           =   1935
      End
      Begin VB.CheckBox Check13 
         BackColor       =   &H00000000&
         Caption         =   "Concentrado Especial"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   13
         Top             =   1320
         Width           =   1935
      End
      Begin VB.CheckBox Check12 
         BackColor       =   &H00000000&
         Caption         =   "Concentrado Normal"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   12
         Top             =   1080
         Width           =   1935
      End
      Begin VB.CheckBox Check11 
         BackColor       =   &H00000000&
         Caption         =   "Lista de Personal"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   11
         Top             =   840
         Width           =   1935
      End
      Begin VB.CheckBox Check10 
         BackColor       =   &H00000000&
         Caption         =   "Captura de pedido"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   10
         Top             =   600
         Width           =   1935
      End
      Begin VB.CheckBox Check9 
         BackColor       =   &H00000000&
         Caption         =   "Usuarios"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   3480
         Width           =   1395
      End
      Begin VB.CheckBox Check8 
         BackColor       =   &H00000000&
         Caption         =   "Telas"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   2760
         Width           =   1395
      End
      Begin VB.CheckBox Check7 
         BackColor       =   &H00000000&
         Caption         =   "PzasTrazo"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   2520
         Width           =   1395
      End
      Begin VB.CheckBox Check6 
         BackColor       =   &H00000000&
         Caption         =   "Sastres"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   6
         Top             =   2280
         Width           =   1395
      End
      Begin VB.CheckBox Check5 
         BackColor       =   &H00000000&
         Caption         =   "Prendas"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   2040
         Width           =   1395
      End
      Begin VB.CheckBox Check4 
         BackColor       =   &H00000000&
         Caption         =   "Materiales"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   4
         Top             =   1800
         Width           =   1395
      End
      Begin VB.CheckBox Check3 
         BackColor       =   &H00000000&
         Caption         =   "Forros"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   3
         Top             =   1560
         Width           =   1395
      End
      Begin VB.CheckBox Check2 
         BackColor       =   &H00000000&
         Caption         =   "C Contabilidad"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   2
         Top             =   840
         Width           =   1395
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H00000000&
         Caption         =   "Agentes"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   120
         TabIndex        =   1
         Top             =   600
         Width           =   1395
      End
      Begin VB.CheckBox Check31 
         BackColor       =   &H00000000&
         Caption         =   "Cierre del  Expediente"
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   3960
         TabIndex        =   31
         Top             =   600
         Width           =   2055
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   3960
         OleObjectBlob   =   "frmusuarios.frx":464E
         TabIndex        =   82
         Top             =   360
         Width           =   2055
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   1800
         OleObjectBlob   =   "frmusuarios.frx":46C0
         TabIndex        =   83
         Top             =   360
         Width           =   1935
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   255
         Left            =   6240
         OleObjectBlob   =   "frmusuarios.frx":4734
         TabIndex        =   84
         Top             =   360
         Width           =   2055
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
         Height          =   255
         Left            =   3960
         OleObjectBlob   =   "frmusuarios.frx":47AA
         TabIndex        =   85
         Top             =   4560
         Width           =   2055
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel9 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "frmusuarios.frx":4818
         TabIndex        =   86
         Top             =   6180
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel8 
         Height          =   255
         Left            =   1800
         OleObjectBlob   =   "frmusuarios.frx":4886
         TabIndex        =   87
         Top             =   2040
         Width           =   1935
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel7 
         Height          =   255
         Left            =   6240
         OleObjectBlob   =   "frmusuarios.frx":48F4
         TabIndex        =   88
         Top             =   1560
         Width           =   2055
      End
      Begin VB.Label Label8 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "Concentrados"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00B4C4D0&
         Height          =   255
         Left            =   1800
         TabIndex        =   52
         Top             =   3000
         Width           =   1935
      End
   End
   Begin VB.Image Image1 
      Height          =   6915
      Left            =   1080
      Picture         =   "frmusuarios.frx":4962
      Stretch         =   -1  'True
      Top             =   960
      Width           =   9330
   End
   Begin VB.Image Image7 
      Height          =   735
      Left            =   240
      Picture         =   "frmusuarios.frx":3463D
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2145
   End
   Begin VB.Label Label14 
      Caption         =   "Label14"
      Height          =   255
      Left            =   6840
      TabIndex        =   54
      Top             =   600
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label13 
      Caption         =   "Label13"
      Height          =   255
      Left            =   6240
      TabIndex        =   53
      Top             =   600
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Contraseña:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   6240
      TabIndex        =   47
      Top             =   360
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   3000
      TabIndex        =   46
      Top             =   360
      Width           =   975
   End
End
Attribute VB_Name = "USUARIOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'********************** PROGRAMA USUARIOS ****************************'
'********************************************************************************'
'Descripción: Programa que sirve para dar de alta, consultar, modificar a usuarios
'             en el cual se le asignan permisos para las opciones de los menus que
'             que se le deseen dar.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim mi_comando   As Command

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim rst          As ADODB.Recordset

Dim Query        As String

Dim f            As Integer

Dim registro     As Integer

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo     a la resolucion de su pantalla
    
    Ajusta Me
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    'Establece las propiedades iniciales de cada Control

    Text2.Text = ""
    Text2.MaxLength = 6
    Text2.Enabled = False
    
    For f = 1 To 79

        If f <> 57 Then
            Me.Controls("Check" & f).value = 0
        End If

    Next
    
    'Llenar Combo de Usuarios existentes.
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta667", mi_conexion, mi_recordset, False, False)
        
    While Not mi_recordset.EOF

        Me.Combo1.AddItem mi_recordset("Usuario").value
        mi_recordset.MoveNext

    Wend
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Frame1.Visible = False

End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo & _
     a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set USUARIOS = Nothing
End Sub

Private Sub cmdAgregar_Click()

    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then

        Dim i As Integer
        
        'Consulta para traer al Usuario de la BD
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta668 '" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)
    
        Set Label13.DataSource = mi_recordset
        Label13.DataField = "Usuario"
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If Combo1.Text = "" Then
            MsgBox "Introduce el nombre de un usuario", vbExclamation + vbOKOnly
            Combo1.SetFocus
        Else

            'Si el usuario no existe
            If Label13 = "" Then

                'Contraseña para poder ingresar un usuario nuevo
                Dim Borra As String

                Do
                    Borra = InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  agregar.", Space(22) & "¡Uniformes Altima ! ")

                    If Borra <> "ADDUSUA" Then
                        MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
                    End If

                Loop Until Trim(Borra) = "" Or Trim(Borra) = "ADDUSUA"
                     
                If Trim(Borra) = "" Then
                    MsgBox "Se ha cancelado la acción para agregar.", vbExclamation, "Uniformes Altima"
                ElseIf Trim(Borra) = "ADDUSUA" Then
                    
                    'Cambiar el nombre al Botón
                    cmdAgregar.Caption = "Cancelar"
                    cmdAgregar.Picture = Picture3.Picture
                    cmdAgregar.ToolTipText = "Cancelar"
                    'Cambiar las propiedades de los controles
                    Combo1.Enabled = False
                    Text2.Enabled = True
                    Text2.SetFocus
                    Frame1.Visible = True
                    cmdBuscar.Enabled = False
                    cmdModificar.Enabled = False
                    cmdEliminar.Enabled = False
                    cmdCerrar.Enabled = False
                End If

            Else
                'El usuario ya existe
                MsgBox "El nombre de usuario que escribio ya esta dado de alta, por favor escriba otro nombre de usuario que no exista.", vbCritical + vbOKOnly
                Combo1.SetFocus
            End If
        End If
    
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambia de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        Text2.Text = ""
        Combo1.Enabled = True
        Text2.Enabled = False
        
        For f = 1 To 79

            If f <> 57 Then
                Me.Controls("Check" & f).value = 0
            End If

        Next
    
        Frame1.Visible = False
        cmdBuscar.Enabled = True
        cmdModificar.Enabled = True
        cmdEliminar.Enabled = True
        cmdCerrar.Enabled = True
        Combo1.SetFocus
    End If

End Sub

Private Sub cmdGuardar_Click()

    If Combo1.Text = "" Or cmdBuscar.Enabled = True Then
        MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
        Combo1.SetFocus
    Else
        'Consulta para saber si el usuario ya existe
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta669 '" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)

        Set Label14.DataSource = mi_recordset
        Label14.DataField = "Usuario"
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Si el usuario ya existe
        If Label14 <> "" Then
            MsgBox ("El usuario ya existe, no se puede Guardar"), vbCritical, "Error al Guardar el Pedido"
        Else

            'El usuario no existe
            If Text2.Text = "" Then
                MsgBox "Introduce tu contraseña", vbInformation + vbOKOnly

                Exit Sub
            
            Else
                'Agrega un usuario
                Set mi_comando = New ADODB.Command
                
                Query = "Execute Agregar105 "
                Query = Query & "'" & Combo1.Text & "',"
                Query = Query & "'" & Text2.Text & "'"
                '                Query = Query & "" & Check1.value & ","
                '                Query = Query & "" & Check2.value & ","
                '                Query = Query & "" & Check3.value & ","
                '                Query = Query & "" & Check4.value & ","
                '                Query = Query & "" & Check5.value & ","
                '                Query = Query & "" & Check6.value & ","
                '                Query = Query & "" & Check7.value & ","
                '                Query = Query & "" & Check8.value & ","
                '                Query = Query & "" & Check9.value & ","
                '                Query = Query & "" & Check10.value & ","
                '                Query = Query & "" & Check11.value & ","
                '                Query = Query & "" & Check12.value & ","
                '                Query = Query & "" & Check13.value & ","
                '                Query = Query & "" & Check14.value & ","
                '                Query = Query & "" & Check15.value & ","
                '                Query = Query & "" & Check16.value & ","
                '                Query = Query & "" & Check17.value & ","
                '                Query = Query & "" & Check18.value & ","
                '                Query = Query & "" & Check19.value & ","
                '                Query = Query & "" & Check20.value & ","
                '                Query = Query & "" & Check21.value & ","
                '                Query = Query & "" & Check22.value & ","
                '                Query = Query & "" & Check23.value & ","
                '                Query = Query & "" & Check24.value & ","
                '                Query = Query & "" & Check25.value & ","
                '                Query = Query & "" & Check26.value & ","
                '                Query = Query & "" & Check27.value & ","
                '                Query = Query & "" & Check28.value & ","
                '                Query = Query & "" & Check29.value & ","
                '                Query = Query & "" & Check30.value & ","
                '                Query = Query & "" & Check31.value & ","
                '                Query = Query & "" & Check32.value & ","
                '                Query = Query & "" & Check33.value & ","
                '                Query = Query & "" & Check34.value & ","
                '                Query = Query & "" & Check35.value & ","
                '                Query = Query & "" & Check36.value & ","
                '                Query = Query & "" & Check37.value & ","
                '                Query = Query & "" & Check38.value & ","
                '                Query = Query & "" & Check39.value & ","
                '                Query = Query & "" & Check40.value & ","
                '                Query = Query & "" & Check41.value & ","
                '                Query = Query & "" & Check42.value & ","
                '                Query = Query & "" & Check43.value & ","
                '                Query = Query & "" & Check44.value & ","
                '                Query = Query & "" & Check45.value & ","
                '                Query = Query & "" & Check46.value & ","
                '                Query = Query & "" & Check47.value & ","
                '                Query = Query & "" & Check48.value & ","
                '                Query = Query & "" & Check49.value & ","
                '                Query = Query & "" & Check50.value & ","
                '                Query = Query & "" & Check52.value & ","
                '                Query = Query & "" & Check53.value & ","
                '                Query = Query & "" & Check51.value & ","
                '                Query = Query & "" & Check56.value & ","
                '                Query = Query & "" & Check54.value & ","
                '                Query = Query & "" & Check55.value & ","
                '                Query = Query & "" & Check58.value & ","
                '                Query = Query & "" & Check59.value & ","
                '                Query = Query & "" & Check60.value & ","
                '                Query = Query & "" & Check61.value & ","
                '                Query = Query & "" & Check62.value & ","
                '                Query = Query & "" & Check63.value & ","
                '                Query = Query & "" & Check64.value & ","
                '                Query = Query & "" & Check65.value & ","
                '                Query = Query & "" & Check66.value & ","
                '                Query = Query & "" & Check67.value & ","
                '                Query = Query & "" & Check68.value & ","
                '                Query = Query & "" & Check69.value & ","
                '                Query = Query & "" & Check70.value & ","
                '                Query = Query & "" & Check71.value & ","
                '                Query = Query & "" & Check72.value & ","
                '                Query = Query & "" & Check73.value & ","
                '                Query = Query & "" & Check74.value & ","
                '                Query = Query & "" & Check75.value & ","
                '                Query = Query & "" & Check76.value & ","
                '                Query = Query & "" & Check77.value & ","
                '                Query = Query & "" & Check78.value & ","
                '                Query = Query & "" & Check79.value & ","
                '                Query = Query & "" & Check80.value & ""
                
                registro = 0
                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
            
                If registro > 0 Then
                    MsgBox "El Usuario ha sido agregado", vbInformation + vbOKOnly
                    cmdAgregar.Caption = "&Agregar"
                    cmdAgregar.Picture = Picture1.Picture
                    cmdAgregar.ToolTipText = "Agregar un Registro"
                    Text2.Text = ""
                    Combo1.Enabled = True
                    Text2.Enabled = False
                    
                    For f = 1 To 79

                        If f <> 57 Then
                            Me.Controls("Check" & f).value = 0
                        End If

                    Next
    
                    Frame1.Visible = False
                    cmdBuscar.Enabled = True
                    cmdModificar.Enabled = True
                    cmdEliminar.Enabled = True
                    cmdCerrar.Enabled = True
                    Combo1.SetFocus
                End If
            End If
        End If
    End If

End Sub

Private Sub cmdBuscar_Click()
        
    If Combo1.Text = "" Then
        MsgBox "Introduce un usuario a buscar", vbExclamation + vbOKOnly
        Combo1.SetFocus
    Else

        If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
            
            'Consulta para buscar el usuario y sus accesos
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta670 '" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)
            
            'Si no hay registros relacionados
            If mi_recordset.BOF Then
                MsgBox "El usuario: " & Combo1.Text & " que busca no existe", vbCritical, "Error al buscar el usuario"
                Combo1.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                'Si hay datos
                cmdBuscar.Caption = "Cancelar"
                cmdBuscar.Picture = Picture3.Picture
                cmdBuscar.ToolTipText = "Cancelar"
                Combo1.Enabled = False
                Text2.Enabled = True
                Frame1.Visible = True
                cmdAgregar.Enabled = False
                cmdGuardar.Enabled = False
                cmdCerrar.Enabled = False
              
                Text2.Text = mi_recordset("Clave").value
                '                Check1.value = mi_recordset("Agentes").value
                '                Check2.value = mi_recordset("Clientes").value
                '                Check3.value = mi_recordset("Forros").value
                '                Check4.value = mi_recordset("Materiales").value
                '                Check5.value = mi_recordset("Prendas").value
                '                Check6.value = mi_recordset("Sastres").value
                '                Check7.value = mi_recordset("PzasTrazo").value
                '                Check8.value = mi_recordset("Telas").value
                '                Check9.value = mi_recordset("Usuarios").value
                '                Check10.value = mi_recordset("CPedido").value
                '                Check11.value = mi_recordset("LPersonal").value
                '                Check12.value = mi_recordset("CNormal").value
                '                Check13.value = mi_recordset("CEspecial").value
                '                Check14.value = mi_recordset("TotalesXRZ").value
                '                Check15.value = mi_recordset("RPXCliente").value
                '                Check16.value = mi_recordset("RPXRZ").value
                '                Check17.value = mi_recordset("RPXSucursal").value
                '                Check18.value = mi_recordset("RCNormal").value
                '                Check19.value = mi_recordset("RCNormalXRZ").value
                '                Check20.value = mi_recordset("RCNormalXSucursal").value
                '                Check21.value = mi_recordset("RCEspecial").value
                '                Check22.value = mi_recordset("RCEspecialXRZ").value
                '                Check23.value = mi_recordset("RCEspecialXSucursal").value
                '                Check24.value = mi_recordset("RCGeneral").value
                '                Check25.value = mi_recordset("RCGeneralXRZ").value
                '                Check26.value = mi_recordset("RCGeneralXSucursal").value
                '                Check27.value = mi_recordset("RCEMontos").value
                '                Check28.value = mi_recordset("RCEMontosXRZ").value
                '                Check29.value = mi_recordset("RCEMontosXSucursal").value
                '                Check30.value = mi_recordset("REAyudaVisual").value
                '                Check31.value = mi_recordset("CierrePed").value
                '                Check32.value = mi_recordset("TallaPersonal").value
                '                Check33.value = mi_recordset("RExpRec").value
                '                Check34.value = mi_recordset("ROrdenProd").value
                '                Check35.value = mi_recordset("RPAyudaVisual").value
                '                Check36.value = mi_recordset("Facturas").value
                '                Check37.value = mi_recordset("Parcialidades").value
                '                Check38.value = mi_recordset("RFacturas").value
                '                Check39.value = mi_recordset("RParcialidades").value
                '                Check40.value = mi_recordset("RPIdentificacion").value
                '                Check41.value = mi_recordset("RPTallas").value
                '                Check42.value = mi_recordset("RPEtiquetas").value
                '                Check43.value = mi_recordset("RPBultos").value
                '                Check44.value = mi_recordset("NotasCredito").value
                '                Check45.value = mi_recordset("RNotasCredito").value
                '                Check46.value = mi_recordset("RCPrendas").value
                '                Check47.value = mi_recordset("RCFichas").value
                '                Check48.value = mi_recordset("CopiaPedido").value
                '                Check49.value = mi_recordset("Muestras").value
                '                Check50.value = mi_recordset("RPMuestras").value
                '                Check52.value = mi_recordset("RutaEstandar").value
                '                Check53.value = mi_recordset("ExplosionArchivos").value
                '                Check51.value = mi_recordset("GenerarCal").value
                '                Check56.value = mi_recordset("CargaProd").value
                '                Check54.value = mi_recordset("CapturaHrs").value
                '                Check55.value = mi_recordset("ProgramaProd").value
                '                Check58.value = mi_recordset("ClientesCotizacion").value
                '                Check59.value = mi_recordset("ClientesMarketing").value
                '                Check60.value = mi_recordset("Procesos").value
                '                Check61.value = mi_recordset("Rutas").value
                '                Check62.value = mi_recordset("AvancesProd").value
                '                Check63.value = mi_recordset("HojaTonos").value
                '                Check64.value = mi_recordset("HrsCortador").value
                '                Check65.value = mi_recordset("PedidosVencidos").value
                '                Check66.value = mi_recordset("LiberaPedidos").value
                '                Check67.value = mi_recordset("Impuestos").value
                '                Check68.value = mi_recordset("RFacDes").value
                '                Check69.value = mi_recordset("RRePrenFact").value
                '                Check70.value = mi_recordset("RRePrenEsp").value
                '                Check71.value = mi_recordset("RControlExp").value
                '                Check72.value = mi_recordset("RSdoClie").value
                '                Check73.value = mi_recordset("RPedVsFact").value
                '                Check74.value = mi_recordset("Pagos").value
                '                Check75.value = mi_recordset("CFD").value
                '                Check76.value = mi_recordset("FamPrendas").value
                '                Check77.value = mi_recordset("FamComposiciones").value
                '                Check78.value = mi_recordset("Precios").value
                '                Check79.value = mi_recordset("Gerentes").value
                '                Check80.value = mi_recordset("FamGeneros").value
                
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                Text2.SelLength = Len(Text2.Text)
                Text2.SetFocus
            End If
        
        ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture2.Picture
            cmdBuscar.ToolTipText = "Buscar un Registro"
            Text2.Text = ""
            Combo1.Enabled = True
            Text2.Enabled = False
            
            For f = 1 To 79

                If f <> 57 Then
                    Me.Controls("Check" & f).value = 0
                End If

            Next
            
            Frame1.Visible = False
            cmdAgregar.Enabled = True
            cmdGuardar.Enabled = True
            cmdCerrar.Enabled = True
            Combo1.SetFocus
        End If
    End If

End Sub

Private Sub cmdModificar_Click()
        
    If Combo1.Text = "" Or cmdAgregar.Enabled = True Then
        MsgBox "Verifique que exista el usuario y que contenga datos", vbExclamation, "Aviso"
    Else

        If Text2.Text = "" Then
            MsgBox "Introduce tu contraseña", vbInformation + vbOKOnly

            Exit Sub

        Else

            'Contraseña de acceso para poder modificar un Usuario
            Dim Borra As String

            Do
                Borra = InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  modificar.", Space(22) & "¡Uniformes Altima ! ")

                If Borra <> "UPTUSUA" Then
                    MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
                End If

            Loop Until Trim(Borra) = "" Or Trim(Borra) = "UPTUSUA"
                 
            If Trim(Borra) = "" Then
                MsgBox "Se ha cancelado la acción para modificar.", vbExclamation, "Uniformes Altima"
            ElseIf Trim(Borra) = "UPTUSUA" Then
                
                'Actualizar usuario
                Set mi_comando = New ADODB.Command
                
                Query = "Execute Actualizar145 "
                Query = Query & "'" & Combo1.Text & "',"
                Query = Query & "'" & Text2.Text & "'"
                '                Query = Query & "" & Check1.value & ","
                '                Query = Query & "" & Check2.value & ","
                '                Query = Query & "" & Check3.value & ","
                '                Query = Query & "" & Check4.value & ","
                '                Query = Query & "" & Check5.value & ","
                '                Query = Query & "" & Check6.value & ","
                '                Query = Query & "" & Check7.value & ","
                '                Query = Query & "" & Check8.value & ","
                '                Query = Query & "" & Check9.value & ","
                '                Query = Query & "" & Check10.value & ","
                '                Query = Query & "" & Check11.value & ","
                '                Query = Query & "" & Check12.value & ","
                '                Query = Query & "" & Check13.value & ","
                '                Query = Query & "" & Check14.value & ","
                '                Query = Query & "" & Check15.value & ","
                '                Query = Query & "" & Check16.value & ","
                '                Query = Query & "" & Check17.value & ","
                '                Query = Query & "" & Check18.value & ","
                '                Query = Query & "" & Check19.value & ","
                '                Query = Query & "" & Check20.value & ","
                '                Query = Query & "" & Check21.value & ","
                '                Query = Query & "" & Check22.value & ","
                '                Query = Query & "" & Check23.value & ","
                '                Query = Query & "" & Check24.value & ","
                '                Query = Query & "" & Check25.value & ","
                '                Query = Query & "" & Check26.value & ","
                '                Query = Query & "" & Check27.value & ","
                '                Query = Query & "" & Check28.value & ","
                '                Query = Query & "" & Check29.value & ","
                '                Query = Query & "" & Check30.value & ","
                '                Query = Query & "" & Check31.value & ","
                '                Query = Query & "" & Check32.value & ","
                '                Query = Query & "" & Check33.value & ","
                '                Query = Query & "" & Check34.value & ","
                '                Query = Query & "" & Check35.value & ","
                '                Query = Query & "" & Check36.value & ","
                '                Query = Query & "" & Check37.value & ","
                '                Query = Query & "" & Check38.value & ","
                '                Query = Query & "" & Check39.value & ","
                '                Query = Query & "" & Check40.value & ","
                '                Query = Query & "" & Check41.value & ","
                '                Query = Query & "" & Check42.value & ","
                '                Query = Query & "" & Check43.value & ","
                '                Query = Query & "" & Check44.value & ","
                '                Query = Query & "" & Check45.value & ","
                '                Query = Query & "" & Check46.value & ","
                '                Query = Query & "" & Check47.value & ","
                '                Query = Query & "" & Check48.value & ","
                '                Query = Query & "" & Check49.value & ","
                '                Query = Query & "" & Check50.value & ","
                '                Query = Query & "" & Check52.value & ","
                '                Query = Query & "" & Check53.value & ","
                '                Query = Query & "" & Check51.value & ","
                '                Query = Query & "" & Check56.value & ","
                '                Query = Query & "" & Check54.value & ","
                '                Query = Query & "" & Check55.value & ","
                '                Query = Query & "" & Check58.value & ","
                '                Query = Query & "" & Check59.value & ","
                '                Query = Query & "" & Check60.value & ","
                '                Query = Query & "" & Check61.value & ","
                '                Query = Query & "" & Check62.value & ","
                '                Query = Query & "" & Check63.value & ","
                '                Query = Query & "" & Check64.value & ","
                '                Query = Query & "" & Check65.value & ","
                '                Query = Query & "" & Check66.value & ","
                '                Query = Query & "" & Check67.value & ","
                '                Query = Query & "" & Check68.value & ","
                '                Query = Query & "" & Check69.value & ","
                '                Query = Query & "" & Check70.value & ","
                '                Query = Query & "" & Check71.value & ","
                '                Query = Query & "" & Check72.value & ","
                '                Query = Query & "" & Check73.value & ","
                '                Query = Query & "" & Check74.value & ","
                '                Query = Query & "" & Check75.value & ","
                '                Query = Query & "" & Check76.value & ","
                '                Query = Query & "" & Check77.value & ","
                '                Query = Query & "" & Check78.value & ","
                '                Query = Query & "" & Check79.value & ","
                '                Query = Query & "" & Check80.value & ""
                
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
                If registro > 0 Then
                    MsgBox "El Usuario ha sido modificado", vbInformation + vbOKOnly
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    Text2.Text = ""
                    Combo1.Enabled = True
                    Text2.Enabled = False
                    
                    For f = 1 To 79

                        If f <> 57 Then
                            Me.Controls("Check" & f).value = 0
                        End If

                    Next
    
                    Frame1.Visible = False
                    cmdBuscar.Enabled = True
                    cmdAgregar.Enabled = True
                    cmdModificar.Enabled = True
                    cmdGuardar.Enabled = True
                    cmdCerrar.Enabled = True
                    Combo1.SetFocus
                End If
            End If
        End If
    End If

End Sub

Private Sub cmdEliminar_Click()
        
    If Combo1.Text = "" Or cmdAgregar.Enabled = True Then
        MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
    Else

        If MsgBox("¿Esta seguro que desea eliminar el usuario?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

            'Contraseña de acceso para poder eliminar un Usuario
            Dim Borra As String

            Do
                Borra = InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  eliminar.", Space(22) & "¡Uniformes Altima ! ")

                If Borra <> "DELUSUA" Then
                    MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
                End If

            Loop Until Trim(Borra) = "" Or Trim(Borra) = "DELUSUA"
                 
            If Trim(Borra) = "" Then
                MsgBox "Se ha cancelado la acción para eliminar.", vbExclamation, "Uniformes Altima"
            ElseIf Trim(Borra) = "DELUSUA" Then
                
                'Comando que elimina un regsitro
                On Error Resume Next
                
                Query = "Execute Eliminar105 '" & Combo1.Text & "'"
                
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
                
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                Text2.Text = ""
                Combo1.Enabled = True
                Text2.Enabled = False
                
                For f = 1 To 79

                    If f <> 57 Then
                        Me.Controls("Check" & f).value = 0
                    End If

                Next
    
                Frame1.Visible = False
                cmdBuscar.Enabled = True
                cmdAgregar.Enabled = True
                cmdModificar.Enabled = True
                cmdGuardar.Enabled = True
                cmdCerrar.Enabled = True
                Combo1.SetFocus
            End If
        End If
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Unload Me
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyF12 And Shift = 1 Then
        If Text2.SelLength = Len(Text2.Text) Then
            Text2.PasswordChar = ""
        Else
            Text2.PasswordChar = "*"
        End If

    Else
        Text2.PasswordChar = "*"
    End If

End Sub
