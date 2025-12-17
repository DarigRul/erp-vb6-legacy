VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form Facturas 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Facturas"
   ClientHeight    =   8670
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12015
   Icon            =   "frmfacturas.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8670
   ScaleWidth      =   12015
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.ComboBox Combo6 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   2
      Left            =   3720
      TabIndex        =   157
      Top             =   2160
      Width           =   1035
   End
   Begin VB.TextBox Text22 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   2
      Left            =   6300
      MaxLength       =   20
      TabIndex        =   156
      Top             =   2160
      Width           =   795
   End
   Begin VB.ComboBox Combo6 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   1
      Left            =   8580
      TabIndex        =   153
      Top             =   1800
      Width           =   1035
   End
   Begin VB.TextBox Text22 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   1
      Left            =   11160
      MaxLength       =   20
      TabIndex        =   152
      Top             =   1800
      Width           =   735
   End
   Begin VB.TextBox Text22 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   0
      Left            =   6300
      MaxLength       =   20
      TabIndex        =   151
      Top             =   1800
      Width           =   795
   End
   Begin VB.ComboBox Combo8 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   2
      Left            =   4920
      TabIndex        =   148
      Top             =   6840
      Width           =   915
   End
   Begin VB.ComboBox Combo8 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   1
      Left            =   4920
      TabIndex        =   147
      Top             =   6480
      Width           =   915
   End
   Begin VB.ComboBox Combo8 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      Left            =   4920
      TabIndex        =   146
      Top             =   6120
      Width           =   915
   End
   Begin VB.ComboBox Combo6 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      Left            =   3720
      TabIndex        =   140
      Top             =   1800
      Width           =   1035
   End
   Begin VB.ComboBox Combo5 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   10440
      TabIndex        =   137
      Top             =   1440
      Width           =   1455
   End
   Begin VB.TextBox Text19 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1200
      TabIndex        =   1
      Top             =   1080
      Width           =   975
   End
   Begin VB.CheckBox Check5 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Nuevos"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   7920
      TabIndex        =   119
      Top             =   120
      Width           =   1215
   End
   Begin VB.CheckBox Check6 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Anteriores"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   7920
      TabIndex        =   118
      Top             =   360
      Width           =   1215
   End
   Begin VB.ComboBox Combo4 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   3840
      TabIndex        =   5
      Top             =   1080
      Width           =   3735
   End
   Begin VB.CommandButton CmdCalcula 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Calcula"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmfacturas.frx":9F8A
      MousePointer    =   99  'Custom
      Picture         =   "frmfacturas.frx":A294
      Style           =   1  'Graphical
      TabIndex        =   83
      ToolTipText     =   "Salir de la Ventana"
      Top             =   3720
      Width           =   735
   End
   Begin VB.TextBox Text18 
      Alignment       =   1  'Right Justify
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
      ForeColor       =   &H80000006&
      Height          =   285
      Left            =   9960
      TabIndex        =   79
      Top             =   7560
      Width           =   1935
   End
   Begin VB.TextBox Text17 
      Alignment       =   1  'Right Justify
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
      ForeColor       =   &H80000006&
      Height          =   285
      Left            =   7680
      TabIndex        =   78
      Top             =   7560
      Width           =   1335
   End
   Begin VB.TextBox Text16 
      Alignment       =   1  'Right Justify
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
      ForeColor       =   &H80000006&
      Height          =   285
      Left            =   5280
      TabIndex        =   77
      Top             =   7560
      Width           =   1695
   End
   Begin VB.TextBox Text15 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000006&
      Height          =   285
      Index           =   3
      Left            =   10500
      TabIndex        =   44
      Top             =   6840
      Width           =   1395
   End
   Begin VB.TextBox Text15 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   2
      Left            =   9180
      TabIndex        =   43
      Top             =   6840
      Width           =   1335
   End
   Begin VB.TextBox Text15 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   1
      Left            =   5760
      TabIndex        =   42
      Top             =   6840
      Width           =   3435
   End
   Begin VB.TextBox Text14 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000006&
      Height          =   285
      Index           =   3
      Left            =   10500
      TabIndex        =   40
      Top             =   6480
      Width           =   1395
   End
   Begin VB.TextBox Text14 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   2
      Left            =   9180
      TabIndex        =   39
      Top             =   6480
      Width           =   1335
   End
   Begin VB.TextBox Text14 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   1
      Left            =   5760
      TabIndex        =   38
      Top             =   6480
      Width           =   3435
   End
   Begin VB.TextBox Text15 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   0
      Left            =   4080
      TabIndex        =   41
      Top             =   6840
      Width           =   855
   End
   Begin VB.TextBox Text14 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   0
      Left            =   4080
      TabIndex        =   37
      Top             =   6480
      Width           =   855
   End
   Begin VB.TextBox Text13 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000007&
      Height          =   285
      Index           =   3
      Left            =   10500
      TabIndex        =   36
      Top             =   6120
      Width           =   1395
   End
   Begin VB.TextBox Text13 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   2
      Left            =   9180
      TabIndex        =   35
      Top             =   6120
      Width           =   1335
   End
   Begin VB.TextBox Text13 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   1
      Left            =   5760
      TabIndex        =   34
      Top             =   6120
      Width           =   3435
   End
   Begin VB.TextBox Text13 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   0
      Left            =   4080
      TabIndex        =   33
      Top             =   6120
      Width           =   855
   End
   Begin VB.TextBox Text12 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   2
      Left            =   2040
      TabIndex        =   32
      Top             =   7560
      Width           =   1815
   End
   Begin VB.TextBox Text12 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   1
      Left            =   1320
      TabIndex        =   31
      Top             =   7560
      Width           =   735
   End
   Begin VB.TextBox Text12 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000006&
      Height          =   285
      Index           =   0
      Left            =   960
      TabIndex        =   30
      Top             =   7560
      Width           =   375
   End
   Begin VB.TextBox Text11 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   2
      Left            =   2040
      TabIndex        =   29
      Top             =   7200
      Width           =   1815
   End
   Begin VB.TextBox Text11 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   1
      Left            =   1320
      TabIndex        =   28
      Top             =   7200
      Width           =   735
   End
   Begin VB.TextBox Text10 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   2
      Left            =   2040
      TabIndex        =   26
      Top             =   6840
      Width           =   1815
   End
   Begin VB.TextBox Text10 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   1
      Left            =   1320
      TabIndex        =   25
      Top             =   6840
      Width           =   735
   End
   Begin VB.TextBox Text9 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   2
      Left            =   2040
      TabIndex        =   23
      Top             =   6480
      Width           =   1815
   End
   Begin VB.TextBox Text9 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   1
      Left            =   1320
      TabIndex        =   22
      Top             =   6480
      Width           =   735
   End
   Begin VB.TextBox Text5 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   3840
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   6
      Top             =   1440
      Width           =   5655
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmfacturas.frx":A59E
      MousePointer    =   99  'Custom
      Picture         =   "frmfacturas.frx":A8A8
      Style           =   1  'Graphical
      TabIndex        =   52
      ToolTipText     =   "Salir de la Ventana"
      Top             =   7080
      Width           =   735
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Anular"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmfacturas.frx":ABB2
      MousePointer    =   99  'Custom
      Picture         =   "frmfacturas.frx":AEBC
      Style           =   1  'Graphical
      TabIndex        =   51
      ToolTipText     =   "Eliminar un Registro"
      Top             =   6240
      Width           =   735
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmfacturas.frx":B1C6
      MousePointer    =   99  'Custom
      Picture         =   "frmfacturas.frx":B4D0
      Style           =   1  'Graphical
      TabIndex        =   50
      ToolTipText     =   "Modificar el Registro"
      Top             =   5400
      Width           =   735
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmfacturas.frx":B925
      MousePointer    =   99  'Custom
      Picture         =   "frmfacturas.frx":BC2F
      Style           =   1  'Graphical
      TabIndex        =   49
      ToolTipText     =   "Guardar un Registro"
      Top             =   2880
      Width           =   735
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmfacturas.frx":C0F6
      MousePointer    =   99  'Custom
      Picture         =   "frmfacturas.frx":C400
      Style           =   1  'Graphical
      TabIndex        =   48
      ToolTipText     =   "Buscar un Registro"
      Top             =   4560
      Width           =   735
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmfacturas.frx":C943
      MousePointer    =   99  'Custom
      Picture         =   "frmfacturas.frx":CC4D
      Style           =   1  'Graphical
      TabIndex        =   47
      ToolTipText     =   "Agregar un Registro"
      Top             =   2040
      Width           =   735
   End
   Begin VB.TextBox Text8 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   2
      Left            =   2040
      TabIndex        =   20
      Top             =   6120
      Width           =   1815
   End
   Begin VB.TextBox Text8 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Index           =   1
      Left            =   1320
      TabIndex        =   19
      Top             =   6120
      Width           =   735
   End
   Begin VB.TextBox Text11 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000006&
      Height          =   285
      Index           =   0
      Left            =   960
      TabIndex        =   27
      Top             =   7200
      Width           =   375
   End
   Begin VB.TextBox Text10 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000006&
      Height          =   285
      Index           =   0
      Left            =   960
      TabIndex        =   24
      Top             =   6840
      Width           =   375
   End
   Begin VB.TextBox Text9 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000006&
      Height          =   285
      Index           =   0
      Left            =   960
      TabIndex        =   21
      Top             =   6480
      Width           =   375
   End
   Begin VB.TextBox Text8 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H80000006&
      Height          =   285
      Index           =   0
      Left            =   960
      TabIndex        =   18
      Top             =   6120
      Width           =   375
   End
   Begin VB.TextBox Text4 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   10560
      TabIndex        =   12
      Top             =   1080
      Width           =   1335
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   9720
      TabIndex        =   10
      Top             =   1080
      Width           =   735
   End
   Begin VB.CheckBox Check4 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Monto"
      Height          =   255
      Left            =   10800
      TabIndex        =   11
      Top             =   720
      Width           =   855
   End
   Begin VB.CheckBox Check3 
      BackColor       =   &H00E0D3C5&
      Caption         =   "%"
      Height          =   255
      Left            =   9840
      TabIndex        =   9
      Top             =   720
      Width           =   495
   End
   Begin VB.CheckBox Check2 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Foraneos"
      Height          =   255
      Left            =   8400
      TabIndex        =   8
      Top             =   1080
      Width           =   1095
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Locales"
      Height          =   255
      Left            =   8400
      TabIndex        =   7
      Top             =   720
      Width           =   1095
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   3000
      TabIndex        =   4
      Top             =   720
      Width           =   4575
   End
   Begin VB.TextBox Text2 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1080
      TabIndex        =   2
      Top             =   1440
      Width           =   1095
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1080
      TabIndex        =   0
      Top             =   720
      Width           =   1095
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3075
      Left            =   960
      TabIndex        =   71
      Top             =   2520
      Width           =   10935
      _ExtentX        =   19288
      _ExtentY        =   5424
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "frmfacturas.frx":D0E7
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid4"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid2"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Text6"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Combo3"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Text7"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Combo2"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Text20"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Text21"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Combo7"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).ControlCount=   11
      Begin VB.ComboBox Combo7 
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
         ForeColor       =   &H006A6A6A&
         Height          =   315
         Left            =   1140
         TabIndex        =   142
         Text            =   "Combo7"
         Top             =   1200
         Width           =   1095
      End
      Begin VB.TextBox Text21 
         Alignment       =   2  'Center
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
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   0
         TabIndex        =   139
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox Text20 
         Alignment       =   2  'Center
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
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   0
         TabIndex        =   135
         Top             =   2400
         Width           =   855
      End
      Begin VB.ComboBox Combo2 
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
         ForeColor       =   &H006A6A6A&
         Height          =   315
         Left            =   0
         TabIndex        =   133
         Text            =   "Combo2"
         Top             =   1200
         Width           =   1095
      End
      Begin VB.TextBox Text7 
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
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   0
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   132
         Top             =   1920
         Width           =   1335
      End
      Begin VB.ComboBox Combo3 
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
         ForeColor       =   &H006A6A6A&
         Height          =   315
         Left            =   0
         TabIndex        =   131
         Text            =   "Combo3"
         Top             =   1560
         Width           =   1095
      End
      Begin VB.TextBox Text6 
         Alignment       =   2  'Center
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
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   0
         TabIndex        =   130
         Top             =   840
         Width           =   855
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   2535
         Left            =   5160
         TabIndex        =   14
         Top             =   1080
         Visible         =   0   'False
         Width           =   4695
         Begin VB.Label Label77 
            Caption         =   "Label77"
            Height          =   255
            Left            =   3600
            TabIndex        =   149
            Top             =   1560
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label75 
            Caption         =   "Label75"
            Height          =   255
            Left            =   2880
            TabIndex        =   144
            Top             =   1800
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label74 
            Caption         =   "Label74"
            Height          =   255
            Left            =   2880
            TabIndex        =   143
            Top             =   1560
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label71 
            Caption         =   "Label71"
            Height          =   255
            Left            =   600
            TabIndex        =   128
            Top             =   3120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label70 
            Caption         =   "Label70"
            Height          =   255
            Left            =   0
            TabIndex        =   127
            Top             =   3120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label69 
            Caption         =   "Label69"
            Height          =   255
            Left            =   0
            TabIndex        =   126
            Top             =   2880
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label68 
            Caption         =   "Label68"
            Height          =   255
            Left            =   0
            TabIndex        =   125
            Top             =   2640
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   720
            TabIndex        =   59
            Top             =   4320
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label15 
            Alignment       =   2  'Center
            Caption         =   "Label15"
            Height          =   255
            Left            =   1560
            TabIndex        =   15
            Top             =   360
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   1560
            TabIndex        =   16
            Top             =   600
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   1560
            TabIndex        =   58
            Top             =   840
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label18 
            Alignment       =   2  'Center
            Caption         =   "Label18"
            Height          =   255
            Left            =   1560
            TabIndex        =   17
            Top             =   1080
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   1560
            TabIndex        =   57
            Top             =   1320
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   1560
            TabIndex        =   56
            Top             =   120
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   0
            TabIndex        =   84
            Top             =   3360
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   840
            TabIndex        =   85
            Top             =   3360
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label43 
            Caption         =   "Label43"
            Height          =   255
            Left            =   3600
            TabIndex        =   98
            Top             =   1320
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Caption         =   "Label42"
            Height          =   255
            Left            =   3600
            TabIndex        =   97
            Top             =   1080
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label41 
            Caption         =   "Label41"
            Height          =   255
            Left            =   3600
            TabIndex        =   96
            Top             =   840
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label40 
            Caption         =   "Label40"
            Height          =   255
            Left            =   3600
            TabIndex        =   95
            Top             =   600
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label39 
            Caption         =   "Label39"
            Height          =   255
            Left            =   2880
            TabIndex        =   94
            Top             =   1320
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label38 
            Caption         =   "Label38"
            Height          =   255
            Left            =   2880
            TabIndex        =   93
            Top             =   1080
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label37 
            Caption         =   "Label37"
            Height          =   255
            Left            =   2880
            TabIndex        =   92
            Top             =   840
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label36 
            Caption         =   "Label36"
            Height          =   255
            Left            =   2880
            TabIndex        =   91
            Top             =   600
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label35 
            Caption         =   "Label35"
            Height          =   255
            Left            =   2880
            TabIndex        =   90
            Top             =   360
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   2880
            TabIndex        =   89
            Top             =   120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   120
            TabIndex        =   88
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   120
            TabIndex        =   87
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label52 
            Caption         =   "Label52"
            Height          =   255
            Left            =   2520
            TabIndex        =   107
            Top             =   3360
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label51 
            Caption         =   "Label51"
            Height          =   255
            Left            =   2520
            TabIndex        =   106
            Top             =   3120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label50 
            Caption         =   "Label50"
            Height          =   255
            Left            =   2520
            TabIndex        =   105
            Top             =   2880
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label49 
            Caption         =   "Label49"
            Height          =   255
            Left            =   2520
            TabIndex        =   104
            Top             =   2640
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label54 
            Caption         =   "Label54"
            Height          =   255
            Left            =   3120
            TabIndex        =   109
            Top             =   2880
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label53 
            Caption         =   "Label53"
            Height          =   255
            Left            =   3120
            TabIndex        =   108
            Top             =   2640
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label62 
            Caption         =   "Label62"
            Height          =   255
            Left            =   2400
            TabIndex        =   117
            Top             =   3360
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label61 
            Caption         =   "Label61"
            Height          =   255
            Left            =   1560
            TabIndex        =   116
            Top             =   3360
            Visible         =   0   'False
            Width           =   735
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   3075
         Left            =   0
         TabIndex        =   134
         Top             =   0
         Width           =   10935
         _ExtentX        =   19288
         _ExtentY        =   5424
         _Version        =   393216
         BackColor       =   14734277
         ForeColor       =   6974058
         BackColorFixed  =   13020290
         ForeColorFixed  =   4210752
         BackColorSel    =   13538833
         ForeColorSel    =   16777215
         BackColorBkg    =   14734277
         GridColor       =   4868682
         GridColorFixed  =   4868682
         HighLight       =   2
         AllowUserResizing=   1
         MousePointer    =   99
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "frmfacturas.frx":D103
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   1800
         TabIndex        =   136
         Top             =   0
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1720
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   3075
         Left            =   0
         Picture         =   "frmfacturas.frx":D265
         Stretch         =   -1  'True
         Top             =   0
         Width           =   10935
      End
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   240
      Picture         =   "frmfacturas.frx":35956
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   69
      Top             =   2040
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   240
      Picture         =   "frmfacturas.frx":35DF0
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   70
      Top             =   3000
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   240
      Picture         =   "frmfacturas.frx":360FA
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   72
      Top             =   4680
      Visible         =   0   'False
      Width           =   525
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   255
      Left            =   10560
      TabIndex        =   13
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   176160769
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmfacturas.frx":3663D
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   129
      Top             =   8400
      Width           =   12015
      _ExtentX        =   21193
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "07/09/2015"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   16007
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "04:29 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.Label Label82 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Forma de Pago 3:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   210
      Left            =   2280
      TabIndex        =   159
      Top             =   2160
      Width           =   1410
   End
   Begin VB.Label Label81 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "No. cta. bancario 3:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   210
      Left            =   4800
      TabIndex        =   158
      Top             =   2160
      Width           =   1515
   End
   Begin VB.Label Label80 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Forma de Pago 2:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   210
      Left            =   7140
      TabIndex        =   155
      Top             =   1800
      Width           =   1410
   End
   Begin VB.Label Label79 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "No. cta. bancario 2:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   210
      Left            =   9660
      TabIndex        =   154
      Top             =   1800
      Width           =   1515
   End
   Begin VB.Label Label78 
      BackStyle       =   0  'Transparent
      Caption         =   "No. cta. bancario 1:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   4800
      TabIndex        =   150
      Top             =   1800
      Width           =   1875
   End
   Begin VB.Label Label76 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "U Medida"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   210
      Left            =   4950
      TabIndex        =   145
      Top             =   5880
      Width           =   855
   End
   Begin VB.Label Label73 
      BackStyle       =   0  'Transparent
      Caption         =   "Forma de Pago 1:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   2280
      TabIndex        =   141
      Top             =   1800
      Width           =   1575
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "% I.V.A.:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   210
      Left            =   9720
      TabIndex        =   138
      Top             =   1440
      Width           =   705
   End
   Begin VB.Label Label67 
      BackStyle       =   0  'Transparent
      Caption         =   "Factura Liga:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   120
      TabIndex        =   124
      Top             =   1080
      Width           =   1095
   End
   Begin VB.Label Label66 
      Caption         =   "Label66"
      Height          =   255
      Left            =   2280
      TabIndex        =   123
      Top             =   8040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label65 
      Caption         =   "Label65"
      Height          =   255
      Left            =   1560
      TabIndex        =   122
      Top             =   8040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label64 
      Caption         =   "Label64"
      Height          =   255
      Left            =   960
      TabIndex        =   121
      Top             =   8040
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label63 
      BackStyle       =   0  'Transparent
      Caption         =   "Precios a usar:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   495
      Left            =   7320
      TabIndex        =   120
      Top             =   120
      Width           =   615
   End
   Begin VB.Label Label60 
      Caption         =   "Label60"
      Height          =   255
      Left            =   3840
      TabIndex        =   115
      Top             =   480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label59 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente Facturado:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   2280
      TabIndex        =   114
      Top             =   1080
      Width           =   1575
   End
   Begin VB.Label Label58 
      BackStyle       =   0  'Transparent
      Caption         =   "Label58"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   7680
      TabIndex        =   113
      Top             =   7200
      Width           =   3615
   End
   Begin VB.Label Label57 
      BackStyle       =   0  'Transparent
      Caption         =   "STATUS:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6600
      TabIndex        =   112
      Top             =   7200
      Width           =   1095
   End
   Begin VB.Label Label56 
      Caption         =   "Label56"
      Height          =   255
      Left            =   9240
      TabIndex        =   111
      Top             =   7800
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label55 
      Caption         =   "Label55"
      Height          =   255
      Left            =   8160
      TabIndex        =   110
      Top             =   7800
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label48 
      Caption         =   "Label48"
      Height          =   255
      Left            =   5520
      TabIndex        =   103
      Top             =   7200
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label47 
      Caption         =   "Label47"
      Height          =   255
      Left            =   4920
      TabIndex        =   102
      Top             =   7200
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label46 
      Caption         =   "Label46"
      Height          =   255
      Left            =   4320
      TabIndex        =   101
      Top             =   7200
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label45 
      Caption         =   "Label45"
      Height          =   255
      Left            =   240
      TabIndex        =   100
      Top             =   8040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label44 
      Caption         =   "Label44"
      Height          =   255
      Left            =   3000
      TabIndex        =   99
      Top             =   480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label25 
      Caption         =   "Label25"
      Height          =   255
      Left            =   2280
      TabIndex        =   86
      Top             =   480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label30 
      BackStyle       =   0  'Transparent
      Caption         =   "Label30"
      Height          =   255
      Left            =   6120
      TabIndex        =   82
      Top             =   480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label11 
      Caption         =   "Label11"
      Height          =   255
      Left            =   240
      TabIndex        =   81
      Top             =   1800
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Factura:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   9360
      TabIndex        =   80
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label28 
      BackStyle       =   0  'Transparent
      Caption         =   "Total:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   9360
      TabIndex        =   76
      Top             =   7560
      Width           =   615
   End
   Begin VB.Label Label27 
      BackStyle       =   0  'Transparent
      Caption         =   "IVA:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   7200
      TabIndex        =   75
      Top             =   7560
      Width           =   615
   End
   Begin VB.Label Label26 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Subtotal:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   4200
      TabIndex        =   74
      Top             =   7560
      Width           =   1095
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   2280
      TabIndex        =   73
      Top             =   1440
      Width           =   1575
   End
   Begin VB.Label Label24 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Importe"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   10500
      TabIndex        =   68
      Top             =   5880
      Width           =   1395
   End
   Begin VB.Label Label23 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Costo Unitario"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   9180
      TabIndex        =   67
      Top             =   5880
      Width           =   1335
   End
   Begin VB.Label Label13 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   5820
      TabIndex        =   66
      Top             =   5880
      Width           =   3375
   End
   Begin VB.Label Label12 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cantidad"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   4080
      TabIndex        =   65
      Top             =   5880
      Width           =   855
   End
   Begin VB.Label LbOtro 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Otros Cargos:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   7740
      TabIndex        =   64
      Top             =   5640
      Width           =   1815
   End
   Begin VB.Label Label10 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Etapa"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   2280
      TabIndex        =   63
      Top             =   5880
      Width           =   1335
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "%"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   1560
      TabIndex        =   62
      Top             =   5880
      Width           =   255
   End
   Begin VB.Label Label8 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "#"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   960
      TabIndex        =   61
      Top             =   5880
      Width           =   375
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Condiciones de Pago:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   960
      TabIndex        =   60
      Top             =   5640
      Width           =   2895
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Descuento:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   10200
      TabIndex        =   55
      Top             =   480
      Width           =   975
   End
   Begin VB.Label Label32 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de Precios:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   375
      Left            =   7680
      TabIndex        =   54
      Top             =   840
      Width           =   735
   End
   Begin VB.Image Image7 
      Height          =   615
      Left            =   120
      Picture         =   "frmfacturas.frx":36871
      Stretch         =   -1  'True
      Top             =   0
      Width           =   2040
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "FACTURAS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   495
      Left            =   3720
      TabIndex        =   53
      Top             =   120
      Width           =   3135
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   2280
      TabIndex        =   46
      Top             =   720
      Width           =   735
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   120
      TabIndex        =   45
      Top             =   1440
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Factura:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   720
      Width           =   1095
   End
End
Attribute VB_Name = "Facturas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : FACTURAS
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización : 06/10/2010
' Proposito ---------- : Permite elaboración y consulta de facturas tradicionales así como de facturas electronicas CFD's
'                        (Comprobantes Fiscales Digitales).
' Nota --------------- : Los CFD´s se implementan por dispocision del SAT de forma obligatoria apartir del 1o. de enero de 2011.
'                        Pero en la empresa se inicia la facturación con CFD´s en el 2010 para optar con el esquema 2
'                        definido por el SAT.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados en Facturas:
'     Tablas            : TFacturas, TFacturasDetalle, TPreciosPrenda, TClientes, TClientesFac, Timpuestos, TTotParcialidades,
'                         TUsuario
'
'     Vistas            : LstFacturas
'
'     Stored Procedures : AgregarFactura, AgregarFacturaLiga, AgregarFacturaDetelle, ActualizarFacturaDetalleConsec97,
'                         ActualizarConsecutivoFacturaDetalle, ActualizarFacturaDetalle, ActualizarFacturaDetalleConsec98,
'                         ActualizarFacturaDetalleConsec99, CancelarFactura, EliminarConsecutivoFacturaDetalle,
'                         EliminarFacturaDetalleConsec97, EliminarFacturaDetalleConsec98, EliminarFacturaDetalleConsec99,
'                         Consulta335, VerificarConsecutivoFacturaDetalle,  BuscarConsecutivosFacturaDetalle,  Consulta338,
'                         Consulta339, Consulta340, Consulta341, Consulta342, Consulta343, Consulta344, VerificarRazonSocial,
'                         VerificaExistenciaFactura, BuscarPartidasFacturaDetalle, BuscarPartidasAdicFacturaDetalle, Consulta353,
'                         VerificaExistenciaFacturaLiga, Consulta778, VerificaExistenciaFacturaDetalleConsec97,
'                         VerificaExistenciaFacturaDetalleConsec98, VerificaExistenciaFacturaDetalleConsec99,
'                         BuscarPartidasFacturaDetalle1, VerificaCancelacionFactura, VerificaClaveUsuario, Consulta365,
'                         RazonesSocialesXCliente, Consulta367, Consulta369, Consulta777, BuscarFactura, ObtenerUltimoIdFactura
'
'***************************************************************************************************************************

Option Explicit

Private Declare Function GetSystemDirectory _
                Lib "kernel32" _
                Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, _
                                             ByVal nSize As Long) As Long

Private Declare Function SendMessage _
                Lib "user32" _
                Alias "SendMessageA" (ByVal hwnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      lParam As Any) As Long

Private Const CB_FINDSTRING = &H14C

Private Const CB_ERR = (-1)

Private m_bEditFromCode As Boolean

Dim objAccess As Access.Application

Dim objeto

Dim usersesion         As New Procesos

Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Dim rst                As ADODB.Recordset

Dim Query              As String

Dim mi_comando         As Command

Dim Error              As Boolean

Dim registro           As Integer

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Dim NoPedido           As String

Dim sumaotrocargo      As Double

Dim sumagrid2          As Double

Dim Descuento          As Double

Dim SubTotalInicial    As Double

Dim subtotalfinal      As Double

Dim Iva                As Double

Dim totalfactura       As Double

Dim activod            As Integer

Dim TipoPLocal         As Integer

Dim TipoPForaneo       As Integer

Dim TipoPNuevos        As Integer

Dim TipoPAnteriores    As Integer

Dim DescPorc           As Integer

Dim DescMont           As Integer

Dim Salir              As Integer, i As Integer

Dim nohay              As Integer, nohay1 As Integer

Dim Impuesto1Id        As Integer

Dim RazonSocialId      As Integer

Dim IdClaveProducto    As String

Dim vPantallaCaptura   As Boolean

Dim vFolioAuxiliar     As Double

Dim vnRowActual        As Integer

Dim vbVerificaCampos   As Boolean

Dim vFormaPagoId0      As Integer

Dim vFormaPagoId1      As Integer

Dim vFormaPagoId2      As Integer

Dim vUnidadMedidaId    As Integer

Dim vUnidadMedidaId0   As Integer

Dim vUnidadMedidaId1   As Integer

Dim vUnidadMedidaId2   As Integer

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub Combo5_Click()
    Impuesto1Id = Combo5.ItemData(Combo5.ListIndex)
    vbVerificaCampos = True
    'Call cmdCalcula_Click
End Sub

Private Sub Combo5_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Combo6_Click(Index As Integer)

    Select Case Index
    
        Case 0
            vFormaPagoId0 = Combo6(Index).ItemData(Combo6(Index).ListIndex)

            If vFormaPagoId0 = 1 Or vFormaPagoId0 = 7 Then 'Forma de pago "No Identificada"
                Text22(0).Text = "No Identificado"
            ElseIf vFormaPagoId0 = 8 Then 'Forma de pago "No Aplica"
                Text22(0).Text = "No Aplica"
            End If
            
        Case 1
            vFormaPagoId1 = Combo6(Index).ItemData(Combo6(Index).ListIndex)

            If vFormaPagoId1 = 1 Or vFormaPagoId1 = 7 Then 'Forma de pago "No Identificada"
                Text22(1).Text = "No Identificado"
            ElseIf vFormaPagoId1 = 8 Then 'Forma de pago "No Aplica"
                Text22(1).Text = "No Aplica"
            End If
            
        Case 2
            vFormaPagoId2 = Combo6(Index).ItemData(Combo6(Index).ListIndex)

            If vFormaPagoId2 = 1 Or vFormaPagoId2 = 7 Then 'Forma de pago "No Identificada"
                Text22(2).Text = "No Identificado"
            ElseIf vFormaPagoId2 = 8 Then 'Forma de pago "No Aplica"
                Text22(2).Text = "No Aplica"
            End If
    
    End Select
    
End Sub

Private Sub Combo6_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Combo7_Click()
    Grid2.TextMatrix(Grid2.ROW, 11) = Combo7.ItemData(Combo7.ListIndex)
    'Grid2.col = 2
End Sub

Private Sub Combo7_KeyPress(KeyAscii As Integer)

    Select Case KeyAscii
    
        Case 13
            'Grid2.col = 2
    
    End Select

End Sub

Private Sub Combo8_Click(Index As Integer)

    If Index = 0 Then
        vUnidadMedidaId0 = Combo8(Index).ItemData(Combo8(Index).ListIndex)
    ElseIf Index = 1 Then
        vUnidadMedidaId1 = Combo8(Index).ItemData(Combo8(Index).ListIndex)
    ElseIf Index = 2 Then
        vUnidadMedidaId2 = Combo8(Index).ItemData(Combo8(Index).ListIndex)
    End If

End Sub

Private Sub Combo8_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Form_Activate()

    Select Case oFactura.Boton

        Case "C" 'Consultar
            cmdBuscar_Click

        Case "CO" 'Copiar factura a borrador
            CopiarDocumento

        Case "N" 'Nuevo
            cmdAgregar_Click

        Case "CA" 'Cancelar
            cmdBuscar_Click 'Busca el documento a cancelar y la muestra en pantalla
            cmdEliminar_Click 'Realiza el proceso de cancelacion
    End Select

End Sub

Private Sub Form_Load()
    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    Ajusta Me
    Aplicar_skin Me
    
    'Abrir Conexion a la Base de datos
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)

    'Establecer la Propiedad Inicial a cada Control
    
    Me.Caption = "Facturas"
    LlenaCombo1
    LlenaCombo5
    LlenaCombo6 0
    LlenaCombo6 1
    LlenaCombo6 2
    LlenaCombo8 0
    LlenaCombo8 1
    LlenaCombo8 2
    
    vFolioAuxiliar = 0
    Label57.Visible = False
    Label58.Visible = False
    Text1.Locked = True
    Text2.Enabled = False
    Text22(0).Enabled = False: Text22(1).Enabled = False: Text22(2).Enabled = False
    Text3.Enabled = False
    Text4.Enabled = False
    Text5.Enabled = False
    Text19.Enabled = False
    Text8(0).Locked = True
    Text8(0).Enabled = False
    Text8(1).Enabled = False
    Text8(2).Enabled = False
    Text9(0).Locked = True
    Text9(0).Enabled = False
    Text9(1).Enabled = False
    Text9(2).Enabled = False
    Text10(0).Locked = True
    Text10(0).Enabled = False
    Text10(1).Enabled = False
    Text10(2).Enabled = False
    Text11(0).Locked = True
    Text11(0).Enabled = False
    Text11(1).Enabled = False
    Text11(2).Enabled = False
    Text12(0).Locked = True
    Text12(0).Enabled = False
    Text12(1).Enabled = False
    Text12(2).Enabled = False
    Text13(0).Enabled = False
    Text13(1).Enabled = False
    Text13(2).Enabled = False
    Text13(3).Enabled = False
    Text14(0).Enabled = False
    Text14(1).Enabled = False
    Text14(2).Enabled = False
    Text14(3).Enabled = False
    Text15(0).Enabled = False
    Text15(1).Enabled = False
    Text15(2).Enabled = False
    Text15(3).Enabled = False
    Text16.Enabled = False
    Text17.Enabled = False
    Text18.Enabled = False
    Grid2.Enabled = False
    Grid2.Visible = False
    dt1.Enabled = False
    Combo1.Enabled = False
    Combo4.Enabled = False
    Combo5.Enabled = False
    Combo6(0).Enabled = False: Combo6(1).Enabled = False: Combo6(2).Enabled = False
    Combo8(0).Enabled = False
    Combo8(1).Enabled = False
    Combo8(2).Enabled = False
    Check1.Enabled = False
    Check2.Enabled = False
    Check3.Enabled = False
    Check4.Enabled = False
    Check5.Enabled = False
    Check6.Enabled = False
    Text1.Text = ""
    Text2.Text = ""
    Text22(0).Text = "": Text22(1).Text = "": Text22(2).Text = ""
    Text3.Text = 0
    Text4.Text = 0
    Text5.Text = ""
    Text8(0).Text = 1
    Text8(1).Text = ""
    Text8(2).Text = ""
    Text9(0).Text = 2
    Text9(1).Text = ""
    Text9(2).Text = ""
    Text10(0).Text = 3
    Text10(1).Text = ""
    Text10(2).Text = ""
    Text11(0).Text = 4
    Text11(1).Text = ""
    Text11(2).Text = ""
    Text12(0).Text = 5
    Text12(1).Text = ""
    Text12(2).Text = ""
    Text16.Text = 0
    Text17.Text = 0
    Text18.Text = 0
    Text19.Text = ""
    dt1.value = Date
    Grid4.Enabled = False
    Grid4.Visible = False
    Text1.MaxLength = 10
    Text1.MaxLength = 15
    Text3.MaxLength = 5
    Text4.MaxLength = 10
    Text6.MaxLength = 5
    Text8(0).MaxLength = 1
    Text8(1).MaxLength = 5
    Text8(2).MaxLength = 100
    Text9(0).MaxLength = 1
    Text9(1).MaxLength = 5
    Text9(2).MaxLength = 100
    Text10(0).MaxLength = 1
    Text10(1).MaxLength = 5
    Text10(2).MaxLength = 100
    Text11(0).MaxLength = 1
    Text11(1).MaxLength = 5
    Text11(2).MaxLength = 100
    Text12(0).MaxLength = 1
    Text12(1).MaxLength = 5
    Text12(2).MaxLength = 100
    Text13(0).MaxLength = 5
    'Text13(1).MaxLength = 100
    Text13(2).MaxLength = 13
    Text13(3).Locked = True
    Text14(0).MaxLength = 5
    'Text14(1).MaxLength = 100
    Text14(2).MaxLength = 13
    Text14(3).Locked = True
    Text15(0).MaxLength = 5
    'Text15(1).MaxLength = 100
    Text15(2).MaxLength = 13
    Text15(3).Locked = True
    Text16.Locked = True
    Text17.Locked = True
    Text18.Locked = True
    
    'Llena combo2 Prendas
    
    With Combo2
        .Clear
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute ConsultaFamPrendasPrecios", mi_conexion, mi_recordset, False, False)

        While Not mi_recordset.EOF

            Me.Combo2.AddItem mi_recordset("Descripcion").value
            Me.Combo2.ItemData(Me.Combo2.NewIndex) = mi_recordset.Fields("FamPrendaID")
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With
        
    'Unidad de Medida
    LlenaCombo7
        
    vPantallaCaptura = False
    cmdAgregar.Enabled = True
    cmdBuscar.Enabled = False
    cmdModificar.Enabled = False
    cmdCalcula.Enabled = False
    cmdGuardar.Enabled = False
    cmdEliminar.Enabled = False
    cmdCerrar.Enabled = True
    OcultarControles
    CabeceraGrid4
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set Facturas = Nothing
    LstFacturas.Adodc(0).Refresh
End Sub

Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long

    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 14                 ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500          ' El ancho de la columna 0

        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        .TextArray(1) = "Cantidad"
        .ColWidth(1) = 750
        .TextArray(2) = "U Med"
        .ColWidth(2) = 750
        .TextArray(3) = Space(8) & "Prenda"
        .ColWidth(3) = 3600
        .TextArray(4) = Space(5) & "Composición"
        .ColWidth(4) = 3600
        .TextArray(5) = "Costo Unit"
        .ColWidth(5) = 1000
        .TextArray(6) = "% Adic"
        .ColWidth(6) = 1000
        .TextArray(7) = "Monto Adic"
        .ColWidth(7) = 1000
        .TextArray(8) = "Importe"
        .ColWidth(8) = 1000
        .TextArray(9) = "Importe Neto"
        .ColWidth(9) = 1200
        .TextArray(10) = Space(5) & "Observación"
        .ColWidth(10) = 3000
        .TextArray(11) = "UnidadMedidaID"
        .ColWidth(11) = 0
        .TextArray(12) = "FamPrendaID"
        .ColWidth(12) = 0
        .TextArray(13) = "FamComposicionID"
        .ColWidth(13) = 0
        .AllowUserResizing = flexResizeNone
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(4) = flexAlignLeftCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .ColAlignment(8) = flexAlignCenterCenter
        .ColAlignment(9) = flexAlignCenterCenter
        .ColAlignment(10) = flexAlignLeftCenter

        ' Mostrar los números en las filas
        
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        
        .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub CabeceraGrid4()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long

    With Grid4
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 14                  ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500          ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        .TextArray(1) = "Cantidad"
        .ColWidth(1) = 750
        .TextArray(2) = "U Med"
        .ColWidth(2) = 750
        .TextArray(3) = Space(8) & "Prenda"
        .ColWidth(3) = 1600
        .TextArray(4) = Space(5) & "Composición"
        .ColWidth(4) = 1700
        .TextArray(5) = "Costo Unit"
        .ColWidth(5) = 1000
        .TextArray(6) = "% Adic"
        .ColWidth(6) = 1000
        .TextArray(7) = "Monto Adic"
        .ColWidth(7) = 1000
        .TextArray(8) = "Importe"
        .ColWidth(8) = 1000
        .TextArray(9) = "Importe Neto"
        .ColWidth(9) = 1500
        .TextArray(10) = Space(5) & "Observación"
        .ColWidth(10) = 1500
        .TextArray(11) = Space(5) & "UnidadMedidaID"
        .ColWidth(11) = 1500
        .TextArray(12) = Space(5) & "FamPrendaID"
        .ColWidth(12) = 1500
        .TextArray(13) = Space(5) & "FamComposicionID"
        .ColWidth(13) = 1500
        ' Mostrar los números en las filas
        
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

    End With

End Sub

Sub EditKeyCode(MSFlexGrid As Control, _
                Edt As Control, _
                KeyCode As Integer, _
                Shift As Integer)

    ' Procesamiento del control de edición estándar.
   
    Select Case KeyCode

        Case 27   ' ESC: ocultar, devuelve el enfoque a    'MSFlexGrid.
            Edt.Visible = False
            MSFlexGrid.SetFocus

        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            SiguienteCelda
            MSFlexGrid.SetFocus
        
        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If

    End Select

End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)

    ' Usar el carácter escrito.
   
    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            'TxtEdit.Visible = True
            Edt = MSFlexGrid
            Edt.SelStart = 1000

            ' Otro carácter reemplaza el texto actual.
        Case Else

            If Grid2.col = 1 Then
                If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If

            ElseIf Grid2.col = 2 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 3 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
        
            ElseIf Grid2.col = 4 Then
                '                If IsNumeric(Grid2.TextMatrix(Grid2.ROW, 10)) Then
                '                  Call LlenaComboComposiciones(Val(Grid2.TextMatrix(Grid2.ROW, 10)))
                '                Else
                '                  MsgBox "Primero selecciona la prenda", vbOKOnly + vbInformation
                '                  Exit Sub
                '                End If
                
                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 6 Then

                If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 7 Then

                If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 10 Then

                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            End If

    End Select
    
    If Grid2.col = 2 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    
    ElseIf Grid2.col = 3 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    
    ElseIf Grid2.col = 4 Then
        '        If IsNumeric(Grid2.TextMatrix(Grid2.ROW, 10)) Then
        '          Call LlenaComboComposiciones(Val(Grid2.TextMatrix(Grid2.ROW, 10)))
        '        Else
        '          MsgBox "Primero selecciona la prenda", vbOKOnly + vbInformation
        '          Exit Sub
        '        End If
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2

    Else
        ' Mostrar Edt en la posición correcta.
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
    
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
    
    'Permite abrir la ventana de captura de observaciones por partida
    
    If Grid2.col = 10 Then
        PantallaCaptura "Observaciones de la partida " & Grid2.TextMatrix(Grid2.ROW, 0), Text7
        Grid2.col = 9: Grid2.ROW = Grid2.ROW
        Grid2.col = 10: Grid2.ROW = Grid2.ROW
    End If

End Sub

Private Sub Grid2_DblClick()
    'Checar que el un tipo de precio y un precio a usar este _
     habilitado para poder editar el grid
        
    If Check5.value = 0 And Check6.value = 0 Then
        MsgBox "¡Debe Escoger un precio a usar!", vbCritical, "Uniformes Altima"

        Exit Sub

    ElseIf Check1.value = 0 And Check2.value = 0 Then
        MsgBox "¡Debe Escoger un tipo de precio!", vbCritical, "Uniformes Altima"

        Exit Sub

    Else
    
        ' Si es una nueva celda
        If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
            
            Grid2.ROW = Grid2.ROW
            Grid2.col = Grid2.col
            
            With Grid2
                .Rows = .Rows + 1
                .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
                .TextMatrix(.Rows - 1, 0) = cNuevaFila
            End With
            
            If Grid2.col = 1 Then 'Cantidad
                MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
            ElseIf Grid2.col = 2 Then 'Unidad
                MSFlexGridEdit Grid2, Combo7, 32 ' Simula un espacio.
            ElseIf Grid2.col = 3 Then 'Prenda
                MSFlexGridEdit Grid2, Combo2, 32 ' Simula un espacio.
            ElseIf Grid2.col = 4 Then 'Composicion

                If IsNumeric(Grid2.TextMatrix(Grid2.ROW, 12)) Then
                    Call LlenaComboComposiciones(Val(Grid2.TextMatrix(Grid2.ROW, 12)))
                Else
                    MsgBox "Primero selecciona la Prenda", vbOKOnly + vbInformation

                    Exit Sub

                End If

                MSFlexGridEdit Grid2, Combo3, 32 ' Simula un espacio.
            ElseIf Grid2.col = 6 Then '% Adicional
                MSFlexGridEdit Grid2, Text21, 32 ' Simula un espacio.
            ElseIf Grid2.col = 7 Then 'Monto Adicional
                MSFlexGridEdit Grid2, Text20, 32 ' Simula un espacio.
            ElseIf Grid2.col = 10 Then '
                MSFlexGridEdit Grid2, Text7, 32 ' Simula un espacio.
            End If

        Else

            If Grid2.col = 1 Then
                MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
            ElseIf Grid2.col = 2 Then
                MSFlexGridEdit Grid2, Combo7, 32 ' Simula un espacio.
            ElseIf Grid2.col = 3 Then
                MSFlexGridEdit Grid2, Combo2, 32 ' Simula un espacio.
            ElseIf Grid2.col = 4 Then

                If IsNumeric(Grid2.TextMatrix(Grid2.ROW, 12)) Then
                    Call LlenaComboComposiciones(Val(Grid2.TextMatrix(Grid2.ROW, 12)))
                Else
                    MsgBox "Primero selecciona la prenda", vbOKOnly + vbInformation

                    Exit Sub

                End If

                MSFlexGridEdit Grid2, Combo3, 32 ' Simula un espacio.
            ElseIf Grid2.col = 6 Then
                MSFlexGridEdit Grid2, Text21, 32 ' Simula un espacio.
            ElseIf Grid2.col = 7 Then
                MSFlexGridEdit Grid2, Text20, 32 ' Simula un espacio.
            ElseIf Grid2.col = 10 Then
                MSFlexGridEdit Grid2, Text7, 32 ' Simula un espacio.
            End If
        End If
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    'Checar que el un tipo de precio y un precio a usar este _
     habilitado para poder editar el grid
        
    If Check5.value = 0 And Check6.value = 0 Then
        MsgBox "¡Debe Escoger un precio a usar!", vbCritical, "Uniformes Altima"

        Exit Sub

    ElseIf Check1.value = 0 And Check2.value = 0 Then
        MsgBox "¡Debe Escoger un tipo de precio!", vbCritical, "Uniformes Altima"

        Exit Sub

    Else
    
        ' Si es una nueva celda
        If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
            
            Grid2.ROW = Grid2.ROW
            Grid2.col = Grid2.col
            
            With Grid2
                .Rows = .Rows + 1
                .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
                .TextMatrix(.Rows - 1, 0) = cNuevaFila
            End With
            
            If Grid2.col = 1 Then
                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                    MSFlexGridEdit Grid2, Text6, KeyAscii
                End If
            
            ElseIf Grid2.col = 2 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    MSFlexGridEdit Grid2, Combo7, KeyAscii
                End If
            
            ElseIf Grid2.col = 3 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    MSFlexGridEdit Grid2, Combo2, KeyAscii
                End If
                
            ElseIf Grid2.col = 4 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else

                    If IsNumeric(Grid2.TextMatrix(Grid2.ROW, 12)) Then
                        Call LlenaComboComposiciones(Val(Grid2.TextMatrix(Grid2.ROW, 12)))
                    Else
                        MsgBox "Primero selecciona la prenda", vbOKOnly + vbInformation

                        Exit Sub

                    End If

                    MSFlexGridEdit Grid2, Combo3, KeyAscii
                End If
            
            ElseIf Grid2.col = 6 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    MSFlexGridEdit Grid2, Text21, KeyAscii
                End If
              
            ElseIf Grid2.col = 7 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    MSFlexGridEdit Grid2, Text20, KeyAscii
                End If
            
            ElseIf Grid2.col = 10 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    MSFlexGridEdit Grid2, Text7, KeyAscii
                End If
            
            End If
            
        Else

            If Grid2.col = 1 Then
                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                    MSFlexGridEdit Grid2, Text6, KeyAscii
                End If
            
            ElseIf Grid2.col = 2 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    MSFlexGridEdit Grid2, Combo7, KeyAscii
                End If
            
            ElseIf Grid2.col = 3 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    MSFlexGridEdit Grid2, Combo2, KeyAscii
                End If
                
            ElseIf Grid2.col = 4 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else

                    If IsNumeric(Grid2.TextMatrix(Grid2.ROW, 12)) Then
                        Call LlenaComboComposiciones(Val(Grid2.TextMatrix(Grid2.ROW, 12)))
                    Else
                        MsgBox "Primero selecciona la prenda", vbOKOnly + vbInformation

                        Exit Sub

                    End If

                    MSFlexGridEdit Grid2, Combo3, KeyAscii
                End If
            
            ElseIf Grid2.col = 6 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    MSFlexGridEdit Grid2, Text21, KeyAscii
                End If
            
            ElseIf Grid2.col = 7 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    MSFlexGridEdit Grid2, Text20, KeyAscii
                End If
            
            ElseIf Grid2.col = 10 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                
                Else
                    MSFlexGridEdit Grid2, Text7, KeyAscii
                End If
            
            End If
        
        End If
    End If

End Sub

Private Sub Grid2_KeyUp(KeyCode As Integer, Shift As Integer)
    'copiar y pegar en un flexgrid
    
    Dim s As String

    Dim i As Integer, J As Integer

    Select Case KeyCode

            ' Copy
        Case vbKeyC And Shift = 2 ' Control + C
            s = ""

            With Grid2
                'almacenamos la region seleecionada a un string
                'para que funcione en el formato del grid las colummas
                'van separadas por tab's y los renglones por CrLf
            
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & Grid2.TextMatrix(i, J)
                    Next J

                    s = s & vbCrLf
                Next i

            End With

            Clipboard.Clear
            Clipboard.SetText s
            KeyCode = 0

            ' Paste
        Case vbKeyV And Shift = 2 'Control + V
            s = Clipboard.GetText
            s = Replace(s, vbCrLf, vbCr)
            Grid2.Clip = s
            KeyCode = 0

            ' Cut
        Case vbKeyX And Shift = 2 'Control + X
            s = ""

            With Grid2

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato de excel las colummas
                'van separadas por tab's y los renglones por CrLf
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & Grid2.TextMatrix(i, J)
                        Grid2.TextMatrix(i, J) = ""
                    Next J

                    s = s & vbCrLf
                Next i

            End With

            Clipboard.Clear
            Clipboard.SetText s
            KeyCode = 0
    End Select

End Sub

Sub grid2_GotFocus()

    If Text6.Visible = True Then
        Grid2 = Text6
        Text6.Visible = False
        Call CalculaFila
    ElseIf Combo7.Visible = True Then

        If Combo7.ListIndex < 0 Then
            Call AsignaListIndex(Combo7)
        End If

        Grid2.TextMatrix(vnRowActual, 11) = Combo7.ItemData(Combo7.ListIndex)
        Grid2 = Combo7
        Combo7.Visible = False
        Call CalculaFila
    ElseIf Combo2.Visible = True Then

        If Combo2.ListIndex < 0 Then
            Call AsignaListIndex(Combo2)
        End If

        Grid2.TextMatrix(vnRowActual, 12) = Combo2.ItemData(Combo2.ListIndex)
        Grid2 = Combo2
        Combo2.Visible = False
        Call CalculaFila
    ElseIf Combo3.Visible = True Then

        If Combo3.ListIndex < 0 Then
            Call AsignaListIndex(Combo3)
        End If

        Grid2.TextMatrix(vnRowActual, 13) = Combo3.ItemData(Combo3.ListIndex)
        Grid2 = Combo3
        Combo3.Visible = False
        Call CalculaFila
    ElseIf Text21.Visible = True Then
        Grid2 = Text21
        Text21.Visible = False
        Call CalculaFila
        Call CalculaMontDesc
    ElseIf Text20.Visible = True Then
        Grid2 = Text20
        Text20.Visible = False
        Call CalculaFila
        CalculaPorcDesc
    ElseIf Text7.Visible = True Then
        Grid2 = Text7
        Text7.Visible = False
    Else

        If Text6.Visible = False Then

            Exit Sub

        ElseIf Combo7.Visible = False Then

            Exit Sub

        ElseIf Combo3.Visible = False Then

            Exit Sub

        ElseIf Combo2.Visible = False Then

            Exit Sub

        ElseIf Text21.Visible = False Then

            Exit Sub

        ElseIf Text20.Visible = False Then

            Exit Sub

        ElseIf Text7.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()

    If Text6.Visible = True Then
        Grid2 = Text6
        Text6.Visible = False
        Call CalculaFila
    ElseIf Combo7.Visible = True Then

        If Combo7.ListIndex < 0 Then
            Call AsignaListIndex(Combo7)
        End If

        'Grid2.TextMatrix(vnRowActual, 11) = Combo7.ItemData(Combo7.ListIndex)
        Grid2 = Combo7
        Combo7.Visible = False
        Call CalculaFila
    ElseIf Combo2.Visible = True Then

        If Combo2.ListIndex < 0 Then
            Call AsignaListIndex(Combo2)
        End If

        Grid2.TextMatrix(vnRowActual, 12) = Combo2.ItemData(Combo2.ListIndex)
        Grid2 = Combo2
        Combo2.Visible = False
        Call CalculaFila
    ElseIf Combo3.Visible = True Then

        If Combo3.ListIndex < 0 Then
            Call AsignaListIndex(Combo3)
        End If

        Grid2.TextMatrix(vnRowActual, 13) = Combo3.ItemData(Combo3.ListIndex)
        Grid2 = Combo3
        Combo3.Visible = False
        Call CalculaFila
    ElseIf Text21.Visible = True Then
        Grid2 = Text21
        Text21.Visible = False
        Call CalculaFila
        Call CalculaMontDesc
    ElseIf Text20.Visible = True Then
        Grid2 = Text20
        Text20.Visible = False
        Call CalculaFila
        Call CalculaPorcDesc
    ElseIf Text7.Visible = True Then
        Grid2 = Text7
        Text7.Visible = False
    Else

        If Text6.Visible = False Then

            Exit Sub

        ElseIf Combo7.Visible = False Then

            Exit Sub

        ElseIf Combo3.Visible = False Then

            Exit Sub

        ElseIf Text21.Visible = False Then

            Exit Sub

        ElseIf Combo2.Visible = False Then

            Exit Sub

        ElseIf Text20.Visible = False Then

            Exit Sub

        ElseIf Text7.Visible = False Then

            Exit Sub

        End If
    End If
    
End Sub

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)

    ' Editar si se pulsa F2
    If KeyCode = vbKeyF2 Then
        ' MostrarCelda    'Instrucción de Procedimiento
    ElseIf KeyCode = vbKeyDelete Then

        ' Borrar las filas seleccionadas
        If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            BorrarFilas     'Instrucción de Procedimiento
        End If
    End If

End Sub

Private Sub Grid2_Scroll()

    ' Comprobar si la columna en la que está el control está visible
    ' si es así, ocultar los controles
    '
    If Grid2.ColIsVisible(Grid2.col) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    If Grid2.RowIsVisible(Grid2.ROW) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    ' Comprobar si estaba visible antes de ocultarlo
    ' y posicionarlo en la misma celda
    If ControlVisible Then
        'MostrarCelda    'Instrucción de Procedimiento
    End If

End Sub

Private Sub SiguienteCelda()

    If Grid2.col < Grid2.Cols - 1 Then
        If Grid2.col = Grid2.Cols - 4 Then
            Grid2.col = Grid2.col + 3
        ElseIf Grid2.col = Grid2.Cols - 6 Then
            Grid2.col = Grid2.col + 2
        Else
            Grid2.col = Grid2.col + 1
        End If

    Else
        Grid2.col = 1

        If Grid2.ROW < Grid2.Rows - 1 Then
            Grid2.ROW = Grid2.ROW + 1
        End If
    End If

End Sub

Private Sub BorrarFilas()

    ' Borrar las filas seleccionadas
    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim n As Long

    Dim m As Integer

    ' Si está seleccionada la última fila, no borrarla
    If Grid2.RowSel = Grid2.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila"

        Exit Sub

    End If

    ' Borrar siempre desde la fila mayor a la menor
    i = Grid2.ROW
    J = Grid2.RowSel

    If i < J Then
        K = i
        i = J
        J = K
    End If

    For n = i To J Step -1

        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute VerificarConsecutivoFacturaDetalle " & oFactura.IdNoDocumento & "," & n, mi_conexion, mi_recordset, False, False)

        Set Label55.DataSource = mi_recordset
        Label55.DataField = "Consecutivo"

        mi_recordset.Close
        Set mi_recordset = Nothing

        If Label55 = "" Then
            Grid2.RemoveItem n

            'Actualizamos el grid2
            ' Mostrar los números en las filas
            
            For m = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                    Grid2.TextMatrix(m, 0) = m
                End If

            Next

        Else
            Query = "Execute EliminarConsecutivoFacturaDetalle "
            Query = Query & "" & oFactura.IdNoDocumento & ","
            Query = Query & "" & n & ""
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

            Grid2.RemoveItem n

            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute BuscarConsecutivosFacturaDetalle " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)

            Set Label56.DataSource = mi_recordset
            Label56.DataField = "Consecutivo"

            m = 1

            While Not mi_recordset.EOF

                'Actualiza de nuevo los datos de la Tabla TFacturasDetalle
                Set mi_comando = New ADODB.Command
                Query = "Execute ActualizarConsecutivoFacturaDetalle "
                Query = Query & "" & oFactura.IdNoDocumento & ","
                Query = Query & "" & Label56 & ","
                Query = Query & "" & m & ""
                
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)

                m = m + 1
                mi_recordset.MoveNext

            Wend

            mi_recordset.Close
            Set mi_recordset = Nothing

            'Actualizamos el grid2
            ' Mostrar los números en las filas
            For m = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                    Grid2.TextMatrix(m, 0) = m
                End If

            Next

        End If

        Grid2.ROW = Grid2.Rows - 1
        Grid2.col = 1
        Grid2.col = Grid2.col
        Grid2.ROW = Grid2.ROW
        Grid2.RowSel = Grid2.ROW
        Grid2.ColSel = Grid2.col
    Next

End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    
    Text6.Visible = False
    Text7.Visible = False
    Text20.Visible = False
    Text21.Visible = False
    Combo2.Visible = False
    Combo3.Visible = False
    Combo7.Visible = False
End Sub

Private Sub Combo2_GotFocus()
    vnRowActual = Grid2.ROW
    Combo2.ListIndex = 0
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Combo2_Change()

    If Combo2.Visible = False Then

        Dim Var As Long

        'Busca cadbusca en el combo definido por combohwnd
        
        Var = SendMessage(Combo2.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo2))

        If Var >= 0 Then
            Combo2.ListIndex = Var
        Else
            Combo2.Text = ""
        End If

    Else
    
        Dim i          As Long, J As Long

        Dim strPartial As String, strTotal As String
    
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With Combo2
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else

                If Combo2.Visible = True Then
                    MsgBox "La Prenda que selecciono no existe, Seleccione uno del combo", vbCritical, "Prenda no Valida"

                    If Len(Combo2) <> 0 Then
                        Combo2.SelLength = Len(Combo2)
                        Combo2.SetFocus
                    Else
                        Combo2.SetFocus
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub combo2_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo2_Validate (False)

            If nohay = 0 Then
                EditKeyCode Grid2, Combo2, KeyCode, Shift
                '                Grid2.TextMatrix(vnRowActual, 10) = Combo2.ItemData(Combo2.ListIndex)
            End If

        Else
            EditKeyCode Grid2, Combo2, KeyCode, Shift
            '            Grid2.TextMatrix(vnRowActual, 10) = Combo2.ItemData(Combo2.ListIndex)
        End If
    End If

End Sub

Private Sub Combo2_Validate(KeepFocus As Boolean)
    'Combo para validar que lo que se haya seleccionado del combo & _
     sea correcto
    nohay = 0
    
    If Combo2 <> "" Then
        
        If Combo2.Text <> "" Then

            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta338 '" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)
                
            Set Label61.DataSource = mi_recordset
            Label61.DataField = "Descripcion"
            Label61 = Label61
                
            If Not mi_recordset.EOF Then
                Combo2.Text = Label61
                nohay = 0
                
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                '                Set mi_recordset = New ADODB.Recordset
                '                Call usersesion.Consulta("Execute Consulta339 '" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)
                
                '                Combo3.Clear
                '                Grid2.TextMatrix(Grid2.ROW, 3) = ""
                '                Grid2.TextMatrix(Grid2.ROW, 4) = ""
                '                Grid2.TextMatrix(Grid2.ROW, 5) = ""
                '                Grid2.TextMatrix(Grid2.ROW, 6) = ""
                '                Grid2.TextMatrix(Grid2.ROW, 7) = ""
                '                Grid2.TextMatrix(Grid2.ROW, 8) = ""
                '                While Not mi_recordset.EOF
                '                    Me.Combo3.AddItem mi_recordset("Composicion").value
                '                    mi_recordset.MoveNext
                '                Wend
                
                '                mi_recordset.Close
                '                Set mi_recordset = Nothing
                
            Else
                mi_recordset.Close
                Set mi_recordset = Nothing
                MsgBox "La prenda que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Uniformes Altima"
                nohay = 1
                
                If Combo2.Visible = True Then
                    KeepFocus = True
                End If
                
                '                Combo3.Clear
                '                Grid2.TextMatrix(Grid2.ROW, 3) = ""
                '                Grid2.TextMatrix(Grid2.ROW, 4) = ""
                '                Grid2.TextMatrix(Grid2.ROW, 5) = ""
                '                Grid2.TextMatrix(Grid2.ROW, 6) = ""
                '                Grid2.TextMatrix(Grid2.ROW, 7) = ""
                '                Grid2.TextMatrix(Grid2.ROW, 8) = ""
            End If
            
        Else
            'nohay = 1
            '            Combo3.Clear
            '            Grid2.TextMatrix(Grid2.ROW, 3) = ""
            '            Grid2.TextMatrix(Grid2.ROW, 4) = ""
            '            Grid2.TextMatrix(Grid2.ROW, 5) = ""
            '            Grid2.TextMatrix(Grid2.ROW, 6) = ""
            '            Grid2.TextMatrix(Grid2.ROW, 7) = ""
            '            Grid2.TextMatrix(Grid2.ROW, 8) = ""
        End If

    Else
        'nohay = 1
        '        Combo3.Clear
        '        Grid2.TextMatrix(Grid2.ROW, 3) = ""
        '        Grid2.TextMatrix(Grid2.ROW, 4) = ""
        '        Grid2.TextMatrix(Grid2.ROW, 5) = ""
        '        Grid2.TextMatrix(Grid2.ROW, 6) = ""
        '        Grid2.TextMatrix(Grid2.ROW, 7) = ""
        '        Grid2.TextMatrix(Grid2.ROW, 8) = ""
    End If

End Sub

Private Sub Combo3_GotFocus()
    vnRowActual = Grid2.ROW

    If Combo3.ListCount > 0 Then Combo3.ListIndex = 0
End Sub

Private Sub Combo3_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        'CONVERTIR A MAYUSCULAS
        'KeyAscii = Asc(UCase(Chr(KeyAscii)))
        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Combo3_Change()

    If Combo3.Visible = False Then

        Dim Var As Long

        'Busca cadbusca en el combo definido por combohwnd
        
        Var = SendMessage(Combo3.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo3))

        If Var >= 0 Then
            Combo3.ListIndex = Var
        Else
            Combo3.Text = ""
        End If

    Else
        
        Dim i          As Long, J As Long

        Dim strPartial As String, strTotal As String
    
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With Combo3
    
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    'nohay = 0
                End If

            Else

                If Combo3.Visible = True Then
                    MsgBox "La Composicion que selecciono no existe, Seleccione uno del combo", vbCritical, "Uniformes Altima"

                    If Len(Combo3) <> 0 Then
                        Combo3.SelLength = Len(Combo3)
                        Combo3.SetFocus
                        nohay = 1
                    Else
                        Combo3.SetFocus
                        nohay = 1
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub combo3_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo3_Validate (False)

            If nohay = 0 Then
                EditKeyCode Grid2, Combo3, KeyCode, Shift
                '                Grid2.TextMatrix(vnRowActual, 11) = Combo3.ItemData(Combo3.ListIndex)
            End If

        Else
            EditKeyCode Grid2, Combo3, KeyCode, Shift
            '            Grid2.TextMatrix(vnRowActual, 11) = Combo3.ItemData(Combo3.ListIndex)
        End If
    End If

End Sub

Private Sub Combo3_Validate(KeepFocus As Boolean)

    Dim cantidad As Double, montoadic As Double

    nohay = 0

    'Combo de Composiciones
    If Combo3 <> "" Then
        
        If Combo3.Text <> "" Then

            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta340 '" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)
    
            Set Label62.DataSource = mi_recordset
            Label62.DataField = "Descripcion"
            Label62 = Label62
                
            '            Call CalculaFila
                
            '            If Not mi_recordset.EOF Then
            '
            '                Combo3.Text = Label62
            '                nohay = 0
            '
            '                mi_recordset.Close
            '                Set mi_recordset = Nothing
            '
            '                If Check1.value = 1 Then
            '
            '                    If Check5.value = 1 Then
            '                        Set mi_recordset = New ADODB.Recordset
            '                        Call usersesion.Consulta("Execute Consulta341 '" & Grid2.TextMatrix(Grid2.ROW, 2) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)
            '
            '                        Set Label65.DataSource = mi_recordset
            '                        Label65.DataField = "PLocalN"
            '
            '                        mi_recordset.Close
            '                        Set mi_recordset = Nothing
            '
            '                        If Label65 = "" Then
            '                            Grid2.TextMatrix(Grid2.ROW, 4) = 0
            '
            '                            'Si la celda de cantidad esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 1) = 0
            '                                cantidad = 0
            '                            Else
            '                                cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
            '                            End If
            '
            '                            'Si la celda de Monto Adic. esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 5) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 5) = 0
            '                                montoadic = 0
            '                            Else
            '                                montoadic = Grid2.TextMatrix(Grid2.ROW, 5)
            '                            End If
            '
            '                            'Se suma o resta el costo unitario con la Monto Adic
            '                            Grid2.TextMatrix(Grid2.ROW, 6) = 0 + montoadic
            '
            '                            'Se multiplica la cantidad por el costo unitario real
            '                            Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            '                        Else
            '                            Grid2.TextMatrix(Grid2.ROW, 4) = Label65
            '
            '                            'Si la celda de cantidad esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 1) = 0
            '                                cantidad = 0
            '                            Else
            '                                cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
            '                            End If
            '
            '                            'Si la celda de Monto Adic. esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 5) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 5) = 0
            '                                montoadic = 0
            '                            Else
            '                                montoadic = Grid2.TextMatrix(Grid2.ROW, 5)
            '                            End If
            '
            '                            'Se suma o resta el costo unitario con la Monto Adic
            '                            Grid2.TextMatrix(Grid2.ROW, 6) = Label65 + montoadic
            '
            '                            'Se multiplica la cantidad por el costo unitario real
            '                            Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            '
            '                        End If
            '
            '                    ElseIf Check6.value = 1 Then
            '                        Set mi_recordset = New ADODB.Recordset
            '                        Call usersesion.Consulta("Execute Consulta342 '" & Grid2.TextMatrix(Grid2.ROW, 2) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)
            '
            '                        Set Label20.DataSource = mi_recordset
            '                        Label20.DataField = "PLocal"
            '
            '                        mi_recordset.Close
            '                        Set mi_recordset = Nothing
            '
            '                        If Label20 = "" Then
            '                            Grid2.TextMatrix(Grid2.ROW, 4) = 0
            '
            '                            'Si la celda de cantidad esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 1) = 0
            '                                cantidad = 0
            '                            Else
            '                                cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
            '                            End If
            '
            '                            'Si la celda de Monto Adic. esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 5) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 5) = 0
            '                                montoadic = 0
            '                            Else
            '                                montoadic = Grid2.TextMatrix(Grid2.ROW, 5)
            '                            End If
            '
            '                            'Se suma o resta el costo unitario con la Monto Adic
            '                            Grid2.TextMatrix(Grid2.ROW, 6) = 0 + montoadic
            '
            '                            'Se multiplica la cantidad por el costo unitario real
            '                            Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            '
            '                        Else
            '                            Grid2.TextMatrix(Grid2.ROW, 4) = Label20
            '
            '                            'Si la celda de cantidad esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 1) = 0
            '                                cantidad = 0
            '                            Else
            '                                cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
            '                            End If
            '
            '                            'Si la celda de Monto Adic. esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 5) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 5) = 0
            '                                montoadic = 0
            '                            Else
            '                                montoadic = Grid2.TextMatrix(Grid2.ROW, 5)
            '                            End If
            '
            '                            'Se suma o resta el costo unitario con la Monto Adic
            '                            Grid2.TextMatrix(Grid2.ROW, 6) = Label20 + montoadic
            '
            '                            'Se multiplica la cantidad por el costo unitario real
            '                            Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            '                        End If
            '                    End If
            '
            '                ElseIf Check2.value = 1 Then
            '
            '                    If Check5.value = 1 Then
            '
            '                        Set mi_recordset = New ADODB.Recordset
            '                        Call usersesion.Consulta("Execute Consulta343 '" & Grid2.TextMatrix(Grid2.ROW, 2) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)
            '
            '                        Set Label66.DataSource = mi_recordset
            '                        Label66.DataField = "PForaneoN"
            '
            '                        mi_recordset.Close
            '                        Set mi_recordset = Nothing
            '
            '                        If Label66 = "" Then
            '                            Grid2.TextMatrix(Grid2.ROW, 4) = 0
            '
            '                            'Si la celda de cantidad esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 1) = 0
            '                                cantidad = 0
            '                            Else
            '                                cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
            '                            End If
            '
            '                            'Si la celda de Monto Adic. esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 5) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 5) = 0
            '                                montoadic = 0
            '                            Else
            '                                montoadic = Grid2.TextMatrix(Grid2.ROW, 5)
            '                            End If
            '
            '                            'Se suma o resta el costo unitario con la Monto Adic
            '                            Grid2.TextMatrix(Grid2.ROW, 6) = 0 + montoadic
            '
            '                            'Se multiplica la cantidad por el costo unitario real
            '                            Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            '                        Else
            '                            Grid2.TextMatrix(Grid2.ROW, 4) = Label66
            '
            '                            'Si la celda de cantidad esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 1) = 0
            '                                cantidad = 0
            '                            Else
            '                                cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
            '                            End If
            '
            '                            'Si la celda de Monto Adic. esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 5) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 5) = 0
            '                                montoadic = 0
            '                            Else
            '                                montoadic = Grid2.TextMatrix(Grid2.ROW, 5)
            '                            End If
            '
            '                            'Se suma o resta el costo unitario con la Monto Adic
            '                            Grid2.TextMatrix(Grid2.ROW, 6) = Label66 + montoadic
            '
            '                            'Se multiplica la cantidad por el costo unitario real
            '                            Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            '                        End If
            '
            '                    ElseIf Check6.value = 1 Then
            '                        Set mi_recordset = New ADODB.Recordset
            '                        Call usersesion.Consulta("Execute Consulta344 '" & Grid2.TextMatrix(Grid2.ROW, 2) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)
            '
            '                        Set Label21.DataSource = mi_recordset
            '                        Label21.DataField = "PForaneo"
            '
            '                        mi_recordset.Close
            '                        Set mi_recordset = Nothing
            '
            '                        If Label21 = "" Then
            '                            Grid2.TextMatrix(Grid2.ROW, 4) = 0
            '
            '                            'Si la celda de cantidad esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 1) = 0
            '                                cantidad = 0
            '                            Else
            '                                cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
            '                            End If
            '
            '                            'Si la celda de Monto Adic. esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 5) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 5) = 0
            '                                montoadic = 0
            '                            Else
            '                                montoadic = Grid2.TextMatrix(Grid2.ROW, 5)
            '                            End If
            '
            '                            'Se suma o resta el costo unitario con la Monto Adic
            '                            Grid2.TextMatrix(Grid2.ROW, 6) = 0 + montoadic
            '
            '                            'Se multiplica la cantidad por el costo unitario real
            '                            Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            '                        Else
            '                            Grid2.TextMatrix(Grid2.ROW, 4) = Label21
            '
            '                            'Si la celda de cantidad esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 1) = 0
            '                                cantidad = 0
            '                            Else
            '                                cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
            '                            End If
            '
            '                            'Si la celda de Monto Adic. esta vacia
            '                            If Grid2.TextMatrix(Grid2.ROW, 5) = "" Then
            '                                Grid2.TextMatrix(Grid2.ROW, 5) = 0
            '                                montoadic = 0
            '                            Else
            '                                montoadic = Grid2.TextMatrix(Grid2.ROW, 5)
            '                            End If
            '
            '                            'Se suma o resta el costo unitario con la Monto Adic
            '                            Grid2.TextMatrix(Grid2.ROW, 6) = Label21 + montoadic
            '
            '                            'Se multiplica la cantidad por el costo unitario real
            '                            Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            '                        End If
            '                    End If
            '
            '                Else
            '                    'Combo3.Text = ""
            '                    Grid2.TextMatrix(Grid2.ROW, 3) = ""
            '                    Grid2.TextMatrix(Grid2.ROW, 4) = ""
            '                    Grid2.TextMatrix(Grid2.ROW, 5) = ""
            '                    Grid2.TextMatrix(Grid2.ROW, 6) = ""
            '                    Grid2.TextMatrix(Grid2.ROW, 7) = ""
            '                End If
            '
            '            Else
            '                MsgBox "La composición que escogio no existe", vbCritical, "Uniformes Altima"
            '                'Combo3.Text = ""
            '                Grid2.TextMatrix(Grid2.ROW, 3) = ""
            '                Grid2.TextMatrix(Grid2.ROW, 4) = ""
            '                Grid2.TextMatrix(Grid2.ROW, 5) = ""
            '                Grid2.TextMatrix(Grid2.ROW, 6) = ""
            '                Grid2.TextMatrix(Grid2.ROW, 7) = ""
            '
            '                If Combo3.Visible = True Then
            '                    KeepFocus = True
            '                End If
            '
            '            End If
            '
        End If

        '
    Else
        '        Grid2.TextMatrix(Grid2.ROW, 3) = ""
        '        Grid2.TextMatrix(Grid2.ROW, 4) = ""
        '        Grid2.TextMatrix(Grid2.ROW, 5) = ""
        '        Grid2.TextMatrix(Grid2.ROW, 6) = ""
        '        Grid2.TextMatrix(Grid2.ROW, 7) = ""
    End If

End Sub

Private Sub Combo4_Click()
    RazonSocialId = Combo4.ItemData(Combo4.ListIndex)
End Sub

Private Sub Combo4_KeyPress(KeyAscii As Integer)

    'CONVERTIR A MAYUSCULAS
    'KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Combo4_Change()

    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String

    'Prevent processing as a result of changes from code
    If m_bEditFromCode Then
        m_bEditFromCode = False

        Exit Sub

    End If

    With Combo4
        'Lookup list item matching text so far
        strPartial = .Text
        i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

        'If match found, append unmatched characters
        If i <> CB_ERR Then
            'Get full text of matching list item
            strTotal = .List(i)
            'Compute number of unmatched characters
            J = Len(strTotal) - Len(strPartial)

            '
            If J <> 0 Then
                'Append unmatched characters to string
                m_bEditFromCode = True
                .SelText = Right$(strTotal, J)
                'Select unmatched characters
                .SelStart = Len(strPartial)
                .SelLength = J
            Else

            End If

        Else

            If Combo4.Visible = True Then
                MsgBox "El cliente a facturar que selecciono no existe, Seleccione uno del combo", vbCritical, "Error de Selección"

                If Len(Combo4) <> 0 Then
                    Combo4.SelLength = Len(Combo4)
                    Combo4.SetFocus
                Else
                    Combo4.SetFocus
                End If
            End If
        End If

    End With

End Sub

Private Sub Combo4_Validate(KeepFocus As Boolean)
    Set rst = New ADODB.Recordset
    Call usersesion.Consulta("Execute VerificarRazonSocial " & Label30 & "," & RazonSocialId, mi_conexion, rst, False, False)

    Set Label60.DataSource = rst
    Label60.DataField = "NoRazonSocial"
    Label60 = Label60
        
    rst.Close
    Set rst = Nothing
        
    If RazonSocialId <> 0 And Label60 = "" Then
        MsgBox "El cliente facturado que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        KeepFocus = True
    End If

End Sub

Private Sub Text22_KeyPress(Index As Integer, KeyAscii As Integer)

    If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Then
    
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text3_Validate(KeepFocus As Boolean)

    Dim otroc  As Double

    Dim otrocu As Double
    
    If Text3.Text <> "" Then

        Dim cantidad As Double

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        cantidad = InStr(2, Text3.Text, "-")
        puntos = InStr(Inicio, Text3.Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text3.Text, ".")
        Loop

        cuantos = sCuantos
   
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text3.Text <> "" Then
                KeepFocus = True
                Text3.SelStart = 0
                Text3.SelLength = Len(Text3.Text)
            Else
                Text3.SetFocus
            End If
            
        Else

            If cuantos = 1 Or cuantos = 0 Then
            
            Else
                MsgBox "La cantidad que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text3.Text <> "" Then
                    KeepFocus = True
                    Text3.SelStart = 0
                    Text3.SelLength = Len(Text3.Text)
                Else
                    Text3.SetFocus
                End If
            End If
        End If

    Else
        Text3.Text = 0
    End If

End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text4_Validate(KeepFocus As Boolean)

    Dim otroc  As Double

    Dim otrocu As Double
    
    If Text4.Text <> "" Then

        Dim cantidad As Double

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        cantidad = InStr(2, Text4.Text, "-")
        puntos = InStr(Inicio, Text4.Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text4.Text, ".")
        Loop

        cuantos = sCuantos
   
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text4.Text <> "" Then
                KeepFocus = True
                Text4.SelStart = 0
                Text4.SelLength = Len(Text4.Text)
            Else
                Text4.SetFocus
            End If
            
        Else

            If cuantos = 1 Or cuantos = 0 Then
            
            Else
                MsgBox "La cantidad que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text4.Text <> "" Then
                    KeepFocus = True
                    Text4.SelStart = 0
                    Text4.SelLength = Len(Text4.Text)
                Else
                    Text4.SetFocus
                End If
            End If
        End If

    Else
        Text4.Text = 0
    End If

End Sub

Private Sub Text5_KeyDown(KeyCode As Integer, Shift As Integer)
    PantallaCaptura "Observaciones de la Factura", Text5
End Sub

Private Sub Text5_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    PantallaCaptura "Observaciones de la Factura", Text5
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text6_GotFocus()
    vnRowActual = Grid2.ROW
End Sub

Private Sub Text6_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text6_Validate (False)

        If nohay = 0 Then
            EditKeyCode Grid2, Text6, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text6, KeyCode, Shift
    End If

End Sub

Private Sub Text6_Validate(Cancel As Boolean)
    nohay = 0

    If Text6.Text <> "" Then
        If Grid2.TextMatrix(Grid2.ROW, 7) <> "" Then
            'Grid2.TextMatrix(Grid2.ROW, 7) = Text6.Text * Grid2.TextMatrix(Grid2.ROW, 6)
            Grid2.TextMatrix(Grid2.ROW, 9) = Format(Text6.Text * Grid2.TextMatrix(Grid2.ROW, 8), "0.00")
        Else
            'Grid2.TextMatrix(Grid2.ROW, 7) = Text6.Text * 0
            Grid2.TextMatrix(Grid2.ROW, 9) = Format(Text6.Text * 0, "0.00")
        End If

    Else
        Text6.Text = 0
        'Grid2.TextMatrix(Grid2.ROW, 7) = 0
        Grid2.TextMatrix(Grid2.ROW, 9) = Format(0, "0.00")
    End If

End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Text20_GotFocus()
    vnRowActual = Grid2.ROW
End Sub

Private Sub Text20_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text20_Validate (False)

        If nohay = 0 Then
            EditKeyCode Grid2, Text20, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text20, KeyCode, Shift
    End If

End Sub

Private Sub Text20_Validate(KeepFocus As Boolean)

    Dim cantidad As Double, preciounitario As Double, montoadic As Double

    nohay = 0
    
    If Text20.Text <> "" Then
    
        Dim cantidadguiones As Double
        
        cantidadguiones = InStr(2, Text20.Text, "-")
        
        If cantidadguiones <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text20 <> "" Then
                Text20.SelStart = 0
                Text20.SelLength = Len(Text20.Text)
                KeepFocus = True
            Else
                KeepFocus = True
            End If
        
        ElseIf Not IsNumeric(Text20.Text) Then
            MsgBox "lo que introdujiste no es una cantidad valida" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text20 <> "" Then
                Text20.SelStart = 0
                Text20.SelLength = Len(Text20.Text)
                KeepFocus = True
            Else
                KeepFocus = True
            End If

        Else
        
            '            Call CalculaFila
        
            '            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
            '                Grid2.TextMatrix(Grid2.ROW, 1) = 0
            '                cantidad = 0
            '            Else
            '                cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
            '            End If
            '
            '            If Grid2.TextMatrix(Grid2.ROW, 4) = "" Then
            '                Grid2.TextMatrix(Grid2.ROW, 4) = 0
            '                preciounitario = 0
            '            Else
            '                preciounitario = Grid2.TextMatrix(Grid2.ROW, 4)
            '            End If
            '
            '            Grid2.TextMatrix(Grid2.ROW, 5) = Text20.Text
            '            montoadic = Text20.Text
            '
            '            'Se suma o resta el costo unitario con la Monto Adic
            '            Grid2.TextMatrix(Grid2.ROW, 6) = preciounitario + montoadic
            '
            '            'Se multiplica la cantidad por el costo unitario real
            '            Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            
        End If

    Else
        '        Call CalculaFila
        '        Text20.Text = 0
        '
        '        If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
        '            Grid2.TextMatrix(Grid2.ROW, 1) = 0
        '            cantidad = 0
        '        Else
        '            cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
        '        End If
        '
        '        If Grid2.TextMatrix(Grid2.ROW, 4) = "" Then
        '            Grid2.TextMatrix(Grid2.ROW, 4) = 0
        '            preciounitario = 0
        '        Else
        '            preciounitario = Grid2.TextMatrix(Grid2.ROW, 4)
        '        End If
        '
        '        Grid2.TextMatrix(Grid2.ROW, 5) = Text20.Text
        '        montoadic = Text20.Text
        '
        '        'Se suma o resta el costo unitario con la Monto Adic
        '        Grid2.TextMatrix(Grid2.ROW, 6) = preciounitario + montoadic
        '
        '        'Se multiplica la cantidad por el costo unitario real
        '        Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
    End If

End Sub

Private Sub Text20_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Text21_GotFocus()
    vnRowActual = Grid2.ROW
End Sub

Private Sub Text21_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text21_Validate (False)

        If nohay = 0 Then
            EditKeyCode Grid2, Text21, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text21, KeyCode, Shift
    End If

End Sub

Private Sub Text21_Validate(KeepFocus As Boolean)

    Dim cantidad As Double, preciounitario As Double, montoadic As Double

    nohay = 0
    
    If Text21.Text <> "" Then
    
        Dim cantidadguiones As Double
        
        cantidadguiones = InStr(2, Text21.Text, "-")
        
        If cantidadguiones <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text21 <> "" Then
                Text21.SelStart = 0
                Text21.SelLength = Len(Text21.Text)
                KeepFocus = True
            Else
                KeepFocus = True
            End If
        
        ElseIf Not IsNumeric(Text21.Text) Then
            MsgBox "lo que introdujiste no es una cantidad valida" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text21 <> "" Then
                Text21.SelStart = 0
                Text21.SelLength = Len(Text21.Text)
                KeepFocus = True
            Else
                KeepFocus = True
            End If

        Else
            '            Call CalculaFila
            '            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
            '                Grid2.TextMatrix(Grid2.ROW, 1) = 0
            '                cantidad = 0
            '            Else
            '                cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
            '            End If
            '
            '            If Grid2.TextMatrix(Grid2.ROW, 4) = "" Then
            '                Grid2.TextMatrix(Grid2.ROW, 4) = 0
            '                preciounitario = 0
            '            Else
            '                preciounitario = Grid2.TextMatrix(Grid2.ROW, 4)
            '            End If
            '
            '            Grid2.TextMatrix(Grid2.ROW, 5) = Text21.Text
            '            montoadic = Text21.Text
            '
            '            'Se suma o resta el costo unitario con la Monto Adic
            '            Grid2.TextMatrix(Grid2.ROW, 6) = preciounitario + montoadic
            '
            '            'Se multiplica la cantidad por el costo unitario real
            '            Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            
        End If

    Else
        '        Text21.Text = 0
        '
        '        If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
        '            Grid2.TextMatrix(Grid2.ROW, 1) = 0
        '            cantidad = 0
        '        Else
        '            cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
        '        End If
        '
        '        If Grid2.TextMatrix(Grid2.ROW, 4) = "" Then
        '            Grid2.TextMatrix(Grid2.ROW, 4) = 0
        '            preciounitario = 0
        '        Else
        '            preciounitario = Grid2.TextMatrix(Grid2.ROW, 4)
        '        End If
        '
        '        Grid2.TextMatrix(Grid2.ROW, 5) = Text21.Text
        '        montoadic = Text21.Text
        '
        '        'Se suma o resta el costo unitario con la Monto Adic
        '        Grid2.TextMatrix(Grid2.ROW, 6) = preciounitario + montoadic
        '
        '        'Se multiplica la cantidad por el costo unitario real
        '        Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
    End If

End Sub

Private Sub Text21_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub cmdAgregar_Click()

    If vPantallaCaptura Then
        vPantallaCaptura = False

        Exit Sub

    End If
    
    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then

        Dim i As Integer
        
        oFactura.IdNoDocumento = 0
        oFactura.NoDocumento = "0"
        Label1.Caption = "No. Factura:"
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute NuevoIdentityFactura", mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
            oFactura.FolioAuxiliar = mi_recordset.Fields("Identity")
            Text1.Text = oFactura.FolioAuxiliar
            Label1.Caption = "No. Auxiliar:"
        Else
            oFactura.FolioAuxiliar = 0
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        '        If Text1.Text = "" Then
        '            MsgBox "Introduce un No. de Factura", vbExclamation, "Uniformes Altima"
        '            Exit Sub
        '        End If
        '
        '        Set mi_recordset = New ADODB.Recordset
        '        Call usersesion.Consulta("Execute Consulta346 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        '
        '        Set Label11.DataSource = mi_recordset
        '        Label11.DataField = "NoDocumento"
        '        mi_recordset.Close
        '        Set mi_recordset = Nothing
        '
        '        If Text1.Text = "" Then
        '            MsgBox "Introduce el No. de Factura.", vbExclamation + vbOKOnly
        '            Text1.SetFocus
        '        Else

        '            If Label11 = "" Then
        'Cambiar el nombre al Botón
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        'Cambiar las propiedades de los controles
        Text1.Locked = True
        Text2.Enabled = True
        Text22(0).Enabled = True: Text22(1).Enabled = True: Text22(2).Enabled = True
        Text5.Enabled = True
        Text19.Enabled = True
        Text8(1).Enabled = True
        Text8(2).Enabled = True
        Text9(1).Enabled = True
        Text9(2).Enabled = True
        Text10(1).Enabled = True
        Text10(2).Enabled = True
        Text11(1).Enabled = True
        Text11(2).Enabled = True
        Text12(1).Enabled = True
        Text12(2).Enabled = True
        Text13(0).Enabled = True
        Text13(1).Enabled = True
        Text13(2).Enabled = True
        Text14(0).Enabled = True
        Text14(1).Enabled = True
        Text14(2).Enabled = True
        Text15(0).Enabled = True
        Text15(1).Enabled = True
        Text15(2).Enabled = True
        Grid2.Enabled = True
        Grid2.Visible = True
        dt1.Enabled = False
        dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
        LlenaCombo1
        LlenaCombo5
        LlenaCombo6 0
        LlenaCombo6 1
        LlenaCombo6 2
        LlenaCombo8 0
        LlenaCombo8 1
        LlenaCombo8 2
        Combo1.Enabled = True
        Combo5.Enabled = True
        Combo6(0).Enabled = True: Combo6(1).Enabled = True: Combo6(2).Enabled = True
        Combo8(0).Enabled = True
        Combo8(1).Enabled = True
        Combo8(2).Enabled = True
        Combo4.Clear
        Combo4.Enabled = False
        Check1.Enabled = True
        Check2.Enabled = True
        Check3.Enabled = True
        Check4.Enabled = True
        Check5.Enabled = True
        Check6.Enabled = True
        cmdBuscar.Enabled = False
        cmdCalcula.Enabled = True
        cmdGuardar.Enabled = True
        cmdCerrar.Enabled = False
                
        CabeceraGrid
        'Primerafecha
        Text19.SetFocus

        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col

        ' Mostrar los números en las filas
        For i = 1 To Grid2.Rows - 1
            Grid2.TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila

        '            Else
        '                MsgBox "El No. de Factura ya existe, no se puede agregar", vbCritical, "Error al Agregar el No. de Factura"
        '                Text1.Text = ""
        '                Text1.SetFocus
        '            End If
        '        End If
    
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Nuevo Registro") = vbYes Then
        Query = "Execute EliminarIdentityFactura " & oFactura.FolioAuxiliar
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
    
        Label1.Caption = "No. Factura:"
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        Text1.Locked = True
        Text2.Enabled = False
        Text22(0).Enabled = False: Text22(1).Enabled = False: Text22(2).Enabled = False
        Text3.Enabled = False
        Text4.Enabled = False
        Text5.Enabled = False
        Text19.Enabled = False
        Text8(1).Enabled = False
        Text8(2).Enabled = False
        Text9(1).Enabled = False
        Text9(2).Enabled = False
        Text10(1).Enabled = False
        Text10(2).Enabled = False
        Text11(1).Enabled = False
        Text11(2).Enabled = False
        Text12(1).Enabled = False
        Text12(2).Enabled = False
        Text13(0).Enabled = False
        Text13(1).Enabled = False
        Text13(2).Enabled = False
        Text14(0).Enabled = False
        Text14(1).Enabled = False
        Text14(2).Enabled = False
        Text15(0).Enabled = False
        Text15(1).Enabled = False
        Text15(2).Enabled = False
        Text16.Enabled = False
        Text17.Enabled = False
        Text18.Enabled = False
        Grid2.Enabled = False
        Grid2.Visible = False
        dt1.Enabled = False
        Combo1.Clear
        Combo5.Clear
        Combo6(0).Clear: Combo6(1).Clear: Combo6(2).Clear
        Combo8(0).Clear
        Combo8(1).Clear
        Combo8(2).Clear
        LlenaCombo1
        LlenaCombo5
        LlenaCombo6 0
        LlenaCombo6 1
        LlenaCombo6 2
        LlenaCombo8 0
        LlenaCombo8 1
        LlenaCombo8 2
        Combo1.Enabled = False
        Combo5.Enabled = False
        Combo6(0).Enabled = False: Combo6(1).Enabled = False: Combo6(2).Enabled = False
        Combo8(0).Enabled = False
        Combo8(1).Enabled = False
        Combo8(2).Enabled = False
        Combo4.Clear
        Combo4.Enabled = False
        Check1.value = 0
        Check2.value = 0
        Check3.value = 0
        Check4.value = 0
        Check5.value = 0
        Check6.value = 0
        Check1.Enabled = False
        Check2.Enabled = False
        Check3.Enabled = False
        Check4.Enabled = False
        Check5.Enabled = False
        Check6.Enabled = False
        Text1.Text = ""
        Text2.Text = ""
        Text22(0).Text = "": Text22(1).Text = "": Text22(2).Text = ""
        Text3.Text = 0
        Text4.Text = 0
        Text5.Text = ""
        Text19.Text = ""
        Text8(1).Text = ""
        Text8(2).Text = ""
        Text9(1).Text = ""
        Text9(2).Text = ""
        Text10(1).Text = ""
        Text10(2).Text = ""
        Text11(1).Text = ""
        Text11(2).Text = ""
        Text12(1).Text = ""
        Text12(2).Text = ""
        Text13(0).Text = ""
        Text13(1).Text = ""
        Text13(2).Text = ""
        Text13(3).Text = ""
        Text14(0).Text = ""
        Text14(1).Text = ""
        Text14(2).Text = ""
        Text14(3).Text = ""
        Text15(0).Text = ""
        Text15(1).Text = ""
        Text15(2).Text = ""
        Text15(3).Text = ""
        Text16.Text = 0
        Text17.Text = 0
        Text18.Text = 0
        dt1.value = Date
        dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
        Grid4.Enabled = False
        Grid4.Visible = False
        OcultarControles
        cmdAgregar.Enabled = True
        cmdBuscar.Enabled = False
        cmdModificar.Enabled = False
        cmdCalcula.Enabled = False
        cmdGuardar.Enabled = False
        cmdEliminar.Enabled = False
        cmdCerrar.Enabled = True
        '        Text1.SetFocus

        i = 1

        For i = 1 To Grid2.Rows - 1

            If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Then
                Grid2.Clear
                Grid2.TextMatrix(0, 1) = "Cantidad"
                Grid2.TextMatrix(0, 2) = "U Med"
                Grid2.TextMatrix(0, 3) = "Prenda"
                Grid2.TextMatrix(0, 4) = "Composición"
                Grid2.TextMatrix(0, 5) = "Costo Unitario"
                Grid2.TextMatrix(0, 6) = "% Adic"
                Grid2.TextMatrix(0, 7) = "Monto Adic"
                Grid2.TextMatrix(0, 8) = "Importe"
                Grid2.TextMatrix(0, 9) = "Importe Neto"
                Grid2.TextMatrix(0, 10) = "Observación"
            End If

        Next

        Grid2.Enabled = False
        Grid2.Visible = False
    End If

End Sub

Private Sub cmdBuscar_Click()

    If vPantallaCaptura Then
        vPantallaCaptura = False

        Exit Sub

    End If

    '    If Text1.Text = "" Then
    '        MsgBox "Introduce un numero de Factura a buscar", vbExclamation + vbOKOnly
    '        Text1.SetFocus
    '    Else
    'Consulta para saber si el No. Factura existe
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute VerificaExistenciaFactura " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
        
    'Si no existe
    If Not mi_recordset.EOF Then
        mi_recordset.Close
        Set mi_recordset = Nothing
                    
        If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
    
            'Consulta para traer los registros de la bd
               
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute BuscarFactura " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
                            
            'Si no hay registros
            If mi_recordset.BOF Then
                'MsgBox "La Factura No: " & Text1.Text & " que busca no existe", vbCritical, "Error al buscar la factura"
                MsgBox "La Factura que busca no existe", vbCritical, "Error al buscar la factura"
                'Text1.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                'Si hay registros
                'Se cambia de nombre este botón y la imagen
                    
                Label1.Caption = "No. Factura:"
                Text1.Text = mi_recordset("Nodocumento").value
                    
                If mi_recordset.Fields("EsCfd") = "S" And (Len(Trim(mi_recordset.Fields("Serie"))) <= 0) And mi_recordset.Fields("NoDocumento") = 0 Then
                    Text1.Text = mi_recordset("FacturaId").value
                    Label1.Caption = "No. Auxiliar:"
                End If
                    
                cmdBuscar.Caption = "Cancelar"
                cmdBuscar.Picture = Picture3.Picture
                cmdBuscar.ToolTipText = "Cancelar"
                Text1.Locked = True
                Text2.Enabled = True
                Text22(0).Enabled = True: Text22(1).Enabled = True: Text22(2).Enabled = True
                Text5.Enabled = True
                Text19.Enabled = True
                Text8(1).Enabled = True
                Text8(2).Enabled = True
                Text9(1).Enabled = True
                Text9(2).Enabled = True
                Text10(1).Enabled = True
                Text10(2).Enabled = True
                Text11(1).Enabled = True
                Text11(2).Enabled = True
                Text12(1).Enabled = True
                Text12(2).Enabled = True
                Text13(0).Enabled = True
                Text13(1).Enabled = True
                Text13(2).Enabled = True
                Text14(0).Enabled = True
                Text14(1).Enabled = True
                Text14(2).Enabled = True
                Text15(0).Enabled = True
                Text15(1).Enabled = True
                Text15(2).Enabled = True
                Label57.Visible = True
                Label58.Visible = True
                Grid2.Enabled = True
                Grid2.Visible = True
                dt1.Enabled = False
                LlenaCombo1
                LlenaCombo5
                LlenaCombo6 0
                LlenaCombo6 1
                LlenaCombo6 2
                LlenaCombo8 0
                LlenaCombo8 1
                LlenaCombo8 2
                Combo1.Enabled = True
                Combo5.Enabled = True
                Combo6(0).Enabled = True: Combo6(1).Enabled = True: Combo6(2).Enabled = True
                Combo8(0).Enabled = True
                Combo8(1).Enabled = True
                Combo8(2).Enabled = True
                Check1.Enabled = True
                Check2.Enabled = True
                Check3.Enabled = True
                Check4.Enabled = True
                Check5.Enabled = True
                Check6.Enabled = True
                cmdAgregar.Enabled = False
                cmdModificar.Enabled = True
                cmdCalcula.Enabled = True
                cmdGuardar.Enabled = False
                cmdEliminar.Enabled = True
                cmdCerrar.Enabled = False
                cmdBuscar.Enabled = True
                CabeceraGrid
                    
                'Llena los datos de la consulta en cada control
                'Text1.Text = mi_recordset("Nodocumento").value
                Text2.Text = mi_recordset("NoPedido").value
                Text19.Text = mi_recordset("NoFacturaLiga").value
                dt1.value = mi_recordset("FechaFactura").value
                dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
                Combo1.Text = mi_recordset("NomCliente").value
                combo1_Validate (False)
                Combo4.Text = mi_recordset("RazSocial").value
                Combo5.Text = Trim(mi_recordset("Impuesto1").value)
                Impuesto1Id = mi_recordset("Impuesto1Id").value
                    
                Combo6(0).Text = mi_recordset("NomFormaPago1").value
                vFormaPagoId0 = mi_recordset("FormaPagoId1").value
                Text22(0).Text = mi_recordset("NumCtaPago1").value
                    
                Combo6(1).Text = mi_recordset("NomFormaPago2").value
                vFormaPagoId1 = mi_recordset("FormaPagoId2").value
                Text22(1).Text = mi_recordset("NumCtaPago2").value
                    
                Combo6(2).Text = mi_recordset("NomFormaPago3").value
                vFormaPagoId2 = mi_recordset("FormaPagoId3").value
                Text22(2).Text = mi_recordset("NumCtaPago3").value
                    
                Set Label30.DataSource = mi_recordset
                Label30.DataField = "NumCliente"
                Set Label60.DataSource = mi_recordset
                Label60.DataField = "NoRazonSocial"
                Set Label14.DataSource = mi_recordset
                Label14.DataField = "PLocal"
                RazonSocialId = mi_recordset("NoRazonSocial").value
                    
                If Label14 = 1 Then
                    Check1.value = 1
                Else
                    Check2.value = 1
                End If
                    
                Set Label15.DataSource = mi_recordset
                Label15.DataField = "DesPorc"
    
                If Label15 = 1 Then
                    Check3.value = 1
                Else
                    Check4.value = 1
                End If
                    
                Text3 = mi_recordset("CantPorc").value
                Text4 = mi_recordset("CantMont").value
                Text8(1).Text = mi_recordset("Porcentaje1").value
                Text8(2).Text = mi_recordset("Etapa1").value
                Text9(1).Text = mi_recordset("Porcentaje2").value
                Text9(2).Text = mi_recordset("Etapa2").value
                Text10(1).Text = mi_recordset("Porcentaje3").value
                Text10(2).Text = mi_recordset("Etapa3").value
                Text11(1).Text = mi_recordset("Porcentaje4").value
                Text11(2).Text = mi_recordset("Etapa4").value
                Text12(1).Text = mi_recordset("Porcentaje5").value
                Text12(2).Text = mi_recordset("Etapa5").value
                    
                If Text8(1).Text = 0 And Text8(2).Text = "." Then
                    Text8(1).Text = ""
                    Text8(2).Text = ""
                End If
                    
                If Text9(1).Text = 0 And Text9(2).Text = "." Then
                    Text9(1).Text = ""
                    Text9(2).Text = ""
                End If
                    
                If Text10(1).Text = 0 And Text10(2).Text = "." Then
                    Text10(1).Text = ""
                    Text10(2).Text = ""
                End If
                    
                If Text11(1).Text = 0 And Text11(2).Text = "." Then
                    Text11(1).Text = ""
                    Text11(2).Text = ""
                End If
                    
                If Text12(1).Text = 0 And Text12(2).Text = "." Then
                    Text12(1).Text = ""
                    Text12(2).Text = ""
                End If
                    
                Text16 = mi_recordset("Subtotal").value
                Text17 = mi_recordset("IvaFac").value
                Text18 = mi_recordset("TotalFac").value
                    
                If IsNull(mi_recordset("ObservacionesFac").value) Then
                    Text5 = "."
                Else
                    Text5 = mi_recordset("ObservacionesFac").value
                End If
                    
                Set Label58.DataSource = mi_recordset
                Label58.DataField = "Status"
                    
                Set Label64.DataSource = mi_recordset
                Label64.DataField = "PNuevos"
                    
                If Label64 = 1 Then
                    Check5.value = 1
                Else
                    Check6.value = 1
                End If
                    
                mi_recordset.Close
                Set mi_recordset = Nothing
                    
                CargaGrid2
                Text19.SelLength = Len(Text19.Text)
                Text19.SetFocus
            End If
            
            'Si se desea Cancelar se cambian las propiedades de los controles
        ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Edición del registro") = vbYes Then
            'Se cambia de nombre este botón y la imagen
                
            Label1.Caption = "No. Factura:"
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture2.Picture
            cmdBuscar.ToolTipText = "Buscar un Registro"
            Text1.Locked = True
            Text2.Enabled = False
            Text22(0).Enabled = False: Text22(1).Enabled = False: Text22(2).Enabled = False
            Text3.Enabled = False
            Text4.Enabled = False
            Text5.Enabled = False
            Text19.Enabled = False
            Text8(1).Enabled = False
            Text8(2).Enabled = False
            Text9(1).Enabled = False
            Text9(2).Enabled = False
            Text10(1).Enabled = False
            Text10(2).Enabled = False
            Text11(1).Enabled = False
            Text11(2).Enabled = False
            Text12(1).Enabled = False
            Text12(2).Enabled = False
            Text13(0).Enabled = False
            Text13(1).Enabled = False
            Text13(2).Enabled = False
            Text14(0).Enabled = False
            Text14(1).Enabled = False
            Text14(2).Enabled = False
            Text15(0).Enabled = False
            Text15(1).Enabled = False
            Text15(2).Enabled = False
            Text16.Enabled = False
            Text17.Enabled = False
            Text18.Enabled = False
            Grid2.Enabled = False
            Grid2.Visible = False
            dt1.Enabled = False
            cmdCalcula.Enabled = False
            Combo1.Clear
            Combo5.Clear
            Combo6(0).Clear: Combo6(1).Clear: Combo6(2).Clear
            Combo8(0).Clear
            Combo8(1).Clear
            Combo8(2).Clear
            LlenaCombo1
            LlenaCombo5
            LlenaCombo6 0
            LlenaCombo6 1
            LlenaCombo6 2
            LlenaCombo8 0
            LlenaCombo8 1
            LlenaCombo8 2
            Combo1.Enabled = False
            Combo5.Enabled = False
            Combo6(0).Enabled = False: Combo6(1).Enabled = False: Combo6(2).Enabled = False
            Combo8(0).Enabled = False
            Combo8(1).Enabled = False
            Combo8(2).Enabled = False
            Check1.value = 0
            Check2.value = 0
            Check3.value = 0
            Check4.value = 0
            Check5.value = 0
            Check6.value = 0
            Check1.Enabled = False
            Check2.Enabled = False
            Check3.Enabled = False
            Check4.Enabled = False
            Check5.Enabled = False
            Check6.Enabled = False
            Text1.Text = ""
            Text2.Text = ""
            Text22(0).Text = "": Text22(1).Text = "": Text22(2).Text = ""
            Text3.Text = 0
            Text4.Text = 0
            Text5.Text = ""
            Text19.Text = ""
            Text8(1).Text = ""
            Text8(2).Text = ""
            Text9(1).Text = ""
            Text9(2).Text = ""
            Text10(1).Text = ""
            Text10(2).Text = ""
            Text11(1).Text = ""
            Text11(2).Text = ""
            Text12(1).Text = ""
            Text12(2).Text = ""
            Text13(0).Text = ""
            Text13(1).Text = ""
            Text13(2).Text = ""
            Text13(3).Text = ""
            Text14(0).Text = ""
            Text14(1).Text = ""
            Text14(2).Text = ""
            Text14(3).Text = ""
            Text15(0).Text = ""
            Text15(1).Text = ""
            Text15(2).Text = ""
            Text15(3).Text = ""
            Text16.Text = 0
            Text17.Text = 0
            Text18.Text = 0
            Label57.Visible = False
            Label58.Visible = False
            dt1.value = Date
            dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
            Grid4.Enabled = False
            Grid4.Visible = False
            OcultarControles
            Combo4.Clear
            Combo4.Enabled = False
            cmdAgregar.Enabled = True
            cmdBuscar.Enabled = False
            cmdModificar.Enabled = False
            cmdCalcula.Enabled = False
            cmdGuardar.Enabled = False
            cmdEliminar.Enabled = False
            cmdCerrar.Enabled = True
    
            Dim i As Integer

            'Text1.SetFocus
    
            i = 1

            For i = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Then
                    Grid2.Clear
                    Grid2.TextMatrix(0, 1) = "Cantidad"
                    Grid2.TextMatrix(0, 2) = "U Med"
                    Grid2.TextMatrix(0, 3) = "Prenda"
                    Grid2.TextMatrix(0, 4) = "Composición"
                    Grid2.TextMatrix(0, 5) = "Costo Unitario"
                    Grid2.TextMatrix(0, 6) = "% Adic"
                    Grid2.TextMatrix(0, 7) = "Monto Adic"
                    Grid2.TextMatrix(0, 8) = "Importe"
                    Grid2.TextMatrix(0, 9) = "Importe Neto"
                    Grid2.TextMatrix(0, 10) = "Observación"
                End If

            Next
                
            Grid2.Enabled = False
            Grid2.Visible = False
        End If

    Else
        '            MsgBox "El No. de Factura no existe, verifique que escribio correctamente el No. de Factura", vbCritical, "Error al Agregar el No. de Pedido"
        MsgBox "La Factura no existe", vbCritical, "Error al Buscar la Factura"
        mi_recordset.Close
        Set mi_recordset = Nothing
        Text1.Text = ""
        'Text1.SetFocus
    End If

    '    End If
End Sub

Public Sub CargaGrid2()

    Dim temp As Integer

    Dim i    As Integer
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarPartidasFacturaDetalle " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)

    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Cantidad"
    Set Label74.DataSource = mi_recordset
    Label74.DataField = "Unidad"
    Set Label35.DataSource = mi_recordset
    Label35.DataField = "Prenda"
    Set Label36.DataSource = mi_recordset
    Label36.DataField = "Composicion"
    Set Label37.DataSource = mi_recordset
    Label37.DataField = "PrecioUnit"
    Set Label38.DataSource = mi_recordset
    Label38.DataField = "MontoAdicional"
    Set Label68.DataSource = mi_recordset
    Label68.DataField = "Importe"
    Set Label69.DataSource = mi_recordset
    Label69.DataField = "ImporteNeto"
    Set Label39.DataSource = mi_recordset
    Label39.DataField = "ObservacionFDet"
    
    Grid2.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 1) = Label34 'Cantidad

        If mi_recordset.Fields("UnidadMedidaID") = 0 And UCase(mi_recordset.Fields("Unidad")) = "PZ." Then
            Grid2.TextMatrix(i, 2) = "Pza." 'Unidad
        Else
            Grid2.TextMatrix(i, 2) = Label74 'Unidad
        End If

        Grid2.TextMatrix(i, 3) = Label35  'Prenda
        Grid2.TextMatrix(i, 4) = Label36  'Composicion
        Grid2.TextMatrix(i, 5) = Format(Label37, "0.00")  'Precio Unit
        Grid2.TextMatrix(i, 6) = Format(mi_recordset.Fields("PorcDesc"), "0.00") '% Descuento
        Grid2.TextMatrix(i, 7) = Format(mi_recordset.Fields("MontDesc"), "0.00") 'Label38  'Monto Descuento
        Grid2.TextMatrix(i, 8) = Format(Label68, "0.00")  'Importe
        Grid2.TextMatrix(i, 9) = Format(Label69, "0.00")  'ImporteNeto
        Grid2.TextMatrix(i, 10) = Label39  'Observaciones
        Grid2.TextMatrix(i, 11) = mi_recordset.Fields("UnidadMedidaID")
        Grid2.TextMatrix(i, 12) = mi_recordset.Fields("FamPrendaID")
        Grid2.TextMatrix(i, 13) = mi_recordset.Fields("FamComposicionID")
        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    ' Mostrar los números en las filas
    For i = 1 To Grid2.Rows - 1
        Grid2.TextMatrix(i, 0) = i
    Next

    Grid2.ROW = Grid2.ROW
    Grid2.col = Grid2.col

    ' Si es una nueva celda
    With Grid2
        .Rows = .Rows + 1
        .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarPartidasAdicFacturaDetalle " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)

    Do While Not mi_recordset.EOF

        Select Case mi_recordset.Fields("Consecutivo")

            Case 97
                Text13(0).Text = mi_recordset.Fields("Cantidad")  'Cantidad

                If mi_recordset.Fields("UnidadMedidaId") = 0 And UCase(mi_recordset.Fields("Unidad")) = "PZ." Then
                    Combo8(0).Text = mi_recordset.Fields("Unidad") = "Sin Definir"  'Unidad
                Else
                    Combo8(0).Text = mi_recordset.Fields("Unidad")  'Unidad
                End If

                Text13(1).Text = mi_recordset.Fields("Prenda")  'Prenda
                Text13(2).Text = mi_recordset.Fields("PrecioUnit")  'Precio Unit
                Text13(3).Text = mi_recordset.Fields("ImporteNeto")  'Importe
                vUnidadMedidaId0 = mi_recordset.Fields("UnidadMedidaId")

            Case 98
                Text14(0).Text = mi_recordset.Fields("Cantidad")  'Cantidad

                If mi_recordset.Fields("UnidadMedidaId") = 0 And UCase(mi_recordset.Fields("Unidad")) = "PZ." Then
                    Combo8(1).Text = mi_recordset.Fields("Unidad") = "Sin Definir"  'Unidad
                Else
                    Combo8(1).Text = mi_recordset.Fields("Unidad")  'Unidad
                End If

                Text14(1).Text = mi_recordset.Fields("Prenda")  'Prenda
                Text14(2).Text = mi_recordset.Fields("PrecioUnit")  'Precio Unit
                Text14(3).Text = mi_recordset.Fields("ImporteNeto")  'Importe
                vUnidadMedidaId1 = mi_recordset.Fields("UnidadMedidaId")

            Case 99
                Text15(0).Text = mi_recordset.Fields("Cantidad")  'Cantidad

                If mi_recordset.Fields("UnidadMedidaId") = 0 And UCase(mi_recordset.Fields("Unidad")) = "PZ." Then
                    Combo8(2).Text = mi_recordset.Fields("Unidad") = "Sin Definir"  'Unidad
                Else
                    Combo8(2).Text = mi_recordset.Fields("Unidad")  'Unidad
                End If

                Text15(1).Text = mi_recordset.Fields("Prenda")  'Prenda
                Text15(2).Text = mi_recordset.Fields("PrecioUnit")  'Precio Unit
                Text15(3).Text = mi_recordset.Fields("ImporteNeto")  'Importe
                vUnidadMedidaId2 = mi_recordset.Fields("UnidadMedidaId")
    
        End Select
        
        mi_recordset.MoveNext
    Loop
    
End Sub

Private Sub cmdGuardar_Click()

    Dim i As Long

    '    If Text1.Text = "" Or cmdBuscar.Enabled = True Then
    '        MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
    '        Text1.SetFocus
    
    If cmdBuscar.Enabled = True Then
        MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
        '        Text1.SetFocus
    Else
        'Consulta para saber si la factura ya esta guardada
        '        Set mi_recordset = New ADODB.Recordset
        '        Call usersesion.Consulta("Execute Consulta351 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        '
        '        Set Label25.DataSource = mi_recordset
        '        Label25.DataField = "NoDocumento"
        '
        '        mi_recordset.Close
        '        Set mi_recordset = Nothing
        '
        '        'Si ya esta guardada
        '        If Label25 <> "" Then
        '            MsgBox ("El No. de Factura ya existe, no se puede Guardar"), vbCritical, "Error al Guardar la Factura"
        '
        '        Else   'Si no esta guardada
        '
        '            'Consulta para saber si el status no es cancelado
        '            Set mi_recordset = New ADODB.Recordset
        '            Call usersesion.Consulta("Execute Consulta352 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        '
        '            'Si no esta canceldo
        '            If mi_recordset.EOF Then
        '                mi_recordset.Close
        '                Set mi_recordset = Nothing
        '
        '                'Consulta para saber si el status no ha sido impreso
        '                Set mi_recordset = New ADODB.Recordset
        '                Call usersesion.Consulta("Execute Consulta353 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        '
        '                'si no ha sido impreso
        '                If mi_recordset.EOF Then
        '                    mi_recordset.Close
        '                    Set mi_recordset = Nothing
                    
        'Entra al evento del boton Calcular
        vbVerificaCampos = True
        cmdCalcula_Click
                    
        'Entra al procedimiento
        rellena
                    
        If Salir = 1 Then

            Exit Sub

        End If
                    
        'Si la factura es mayor a 0
        If totalfactura > 0 Then
            'si la factura liga esta en blanco o en cero, entonces se liga asi misma; de lo contrario se entiende
            'que se ligara a un folio de factura ya emitida.
                        
            If (Len(Trim(Text19.Text)) <= 0) Or (IIf(Len(Trim(Text19.Text)) <= 0, 0, Text19.Text) <= 0) Then
                Text19.Text = Text1.Text
            End If
                                                
            'Comando para insertar un registro
            Set mi_comando = New ADODB.Command
                        
            Query = "Execute AgregarFactura "
            Query = Query & "" & oFactura.FolioAuxiliar & ","
            Query = Query & "1,"
            Query = Query & "1,"
            Query = Query & "'" & Text2.Text & "',"
            Query = Query & "" & Text19.Text & ","
            Query = Query & "'" & Format(dt1.value, "yyyymmdd") & "',"
            Query = Query & "" & Label30 & ","
            Query = Query & "" & Label60 & ","
            Query = Query & "" & TipoPLocal & ","
            Query = Query & "" & TipoPForaneo & ","
            Query = Query & "" & DescPorc & ","
            Query = Query & "" & DescMont & ","
            Query = Query & "" & Text3.Text & ","
            Query = Query & "" & Text4.Text & ","
            Query = Query & "" & Text8(0).Text & ","
            Query = Query & "" & Text8(1).Text & ","
            Query = Query & "'" & Text8(2).Text & "',"
            Query = Query & "" & Text9(0).Text & ","
            Query = Query & "" & Text9(1).Text & ","
            Query = Query & "'" & Text9(2).Text & "',"
            Query = Query & "" & Text10(0).Text & ","
            Query = Query & "" & Text10(1).Text & ","
            Query = Query & "'" & Text10(2).Text & "',"
            Query = Query & "" & Text11(0).Text & ","
            Query = Query & "" & Text11(1).Text & ","
            Query = Query & "'" & Text11(2).Text & "',"
            Query = Query & "" & Text12(0).Text & ","
            Query = Query & "" & Text12(1).Text & ","
            Query = Query & "'" & Text12(2).Text & "',"
            Query = Query & "" & SubTotalInicial & ","
            Query = Query & "" & Descuento & ","
            Query = Query & "" & Text16.Text & ","
            Query = Query & "" & Text17.Text & ","
            Query = Query & "" & Text18.Text & ","
            Query = Query & "" & Impuesto1Id & ","
            Query = Query & "'" & Text5.Text & "',"
            Query = Query & "" & vFormaPagoId0 & ","
            Query = Query & "'" & Text22(0).Text & "',"
            Query = Query & "" & vFormaPagoId1 & ","
            Query = Query & "'" & Text22(1).Text & "',"
            Query = Query & "" & vFormaPagoId2 & ","
            Query = Query & "'" & Text22(2).Text & "',"
            Query = Query & "'Capturado',"
            Query = Query & "" & TipoPNuevos & ","
            Query = Query & "" & TipoPAnteriores & ","
            Query = Query & "'" & oFactura.EsCFD & "',"
            Query = Query & "" & oFactura.Empresa & ","
            Query = Query & "'N',"
            Query = Query & "'S',"
            Query = Query & "'S',"
            Query = Query & "'" & oFactura.Usuario & "'"
                        
            registro = 0
            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
            '                        Set mi_recordset = New ADODB.Recordset
            '                        Call usersesion.Consulta("Execute ObtenerUltimoIdFactura", mi_conexion, mi_recordset, False, False)
            '
            '                        If Not mi_recordset.EOF Then
            '                            oFactura.IdNoDocumento = mi_recordset.Fields("FacturaId")
            '                        End If
            '
            '                        mi_recordset.Close
            '                        Set mi_recordset = Nothing
                        
            oFactura.IdNoDocumento = oFactura.FolioAuxiliar
                        
            'Inicia la inserción de Registros de la tabla
            For i = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" And Grid2.TextMatrix(i, 4) <> "" Then
                                    
                        If Grid2.TextMatrix(i, 6) = "" Then
                            Grid2.TextMatrix(i, 6) = 0
                        End If
                                    
                        If Grid2.TextMatrix(i, 10) = "" Then
                            Grid2.TextMatrix(i, 10) = "."
                        End If
                                    
                        'Busca la clave del producto
                                    
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute BuscaIdPrendaFacturaDetalle '" & Grid2.TextMatrix(i, 3) & "','" & Grid2.TextMatrix(i, 4) & "'", mi_conexion, mi_recordset, False, False)
                        
                        If Not mi_recordset.EOF Then
                            IdClaveProducto = mi_recordset.Fields("IdPrenda")
                        Else
                            IdClaveProducto = ""
                        End If
                        
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                                    
                        'Comando para insertar un registro
                                    
                        Query = "Execute AgregarFacturaDetalle "
                        Query = Query & "1,"
                        Query = Query & "1,"
                        'Query = Query & "" & Text1.Text & ","
                        Query = Query & "'" & Text2.Text & "',"
                        Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
                        Query = Query & "" & Val(Grid2.TextMatrix(i, 5)) & ","
                        Query = Query & "" & Val(Grid2.TextMatrix(i, 6)) & ","
                        Query = Query & "" & Val(Grid2.TextMatrix(i, 7)) & ","
                        Query = Query & "" & Val(Grid2.TextMatrix(i, 8)) & ","
                        Query = Query & "" & Val(Grid2.TextMatrix(i, 9)) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 10) & "',"
                        Query = Query & "" & oFactura.IdNoDocumento & ","
                        Query = Query & "" & oFactura.Empresa & ","
                        'Query = Query & "'" & "PZ." & "',"
                        Query = Query & "'" & IdClaveProducto & "',"
                        Query = Query & "" & Val(Grid2.TextMatrix(i, 11)) & ","
                        Query = Query & "" & Val(Grid2.TextMatrix(i, 12)) & ","
                        Query = Query & "" & Val(Grid2.TextMatrix(i, 13))
                                   
                        registro = 0
                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                   
                    End If
                End If

            Next
                
            If Text13(0).Text <> "" And Combo8(0).Text <> "" And Text13(1).Text <> "" And Text13(2).Text <> "" And Text13(3).Text <> "" Then
                'Comando para insertar un registro
                            
                Query = "Execute AgregarFacturaDetalle "
                Query = Query & "1,"
                Query = Query & "1,"
                'Query = Query & "" & Text1.Text & ","
                Query = Query & "'" & Text2.Text & "',"
                Query = Query & "97,"
                Query = Query & "" & Text13(0).Text & ","
                Query = Query & "'" & Combo8(0).Text & "',"
                Query = Query & "'" & Text13(1).Text & "',"
                Query = Query & "'.',"
                Query = Query & "" & Text13(2).Text & ","
                Query = Query & "0,"
                Query = Query & "0,"
                Query = Query & "" & Text13(2).Text & ","
                Query = Query & "" & Text13(3).Text & ","
                Query = Query & "'.',"
                Query = Query & "" & oFactura.IdNoDocumento & ","
                Query = Query & "" & oFactura.Empresa & ","
                'Query = Query & "'" & "" & "',"
                Query = Query & "'" & "" & "',"
                Query = Query & vUnidadMedidaId0 & ","
                Query = Query & "0,"
                Query = Query & "0"
                            
                registro = 0
                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
            End If
                        
            If Text14(0).Text <> "" And Combo8(1).Text <> "" And Text14(1).Text <> "" And Text14(2).Text <> "" And Text14(3).Text <> "" Then
                'Comando para insertar un registro
                            
                Query = "Execute AgregarFacturaDetalle "
                Query = Query & "1,"
                Query = Query & "1,"
                'Query = Query & "" & Text1.Text & ","
                Query = Query & "'" & Text2.Text & "',"
                Query = Query & "98,"
                Query = Query & "" & Text14(0).Text & ","
                Query = Query & "'" & Combo8(1).Text & "',"
                Query = Query & "'" & Text14(1).Text & "',"
                Query = Query & "'.',"
                Query = Query & "" & Text14(2).Text & ","
                Query = Query & "0,"
                Query = Query & "0,"
                Query = Query & "" & Text14(2).Text & ","
                Query = Query & "" & Text14(3).Text & ","
                Query = Query & "'.',"
                Query = Query & "" & oFactura.IdNoDocumento & ","
                Query = Query & "" & oFactura.Empresa & ","
                'Query = Query & "'" & "" & "',"
                Query = Query & "'" & "" & "',"
                Query = Query & vUnidadMedidaId1 & ","
                Query = Query & "0,"
                Query = Query & "0"
                registro = 0
                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
            End If
                        
            If Text15(0).Text <> "" And Combo8(2).Text <> "" And Text15(1).Text <> "" And Text15(2).Text <> "" And Text15(3).Text <> "" Then
                'Comando para insertar un registro
                            
                Query = "Execute AgregarFacturaDetalle "
                Query = Query & "1,"
                Query = Query & "1,"
                'Query = Query & "" & Text1.Text & ","
                Query = Query & "'" & Text2.Text & "',"
                Query = Query & "99,"
                Query = Query & "" & Text15(0).Text & ","
                Query = Query & "'" & Combo8(2).Text & "',"
                Query = Query & "'" & Text15(1).Text & "',"
                Query = Query & "'.',"
                Query = Query & "" & Text15(2).Text & ","
                Query = Query & "0,"
                Query = Query & "0,"
                Query = Query & "" & Text15(2).Text & ","
                Query = Query & "" & Text15(3).Text & ","
                Query = Query & "'.',"
                Query = Query & "" & oFactura.IdNoDocumento & ","
                Query = Query & "" & oFactura.Empresa & ","
                'Query = Query & "'" & "" & "',"
                Query = Query & "'" & "" & "',"
                Query = Query & vUnidadMedidaId2 & ","
                Query = Query & "0,"
                Query = Query & "0"
                registro = 0
                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
            End If
                        
            If registro > 0 Then
                MsgBox "El registro se ha insertado" & Chr(10) & Chr(10) & "Se asignó el folio auxiliar: " & oFactura.IdNoDocumento, vbInformation + vbOKOnly
                Label1.Caption = "No. Factura:"
                cmdAgregar.Caption = "&Agregar"
                cmdAgregar.Picture = Picture1.Picture
                cmdAgregar.ToolTipText = "Agrega un Registro"
                cmdAgregar.Enabled = True
                Text1.Locked = True
                Text2.Enabled = False
                Text22(0).Enabled = False: Text22(1).Enabled = False: Text22(2).Enabled = False
                Text3.Enabled = False
                Text4.Enabled = False
                Text5.Enabled = False
                Text19.Enabled = False
                Text8(1).Enabled = False
                Text8(2).Enabled = False
                Text9(1).Enabled = False
                Text9(2).Enabled = False
                Text10(1).Enabled = False
                Text10(2).Enabled = False
                Text11(1).Enabled = False
                Text11(2).Enabled = False
                Text12(1).Enabled = False
                Text12(2).Enabled = False
                Text13(0).Enabled = False
                Text13(1).Enabled = False
                Text13(2).Enabled = False
                Text14(0).Enabled = False
                Text14(1).Enabled = False
                Text14(2).Enabled = False
                Text15(0).Enabled = False
                Text15(1).Enabled = False
                Text15(2).Enabled = False
                Text16.Enabled = False
                Text17.Enabled = False
                Text18.Enabled = False
                Grid2.Enabled = False
                Grid2.Visible = False
                dt1.Enabled = False
                cmdCalcula.Enabled = False
                Combo1.Clear
                Combo5.Clear
                Combo6(0).Clear: Combo6(1).Clear: Combo6(2).Clear
                Combo8(0).Clear
                Combo8(1).Clear
                Combo8(2).Clear
                LlenaCombo1
                LlenaCombo5
                LlenaCombo6 0
                LlenaCombo6 1
                LlenaCombo6 2
                LlenaCombo8 0
                LlenaCombo8 1
                LlenaCombo8 2
                Combo1.Enabled = False
                Combo5.Enabled = False
                Combo6(0).Enabled = False: Combo6(1).Enabled = False: Combo6(2).Enabled = False
                Combo8(0).Enabled = False
                Combo8(1).Enabled = False
                Combo8(2).Enabled = False
                Combo4.Clear
                Combo4.Enabled = False
                Check1.value = 0
                Check2.value = 0
                Check3.value = 0
                Check4.value = 0
                Check5.value = 0
                Check6.value = 0
                Check1.Enabled = False
                Check2.Enabled = False
                Check3.Enabled = False
                Check4.Enabled = False
                Check5.Enabled = False
                Check6.Enabled = False
                Text1.Text = ""
                Text2.Text = ""
                Text22(0).Text = "": Text22(1).Text = "": Text22(2).Text = ""
                Text3.Text = 0
                Text4.Text = 0
                Text5.Text = ""
                Text19.Text = ""
                Text8(1).Text = ""
                Text8(2).Text = ""
                Text9(1).Text = ""
                Text9(2).Text = ""
                Text10(1).Text = ""
                Text10(2).Text = ""
                Text11(1).Text = ""
                Text11(2).Text = ""
                Text12(1).Text = ""
                Text12(2).Text = ""
                Text13(0).Text = ""
                Text13(1).Text = ""
                Text13(2).Text = ""
                Text13(3).Text = ""
                Text14(0).Text = ""
                Text14(1).Text = ""
                Text14(2).Text = ""
                Text14(3).Text = ""
                Text15(0).Text = ""
                Text15(1).Text = ""
                Text15(2).Text = ""
                Text15(3).Text = ""
                Text16.Text = 0
                Text17.Text = 0
                Text18.Text = 0
                Label57.Visible = False
                Label58.Visible = False
                dt1.value = Date
                dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
                Grid4.Enabled = False
                Grid4.Visible = False
                OcultarControles
                
                i = 1

                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Then
                        Grid2.Clear
                        Grid2.TextMatrix(0, 1) = "Cantidad"
                        Grid2.TextMatrix(0, 2) = "U Med"
                        Grid2.TextMatrix(0, 3) = "Prenda"
                        Grid2.TextMatrix(0, 4) = "Composición"
                        Grid2.TextMatrix(0, 5) = "Costo Unitario"
                        Grid2.TextMatrix(0, 6) = "% Adic"
                        Grid2.TextMatrix(0, 7) = "Monto Adic"
                        Grid2.TextMatrix(0, 8) = "Importe"
                        Grid2.TextMatrix(0, 9) = "Importe Neto"
                        Grid2.TextMatrix(0, 10) = "Observación"
                    End If

                Next
                            
                Grid2.Enabled = False
                Grid2.Visible = False
                cmdAgregar.Enabled = True
                cmdBuscar.Enabled = False
                cmdModificar.Enabled = False
                cmdCalcula.Enabled = False
                cmdGuardar.Enabled = False
                cmdEliminar.Enabled = False
                cmdCerrar.Enabled = True
            End If

        Else
            MsgBox "No hay cantidad a facturar, por favor verifique que haya introducido algun monto.", vbCritical, "No Hay dinero a Facturar"
        End If

        '                Else
        '                    'La factura ya se imprimio
        '                    MsgBox "La Factura ya ha sido Impresa" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
        '                    mi_recordset.Close
        '                    Set mi_recordset = Nothing
        '                End If
        '
        '            Else
        '                'La factura ya esta cancelada
        '                MsgBox "La Factura ya ha sido Cancelada" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
        '                mi_recordset.Close
        '                Set mi_recordset = Nothing
        '            End If
        '        End If
    End If

End Sub

Private Sub CmdCalcula_MouseDown(Button As Integer, _
                                 Shift As Integer, _
                                 x As Single, _
                                 y As Single)
    vbVerificaCampos = True
End Sub

Private Sub cmdCalcula_Click()

    Dim i         As Integer

    Dim suma      As Double

    Dim otrocargo As Double

    Dim m         As Integer

    Dim rst       As ADODB.Recordset

    Salir = 0

    'Si el boton de Guarda esta editable
    If cmdGuardar.Enabled = True Then
        If Text6.Visible = True Then
            If Text6.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text6.Text
            End If

        ElseIf Combo7.Visible = True Then

            If Combo7.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo7.Text
            End If

        ElseIf Combo2.Visible = True Then

            If Combo2.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo2.Text
            End If

        ElseIf Combo3.Visible = True Then

            If Combo3.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo3.Text
            End If

        ElseIf Text7.Visible = True Then

            If Text7.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text7.Text
            End If

        ElseIf Text21.Visible = True Then

            If Text21.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text20.Text
            End If

        ElseIf Text20.Visible = True Then

            If Text20.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text20.Text
            End If
        End If
    
        'Entrar Procedimiento
        OcultarControles
    
        '        If Text19.Text = "" Then
        '            MsgBox "Proporcione el No. de FacturaLiga", vbInformation + vbOKOnly
        '            Text19.SetFocus
        '            Salir = 1
        '            Exit Sub
    
        If Text2.Text = "" Then
            MsgBox "Proporcione el No. de Pedido", vbInformation + vbOKOnly
            Text2.SetFocus
            Salir = 1

            Exit Sub
    
        ElseIf Combo1.Text = "" Then
            MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
            Combo1.SetFocus
            Salir = 1

            Exit Sub
    
        ElseIf Combo4.Text = "" Then
            MsgBox "Proporcione un Cliente a Facturar", vbInformation + vbOKOnly
            Combo4.SetFocus
            Salir = 1

            Exit Sub

        ElseIf Combo5.Text = "" Then
            MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
            Combo5.SetFocus
            Salir = 1

            Exit Sub

        ElseIf vFormaPagoId0 = 0 Then
            MsgBox "Proporcione la Forma de Pago 1", vbInformation + vbOKOnly
            Combo6(0).SetFocus
            Salir = 1

            Exit Sub
            
        ElseIf Len(Trim(Text22(0).Text)) > 0 And Len(Trim(Text22(0).Text)) < 4 Then
            MsgBox "El No. de cta. bancario 1 es menor a 4 digitos", vbInformation + vbOKOnly
            Text22(0).SetFocus
            Salir = 1

            Exit Sub
            
        ElseIf Len(Trim(Text22(1).Text)) > 0 And Len(Trim(Text22(1).Text)) < 4 Then
            MsgBox "El No. de cta. bancario 2 es menor a 4 digitos", vbInformation + vbOKOnly
            Text22(1).SetFocus
            Salir = 1

            Exit Sub
            
        ElseIf Len(Trim(Text22(2).Text)) > 0 And Len(Trim(Text22(2).Text)) < 4 Then
            MsgBox "El No. de cta. bancario 3 es menor a 4 digitos", vbInformation + vbOKOnly
            Text22(2).SetFocus
            Salir = 1

            Exit Sub
            
        ElseIf vFormaPagoId0 = 0 And Len(Trim(Text22(0).Text)) > 0 Then
            MsgBox "Proporcione la Forma de Pago 1", vbInformation + vbOKOnly
            Combo6(0).SetFocus
            Salir = 1

            Exit Sub
        
        ElseIf vFormaPagoId1 = 0 And Len(Trim(Text22(1).Text)) > 0 Then
            MsgBox "Proporcione la Forma de Pago 2", vbInformation + vbOKOnly
            Combo6(1).SetFocus
            Salir = 1

            Exit Sub
        
        ElseIf vFormaPagoId2 = 0 And Len(Trim(Text22(2).Text)) > 0 Then
            MsgBox "Proporcione la Forma de Pago 3", vbInformation + vbOKOnly
            Combo6(2).SetFocus
            Salir = 1

            Exit Sub
        
            '        ElseIf (vFormaPagoId <> 0 Or vFormaPagoId <> 7) And Len(Trim(Text22.Text)) <= 0 Then
            '            MsgBox "Proporcione el No. de cta. bancario.", vbInformation + vbOKOnly
            '            Text22.SetFocus
            '            Salir = 1
            '            Exit Sub
            
            '        ElseIf (Len(Trim(Text13(0).Text)) > 0 Or Len(Trim(Text13(1).Text)) > 0 Or Len(Trim(Text13(2).Text)) > 0 ) And vUnidadMedidaId0 = 0 Then
            '            MsgBox "Proporcione la Unidad de Medida", vbInformation + vbOKOnly
            '            Combo8(0).SetFocus
            '            Salir = 1
            '            Exit Sub
            '
            '        ElseIf (Len(Trim(Text14(0).Text)) > 0 Or Len(Trim(Text14(1).Text)) > 0 Or Len(Trim(Text14(2).Text)) > 0 ) And vUnidadMedidaId1 = 0 Then
            '            MsgBox "Proporcione la Unidad de Medida", vbInformation + vbOKOnly
            '            Combo8(1).SetFocus
            '            Salir = 1
            '            Exit Sub
            '
            '        ElseIf (Len(Trim(Text15(0).Text)) > 0 Or Len(Trim(Text15(1).Text)) > 0 Or Len(Trim(Text15(2).Text)) > 0 ) And vUnidadMedidaId2 = 0 Then
            '            MsgBox "Proporcione la Unidad de Medida", vbInformation + vbOKOnly
            '            Combo8(2).SetFocus
            '            Salir = 1
            '            Exit Sub

        ElseIf Check1.value = 0 And Check2.value = 0 Then
            MsgBox "Seleccione el Tipo de Precio", vbInformation + vbOKOnly
            Check1.SetFocus
            Salir = 1

            Exit Sub
    
        ElseIf Check3.value = 0 And Check4.value = 0 Then
            MsgBox "Seleccione un tipo de Descuento", vbInformation + vbOKOnly
            Check3.SetFocus
            Salir = 1

            Exit Sub

            '        ElseIf dt1 = "" Then
            '            MsgBox "Proporcione la fecha de Factura", vbInformation + vbOKOnly
            '            dt1.SetFocus
            '            Salir = 1
            '            Exit Sub

        ElseIf Text8(1).Text = "" Or Text8(2).Text = "" Then
            MsgBox "Debe tener al menos una condición de pago", vbInformation + vbOKOnly
            'Si esata vacio lo pone en color rojo
            Text8(1).SetFocus
            Text8(0).BackColor = vbRed
            Text8(1).BackColor = vbRed
            Text8(2).BackColor = vbRed
            Salir = 1

            Exit Sub
    
        Else

            If Label30 = "" Then
                combo1_Click
            End If
        
            If Text5.Text = "" Then
                Text5.Text = "."
            End If
        
            If Check1.value = 1 Then
                TipoPLocal = 1
                TipoPForaneo = 0
            ElseIf Check2.value = 1 Then
                TipoPLocal = 0
                TipoPForaneo = 1
            End If
        
            If Check3.value = 1 Then
                DescPorc = 1
                DescMont = 0
            ElseIf Check4.value = 1 Then
                DescPorc = 0
                DescMont = 1
            End If
        
            If Check5.value = 1 Then
                TipoPNuevos = 1
                TipoPAnteriores = 0
            ElseIf Check6.value = 1 Then
                TipoPNuevos = 0
                TipoPAnteriores = 1
            End If
        
            suma = 0
        
            'Ciclo para verificar que ninguna condicion de pago & _
             se llene incorrectamente y la que este incompleta & _
             lo pone en color rojo
        
            For i = 8 To 12

                Select Case i
            
                    Case 8

                        If Text8(1) = "" Or Text8(2) = "" Then
                            MsgBox "Debes llenar la primera condición de pago", vbExclamation + vbYesNo, "Condiciones de Pago"
                            Text8(1).SetFocus
                            Text8(0).BackColor = vbRed
                            Text8(1).BackColor = vbRed
                            Text8(2).BackColor = vbRed
                            MsgBox "Vuelva a Guardar la Factura", vbInformation
                            Salir = 1

                            Exit Sub

                        End If
                
                        suma = suma + Text8(1).Text
                
                        'Si la suma rebasa el 100 manda un error
                        If suma > 100 Then
                            MsgBox "El porcentaje rebasa el 100 % estimado." & vbCrLf & "¡Verifique la captura de su porcentaje!", vbCritical, "Condiciones de Pago"
                            Text8(1).SetFocus
                            Text8(0).BackColor = vbRed
                            Text8(1).BackColor = vbRed
                            Text8(2).BackColor = vbRed
                            Salir = 1

                            Exit Sub

                        End If
                        
                    Case 9
                
                        If Text9(1) = "" And Text9(2) = "" Then
                            If Text10(1) = "" And Text10(2) = "" Then
                    
                            Else
                                MsgBox "Tienes que ir llenando la forma de pago de manera consecutiva.", vbCritical, "Llena consecutivamente las filas"
                                Text9(0).BackColor = vbRed
                                Text9(1).BackColor = vbRed
                                Text9(2).BackColor = vbRed
                                Text9(1).SetFocus
                                Salir = 1

                                Exit Sub

                            End If
                    
                        ElseIf Text9(1) = "" Or Text9(2) = "" Then

                            If MsgBox("Alguna condición de pago no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Condiciones de Pago") = vbYes Then
                                Text9(0).BackColor = vbRed
                                Text9(1).BackColor = vbRed
                                Text9(2).BackColor = vbRed
                                Text9(1).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text9(1) = ""
                                Text9(2) = ""
                                MsgBox "Vuelva a Guardar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        If Text9(1).Text = "" Then
                            suma = suma + 0
                        Else
                            suma = suma + Text9(1).Text
                        End If
                
                        'Si la suma es mayor a 100 manda un error
                        If suma > 100 Then
                            MsgBox "El porcentaje rebasa el 100 % estimado." & vbCrLf & "¡Verifique la captura de su porcentaje!", vbCritical, "Condiciones de Pago"
                            Text9(1).SetFocus
                            Text9(0).BackColor = vbRed
                            Text9(1).BackColor = vbRed
                            Text9(2).BackColor = vbRed
                            Salir = 1

                            Exit Sub

                        End If
        
                    Case 10
            
                        If Text10(1) = "" And Text10(2) = "" Then
                
                            If Text11(1) = "" And Text11(2) = "" Then
                        
                            Else
                                MsgBox "Tienes que ir llenando la forma de pago de manera consecutiva.", vbCritical, "Llena consecutivamente las filas"
                                Text10(0).BackColor = vbRed
                                Text10(1).BackColor = vbRed
                                Text10(2).BackColor = vbRed
                                Text10(1).SetFocus
                                Salir = 1

                                Exit Sub

                            End If
                        
                        ElseIf Text10(1) = "" Or Text10(2) = "" Then

                            If MsgBox("Alguna condición de pago no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Condiciones de Pago") = vbYes Then
                                Text10(0).BackColor = vbRed
                                Text10(1).BackColor = vbRed
                                Text10(2).BackColor = vbRed
                                Text10(1).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text10(1) = ""
                                Text10(2) = ""
                                MsgBox "Vuelva a Guardar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        If Text10(1).Text = "" Then
                            suma = suma + 0
                        Else
                            suma = suma + Text10(1).Text
                        End If
                
                        'Si la suma es mayor a 100 manda un error
                        If suma > 100 Then
                            MsgBox "El porcentaje rebasa el 100 % estimado." & vbCrLf & "¡Verifique la captura de su porcentaje!", vbCritical, "Condiciones de Pago"
                            Text10(1).SetFocus
                            Text10(0).BackColor = vbRed
                            Text10(1).BackColor = vbRed
                            Text10(2).BackColor = vbRed
                            Salir = 1

                            Exit Sub

                        End If
                
                    Case 11
            
                        If Text11(1) = "" And Text11(2) = "" Then
                
                            If Text12(1) = "" And Text12(2) = "" Then
                        
                            Else
                                MsgBox "Tienes que ir llenando la forma de pago de manera consecutiva.", vbCritical, "Llena consecutivamente las filas"
                                Text11(0).BackColor = vbRed
                                Text11(1).BackColor = vbRed
                                Text11(2).BackColor = vbRed
                                Text11(1).SetFocus
                                Salir = 1

                                Exit Sub

                            End If
                    
                        ElseIf Text11(1) = "" Or Text11(2) = "" Then

                            If MsgBox("Alguna condición de pago no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Condiciones de Pago") = vbYes Then
                                Text11(0).BackColor = vbRed
                                Text11(1).BackColor = vbRed
                                Text11(2).BackColor = vbRed
                                Text11(1).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text11(1) = ""
                                Text11(2) = ""
                                MsgBox "Vuelva a Guardar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        If Text11(1).Text = "" Then
                            suma = suma + 0
                        Else
                            suma = suma + Text11(1).Text
                        End If
                
                        'Si la suma es mayor a 100 manda un error
                        If suma > 100 Then
                            MsgBox "El porcentaje rebasa el 100 % estimado." & vbCrLf & "¡Verifique la captura de su porcentaje!", vbCritical, "Condiciones de Pago"
                            Text11(1).SetFocus
                            Text11(0).BackColor = vbRed
                            Text11(1).BackColor = vbRed
                            Text11(2).BackColor = vbRed
                            Salir = 1

                            Exit Sub

                        End If
                
                    Case 12
            
                        If Text12(1) = "" And Text12(2) = "" Then
                
                        ElseIf Text12(1) = "" Or Text12(2) = "" Then

                            If MsgBox("Alguna condición de pago no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Condiciones de Pago") = vbYes Then
                                Text12(0).BackColor = vbRed
                                Text12(1).BackColor = vbRed
                                Text12(2).BackColor = vbRed
                                Text12(1).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text12(1) = ""
                                Text12(2) = ""
                                MsgBox "Vuelva a Guardar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        If Text12(1).Text = "" Then
                            suma = suma + 0
                        Else
                            suma = suma + Text12(1).Text
                        End If
                
                        'Si la suma es mayor a 100 manda un error
                        If suma > 100 Then
                            MsgBox "El porcentaje rebasa el 100 % estimado." & vbCrLf & "¡Verifique la captura de su porcentaje!", vbCritical, "Condiciones de Pago"
                            Text12(1).SetFocus
                            Text12(0).BackColor = vbRed
                            Text12(1).BackColor = vbRed
                            Text12(2).BackColor = vbRed
                            Salir = 1

                            Exit Sub

                        End If
                
                End Select

            Next
        
            'variables
            otrocargo = 0
            sumaotrocargo = 0
        
            'Ciclo para ir llenando otros cargos de manera consecutiva & _
             y que esten completos

            For i = 13 To 15
            
                Select Case i
                    
                    Case 13
            
                        If Text13(0) = "" And Text13(1) = "" And Text13(2) = "" Then
                            If Text14(0) = "" And Text14(1) = "" And Text14(2) = "" Then
                    
                            Else
                                MsgBox "Tienes que ir llenando otros cargos de manera consecutiva.", vbCritical, "Llena consecutivamente las filas"
                                Text13(0).BackColor = vbRed
                                Combo8(0).BackColor = vbRed
                                Text13(1).BackColor = vbRed
                                Text13(2).BackColor = vbRed
                                Text13(3).BackColor = vbRed
                                Text13(0).SetFocus
                                Salir = 1

                                Exit Sub

                            End If
                    
                        ElseIf Text13(0) = "" Or Text13(1) = "" Or Text13(2) = "" Then

                            If MsgBox("Alguna fila de otro cargo no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                Text13(0).BackColor = vbRed
                                Combo8(0).BackColor = vbRed
                                Text13(1).BackColor = vbRed
                                Text13(2).BackColor = vbRed
                                Text13(3).BackColor = vbRed
                                Text13(0).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text13(0) = ""
                                Combo8(0) = ""
                                Text13(1) = ""
                                Text13(2) = ""
                                Text13(3) = ""
                                MsgBox "Vuelva a Guardar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        'Dar formato a la catidad que se introdujo
                        If Text13(0).Text = "" And Text13(2) = "" Then
                            otrocargo = 0 * 0
                        Else
                            otrocargo = Text13(0) * Text13(2)

                            If otrocargo <> 0 Then
                                otrocargo = Format(otrocargo, "##########.##")

                                If otrocargo = Format(otrocargo, "##########.") Then
                                    otrocargo = Format(otrocargo, "##########")
                                End If
                            End If
                        End If
                    
                    Case 14
            
                        If Text14(0) = "" And Text14(1) = "" And Text14(2) = "" Then
                            If Text15(0) = "" And Text15(1) = "" And Text15(2) = "" Then
                    
                            Else
                                MsgBox "Tienes que ir llenando otros cargos de manera consecutiva.", vbCritical, "Llena consecutivamente las filas"
                                Text14(0).BackColor = vbRed
                                Combo8(1).BackColor = vbRed
                                Text14(1).BackColor = vbRed
                                Text14(2).BackColor = vbRed
                                Text14(3).BackColor = vbRed
                                Text14(0).SetFocus
                                Salir = 1

                                Exit Sub

                            End If
                    
                        ElseIf Text14(0) = "" Or Text14(1) = "" Or Text14(2) = "" Then

                            If MsgBox("Alguna fila de otro cargo no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                Text14(0).BackColor = vbRed
                                Combo8(1).BackColor = vbRed
                                Text14(1).BackColor = vbRed
                                Text14(2).BackColor = vbRed
                                Text14(3).BackColor = vbRed
                                Text14(0).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text14(0) = ""
                                Combo8(1) = ""
                                Text14(1) = ""
                                Text14(2) = ""
                                Text14(3) = ""
                                MsgBox "Vuelva a Guardar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        'Dar formato a la catidad que se introdujo
                        If Text14(0).Text = "" And Text14(2) = "" Then
                            otrocargo = 0 * 0
                        Else
                            otrocargo = Text14(0) * Text14(2)

                            If otrocargo <> 0 Then
                                otrocargo = Format(otrocargo, "##########.##")

                                If otrocargo = Format(otrocargo, "##########.") Then
                                    otrocargo = Format(otrocargo, "##########")
                                End If
                            End If
                        End If
                    
                    Case 15
        
                        If Text15(0) = "" And Text15(1) = "" And Text15(2) = "" Then
                    
                        ElseIf Text15(0) = "" Or Text15(1) = "" Or Text15(2) = "" Then

                            If MsgBox("Alguna fila de otro cargo no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                Text15(0).BackColor = vbRed
                                Combo8(2).BackColor = vbRed
                                Text15(1).BackColor = vbRed
                                Text15(2).BackColor = vbRed
                                Text15(3).BackColor = vbRed
                                Text15(0).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text15(0) = ""
                                Combo8(2) = ""
                                Text15(1) = ""
                                Text15(2) = ""
                                Text15(3) = ""
                                MsgBox "Vuelva a Guardar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        'Dar formato a la catidad que se introdujo
                        If Text15(0).Text = "" And Text15(2) = "" Then
                            otrocargo = 0 * 0
                        Else
                            otrocargo = Text15(0) * Text15(2)

                            If otrocargo <> 0 Then
                                otrocargo = Format(otrocargo, "##########.##")

                                If otrocargo = Format(otrocargo, "##########.") Then
                                    otrocargo = Format(otrocargo, "##########")
                                End If
                            End If
                        End If
                
                End Select
            
                'Suma la cantidad + el cargo extra de acuerdo al ciclo
                sumaotrocargo = sumaotrocargo + otrocargo

                If sumaotrocargo <> 0 Then
                    sumaotrocargo = Format(sumaotrocargo, "##########.##")

                    If sumaotrocargo = Format(sumaotrocargo, "##########.") Then
                        sumaotrocargo = Format(sumaotrocargo, "##########")
                    End If
                End If

            Next
        
            'Ciclo para que en la tabla o grid2 se hayan & _
             llenado correctamente las filas

            For i = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    If vbVerificaCampos And (Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Or Grid2.TextMatrix(i, 4) = "" Or Grid2.TextMatrix(i, 5) = "" Or Grid2.TextMatrix(i, 7) = "" Or Grid2.TextMatrix(i, 8) = "" Or Grid2.TextMatrix(i, 9) = "") Then ' Or Grid2.TextMatrix(i, 9) = "") Then
                        If MsgBox("La Fila " & i & " de la tabla no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                            Salir = 1

                            Exit Sub

                        Else
                            Grid2.RemoveItem i

                            'Actualizamos el grid2
                            ' Mostrar los números en las filas
                            For m = 1 To Grid2.Rows - 1

                                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                                    Grid2.TextMatrix(m, 0) = m
                                End If

                            Next

                            Grid2.ROW = Grid2.Rows - 1
                            Grid2.col = 1
                            Grid2.col = Grid2.col
                            Grid2.ROW = Grid2.ROW
                            Grid2.RowSel = Grid2.ROW
                            Grid2.ColSel = Grid2.col
                            MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation
                            Salir = 1

                            Exit Sub

                        End If
                    End If
                End If

            Next i
        
            'Realizar la suma de todos aquellas prendas que & _
             se introdujieron en el grid2 o tabla
            sumagrid2 = 0

            For i = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    sumagrid2 = sumagrid2 + Grid2.TextMatrix(i, 9)

                    If sumagrid2 <> 0 Then
                        sumagrid2 = Format(sumagrid2, "##########.##")

                        If sumagrid2 = Format(sumagrid2, "##########.") Then
                            sumagrid2 = Format(sumagrid2, "##########")
                        End If
                    End If
                End If

            Next i
        
            'Suma lo que se haya obtenido de Otros Cargos & _
             y la suma del grid2 o tabla.
            SubTotalInicial = sumaotrocargo + sumagrid2

            If SubTotalInicial <> 0 Then
                SubTotalInicial = Format(SubTotalInicial, "##########.##")

                If SubTotalInicial = Format(SubTotalInicial, "##########.") Then
                    SubTotalInicial = Format(SubTotalInicial, "##########")
                End If
            End If
        
            'Dar formato al text3
            If Check3.value = 1 Then
                If Text3.Text <> 0 Then
                    Text3.Text = Format(Text3.Text, "###.##")

                    If Text3.Text = Format(Text3.Text, "###.") Then
                        Text3.Text = Format(Text3.Text, "###")
                    End If
                End If
            
                'Dar formato al Descuento
                Descuento = (Text3.Text / 100) * SubTotalInicial

                If Descuento <> 0 Then
                    Descuento = Format(Descuento, "##########.##")

                    If Descuento = Format(Descuento, "##########.") Then
                        Descuento = Format(Descuento, "##########")
                    End If
                End If
            
                Text4.Text = (Text3.Text / 100) * SubTotalInicial

                If Text4.Text <> 0 Then
                    Text4.Text = Format(Text4.Text, "##########.##")

                    If Text4.Text = Format(Text4.Text, "##########.") Then
                        Text4.Text = Format(Text4.Text, "##########")
                    End If
                End If
            
                'Si el descuento  es mayor al subtotalinicial & _
                 manda un error de mensaje

                If Descuento > SubTotalInicial Then
                    MsgBox "La cantidad de descuento supera el subtotal de la factura." & vbCrLf & "Por favor verifica el descuento que has introducido.", vbInformation, "Descuento Elevado"
                    Text3.SetFocus
                    Salir = 1

                    Exit Sub

                End If
        
                'Dar formato al text4
            ElseIf Check4.value = 1 Then

                If Text4.Text <> 0 Then
                    Text4.Text = Format(Text4.Text, "##########.##")

                    If Text4.Text = Format(Text4.Text, "##########.") Then
                        Text4.Text = Format(Text4.Text, "##########")
                    End If
                End If
            
                'Dar formato al descuento
                Descuento = Text4.Text

                If Descuento <> 0 Then
                    Descuento = Format(Descuento, "##########.##")

                    If Descuento = Format(Descuento, "##########.") Then
                        Descuento = Format(Descuento, "##########")
                    End If
                End If
            
                'Calcular el decuento en porcentaje
                If SubTotalInicial = 0 Then
                    Text3.Text = 0
                Else
                    Text3.Text = (Text4.Text / SubTotalInicial) * 100
                End If

                If Text3.Text <> 0 Then
                    Text3.Text = Format(Text3.Text, "###.##")

                    If Text3.Text = Format(Text3.Text, "###.") Then
                        Text3.Text = Format(Text3.Text, "###")
                    End If
                End If

                'Format$(Me.PorcEnt, "###.##")
                'Si descuento es mayor al subtotalinicial & _
                 manda un mensaje de error

                If Descuento > SubTotalInicial Then
                    MsgBox "La cantidad de descuento supera el subtotal de la factura." & vbCrLf & " ¡Por favor verifica el descuento que has introducido.!", vbInformation, "Descuento Elevado"
                    Text4.SetFocus
                    Salir = 1

                    Exit Sub

                End If
            End If
        
            'Calcula el subtotal final restando el subtotalinicial & _
             menos el descuento
            subtotalfinal = SubTotalInicial - Descuento

            If subtotalfinal <> 0 Then
                subtotalfinal = Format(subtotalfinal, "##########.##")

                If subtotalfinal = Format(subtotalfinal, "##########.") Then
                    subtotalfinal = Format(subtotalfinal, "##########")
                End If
            End If
        
            Text16.Text = subtotalfinal
        
            'Sacar el Iva del Subtotalfinal
        
            Set rst = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, rst, False, False)
    
            If Not rst.EOF Then
                Iva = subtotalfinal * (rst.Fields("Porcentaje") / 100)
            Else
                Iva = 0
            End If
        
            rst.Close
            Set rst = Nothing
        
            If Iva <> 0 Then
                Iva = Format(Iva, "##########.##")

                If Iva = Format(Iva, "##########.") Then
                    Iva = Format(Iva, "##########")
                End If
            End If
        
            Text17.Text = Iva
        
            'Calcula el total de la factura sumando el subtotalfinal & _
             mas el iva
            totalfactura = subtotalfinal + Iva

            If totalfactura <> 0 Then
                totalfactura = Format(totalfactura, "##########.##")

                If totalfactura = Format(totalfactura, "##########.") Then
                    totalfactura = Format(totalfactura, "##########")
                End If
            End If
        
            Text18.Text = totalfactura
        End If
    
        'Empieza el calculo de la opciónModificar
    ElseIf cmdModificar.Enabled = True Then

        If Text6.Visible = True Then
            If Text6.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text6.Text
            End If

        ElseIf Combo7.Visible = True Then

            If Combo7.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo7.Text
            End If
        
        ElseIf Combo2.Visible = True Then

            If Combo2.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo2.Text
            End If

        ElseIf Combo3.Visible = True Then

            If Combo3.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo3.Text
            End If

        ElseIf Text7.Visible = True Then

            If Text7.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text7.Text
            End If
        
        ElseIf Text21.Visible = True Then

            If Text21.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text21.Text
            End If

        ElseIf Text20.Visible = True Then

            If Text20.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text20.Text
            End If
        End If
    
        'Entrar al procedimiento
        OcultarControles
    
        If Text19.Text = "" Then
            MsgBox "Proporcione el No. de FacturaLiga", vbInformation + vbOKOnly
            Text19.SetFocus
            Salir = 1

            Exit Sub
    
        ElseIf Text2.Text = "" Then
            MsgBox "Proporcione el No. de Pedido", vbInformation + vbOKOnly
            Text2.SetFocus
            Salir = 1

            Exit Sub
    
        ElseIf Combo1.Text = "" Then
            MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
            Combo1.SetFocus
            Salir = 1

            Exit Sub

        ElseIf Combo4.Text = "" Then
            MsgBox "Proporcione un Cliente a Facturar", vbInformation + vbOKOnly
            Combo4.SetFocus
            Salir = 1

            Exit Sub
    
        ElseIf Combo5.Text = "" Then
            MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
            Combo5.SetFocus
            Salir = 1

            Exit Sub
    
        ElseIf vFormaPagoId0 = 0 Then
            MsgBox "Proporcione la Forma de Pago 1", vbInformation + vbOKOnly
            Combo6(0).SetFocus
            Salir = 1

            Exit Sub
    
        ElseIf Len(Trim(Text22(0).Text)) > 0 And Len(Trim(Text22(0).Text)) < 4 Then
            MsgBox "El No. de cta. bancario 1 es menor a 4 digitos", vbInformation + vbOKOnly
            Text22(0).SetFocus
            Salir = 1

            Exit Sub

        ElseIf Len(Trim(Text22(1).Text)) > 0 And Len(Trim(Text22(1).Text)) < 4 Then
            MsgBox "El No. de cta. bancario 2 es menor a 4 digitos", vbInformation + vbOKOnly
            Text22(1).SetFocus
            Salir = 1

            Exit Sub
    
        ElseIf Len(Trim(Text22(2).Text)) > 0 And Len(Trim(Text22(2).Text)) < 4 Then
            MsgBox "El No. de cta. bancario 3 es menor a 4 digitos", vbInformation + vbOKOnly
            Text22(2).SetFocus
            Salir = 1

            Exit Sub
            
        ElseIf vFormaPagoId0 = 0 And Len(Trim(Text22(0).Text)) > 0 Then
            MsgBox "Proporcione la Forma de Pago 1", vbInformation + vbOKOnly
            Combo6(0).SetFocus
            Salir = 1

            Exit Sub
        
        ElseIf vFormaPagoId1 = 0 And Len(Trim(Text22(1).Text)) > 0 Then
            MsgBox "Proporcione la Forma de Pago 2", vbInformation + vbOKOnly
            Combo6(1).SetFocus
            Salir = 1

            Exit Sub
        
        ElseIf vFormaPagoId2 = 0 And Len(Trim(Text22(2).Text)) > 0 Then
            MsgBox "Proporcione la Forma de Pago 3", vbInformation + vbOKOnly
            Combo6(2).SetFocus
            Salir = 1

            Exit Sub
            
            '        ElseIf (vFormaPagoId <> 0 Or vFormaPagoId <> 7) And Len(Trim(Text22.Text)) <= 0 Then
            '            MsgBox "Proporcione el No. de cta. bancario.", vbInformation + vbOKOnly
            '            Text22.SetFocus
            '            Salir = 1
            '            Exit Sub
    
            '        ElseIf (Len(Trim(Text13(0).Text)) > 0 Or Len(Trim(Text13(1).Text)) > 0 Or Len(Trim(Text13(2).Text)) > 0 ) And vUnidadMedidaId0 = 0 Then
            '            MsgBox "Proporcione la Unidad de Medida", vbInformation + vbOKOnly
            '            Combo8(0).SetFocus
            '            Salir = 1
            '            Exit Sub
            '
            '        ElseIf (Len(Trim(Text14(0).Text)) > 0 Or Len(Trim(Text14(1).Text)) > 0 Or Len(Trim(Text14(2).Text)) > 0 ) And vUnidadMedidaId1 = 0 Then
            '            MsgBox "Proporcione la Unidad de Medida", vbInformation + vbOKOnly
            '            Combo8(1).SetFocus
            '            Salir = 1
            '            Exit Sub
            '
            '        ElseIf (Len(Trim(Text15(0).Text)) > 0 Or Len(Trim(Text15(1).Text)) > 0 Or Len(Trim(Text15(2).Text)) > 0 ) And vUnidadMedidaId2 = 0 Then
            '            MsgBox "Proporcione la Unidad de Medida", vbInformation + vbOKOnly
            '            Combo8(2).SetFocus
            '            Salir = 1
            '            Exit Sub
    
        ElseIf Check1.value = 0 And Check2.value = 0 Then
            MsgBox "Seleccione el Tipo de Precio", vbInformation + vbOKOnly
            Check1.SetFocus
            Salir = 1

            Exit Sub
    
        ElseIf Check3.value = 0 And Check4.value = 0 Then
            MsgBox "Seleccione un tipo de Descuento", vbInformation + vbOKOnly
            Check3.SetFocus
            Salir = 1

            Exit Sub

            '        ElseIf dt1 = "" Then
            '            MsgBox "Proporcione la fecha de Factura", vbInformation + vbOKOnly
            '            dt1.SetFocus
            '            Salir = 1
            '            Exit Sub
    
        ElseIf Text8(1).Text = "" Or Text8(2).Text = "" Then
            MsgBox "Debe tener al menos una condición de pago", vbInformation + vbOKOnly
            Text8(1).SetFocus
            Text8(0).BackColor = vbRed
            Text8(1).BackColor = vbRed
            Text8(2).BackColor = vbRed
            Salir = 1

            Exit Sub
    
        Else

            If Label30 = "" Then
                combo1_Click
            End If
        
            If Text5.Text = "" Then
                Text5.Text = "."
            End If
        
            If Check1.value = 1 Then
                TipoPLocal = 1
                TipoPForaneo = 0
            ElseIf Check2.value = 1 Then
                TipoPLocal = 0
                TipoPForaneo = 1
            End If
        
            If Check3.value = 1 Then
                DescPorc = 1
                DescMont = 0
            ElseIf Check4.value = 1 Then
                DescPorc = 0
                DescMont = 1
            End If
        
            If Check5.value = 1 Then
                TipoPNuevos = 1
                TipoPAnteriores = 0
            ElseIf Check6.value = 1 Then
                TipoPNuevos = 0
                TipoPAnteriores = 1
            End If
        
            'Dim suma As Integer
            suma = 0
        
            'Ciclo para ir llenando de forma consecutiva & _
             las condiciones de pago.

            For i = 8 To 12

                Select Case i
            
                    Case 8

                        If Text8(1) = "" Or Text8(2) = "" Then
                            MsgBox "Debes llenar la primera condición de pago", vbExclamation + vbYesNo, "Condiciones de Pago"
                            Text8(1).SetFocus
                            Text8(0).BackColor = vbRed
                            Text8(1).BackColor = vbRed
                            Text8(2).BackColor = vbRed
                            MsgBox "Vuelva a Modificar la Factura", vbInformation
                            Salir = 1

                            Exit Sub
            
                        End If
                
                        suma = suma + Text8(1).Text
                
                        'Si la suma de la condicion es mayor & _
                         a 100 manda un mensaje de error

                        If suma > 100 Then
                            MsgBox "El porcentaje rebasa el 100 % estimado." & vbCrLf & "¡Verifique la captura de su porcentaje!", vbCritical, "Condiciones de Pago"
                            Text8(1).SetFocus
                            Text8(0).BackColor = vbRed
                            Text8(1).BackColor = vbRed
                            Text8(2).BackColor = vbRed
                            Salir = 1

                            Exit Sub

                        End If
                        
                    Case 9
                
                        If Text9(1) = "" And Text9(2) = "" Then
                    
                            If Text10(1) = "" And Text10(2) = "" Then
                    
                            Else
                                MsgBox "Tienes que ir llenando la forma de pago de manera consecutiva.", vbCritical, "Llena consecutivamente las filas"
                                Text9(0).BackColor = vbRed
                                Text9(1).BackColor = vbRed
                                Text9(2).BackColor = vbRed
                                Text9(1).SetFocus
                                Salir = 1

                                Exit Sub

                            End If
                    
                        ElseIf Text9(1) = "" Or Text9(2) = "" Then

                            If MsgBox("Alguna condición de pago no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Condiciones de Pago") = vbYes Then
                                Text9(0).BackColor = vbRed
                                Text9(1).BackColor = vbRed
                                Text9(2).BackColor = vbRed
                                Text9(1).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text9(1) = ""
                                Text9(2) = ""
                                MsgBox "Vuelva a Modificar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        If Text9(1).Text = "" Then
                            suma = suma + 0
                        Else
                            suma = suma + Text9(1).Text
                        End If
                 
                        'Si la suma de la condicion es mayor & _
                         a 100 manda un mensaje de error

                        If suma > 100 Then
                            MsgBox "El porcentaje rebasa el 100 % estimado." & vbCrLf & "¡Verifique la captura de su porcentaje!", vbCritical, "Condiciones de Pago"
                            Text9(1).SetFocus
                            Text9(0).BackColor = vbRed
                            Text9(1).BackColor = vbRed
                            Text9(2).BackColor = vbRed
                            Salir = 1

                            Exit Sub

                        End If
        
                    Case 10
            
                        If Text10(1) = "" And Text10(2) = "" Then
                
                            If Text11(1) = "" And Text11(2) = "" Then
                        
                            Else
                                MsgBox "Tienes que ir llenando la forma de pago de manera consecutiva.", vbCritical, "Llena consecutivamente las filas"
                                Text10(0).BackColor = vbRed
                                Text10(1).BackColor = vbRed
                                Text10(2).BackColor = vbRed
                                Text10(1).SetFocus
                                Salir = 1

                                Exit Sub

                            End If
                        
                        ElseIf Text10(1) = "" Or Text10(2) = "" Then

                            If MsgBox("Alguna condición de pago no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Condiciones de Pago") = vbYes Then
                                Text10(0).BackColor = vbRed
                                Text10(1).BackColor = vbRed
                                Text10(2).BackColor = vbRed
                                Text10(1).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text10(1) = ""
                                Text10(2) = ""
                                MsgBox "Vuelva a Modificar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        If Text10(1).Text = "" Then
                            suma = suma + 0
                        Else
                            suma = suma + Text10(1).Text
                        End If

                        'Si la suma de la condicion es mayor & _
                         a 100 manda un mensaje de error

                        If suma > 100 Then
                            MsgBox "El porcentaje rebasa el 100 % estimado." & vbCrLf & "¡Verifique la captura de su porcentaje!", vbCritical, "Condiciones de Pago"
                            Text10(1).SetFocus
                            Text10(0).BackColor = vbRed
                            Text10(1).BackColor = vbRed
                            Text10(2).BackColor = vbRed
                            Salir = 1

                            Exit Sub

                        End If
                
                    Case 11
            
                        If Text11(1) = "" And Text11(2) = "" Then
                
                            If Text12(1) = "" And Text12(2) = "" Then
                        
                            Else
                                MsgBox "Tienes que ir llenando la forma de pago de manera consecutiva.", vbCritical, "Llena consecutivamente las filas"
                                Text11(0).BackColor = vbRed
                                Text11(1).BackColor = vbRed
                                Text11(2).BackColor = vbRed
                                Text11(1).SetFocus
                                Salir = 1

                                Exit Sub

                            End If
                    
                        ElseIf Text11(1) = "" Or Text11(2) = "" Then

                            If MsgBox("Alguna condición de pago no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Condiciones de Pago") = vbYes Then
                                Text11(0).BackColor = vbRed
                                Text11(1).BackColor = vbRed
                                Text11(2).BackColor = vbRed
                                Text11(1).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text11(1) = ""
                                Text11(2) = ""
                                MsgBox "Vuelva a Modificar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        If Text11(1).Text = "" Then
                            suma = suma + 0
                        Else
                            suma = suma + Text11(1).Text
                        End If
                
                        'Si la suma de la condicion es mayor & _
                         a 100 manda un mensaje de error

                        If suma > 100 Then
                            MsgBox "El porcentaje rebasa el 100 % estimado." & vbCrLf & "¡Verifique la captura de su porcentaje!", vbCritical, "Condiciones de Pago"
                            Text11(1).SetFocus
                            Text11(0).BackColor = vbRed
                            Text11(1).BackColor = vbRed
                            Text11(2).BackColor = vbRed
                            Salir = 1

                            Exit Sub

                        End If
                
                    Case 12
            
                        If Text12(1) = "" And Text12(2) = "" Then
                
                        ElseIf Text12(1) = "" Or Text12(2) = "" Then

                            If MsgBox("Alguna condición de pago no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Condiciones de Pago") = vbYes Then
                                Text12(0).BackColor = vbRed
                                Text12(1).BackColor = vbRed
                                Text12(2).BackColor = vbRed
                                Text12(1).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text12(1) = ""
                                Text12(2) = ""
                                MsgBox "Vuelva a Modificar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        If Text12(1).Text = "" Then
                            suma = suma + 0
                        Else
                            suma = suma + Text12(1).Text
                        End If
                
                        'Si la suma de la condicion es mayor & _
                         a 100 manda un mensaje de error

                        If suma > 100 Then
                            MsgBox "El porcentaje rebasa el 100 % estimado." & vbCrLf & "¡Verifique la captura de su porcentaje!", vbCritical, "Condiciones de Pago"
                            Text12(1).SetFocus
                            Text12(0).BackColor = vbRed
                            Text12(1).BackColor = vbRed
                            Text12(2).BackColor = vbRed
                            Salir = 1

                            Exit Sub

                        End If
                
                End Select

            Next
        
            otrocargo = 0
            sumaotrocargo = 0
        
            'Ciclo para que se vayan llenando de forma consecutiva & _
             Otros cargos

            For i = 13 To 15
            
                Select Case i
                    
                    Case 13
            
                        If Text13(0) = "" And Text13(1) = "" And Text13(2) = "" Then
                    
                            If Text14(0) = "" And Text14(1) = "" And Text14(2) = "" Then
                    
                            Else
                                MsgBox "Tienes que ir llenando otros cargos de manera consecutiva.", vbCritical, "Llena consecutivamente las filas"
                                Text13(0).BackColor = vbRed
                                Combo8(0).BackColor = vbRed
                                Text13(1).BackColor = vbRed
                                Text13(2).BackColor = vbRed
                                Text13(3).BackColor = vbRed
                                Text13(0).SetFocus
                                Salir = 1

                                Exit Sub

                            End If
                    
                        ElseIf Text13(0) = "" Or Text13(1) = "" Or Text13(2) = "" Then

                            If MsgBox("Alguna fila de otro cargo no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                Text13(0).BackColor = vbRed
                                Combo8(0).BackColor = vbRed
                                Text13(1).BackColor = vbRed
                                Text13(2).BackColor = vbRed
                                Text13(3).BackColor = vbRed
                                Text13(0).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text13(0) = ""
                                Combo8(0) = ""
                                Text13(1) = ""
                                Text13(2) = ""
                                Text13(3) = ""
                                MsgBox "Vuelva a Modificar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        'Dar formato a otrocargo
                        If Text13(0).Text = "" And Text13(2) = "" Then
                            otrocargo = 0 * 0
                        Else
                            otrocargo = Text13(0) * Text13(2)

                            If otrocargo <> 0 Then
                                otrocargo = Format(otrocargo, "##########.##")

                                If otrocargo = Format(otrocargo, "##########.") Then
                                    otrocargo = Format(otrocargo, "##########")
                                End If
                            End If
                        End If
                    
                    Case 14
            
                        If Text14(0) = "" And Text14(1) = "" And Text14(2) = "" Then
                            If Text15(0) = "" And Text15(1) = "" And Text15(2) = "" Then
                    
                            Else
                                MsgBox "Tienes que ir llenando otros cargos de manera consecutiva.", vbCritical, "Llena consecutivamente las filas"
                                Text14(0).BackColor = vbRed
                                Combo8(1).BackColor = vbRed
                                Text14(1).BackColor = vbRed
                                Text14(2).BackColor = vbRed
                                Text14(3).BackColor = vbRed
                                Text14(0).SetFocus
                                Salir = 1

                                Exit Sub

                            End If
                    
                        ElseIf Text14(0) = "" Or Text14(1) = "" Or Text14(2) = "" Then

                            If MsgBox("Alguna fila de otro cargo no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                Text14(0).BackColor = vbRed
                                Combo8(1).BackColor = vbRed
                                Text14(1).BackColor = vbRed
                                Text14(2).BackColor = vbRed
                                Text14(3).BackColor = vbRed
                                Text14(0).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text14(0) = ""
                                Combo8(1) = ""
                                Text14(1) = ""
                                Text14(2) = ""
                                Text14(3) = ""
                                MsgBox "Vuelva a Modificar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        'dar formato a otro cargo
                        If Text14(0).Text = "" And Text14(2) = "" Then
                            otrocargo = 0 * 0
                        Else
                            otrocargo = Text14(0) * Text14(2)

                            If otrocargo <> 0 Then
                                otrocargo = Format(otrocargo, "##########.##")

                                If otrocargo = Format(otrocargo, "##########.") Then
                                    otrocargo = Format(otrocargo, "##########")
                                End If
                            End If
                        End If
                    
                    Case 15
        
                        If Text15(0) = "" And Text15(1) = "" And Text15(2) = "" Then
                    
                        ElseIf Text15(0) = "" Or Text15(1) = "" Or Text15(2) = "" Then

                            If MsgBox("Alguna fila de otro cargo no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                Text15(0).BackColor = vbRed
                                Combo8(2).BackColor = vbRed
                                Text15(1).BackColor = vbRed
                                Text15(2).BackColor = vbRed
                                Text15(3).BackColor = vbRed
                                Text15(0).SetFocus
                                Salir = 1

                                Exit Sub

                            Else
                                Text15(0) = ""
                                Combo8(2) = ""
                                Text15(1) = ""
                                Text15(2) = ""
                                Text15(3) = ""
                                MsgBox "Vuelva a Modificar la Factura", vbInformation
                                Salir = 1

                                Exit Sub

                            End If
                        End If
                
                        'dar formato a otro cargo
                        If Text15(0).Text = "" And Text15(2) = "" Then
                            otrocargo = 0 * 0
                        Else
                            otrocargo = Text15(0) * Text15(2)

                            If otrocargo <> 0 Then
                                otrocargo = Format(otrocargo, "##########.##")

                                If otrocargo = Format(otrocargo, "##########.") Then
                                    otrocargo = Format(otrocargo, "##########")
                                End If
                            End If
                        End If
                
                End Select
            
                'Variable que va sumando los otros cargos y & _
                 le da formato
                sumaotrocargo = sumaotrocargo + otrocargo

                If sumaotrocargo <> 0 Then
                    sumaotrocargo = Format(sumaotrocargo, "##########.##")

                    If sumaotrocargo = Format(sumaotrocargo, "##########.") Then
                        sumaotrocargo = Format(sumaotrocargo, "##########")
                    End If
                End If

            Next
        
            'Ciclo para que se haya llenado de manera & _
             consecutiva la tabla o grid2

            For i = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    If vbVerificaCampos And (Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Or Grid2.TextMatrix(i, 4) = "" Or Grid2.TextMatrix(i, 5) = "" Or Grid2.TextMatrix(i, 6) = "" Or Grid2.TextMatrix(i, 7) = "" Or Grid2.TextMatrix(i, 8) = "" Or Grid2.TextMatrix(i, 9) = "") Then
                        If MsgBox("La Fila " & i & " de la tabla no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                            Salir = 1

                            Exit Sub

                        Else
                            Eliminafilas (i)
                            Grid2.ROW = Grid2.Rows - 1
                            Grid2.col = 1
                            Grid2.col = Grid2.col
                            Grid2.ROW = Grid2.ROW
                            Grid2.RowSel = Grid2.ROW
                            Grid2.ColSel = Grid2.col
                            MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a Modificar los datos", vbInformation
                            Salir = 1

                            Exit Sub

                        End If
                    End If
                End If

            Next i
        
            sumagrid2 = 0
            'Ciclo para calcular el total de cada una de las filas & _
             en el grid2 o tebla

            For i = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    sumagrid2 = sumagrid2 + Grid2.TextMatrix(i, 9)

                    If sumagrid2 <> 0 Then
                        sumagrid2 = Format(sumagrid2, "##########.##")

                        If sumagrid2 = Format(sumagrid2, "##########.") Then
                            sumagrid2 = Format(sumagrid2, "##########")
                        End If
                    End If
                End If

            Next i
        
            'Variable que almacena la suma entre sumaotrocargo & _
             y sumagrid2
            SubTotalInicial = sumaotrocargo + sumagrid2

            If SubTotalInicial <> 0 Then
                SubTotalInicial = Format(SubTotalInicial, "##########.##")

                If SubTotalInicial = Format(SubTotalInicial, "##########.") Then
                    SubTotalInicial = Format(SubTotalInicial, "##########")
                End If
            End If
        
            'Dar formato al text3
            If Check3.value = 1 Then
                If Text3.Text <> 0 Then
                    Text3.Text = Format(Text3.Text, "###.##")

                    If Text3.Text = Format(Text3.Text, "###.") Then
                        Text3.Text = Format(Text3.Text, "###")
                    End If
                End If
            
                'Calcula el descuento en cantidad
                Descuento = (Text3.Text / 100) * SubTotalInicial

                If Descuento <> 0 Then
                    Descuento = Format(Descuento, "##########.##")

                    If Descuento = Format(Descuento, "##########.") Then
                        Descuento = Format(Descuento, "##########")
                    End If
                End If
            
                'Calcula el descuento en cantidad y se le da formato al text4
                Text4.Text = (Text3.Text / 100) * SubTotalInicial

                If Text4.Text <> 0 Then
                    Text4.Text = Format(Text4.Text, "##########.##")

                    If Text4.Text = Format(Text4.Text, "##########.") Then
                        Text4.Text = Format(Text4.Text, "##########")
                    End If
                End If
            
                'format$((Text3.Text / 100) * subtotalinicial, "###.##")
                'Si el descuento es mayor al subtotalinicial & _
                 manda un mensaje de error

                If Descuento > SubTotalInicial Then
                    MsgBox "La cantidad de descuento supera el subtotal de la factura." & vbCrLf & "Por favor verifica el descuento que has introducido.", vbInformation, "Descuento Elevado"
                    Text3.SetFocus
                    Salir = 1

                    Exit Sub

                End If
        
                'Dar formato al text4
            ElseIf Check4.value = 1 Then

                If Text4.Text <> 0 Then
                    Text4.Text = Format(Text4.Text, "##########.##")

                    If Text4.Text = Format(Text4.Text, "##########.") Then
                        Text4.Text = Format(Text4.Text, "##########")
                    End If
                End If
            
                'Variable que almacena el descuento en cantidad
                Descuento = Text4.Text

                If Descuento <> 0 Then
                    Descuento = Format(Descuento, "##########.##")

                    If Descuento = Format(Descuento, "##########.") Then
                        Descuento = Format(Descuento, "##########")
                    End If
                End If
            
                'Dar formato al text3 para que convierta el valor & _
                 en porcentaje
                Text3.Text = (Text4.Text / SubTotalInicial) * 100

                If Text3.Text <> 0 Then
                    Text3.Text = Format(Text3.Text, "###.##")

                    If Text3.Text = Format(Text3.Text, "###.") Then
                        Text3.Text = Format(Text3.Text, "###")
                    End If
                End If
            
                'Si el descuento es mayor al subtotalinicial & _
                 manda un mensaje de error

                If Descuento > SubTotalInicial Then
                    MsgBox "La cantidad de descuento supera el subtotal de la factura." & vbCrLf & " ¡Por favor verifica el descuento que has introducido.!", vbInformation, "Descuento Elevado"
                    Text4.SetFocus
                    Salir = 1

                    Exit Sub

                End If
            End If
        
            'Variable que almacena el subtotalfinal con la & _
             operacion de el subtotalinicial - el descuento
            subtotalfinal = SubTotalInicial - Descuento

            If subtotalfinal <> 0 Then
                subtotalfinal = Format(subtotalfinal, "##########.##")

                If subtotalfinal = Format(subtotalfinal, "##########.") Then
                    subtotalfinal = Format(subtotalfinal, "##########")
                End If
            End If
            
            Text16.Text = subtotalfinal
        
            'Se calcula el iva del subtotalfinal y se da formato
        
            Set rst = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, rst, False, False)
    
            If Not rst.EOF Then
                Iva = subtotalfinal * (rst.Fields("Porcentaje") / 100)
            Else
                Iva = 0
            End If
        
            rst.Close
            Set rst = Nothing
        
            If Iva <> 0 Then
                Iva = Format(Iva, "##########.##")

                If Iva = Format(Iva, "##########.") Then
                    Iva = Format(Iva, "##########")
                End If
            End If
        
            Text17.Text = Iva
        
            'Variable que trae el total de la factura con & _
             la suma del subtotalfinal mas el iva
            totalfactura = subtotalfinal + Iva

            If totalfactura <> 0 Then
                totalfactura = Format(totalfactura, "##########.##")

                If totalfactura = Format(totalfactura, "##########.") Then
                    totalfactura = Format(totalfactura, "##########")
                End If
            End If
        
            Text18.Text = totalfactura
        End If
    End If

    vbVerificaCampos = True
End Sub

Public Sub rellena()
    'Procedimiento que rellena los textbox correspondiente & _
     para que no se dejen vacios

    If Text8(1).Text = "" Then
        Text8(1).Text = 0
    End If
    
    If Text8(2).Text = "" Then
        Text8(2).Text = "."
    End If
    
    If Text9(1).Text = "" Then
        Text9(1).Text = 0
    End If
    
    If Text9(2).Text = "" Then
        Text9(2).Text = "."
    End If
    
    If Text10(1).Text = "" Then
        Text10(1).Text = 0
    End If
    
    If Text10(2).Text = "" Then
        Text10(2).Text = "."
    End If
    
    If Text11(1).Text = "" Then
        Text11(1).Text = 0
    End If
    
    If Text11(2).Text = "" Then
        Text11(2).Text = "."
    End If
    
    If Text12(1).Text = "" Then
        Text12(1).Text = 0
    End If
    
    If Text12(2).Text = "" Then
        Text12(2).Text = "."
    End If
    
End Sub

Public Sub Eliminafilas(ByVal i As Integer)

    Dim m   As Integer

    Dim rst As ADODB.Recordset
    
    'Procedimiento para eliminar una fila del grid2 o tabla
    
    On Error Resume Next
    
    Query = "Execute EliminarConsecutivoFacturaDetalle "
    Query = Query & "" & oFactura.IdNoDocumento & ","
    Query = Query & "" & Grid2.TextMatrix(i, 0) & ""
    
    Set mi_comando = New ADODB.Command
    registro = 0
    Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
    
    Grid2.RemoveItem Grid2.TextMatrix(i, 0)
    
    Set rst = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConsecutivosFacturaDetalle " & oFactura.IdNoDocumento, mi_conexion, rst, False, False)
    
    Set Label45.DataSource = rst
    Label45.DataField = "Consecutivo"
        
    m = 1
    
    While Not rst.EOF
        
        'Actualiza de nuevo los datos de la Tabla TFacturasDetalle
        
        Set mi_comando = New ADODB.Command
        Query = "Execute ActualizarConsecutivoFacturaDetalle "
        Query = Query & "" & oFactura.IdNoDocumento & ","
        Query = Query & "" & Label45 & ","
        Query = Query & "" & m & ""
        
        registro = 0
        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
     
        m = m + 1
        rst.MoveNext

    Wend
    
    rst.Close
    Set rst = Nothing
    
    'Actualizamos el grid2
    ' Mostrar los números en las filas
    
    For m = 1 To Grid2.Rows - 1

        If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
            Grid2.TextMatrix(m, 0) = m
        End If

    Next
    
End Sub

Private Sub cmdModificar_Click()

    Dim i As Integer
    
    'Consulta para saber si existe el No de factura
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute VerificaExistenciaFactura " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
    
    'Si existe la factura
    
    If Not mi_recordset.EOF Then

        mi_recordset.Close
        Set mi_recordset = Nothing

        'If Text1.Text = "" Or cmdAgregar.Enabled = True Then
        If cmdAgregar.Enabled = True Then
            MsgBox "Verifique que exista la Factura y que contenga datos", vbExclamation, "Aviso"
        Else
            
            'Consulta para saber si el status no es cancelado
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute VerificarCancelacionFactura " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
            
            'Si no esta cancelado
            If mi_recordset.EOF Then
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'Consulta para saber si el status no ha sido impreso
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute VerificarImpresionFactura " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
                
                'si no ha sido impreso
                If mi_recordset.EOF Then
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    'Entra al evento del Comando Calcula
                    vbVerificaCampos = True
                    cmdCalcula_Click
                    
                    If Salir = 1 Then

                        Exit Sub

                    End If
                    
                    'Entra al procedimiento
                    rellena
                    
                    'Si el total de la factura es mayor a 0
                    If totalfactura > 0 Then
                        
                        'Comando para actualizar un registro
                        Set mi_comando = New ADODB.Command
                        
                        Query = "Execute ActualizarFactura "
                        Query = Query & "" & oFactura.IdNoDocumento & ","
                        Query = Query & "'" & Text2.Text & "',"
                        Query = Query & "'" & Format(dt1, "yyyymmdd") & "',"
                        Query = Query & "" & Label30 & ","
                        Query = Query & "" & Label60 & ","
                        Query = Query & "" & TipoPLocal & ","
                        Query = Query & "" & TipoPForaneo & ","
                        Query = Query & "" & DescPorc & ","
                        Query = Query & "" & DescMont & ","
                        Query = Query & "" & Text3.Text & ","
                        Query = Query & "" & Text4.Text & ","
                        Query = Query & "" & Text8(0).Text & ","
                        Query = Query & "" & Text8(1).Text & ","
                        Query = Query & "'" & Text8(2).Text & "',"
                        Query = Query & "" & Text9(0).Text & ", "
                        Query = Query & "" & Text9(1).Text & ","
                        Query = Query & "'" & Text9(2).Text & "',"
                        Query = Query & "" & Text10(0).Text & ","
                        Query = Query & "" & Text10(1).Text & ","
                        Query = Query & "'" & Text10(2).Text & "',"
                        Query = Query & "" & Text11(0).Text & ","
                        Query = Query & "" & Text11(1).Text & ","
                        Query = Query & "'" & Text11(2).Text & "',"
                        Query = Query & "" & Text12(0).Text & ","
                        Query = Query & "" & Text12(1).Text & ","
                        Query = Query & "'" & Text12(2).Text & "',"
                        Query = Query & "" & SubTotalInicial & ","
                        Query = Query & "" & Descuento & ","
                        Query = Query & "" & Text16.Text & ","
                        Query = Query & "" & Text17.Text & ","
                        Query = Query & "" & Text18.Text & ","
                        Query = Query & "" & Impuesto1Id & ","
                        Query = Query & "'" & Text5.Text & "',"
                        Query = Query & "" & vFormaPagoId0 & ","
                        Query = Query & "'" & Text22(0).Text & "',"
                        Query = Query & "" & vFormaPagoId1 & ","
                        Query = Query & "'" & Text22(1).Text & "',"
                        Query = Query & "" & vFormaPagoId2 & ","
                        Query = Query & "'" & Text22(2).Text & "',"
                        Query = Query & "'Modificado',"
                        Query = Query & "" & TipoPNuevos & ","
                        Query = Query & "" & TipoPNuevos & ","
                        Query = Query & "" & oFactura.Empresa & ","
                        Query = Query & "'" & oFactura.Usuario & "'"
                        
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                        'Entra al procedimiento
                        llenaGrid4
                        Grid4.Rows = Grid4.Rows
                        
                        'Ciclo para actualizar registros
                        For i = 1 To Grid2.Rows - 1
                            
                            If Grid4.Rows > i Then
                                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                                    If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" And Grid2.TextMatrix(i, 4) <> "" Then
                                        
                                        If Grid2.TextMatrix(i, 6) = "" Then
                                            Grid2.TextMatrix(i, 6) = 0
                                        End If
                                        
                                        If Grid2.TextMatrix(i, 7) = "" Then
                                            Grid2.TextMatrix(i, 7) = 0
                                        End If
                                        
                                        If Grid2.TextMatrix(i, 10) = "" Then
                                            Grid2.TextMatrix(i, 10) = "."
                                        End If
                                        
                                        'Busca la clave del producto
                                    
                                        Set mi_recordset = New ADODB.Recordset
                                        Call usersesion.Consulta("Execute BuscaIdPrendaFacturaDetalle '" & Grid2.TextMatrix(i, 3) & "','" & Grid2.TextMatrix(i, 4) & "'", mi_conexion, mi_recordset, False, False)
                        
                                        If Not mi_recordset.EOF Then
                                            IdClaveProducto = mi_recordset.Fields("IdPrenda")
                                        Else
                                            IdClaveProducto = ""
                                        End If
                        
                                        mi_recordset.Close
                                        Set mi_recordset = Nothing
                                        
                                        'Comando para actualizar un registro
                                        
                                        Query = "Execute ActualizarFacturaDetalle "
                                        Query = Query & "" & oFactura.IdNoDocumento & ","
                                        Query = Query & "" & i & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 1)) & ","
                                        Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                                        Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
                                        Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 5)) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 6)) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 7)) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 8)) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 9)) & ","
                                        Query = Query & "'" & Grid2.TextMatrix(i, 10) & "',"
                                        Query = Query & "" & oFactura.Empresa & ","
                                        'Query = Query & "'" & "PZ." & "',"
                                        Query = Query & "'" & IdClaveProducto & "',"
                                        Query = Query & "'" & Text2.Text & "',"
                                        Query = Query & "" & Grid2.TextMatrix(i, 11) & ","
                                        Query = Query & "" & Grid2.TextMatrix(i, 12) & ","
                                        Query = Query & "" & Grid2.TextMatrix(i, 13)
                                        
                                        registro = 0
                                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                        
                                    End If
                                End If

                            Else

                                'Comando para insertar un registro
                                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                                    If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" And Grid2.TextMatrix(i, 4) <> "" Then
        
                                        If Grid2.TextMatrix(i, 6) = "" Then
                                            Grid2.TextMatrix(i, 6) = 0
                                        End If

                                        If Grid2.TextMatrix(i, 7) = "" Then
                                            Grid2.TextMatrix(i, 7) = 0
                                        End If
                                        
                                        If Grid2.TextMatrix(i, 10) = "" Then
                                            Grid2.TextMatrix(i, 10) = "."
                                        End If

                                        'Busca la clave del producto
                                    
                                        Set mi_recordset = New ADODB.Recordset
                                        Call usersesion.Consulta("Execute BuscaIdPrendaFacturaDetalle '" & Grid2.TextMatrix(i, 3) & "','" & Grid2.TextMatrix(i, 4) & "'", mi_conexion, mi_recordset, False, False)
                        
                                        If Not mi_recordset.EOF Then
                                            IdClaveProducto = mi_recordset.Fields("IdPrenda")
                                        Else
                                            IdClaveProducto = ""
                                        End If
                        
                                        mi_recordset.Close
                                        Set mi_recordset = Nothing

                                        'Comando para insertar un registro
                                        'Verificar
                                        Query = "Execute AgregarFacturaDetalle "
                                        Query = Query & "1,"
                                        Query = Query & "1,"
                                        'Query = Query & "" & Text1.Text & ","
                                        Query = Query & "'" & Text2.Text & "',"
                                        Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 1)) & ","
                                        Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                                        Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
                                        Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 5)) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 6)) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 7)) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 8)) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 9)) & ","
                                        Query = Query & "'" & Grid2.TextMatrix(i, 10) & "',"
                                        Query = Query & "" & oFactura.IdNoDocumento & ","
                                        Query = Query & "" & oFactura.Empresa & ","
                                        'Query = Query & "'" & "PZ." & "',"
                                        Query = Query & "'" & IdClaveProducto & "',"
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 11)) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 12)) & ","
                                        Query = Query & "" & Val(Grid2.TextMatrix(i, 13))
                                        
                                        registro = 0
                                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                        
                                    End If
                                End If
                            End If

                        Next i
                        
                        If Text13(0).Text <> "" And Combo8(0).Text <> "" And Text13(1).Text <> "" And Text13(2).Text <> "" And Text13(3).Text <> "" Then
                            'Consulta para saber si ya esta en & _
                             la bd el registro 97 con su respectivo pedido
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute VerificaExistenciaFacturaDetalleConsec97 " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
                            
                            Set Label46.DataSource = mi_recordset
                            Label46.DataField = "Consecutivo"
                            Label46 = Label46
                            
                            mi_recordset.Close
                            Set mi_recordset = Nothing
                            
                            'Si no esta lo inserta
                            If Label46 = "" Then
                                'Comando para insertar un registro
                                
                                Query = "Execute AgregarFacturaDetalle "
                                Query = Query & "1,"
                                Query = Query & "1,"
                                'Query = Query & "" & Text1.Text & ","
                                Query = Query & "'" & Text2.Text & "',"
                                Query = Query & "97,"
                                Query = Query & "" & Text13(0).Text & ","
                                Query = Query & "'" & Combo8(0).Text & "',"
                                Query = Query & "'" & Text13(1).Text & "',"
                                Query = Query & "'.',"
                                Query = Query & "" & Text13(2).Text & ","
                                Query = Query & "0,"
                                Query = Query & "0,"
                                Query = Query & "" & Text13(2).Text & ","
                                Query = Query & "" & Text13(3).Text & ","
                                Query = Query & "'.',"
                                Query = Query & "" & oFactura.IdNoDocumento & ","
                                Query = Query & "" & oFactura.Empresa & ","
                                'Query = Query & "'" & "" & "',"
                                Query = Query & "'" & "" & "',"
                                Query = Query & vUnidadMedidaId0 & ","
                                Query = Query & "0,"
                                Query = Query & "0"
                                
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                            Else
                                'Si existe
                                'Comando para actualizar
                                
                                Query = "Execute ActualizarFacturaDetalleConsec97 "
                                Query = Query & "" & oFactura.IdNoDocumento & ","
                                Query = Query & "" & Text13(0).Text & ","
                                Query = Query & "'" & Combo8(0).Text & "',"
                                Query = Query & "'" & Text13(1).Text & "',"
                                Query = Query & "'.',"
                                Query = Query & "" & Text13(2).Text & ","
                                Query = Query & "0,"
                                Query = Query & "" & Text13(2).Text & ","
                                Query = Query & "" & Text13(3).Text & ","
                                Query = Query & "'.',"
                                Query = Query & "" & oFactura.Empresa & ","
                                Query = Query & "'" & Text2.Text & "',"
                                Query = Query & vUnidadMedidaId0 & ""
                                
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                            End If

                        Else

                            'Borra el registro 97
                            On Error Resume Next
                            
                            Query = "Execute EliminarFacturaDetalleConsec97 " & oFactura.IdNoDocumento
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

                        End If
                        
                        If Text14(0).Text <> "" And Combo8(1).Text <> "" And Text14(1).Text <> "" And Text14(2).Text <> "" And Text14(3).Text <> "" Then
                            'Consulta para saber si existe el registro 98
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute VerificaExistenciaFacturaDetalleConsec98 " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
                            
                            Set Label47.DataSource = mi_recordset
                            Label47.DataField = "Consecutivo"
                            Label47 = Label47
                            
                            mi_recordset.Close
                            Set mi_recordset = Nothing
                            
                            'si no existe
                            If Label47 = "" Then
                                'Inserta el registro
                                'Verificar
                                Query = "Execute AgregarFacturaDetalle "
                                Query = Query & "1,"
                                Query = Query & "1,"
                                'Query = Query & "" & Text1.Text & ","
                                Query = Query & "'" & Text2.Text & "',"
                                Query = Query & "98,"
                                Query = Query & "" & Text14(0).Text & ","
                                Query = Query & "'" & Combo8(1).Text & "',"
                                Query = Query & "'" & Text14(1).Text & "',"
                                Query = Query & "'.',"
                                Query = Query & "" & Text14(2).Text & ","
                                Query = Query & "0,"
                                Query = Query & "0,"
                                Query = Query & "" & Text14(2).Text & ","
                                Query = Query & "" & Text14(3).Text & ","
                                Query = Query & "'.',"
                                Query = Query & "" & oFactura.IdNoDocumento & ","
                                Query = Query & "" & oFactura.Empresa & ","
                                'Query = Query & "'" & "" & "',"
                                Query = Query & "'" & "" & "',"
                                Query = Query & vUnidadMedidaId1 & ","
                                Query = Query & "0,"
                                Query = Query & "0"
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                  
                            Else
                                'O lo actualiza
                                
                                Query = "Execute ActualizarFacturaDetalleConsec98 "
                                Query = Query & "" & oFactura.IdNoDocumento & ","
                                Query = Query & "" & Text14(0).Text & ","
                                Query = Query & "'" & Combo8(1).Text & "',"
                                Query = Query & "'" & Text14(1).Text & "',"
                                Query = Query & "'.',"
                                Query = Query & "" & Text14(2).Text & ","
                                Query = Query & "0,"
                                Query = Query & "" & Text14(2).Text & ","
                                Query = Query & "" & Text14(3).Text & ","
                                Query = Query & "'.',"
                                Query = Query & "" & oFactura.Empresa & ","
                                Query = Query & "'" & Text2.Text & "',"
                                Query = Query & vUnidadMedidaId1 & ""
                                
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                            End If

                        Else

                            'Elimina el registro 98
                            On Error Resume Next
                            
                            Query = "Execute EliminarFacturaDetalleConsec98 " & oFactura.IdNoDocumento
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

                        End If
                        
                        If Text15(0).Text <> "" And Combo8(2).Text <> "" And Text15(1).Text <> "" And Text15(2).Text <> "" And Text15(3).Text <> "" Then
                            'Consulta para saber si existe el registro 99
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute VerificaExistenciaFacturaDetalleConsec99 " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
                            
                            Set Label48.DataSource = mi_recordset
                            Label48.DataField = "Consecutivo"
                            Label48 = Label48
                            
                            mi_recordset.Close
                            Set mi_recordset = Nothing
                            
                            'Si no existe
                            If Label48 = "" Then
                                'Lo inserta
                                
                                Query = "Execute AgregarFacturaDetalle "
                                Query = Query & "1,"
                                Query = Query & "1,"
                                'Query = Query & "" & Text1.Text & ","
                                Query = Query & "'" & Text2.Text & "',"
                                Query = Query & "99,"
                                Query = Query & "" & Text15(0).Text & ","
                                Query = Query & "'" & Combo8(2).Text & "',"
                                Query = Query & "'" & Text15(1).Text & "',"
                                Query = Query & "'.',"
                                Query = Query & "" & Text15(2).Text & ","
                                Query = Query & "0,"
                                Query = Query & "0,"
                                Query = Query & "" & Text15(2).Text & ","
                                Query = Query & "" & Text15(3).Text & ","
                                Query = Query & "'.',"
                                Query = Query & "" & oFactura.IdNoDocumento & ","
                                Query = Query & "" & oFactura.Empresa & ","
                                'Query = Query & "'" & "" & "',"
                                Query = Query & "'" & "" & "',"
                                Query = Query & vUnidadMedidaId2 & ","
                                Query = Query & "0,"
                                Query = Query & "0"
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                            Else
                                'Si no lo actualiza
                                
                                Query = "Execute ActualizarFacturaDetalleConsec99 "
                                Query = Query & "" & oFactura.IdNoDocumento & ","
                                Query = Query & "" & Text15(0).Text & ","
                                Query = Query & "'" & Combo8(2).Text & "',"
                                Query = Query & "'" & Text15(1).Text & "',"
                                Query = Query & "'.',"
                                Query = Query & "" & Text15(2).Text & ","
                                Query = Query & "0,"
                                Query = Query & "" & Text15(2).Text & ","
                                Query = Query & "" & Text15(3).Text & ","
                                Query = Query & "'.',"
                                Query = Query & "" & oFactura.Empresa & ","
                                Query = Query & "'" & Text2.Text & "',"
                                Query = Query & vUnidadMedidaId2 & ""
                                
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                            End If

                        Else

                            'Elimina el registro 99
                            On Error Resume Next
                            
                            Query = "Execute EliminarFacturaDetalleConsec99 " & oFactura.IdNoDocumento
                            Set mi_comando = New ADODB.Command
                            registro = 0
                            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

                        End If
        
                        'If registro > 0 Then
                        Grid4.Clear
                        MsgBox "El registro ha sido modificado" & Chr(10) & Chr(10) & "Tiene el folio auxiliar: " & oFactura.IdNoDocumento, vbInformation + vbOKOnly
                        Label1.Caption = "No. Factura:"
                        cmdBuscar.Caption = "&Buscar"
                        cmdBuscar.Picture = Picture2.Picture
                        cmdBuscar.ToolTipText = "Buscar un Registro"
                        Text1.Locked = True
                        Text2.Enabled = False
                        Text22(0).Enabled = False: Text22(1).Enabled = False: Text22(2).Enabled = False
                        Text3.Enabled = False
                        Text4.Enabled = False
                        Text5.Enabled = False
                        Text19.Enabled = False
                        Text8(1).Enabled = False
                        Text8(2).Enabled = False
                        Text9(1).Enabled = False
                        Text9(2).Enabled = False
                        Text10(1).Enabled = False
                        Text10(2).Enabled = False
                        Text11(1).Enabled = False
                        Text11(2).Enabled = False
                        Text12(1).Enabled = False
                        Text12(2).Enabled = False
                        Text13(0).Enabled = False
                        Text13(1).Enabled = False
                        Text13(2).Enabled = False
                        Text14(0).Enabled = False
                        Text14(1).Enabled = False
                        Text14(2).Enabled = False
                        Text15(0).Enabled = False
                        Text15(1).Enabled = False
                        Text15(2).Enabled = False
                        Text16.Enabled = False
                        Text17.Enabled = False
                        Text18.Enabled = False
                        Grid2.Enabled = False
                        Grid2.Visible = False
                        dt1.Enabled = False
                        cmdCalcula.Enabled = False
                        Combo1.Clear
                        Combo5.Clear
                        Combo6(0).Clear: Combo6(1).Clear: Combo6(2).Clear
                        Combo8(0).Clear
                        Combo8(1).Clear
                        Combo8(2).Clear
                        LlenaCombo1
                        LlenaCombo5
                        LlenaCombo6 0
                        LlenaCombo6 1
                        LlenaCombo6 2
                        LlenaCombo8 0
                        LlenaCombo8 1
                        LlenaCombo8 2
                        Combo1.Enabled = False
                        Combo5.Enabled = False
                        Combo6(0).Enabled = False: Combo6(1).Enabled = False: Combo6(2).Enabled = False
                        Combo8(0).Enabled = False
                        Combo8(1).Enabled = False
                        Combo8(2).Enabled = False
                        Combo4.Clear
                        Combo4.Enabled = False
                        Check1.value = 0
                        Check2.value = 0
                        Check3.value = 0
                        Check4.value = 0
                        Check5.value = 0
                        Check6.value = 0
                        Check1.Enabled = False
                        Check2.Enabled = False
                        Check3.Enabled = False
                        Check4.Enabled = False
                        Check5.Enabled = False
                        Check6.Enabled = False
                        Text1.Text = ""
                        Text2.Text = ""
                        Text22(0).Text = "": Text22(1).Text = "": Text22(2).Text = ""
                        Text3.Text = 0
                        Text4.Text = 0
                        Text5.Text = ""
                        Text19.Text = ""
                        Text8(1).Text = ""
                        Text8(2).Text = ""
                        Text9(1).Text = ""
                        Text9(2).Text = ""
                        Text10(1).Text = ""
                        Text10(2).Text = ""
                        Text11(1).Text = ""
                        Text11(2).Text = ""
                        Text12(1).Text = ""
                        Text12(2).Text = ""
                        Text13(0).Text = ""
                        Text13(1).Text = ""
                        Text13(2).Text = ""
                        Text13(3).Text = ""
                        Text14(0).Text = ""
                        Text14(1).Text = ""
                        Text14(2).Text = ""
                        Text14(3).Text = ""
                        Text15(0).Text = ""
                        Text15(1).Text = ""
                        Text15(2).Text = ""
                        Text15(3).Text = ""
                        Text16.Text = 0
                        Text17.Text = 0
                        Text18.Text = 0
                        Label57.Visible = False
                        Label58.Visible = False
                        dt1.value = Date
                        dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
                        Grid4.Enabled = False
                        Grid4.Visible = False
                        OcultarControles
                
                        i = 1

                        For i = 1 To Grid2.Rows - 1

                            If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Then
                                Grid2.Clear
                                Grid2.TextMatrix(0, 1) = "Cantidad"
                                Grid2.TextMatrix(0, 2) = "U Med"
                                Grid2.TextMatrix(0, 3) = "Prenda"
                                Grid2.TextMatrix(0, 4) = "Composición"
                                Grid2.TextMatrix(0, 5) = "Costo Unitario"
                                Grid2.TextMatrix(0, 6) = "% Adic"
                                Grid2.TextMatrix(0, 7) = "Monto Adic"
                                Grid2.TextMatrix(0, 8) = "Importe"
                                Grid2.TextMatrix(0, 9) = "Importe Neto"
                                Grid2.TextMatrix(0, 10) = "Observación"
                            End If

                        Next
        
                        Grid2.Enabled = False
                        Grid2.Visible = False
                        cmdAgregar.Enabled = True
                        cmdBuscar.Enabled = False
                        cmdModificar.Enabled = False
                        cmdCalcula.Enabled = False
                        cmdGuardar.Enabled = False
                        cmdEliminar.Enabled = False
                        cmdCerrar.Enabled = True
                        '                        Text1.SetFocus
                        'End If
                    Else
                        MsgBox "No hay cantidad a facturar, por favor verifique que haya introducido algun monto.", vbCritical, "No Hay dinero a Facturar"
                    End If

                Else
                    'La factura ya se imprimio
                    MsgBox "La Factura ya ha sido Impresa" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                End If

            Else
                'La factura ya esta cancelada
                MsgBox "La Factura ya ha sido Cancelada" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                mi_recordset.Close
                Set mi_recordset = Nothing
            End If
        End If
    End If

End Sub

Public Sub llenaGrid4()

    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarPartidasFacturaDetalle1 " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)

    Set Label49.DataSource = mi_recordset
    Label49.DataField = "Cantidad"
    Set Label75.DataSource = mi_recordset
    Label75.DataField = "Unidad"
    Set Label50.DataSource = mi_recordset
    Label50.DataField = "Prenda"
    Set Label51.DataSource = mi_recordset
    Label51.DataField = "Composicion"
    Set Label52.DataSource = mi_recordset
    Label52.DataField = "PrecioUnit"
    Set Label53.DataSource = mi_recordset
    Label53.DataField = "Importe"
    Set Label54.DataSource = mi_recordset
    Label54.DataField = "ObservacionFDet"
    
    Grid4.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF

        Grid4.TextMatrix(i, 1) = Label49  'Cantidad
        Grid4.TextMatrix(i, 2) = Label75  'Unidad
        Grid4.TextMatrix(i, 3) = Label50  'Prenda
        Grid4.TextMatrix(i, 4) = Label51  'Composicion
        Grid4.TextMatrix(i, 5) = Label52  'Precio Unit
        Grid4.TextMatrix(i, 6) = Label53  'Importe
        Grid4.TextMatrix(i, 7) = Label54  'Observaciones

        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub cmdEliminar_Click()

    '    If Text1.Text = "" Then
    '        MsgBox "Introduce un numero de Factura a Anular", vbExclamation + vbOKOnly
    '        Text1.SetFocus
    '    Else
    'Consulta para saber si la factura no esta cancelada
        
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute VerificaCancelacionFactura " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
    
    'Si no esta cancelada
    If Not mi_recordset.EOF Then
        'Verifica si el CFD ha sido incluido en el reporte mensual para el SAT
            
        If oFactura.EsCFD = "S" Then
            Call usersesion.Consulta("Execute VerificarFacturaCFDReporteSAT " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)

            If Not mi_recordset.EOF Then
                MsgBox "No es posible cancelar el comprobante fiscal digital, debido" & Chr(10) & "a que ya fue enviado en un reporte mensual para el SAT.", Box_Exclamacion, "Verificación del CFD para su cancelación"

                Exit Sub

            End If
        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
                
        If MsgBox("¿Esta seguro que desea Anular o Cancelar la Factura?" & vbCrLf & "Despues de esto no podra cambiar el Status de la Factura.", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                
            'Contraseña para poder Cancelar una factura
                
            Dim Borra  As String, comentario As String

            Dim existe As Integer
                
            Do
                Borra = Trim(UCase(InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  Anular o Cancelar.", Space(22) & "¡Uniformes Altima ! ")))
                    
                'Consulta para saber si el No. Factura existe
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute VerificaClaveUsuario '" & Borra & "'", mi_conexion, mi_recordset, False, False)
                    
                existe = 0
                existe = mi_recordset.RecordCount
                    
                'Si no existe
                If mi_recordset.EOF Then
                    MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                End If

            Loop Until Trim(Borra) = "" Or existe > 0
                        
            If Trim(Borra) = "" Then
                MsgBox "Se ha cancelado la acción para Anular o Cancelar.", vbExclamation, "Uniformes Altima"
            Else
                    
                comentario = ""
                comentario = mi_recordset("Usuario").value
                    
                mi_recordset.Close
                Set mi_recordset = Nothing
                    
                comentario = "Esta Factura fue Cancelada por: " & comentario & " en fecha y hora: " & Date & " " & Time
                    
                On Error Resume Next
                    
                Query = "Execute CancelarFactura "
                Query = Query & "" & oFactura.IdNoDocumento & ","
                Query = Query & "'Cancelado',"
                Query = Query & "'" & comentario & "',"
                Query = Query & "'" & oFactura.Usuario & "'"
                    
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                If registro > 0 Then
                    MsgBox "El registro ha sido Anulado o Cancelado", vbInformation + vbOKOnly
                    Grid4.Clear
                        
                    Label1.Caption = "No. Factura:"
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    Text1.Locked = True
                    Text2.Enabled = False
                    Text22(0).Enabled = False: Text22(1).Enabled = False: Text22(2).Enabled = False
                    Text3.Enabled = False
                    Text4.Enabled = False
                    Text5.Enabled = False
                    Text19.Enabled = False
                    Text8(1).Enabled = False
                    Text8(2).Enabled = False
                    Text9(1).Enabled = False
                    Text9(2).Enabled = False
                    Text10(1).Enabled = False
                    Text10(2).Enabled = False
                    Text11(1).Enabled = False
                    Text11(2).Enabled = False
                    Text12(1).Enabled = False
                    Text12(2).Enabled = False
                    Text13(0).Enabled = False
                    Text13(1).Enabled = False
                    Text13(2).Enabled = False
                    Text14(0).Enabled = False
                    Text14(1).Enabled = False
                    Text14(2).Enabled = False
                    Text15(0).Enabled = False
                    Text15(1).Enabled = False
                    Text15(2).Enabled = False
                    Text16.Enabled = False
                    Text17.Enabled = False
                    Text18.Enabled = False
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    dt1.Enabled = False
                    cmdCalcula.Enabled = False
                    Combo1.Clear
                    Combo4.Clear
                    Combo5.Clear
                    Combo6(0).Clear: Combo6(1).Clear: Combo6(2).Clear
                    Combo8(0).Clear
                    Combo8(1).Clear
                    Combo8(2).Clear
                    LlenaCombo1
                    LlenaCombo5
                    LlenaCombo6 0
                    LlenaCombo6 1
                    LlenaCombo6 2
                    LlenaCombo8 0
                    LlenaCombo8 1
                    LlenaCombo8 2
                    Combo1.Enabled = False
                    Combo4.Enabled = False
                    Combo5.Enabled = False
                    Combo6(0).Enabled = False: Combo6(1).Enabled = False: Combo6(2).Enabled = False
                    Combo8(0).Enabled = False
                    Combo8(1).Enabled = False
                    Combo8(2).Enabled = False
                    Check1.value = 0
                    Check2.value = 0
                    Check3.value = 0
                    Check4.value = 0
                    Check5.value = 0
                    Check6.value = 0
                    Check1.Enabled = False
                    Check2.Enabled = False
                    Check3.Enabled = False
                    Check4.Enabled = False
                    Check5.Enabled = False
                    Check6.Enabled = False
                    Text1.Text = ""
                    Text2.Text = ""
                    Text22(0).Text = "": Text22(1).Text = "": Text22(2).Text = ""
                    Text3.Text = 0
                    Text4.Text = 0
                    Text5.Text = ""
                    Text19.Text = ""
                    Text8(1).Text = ""
                    Text8(2).Text = ""
                    Text9(1).Text = ""
                    Text9(2).Text = ""
                    Text10(1).Text = ""
                    Text10(2).Text = ""
                    Text11(1).Text = ""
                    Text11(2).Text = ""
                    Text12(1).Text = ""
                    Text12(2).Text = ""
                    Text13(0).Text = ""
                    Text13(1).Text = ""
                    Text13(2).Text = ""
                    Text13(3).Text = ""
                    Text14(0).Text = ""
                    Text14(1).Text = ""
                    Text14(2).Text = ""
                    Text14(3).Text = ""
                    Text15(0).Text = ""
                    Text15(1).Text = ""
                    Text15(2).Text = ""
                    Text15(3).Text = ""
                    Text16.Text = 0
                    Text17.Text = 0
                    Text18.Text = 0
                    Label57.Visible = False
                    Label58.Visible = False
                    dt1.value = Date
                    dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
                    Grid4.Enabled = False
                    Grid4.Visible = False
                    OcultarControles
            
                    i = 1

                    For i = 1 To Grid2.Rows - 1

                        If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Then
                            Grid2.Clear
                            Grid2.TextMatrix(0, 1) = "Cantidad"
                            Grid2.TextMatrix(0, 2) = "U Med"
                            Grid2.TextMatrix(0, 3) = "Prenda"
                            Grid2.TextMatrix(0, 4) = "Composición"
                            Grid2.TextMatrix(0, 5) = "Costo Unitario"
                            Grid2.TextMatrix(0, 6) = "Importe"
                            Grid2.TextMatrix(0, 7) = "Observación"
                        End If

                    Next
    
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    cmdAgregar.Enabled = True
                    cmdBuscar.Enabled = False
                    cmdModificar.Enabled = False
                    cmdCalcula.Enabled = False
                    cmdGuardar.Enabled = False
                    cmdEliminar.Enabled = False
                    cmdCerrar.Enabled = True
                    'Text1.SetFocus
                End If
            End If
        End If

    Else
        MsgBox "  No existe la factura que desea Anular o Cancelar." & vbCrLf & "Posiblemente la factura ya esta Cancelada o Anulada.", vbInformation + vbOKOnly
    End If

    '    End If
End Sub

Private Sub combo1_Click()
    'Procedimiento para seleccionar un registro del combo
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta365 '" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)

    Set Label30.DataSource = mi_recordset
    Label30.DataField = "NumCliente"
    Label30 = Label30
        
    mi_recordset.Close
    Set mi_recordset = Nothing
        
    If Label30 = "" Then
        MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        Combo1.SetFocus
    Else
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute RazonesSocialesXCliente " & Label30, mi_conexion, mi_recordset, False, False)
            
        RazonSocialId = 0
        Combo4.Clear
        
        If Not mi_recordset.EOF Then

            While Not mi_recordset.EOF

                Me.Combo4.AddItem Trim(mi_recordset.Fields("RazSocial"))
                Me.Combo4.ItemData(Me.Combo4.NewIndex) = mi_recordset.Fields("NoRazonSocial")
                mi_recordset.MoveNext

            Wend

            Combo4.Enabled = True
        Else
            MsgBox "No hay Razones Sociales que mostrar para este Cliente, por favor verifique que haya capturado alguna razon social", vbCritical, "No hay Clientes Facturados"
            Combo4.Enabled = False
            Combo1.SetFocus
        End If
            
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If

End Sub

Private Sub combo1_Validate(KeepFocus As Boolean)
    'Procedimiento que valida si el registro & _
     que selecciono existe
    Set rst = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta367 '" & Combo1.Text & "'", mi_conexion, rst, False, False)

    Set Label30.DataSource = rst
    Label30.DataField = "NumCliente"
    Label30 = Label30
        
    rst.Close
    Set rst = Nothing
        
    If Label30 = "" Then
        MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        Combo4.Clear
        Combo4.Enabled = False
        KeepFocus = True
    Else
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute RazonesSocialesXCliente " & Label30, mi_conexion, rst, False, False)
            
        RazonSocialId = 0
        Combo4.Clear
        
        If Not rst.EOF Then

            While Not rst.EOF

                Me.Combo4.AddItem Trim(rst.Fields("RazSocial"))
                Me.Combo4.ItemData(Me.Combo4.NewIndex) = rst.Fields("NoRazonSocial")
                rst.MoveNext

            Wend

            Combo4.Enabled = True
        Else
            MsgBox "No hay Razones Sociales que mostrar para este Cliente, por favor verifique que haya capturado alguna razon social", vbCritical, "No hay Clientes Facturados"
            Combo4.Enabled = False
            KeepFocus = True
            Screen.ActiveForm.ActiveControl.TabIndex
        End If
            
        rst.Close
        Set rst = Nothing
    End If

End Sub

Private Sub Combo1_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode

        Case vbKeyDelete
            m_bEditFromCode = True

        Case vbKeyBack
            m_bEditFromCode = True
    End Select

End Sub

Private Sub Combo1_Change()

    'Procedimiento para ir buscando al ir escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String

    'Prevent processing as a result of changes from code
    If m_bEditFromCode Then
        m_bEditFromCode = False

        Exit Sub

    End If

    With Combo1
        'Lookup list item matching text so far
        strPartial = .Text
        i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

        'If match found, append unmatched characters
        If i <> CB_ERR Then
            'Get full text of matching list item
            strTotal = .List(i)
            'Compute number of unmatched characters
            J = Len(strTotal) - Len(strPartial)

            '
            If J <> 0 Then
                'Append unmatched characters to string
                m_bEditFromCode = True
                .SelText = Right$(strTotal, J)
                'Select unmatched characters
                .SelStart = Len(strPartial)
                .SelLength = J
            Else
            End If
        End If

    End With

End Sub

Public Sub LlenaCombo1()

    'Clientes
    With Combo1
        .Clear
        
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta369", mi_conexion, rst, False, False)

        While Not rst.EOF

            Me.Combo1.AddItem rst("NomCliente").value
            rst.MoveNext

        Wend

        rst.Close
        Set rst = Nothing
    End With

End Sub

Private Sub LlenaCombo5()
    'LlenaImpuestos
    
    Impuesto1Id = 0

    With Combo5
        .Clear
        
        Call usersesion.Consulta("Execute Consulta777", mi_conexion, rst, False, False)

        Do While Not rst.EOF
            Me.Combo5.AddItem Trim(rst.Fields("Descripcion"))
            Me.Combo5.ItemData(Me.Combo5.NewIndex) = rst.Fields("ImpuestoId")
            rst.MoveNext
        Loop

        rst.Close
        Set rst = Nothing
    End With

End Sub

Private Sub LlenaCombo6(xIndice As Integer)
    'Formas de Pago
    
    vFormaPagoId0 = 0
    vFormaPagoId1 = 0
    vFormaPagoId2 = 0
    xQuery = "Execute ComboFormasPago"

    With Combo6(xIndice)
        .Clear
        
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, rst, Error, False)
        
        .Text = "Sin Definir"

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0

        If Not rst.EOF Then

            Do While Not rst.EOF
                .AddItem Trim$(rst.Fields("Descripcion"))
                .ItemData(.NewIndex) = rst.Fields("CampoId")
                
                rst.MoveNext
            Loop

        End If

        rst.Close
        Set rst = Nothing
    
    End With

End Sub

Private Sub LlenaCombo7()
    'Llena combo7 Unidad de Medida
    
    vUnidadMedidaId = 0
    
    With Combo7
        .Clear
        Call usersesion.Consulta("Execute ComboUnidadesMedida", mi_conexion, mi_recordset, False, False)

        While Not mi_recordset.EOF

            Combo7.AddItem mi_recordset("Descripcion").value
            Combo7.ItemData(Me.Combo7.NewIndex) = mi_recordset.Fields("CampoId")
            
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With
    
End Sub

Private Sub LlenaCombo8(pIndice As Integer)

    If pIndice = 0 Or pIndice = 1 Or pIndice = 2 Then 'Unidades de Medida
        vUnidadMedidaId0 = 0
        vUnidadMedidaId1 = 0
        vUnidadMedidaId2 = 0
        xQuery = "Execute ComboUnidadesMedida"
    End If

    With Combo8(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, rst, Error, False)

        .Text = "Sin Definir"

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0
        
        If Not rst.EOF Then

            Do While Not rst.EOF
                .AddItem Trim$(rst.Fields("Descripcion"))
                .ItemData(.NewIndex) = rst.Fields("CampoId")

                rst.MoveNext
            Loop
            
        End If

        rst.Close
        Set rst = Nothing

    End With

End Sub

Private Sub Check1_Click()

    If cmdBuscar.Caption = "Cancelar" Then
        If Check1.value = 0 And Check5.value = 1 Then
            If MsgBox("¿Esta seguro de borrar los datos de la tabla?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
                
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 2) = ""
                    Grid2.TextMatrix(i, 3) = ""
                    Grid2.TextMatrix(i, 4) = ""
                    Grid2.TextMatrix(i, 5) = ""
                    Grid2.TextMatrix(i, 6) = ""
                    Grid2.TextMatrix(i, 7) = ""
                    Grid2.TextMatrix(i, 8) = ""
                    Grid2.TextMatrix(i, 9) = ""
                    Grid2.TextMatrix(i, 10) = ""
                    Grid2.TextMatrix(i, 11) = ""
                    Grid2.TextMatrix(i, 12) = ""
                    Grid2.TextMatrix(i, 13) = ""
                Next
                
            Else
                Check1.value = 1

                Exit Sub

            End If

        ElseIf Check1.value = 0 And Check6.value = 1 Then

            If MsgBox("¿Esta seguro de borrar los datos de la tabla?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
                
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 2) = ""
                    Grid2.TextMatrix(i, 3) = ""
                    Grid2.TextMatrix(i, 4) = ""
                    Grid2.TextMatrix(i, 5) = ""
                    Grid2.TextMatrix(i, 6) = ""
                    Grid2.TextMatrix(i, 7) = ""
                    Grid2.TextMatrix(i, 8) = ""
                    Grid2.TextMatrix(i, 9) = ""
                    Grid2.TextMatrix(i, 10) = ""
                    Grid2.TextMatrix(i, 11) = ""
                    Grid2.TextMatrix(i, 12) = ""
                    Grid2.TextMatrix(i, 13) = ""
                Next
                        
            Else
                Check1.value = 1

                Exit Sub

            End If
        
        End If
    End If
    
    If Check1.value = Checked Then
        Check2.Enabled = False
        Check2.value = 0
    Else
        Check2.Enabled = True
    End If

End Sub

Private Sub Check2_Click()

    If cmdBuscar.Caption = "Cancelar" Then
        If Check2.value = 0 And Check5.value = 1 Then
            If MsgBox("¿Esta seguro de borrar los datos de la tabla?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
                
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 2) = ""
                    Grid2.TextMatrix(i, 3) = ""
                    Grid2.TextMatrix(i, 4) = ""
                    Grid2.TextMatrix(i, 5) = ""
                    Grid2.TextMatrix(i, 6) = ""
                    Grid2.TextMatrix(i, 7) = ""
                    Grid2.TextMatrix(i, 8) = ""
                    Grid2.TextMatrix(i, 9) = ""
                    Grid2.TextMatrix(i, 10) = ""
                    Grid2.TextMatrix(i, 11) = ""
                    Grid2.TextMatrix(i, 12) = ""
                    Grid2.TextMatrix(i, 13) = ""
                Next
                
            Else
                Check2.value = 1

                Exit Sub

            End If

        ElseIf Check2.value = 0 And Check6.value = 1 Then

            If MsgBox("¿Esta seguro de borrar los datos de la tabla?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
                
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 2) = ""
                    Grid2.TextMatrix(i, 3) = ""
                    Grid2.TextMatrix(i, 4) = ""
                    Grid2.TextMatrix(i, 5) = ""
                    Grid2.TextMatrix(i, 6) = ""
                    Grid2.TextMatrix(i, 7) = ""
                    Grid2.TextMatrix(i, 8) = ""
                    Grid2.TextMatrix(i, 9) = ""
                    Grid2.TextMatrix(i, 10) = ""
                    Grid2.TextMatrix(i, 11) = ""
                    Grid2.TextMatrix(i, 12) = ""
                    Grid2.TextMatrix(i, 13) = ""
                Next
                        
            Else
                Check2.value = 1

                Exit Sub

            End If
        
        End If
    End If
    
    If Check2.value = Checked Then
        Check1.Enabled = False
        Check1.value = 0
    Else
        Check1.Enabled = True
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    'CONVERTIR A MAYUSCULAS
    'KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion a la bd y cierra la ventana
    mi_conexion.Close
    Unload Me
End Sub

Private Sub Text8_Click(Index As Integer)

    If Text8(1).BackColor = vbRed Or Text8(2).BackColor = vbRed Then
        Text8(0).BackColor = &HE0D3C5
        Text8(1).BackColor = &HE0D3C5
        Text8(2).BackColor = &HE0D3C5
    End If

End Sub

Private Sub Text8_Validate(Index As Integer, KeepFocus As Boolean)

    If Text8(1).Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        puntos = InStr(Inicio, Text8(1).Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text8(1).Text, ".")
        Loop

        cuantos = sCuantos
        
        If cuantos = 1 Or cuantos = 0 Then
            If Text8(1).Text >= 0 And Text8(1).Text <= 100 Then
            Else
                MsgBox " No Puedes introducir un porcentaje mayor al 100%", vbCritical, "Error de porcentaje"

                If Text8(1).Text <> "" Then
                    KeepFocus = True
                    Text8(1).SelStart = 0
                    Text8(1).SelLength = Len(Text8(1).Text)
                Else
                    Text8(1).SetFocus
                End If
            End If

        Else
            MsgBox "El porcentaje que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien tu porcentaje!", vbCritical, "Cantidad Incorrecta"

            If Text8(1).Text <> "" Then
                KeepFocus = True
                Text8(1).SelStart = 0
                Text8(1).SelLength = Len(Text8(1).Text)
            Else
                Text8(1).SetFocus
            End If
        End If
    End If

End Sub

Private Sub Text9_Click(Index As Integer)

    If Text9(1).BackColor = vbRed Or Text9(2).BackColor = vbRed Then
        Text9(0).BackColor = &HE0D3C5
        Text9(1).BackColor = &HE0D3C5
        Text9(2).BackColor = &HE0D3C5
    End If

End Sub

Private Sub Text9_Validate(Index As Integer, KeepFocus As Boolean)

    If Text9(1).Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        puntos = InStr(Inicio, Text9(1).Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text9(1).Text, ".")
        Loop

        cuantos = sCuantos
        
        If cuantos = 1 Or cuantos = 0 Then
            If Text9(1).Text >= 0 And Text9(1).Text <= 100 Then
            Else
                MsgBox " No Puedes introducir un porcentaje mayor al 100%", vbCritical, "Error de porcentaje"

                If Text9(1).Text <> "" Then
                    KeepFocus = True
                    Text9(1).SelStart = 0
                    Text9(1).SelLength = Len(Text9(1).Text)
                Else
                    Text9(1).SetFocus
                End If
            End If

        Else
            MsgBox "El porcentaje que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien tu porcentaje!", vbCritical, "Cantidad Incorrecta"

            If Text9(1).Text <> "" Then
                KeepFocus = True
                Text9(1).SelStart = 0
                Text9(1).SelLength = Len(Text9(1).Text)
            Else
                Text9(1).SetFocus
            End If
        End If
    End If

End Sub

Private Sub Text10_Click(Index As Integer)

    If Text10(1).BackColor = vbRed Or Text10(2).BackColor = vbRed Then
        Text10(0).BackColor = &HE0D3C5
        Text10(1).BackColor = &HE0D3C5
        Text10(2).BackColor = &HE0D3C5
    End If

End Sub

Private Sub Text10_Validate(Index As Integer, KeepFocus As Boolean)

    If Text10(1).Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        puntos = InStr(Inicio, Text10(1).Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text10(1).Text, ".")
        Loop

        cuantos = sCuantos
        
        If cuantos = 1 Or cuantos = 0 Then
            If Text10(1).Text >= 0 And Text10(1).Text <= 100 Then
            Else
                MsgBox " No Puedes introducir un porcentaje mayor al 100%", vbCritical, "Error de porcentaje"

                If Text10(1).Text <> "" Then
                    KeepFocus = True
                    Text10(1).SelStart = 0
                    Text10(1).SelLength = Len(Text10(1).Text)
                Else
                    Text10(1).SetFocus
                End If
            End If

        Else
            MsgBox "El porcentaje que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien tu porcentaje!", vbCritical, "Cantidad Incorrecta"

            If Text10(1).Text <> "" Then
                KeepFocus = True
                Text10(1).SelStart = 0
                Text10(1).SelLength = Len(Text10(1).Text)
            Else
                Text10(1).SetFocus
            End If
        End If
    End If

End Sub

Private Sub Text11_Click(Index As Integer)

    If Text11(1).BackColor = vbRed Or Text11(2).BackColor = vbRed Then
        Text11(0).BackColor = &HE0D3C5
        Text11(1).BackColor = &HE0D3C5
        Text11(2).BackColor = &HE0D3C5
    End If

End Sub

Private Sub Text11_Validate(Index As Integer, KeepFocus As Boolean)

    If Text11(1).Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        puntos = InStr(Inicio, Text11(1).Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text11(1).Text, ".")
        Loop

        cuantos = sCuantos
        
        If cuantos = 1 Or cuantos = 0 Then
            If Text11(1).Text >= 0 And Text11(1).Text <= 100 Then
            Else
                MsgBox " No Puedes introducir un porcentaje mayor al 100%", vbCritical, "Error de porcentaje"

                If Text11(1).Text <> "" Then
                    KeepFocus = True
                    Text11(1).SelStart = 0
                    Text11(1).SelLength = Len(Text11(1).Text)
                Else
                    Text11(1).SetFocus
                End If
            End If

        Else
            MsgBox "El porcentaje que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien tu porcentaje!", vbCritical, "Cantidad Incorrecta"

            If Text11(1).Text <> "" Then
                KeepFocus = True
                Text11(1).SelStart = 0
                Text11(1).SelLength = Len(Text11(1).Text)
            Else
                Text11(1).SetFocus
            End If
        End If
    End If

End Sub

Private Sub Text12_Click(Index As Integer)

    If Text12(1).BackColor = vbRed Or Text12(2).BackColor = vbRed Then
        Text12(0).BackColor = &HE0D3C5
        Text12(1).BackColor = &HE0D3C5
        Text12(2).BackColor = &HE0D3C5
    End If

End Sub

Private Sub Text12_Validate(Index As Integer, KeepFocus As Boolean)

    If Text12(1).Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        puntos = InStr(Inicio, Text12(1).Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text12(1).Text, ".")
        Loop

        cuantos = sCuantos
        
        If cuantos = 1 Or cuantos = 0 Then
            If Text12(1).Text >= 0 And Text12(1).Text <= 100 Then
            Else
                MsgBox " No Puedes introducir un porcentaje mayor al 100%", vbCritical, "Error de porcentaje"

                If Text12(1).Text <> "" Then
                    KeepFocus = True
                    Text12(1).SelStart = 0
                    Text12(1).SelLength = Len(Text12(1).Text)
                Else
                    Text12(1).SetFocus
                End If
            End If

        Else
            MsgBox "El porcentaje que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien tu porcentaje!", vbCritical, "Cantidad Incorrecta"

            If Text12(1).Text <> "" Then
                KeepFocus = True
                Text12(1).SelStart = 0
                Text12(1).SelLength = Len(Text12(1).Text)
            Else
                Text12(1).SetFocus
            End If
        End If
    End If

End Sub

Private Sub Text13_Click(Index As Integer)

    If Text13(0).BackColor = vbRed Or Combo8(0).BackColor = vbRed Or Text13(1).BackColor = vbRed Or Text13(2).BackColor = vbRed Or Text13(3).BackColor = vbRed Then
        Text13(0).BackColor = &HE0D3C5
        Combo8(0).BackColor = &HE0D3C5
        Text13(1).BackColor = &HE0D3C5
        Text13(2).BackColor = &HE0D3C5
        Text13(3).BackColor = &HE0D3C5
    End If

End Sub

Private Sub Text13_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If Index = 1 Then
        PantallaCaptura "Descripción de Otros Cargos", Text13(1)
    End If

End Sub

Private Sub Text13_MouseDown(Index As Integer, _
                             Button As Integer, _
                             Shift As Integer, _
                             x As Single, _
                             y As Single)

    If Index = 1 Then
        PantallaCaptura "Descripción de Otros Cargos", Text13(1)
    End If

End Sub

Private Sub Text14_Click(Index As Integer)

    If Text14(0).BackColor = vbRed Or Combo8(1).BackColor = vbRed Or Text14(1).BackColor = vbRed Or Text14(2).BackColor = vbRed Or Text14(3).BackColor = vbRed Then
        Text14(0).BackColor = &HE0D3C5
        Combo8(1).BackColor = &HE0D3C5
        Text14(1).BackColor = &HE0D3C5
        Text14(2).BackColor = &HE0D3C5
        Text14(3).BackColor = &HE0D3C5
    End If

End Sub

Private Sub Text14_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If Index = 1 Then
        PantallaCaptura "Descripción de Otros Cargos", Text14(1)
    End If

End Sub

Private Sub Text14_MouseDown(Index As Integer, _
                             Button As Integer, _
                             Shift As Integer, _
                             x As Single, _
                             y As Single)

    If Index = 1 Then
        PantallaCaptura "Descripción de Otros Cargos", Text14(1)
    End If

End Sub

Private Sub Text15_Click(Index As Integer)

    If Text15(0).BackColor = vbRed Or Combo8(2).BackColor = vbRed Or Text15(1).BackColor = vbRed Or Text15(2).BackColor = vbRed Or Text15(3).BackColor = vbRed Then
        Text15(0).BackColor = &HE0D3C5
        Combo8(2).BackColor = &HE0D3C5
        Text15(1).BackColor = &HE0D3C5
        Text15(2).BackColor = &HE0D3C5
        Text15(3).BackColor = &HE0D3C5
    End If

End Sub

Private Sub Text15_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If Index = 1 Then
        PantallaCaptura "Descripción de Otros Cargos", Text15(1)
    End If

End Sub

Private Sub Text15_MouseDown(Index As Integer, _
                             Button As Integer, _
                             Shift As Integer, _
                             x As Single, _
                             y As Single)

    If Index = 1 Then
        PantallaCaptura "Descripción de Otros Cargos", Text15(1)
    End If

End Sub

Private Sub Text8_KeyPress(Index As Integer, KeyAscii As Integer)

    If Text8(1).BackColor = vbRed Or Text8(2).BackColor = vbRed Then
        Text8(0).BackColor = &HE0D3C5
        Text8(1).BackColor = &HE0D3C5
        Text8(2).BackColor = &HE0D3C5
    End If
    
    If Index = 1 Then
        If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 46 Then
        Else
            KeyAscii = 0
        End If
        
    ElseIf Index = 2 Then

        If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii = 32 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text9_KeyPress(Index As Integer, KeyAscii As Integer)

    If Text9(1).BackColor = vbRed Or Text9(1).BackColor = vbRed Then
        Text9(0).BackColor = &HE0D3C5
        Text9(1).BackColor = &HE0D3C5
        Text9(2).BackColor = &HE0D3C5
    End If
    
    If Index = 1 Then
        If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 46 Then
        Else
            KeyAscii = 0
        End If
        
    ElseIf Index = 2 Then

        If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii = 32 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text10_KeyPress(Index As Integer, KeyAscii As Integer)

    If Text10(1).BackColor = vbRed Or Text10(2).BackColor = vbRed Then
        Text10(0).BackColor = &HE0D3C5
        Text10(1).BackColor = &HE0D3C5
        Text10(2).BackColor = &HE0D3C5
    End If
    
    If Index = 1 Then
        If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 46 Then
        Else
            KeyAscii = 0
        End If
        
    ElseIf Index = 2 Then

        If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii = 32 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text11_KeyPress(Index As Integer, KeyAscii As Integer)

    If Text11(1).BackColor = vbRed Or Text11(2).BackColor = vbRed Then
        Text11(0).BackColor = &HE0D3C5
        Text11(1).BackColor = &HE0D3C5
        Text11(2).BackColor = &HE0D3C5
    End If
    
    If Index = 1 Then
        If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 46 Then
        Else
            KeyAscii = 0
        End If
        
    ElseIf Index = 2 Then

        If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii = 32 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text12_KeyPress(Index As Integer, KeyAscii As Integer)

    If Text12(1).BackColor = vbRed Or Text12(2).BackColor = vbRed Then
        Text12(0).BackColor = &HE0D3C5
        Text12(1).BackColor = &HE0D3C5
        Text12(2).BackColor = &HE0D3C5
    End If
    
    If Index = 1 Then
        If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 46 Then
        Else
            KeyAscii = 0
        End If
        
    ElseIf Index = 2 Then

        If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii = 32 Or KeyAscii = 8 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text13_KeyPress(Index As Integer, KeyAscii As Integer)

    If Text13(0).BackColor = vbRed Or Combo8(0).BackColor = vbRed Or Text13(1).BackColor = vbRed Or Text13(2).BackColor = vbRed Or Text13(3).BackColor = vbRed Then
        Text13(0).BackColor = &HE0D3C5
        Combo8(0).BackColor = &HE0D3C5
        Text13(1).BackColor = &HE0D3C5
        Text13(2).BackColor = &HE0D3C5
        Text13(3).BackColor = &HE0D3C5
    End If
    
    If Index = 0 Then
        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
        
    ElseIf Index = 1 Then

        If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii = 32 Or KeyAscii = 8 Then
        Else
            KeyAscii = 0
        End If
    
    ElseIf Index = 2 Then

        If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 46 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text14_KeyPress(Index As Integer, KeyAscii As Integer)

    If Text14(0).BackColor = vbRed Or Combo8(1).BackColor = vbRed Or Text14(1).BackColor = vbRed Or Text14(2).BackColor = vbRed Or Text14(3).BackColor = vbRed Then
        Text14(0).BackColor = &HE0D3C5
        Combo8(1).BackColor = &HE0D3C5
        Text14(1).BackColor = &HE0D3C5
        Text14(2).BackColor = &HE0D3C5
        Text14(3).BackColor = &HE0D3C5
    End If
    
    If Index = 0 Then
        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
        
    ElseIf Index = 1 Then

        If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii = 32 Or KeyAscii = 8 Then
        Else
            KeyAscii = 0
        End If
    
    ElseIf Index = 2 Then

        If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 46 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text15_KeyPress(Index As Integer, KeyAscii As Integer)

    If Text15(0).BackColor = vbRed Or Combo8(2).BackColor = vbRed Or Text15(1).BackColor = vbRed Or Text15(2).BackColor = vbRed Or Text15(3).BackColor = vbRed Then
        Text15(0).BackColor = &HE0D3C5
        Combo8(2).BackColor = &HE0D3C5
        Text15(1).BackColor = &HE0D3C5
        Text15(2).BackColor = &HE0D3C5
        Text15(3).BackColor = &HE0D3C5
    End If
    
    If Index = 0 Then
        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
        
    ElseIf Index = 1 Then

        If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 97 And KeyAscii <= 122 Or KeyAscii = 32 Or KeyAscii = 8 Then
        Else
            KeyAscii = 0
        End If
    
    ElseIf Index = 2 Then

        If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 46 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text13_Validate(Index As Integer, KeepFocus As Boolean)

    Dim otroc  As Double

    Dim otrocu As Double
    
    If Text13(2).Text <> "" Then

        Dim cantidad As Double

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        cantidad = InStr(2, Text13(2).Text, "-")
        puntos = InStr(Inicio, Text13(2).Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text13(2).Text, ".")
        Loop

        cuantos = sCuantos
   
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text13(2).Text <> "" Then
                KeepFocus = True
                Text13(2).SelStart = 0
                Text13(2).SelLength = Len(Text13(2).Text)
            Else
                Text13(2).SetFocus
            End If
            
        Else

            If cuantos = 1 Or cuantos = 0 Then
                If Text13(0).Text = "" And Text13(2) = "" Then
                    Text13(3).Text = (0 * 0)
                ElseIf Text13(0).Text = "" Or Text13(2).Text = "" Then
                    
                    If Text13(0).Text = "" Then
                        otroc = 0
                    Else
                        otroc = Text13(0).Text
                    End If
                    
                    If Text13(2).Text = "" Then
                        otrocu = 0
                    Else

                        If Text13(2).Text <> 0 Then
                            Text13(2).Text = Format(Text13(2).Text, "##########.##")

                            If Text13(2).Text = Format(Text13(2).Text, "##########.") Then
                                Text13(2).Text = Format(Text13(2).Text, "##########")
                            End If
                        End If

                        otrocu = Text13(2).Text
                    End If
                    
                    Text13(3).Text = otroc * otrocu

                    If Text13(3).Text <> 0 Then
                        Text13(3).Text = Format(Text13(3).Text, "##########.##")

                        If Text13(3).Text = Format(Text13(3).Text, "##########.") Then
                            Text13(3).Text = Format(Text13(3).Text, "##########")
                        End If
                    End If
                    
                ElseIf Text13(0).Text <> "" And Text13(2) <> "" Then

                    If Text13(2).Text <> 0 Then
                        Text13(2).Text = Format(Text13(2).Text, "##########.##")

                        If Text13(2).Text = Format(Text13(2).Text, "##########.") Then
                            Text13(2).Text = Format(Text13(2).Text, "##########")
                        End If
                    End If
                    
                    Text13(3).Text = Text13(0) * Text13(2)

                    If Text13(3).Text <> 0 Then
                        Text13(3).Text = Format(Text13(3).Text, "##########.##")

                        If Text13(3).Text = Format(Text13(3).Text, "##########.") Then
                            Text13(3).Text = Format(Text13(3).Text, "##########")
                        End If
                    End If
                End If

            Else
                MsgBox "La cantidad que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text13(2).Text <> "" Then
                    KeepFocus = True
                    Text13(2).SelStart = 0
                    Text13(2).SelLength = Len(Text13(2).Text)
                Else
                    Text13(2).SetFocus
                End If
            End If
        End If

    Else

        If Text13(0).Text = "" And Text13(2) = "" Then
            Text13(3).Text = (0 * 0)
        ElseIf Text13(0).Text = "" Or Text13(2).Text = "" Then
            
            If Text13(0).Text = "" Then
                otroc = 0
            Else
                otroc = Text13(0).Text
            End If
            
            If Text13(2).Text = "" Then
                otrocu = 0
            Else

                If Text13(2).Text <> 0 Then
                    Text13(2).Text = Format(Text13(2).Text, "##########.##")

                    If Text13(2).Text = Format(Text13(2).Text, "##########.") Then
                        Text13(2).Text = Format(Text13(2).Text, "##########")
                    End If
                End If

                otrocu = Text13(2).Text
            End If
            
            Text13(3).Text = otroc * otrocu

            If Text13(3).Text <> 0 Then
                Text13(3).Text = Format(Text13(3).Text, "##########.##")

                If Text13(3).Text = Format(Text13(3).Text, "##########.") Then
                    Text13(3).Text = Format(Text13(3).Text, "##########")
                End If
            End If
            
        ElseIf Text13(0).Text <> "" And Text13(2) <> "" Then

            If Text13(2).Text <> 0 Then
                Text13(2).Text = Format(Text13(2).Text, "##########.##")

                If Text13(2).Text = Format(Text13(2).Text, "##########.") Then
                    Text13(2).Text = Format(Text13(2).Text, "##########")
                End If
            End If

            Text13(3).Text = Text13(0) * Text13(2)

            If Text13(3).Text <> 0 Then
                Text13(3).Text = Format(Text13(3).Text, "##########.##")

                If Text13(3).Text = Format(Text13(3).Text, "##########.") Then
                    Text13(3).Text = Format(Text13(3).Text, "##########")
                End If
            End If
        End If
    End If

End Sub

Private Sub Text14_Validate(Index As Integer, KeepFocus As Boolean)

    Dim otroc  As Double

    Dim otrocu As Double
    
    If Text14(2).Text <> "" Then

        Dim cantidad As Double

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        cantidad = InStr(2, Text14(2).Text, "-")
        puntos = InStr(Inicio, Text14(2).Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text14(2).Text, ".")
        Loop

        cuantos = sCuantos
   
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text14(2).Text <> "" Then
                KeepFocus = True
                Text14(2).SelStart = 0
                Text14(2).SelLength = Len(Text14(2).Text)
            Else
                Text14(2).SetFocus
            End If
            
        Else

            If cuantos = 1 Or cuantos = 0 Then
                If Text14(0).Text = "" And Text14(2) = "" Then
                    Text14(3).Text = (0 * 0)
                ElseIf Text14(0).Text = "" Or Text14(2).Text = "" Then
                    
                    If Text14(0).Text = "" Then
                        otroc = 0
                    Else
                        otroc = Text14(0).Text
                    End If
                    
                    If Text14(2).Text = "" Then
                        otrocu = 0
                    Else

                        If Text14(2).Text <> 0 Then
                            Text14(2).Text = Format(Text14(2).Text, "##########.##")

                            If Text14(2).Text = Format(Text14(2).Text, "##########.") Then
                                Text14(2).Text = Format(Text14(2).Text, "##########")
                            End If
                        End If

                        otrocu = Text14(2).Text
                    End If
                    
                    Text14(3).Text = otroc * otrocu

                    If Text14(3).Text <> 0 Then
                        Text14(3).Text = Format(Text14(3).Text, "##########.##")

                        If Text14(3).Text = Format(Text14(3).Text, "##########.") Then
                            Text14(3).Text = Format(Text14(3).Text, "##########")
                        End If
                    End If
                    
                ElseIf Text14(0).Text <> "" And Text14(2) <> "" Then

                    If Text14(2).Text <> 0 Then
                        Text14(2).Text = Format(Text14(2).Text, "##########.##")

                        If Text14(2).Text = Format(Text14(2).Text, "##########.") Then
                            Text14(2).Text = Format(Text14(2).Text, "##########")
                        End If
                    End If

                    Text14(3).Text = Text14(0) * Text14(2)

                    If Text14(3).Text <> 0 Then
                        Text14(3).Text = Format(Text14(3).Text, "##########.##")

                        If Text14(3).Text = Format(Text14(3).Text, "##########.") Then
                            Text14(3).Text = Format(Text14(3).Text, "##########")
                        End If
                    End If
                End If

            Else
                MsgBox "La cantidad que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text14(2).Text <> "" Then
                    KeepFocus = True
                    Text14(2).SelStart = 0
                    Text14(2).SelLength = Len(Text14(2).Text)
                Else
                    Text14(2).SetFocus
                End If
            End If
        End If

    Else

        If Text14(0).Text = "" And Text14(2) = "" Then
            Text14(3).Text = (0 * 0)
        ElseIf Text14(0).Text = "" Or Text14(2).Text = "" Then
            
            If Text14(0).Text = "" Then
                otroc = 0
            Else
                otroc = Text14(0).Text
            End If
            
            If Text14(2).Text = "" Then
                otrocu = 0
            Else

                If Text14(2).Text <> 0 Then
                    Text14(2).Text = Format(Text14(2).Text, "##########.##")

                    If Text14(2).Text = Format(Text14(2).Text, "##########.") Then
                        Text14(2).Text = Format(Text14(2).Text, "##########")
                    End If
                End If

                otrocu = Text14(2).Text
            End If
            
            Text14(3).Text = otroc * otrocu

            If Text14(3).Text <> 0 Then
                Text14(3).Text = Format(Text14(3).Text, "##########.##")

                If Text14(3).Text = Format(Text14(3).Text, "##########.") Then
                    Text14(3).Text = Format(Text14(3).Text, "##########")
                End If
            End If
            
        ElseIf Text14(0).Text <> "" And Text14(2) <> "" Then

            If Text14(2).Text <> 0 Then
                Text14(2).Text = Format(Text14(2).Text, "##########.##")

                If Text14(2).Text = Format(Text14(2).Text, "##########.") Then
                    Text14(2).Text = Format(Text14(2).Text, "##########")
                End If
            End If
            
            Text14(3).Text = Text14(0) * Text14(2)

            If Text14(3).Text <> 0 Then
                Text14(3).Text = Format(Text14(3).Text, "##########.##")

                If Text14(3).Text = Format(Text14(3).Text, "##########.") Then
                    Text14(3).Text = Format(Text14(3).Text, "##########")
                End If
            End If
        End If
    End If

End Sub

Private Sub Text15_Validate(Index As Integer, KeepFocus As Boolean)

    Dim otroc  As Double

    Dim otrocu As Double
    
    If Text15(2).Text <> "" Then

        Dim cantidad As Double

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        cantidad = InStr(2, Text15(2).Text, "-")
        puntos = InStr(Inicio, Text15(2).Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text15(2).Text, ".")
        Loop

        cuantos = sCuantos
   
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text15(2).Text <> "" Then
                KeepFocus = True
                Text15(2).SelStart = 0
                Text15(2).SelLength = Len(Text15(2).Text)
            Else
                Text15(2).SetFocus
            End If
            
        Else

            If cuantos = 1 Or cuantos = 0 Then
                If Text15(0).Text = "" And Text15(2) = "" Then
                    Text15(3).Text = (0 * 0)
                ElseIf Text15(0).Text = "" Or Text15(2).Text = "" Then
                    
                    If Text15(0).Text = "" Then
                        otroc = 0
                    Else
                        otroc = Text15(0).Text
                    End If
                    
                    If Text15(2).Text = "" Then
                        otrocu = 0
                    Else

                        If Text15(2).Text <> 0 Then
                            Text15(2).Text = Format(Text15(2).Text, "##########.##")

                            If Text15(2).Text = Format(Text15(2).Text, "##########.") Then
                                Text15(2).Text = Format(Text15(2).Text, "##########")
                            End If
                        End If

                        otrocu = Text15(2).Text
                    End If
                    
                    Text15(3).Text = otroc * otrocu

                    If Text15(3).Text <> 0 Then
                        Text15(3).Text = Format(Text15(3).Text, "##########.##")

                        If Text15(3).Text = Format(Text15(3).Text, "##########.") Then
                            Text15(3).Text = Format(Text15(3).Text, "##########")
                        End If
                    End If
                    
                ElseIf Text15(0).Text <> "" And Text15(2) <> "" Then

                    If Text15(2).Text <> 0 Then
                        Text15(2).Text = Format(Text15(2).Text, "##########.##")

                        If Text15(2).Text = Format(Text15(2).Text, "##########.") Then
                            Text15(2).Text = Format(Text15(2).Text, "##########")
                        End If
                    End If
                    
                    Text15(3).Text = Text15(0) * Text15(2)

                    If Text15(3).Text <> 0 Then
                        Text15(3).Text = Format(Text15(3).Text, "##########.##")

                        If Text15(3).Text = Format(Text15(3).Text, "##########.") Then
                            Text15(3).Text = Format(Text15(3).Text, "##########")
                        End If
                    End If
                End If

            Else
                MsgBox "La cantidad que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text15(2).Text <> "" Then
                    KeepFocus = True
                    Text15(2).SelStart = 0
                    Text15(2).SelLength = Len(Text15(2).Text)
                Else
                    Text15(2).SetFocus
                End If
            End If
        End If

    Else

        If Text15(0).Text = "" And Text15(2) = "" Then
            Text15(3).Text = (0 * 0)
        ElseIf Text15(0).Text = "" Or Text15(2).Text = "" Then
            
            If Text15(0).Text = "" Then
                otroc = 0
            Else
                otroc = Text15(0).Text
            End If
            
            If Text15(2).Text = "" Then
                otrocu = 0
            Else

                If Text15(2).Text <> 0 Then
                    Text15(2).Text = Format(Text15(2).Text, "##########.##")

                    If Text15(2).Text = Format(Text15(2).Text, "##########.") Then
                        Text15(2).Text = Format(Text15(2).Text, "##########")
                    End If
                End If

                otrocu = Text15(2).Text
            End If
            
            Text15(3).Text = otroc * otrocu

            If Text15(3).Text <> 0 Then
                Text15(3).Text = Format(Text15(3).Text, "##########.##")

                If Text15(3).Text = Format(Text15(3).Text, "##########.") Then
                    Text15(3).Text = Format(Text15(3).Text, "##########")
                End If
            End If
            
        ElseIf Text15(0).Text <> "" And Text15(2) <> "" Then

            If Text15(2).Text <> 0 Then
                Text15(2).Text = Format(Text15(2).Text, "##########.##")

                If Text15(2).Text = Format(Text15(2).Text, "##########.") Then
                    Text15(2).Text = Format(Text15(2).Text, "##########")
                End If
            End If
            
            Text15(3).Text = Text13(0) * Text15(2)

            If Text15(3).Text <> 0 Then
                Text15(3).Text = Format(Text15(3).Text, "##########.##")

                If Text15(3).Text = Format(Text15(3).Text, "##########.") Then
                    Text15(3).Text = Format(Text15(3).Text, "##########")
                End If
            End If
        End If
    End If

End Sub

Private Sub Check3_Click()

    'Definimos sus caracteristicas
    If Check3.value = Checked Then
        Text3.Enabled = True

        If Len(Text3.Text) <> 0 Then
            Text3.SelLength = Len(Text3.Text)
            Text3.SetFocus
        Else
            Text3.SetFocus
        End If
        
        If Check4.Enabled = True Then
            activod = 1
            Check4.Enabled = False
            Check4.value = 0
            Text4.Text = 0
            Text4.Enabled = False
        Else
            activod = 0
        End If

    Else
        Text3.Enabled = False
        Text3.Text = 0
        
        If activod = 1 Then
            Check4.Enabled = True
            Check4.value = 0
        End If
    End If

End Sub

Private Sub Check3_KeyPress(KeyAscii As Integer)

    If KeyAscii = vbKeyReturn Then
        Check3.value = 1
        ' Si se pulsa ESC, cancelar la edición
    ElseIf KeyAscii = vbKeyEscape Then
        Check3.value = 0
    End If

End Sub

Private Sub Check4_KeyPress(KeyAscii As Integer)

    If KeyAscii = vbKeyReturn Then
        Check4.value = 1
        ' Si se pulsa ESC, cancelar la edición
    ElseIf KeyAscii = vbKeyEscape Then
        Check4.value = 0
    End If

End Sub

Private Sub Check4_Click()

    'Definimos sus caracteristicas
    If Check4.value = Checked Then
        Text4.Enabled = True

        If Len(Text4.Text) <> 0 Then
            Text4.SelLength = Len(Text4.Text)
            Text4.SetFocus
        Else
            Text4.SetFocus
        End If
        
        If Check3.Enabled = True Then
            activod = 1
            Check3.Enabled = False
            Check3.value = 0
            Text3.Text = 0
            Text3.Enabled = False
        Else
            activod = 0
        End If

    Else
        Text4.Enabled = False
        Text4.Text = 0
        
        If activod = 1 Then
            Check3.Enabled = True
            Check3.value = 0
        End If
    End If

End Sub

Private Sub dt1_Change()
    dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
End Sub

Private Sub dt1_Click()
    dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
End Sub

Private Sub dt1_Validate(Cancel As Boolean)
    dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
End Sub

Private Sub Check5_Click()

    If cmdBuscar.Caption = "Cancelar" Then
        If Check5.value = 0 And Check1.value = 1 Then
            If MsgBox("¿Esta seguro de borrar los datos de la tabla?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
                
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 2) = ""
                    Grid2.TextMatrix(i, 3) = ""
                    Grid2.TextMatrix(i, 4) = ""
                    Grid2.TextMatrix(i, 5) = ""
                    Grid2.TextMatrix(i, 6) = ""
                    Grid2.TextMatrix(i, 7) = ""
                    Grid2.TextMatrix(i, 8) = ""
                    Grid2.TextMatrix(i, 9) = ""
                    Grid2.TextMatrix(i, 10) = ""
                    Grid2.TextMatrix(i, 11) = ""
                    Grid2.TextMatrix(i, 12) = ""
                    Grid2.TextMatrix(i, 13) = ""
                Next
                
            Else
                Check5.value = 1

                Exit Sub

            End If

        ElseIf Check5.value = 0 And Check2.value = 1 Then

            If MsgBox("¿Esta seguro de borrar los datos de la tabla?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
                
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 2) = ""
                    Grid2.TextMatrix(i, 3) = ""
                    Grid2.TextMatrix(i, 4) = ""
                    Grid2.TextMatrix(i, 5) = ""
                    Grid2.TextMatrix(i, 6) = ""
                    Grid2.TextMatrix(i, 7) = ""
                    Grid2.TextMatrix(i, 8) = ""
                    Grid2.TextMatrix(i, 9) = ""
                    Grid2.TextMatrix(i, 10) = ""
                    Grid2.TextMatrix(i, 11) = ""
                    Grid2.TextMatrix(i, 12) = ""
                    Grid2.TextMatrix(i, 13) = ""
                Next
                        
            Else
                Check5.value = 1

                Exit Sub

            End If
        
        End If
    End If

    If Check5.value = Checked Then
        Check6.Enabled = False
        Check6.value = 0
    Else
        Check6.Enabled = True
    End If

End Sub

Private Sub Check6_Click()

    If cmdBuscar.Caption = "Cancelar" Then
        If Check6.value = 0 And Check1.value = 1 Then
            If MsgBox("¿Esta seguro de borrar los datos de la tabla?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
                
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 2) = ""
                    Grid2.TextMatrix(i, 3) = ""
                    Grid2.TextMatrix(i, 4) = ""
                    Grid2.TextMatrix(i, 5) = ""
                    Grid2.TextMatrix(i, 6) = ""
                    Grid2.TextMatrix(i, 7) = ""
                    Grid2.TextMatrix(i, 8) = ""
                    Grid2.TextMatrix(i, 9) = ""
                    Grid2.TextMatrix(i, 10) = ""
                    Grid2.TextMatrix(i, 11) = ""
                    Grid2.TextMatrix(i, 12) = ""
                    Grid2.TextMatrix(i, 13) = ""
                Next
                
            Else
                Check6.value = 1

                Exit Sub

            End If

        ElseIf Check6.value = 0 And Check2.value = 1 Then

            If MsgBox("¿Esta seguro de borrar los datos de la tabla?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
                
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 2) = ""
                    Grid2.TextMatrix(i, 3) = ""
                    Grid2.TextMatrix(i, 4) = ""
                    Grid2.TextMatrix(i, 5) = ""
                    Grid2.TextMatrix(i, 6) = ""
                    Grid2.TextMatrix(i, 7) = ""
                    Grid2.TextMatrix(i, 8) = ""
                    Grid2.TextMatrix(i, 9) = ""
                    Grid2.TextMatrix(i, 10) = ""
                    Grid2.TextMatrix(i, 11) = ""
                    Grid2.TextMatrix(i, 12) = ""
                    Grid2.TextMatrix(i, 13) = ""
                Next
                        
            Else
                Check6.value = 1

                Exit Sub

            End If
        
        End If
    End If

    If Check6.value = Checked Then
        Check5.Enabled = False
        Check5.value = 0
    Else
        Check5.Enabled = True
    End If

End Sub

Private Sub PantallaCaptura(pTitulo As String, pObs As TextBox)
    'Crea la instancia del objeto que contendrá información del textbox seleccionado
    
    Set oObs = New cObservaciones

    oObs.TituloVentana = pTitulo

    If Trim(pObs.Text) = "." Then
        oObs.Texto = ""
    Else
        oObs.Texto = Trim(pObs.Text)
    End If
    
    CapturaObs.Show vbModal
    pObs.Text = oObs.Texto

    Set oObs = Nothing 'Quita el objeto de la memoria
    
    vPantallaCaptura = True
End Sub

Private Sub CopiarDocumento()

    Dim vIdNoDocumento As Integer
    
    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If vPantallaCaptura Then
        vPantallaCaptura = False

        Exit Sub

    End If

    'Almacena temporalmente la facturaId del registro original
    
    vIdNoDocumento = oFactura.IdNoDocumento
    
    'cuando ejecuta este procedimiento, cambia el valor a cero para la propiedad oFactura.IdNoDocumento
    'y el valor para la propiedad oFactura.FolioAuxiliar sera un nuevo identity en la tabla TFacturas
    
    cmdAgregar_Click
    
    'Devuelve el valor de facturaId del registro original para poder mostrar su informacion
    
    oFactura.IdNoDocumento = vIdNoDocumento

    '***************************************************************************************************************
    '***************************************************************************************************************
    '***************************************************************************************************************
    'Información del documento
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarFactura " & oFactura.IdNoDocumento, mi_conexion, mi_recordset, False, False)
                            
    If Not mi_recordset.EOF Then
        'Text1.Text = mi_recordset("Nodocumento").value
        Text2.Text = mi_recordset("NoPedido").value
        Text22(0).Text = mi_recordset("NumCtaPago1").value
        Text22(1).Text = mi_recordset("NumCtaPago2").value
        Text22(2).Text = mi_recordset("NumCtaPago3").value
        'Text19.Text = mi_recordset("NoFacturaLiga").value
        Text19.Text = ""
        'dt1.value = mi_recordset("FechaFactura").value
        'dt1.ToolTipText = "La Fecha de Factura es: " & _
        'Format(dt1, "dddd, d mmmm yyyy")
        Combo1.Text = mi_recordset("NomCliente").value
        combo1_Validate (False)
        Combo4.Text = mi_recordset("RazSocial").value
        Combo5.Text = Trim(mi_recordset("Impuesto1").value)
        Impuesto1Id = mi_recordset("Impuesto1Id").value
        Combo6(0).Text = mi_recordset("NomFormaPago1").value
        vFormaPagoId0 = mi_recordset("FormaPagoId1").value
        Combo6(1).Text = mi_recordset("NomFormaPago2").value
        vFormaPagoId1 = mi_recordset("FormaPagoId2").value
        Combo6(2).Text = mi_recordset("NomFormaPago3").value
        vFormaPagoId2 = mi_recordset("FormaPagoId3").value
    
        Set Label30.DataSource = mi_recordset
        Label30.DataField = "NumCliente"
        Set Label60.DataSource = mi_recordset
        Label60.DataField = "NoRazonSocial"
        Set Label14.DataSource = mi_recordset
        Label14.DataField = "PLocal"
        RazonSocialId = mi_recordset("NoRazonSocial").value
                    
        If Label14 = 1 Then
            Check1.value = 1
        Else
            Check2.value = 1
        End If
                    
        Set Label15.DataSource = mi_recordset
        Label15.DataField = "DesPorc"
    
        If Label15 = 1 Then
            Check3.value = 1
        Else
            Check4.value = 1
        End If
                    
        Text3 = mi_recordset("CantPorc").value
        Text4 = mi_recordset("CantMont").value
        Text8(1).Text = mi_recordset("Porcentaje1").value
        Text8(2).Text = mi_recordset("Etapa1").value
        Text9(1).Text = mi_recordset("Porcentaje2").value
        Text9(2).Text = mi_recordset("Etapa2").value
        Text10(1).Text = mi_recordset("Porcentaje3").value
        Text10(2).Text = mi_recordset("Etapa3").value
        Text11(1).Text = mi_recordset("Porcentaje4").value
        Text11(2).Text = mi_recordset("Etapa4").value
        Text12(1).Text = mi_recordset("Porcentaje5").value
        Text12(2).Text = mi_recordset("Etapa5").value
                    
        If Text8(1).Text = 0 And Text8(2).Text = "." Then
            Text8(1).Text = ""
            Text8(2).Text = ""
        End If

        If Text9(1).Text = 0 And Text9(2).Text = "." Then
            Text9(1).Text = ""
            Text9(2).Text = ""
        End If

        If Text10(1).Text = 0 And Text10(2).Text = "." Then
            Text10(1).Text = ""
            Text10(2).Text = ""
        End If

        If Text11(1).Text = 0 And Text11(2).Text = "." Then
            Text11(1).Text = ""
            Text11(2).Text = ""
        End If

        If Text12(1).Text = 0 And Text12(2).Text = "." Then
            Text12(1).Text = ""
            Text12(2).Text = ""
        End If
                    
        Text16 = mi_recordset("Subtotal").value
        Text17 = mi_recordset("IvaFac").value
        Text18 = mi_recordset("TotalFac").value
                    
        If IsNull(mi_recordset("ObservacionesFac").value) Then
            Text5 = ""
        Else
            Text5 = mi_recordset("ObservacionesFac").value
        End If
                    
        Set Label58.DataSource = mi_recordset
        Label58.DataField = "Status"
                    
        Set Label64.DataSource = mi_recordset
        Label64.DataField = "PNuevos"
                    
        If Label64 = 1 Then
            Check5.value = 1
        Else
            Check6.value = 1
        End If
    End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Partidas del documento
    
    CargaGrid2
    
    '***************************************************************************************************************
    '***************************************************************************************************************
    '***************************************************************************************************************

    oFactura.IdNoDocumento = 0
    oFactura.NoDocumento = "0"
    
    Text19.SetFocus
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Copiando Documento a Borrador"
    Err.Clear
End Sub

Private Sub CalculaFila()

    Dim vnCantidad       As Integer

    Dim vnPrecioOriginal As Double

    Dim vnMontDesc       As Double

    Dim vnImporte        As Double

    Dim vnImporteNeto    As Double

    Dim vnPorcDesc       As Double
  
    vnCantidad = Val(Grid2.TextMatrix(vnRowActual, 1))
    vnPrecioOriginal = Val(TraePrecioOriginal)
    vnPorcDesc = Val(Grid2.TextMatrix(vnRowActual, 6))
    vnMontDesc = Val(Grid2.TextMatrix(vnRowActual, 7))
    vnImporte = vnPrecioOriginal + vnMontDesc
    vnImporteNeto = vnImporte * vnCantidad
  
    Grid2.TextMatrix(vnRowActual, 5) = Format(vnPrecioOriginal, "0.00")
    Grid2.TextMatrix(vnRowActual, 6) = Format(vnPorcDesc, "0.00")
    Grid2.TextMatrix(vnRowActual, 7) = Format(vnMontDesc, "0.00")
    Grid2.TextMatrix(vnRowActual, 8) = Format(vnImporte, "0.00")
    Grid2.TextMatrix(vnRowActual, 9) = Format(vnImporteNeto, "0.00")
    vbVerificaCampos = False
    'Call cmdCalcula_Click
End Sub

Private Function TraePrecioOriginal() As Double

    Dim vnFamprendaID      As Integer

    Dim vnFamComposicionID As Integer

    Dim mi_recordset       As ADODB.Recordset
  
    TraePrecioOriginal = 0
    vnFamprendaID = Val(Grid2.TextMatrix(vnRowActual, 12))
    vnFamComposicionID = Val(Grid2.TextMatrix(vnRowActual, 13))
  
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ConsultaPrecio " & vnFamprendaID & ", " & vnFamComposicionID, mi_conexion, mi_recordset, False, False)
  
    If Not (mi_recordset.EOF And mi_recordset.BOF) Then
    
        If Check1.value = Checked Then

            'Locales
            If Check5.value = Checked Then
                'Nuevos
                TraePrecioOriginal = mi_recordset.Fields("LocalActual")
            ElseIf Check6.value = Checked Then
                'Anteriores
                TraePrecioOriginal = mi_recordset.Fields("LocalAnterior")
            Else
                TraePrecioOriginal = 0
            End If

        ElseIf Check2.value = Checked Then

            'Foraneos
            If Check5.value = Checked Then
                'Nuevos
                TraePrecioOriginal = mi_recordset.Fields("ForaneoActual")
            ElseIf Check6.value = Checked Then
                'Anteriores
                TraePrecioOriginal = mi_recordset.Fields("ForaneoAnterior")
            Else
                TraePrecioOriginal = 0
            End If

        Else
            'Ninguna seleccion
            TraePrecioOriginal = 0
        End If

    Else
        TraePrecioOriginal = 0
    End If

End Function

Private Sub CalculaPorcDesc()

    Dim vnCantPorc       As Double

    Dim vnCantMont       As Double

    Dim vnPrecioOriginal As Double
  
    vnCantMont = Val(Grid2.TextMatrix(vnRowActual, 7))
    vnPrecioOriginal = Val(Grid2.TextMatrix(vnRowActual, 5))

    If vnPrecioOriginal > 0 Then
        vnCantPorc = vnCantMont * 100 / vnPrecioOriginal
    Else
        vnCantPorc = 0
    End If
  
    Grid2.TextMatrix(vnRowActual, 6) = Format(vnCantPorc, "0.00")
    Call CalculaFila
End Sub

Private Sub CalculaMontDesc()

    Dim vnCantPorc       As Double

    Dim vnCantMont       As Double

    Dim vnPrecioOriginal As Double
  
    vnCantPorc = Val(Grid2.TextMatrix(vnRowActual, 6))
    vnPrecioOriginal = Val(Grid2.TextMatrix(vnRowActual, 5))
    vnCantMont = vnCantPorc / 100 * vnPrecioOriginal
    Grid2.TextMatrix(vnRowActual, 7) = Format(vnCantMont, "0.00")
    Call CalculaFila
End Sub

Private Sub AsignaListIndex(ByRef Combo As ComboBox)

    Dim sTextocombo As String

    Dim vnCont      As Integer
  
    sTextocombo = UCase(Combo.Text)
  
    For vnCont = 0 To Combo.ListCount - 1

        If sTextocombo = UCase(Combo.List(vnCont)) Then
            Combo.ListIndex = vnCont

            Exit Sub

        End If

    Next vnCont
  
End Sub

Private Sub LlenaComboComposiciones(FamPrendaID As Integer)

    With Combo3
        .Clear
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute ConsultaComposicionesPrenda " & FamPrendaID, mi_conexion, mi_recordset, False, False)

        While Not mi_recordset.EOF

            Me.Combo3.AddItem mi_recordset("Descripcion").value
            Me.Combo3.ItemData(Me.Combo3.NewIndex) = mi_recordset.Fields("FamComposicionID")
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub
