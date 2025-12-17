VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form DatosEmpresa 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Datos de la Empresa"
   ClientHeight    =   9045
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9195
   Icon            =   "DatosEmpresa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   9045
   ScaleWidth      =   9195
   StartUpPosition =   2  'CenterScreen
   Begin MSComDlg.CommonDialog Imagen 
      Left            =   1140
      Top             =   1440
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos de la Empresa"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1875
      Index           =   0
      Left            =   2280
      TabIndex        =   43
      Top             =   60
      Width           =   6795
      Begin VB.TextBox T1 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   4
         Left            =   1560
         MaxLength       =   50
         TabIndex        =   182
         Top             =   900
         Width           =   5115
      End
      Begin VB.CommandButton Boton1 
         Height          =   300
         Index           =   0
         Left            =   6360
         Picture         =   "DatosEmpresa.frx":000C
         Style           =   1  'Graphical
         TabIndex        =   110
         ToolTipText     =   "Buscar Logotipo de la Empresa"
         Top             =   1500
         Width           =   300
      End
      Begin VB.TextBox T1 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   3
         Left            =   1560
         MaxLength       =   250
         TabIndex        =   3
         Top             =   1500
         Width           =   4755
      End
      Begin VB.TextBox T1 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   2
         Left            =   1560
         MaxLength       =   15
         TabIndex        =   2
         Top             =   1200
         Width           =   1700
      End
      Begin VB.TextBox T1 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   1
         Left            =   1560
         MaxLength       =   150
         TabIndex        =   1
         Top             =   600
         Width           =   5115
      End
      Begin VB.TextBox T1 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   0
         Left            =   1560
         MaxLength       =   150
         TabIndex        =   0
         Top             =   300
         Width           =   5115
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   0
         Left            =   120
         OleObjectBlob   =   "DatosEmpresa.frx":0396
         TabIndex        =   106
         Top             =   360
         Width           =   1395
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   1
         Left            =   120
         OleObjectBlob   =   "DatosEmpresa.frx":040C
         TabIndex        =   107
         Top             =   660
         Width           =   1395
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   2
         Left            =   120
         OleObjectBlob   =   "DatosEmpresa.frx":048A
         TabIndex        =   108
         Top             =   1260
         Width           =   1395
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   3
         Left            =   120
         OleObjectBlob   =   "DatosEmpresa.frx":04F4
         TabIndex        =   109
         Top             =   1560
         Width           =   1395
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   26
         Left            =   120
         OleObjectBlob   =   "DatosEmpresa.frx":0562
         TabIndex        =   183
         Top             =   960
         Width           =   1395
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   360
      OleObjectBlob   =   "DatosEmpresa.frx":05DC
      Top             =   1440
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6855
      Left            =   120
      TabIndex        =   42
      Top             =   2040
      Width           =   8955
      _ExtentX        =   15796
      _ExtentY        =   12091
      _Version        =   393216
      TabHeight       =   520
      BackColor       =   14734277
      TabCaption(0)   =   "Domicilios"
      TabPicture(0)   =   "DatosEmpresa.frx":0810
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label1(1)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label1(6)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label1(5)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label1(8)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label1(3)"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label1(7)"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label1(4)"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label1(0)"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label1(2)"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Label1(9)"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Label1(10)"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Label1(11)"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label1(12)"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Label1(13)"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Label1(14)"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Label1(15)"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Label1(16)"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Label1(17)"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Label0"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Frame3"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "T2(0)"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "T2(1)"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "T2(3)"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "T2(8)"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "T2(5)"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "T2(6)"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "T2(7)"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "T2(4)"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "T2(2)"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "Check1(0)"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "Frame4"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "T3(2)"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "T3(4)"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "T3(7)"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "T3(6)"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "T3(5)"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "T3(8)"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "T3(3)"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "T3(1)"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).Control(39)=   "T3(0)"
      Tab(0).Control(39).Enabled=   0   'False
      Tab(0).Control(40)=   "Boton(7)"
      Tab(0).Control(40).Enabled=   0   'False
      Tab(0).Control(41)=   "Boton(8)"
      Tab(0).Control(41).Enabled=   0   'False
      Tab(0).ControlCount=   42
      TabCaption(1)   =   "Certificados"
      TabPicture(1)   =   "DatosEmpresa.frx":082C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Boton(5)"
      Tab(1).Control(1)=   "Boton(4)"
      Tab(1).Control(2)=   "Boton(6)"
      Tab(1).Control(3)=   "Boton(3)"
      Tab(1).Control(4)=   "Boton(2)"
      Tab(1).Control(5)=   "Boton(1)"
      Tab(1).Control(6)=   "Boton(0)"
      Tab(1).Control(7)=   "Frame1(2)"
      Tab(1).Control(8)=   "Frame1(3)"
      Tab(1).Control(9)=   "TDBGrid1(0)"
      Tab(1).Control(10)=   "Adodc(0)"
      Tab(1).Control(11)=   "Image6"
      Tab(1).Control(12)=   "Image3"
      Tab(1).ControlCount=   13
      TabCaption(2)   =   "Folios Fiscales SAT"
      TabPicture(2)   =   "DatosEmpresa.frx":0848
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame1(4)"
      Tab(2).Control(1)=   "Boton(10)"
      Tab(2).Control(2)=   "Boton(11)"
      Tab(2).Control(3)=   "Boton(13)"
      Tab(2).Control(4)=   "Boton(14)"
      Tab(2).Control(5)=   "Boton(15)"
      Tab(2).Control(6)=   "Boton(12)"
      Tab(2).Control(7)=   "Boton(9)"
      Tab(2).Control(8)=   "TDBGrid1(1)"
      Tab(2).Control(9)=   "Adodc(1)"
      Tab(2).Control(10)=   "Image5"
      Tab(2).ControlCount=   11
      Begin VB.Frame Frame1 
         Caption         =   " Información del folio "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2955
         Index           =   4
         Left            =   -74040
         TabIndex        =   155
         Top             =   480
         Width           =   7815
         Begin VB.TextBox T6 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   8
            Left            =   4440
            MaxLength       =   2
            TabIndex        =   181
            Top             =   2520
            Width           =   435
         End
         Begin VB.TextBox T6 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   7
            Left            =   1620
            MaxLength       =   250
            TabIndex        =   178
            Top             =   2100
            Width           =   6075
         End
         Begin VB.TextBox T6 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   6
            Left            =   1620
            MaxLength       =   250
            TabIndex        =   177
            Top             =   1800
            Width           =   6075
         End
         Begin VB.TextBox T6 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   3
            Left            =   1620
            MaxLength       =   20
            TabIndex        =   170
            Top             =   1500
            Width           =   1035
         End
         Begin VB.TextBox T6 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   4
            Left            =   4020
            MaxLength       =   20
            TabIndex        =   169
            Top             =   1500
            Width           =   1035
         End
         Begin VB.TextBox T6 
            Alignment       =   2  'Center
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   5
            Left            =   6660
            MaxLength       =   20
            TabIndex        =   168
            Top             =   1500
            Width           =   1035
         End
         Begin VB.CheckBox Check1 
            Caption         =   "Activo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   2
            Left            =   180
            TabIndex        =   167
            Top             =   2580
            Width           =   915
         End
         Begin VB.TextBox T6 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   2
            Left            =   6660
            MaxLength       =   10
            TabIndex        =   165
            Top             =   1200
            Width           =   1035
         End
         Begin VB.TextBox T6 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   1
            Left            =   4020
            MaxLength       =   4
            TabIndex        =   163
            Top             =   1200
            Width           =   1035
         End
         Begin VB.ComboBox Combo1 
            BackColor       =   &H00DAC5AD&
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   1
            Left            =   1620
            TabIndex        =   161
            Top             =   780
            Width           =   3405
         End
         Begin VB.ComboBox Combo1 
            BackColor       =   &H00DAC5AD&
            ForeColor       =   &H00000000&
            Height          =   315
            Index           =   0
            Left            =   1620
            TabIndex        =   159
            Top             =   360
            Width           =   6105
         End
         Begin VB.TextBox T6 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   0
            Left            =   1620
            MaxLength       =   9
            TabIndex        =   156
            Top             =   1200
            Width           =   1035
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   20
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":0864
            TabIndex        =   157
            Top             =   1260
            Width           =   1215
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   19
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":08DE
            TabIndex        =   160
            Top             =   420
            Width           =   855
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   21
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":0952
            TabIndex        =   162
            Top             =   840
            Width           =   1275
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   16
            Left            =   2760
            OleObjectBlob   =   "DatosEmpresa.frx":09CC
            TabIndex        =   164
            Top             =   1260
            Width           =   1215
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   22
            Left            =   5160
            OleObjectBlob   =   "DatosEmpresa.frx":0A46
            TabIndex        =   166
            Top             =   1260
            Width           =   1155
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   11
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":0AAE
            TabIndex        =   171
            Top             =   1560
            Width           =   1215
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   17
            Left            =   2760
            OleObjectBlob   =   "DatosEmpresa.frx":0B28
            TabIndex        =   172
            Top             =   1560
            Width           =   1215
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   18
            Left            =   5160
            OleObjectBlob   =   "DatosEmpresa.frx":0BA2
            TabIndex        =   173
            Top             =   1560
            Width           =   1455
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   10
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":0C2C
            TabIndex        =   175
            Top             =   1860
            Width           =   1395
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   23
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":0CAA
            TabIndex        =   176
            Top             =   2160
            Width           =   1395
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   24
            Left            =   1620
            OleObjectBlob   =   "DatosEmpresa.frx":0D28
            TabIndex        =   179
            Top             =   2580
            Width           =   2715
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   25
            Left            =   4980
            OleObjectBlob   =   "DatosEmpresa.frx":0DCE
            TabIndex        =   180
            Top             =   2580
            Width           =   2415
         End
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Guardar"
         Height          =   735
         Index           =   10
         Left            =   -73305
         MouseIcon       =   "DatosEmpresa.frx":0E4A
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":1154
         Style           =   1  'Graphical
         TabIndex        =   154
         ToolTipText     =   "Guardar rango de folios"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Modificar"
         Height          =   735
         Index           =   11
         Left            =   -72105
         MouseIcon       =   "DatosEmpresa.frx":1E1E
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":2128
         Style           =   1  'Graphical
         TabIndex        =   153
         ToolTipText     =   "Modificar rango de folios"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Nuevo"
         Height          =   735
         Index           =   13
         Left            =   -69705
         MouseIcon       =   "DatosEmpresa.frx":2DF2
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":30FC
         Style           =   1  'Graphical
         TabIndex        =   152
         ToolTipText     =   "Nuevo rango de folios"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Eliminar"
         Height          =   735
         Index           =   14
         Left            =   -68520
         MouseIcon       =   "DatosEmpresa.frx":3DC6
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":40D0
         Style           =   1  'Graphical
         TabIndex        =   151
         ToolTipText     =   "Eliminar rango de folios"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Salir"
         Height          =   735
         Index           =   15
         Left            =   -67320
         MouseIcon       =   "DatosEmpresa.frx":4D9A
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":50A4
         Style           =   1  'Graphical
         TabIndex        =   150
         ToolTipText     =   "Cerrar la ventana"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Cancelar"
         Height          =   735
         Index           =   12
         Left            =   -70920
         MouseIcon       =   "DatosEmpresa.frx":5D6E
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":6078
         Style           =   1  'Graphical
         TabIndex        =   149
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Act. Regs"
         Height          =   735
         Index           =   9
         Left            =   -74880
         MouseIcon       =   "DatosEmpresa.frx":6D42
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":704C
         Style           =   1  'Graphical
         TabIndex        =   148
         ToolTipText     =   "Actualiza la lista de folios"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Act. Regs"
         Height          =   735
         Index           =   5
         Left            =   -74880
         MouseIcon       =   "DatosEmpresa.frx":7D16
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":8020
         Style           =   1  'Graphical
         TabIndex        =   147
         ToolTipText     =   "Actualiza la lista de certificados"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Cancelar"
         Height          =   735
         Index           =   4
         Left            =   -70920
         MouseIcon       =   "DatosEmpresa.frx":8CEA
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":8FF4
         Style           =   1  'Graphical
         TabIndex        =   146
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Salir"
         Height          =   735
         Index           =   8
         Left            =   4785
         MouseIcon       =   "DatosEmpresa.frx":9CBE
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":9FC8
         Style           =   1  'Graphical
         TabIndex        =   145
         ToolTipText     =   "Cerrar la ventana"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Guardar"
         Height          =   735
         Index           =   7
         Left            =   3420
         MouseIcon       =   "DatosEmpresa.frx":AC92
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":AF9C
         Style           =   1  'Graphical
         TabIndex        =   144
         ToolTipText     =   "Guardar Empresa"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Salir"
         Height          =   735
         Index           =   6
         Left            =   -67320
         MouseIcon       =   "DatosEmpresa.frx":BC66
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":BF70
         Style           =   1  'Graphical
         TabIndex        =   143
         ToolTipText     =   "Cerrar la ventana"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Eliminar"
         Height          =   735
         Index           =   3
         Left            =   -68520
         MouseIcon       =   "DatosEmpresa.frx":CC3A
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":CF44
         Style           =   1  'Graphical
         TabIndex        =   39
         ToolTipText     =   "Eliminar Certificado"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Nuevo"
         Height          =   735
         Index           =   2
         Left            =   -69705
         MouseIcon       =   "DatosEmpresa.frx":DC0E
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":DF18
         Style           =   1  'Graphical
         TabIndex        =   38
         ToolTipText     =   "Nuevo Certificado"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Modificar"
         Height          =   735
         Index           =   1
         Left            =   -72105
         MouseIcon       =   "DatosEmpresa.frx":EBE2
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":EEEC
         Style           =   1  'Graphical
         TabIndex        =   37
         ToolTipText     =   "Modificar Certificado"
         Top             =   6000
         Width           =   855
      End
      Begin VB.CommandButton Boton 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Guardar"
         Height          =   735
         Index           =   0
         Left            =   -73305
         MouseIcon       =   "DatosEmpresa.frx":FBB6
         MousePointer    =   99  'Custom
         Picture         =   "DatosEmpresa.frx":FEC0
         Style           =   1  'Graphical
         TabIndex        =   36
         ToolTipText     =   "Guardar Certificado"
         Top             =   6000
         Width           =   855
      End
      Begin VB.Frame Frame1 
         Caption         =   " Certificado "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2595
         Index           =   2
         Left            =   -74040
         TabIndex        =   132
         Top             =   480
         Width           =   7815
         Begin VB.CheckBox Check1 
            Caption         =   "Activo"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   195
            Index           =   1
            Left            =   240
            TabIndex        =   31
            Top             =   2220
            Width           =   915
         End
         Begin VB.TextBox T4 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   7
            Left            =   1440
            TabIndex        =   30
            Top             =   1860
            Width           =   6255
         End
         Begin VB.TextBox T4 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   6
            Left            =   1440
            MaxLength       =   20
            TabIndex        =   29
            Top             =   1560
            Width           =   6255
         End
         Begin VB.TextBox T4 
            Alignment       =   2  'Center
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   8
            Left            =   2220
            MaxLength       =   2
            TabIndex        =   32
            Top             =   2160
            Width           =   435
         End
         Begin VB.TextBox T4 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   4
            Left            =   1440
            MaxLength       =   250
            TabIndex        =   27
            Top             =   1260
            Width           =   4275
         End
         Begin VB.TextBox T4 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   5
            Left            =   6000
            MaxLength       =   20
            TabIndex        =   28
            Top             =   1260
            Width           =   1700
         End
         Begin VB.TextBox T4 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   1
            Left            =   1440
            MaxLength       =   250
            TabIndex        =   24
            Top             =   660
            Width           =   5895
         End
         Begin VB.TextBox T4 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   3
            Left            =   6000
            MaxLength       =   20
            TabIndex        =   26
            Top             =   960
            Width           =   1700
         End
         Begin VB.TextBox T4 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   2
            Left            =   1440
            MaxLength       =   250
            TabIndex        =   25
            Top             =   960
            Width           =   4275
         End
         Begin VB.TextBox T4 
            BackColor       =   &H00FFFFFF&
            Height          =   285
            Index           =   0
            Left            =   1440
            MaxLength       =   50
            TabIndex        =   23
            Top             =   360
            Width           =   6255
         End
         Begin VB.CommandButton Boton1 
            Height          =   300
            Index           =   1
            Left            =   7380
            Picture         =   "DatosEmpresa.frx":10B8A
            Style           =   1  'Graphical
            TabIndex        =   40
            ToolTipText     =   "Buscar Certificado"
            Top             =   660
            Width           =   300
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   4
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":10F14
            TabIndex        =   133
            Top             =   420
            Width           =   1215
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   5
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":10F88
            TabIndex        =   134
            Top             =   1020
            Width           =   1215
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   7
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":11002
            TabIndex        =   135
            Top             =   720
            Width           =   1215
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   6
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":11080
            TabIndex        =   136
            Top             =   1320
            Width           =   1215
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   12
            Left            =   1440
            OleObjectBlob   =   "DatosEmpresa.frx":110FA
            TabIndex        =   137
            Top             =   2220
            Width           =   735
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   13
            Left            =   2760
            OleObjectBlob   =   "DatosEmpresa.frx":11168
            TabIndex        =   138
            Top             =   2220
            Width           =   3135
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   14
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":1121E
            TabIndex        =   139
            Top             =   1620
            Width           =   1215
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   15
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":1129C
            TabIndex        =   140
            Top             =   1920
            Width           =   1215
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "  Llave Privada "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Index           =   3
         Left            =   -74040
         TabIndex        =   131
         Top             =   3180
         Width           =   7815
         Begin VB.TextBox T5 
            BackColor       =   &H80000004&
            Height          =   285
            IMEMode         =   3  'DISABLE
            Index           =   1
            Left            =   1440
            MaxLength       =   50
            PasswordChar    =   "*"
            TabIndex        =   34
            Top             =   660
            Width           =   4275
         End
         Begin VB.CommandButton Boton1 
            Height          =   300
            Index           =   2
            Left            =   7380
            Picture         =   "DatosEmpresa.frx":1131C
            Style           =   1  'Graphical
            TabIndex        =   41
            ToolTipText     =   "Buscar Llave Privado"
            Top             =   360
            Width           =   300
         End
         Begin VB.TextBox T5 
            BackColor       =   &H80000004&
            Height          =   285
            Index           =   0
            Left            =   1440
            MaxLength       =   250
            TabIndex        =   33
            Top             =   360
            Width           =   5895
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   8
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":116A6
            TabIndex        =   141
            Top             =   420
            Width           =   1215
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Index           =   9
            Left            =   180
            OleObjectBlob   =   "DatosEmpresa.frx":11718
            TabIndex        =   142
            Top             =   720
            Width           =   1215
         End
      End
      Begin VB.TextBox T3 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   0
         Left            =   1140
         MaxLength       =   50
         TabIndex        =   14
         Top             =   3900
         Width           =   3015
      End
      Begin VB.TextBox T3 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   1
         Left            =   1140
         MaxLength       =   20
         TabIndex        =   15
         Top             =   4260
         Width           =   1000
      End
      Begin VB.TextBox T3 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   3
         Left            =   1140
         MaxLength       =   50
         TabIndex        =   17
         Top             =   4980
         Width           =   3015
      End
      Begin VB.TextBox T3 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   8
         Left            =   5820
         MaxLength       =   5
         TabIndex        =   22
         Top             =   4980
         Width           =   1000
      End
      Begin VB.TextBox T3 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   5
         Left            =   5820
         MaxLength       =   50
         TabIndex        =   19
         Top             =   3900
         Width           =   3015
      End
      Begin VB.TextBox T3 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   6
         Left            =   5820
         MaxLength       =   50
         TabIndex        =   20
         Top             =   4260
         Width           =   3015
      End
      Begin VB.TextBox T3 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   7
         Left            =   5820
         MaxLength       =   20
         TabIndex        =   21
         Top             =   4620
         Width           =   3015
      End
      Begin VB.TextBox T3 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   4
         Left            =   1140
         MaxLength       =   50
         TabIndex        =   18
         Top             =   5340
         Width           =   3015
      End
      Begin VB.TextBox T3 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   2
         Left            =   1140
         MaxLength       =   20
         TabIndex        =   16
         Top             =   4620
         Width           =   1000
      End
      Begin VB.Frame Frame4 
         Caption         =   " Lugar de Expedición "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   121
         Top             =   3420
         Width           =   8715
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Aplicar la misma información del ""Domicilio Fiscal"" para ""Lugar de Expedición"""
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Top             =   2940
         Width           =   8355
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   2
         Left            =   1140
         MaxLength       =   20
         TabIndex        =   6
         Top             =   1680
         Width           =   1000
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   4
         Left            =   1140
         MaxLength       =   50
         TabIndex        =   8
         Top             =   2400
         Width           =   3015
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   7
         Left            =   5820
         MaxLength       =   20
         TabIndex        =   11
         Top             =   1680
         Width           =   3015
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   6
         Left            =   5820
         MaxLength       =   50
         TabIndex        =   10
         Top             =   1320
         Width           =   3015
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   5
         Left            =   5820
         MaxLength       =   50
         TabIndex        =   9
         Top             =   960
         Width           =   3015
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   8
         Left            =   5820
         MaxLength       =   5
         TabIndex        =   12
         Top             =   2040
         Width           =   1000
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   3
         Left            =   1140
         MaxLength       =   50
         TabIndex        =   7
         Top             =   2040
         Width           =   3015
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   1
         Left            =   1140
         MaxLength       =   20
         TabIndex        =   5
         Top             =   1320
         Width           =   1000
      End
      Begin VB.TextBox T2 
         BackColor       =   &H00FFFFFF&
         Height          =   285
         Index           =   0
         Left            =   1140
         MaxLength       =   50
         TabIndex        =   4
         Top             =   960
         Width           =   3015
      End
      Begin VB.Frame Frame3 
         Caption         =   " Domicilio Fiscal "
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   120
         TabIndex        =   111
         Top             =   480
         Width           =   8715
      End
      Begin VB.Frame Frame1 
         Caption         =   "Frame1"
         Height          =   5085
         Index           =   1
         Left            =   -74880
         TabIndex        =   79
         Top             =   360
         Width           =   8745
         Begin VB.TextBox Text24 
            BackColor       =   &H00B49A78&
            Height          =   285
            Left            =   2400
            TabIndex        =   87
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text23 
            BackColor       =   &H00B49A78&
            Height          =   285
            Left            =   1680
            TabIndex        =   86
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text22 
            BackColor       =   &H00B49A78&
            Height          =   285
            Left            =   120
            TabIndex        =   85
            Top             =   3600
            Width           =   735
         End
         Begin VB.TextBox Text21 
            BackColor       =   &H00B49A78&
            Height          =   285
            Left            =   960
            TabIndex        =   84
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text20 
            BackColor       =   &H00B49A78&
            Height          =   285
            Left            =   2400
            TabIndex        =   83
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text19 
            BackColor       =   &H00B49A78&
            Height          =   285
            Left            =   1680
            TabIndex        =   82
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text18 
            BackColor       =   &H00B49A78&
            Height          =   285
            Left            =   960
            TabIndex        =   81
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text17 
            BackColor       =   &H00B49A78&
            Height          =   285
            Left            =   120
            TabIndex        =   80
            Top             =   3240
            Width           =   735
         End
         Begin MSFlexGridLib.MSFlexGrid Grid4 
            Height          =   975
            Left            =   0
            TabIndex        =   88
            Top             =   2040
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
         Begin MSFlexGridLib.MSFlexGrid Grid2 
            Height          =   5085
            Left            =   0
            TabIndex        =   89
            Top             =   0
            Width           =   8745
            _ExtentX        =   15425
            _ExtentY        =   8969
            _Version        =   393216
            BackColor       =   12632256
            BackColorFixed  =   8421504
            BackColorSel    =   8421504
            ForeColorSel    =   0
            BackColorBkg    =   14737632
            GridColor       =   16777215
            GridColorFixed  =   16777215
            AllowUserResizing=   1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label35 
            Caption         =   "Label35"
            Height          =   255
            Left            =   1080
            TabIndex        =   105
            Top             =   2280
            Width           =   615
         End
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   1080
            TabIndex        =   104
            Top             =   2040
            Width           =   615
         End
         Begin VB.Label Label32 
            Caption         =   "Label32"
            Height          =   255
            Left            =   1080
            TabIndex        =   103
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   1080
            TabIndex        =   102
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label30 
            Caption         =   "Label30"
            Height          =   255
            Left            =   1080
            TabIndex        =   101
            Top             =   1320
            Width           =   615
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            Height          =   255
            Left            =   1080
            TabIndex        =   100
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            Height          =   255
            Left            =   1080
            TabIndex        =   99
            Top             =   840
            Width           =   735
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            Height          =   255
            Left            =   1080
            TabIndex        =   98
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            Height          =   255
            Left            =   240
            TabIndex        =   97
            Top             =   2280
            Width           =   735
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            Height          =   255
            Left            =   240
            TabIndex        =   96
            Top             =   2040
            Width           =   735
         End
         Begin VB.Label Label24 
            Caption         =   "Label24"
            Height          =   255
            Left            =   240
            TabIndex        =   95
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   255
            Left            =   240
            TabIndex        =   94
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   240
            TabIndex        =   93
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   240
            TabIndex        =   92
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   240
            TabIndex        =   91
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   240
            TabIndex        =   90
            Top             =   600
            Width           =   615
         End
      End
      Begin VB.Frame Frame2 
         Caption         =   "Frame2"
         Height          =   5085
         Left            =   -74880
         TabIndex        =   44
         Top             =   360
         Width           =   8745
         Begin VB.TextBox Text25 
            BackColor       =   &H0093BE89&
            Height          =   285
            Left            =   120
            TabIndex        =   54
            Top             =   3240
            Width           =   735
         End
         Begin VB.TextBox Text26 
            BackColor       =   &H0093BE89&
            Height          =   285
            Left            =   960
            TabIndex        =   53
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text27 
            BackColor       =   &H0093BE89&
            Height          =   285
            Left            =   1680
            TabIndex        =   52
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text28 
            BackColor       =   &H0093BE89&
            Height          =   285
            Left            =   2400
            TabIndex        =   51
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text29 
            BackColor       =   &H0093BE89&
            Height          =   285
            Left            =   120
            TabIndex        =   50
            Top             =   3600
            Width           =   735
         End
         Begin VB.TextBox Text30 
            BackColor       =   &H0093BE89&
            Height          =   285
            Left            =   960
            TabIndex        =   49
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text31 
            BackColor       =   &H0093BE89&
            Height          =   285
            Left            =   1680
            TabIndex        =   48
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text32 
            BackColor       =   &H0093BE89&
            Height          =   285
            Left            =   2400
            TabIndex        =   47
            Top             =   3600
            Width           =   615
         End
         Begin VB.TextBox Text33 
            BackColor       =   &H0093BE89&
            Height          =   285
            Left            =   3120
            TabIndex        =   46
            Top             =   3240
            Width           =   615
         End
         Begin VB.TextBox Text34 
            BackColor       =   &H0093BE89&
            Height          =   285
            Left            =   3120
            TabIndex        =   45
            Top             =   3600
            Width           =   615
         End
         Begin MSFlexGridLib.MSFlexGrid GridS2 
            Height          =   1095
            Left            =   120
            TabIndex        =   55
            Top             =   2040
            Visible         =   0   'False
            Width           =   3735
            _ExtentX        =   6588
            _ExtentY        =   1931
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
         Begin MSFlexGridLib.MSFlexGrid GridS1 
            Height          =   5085
            Left            =   0
            TabIndex        =   56
            Top             =   0
            Width           =   8745
            _ExtentX        =   15425
            _ExtentY        =   8969
            _Version        =   393216
            BackColor       =   12632256
            BackColorFixed  =   8421504
            BackColorSel    =   8421504
            ForeColorSel    =   0
            BackColorBkg    =   14737632
            GridColor       =   16777215
            GridColorFixed  =   16777215
            AllowUserResizing=   1
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label38 
            Caption         =   "Label38"
            Height          =   255
            Left            =   240
            TabIndex        =   78
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label39 
            Caption         =   "Label39"
            Height          =   255
            Left            =   240
            TabIndex        =   77
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label40 
            Caption         =   "Label40"
            Height          =   255
            Left            =   240
            TabIndex        =   76
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label41 
            Caption         =   "Label41"
            Height          =   255
            Left            =   240
            TabIndex        =   75
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label42 
            Caption         =   "Label42"
            Height          =   255
            Left            =   240
            TabIndex        =   74
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label43 
            Caption         =   "Label43"
            Height          =   255
            Left            =   240
            TabIndex        =   73
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label44 
            Caption         =   "Label44"
            Height          =   255
            Left            =   240
            TabIndex        =   72
            Top             =   2040
            Width           =   735
         End
         Begin VB.Label Label45 
            Caption         =   "Label45"
            Height          =   255
            Left            =   240
            TabIndex        =   71
            Top             =   2280
            Width           =   735
         End
         Begin VB.Label Label46 
            Caption         =   "Label46"
            Height          =   255
            Left            =   1080
            TabIndex        =   70
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label47 
            Caption         =   "Label47"
            Height          =   255
            Left            =   1080
            TabIndex        =   69
            Top             =   840
            Width           =   735
         End
         Begin VB.Label Label48 
            Caption         =   "Label48"
            Height          =   255
            Left            =   1080
            TabIndex        =   68
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label49 
            Caption         =   "Label49"
            Height          =   255
            Left            =   1080
            TabIndex        =   67
            Top             =   1320
            Width           =   615
         End
         Begin VB.Label Label50 
            Caption         =   "Label50"
            Height          =   255
            Left            =   1080
            TabIndex        =   66
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label51 
            Caption         =   "Label51"
            Height          =   255
            Left            =   1080
            TabIndex        =   65
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label52 
            Caption         =   "Label52"
            Height          =   255
            Left            =   1080
            TabIndex        =   64
            Top             =   2040
            Width           =   615
         End
         Begin VB.Label Label53 
            Caption         =   "Label53"
            Height          =   255
            Left            =   1080
            TabIndex        =   63
            Top             =   2280
            Width           =   615
         End
         Begin VB.Label Label54 
            Caption         =   "Label54"
            Height          =   255
            Left            =   1800
            TabIndex        =   62
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label55 
            Caption         =   "Label55"
            Height          =   255
            Left            =   1800
            TabIndex        =   61
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label56 
            Caption         =   "Label56"
            Height          =   255
            Left            =   1800
            TabIndex        =   60
            Top             =   1080
            Width           =   735
         End
         Begin VB.Label Label57 
            Caption         =   "Label57"
            Height          =   255
            Left            =   1800
            TabIndex        =   59
            Top             =   1320
            Width           =   615
         End
         Begin VB.Label Label58 
            Caption         =   "Label58"
            Height          =   255
            Left            =   1800
            TabIndex        =   58
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label59 
            Caption         =   "Label59"
            Height          =   255
            Left            =   1800
            TabIndex        =   57
            Top             =   1800
            Width           =   615
         End
      End
      Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
         Bindings        =   "DatosEmpresa.frx":1178A
         Height          =   1515
         Index           =   0
         Left            =   -74880
         TabIndex        =   35
         Top             =   4380
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   2672
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1).NumberFormat=   "Standard"
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).DataField=   ""
         Columns(2).NumberFormat=   "Standard"
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).DataField=   ""
         Columns(3).NumberFormat=   "Standard"
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).DataField=   ""
         Columns(4).NumberFormat=   "Standard"
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).DataField=   ""
         Columns(5).NumberFormat=   "Standard"
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).DataField=   ""
         Columns(6).NumberFormat=   "Standard"
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).DataField=   ""
         Columns(7).NumberFormat=   "Standard"
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   9
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   688
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).DividerColor=   14933984
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=9"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(17)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(21)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(22)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(23)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(24)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(25)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(26)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(28)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(29)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(30)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(31)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(32)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(33)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(34)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(35)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(36)=   "Column(8).Order=9"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14737632
         RowDividerColor =   14933984
         RowSubDividerColor=   14933984
         DirectionAfterEnter=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
         _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=70,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=67,.parent=14"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=68,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=69,.parent=17"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=66,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=14"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=15"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=17"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=62,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=59,.parent=14"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=60,.parent=15"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=61,.parent=17"
         _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=58,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=14"
         _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=15"
         _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=17"
         _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=54,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
         _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
         _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
         _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=50,.parent=13"
         _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=47,.parent=14"
         _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=48,.parent=15"
         _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=49,.parent=17"
         _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=46,.parent=13"
         _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=43,.parent=14"
         _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=44,.parent=15"
         _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=45,.parent=17"
         _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=28,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=25,.parent=14"
         _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=26,.parent=15"
         _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=27,.parent=17"
         _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=32,.parent=13"
         _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=29,.parent=14"
         _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=30,.parent=15"
         _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=31,.parent=17"
         _StyleDefs(72)  =   "Named:id=33:Normal"
         _StyleDefs(73)  =   ":id=33,.parent=0"
         _StyleDefs(74)  =   "Named:id=34:Heading"
         _StyleDefs(75)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(76)  =   ":id=34,.wraptext=-1"
         _StyleDefs(77)  =   "Named:id=35:Footing"
         _StyleDefs(78)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(79)  =   "Named:id=36:Selected"
         _StyleDefs(80)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(81)  =   "Named:id=37:Caption"
         _StyleDefs(82)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(83)  =   "Named:id=38:HighlightRow"
         _StyleDefs(84)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(85)  =   "Named:id=39:EvenRow"
         _StyleDefs(86)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(87)  =   "Named:id=40:OddRow"
         _StyleDefs(88)  =   ":id=40,.parent=33"
         _StyleDefs(89)  =   "Named:id=41:RecordSelector"
         _StyleDefs(90)  =   ":id=41,.parent=34"
         _StyleDefs(91)  =   "Named:id=42:FilterBar"
         _StyleDefs(92)  =   ":id=42,.parent=33"
      End
      Begin MSAdodcLib.Adodc Adodc 
         Height          =   330
         Index           =   0
         Left            =   -74400
         Top             =   6240
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   "Adodc1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
         Bindings        =   "DatosEmpresa.frx":117A1
         Height          =   2355
         Index           =   1
         Left            =   -74880
         TabIndex        =   158
         Top             =   3540
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   4154
         _LayoutType     =   4
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(2)._VlistStyle=   0
         Columns(2)._MaxComboItems=   5
         Columns(2).DataField=   ""
         Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(3)._VlistStyle=   0
         Columns(3)._MaxComboItems=   5
         Columns(3).DataField=   ""
         Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(4)._VlistStyle=   0
         Columns(4)._MaxComboItems=   5
         Columns(4).DataField=   ""
         Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(5)._VlistStyle=   0
         Columns(5)._MaxComboItems=   5
         Columns(5).DataField=   ""
         Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(6)._VlistStyle=   0
         Columns(6)._MaxComboItems=   5
         Columns(6).DataField=   ""
         Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(7)._VlistStyle=   0
         Columns(7)._MaxComboItems=   5
         Columns(7).DataField=   ""
         Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(8)._VlistStyle=   0
         Columns(8)._MaxComboItems=   5
         Columns(8).DataField=   ""
         Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(9)._VlistStyle=   0
         Columns(9)._MaxComboItems=   5
         Columns(9).DataField=   ""
         Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(10)._VlistStyle=   0
         Columns(10)._MaxComboItems=   5
         Columns(10).DataField=   ""
         Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(11)._VlistStyle=   0
         Columns(11)._MaxComboItems=   5
         Columns(11).DataField=   ""
         Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   12
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   688
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0).DividerColor=   14933984
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=12"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
         Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
         Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
         Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
         Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
         Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
         Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
         Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
         Splits(0)._ColumnProps(17)=   "Column(4).Width=2725"
         Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
         Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=2646"
         Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
         Splits(0)._ColumnProps(21)=   "Column(5).Width=2725"
         Splits(0)._ColumnProps(22)=   "Column(5).DividerColor=0"
         Splits(0)._ColumnProps(23)=   "Column(5)._WidthInPix=2646"
         Splits(0)._ColumnProps(24)=   "Column(5).Order=6"
         Splits(0)._ColumnProps(25)=   "Column(6).Width=2725"
         Splits(0)._ColumnProps(26)=   "Column(6).DividerColor=0"
         Splits(0)._ColumnProps(27)=   "Column(6)._WidthInPix=2646"
         Splits(0)._ColumnProps(28)=   "Column(6).Order=7"
         Splits(0)._ColumnProps(29)=   "Column(7).Width=2725"
         Splits(0)._ColumnProps(30)=   "Column(7).DividerColor=0"
         Splits(0)._ColumnProps(31)=   "Column(7)._WidthInPix=2646"
         Splits(0)._ColumnProps(32)=   "Column(7).Order=8"
         Splits(0)._ColumnProps(33)=   "Column(8).Width=2725"
         Splits(0)._ColumnProps(34)=   "Column(8).DividerColor=0"
         Splits(0)._ColumnProps(35)=   "Column(8)._WidthInPix=2646"
         Splits(0)._ColumnProps(36)=   "Column(8).Order=9"
         Splits(0)._ColumnProps(37)=   "Column(9).Width=2725"
         Splits(0)._ColumnProps(38)=   "Column(9).DividerColor=0"
         Splits(0)._ColumnProps(39)=   "Column(9)._WidthInPix=2646"
         Splits(0)._ColumnProps(40)=   "Column(9).Order=10"
         Splits(0)._ColumnProps(41)=   "Column(10).Width=2725"
         Splits(0)._ColumnProps(42)=   "Column(10).DividerColor=0"
         Splits(0)._ColumnProps(43)=   "Column(10)._WidthInPix=2646"
         Splits(0)._ColumnProps(44)=   "Column(10).Order=11"
         Splits(0)._ColumnProps(45)=   "Column(11).Width=2725"
         Splits(0)._ColumnProps(46)=   "Column(11).DividerColor=0"
         Splits(0)._ColumnProps(47)=   "Column(11)._WidthInPix=2646"
         Splits(0)._ColumnProps(48)=   "Column(11).Order=12"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   3
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   14737632
         RowDividerColor =   14933984
         RowSubDividerColor=   14933984
         DirectionAfterEnter=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
         _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
         _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
         _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
         _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
         _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
         _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
         _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
         _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
         _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
         _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
         _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
         _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
         _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
         _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
         _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
         _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=46,.parent=13"
         _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
         _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
         _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
         _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=50,.parent=13"
         _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=47,.parent=14"
         _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=48,.parent=15"
         _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=49,.parent=17"
         _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=54,.parent=13"
         _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
         _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
         _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
         _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=58,.parent=13"
         _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=55,.parent=14"
         _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=56,.parent=15"
         _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=57,.parent=17"
         _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=62,.parent=13"
         _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=59,.parent=14"
         _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=60,.parent=15"
         _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=61,.parent=17"
         _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=66,.parent=13"
         _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=63,.parent=14"
         _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=64,.parent=15"
         _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=65,.parent=17"
         _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=70,.parent=13"
         _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=67,.parent=14"
         _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=68,.parent=15"
         _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=69,.parent=17"
         _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=74,.parent=13"
         _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=71,.parent=14"
         _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=72,.parent=15"
         _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=73,.parent=17"
         _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=78,.parent=13"
         _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=75,.parent=14"
         _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=76,.parent=15"
         _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=77,.parent=17"
         _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=82,.parent=13"
         _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=79,.parent=14"
         _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=80,.parent=15"
         _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=81,.parent=17"
         _StyleDefs(84)  =   "Named:id=33:Normal"
         _StyleDefs(85)  =   ":id=33,.parent=0"
         _StyleDefs(86)  =   "Named:id=34:Heading"
         _StyleDefs(87)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(88)  =   ":id=34,.wraptext=-1"
         _StyleDefs(89)  =   "Named:id=35:Footing"
         _StyleDefs(90)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(91)  =   "Named:id=36:Selected"
         _StyleDefs(92)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(93)  =   "Named:id=37:Caption"
         _StyleDefs(94)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(95)  =   "Named:id=38:HighlightRow"
         _StyleDefs(96)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(97)  =   "Named:id=39:EvenRow"
         _StyleDefs(98)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(99)  =   "Named:id=40:OddRow"
         _StyleDefs(100) =   ":id=40,.parent=33"
         _StyleDefs(101) =   "Named:id=41:RecordSelector"
         _StyleDefs(102) =   ":id=41,.parent=34"
         _StyleDefs(103) =   "Named:id=42:FilterBar"
         _StyleDefs(104) =   ":id=42,.parent=33"
      End
      Begin MSAdodcLib.Adodc Adodc 
         Height          =   330
         Index           =   1
         Left            =   -74400
         Top             =   6240
         Visible         =   0   'False
         Width           =   1200
         _ExtentX        =   2117
         _ExtentY        =   582
         ConnectMode     =   0
         CursorLocation  =   3
         IsolationLevel  =   -1
         ConnectionTimeout=   15
         CommandTimeout  =   30
         CursorType      =   3
         LockType        =   3
         CommandType     =   8
         CursorOptions   =   0
         CacheSize       =   50
         MaxRecords      =   0
         BOFAction       =   0
         EOFAction       =   0
         ConnectStringType=   1
         Appearance      =   1
         BackColor       =   -2147483643
         ForeColor       =   -2147483640
         Orientation     =   0
         Enabled         =   -1
         Connect         =   ""
         OLEDBString     =   ""
         OLEDBFile       =   ""
         DataSourceName  =   ""
         OtherAttributes =   ""
         UserName        =   ""
         Password        =   ""
         RecordSource    =   ""
         Caption         =   "Adodc1"
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         _Version        =   393216
      End
      Begin VB.Label Label0 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00E0E0E0&
         BackStyle       =   0  'Transparent
         Caption         =   "* Datos Obligatorios"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   240
         Left            =   150
         TabIndex        =   174
         Top             =   6000
         Width           =   2145
      End
      Begin VB.Image Image5 
         Height          =   600
         Left            =   -74760
         Picture         =   "DatosEmpresa.frx":117B8
         Stretch         =   -1  'True
         Top             =   600
         Width           =   600
      End
      Begin VB.Image Image6 
         Height          =   705
         Left            =   -74760
         Picture         =   "DatosEmpresa.frx":12482
         Stretch         =   -1  'True
         Top             =   3120
         Width           =   600
      End
      Begin VB.Image Image3 
         Height          =   600
         Left            =   -74760
         Picture         =   "DatosEmpresa.frx":1ECCC
         Stretch         =   -1  'True
         Top             =   600
         Width           =   600
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Num. Ext."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   17
         Left            =   120
         TabIndex        =   130
         Top             =   4260
         Width           =   1155
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Estado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   16
         Left            =   4440
         TabIndex        =   129
         Top             =   4260
         Width           =   735
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Deleg. o Mpio."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   15
         Left            =   4440
         TabIndex        =   128
         Top             =   3900
         Width           =   1335
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Código Postal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   14
         Left            =   4440
         TabIndex        =   127
         Top             =   4980
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Colonia:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   13
         Left            =   120
         TabIndex        =   126
         Top             =   4980
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "País"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   12
         Left            =   4440
         TabIndex        =   125
         Top             =   4620
         Width           =   735
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Ciudad o Población"
         Height          =   375
         Index           =   11
         Left            =   120
         TabIndex        =   124
         Top             =   5340
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Calle"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   10
         Left            =   120
         TabIndex        =   123
         Top             =   3900
         Width           =   735
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Num. Int."
         Height          =   255
         Index           =   9
         Left            =   120
         TabIndex        =   122
         Top             =   4620
         Width           =   1035
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Num. Int."
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   120
         Top             =   1680
         Width           =   1035
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Calle"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   119
         Top             =   960
         Width           =   735
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Ciudad o Población"
         Height          =   375
         Index           =   4
         Left            =   120
         TabIndex        =   118
         Top             =   2400
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "País"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   7
         Left            =   4440
         TabIndex        =   117
         Top             =   1680
         Width           =   615
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Colonia:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   116
         Top             =   2040
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Código Postal"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   8
         Left            =   4440
         TabIndex        =   115
         Top             =   2040
         Width           =   1215
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Deleg. o Mpio."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   5
         Left            =   4440
         TabIndex        =   114
         Top             =   960
         Width           =   1275
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Estado"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   6
         Left            =   4440
         TabIndex        =   113
         Top             =   1320
         Width           =   615
      End
      Begin VB.Label Label1 
         BackColor       =   &H00E0E0E0&
         Caption         =   "Num. Ext."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   112
         Top             =   1320
         Width           =   1155
      End
      Begin VB.Image Image4 
         Height          =   5085
         Left            =   -74880
         Picture         =   "DatosEmpresa.frx":1F996
         Stretch         =   -1  'True
         Top             =   360
         Width           =   8865
      End
      Begin VB.Image Image2 
         Height          =   5085
         Left            =   -74880
         Picture         =   "DatosEmpresa.frx":2B9018
         Stretch         =   -1  'True
         Top             =   360
         Width           =   8865
      End
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   1125
      Left            =   120
      Stretch         =   -1  'True
      Top             =   240
      Width           =   1935
   End
End
Attribute VB_Name = "DatosEmpresa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : DatosEmpresa
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 29/09/2010
' Fechas Actualización :
' Proposito ---------- : Permite capturar información de la empresa que se utilizará para la emisión de los CFD's (comprobantes
'                        fiscales digitales Digitales); ademas permite configurar los certificados .CER, llaves privadas .KEY
'                        y los rangos de folios que provee el SAT.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados en DATOS DE LA EMPRESA y DOMICILIOS:
'     Tablas            : TEmpresas
'     Stored Procedures : ActualizarEmpresa, BuscarEmpresa
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados en CERTIFICADOS:
'     Tablas            : TCertificados
'     Stored Procedures : AgregarCertificado, EliminarCertificado, ActualizarCertificado, ListadoCertificados,
'                         BuscarDescripCertificado, BuscarCertificado, BuscarLlaveCertificado
'
'**************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados en FOLIOS FISCALES:
'     Tablas            : TFoliosCFD, TTipoDocumentos, TCertificados
'     Stored Procedures : ListadoFoliosCFD, EliminarFolio, AgregarFolio, ActualizarFolio, ComboCertificados,
'                         ComboTipoDocumentos, BuscarAutorizacionFolios, BuscarRangoFolios
'
'**************************************************************************************************************************

Option Explicit

Dim usersesion          As New Procesos

Dim mi_conexion         As ADODB.Connection

Dim mi_recordset        As ADODB.Recordset

Dim Query               As String

Dim mi_comando          As Command

Dim Error               As Boolean

Dim registro            As Integer

Dim xConta              As Integer

Dim xMsjValidacion      As String

Dim XEmpresaId          As Integer

Dim vAgregarCertificado As Boolean 'Verifica si la accion es de agregar o no un certificado

Dim vAgregarFolio       As Boolean 'Verifica si la accion es de agregar o no un rango de folios fiscales

Dim vCertificadoId      As Integer

Dim vTipoDocumentoId    As Integer

Private Sub Boton_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index

        Case 0, 7, 10 'Grabar
            TituloMensajeError = "Guardando Registro"
            GuardarEmpresa Index

            If Index = 0 Then 'Guardar Certificado
                GuardarCertificado
            ElseIf Index = 10 Then 'Guardar Rango de Folios Fiscales
                GuardarFolio
            End If

        Case 1, 11 'Modificar
            TituloMensajeError = "Modificar Registro"
            
            If Index = 1 Then 'Modificar Certificado
                ModificarCertificado
            ElseIf Index = 11 Then 'Modificar Rango de folios
                ModificarFolio
            End If

        Case 2, 13 'Nuevo
            TituloMensajeError = "Nuevo Registro"
            
            If Index = 2 Then 'Nuevo Certificado
                NuevoCertificado
            ElseIf Index = 13 Then 'Nuevo Rango de Folios Fiscales
                NuevoFolio
            End If

        Case 3, 14 'Eliminar
            TituloMensajeError = "Eliminar Registro"
            
            If Index = 3 Then 'Eliminar Certificado
                EliminarCertificado
            ElseIf Index = 14 Then 'Eliminar Folio
                EliminarFolio
            End If

        Case 4, 12 'Cancelar
            TituloMensajeError = "Cancelar accción"
            
            CancelarAccion Index

        Case 5, 9 'Refresh
            TituloMensajeError = "Actualizar Lista de certificados"
            
            RefreshListado Index

        Case 6, 8, 15 'Salir
            TituloMensajeError = "Cerrando ventana"
            Unload Me
    End Select

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
End Sub

Private Sub Boton1_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vRutaArchivo   As String

    Dim vNombreArchivo As String
    
    Select Case Index

        Case 0 'Abre una ventana de dialogo para buscar el logotipo de la empresa
            TituloMensajeError = "Búsqueda del logotipo de la empresa"

            With Imagen
                .Filter = "Imagenes en formato ( *.JPG / *.BMP / *.GIF )|*.JPG;*.BMP;*.GIF|"
                .FilterIndex = 1
                .Flags = cdlOFNHideReadOnly
                .ShowOpen
     
                If Len(Trim(.FileName)) > 0 Then
                    If buscar_archivo(.FileName) Then
                        Image1.Picture = LoadPicture(.FileName)
                        T1(3).Text = .FileName
                    End If
                End If

            End With

        Case 1 'Abre una ventana de dialogo para buscar un certificado digital
            TituloMensajeError = "Búsqueda del certificado digital"

            With Imagen
                .Filter = "Certificados Digitales ( *.CER )|*.CER|"
                .FilterIndex = 1
                .Flags = cdlOFNHideReadOnly
                .ShowOpen
     
                If Len(Trim(.FileName)) > 0 Then
                    If buscar_archivo(.FileName) Then
                        T4(1).Text = .FileName
                        vRutaArchivo = ExtraerDelPath(.FileName, Ruta)
                        vNombreArchivo = ExtraerDelPath(.FileName, Archivo)
                        
                        'Verifica si el certificado (.CER) a expirado
                        
                        If ExpiraCertificado(vRutaArchivo, vNombreArchivo) Then
                            MsgBox "El certificado seleccionado ha EXPIRADO" & Chr(10) & Chr(10) & SintaxisRuta(vRutaArchivo) & Chr(10) & vNombreArchivo & Chr(10) & Chr(10) & "Vigencia Desde " & ObtenerInfoCertificado(vRutaArchivo, vNombreArchivo, VigenciaDesde) & Chr(10) & "Vigencia Hasta " & ObtenerInfoCertificado(vRutaArchivo, vNombreArchivo, VigenciaHasta), Box_Exclamacion, "Verificación de expiración del certificado"
                            T4(1).Text = ""
                            T4(1).SetFocus

                            Exit Sub

                        Else
                            T4(2).Text = ObtenerInfoCertificado(vRutaArchivo, vNombreArchivo, VigenciaDesde)
                            T4(3).Text = Format(ObtenerInfoCertificado(vRutaArchivo, vNombreArchivo, VigenciaDesde), "dd/mm/yyyy")

                            T4(4).Text = ObtenerInfoCertificado(vRutaArchivo, vNombreArchivo, VigenciaHasta)
                            T4(5).Text = Format(ObtenerInfoCertificado(vRutaArchivo, vNombreArchivo, VigenciaHasta), "dd/mm/yyyy")
    
                            T4(6).Text = ObtenerInfoCertificado(vRutaArchivo, vNombreArchivo, NumeroCertificado)
                            T4(7).Text = ObtenerInfoCertificado(vRutaArchivo, vNombreArchivo, SerieCertificado)
                        End If
                        
                    End If
                End If

            End With

        Case 2 'Abre una ventana de dialogo para buscar una llave privada
            TituloMensajeError = "Búsqueda de la llave privada"

            With Imagen
                .Filter = "Llaves Privadas ( *.KEY )|*.KEY|"
                .FilterIndex = 1
                .Flags = cdlOFNHideReadOnly
                .ShowOpen
     
                If Len(Trim(.FileName)) > 0 Then
                    If buscar_archivo(.FileName) Then
                        T5(0).Text = .FileName
                    End If
                End If

            End With

    End Select

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
End Sub

Private Sub Check1_Click(Index As Integer)

    Select Case Index
  
        Case 0
            'Permite Aplicar la misma información del "Domicilio Fiscal" para "Lugar de Expedición"
            
            Controles3 IIf(Check1(Index).value = 0, True, False) 'Controles tab "Lugar de Expedición"
            
            If Check1(Index).value = 1 Then

                For xConta = T2.LBound To T2.UBound
                    T3(xConta).Text = Trim(T2(xConta).Text)
                Next

            End If

    End Select

End Sub

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Certificado
        vCertificadoId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    ElseIf Index = 1 Then 'Tipo de documento
        vTipoDocumentoId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub SSTab1_Click(PreviousTab As Integer)

    Select Case SSTab1.Tab
  
        Case 0 'Ficha "Domicilios"

            If T2(0).Enabled Then
                T2(0).SetFocus
            End If

        Case 1 'Ficha "Certificados"

            If T4(0).Enabled Then
                T4(0).SetFocus
            End If

        Case 2 'Ficha "Folios Fiscales SAT"

            If T6(0).Enabled Then
                T6(0).SetFocus
            End If

    End Select

End Sub

Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T1_LostFocus(Index As Integer)

    With T1(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With
  
    T1(Index).Text = Trim(T1(Index).Text)
  
    If Index = 3 Then
        If buscar_archivo(T1(3).Text) Then
            Image1.Picture = LoadPicture(T1(3).Text)
        Else
            Image1.Picture = LoadPicture()
        End If
    End If

End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 2
                    T1(Index + 1).SetFocus

                Case 3

                    If (SSTab1.Tab = 0) And (T2(0).Enabled) Then
                        T2(0).SetFocus
                    ElseIf (SSTab1.Tab = 1) And (Not T4(0).Enabled) Then
                        T1(0).SetFocus
                    ElseIf (SSTab1.Tab = 1) And (T4(0).Enabled) Then
                        T4(0).SetFocus
                    ElseIf (SSTab1.Tab = 2) And (Not T6(0).Enabled) Then
                        T1(0).SetFocus
                    ElseIf (SSTab1.Tab = 2) And (T6(0).Enabled) Then
                        T6(0).SetFocus
                    End If

            End Select

        Case Else
            KeyAscii = Asc(Chr(KeyAscii))
    End Select

End Sub

Private Sub T2_GotFocus(Index As Integer)

    With T2(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T2_LostFocus(Index As Integer)

    With T2(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With
  
    T2(Index).Text = Trim(T2(Index).Text)
  
    If Check1(0).value = 1 Then
        T3(Index).Text = T2(Index).Text
    End If

End Sub

Private Sub T2_KeyPress(Index As Integer, KeyAscii As Integer)
    '"Domicilio Fiscal"
  
    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 7
                    T2(Index + 1).SetFocus

                Case 8

                    If T3(0).Enabled Then
                        T3(0).SetFocus
                    Else
                        T1(0).SetFocus
                    End If

            End Select

        Case Else

            Select Case Index

                Case 8

                    If KeyAscii <> 8 Then 'delimita que caracteres se podran escribir
                        If InStr("0123456789", Chr(KeyAscii)) = 0 Then 'Solo admite números
                            KeyAscii = 0
                        End If
                    End If

                Case Else
                    KeyAscii = Asc(Chr(KeyAscii)) 'admite los demas caracteres
            End Select
    End Select

End Sub

Private Sub T3_GotFocus(Index As Integer)

    With T3(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T3_LostFocus(Index As Integer)

    With T3(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With
  
    T3(Index).Text = Trim(T3(Index).Text)
End Sub

Private Sub T3_KeyPress(Index As Integer, KeyAscii As Integer)
    '"Lugar de Expedicion"
  
    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 7
                    T3(Index + 1).SetFocus

                Case 8
                    T1(0).SetFocus
            End Select

        Case Else

            Select Case Index

                Case 8

                    If KeyAscii <> 8 Then 'delimita que caracteres se podran escribir
                        If InStr("0123456789", Chr(KeyAscii)) = 0 Then 'Solo admite números
                            KeyAscii = 0
                        End If
                    End If

                Case Else
                    KeyAscii = Asc(Chr(KeyAscii)) 'admite los demas caracteres
            End Select
    End Select

End Sub

Private Sub T4_GotFocus(Index As Integer)

    With T4(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T4_LostFocus(Index As Integer)

    With T4(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With
  
    T4(Index).Text = Trim(T4(Index).Text)
End Sub

Private Sub T4_KeyPress(Index As Integer, KeyAscii As Integer)
    '"Certificado"
  
    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 0
                    T4(Index + 1).SetFocus

                Case 1
                    T4(8).SetFocus

                Case 8
                    T5(0).SetFocus
            End Select

        Case Else

            Select Case Index

                Case 8

                    If KeyAscii <> 8 Then 'delimita que caracteres se podran escribir
                        If InStr("0123456789", Chr(KeyAscii)) = 0 Then 'Solo admite números
                            KeyAscii = 0
                        End If
                    End If

                Case Else
                    KeyAscii = Asc(Chr(KeyAscii)) 'admite los demas caracteres
            End Select
    End Select

End Sub

Private Sub T5_GotFocus(Index As Integer)

    With T5(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T5_LostFocus(Index As Integer)

    With T5(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With
  
    T5(Index).Text = Trim(T5(Index).Text)
End Sub

Private Sub T5_KeyPress(Index As Integer, KeyAscii As Integer)
    '"Llave Privada"
  
    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 0
                    T5(Index + 1).SetFocus

                Case 1
                    T1(0).SetFocus
            End Select

        Case Else
            KeyAscii = Asc(Chr(KeyAscii)) 'admite los demas caracteres
    End Select

End Sub

Private Sub T6_GotFocus(Index As Integer)

    With T6(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T6_LostFocus(Index As Integer)

    With T6(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With
  
    T6(Index).Text = Trim(T6(Index).Text)
End Sub

Private Sub T6_KeyPress(Index As Integer, KeyAscii As Integer)
    '"Folios Fiscales"
  
    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 3
                    T6(Index + 1).SetFocus

                Case 4
                    T6(6).SetFocus

                Case 6 To 7
                    T6(Index + 1).SetFocus

                Case 8
                    T1(0).SetFocus
            End Select

        Case Else

            Select Case Index

                Case 0, 1, 3, 4, 9

                    If KeyAscii <> 8 Then 'si es diferente a backspace
                        If InStr("0123456789", Chr(KeyAscii)) = 0 Then 'Solo admite números
                            KeyAscii = 0
                        End If
                    End If

                Case Else
                    KeyAscii = Asc(Chr(KeyAscii)) 'admite los demas caracteres
            End Select
    End Select

End Sub

Private Sub TDBGrid1_Click(Index As Integer)

    If Index = 0 Then 'Certificados

        With Adodc(0)

            If Not .Recordset.EOF Then
                ConfigLineaVerticalGrid Index
                Controles4 False
                Boton(0).Enabled = False 'Guardar
                Boton(1).Enabled = True 'Modificar
                Boton(2).Enabled = True 'Nuevo
                Boton(3).Enabled = True 'Eliminar
                Boton(4).Enabled = False 'Cancelar
                Boton(5).Enabled = True 'Refresh
                Boton(6).Enabled = True 'Salir
            Else
                InicializaCamposCertificado
                Controles4 False
                Boton(0).Enabled = False 'Guardar
                Boton(1).Enabled = False 'Modificar
                Boton(2).Enabled = True 'Nuevo
                Boton(3).Enabled = False 'Eliminar
                Boton(4).Enabled = False 'Cancelar
                Boton(5).Enabled = True 'Refresh
                Boton(6).Enabled = True 'Salir
            End If

        End With

    ElseIf Index = 1 Then 'Folios fiscales

        With Adodc(1)

            If Not .Recordset.EOF Then
                ConfigLineaVerticalGrid Index
                Controles5 False
                Boton(10).Enabled = False 'Guardar
                Boton(11).Enabled = True 'Modificar
                Boton(13).Enabled = True 'Nuevo
                Boton(14).Enabled = True 'Eliminar
                Boton(12).Enabled = False 'Cancelar
                Boton(9).Enabled = True 'Refresh
                Boton(15).Enabled = True 'Salir
            Else
                vCertificadoId = 0
                vTipoDocumentoId = 0
                InicializaCamposFolio
                Controles5 False
                Boton(10).Enabled = False 'Guardar
                Boton(11).Enabled = False 'Modificar
                Boton(13).Enabled = True 'Nuevo
                Boton(14).Enabled = False 'Eliminar
                Boton(12).Enabled = False 'Cancelar
                Boton(9).Enabled = True 'Refresh
                Boton(15).Enabled = True 'Salir
            End If

        End With

    End If

End Sub

Private Sub TDBGrid1_DblClick(Index As Integer)

    If Index = 0 Then 'Grid con los CERTIFICADOS
        If Not Adodc(0).Recordset.EOF Then
            Boton_Click 1 'Modificar Certificado
        End If

    ElseIf Index = 1 Then 'Grid con los FOLIOS FISCALES

        If Not Adodc(1).Recordset.EOF Then
            Boton_Click 11 'Modificar Rango de folios
        End If
    End If

End Sub

Private Sub TDBGrid1_KeyPress(Index As Integer, KeyAscii As Integer)

    If Index = 0 Then 'Grid con los CERTIFICADOS
        If KeyAscii = 13 Then
            If Not Adodc(0).Recordset.EOF Then
                Boton_Click 1 'Modificar Certificado
            End If
        End If

    ElseIf Index = 1 Then 'Grid con los FOLIOS FISCALES

        If KeyAscii = 13 Then
            If Not Adodc(1).Recordset.EOF Then
                Boton_Click 11 'Modificar Rango de folios
            End If
        End If
    End If

End Sub

Private Sub TDBGrid1_RowColChange(Index As Integer, _
                                  LastRow As Variant, _
                                  ByVal LastCol As Integer)

    If Index = 0 Then 'Ficha CERTIFICADOS

        With Adodc(0)

            If Not .Recordset.EOF Then
                SSTab1.TabEnabled(2) = True 'Ficha "Folos Fiscales SAT"
                Controles4 False

                'Información de la zona de certificado

                T4(0).Text = .Recordset.Fields("Descripcion")
                T4(1).Text = .Recordset.Fields("RutaCertificado")
                T4(2).Text = .Recordset.Fields("DesdeTexto")
                T4(3).Text = Format(.Recordset.Fields("Desde"), "dd/mm/yyyy")
                T4(4).Text = .Recordset.Fields("HastaTexto")
                T4(5).Text = Format(.Recordset.Fields("Hasta"), "dd/mm/yyyy")
                T4(6).Text = .Recordset.Fields("NumCertificado")
                T4(7).Text = .Recordset.Fields("SerieCertificado")
                T4(8).Text = .Recordset.Fields("AvisoVencimiento")
                Check1(1).value = IIf(.Recordset.Fields("Activo") = "S", "1", "0")

                'Información de la zona de Llave Privada

                T5(0).Text = .Recordset.Fields("RutaLlavePrivada")
                T5(1).Text = .Recordset.Fields("Clave")
            Else
                SSTab1.TabEnabled(2) = False 'Ficha "Folos Fiscales SAT"
                InicializaCamposCertificado
                Controles4 False
                Boton(0).Enabled = False 'Guardar
                Boton(1).Enabled = False 'Modificar
                Boton(2).Enabled = True 'Nuevo
                Boton(3).Enabled = False 'Eliminar
                Boton(4).Enabled = False 'Cancelar
                Boton(5).Enabled = True 'Refresh
                Boton(6).Enabled = True 'Salir
            End If

        End With

    ElseIf Index = 1 Then 'Ficha FOLIOS FISCALES

        With Adodc(1)

            If Not .Recordset.EOF Then
                Controles5 False

                'Información de la zona de rango de folios

                Combo1(0).Text = .Recordset.Fields("DescripCer")
                Combo1(1).Text = .Recordset.Fields("DescripTipoDocto")
                vCertificadoId = .Recordset.Fields("CertificadoId")
                vTipoDocumentoId = .Recordset.Fields("TipoDocumentoId")
                T6(0).Text = .Recordset.Fields("NumAprobacion")
                T6(1).Text = .Recordset.Fields("AnoAprobacion")
                T6(2).Text = .Recordset.Fields("Serie")
                T6(3).Text = .Recordset.Fields("Desde")
                T6(4).Text = .Recordset.Fields("Hasta")
                T6(5).Text = .Recordset.Fields("UltimoFolioUtilizado")
                T6(6).Text = .Recordset.Fields("RutaXML")
                T6(7).Text = .Recordset.Fields("RutaPDF")
                T6(8).Text = .Recordset.Fields("AvisoFolios")
                Check1(2).value = IIf(.Recordset.Fields("Activo") = "S", "1", "0")

            Else
                vCertificadoId = 0
                vTipoDocumentoId = 0
                InicializaCamposFolio
                Controles5 False
                Boton(10).Enabled = False 'Guardar
                Boton(11).Enabled = False 'Modificar
                Boton(13).Enabled = True 'Nuevo
                Boton(14).Enabled = False 'Eliminar
                Boton(12).Enabled = False 'Cancelar
                Boton(9).Enabled = True 'Refresh
                Boton(15).Enabled = True 'Salir
            End If

        End With

    End If

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    ValoresIniciales 'Inicialización de variables
    ConfigGrid 0 'grid certificados
    ConfigGrid 1 'grid folios fiscales
    Controles1 True 'Controles Principales
    Controles2 True 'Controles "Domicilio fiscal"
    Controles3 True 'Controles "Lugar de Expedición"
    Controles4 False 'Controles tab "Certificados"
    Controles5 False 'Controles tab "Folios Fiscales"
    CargarInformacionInicial
    SSTab1.Tab = 0
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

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
  
    Set DatosEmpresa = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub GuardarEmpresa(xIndice As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCamposEmpresa Then

        Exit Sub

    End If
    
    xQuery = "Execute ActualizarEmpresa "
    xQuery = xQuery & "" & XEmpresaId & ","
    xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
    xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
    xQuery = xQuery & "'" & Trim(T1(3).Text) & "',"
    xQuery = xQuery & "'" & Trim(T1(4).Text) & "',"
    xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
    xQuery = xQuery & "'" & Trim(T2(0).Text) & "',"
    xQuery = xQuery & "'" & Trim(T2(1).Text) & "',"
    xQuery = xQuery & "'" & Trim(T2(2).Text) & "',"
    xQuery = xQuery & "'" & Trim(T2(3).Text) & "',"
    xQuery = xQuery & "'" & Trim(T2(4).Text) & "',"
    xQuery = xQuery & "'" & Trim(T2(5).Text) & "',"
    xQuery = xQuery & "'" & Trim(T2(6).Text) & "',"
    xQuery = xQuery & "'" & Trim(T2(7).Text) & "',"
    xQuery = xQuery & "'" & Trim(T2(8).Text) & "',"
    xQuery = xQuery & "'" & IIf(Check1(0).value = 1, "S", "N") & "',"
    xQuery = xQuery & "'" & Trim(T3(0).Text) & "',"
    xQuery = xQuery & "'" & Trim(T3(1).Text) & "',"
    xQuery = xQuery & "'" & Trim(T3(2).Text) & "',"
    xQuery = xQuery & "'" & Trim(T3(3).Text) & "',"
    xQuery = xQuery & "'" & Trim(T3(4).Text) & "',"
    xQuery = xQuery & "'" & Trim(T3(5).Text) & "',"
    xQuery = xQuery & "'" & Trim(T3(6).Text) & "',"
    xQuery = xQuery & "'" & Trim(T3(7).Text) & "',"
    xQuery = xQuery & "'" & Trim(T3(8).Text) & "',"
    xQuery = xQuery & "'S',"
    xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "'"
            
    'Actualiza los datos de la empresa seleccionada
            
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If xIndice = 7 And registro > 0 Then
        MsgBox "Los datos de la empresa se han actualizado", Box_Informacion
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Sub NuevoCertificado()
    vAgregarCertificado = True
    Controles4 True
    InicializaCamposCertificado
    Boton(0).Enabled = True 'Guardar Certificado
    Boton(1).Enabled = False 'Modificar Certificado
    Boton(2).Enabled = True 'Nuevo Certificado
    Boton(3).Enabled = False 'Eliminar Certificado
    Boton(4).Enabled = True 'Cancelar
    Boton(5).Enabled = True 'Refresh
    Boton(6).Enabled = True 'Salir
    Check1(1).value = 1
    T4(8).Text = "5"
    T4(0).SetFocus
End Sub

Private Sub NuevoFolio()
    vAgregarFolio = True
    Controles5 True
    InicializaCamposFolio
    LlenaCombo1 0, XEmpresaId 'Certificados
    LlenaCombo1 1 'Tipo de Documentos
    Boton(10).Enabled = True 'Guardar Certificado
    Boton(11).Enabled = False 'Modificar Certificado
    Boton(13).Enabled = True 'Nuevo Certificado
    Boton(14).Enabled = False 'Eliminar Certificado
    Boton(12).Enabled = True 'Cancelar
    Boton(9).Enabled = True 'Refresh
    Boton(15).Enabled = True 'Salir
    Check1(2).value = 1
    Combo1(0).Text = "Sin Definir" 'Certificado
    Combo1(1).Text = "Sin Definir" 'Tipo de documento
    T6(5).Text = "0"
    T6(8).Text = "10"
    T6(0).SetFocus
End Sub

Private Sub ModificarCertificado()
    vAgregarCertificado = False
    Controles4 True
    Boton(0).Enabled = True 'Guardar Certificado
    Boton(1).Enabled = False 'Modificar Certificado
    Boton(2).Enabled = True 'Nuevo Certificado
    Boton(3).Enabled = True 'Eliminar Certificado
    Boton(4).Enabled = True 'Cancelar
    Boton(5).Enabled = True 'Refresh
    Boton(6).Enabled = True 'Salir
    T4(0).SetFocus
End Sub

Private Sub ModificarFolio()

    Dim vCadenaTemp As String

    Dim vValorTempo As Integer
    
    vAgregarFolio = False
    Controles5 True
    
    vCadenaTemp = Combo1(0).Text
    vValorTempo = vCertificadoId
    LlenaCombo1 0, XEmpresaId 'Certificados
    Combo1(0).Text = vCadenaTemp
    vCertificadoId = vValorTempo
    
    vCadenaTemp = Combo1(1).Text
    vValorTempo = vTipoDocumentoId
    LlenaCombo1 1 'Tipo de Documentos
    Combo1(1).Text = vCadenaTemp
    vTipoDocumentoId = vValorTempo
    
    Boton(10).Enabled = True 'Guardar Certificado
    Boton(11).Enabled = False 'Modificar Certificado
    Boton(13).Enabled = True 'Nuevo Certificado
    Boton(14).Enabled = True 'Eliminar Certificado
    Boton(12).Enabled = True 'Cancelar
    Boton(9).Enabled = True 'Refresh
    Boton(15).Enabled = True 'Salir
    T6(0).SetFocus
End Sub

Private Sub GuardarCertificado()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCamposCertificado Then

        Exit Sub

    End If

    If vAgregarCertificado Then 'Agrega un certificado
        xQuery = "Execute AgregarCertificado "
        xQuery = xQuery & "" & XEmpresaId & ","
        xQuery = xQuery & "'" & Trim(T4(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(2).Text) & "',"
        xQuery = xQuery & "'" & Format(Trim(T4(3).Text), "yyyymmdd") & "',"
        xQuery = xQuery & "'" & Trim(T4(4).Text) & "',"
        xQuery = xQuery & "'" & Format(Trim(T4(5).Text), "yyyymmdd") & "',"
        xQuery = xQuery & "'" & Trim(T4(6).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(7).Text) & "',"
        xQuery = xQuery & "" & Trim(T4(8).Text) & ","
        xQuery = xQuery & "'" & IIf(Check1(1).value = 1, "S", "N") & "',"
        xQuery = xQuery & "'" & Trim(T5(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T5(1).Text) & "',"
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "'"
            
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        If registro > 0 Then
            MsgBox "Se ha agregado el certificado", Box_Informacion
        End If

    Else 'Modifica un certificado
        xQuery = "Execute ActualizarCertificado "
        xQuery = xQuery & "" & Adodc(0).Recordset.Fields("CertificadoId") & ","
        xQuery = xQuery & "" & XEmpresaId & ","
        xQuery = xQuery & "'" & Trim(T4(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(2).Text) & "',"
        xQuery = xQuery & "'" & Format(Trim(T4(3).Text), "yyyymmdd") & "',"
        xQuery = xQuery & "'" & Trim(T4(4).Text) & "',"
        xQuery = xQuery & "'" & Format(Trim(T4(5).Text), "yyyymmdd") & "',"
        xQuery = xQuery & "'" & Trim(T4(6).Text) & "',"
        xQuery = xQuery & "'" & Trim(T4(7).Text) & "',"
        xQuery = xQuery & "" & Trim(T4(8).Text) & ","
        xQuery = xQuery & "'" & IIf(Check1(1).value = 1, "S", "N") & "',"
        xQuery = xQuery & "'" & Trim(T5(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T5(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "'"
            
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
        If registro > 0 Then
            MsgBox "El certificado se ha actualizado", Box_Informacion
        End If
    End If
                
    'Verifica si hay certificados en la tabla
    
    With Adodc(0)
        .Refresh

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 0
            Controles4 False
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = True 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = True 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
            .Recordset.MoveLast
        Else
            InicializaCamposCertificado
            Controles4 False
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = False 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = False 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
        End If

    End With
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Sub GuardarFolio()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCamposFolio Then

        Exit Sub

    End If

    If vAgregarFolio Then 'Agrega un rango de folios fiscales
        xQuery = "Execute AgregarFolio "
        xQuery = xQuery & "" & XEmpresaId & ","
        xQuery = xQuery & "" & vCertificadoId & ","
        xQuery = xQuery & "" & vTipoDocumentoId & ","
        xQuery = xQuery & "" & Trim(T6(0).Text) & ","
        xQuery = xQuery & "" & Trim(T6(1).Text) & ","
        xQuery = xQuery & "'" & Trim(T6(2).Text) & "',"
        xQuery = xQuery & "'" & Trim(T6(3).Text) & "',"
        xQuery = xQuery & "'" & Trim(T6(4).Text) & "',"
        xQuery = xQuery & "" & Trim(T6(5).Text) & ","
        xQuery = xQuery & "'" & IIf(Check1(2).value = 1, "S", "N") & "',"
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "',"
        xQuery = xQuery & "'" & Trim(T6(6).Text) & "',"
        xQuery = xQuery & "'" & Trim(T6(7).Text) & "',"
        xQuery = xQuery & "" & Trim(T6(8).Text) & ""
            
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        If registro > 0 Then
            MsgBox "Se ha agregado el rango de folios fiscales", Box_Informacion
        End If

    Else 'Modifica un rango de folios fiscales
        xQuery = "Execute ActualizarFolio "
        xQuery = xQuery & "" & Adodc(1).Recordset.Fields("FolioCFDId") & ","
        xQuery = xQuery & "" & XEmpresaId & ","
        xQuery = xQuery & "" & vCertificadoId & ","
        xQuery = xQuery & "" & vTipoDocumentoId & ","
        xQuery = xQuery & "" & Trim(T6(0).Text) & ","
        xQuery = xQuery & "" & Trim(T6(1).Text) & ","
        xQuery = xQuery & "'" & Trim(T6(2).Text) & "',"
        xQuery = xQuery & "'" & Trim(T6(3).Text) & "',"
        xQuery = xQuery & "'" & Trim(T6(4).Text) & "',"
        xQuery = xQuery & "'" & IIf(Check1(2).value = 1, "S", "N") & "',"
        xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "',"
        xQuery = xQuery & "'" & Trim(T6(6).Text) & "',"
        xQuery = xQuery & "'" & Trim(T6(7).Text) & "',"
        xQuery = xQuery & "" & Trim(T6(8).Text) & ""
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
        If registro > 0 Then
            MsgBox "El rango de folios fiscales se ha actualizado", Box_Informacion
        End If
    End If
                
    'Verifica si hay folios fiscales en la tabla
    
    With Adodc(1)
        .Refresh

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 1
            Controles5 False
            Boton(10).Enabled = False 'Guardar
            Boton(11).Enabled = True 'Modificar
            Boton(13).Enabled = True 'Nuevo
            Boton(14).Enabled = True 'Eliminar
            Boton(12).Enabled = False 'Cancelar
            Boton(9).Enabled = True 'Refresh
            Boton(15).Enabled = True 'Salir
            .Recordset.MoveLast
        Else
            vCertificadoId = 0
            vTipoDocumentoId = 0
            InicializaCamposFolio
            Controles5 False
            Boton(10).Enabled = False 'Guardar
            Boton(11).Enabled = False 'Modificar
            Boton(13).Enabled = True 'Nuevo
            Boton(14).Enabled = False 'Eliminar
            Boton(12).Enabled = False 'Cancelar
            Boton(9).Enabled = True 'Refresh
            Boton(15).Enabled = True 'Salir
        End If

    End With
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Sub EliminarCertificado()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    If MsgBox("¿ Esta seguro(a) de eliminar el certificado ?", Box_Pregunta) = vbNo Then

        Exit Sub

    End If
    
    xQuery = "Execute EliminarCertificado "
    xQuery = xQuery & "" & Adodc(0).Recordset.Fields("CertificadoId") & ","
    xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "'"
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha eliminado el certificado", Box_Informacion
    End If
                
    With Adodc(0)
        .Refresh

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 0
            Controles4 False
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = True 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = True 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
        Else
            InicializaCamposCertificado
            Controles4 False
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = False 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = False 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
        End If

    End With
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Sub EliminarFolio()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    If MsgBox("¿ Esta seguro(a) de eliminar el rango de folios ?", Box_Pregunta) = vbNo Then

        Exit Sub

    End If
    
    xQuery = "Execute EliminarFolio "
    xQuery = xQuery & "" & Adodc(1).Recordset.Fields("FolioCFDId") & ","
    xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "'"
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha eliminado el rango de folios", Box_Informacion
    End If
                
    With Adodc(1)
        .Refresh

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 1
            Controles5 False
            Boton(10).Enabled = False 'Guardar
            Boton(11).Enabled = True 'Modificar
            Boton(13).Enabled = True 'Nuevo
            Boton(14).Enabled = True 'Eliminar
            Boton(12).Enabled = False 'Cancelar
            Boton(9).Enabled = True 'Refresh
            Boton(15).Enabled = True 'Salir
        Else
            vCertificadoId = 0
            vTipoDocumentoId = 0
            InicializaCamposFolio
            Controles5 False
            Boton(10).Enabled = False 'Guardar
            Boton(11).Enabled = False 'Modificar
            Boton(13).Enabled = True 'Nuevo
            Boton(14).Enabled = False 'Eliminar
            Boton(12).Enabled = False 'Cancelar
            Boton(9).Enabled = True 'Refresh
            Boton(15).Enabled = True 'Salir
        End If

    End With
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Function BuscarDescripCertificado(vDescrip As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute BuscarDescripCertificado '" & Trim(vDescrip) & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        BuscarDescripCertificado = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda Descripción del Certificado"
    Err.Clear
    BuscarDescripCertificado = False
End Function

Private Function BuscarCertificado(vCertificado As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute BuscarCertificado '" & Trim(vCertificado) & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        BuscarCertificado = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda Certificado"
    Err.Clear
    BuscarCertificado = False
End Function

Private Function BuscarLlaveCertificado(vLlave As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute BuscarLlaveCertificado '" & Trim(vLlave) & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        BuscarLlaveCertificado = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda Llave Privada"
    Err.Clear
    BuscarLlaveCertificado = False
End Function

Private Function BuscarAutorizacionFolios(vNoAprobacion As Double, _
                                          vAnoAprobacion As Integer, _
                                          vSerie As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute BuscarAutorizacionFolios " & vNoAprobacion & "," & vAnoAprobacion & ",'" & Trim(vSerie) & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        BuscarAutorizacionFolios = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda Autorización Folios Fiscales"
    Err.Clear
    BuscarAutorizacionFolios = False
End Function

Private Function BuscarRangoFolios(vNoAprobacion As Double, _
                                   vAnoAprobacion As Integer, _
                                   vSerie As String, _
                                   vDesde As String, _
                                   vHasta As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute BuscarRangoFolios " & vNoAprobacion & "," & vAnoAprobacion & ",'" & Trim(vSerie) & "','" & vDesde & "','" & vHasta & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        BuscarRangoFolios = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda Rango de Folios Fiscales"
    Err.Clear
    BuscarRangoFolios = False
End Function

Private Sub RefreshListado(pIndice As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If pIndice = 5 Then
        Adodc(0).Refresh
    ElseIf pIndice = 9 Then
        Adodc(1).Refresh
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Actualizacion Listado"
    Err.Clear
End Sub

Private Sub CancelarAccion(pIndice As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If pIndice = 4 Then
        TDBGrid1_RowColChange 0, 0, 0
        TDBGrid1_Click 0
    ElseIf pIndice = 12 Then
        TDBGrid1_RowColChange 1, 0, 0
        TDBGrid1_Click 1
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Cancelación de acción"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    TituloMensajeError = ""
    XEmpresaId = 0
    vAgregarCertificado = False
    vAgregarFolio = False
    vCertificadoId = 0
    vTipoDocumentoId = 0
End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    'Controles Principales
  
    Boton1(0).Enabled = Activar

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
    Next

End Sub

Private Sub Controles2(Optional Activar As Boolean = True)
    'Controles "Domicilio fiscal"
    
    Check1(0).Enabled = Activar

    For xConta = T2.LBound To T2.UBound
        T2(xConta).Enabled = Activar
    Next

End Sub

Private Sub Controles3(Optional Activar As Boolean = True)
    'Controles "Lugar de Expedición"
    
    For xConta = T3.LBound To T3.UBound
        T3(xConta).Enabled = Activar
        T3(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T3(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

End Sub

Private Sub Controles4(Optional Activar As Boolean = True)
    'Controles tab "Certificados"

    Boton1(1).Enabled = Activar 'Búsqueda del archivo .CER
    Boton1(2).Enabled = Activar 'Búsqueda del archivo .KEY
    Check1(1).Enabled = Activar 'Para indicar si el registro es activo o no
  
    For xConta = T4.LBound To T4.UBound 'Informacion del certificado

        If (xConta = 0) Or (xConta = 1) Or (xConta = 8) Then
            T4(xConta).Enabled = Activar
            T4(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
            T4(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
        Else
            T4(xConta).Enabled = False
            T4(xConta).BackColor = CampoInactivo
            T4(xConta).ForeColor = CampoInactivoLetra
        End If

    Next

    For xConta = T5.LBound To T5.UBound 'Informacion de la llave privada

        If (xConta = 0) Or (xConta = 1) Then
            T5(xConta).Enabled = Activar
            T5(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
            T5(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
        Else
            T5(xConta).Enabled = False
            T5(xConta).BackColor = CampoInactivo
            T5(xConta).ForeColor = CampoInactivoLetra
        End If

    Next

End Sub

Private Sub Controles5(Optional Activar As Boolean = True)
    'Controles tab "Folios Fiscales"
 
    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Enabled = Activar
    Next

    Check1(2).Enabled = Activar 'Para indicar si el registro es activo o no
  
    For xConta = T6.LBound To T6.UBound 'Informacion del rango de folios fiscales

        If (xConta = 5) Then 'Este campo siempre esta desactivado
            T6(xConta).Enabled = False
            T6(xConta).BackColor = CampoInactivo
            T6(xConta).ForeColor = CampoInactivoLetra
        Else
            T6(xConta).Enabled = Activar
            T6(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
            T6(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
        End If

    Next

End Sub

Private Sub CargarInformacionInicial()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    XEmpresaId = 1
    
    'Busca los datos de la empresa seleccionada y llena el formulario con ellos.
    
    Error = False
    Call usersesion.Consulta("Execute BuscarEmpresa " & XEmpresaId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            T1(0).Text = .Fields("RazonSocial")
            T1(1).Text = .Fields("NombreComercial")
            T1(2).Text = .Fields("RFC")
            T1(3).Text = .Fields("Logotipo")
            T1(4).Text = .Fields("RegimenFiscal")
      
            If buscar_archivo(T1(3).Text) Then
                Image1.Picture = LoadPicture(T1(3).Text)
            Else
                Image1.Picture = LoadPicture()
            End If
      
            'Domicilio Fiscal
      
            T2(0).Text = .Fields("DFCalle")
            T2(1).Text = .Fields("DFNumExt")
            T2(2).Text = .Fields("DFNumInt")
            T2(3).Text = .Fields("DFColonia")
            T2(4).Text = .Fields("DFLocalidad")
            T2(5).Text = .Fields("DFDelMpio")
            T2(6).Text = .Fields("DFEStado")
            T2(7).Text = .Fields("DFPais")
            T2(8).Text = .Fields("DFCodigoPostal")
            Check1(0).value = IIf(.Fields("DomiciliosIguales").value = "S", "1", "0")
      
            'Lugar de Expedición
      
            T3(0).Text = .Fields("DECalle")
            T3(1).Text = .Fields("DENumExt")
            T3(2).Text = .Fields("DENumInt")
            T3(3).Text = .Fields("DEColonia")
            T3(4).Text = .Fields("DELocalidad")
            T3(5).Text = .Fields("DEDelMpio")
            T3(6).Text = .Fields("DEEStado")
            T3(7).Text = .Fields("DEPais")
            T3(8).Text = .Fields("DECodigoPostal")

        End If

    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Busca los Certificados que esten asociados con la empresa seleccionada.
    
    With Adodc(0)
        .ConnectionString = Cad_Conexion_DB
        .RecordSource = "Execute ListadoCertificados " & XEmpresaId
        Set TDBGrid1(0).DataSource = Adodc(0)

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 0
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = True 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = True 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
        Else
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = False 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = False 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
        End If

    End With

    'Busca los folios fiscales que esten asociados con la empresa seleccionada.
    
    With Adodc(1)
        .ConnectionString = Cad_Conexion_DB
        .RecordSource = "Execute ListadoFoliosCFD " & XEmpresaId
        Set TDBGrid1(1).DataSource = Adodc(1)

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 1
            Boton(10).Enabled = False 'Guardar
            Boton(11).Enabled = True 'Modificar
            Boton(13).Enabled = True 'Nuevo
            Boton(14).Enabled = True 'Eliminar
            Boton(12).Enabled = False 'Cancelar
            Boton(9).Enabled = True 'Refresh
            Boton(15).Enabled = True 'Salir
        Else
            Boton(10).Enabled = False 'Guardar
            Boton(11).Enabled = False 'Modificar
            Boton(13).Enabled = True 'Nuevo
            Boton(14).Enabled = False 'Eliminar
            Boton(12).Enabled = False 'Cancelar
            Boton(9).Enabled = True 'Refresh
            Boton(15).Enabled = True 'Salir
        End If

    End With
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

Private Function ValidaCamposEmpresa() As Boolean
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    If Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida: Razón Social"
        T1_GotFocus 0
        T1(0).SetFocus
    ElseIf Len(Trim(T1(2).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida: R.F.C."
        T1_GotFocus 2
        T1(2).SetFocus
    ElseIf Not buscar_archivo(Trim(T1(3).Text)) Then
        xMsjValidacion = "No se Encuentra el logotipo en la carpeta definida"
        Image1.Picture = LoadPicture()
        T1_GotFocus 3
        T1(3).SetFocus
    ElseIf Len(Trim(T1(4).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida: Régimen Fiscal"
        T1_GotFocus 4
        T1(4).SetFocus
        
        'Valida la información del "Domicilio Fiscal"
    
    ElseIf Len(Trim(T2(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Domicilio Fiscal: Calle"
        SSTab1.Tab = 0
        T2_GotFocus 0
        T2(0).SetFocus
    ElseIf Len(Trim(T2(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Domicilio Fiscal: Número Exterior"
        SSTab1.Tab = 0
        T2_GotFocus 1
        T2(1).SetFocus
    ElseIf Len(Trim(T2(3).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Domicilio Fiscal: Colonia"
        SSTab1.Tab = 0
        T2_GotFocus 3
        T2(3).SetFocus
    ElseIf Len(Trim(T2(5).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Domicilio Fiscal: Delegación / Municipio"
        SSTab1.Tab = 0
        T2_GotFocus 5
        T2(5).SetFocus
    ElseIf Len(Trim(T2(6).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Domicilio Fiscal: Estado"
        SSTab1.Tab = 0
        T2_GotFocus 6
        T2(6).SetFocus
    ElseIf Len(Trim(T2(7).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Domicilio Fiscal: País"
        SSTab1.Tab = 0
        T2_GotFocus 7
        T2(7).SetFocus
    ElseIf Len(Trim(T2(8).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Domicilio Fiscal: Código Postal"
        SSTab1.Tab = 0
        T2_GotFocus 8
        T2(8).SetFocus
    
        'Valida la información del "Lugar de Expedición"
    
    ElseIf Len(Trim(T3(0).Text)) <= 0 Then

        If Check1(0).value = 0 Then
            xMsjValidacion = "Información Requerida en Lugar de Expedición: Calle"
            SSTab1.Tab = 0
            T3_GotFocus 0
            T3(0).SetFocus
        End If

    ElseIf Len(Trim(T3(1).Text)) <= 0 Then

        If Check1(0).value = 0 Then
            xMsjValidacion = "Información Requerida en Lugar de Expedición: Número Exterior"
            SSTab1.Tab = 0
            T3_GotFocus 1
            T3(1).SetFocus
        End If

    ElseIf Len(Trim(T3(3).Text)) <= 0 Then

        If Check1(0).value = 0 Then
            xMsjValidacion = "Información Requerida en Lugar de Expedición: Colonia"
            SSTab1.Tab = 0
            T3_GotFocus 3
            T3(3).SetFocus
        End If

    ElseIf Len(Trim(T3(5).Text)) <= 0 Then

        If Check1(0).value = 0 Then
            xMsjValidacion = "Información Requerida en Lugar de Expedición: Delegación / Municipio"
            SSTab1.Tab = 0
            T3_GotFocus 5
            T3(5).SetFocus
        End If

    ElseIf Len(Trim(T3(6).Text)) <= 0 Then

        If Check1(0).value = 0 Then
            xMsjValidacion = "Información Requerida en Lugar de Expedición: Estado"
            SSTab1.Tab = 0
            T3_GotFocus 6
            T3(6).SetFocus
        End If

    ElseIf Len(Trim(T3(7).Text)) <= 0 Then

        If Check1(0).value = 0 Then
            xMsjValidacion = "Información Requerida en Lugar de Expedición: País"
            SSTab1.Tab = 0
            T3_GotFocus 7
            T3(7).SetFocus
        End If

    ElseIf Len(Trim(T3(8).Text)) <= 0 Then

        If Check1(0).value = 0 Then
            xMsjValidacion = "Información Requerida en Lugar de Expedición: Código Postal"
            SSTab1.Tab = 0
            T3_GotFocus 8
            T3(8).SetFocus
        End If
    
    End If
    
    If xMsjValidacion = "" Then
        ValidaCamposEmpresa = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCamposEmpresa = False
    End If

End Function

Private Function ValidaCamposCertificado() As Boolean
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    If Len(Trim(T4(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Certificados: " & Chr(10) & Chr(10) & "Descripción del Certificado"
        SSTab1.Tab = 1
        T4_GotFocus 0
        T4(0).SetFocus
    ElseIf Len(Trim(T4(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Certificados: " & Chr(10) & Chr(10) & "Ruta del Certificado"
        SSTab1.Tab = 1
        T4_GotFocus 1
        T4(1).SetFocus
    ElseIf Not buscar_archivo(T4(1).Text) Then
        xMsjValidacion = "Información Requerida en Certificados: " & Chr(10) & Chr(10) & "No existe el certificado digital en la ruta señalada"
        SSTab1.Tab = 1
        T4_GotFocus 1
        T4(1).SetFocus
    ElseIf Len(Trim(T4(8).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Certificados: " & Chr(10) & Chr(10) & "Día(s) de aviso en el vencimiento del certificado"
        SSTab1.Tab = 1
        T4_GotFocus 8
        T4(8).SetFocus
    
    ElseIf Len(Trim(T5(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Certificados: " & Chr(10) & Chr(10) & "Ruta Llave Privada"
        SSTab1.Tab = 1
        T5_GotFocus 0
        T5(0).SetFocus
    ElseIf Not buscar_archivo(T5(0).Text) Then
        xMsjValidacion = "Información Requerida en Certificados: " & Chr(10) & Chr(10) & "No existe la llave privada en la ruta señalada"
        SSTab1.Tab = 1
        T5_GotFocus 0
        T5(0).SetFocus
    ElseIf Len(Trim(T5(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Certificados: " & Chr(10) & Chr(10) & "Contraseña de la llave privada"
        SSTab1.Tab = 1
        T5_GotFocus 1
        T5(1).SetFocus
    
        'Evita la duplicidad de un registro por medio de su descripción
    ElseIf (vAgregarCertificado = True) And (BuscarDescripCertificado(T4(0).Text)) Then
        xMsjValidacion = "Información Requerida en Certificados: " & Chr(10) & Chr(10) & "La descripción del certificado ya existe"
        SSTab1.Tab = 1
        T4_GotFocus 0
        T4(0).SetFocus
        'Evita la duplicidad de un registro por medio de su ruta del certificado (.CER)
    ElseIf (vAgregarCertificado = True) And (BuscarCertificado(T4(1).Text)) Then
        xMsjValidacion = "Información Requerida en Certificados: " & Chr(10) & Chr(10) & "El Certificado ya esta vinculado con otro registro"
        SSTab1.Tab = 1
        T4_GotFocus 1
        T4(1).SetFocus
        'Evita la duplicidad de un registro por medio de su ruta de la llave privada (.KEY)
    ElseIf (vAgregarCertificado = True) And (BuscarLlaveCertificado(T5(0).Text)) Then
        xMsjValidacion = "Información Requerida en Certificados: " & Chr(10) & Chr(10) & "La Llave privada ya esta vinculada con otro registro"
        SSTab1.Tab = 1
        T5_GotFocus 0
        T5(0).SetFocus
    End If
    
    If xMsjValidacion = "" Then
        ValidaCamposCertificado = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCamposCertificado = False
    End If

End Function

Private Function ValidaCamposFolio() As Boolean
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    If Len(Trim(T6(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "No. Aprobación"
        SSTab1.Tab = 2
        T6_GotFocus 0
        T6(0).SetFocus
    ElseIf Len(Trim(T6(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "Año Aprobación"
        SSTab1.Tab = 2
        T6_GotFocus 1
        T6(1).SetFocus
    ElseIf (Val(T6(1).Text) < 2010) Or (Val(T6(1).Text) > 2015) Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "Año Aprobación no válido"
        SSTab1.Tab = 2
        T6_GotFocus 1
        T6(1).SetFocus
        '    ElseIf Len(Trim(T6(2).Text)) <= 0 Then
        '        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "Serie"
        '        SSTab1.Tab = 2
        '        T6_GotFocus 2
        '        T6(2).SetFocus
    ElseIf Len(Trim(T6(3).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "Desde el Folio"
        SSTab1.Tab = 2
        T6_GotFocus 3
        T6(3).SetFocus
    ElseIf Len(Trim(T6(4).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "Hasta el Folio"
        SSTab1.Tab = 2
        T6_GotFocus 4
        T6(4).SetFocus
    ElseIf Len(Trim(T6(6).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "Ruta destino XML"
        SSTab1.Tab = 2
        T6_GotFocus 6
        T6(6).SetFocus
    ElseIf Len(Trim(T6(7).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "Ruta destino PDF"
        SSTab1.Tab = 2
        T6_GotFocus 7
        T6(7).SetFocus
    ElseIf Len(Trim(T6(8).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "Porcentaje de folios disponibles"
        SSTab1.Tab = 2
        T6_GotFocus 8
        T6(8).SetFocus
    
    ElseIf (Len(Trim(Combo1(0).Text)) <= 0) Or (LCase(Trim(Combo1(0).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "Certificado"
        SSTab1.Tab = 2
        Combo1(0).SetFocus
    ElseIf (Len(Trim(Combo1(1).Text)) <= 0) Or (LCase(Trim(Combo1(1).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "Tipo Documento"
        SSTab1.Tab = 2
        Combo1(1).SetFocus
    
        'Evita la duplicidad de un registro
    
    ElseIf (vAgregarCertificado = True) And (BuscarAutorizacionFolios(T6(0).Text, T6(1).Text, T6(2).Text)) Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "La autorización de folios ya existe en otro registro"
        SSTab1.Tab = 2
        T6_GotFocus 0
        T6(0).SetFocus
    ElseIf (vAgregarCertificado = True) And (BuscarRangoFolios(T6(0).Text, T6(1).Text, T6(2).Text, T6(3).Text, T6(4).Text)) Then
        xMsjValidacion = "Información Requerida en Folios Fiscales: " & Chr(10) & Chr(10) & "El Rango de folios ya existe en otro registro"
        SSTab1.Tab = 2
        T6_GotFocus 0
        T6(0).SetFocus
    End If
    
    If xMsjValidacion = "" Then
        ValidaCamposFolio = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCamposFolio = False
    End If

End Function

Private Sub ConfigGrid(xIndice As Integer)
    
    With TDBGrid1(xIndice) 'Configuración para todos los grids que se encuentren en este formulario
        .AllowAddNew = False
        .AllowArrows = True
        .AllowDelete = False
        .AllowUpdate = False
        .AllowColMove = False
        .AllowColSelect = False
        .AllowRowSelect = False
        .AllowRowSizing = False
        .BackColor = &HFFFFFF
        .BorderStyle = dbgFixedSingle
        .DataView = dbgNormalView
        .DeadAreaBackColor = &HDAC5AD
        .DirectionAfterEnter = dbgMoveNone
        .EditBackColor = &HC0FFFF
        .EditForeColor = &H0&
        .FooterBackColor = &HDAC5AD
        .FooterForeColor = &H0&
        .ForeColor = &H0&
        .HeadBackColor = &HDAC5AD
        .HeadForeColor = &H0&
        .HeadLines = 1
        .InactiveBackColor = &HE0E0E0
        .InactiveForeColor = &H0&
        .InsertMode = True
        .MultiSelect = dbgMultiSelectNone
        .SelectedBackColor = &HDAC5AD
        .SelectedForeColor = &H0&
        .TabAcrossSplits = False
        .TabAction = dbgGridNavigation
        .TabStop = True
        .SelectedStyle.BackColor = &HC0FFFF
        .SelectedStyle.ForeColor = &H0&
        
        'esta dos líneas sirven para cambiar el pautado en el grid
        
        .AlternatingRowStyle = False
        .EvenRowStyle.BackColor = &HFFC0C0 'Azul Claro
        .EvenRowStyle.ForeColor = &H0& 'Negro
        
        'configura la linea horizontal que aparece para el registro activo
        
        .Splits(0).MarqueeStyle = dbgHighlightRow
        .HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        .HighlightRowStyle.ForeColor = &H0& 'Negro
        
        'Configura el tipo y color de la líneas horizontales de separacion de registros
        
        .RowDividerColor = &HDAC5AD 'azul fuerte
        .RowDividerStyle = dbgLightGrayLine
        
        .FilterBar = False
    End With

    '**********************************************************************************************************
    
    Select Case xIndice 'Configura los splits que se utilizaran en el grid
    
        Case 0, 1

            With TDBGrid1(xIndice)
                'Crea el objeto Split
            
                Dim s As TrueOleDBGrid70.Split

                Set s = .Splits.Add(0)
        
                'Oculta todas las columnas

                Dim c    As TrueOleDBGrid70.Column

                Dim Cols As TrueOleDBGrid70.Columns

                Set Cols = .Splits(0).Columns

                For Each c In Cols

                    c.Visible = False
                Next c

                If xIndice = 0 Then 'Certificados

                    For xConta = 0 To 3
                        Cols(xConta).Visible = True
                    Next

                ElseIf xIndice = 1 Then 'Folios Fiscales

                    For xConta = 0 To 5
                        Cols(xConta).Visible = True
                    Next

                End If

                'Configura el split 0, inmoviliza las columnas y no permite su redimension

                .Splits(0).SizeMode = dbgNumberOfColumns

                If xIndice = 0 Then 'Certificados
                    .Splits(0).Size = 4
                ElseIf xIndice = 1 Then 'Folios Fiscales
                    .Splits(0).Size = 6
                End If

                .Splits(0).AllowSizing = False

                'Establece que columnas no serán visibles en el split secundario
        
                Set Cols = .Splits(1).Columns

                If xIndice = 0 Then 'Certificados

                    For xConta = 0 To 3
                        Cols(xConta).Visible = False
                    Next

                ElseIf xIndice = 1 Then 'Folios Fiscales

                    For xConta = 0 To 5
                        Cols(xConta).Visible = False
                    Next

                End If

                'Configura el icono de seleccion de registros
                .Splits(0).RecordSelectors = True
                .Splits(0).RecordSelectorStyle.BackColor = &HDAC5AD 'rojo
                .Splits(0).RecordSelectorStyle.ForeColor = &HFF& 'negro
                .Splits(0).RecordSelectorWidth = 300
                .Splits(1).RecordSelectors = False
            End With
    
    End Select
    
    '**********************************************************************************************************
    
    If xIndice = 0 Then 'Listado de Certificados ligados con la empresa seleccionada

        With TDBGrid1(xIndice)

            For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
                .Columns(xConta).AllowSizing = False
            Next

        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(0) 'Campo "Activo"
            .Caption = "Activo": .HeadAlignment = dbgCenter
            .DataField = "Activo": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 600: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(1) 'Campo "Descripcion"
            .Caption = "Descripción": .HeadAlignment = dbgCenter
            .DataField = "Descripcion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2500: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(2) 'Campo "Desde"
            .Caption = "Vigencia Desde": .HeadAlignment = dbgCenter
            .DataField = "Desde": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = "Short Date"
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(3) 'Campo "Hasta"
            .Caption = "Vigencia Hasta": .HeadAlignment = dbgCenter
            .DataField = "Hasta": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = "Short Date"
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(4) 'Campo "AvisoVencimiento"
            .Caption = "Días de Aviso": .HeadAlignment = dbgCenter
            .DataField = "AvisoVencimiento": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1200: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(5) 'Campo "CreadoPor"
            .Caption = "Creado Por": .HeadAlignment = dbgCenter
            .DataField = "CreadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(6) 'Campo "FechaCreacion"
            .Caption = "Fecha Creación": .HeadAlignment = dbgCenter
            .DataField = "FechaCreacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(7) 'Campo "ModificadoPor"
            .Caption = "Modificado Por": .HeadAlignment = dbgCenter
            .DataField = "ModificadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(8) 'Campo "FechaModificacion"
            .Caption = "Fecha Modificación": .HeadAlignment = dbgCenter
            .DataField = "FechaModificacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With

    ElseIf xIndice = 1 Then 'Listado de folios fiscales ligados con la empresa seleccionada

        With TDBGrid1(xIndice)

            For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
                .Columns(xConta).AllowSizing = False
            Next

        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(0) 'Campo "Activo"
            .Caption = "Activo": .HeadAlignment = dbgCenter
            .DataField = "Activo": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 600: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(1) 'Campo "DescripTipoDocto"
            .Caption = "Tipo Documento": .HeadAlignment = dbgCenter
            .DataField = "DescripTipoDocto": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1900: .NumberFormat = ""
        End With
    
        With TDBGrid1(xIndice).Splits(0).Columns(2) 'Campo "Serie"
            .Caption = "Serie": .HeadAlignment = dbgCenter
            .DataField = "Serie": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1000: .NumberFormat = ""
        End With
    
        With TDBGrid1(xIndice).Splits(0).Columns(3) 'Campo "Desde"
            .Caption = "Desde el Folio": .HeadAlignment = dbgCenter
            .DataField = "Desde": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(4) 'Campo "Hasta"
            .Caption = "Hasta el Folio": .HeadAlignment = dbgCenter
            .DataField = "Hasta": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With
    
        With TDBGrid1(xIndice).Splits(0).Columns(5) 'Campo "NumAprobacion"
            .Caption = "Núm. Aprobación": .HeadAlignment = dbgCenter
            .DataField = "NumAprobacion": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1500: .NumberFormat = ""
        End With
    
        With TDBGrid1(xIndice).Splits(1).Columns(6) 'Campo "AnoAprobacion"
            .Caption = "Año Aprobación": .HeadAlignment = dbgCenter
            .DataField = "AnoAprobacion": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1500: .NumberFormat = ""
        End With
    
        With TDBGrid1(xIndice).Splits(1).Columns(7) 'Campo "UltimoFolioUtilizado"
            .Caption = "Último Folio": .HeadAlignment = dbgCenter
            .DataField = "UltimoFolioUtilizado": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With
        
        With TDBGrid1(xIndice).Splits(1).Columns(8) 'Campo "CreadoPor"
            .Caption = "Creado Por": .HeadAlignment = dbgCenter
            .DataField = "CreadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(9) 'Campo "FechaCreacion"
            .Caption = "Fecha Creación": .HeadAlignment = dbgCenter
            .DataField = "FechaCreacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(10) 'Campo "ModificadoPor"
            .Caption = "Modificado Por": .HeadAlignment = dbgCenter
            .DataField = "ModificadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(11) 'Campo "FechaModificacion"
            .Caption = "Fecha Modificación": .HeadAlignment = dbgCenter
            .DataField = "FechaModificacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With

    End If
    
    '**********************************************************************************************************
    
End Sub

Private Sub ConfigLineaVerticalGrid(pIndice As Integer)
    'Establece el color de la linea vertical de seleccion del grid
    
    If Adodc(pIndice).Recordset.RecordCount > 1 Then
        TDBGrid1(pIndice).HighlightRowStyle.BackColor = &H80FF80 'Verde
        TDBGrid1(pIndice).HighlightRowStyle.ForeColor = &H0& 'Negro
    Else
        TDBGrid1(pIndice).HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        TDBGrid1(pIndice).HighlightRowStyle.ForeColor = &H0& 'Negro
    End If

End Sub

Private Sub InicializaCamposCertificado()
    Check1(1).value = 0
    
    For xConta = T4.LBound To T4.UBound
        T4(xConta).Text = ""
    Next

    For xConta = T5.LBound To T5.UBound
        T5(xConta).Text = ""
    Next

End Sub

Private Sub InicializaCamposFolio()

    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Text = ""
    Next
    
    Check1(2).value = 0
    
    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Text = ""
    Next
    
    For xConta = T6.LBound To T6.UBound
        T6(xConta).Text = ""
    Next

End Sub

Private Sub LlenaCombo1(pIndice As Integer, Optional pEmpresa As Integer = 0)
  
    If pIndice = 0 Then 'Certificado
        vCertificadoId = 0
        xQuery = "Execute ComboCertificados " & pEmpresa
    ElseIf pIndice = 1 Then 'Tipo documento
        vTipoDocumentoId = 0
        xQuery = "Execute ComboTipoDocumentos "
    End If
  
    With Combo1(pIndice)
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        If Not mi_recordset.EOF Then
            .AddItem "Sin Definir"
            .ItemData(.NewIndex) = 0
        
            Do While Not mi_recordset.EOF

                If Trim$(mi_recordset.Fields("CampoDescrip")) <> "Sin Definir" Then
                    .AddItem Trim$(mi_recordset.Fields("CampoDescrip"))
                    .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")
                End If

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    
    End With

End Sub

