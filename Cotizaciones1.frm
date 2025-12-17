VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form Cotizaciones1 
   BackColor       =   &H00E0E0E0&
   Caption         =   "1"
   ClientHeight    =   8550
   ClientLeft      =   1335
   ClientTop       =   1410
   ClientWidth     =   11880
   Icon            =   "Cotizaciones1.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.TextBox txtEspe2 
      BackColor       =   &H00E0D3C5&
      Height          =   525
      Left            =   2160
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   156
      Top             =   7260
      Width           =   3855
   End
   Begin VB.TextBox txtTitulo 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2760
      TabIndex        =   155
      Top             =   420
      Width           =   2175
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H80000011&
      Height          =   735
      Left            =   -720
      TabIndex        =   103
      Top             =   7800
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.CommandButton cmdBusquedaClientes 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Busqueda Avanzada"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   120
      MouseIcon       =   "Cotizaciones1.frx":0CCA
      MousePointer    =   99  'Custom
      Picture         =   "Cotizaciones1.frx":0FD4
      Style           =   1  'Graphical
      TabIndex        =   29
      Top             =   6360
      Width           =   735
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "Cotizaciones1.frx":12DE
      MousePointer    =   99  'Custom
      Picture         =   "Cotizaciones1.frx":15E8
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Agregar un Registro"
      Top             =   1320
      Width           =   735
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "Cotizaciones1.frx":1A82
      MousePointer    =   99  'Custom
      Picture         =   "Cotizaciones1.frx":1D8C
      Style           =   1  'Graphical
      TabIndex        =   27
      ToolTipText     =   "Salir de la Ventana"
      Top             =   7200
      Width           =   735
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "Cotizaciones1.frx":2096
      MousePointer    =   99  'Custom
      Picture         =   "Cotizaciones1.frx":23A0
      Style           =   1  'Graphical
      TabIndex        =   26
      ToolTipText     =   "Buscar un Registro"
      Top             =   3840
      Width           =   735
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "Cotizaciones1.frx":28E3
      MousePointer    =   99  'Custom
      Picture         =   "Cotizaciones1.frx":2BED
      Style           =   1  'Graphical
      TabIndex        =   25
      ToolTipText     =   "Guardar un Registro"
      Top             =   2160
      Width           =   735
   End
   Begin VB.CommandButton CmdCalcula 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Calcula"
      Height          =   735
      Left            =   120
      MouseIcon       =   "Cotizaciones1.frx":30B4
      MousePointer    =   99  'Custom
      Picture         =   "Cotizaciones1.frx":33BE
      Style           =   1  'Graphical
      TabIndex        =   24
      ToolTipText     =   "Salir de la Ventana"
      Top             =   4680
      Width           =   735
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "Cotizaciones1.frx":36C8
      MousePointer    =   99  'Custom
      Picture         =   "Cotizaciones1.frx":39D2
      Style           =   1  'Graphical
      TabIndex        =   23
      ToolTipText     =   "Modificar el Registro"
      Top             =   3000
      Width           =   735
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "Cotizaciones1.frx":3E27
      MousePointer    =   99  'Custom
      Picture         =   "Cotizaciones1.frx":4131
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Eliminar un Registro"
      Top             =   5520
      Width           =   735
   End
   Begin VB.TextBox Text16 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   6960
      TabIndex        =   21
      Top             =   7380
      Width           =   975
   End
   Begin VB.TextBox Text18 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   10680
      TabIndex        =   20
      Top             =   7380
      Width           =   1095
   End
   Begin VB.TextBox Text17 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   8400
      TabIndex        =   19
      Top             =   7380
      Width           =   855
   End
   Begin VB.TextBox Text2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   10680
      TabIndex        =   18
      Top             =   120
      Width           =   1095
   End
   Begin VB.TextBox Text8 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   10080
      TabIndex        =   17
      Top             =   120
      Width           =   495
   End
   Begin VB.CheckBox Check8 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Anticipo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   8760
      TabIndex        =   16
      Top             =   120
      Width           =   1215
   End
   Begin VB.CheckBox Check9 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Cotizacion sin Detalle"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   5040
      TabIndex        =   15
      Top             =   120
      Width           =   1335
   End
   Begin VB.CheckBox Check7 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Especiales"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   8160
      TabIndex        =   14
      Top             =   900
      Width           =   1335
   End
   Begin VB.TextBox text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   3360
      TabIndex        =   13
      Top             =   120
      Width           =   1575
   End
   Begin VB.ComboBox combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      ItemData        =   "Cotizaciones1.frx":459D
      Left            =   1680
      List            =   "Cotizaciones1.frx":459F
      TabIndex        =   12
      Text            =   "combo1"
      Top             =   780
      Width           =   3495
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Locales"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   6000
      TabIndex        =   11
      Top             =   660
      Width           =   1215
   End
   Begin VB.CheckBox Check2 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Foraneos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   6000
      TabIndex        =   10
      Top             =   900
      Width           =   1215
   End
   Begin VB.CheckBox Check3 
      BackColor       =   &H00E0D3C5&
      Caption         =   "%"
      Height          =   255
      Left            =   9600
      TabIndex        =   9
      Top             =   600
      Width           =   735
   End
   Begin VB.CheckBox Check4 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Monto"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   10560
      TabIndex        =   8
      Top             =   600
      Width           =   1215
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   9600
      TabIndex        =   7
      Top             =   840
      Width           =   735
   End
   Begin VB.TextBox Text4 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   10560
      TabIndex        =   6
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox Text5 
      BackColor       =   &H00E0D3C5&
      Height          =   525
      Left            =   2280
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   5
      Top             =   1140
      Width           =   7215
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
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   8160
      TabIndex        =   4
      Top             =   660
      Width           =   1335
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
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   8160
      TabIndex        =   3
      Top             =   420
      Width           =   1335
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   240
      Picture         =   "Cotizaciones1.frx":45A1
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   2
      Top             =   3120
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   240
      Picture         =   "Cotizaciones1.frx":4AE4
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   1
      Top             =   1440
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   240
      Picture         =   "Cotizaciones1.frx":4F7E
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   0
      Top             =   2280
      Visible         =   0   'False
      Width           =   540
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   255
      Left            =   7080
      TabIndex        =   30
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   14734277
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   -2147483637
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   172752897
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5535
      Left            =   960
      TabIndex        =   31
      Top             =   1680
      Width           =   10815
      _ExtentX        =   19076
      _ExtentY        =   9763
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "Cotizaciones1.frx":5288
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Check36"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Check35"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Check34"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Check33"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Check32"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Check31"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "Check30"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Check29"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Text21"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "Text20"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Text6"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Combo3"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Text7"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Check10"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Check18"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Check17"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Check16"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "Check15"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Check14"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "Check13"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "Check12"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "Check11"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "Check19"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "Check20"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "Check21"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).Control(29)=   "Check22"
      Tab(0).Control(29).Enabled=   0   'False
      Tab(0).Control(30)=   "Check23"
      Tab(0).Control(30).Enabled=   0   'False
      Tab(0).Control(31)=   "Check24"
      Tab(0).Control(31).Enabled=   0   'False
      Tab(0).Control(32)=   "Check25"
      Tab(0).Control(32).Enabled=   0   'False
      Tab(0).Control(33)=   "Check26"
      Tab(0).Control(33).Enabled=   0   'False
      Tab(0).Control(34)=   "Check27"
      Tab(0).Control(34).Enabled=   0   'False
      Tab(0).Control(35)=   "Check28"
      Tab(0).Control(35).Enabled=   0   'False
      Tab(0).Control(36)=   "Combo2"
      Tab(0).Control(36).Enabled=   0   'False
      Tab(0).Control(37)=   "Check37"
      Tab(0).Control(37).Enabled=   0   'False
      Tab(0).Control(38)=   "Check38"
      Tab(0).Control(38).Enabled=   0   'False
      Tab(0).Control(39)=   "Check39"
      Tab(0).Control(39).Enabled=   0   'False
      Tab(0).Control(40)=   "Check40"
      Tab(0).Control(40).Enabled=   0   'False
      Tab(0).Control(41)=   "Check41"
      Tab(0).Control(41).Enabled=   0   'False
      Tab(0).Control(42)=   "Check42"
      Tab(0).Control(42).Enabled=   0   'False
      Tab(0).Control(43)=   "Check43"
      Tab(0).Control(43).Enabled=   0   'False
      Tab(0).Control(44)=   "Check44"
      Tab(0).Control(44).Enabled=   0   'False
      Tab(0).Control(45)=   "Check45"
      Tab(0).Control(45).Enabled=   0   'False
      Tab(0).Control(46)=   "Check46"
      Tab(0).Control(46).Enabled=   0   'False
      Tab(0).Control(47)=   "Check47"
      Tab(0).Control(47).Enabled=   0   'False
      Tab(0).Control(48)=   "Check48"
      Tab(0).Control(48).Enabled=   0   'False
      Tab(0).Control(49)=   "Check49"
      Tab(0).Control(49).Enabled=   0   'False
      Tab(0).Control(50)=   "Check50"
      Tab(0).Control(50).Enabled=   0   'False
      Tab(0).Control(51)=   "Check51"
      Tab(0).Control(51).Enabled=   0   'False
      Tab(0).Control(52)=   "Check52"
      Tab(0).Control(52).Enabled=   0   'False
      Tab(0).Control(53)=   "Check53"
      Tab(0).Control(53).Enabled=   0   'False
      Tab(0).Control(54)=   "Check54"
      Tab(0).Control(54).Enabled=   0   'False
      Tab(0).Control(55)=   "Check55"
      Tab(0).Control(55).Enabled=   0   'False
      Tab(0).Control(56)=   "Check56"
      Tab(0).Control(56).Enabled=   0   'False
      Tab(0).Control(57)=   "Check57"
      Tab(0).Control(57).Enabled=   0   'False
      Tab(0).Control(58)=   "Check58"
      Tab(0).Control(58).Enabled=   0   'False
      Tab(0).Control(59)=   "Check59"
      Tab(0).Control(59).Enabled=   0   'False
      Tab(0).Control(60)=   "Check60"
      Tab(0).Control(60).Enabled=   0   'False
      Tab(0).ControlCount=   61
      Begin VB.CheckBox Check60 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7680
         TabIndex        =   177
         Top             =   4920
         Width           =   255
      End
      Begin VB.CheckBox Check59 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7680
         TabIndex        =   176
         Top             =   4680
         Width           =   255
      End
      Begin VB.CheckBox Check58 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7680
         TabIndex        =   175
         Top             =   4440
         Width           =   255
      End
      Begin VB.CheckBox Check57 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7680
         TabIndex        =   174
         Top             =   4200
         Width           =   255
      End
      Begin VB.CheckBox Check56 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   173
         Top             =   4920
         Width           =   255
      End
      Begin VB.CheckBox Check55 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   172
         Top             =   4680
         Width           =   255
      End
      Begin VB.CheckBox Check54 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   171
         Top             =   4440
         Width           =   255
      End
      Begin VB.CheckBox Check53 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   170
         Top             =   4200
         Width           =   255
      End
      Begin VB.CheckBox Check52 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7080
         TabIndex        =   169
         Top             =   1080
         Width           =   255
      End
      Begin VB.CheckBox Check51 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7080
         TabIndex        =   168
         Top             =   720
         Width           =   255
      End
      Begin VB.CheckBox Check50 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6720
         TabIndex        =   167
         Top             =   1440
         Width           =   255
      End
      Begin VB.CheckBox Check49 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6720
         TabIndex        =   166
         Top             =   1200
         Width           =   255
      End
      Begin VB.CheckBox Check48 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6720
         TabIndex        =   165
         Top             =   960
         Width           =   255
      End
      Begin VB.CheckBox Check47 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6720
         TabIndex        =   164
         Top             =   720
         Width           =   255
      End
      Begin VB.CheckBox Check46 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6360
         TabIndex        =   163
         Top             =   720
         Width           =   255
      End
      Begin VB.CheckBox Check45 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6000
         TabIndex        =   162
         Top             =   720
         Width           =   255
      End
      Begin VB.CheckBox Check44 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6000
         TabIndex        =   161
         Top             =   1080
         Width           =   255
      End
      Begin VB.CheckBox Check43 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6000
         TabIndex        =   160
         Top             =   1560
         Width           =   255
      End
      Begin VB.CheckBox Check42 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   5640
         TabIndex        =   159
         Top             =   1920
         Width           =   255
      End
      Begin VB.CheckBox Check41 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6720
         TabIndex        =   158
         Top             =   1800
         Width           =   255
      End
      Begin VB.CheckBox Check40 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   153
         Top             =   3120
         Width           =   255
      End
      Begin VB.CheckBox Check39 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   152
         Top             =   3360
         Width           =   255
      End
      Begin VB.CheckBox Check38 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   151
         Top             =   3600
         Width           =   255
      End
      Begin VB.CheckBox Check37 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   150
         Top             =   3840
         Width           =   255
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00B49A78&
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
         Left            =   1680
         TabIndex        =   98
         Text            =   "Combo2"
         Top             =   3120
         Width           =   1215
      End
      Begin VB.CheckBox Check28 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6000
         TabIndex        =   97
         Top             =   3240
         Width           =   255
      End
      Begin VB.CheckBox Check27 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   5640
         TabIndex        =   96
         Top             =   2400
         Width           =   255
      End
      Begin VB.CheckBox Check26 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   5640
         TabIndex        =   95
         Top             =   2640
         Width           =   255
      End
      Begin VB.CheckBox Check25 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   5640
         TabIndex        =   94
         Top             =   2880
         Width           =   255
      End
      Begin VB.CheckBox Check24 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6000
         TabIndex        =   93
         Top             =   1920
         Width           =   255
      End
      Begin VB.CheckBox Check23 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6000
         TabIndex        =   92
         Top             =   2160
         Width           =   255
      End
      Begin VB.CheckBox Check22 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6000
         TabIndex        =   91
         Top             =   2400
         Width           =   255
      End
      Begin VB.CheckBox Check21 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6000
         TabIndex        =   90
         Top             =   2640
         Width           =   255
      End
      Begin VB.CheckBox Check20 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6000
         TabIndex        =   89
         Top             =   2880
         Width           =   255
      End
      Begin VB.CheckBox Check19 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   5160
         TabIndex        =   88
         Top             =   3240
         Width           =   255
      End
      Begin VB.CheckBox Check11 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   4800
         TabIndex        =   87
         Top             =   2400
         Width           =   255
      End
      Begin VB.CheckBox Check12 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   4800
         TabIndex        =   86
         Top             =   2640
         Width           =   255
      End
      Begin VB.CheckBox Check13 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   4800
         TabIndex        =   85
         Top             =   2880
         Width           =   255
      End
      Begin VB.CheckBox Check14 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   5160
         TabIndex        =   84
         Top             =   1920
         Width           =   255
      End
      Begin VB.CheckBox Check15 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   5160
         TabIndex        =   83
         Top             =   2160
         Width           =   255
      End
      Begin VB.CheckBox Check16 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   5160
         TabIndex        =   82
         Top             =   2400
         Width           =   255
      End
      Begin VB.CheckBox Check17 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   5160
         TabIndex        =   81
         Top             =   2640
         Width           =   255
      End
      Begin VB.CheckBox Check18 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   5160
         TabIndex        =   80
         Top             =   2880
         Width           =   255
      End
      Begin VB.CheckBox Check10 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   4680
         TabIndex        =   79
         Top             =   3240
         Width           =   255
      End
      Begin VB.TextBox Text7 
         Alignment       =   2  'Center
         BackColor       =   &H00B49A78&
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
         Left            =   1680
         MultiLine       =   -1  'True
         TabIndex        =   78
         Top             =   1920
         Width           =   1335
      End
      Begin VB.ComboBox Combo3 
         BackColor       =   &H00B49A78&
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
         Left            =   1680
         TabIndex        =   77
         Top             =   1560
         Width           =   1095
      End
      Begin VB.TextBox Text6 
         Alignment       =   2  'Center
         BackColor       =   &H00B49A78&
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
         Left            =   1680
         TabIndex        =   76
         Top             =   840
         Width           =   855
      End
      Begin VB.TextBox Text20 
         Alignment       =   2  'Center
         BackColor       =   &H00B49A78&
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
         Left            =   1680
         TabIndex        =   75
         Top             =   2280
         Width           =   855
      End
      Begin VB.TextBox Text21 
         Alignment       =   2  'Center
         BackColor       =   &H00B49A78&
         Height          =   285
         Left            =   1680
         TabIndex        =   74
         Top             =   2640
         Width           =   975
      End
      Begin VB.CheckBox Check29 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6360
         TabIndex        =   73
         Top             =   2640
         Width           =   255
      End
      Begin VB.CheckBox Check30 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6360
         TabIndex        =   72
         Top             =   2400
         Width           =   255
      End
      Begin VB.CheckBox Check31 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6360
         TabIndex        =   71
         Top             =   2160
         Width           =   255
      End
      Begin VB.CheckBox Check32 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   6360
         TabIndex        =   70
         Top             =   1920
         Width           =   255
      End
      Begin VB.CheckBox Check33 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   69
         Top             =   2640
         Width           =   255
      End
      Begin VB.CheckBox Check34 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   68
         Top             =   2400
         Width           =   255
      End
      Begin VB.CheckBox Check35 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   67
         Top             =   2160
         Width           =   255
      End
      Begin VB.CheckBox Check36 
         BackColor       =   &H00E0E0E0&
         Height          =   255
         Left            =   7200
         TabIndex        =   66
         Top             =   1920
         Width           =   255
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   1575
         Left            =   8400
         TabIndex        =   32
         Top             =   2160
         Visible         =   0   'False
         Width           =   1935
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   1560
            TabIndex        =   65
            Top             =   1320
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label71 
            Caption         =   "Label71"
            Height          =   255
            Left            =   600
            TabIndex        =   64
            Top             =   3120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label70 
            Caption         =   "Label70"
            Height          =   255
            Left            =   0
            TabIndex        =   63
            Top             =   3120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label69 
            Caption         =   "Label69"
            Height          =   255
            Left            =   0
            TabIndex        =   62
            Top             =   2880
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label68 
            Caption         =   "Label68"
            Height          =   255
            Left            =   0
            TabIndex        =   61
            Top             =   2640
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   720
            TabIndex        =   60
            Top             =   4320
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label15 
            Alignment       =   2  'Center
            Caption         =   "Label15"
            Height          =   255
            Left            =   1560
            TabIndex        =   59
            Top             =   360
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   1560
            TabIndex        =   58
            Top             =   600
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   1560
            TabIndex        =   57
            Top             =   840
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label18 
            Alignment       =   2  'Center
            Caption         =   "Label18"
            Height          =   255
            Left            =   1560
            TabIndex        =   56
            Top             =   1080
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   0
            TabIndex        =   55
            Top             =   3360
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   840
            TabIndex        =   54
            Top             =   3360
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label43 
            Caption         =   "Label43"
            Height          =   255
            Left            =   3600
            TabIndex        =   53
            Top             =   1320
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Caption         =   "Label42"
            Height          =   255
            Left            =   3600
            TabIndex        =   52
            Top             =   1080
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label41 
            Caption         =   "Label41"
            Height          =   255
            Left            =   3600
            TabIndex        =   51
            Top             =   840
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label40 
            Caption         =   "Label40"
            Height          =   255
            Left            =   3600
            TabIndex        =   50
            Top             =   600
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label39 
            Caption         =   "Label39"
            Height          =   255
            Left            =   2880
            TabIndex        =   49
            Top             =   1320
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label38 
            Caption         =   "Label38"
            Height          =   255
            Left            =   2880
            TabIndex        =   48
            Top             =   1080
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label36 
            Caption         =   "Label36"
            Height          =   255
            Left            =   2880
            TabIndex        =   47
            Top             =   600
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label35 
            Caption         =   "Label35"
            Height          =   255
            Left            =   2880
            TabIndex        =   46
            Top             =   360
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   2880
            TabIndex        =   45
            Top             =   120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   120
            TabIndex        =   44
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   120
            TabIndex        =   43
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label52 
            Caption         =   "Label52"
            Height          =   255
            Left            =   2520
            TabIndex        =   42
            Top             =   3360
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label51 
            Caption         =   "Label51"
            Height          =   255
            Left            =   2520
            TabIndex        =   41
            Top             =   3120
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label50 
            Caption         =   "Label50"
            Height          =   255
            Left            =   2520
            TabIndex        =   40
            Top             =   2880
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label49 
            Caption         =   "Label49"
            Height          =   255
            Left            =   2520
            TabIndex        =   39
            Top             =   2640
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label54 
            Caption         =   "Label54"
            Height          =   255
            Left            =   3120
            TabIndex        =   38
            Top             =   2880
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label53 
            Caption         =   "Label53"
            Height          =   255
            Left            =   3120
            TabIndex        =   37
            Top             =   2640
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label62 
            Caption         =   "Label62"
            Height          =   255
            Left            =   2400
            TabIndex        =   36
            Top             =   3360
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label61 
            Caption         =   "Label61"
            Height          =   255
            Left            =   1560
            TabIndex        =   35
            Top             =   3360
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label37 
            Caption         =   "Label37"
            Height          =   255
            Left            =   2880
            TabIndex        =   34
            Top             =   840
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   3240
            TabIndex        =   33
            Top             =   3480
            Visible         =   0   'False
            Width           =   855
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   1920
         TabIndex        =   99
         Top             =   1560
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
         Height          =   5535
         Left            =   0
         TabIndex        =   100
         Top             =   0
         Width           =   10815
         _ExtentX        =   19076
         _ExtentY        =   9763
         _Version        =   393216
         BackColor       =   12632256
         ForeColor       =   6974058
         BackColorFixed  =   8421504
         ForeColorFixed  =   4210752
         BackColorSel    =   13538833
         ForeColorSel    =   16777215
         BackColorBkg    =   14737632
         GridColor       =   16777215
         GridColorFixed  =   64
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
         MouseIcon       =   "Cotizaciones1.frx":52A4
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   5535
         Left            =   0
         Picture         =   "Cotizaciones1.frx":5406
         Stretch         =   -1  'True
         Top             =   0
         Width           =   10815
      End
   End
   Begin MSComCtl2.DTPicker DTPicker2 
      Height          =   255
      Left            =   7080
      TabIndex        =   101
      Top             =   120
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   -2147483631
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   -2147483637
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   172752897
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   102
      Top             =   8280
      Width           =   11880
      _ExtentX        =   20955
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "29/03/2011"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15293
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "02:02 p.m."
         EndProperty
      EndProperty
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "Cotizaciones1.frx":1FBC5
      Top             =   0
   End
   Begin VB.Label Label82 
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
      ForeColor       =   &H00404040&
      Height          =   210
      Left            =   9600
      TabIndex        =   178
      Top             =   1140
      Width           =   705
   End
   Begin VB.Label Label57 
      BackStyle       =   0  'Transparent
      Caption         =   "Especificación:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   960
      TabIndex        =   157
      Top             =   7380
      Width           =   1335
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Titulo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   2160
      TabIndex        =   154
      Top             =   420
      Width           =   1215
   End
   Begin VB.Label Label27 
      BackStyle       =   0  'Transparent
      Caption         =   "Subtotal"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   6120
      TabIndex        =   149
      Top             =   7380
      Width           =   855
   End
   Begin VB.Label Label28 
      BackStyle       =   0  'Transparent
      Caption         =   "IVA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   8040
      TabIndex        =   148
      Top             =   7380
      Width           =   495
   End
   Begin VB.Label Label67 
      BackStyle       =   0  'Transparent
      Caption         =   "Total a Cotizar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   9360
      TabIndex        =   147
      Top             =   7380
      Width           =   1335
   End
   Begin VB.Label Label81 
      Caption         =   "Label81"
      Height          =   255
      Left            =   5760
      TabIndex        =   146
      Top             =   2160
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label74 
      Height          =   255
      Left            =   4440
      TabIndex        =   145
      Top             =   5520
      Width           =   1215
   End
   Begin VB.Label Label79 
      Caption         =   "Label79"
      Height          =   255
      Left            =   9120
      TabIndex        =   144
      Top             =   4080
      Width           =   855
   End
   Begin VB.Label Label64 
      Caption         =   "Label64"
      Height          =   255
      Left            =   1320
      TabIndex        =   143
      Top             =   3960
      Width           =   735
   End
   Begin VB.Label Label24 
      Caption         =   "Label24"
      Height          =   255
      Left            =   1800
      TabIndex        =   142
      Top             =   3840
      Width           =   855
   End
   Begin VB.Label Label26 
      Caption         =   "Label26"
      Height          =   255
      Left            =   1800
      TabIndex        =   141
      Top             =   3480
      Width           =   855
   End
   Begin VB.Label Label72 
      Caption         =   "Label72"
      Height          =   255
      Left            =   1680
      TabIndex        =   140
      Top             =   4200
      Width           =   855
   End
   Begin VB.Label Label73 
      Caption         =   "Label73"
      Height          =   255
      Left            =   1320
      TabIndex        =   139
      Top             =   3600
      Width           =   855
   End
   Begin VB.Label Label75 
      Caption         =   "Label75"
      Height          =   255
      Left            =   9000
      TabIndex        =   138
      Top             =   3360
      Width           =   975
   End
   Begin VB.Label Label76 
      Caption         =   "Label76"
      Height          =   255
      Left            =   9000
      TabIndex        =   137
      Top             =   3720
      Width           =   1095
   End
   Begin VB.Label Label77 
      Caption         =   "Label77"
      Height          =   255
      Left            =   9000
      TabIndex        =   136
      Top             =   4080
      Width           =   1095
   End
   Begin VB.Label Label59 
      Caption         =   "Label59"
      Height          =   375
      Left            =   9000
      TabIndex        =   135
      Top             =   2880
      Width           =   975
   End
   Begin VB.Label Label80 
      Caption         =   "Label80"
      Height          =   255
      Left            =   10320
      TabIndex        =   134
      Top             =   4680
      Width           =   615
   End
   Begin VB.Label Label45 
      Caption         =   "Label45"
      Height          =   255
      Left            =   1320
      TabIndex        =   133
      Top             =   8400
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label78 
      Caption         =   "Label78"
      Height          =   255
      Left            =   8880
      TabIndex        =   132
      Top             =   4320
      Width           =   1335
   End
   Begin VB.Label Label23 
      Caption         =   "Label23"
      Height          =   255
      Left            =   8640
      TabIndex        =   131
      Top             =   3240
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label10 
      Caption         =   "Label10"
      Height          =   255
      Left            =   8400
      TabIndex        =   130
      Top             =   3480
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label13 
      Caption         =   "Label13"
      Height          =   255
      Left            =   8400
      TabIndex        =   129
      Top             =   3840
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label9 
      Caption         =   "Label9"
      Height          =   255
      Left            =   8280
      TabIndex        =   128
      Top             =   3240
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label8 
      Caption         =   "Label8"
      Height          =   255
      Left            =   8400
      TabIndex        =   127
      Top             =   3120
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label7 
      Caption         =   "Label7"
      Height          =   255
      Left            =   8520
      TabIndex        =   126
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   255
      Left            =   8400
      TabIndex        =   125
      Top             =   3720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label12 
      Caption         =   "Label12"
      Height          =   255
      Left            =   9000
      TabIndex        =   124
      Top             =   3480
      Visible         =   0   'False
      Width           =   495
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
      Left            =   8640
      TabIndex        =   123
      Top             =   3240
      Width           =   975
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "ID Cotizacion"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   2160
      TabIndex        =   122
      Top             =   120
      Width           =   1215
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
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   960
      TabIndex        =   121
      Top             =   780
      Width           =   855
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
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   5280
      TabIndex        =   120
      Top             =   660
      Width           =   735
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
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
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   9600
      TabIndex        =   119
      Top             =   360
      Width           =   2175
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
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   960
      TabIndex        =   118
      Top             =   1260
      Width           =   1335
   End
   Begin VB.Label Label29 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   6480
      TabIndex        =   117
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label11 
      Caption         =   "Label11"
      Height          =   255
      Left            =   2160
      TabIndex        =   116
      Top             =   4440
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label30 
      BackStyle       =   0  'Transparent
      Caption         =   "Label30"
      Height          =   255
      Left            =   6240
      TabIndex        =   115
      Top             =   2160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label25 
      Caption         =   "Label25"
      Height          =   255
      Left            =   4800
      TabIndex        =   114
      Top             =   2640
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label44 
      Caption         =   "Label44"
      Height          =   255
      Left            =   4080
      TabIndex        =   113
      Top             =   2640
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label46 
      Caption         =   "Label46"
      Height          =   255
      Left            =   9600
      TabIndex        =   112
      Top             =   4920
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label47 
      Caption         =   "Label47"
      Height          =   255
      Left            =   9720
      TabIndex        =   111
      Top             =   2880
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label48 
      Caption         =   "Label48"
      Height          =   255
      Left            =   9720
      TabIndex        =   110
      Top             =   3000
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label55 
      Caption         =   "Label55"
      Height          =   255
      Left            =   9960
      TabIndex        =   109
      Top             =   3000
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label56 
      Caption         =   "Label56"
      Height          =   255
      Left            =   9960
      TabIndex        =   108
      Top             =   3240
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label60 
      Caption         =   "Label60"
      Height          =   255
      Left            =   4200
      TabIndex        =   107
      Top             =   2880
      Visible         =   0   'False
      Width           =   615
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
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   7440
      TabIndex        =   106
      Top             =   540
      Width           =   615
   End
   Begin VB.Label Label65 
      Caption         =   "Label65"
      Height          =   255
      Left            =   2040
      TabIndex        =   105
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label66 
      Caption         =   "Label66"
      Height          =   255
      Left            =   2760
      TabIndex        =   104
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Image Image7 
      Height          =   615
      Left            =   120
      Picture         =   "Cotizaciones1.frx":1FDF9
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1935
   End
End
Attribute VB_Name = "Cotizaciones1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Declare Function SendMessage _
                Lib "user32" _
                Alias "SendMessageA" (ByVal hwnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Integer, _
                                      ByVal lParam As Any) As Long
Const CB_FINDSTRING = &H14C
Private Const CB_ERR = (-1)
Private m_bEditFromCode As Boolean
Dim mi_comando          As Command
Dim mi_conexion         As ADODB.Connection
Dim mi_recordset        As ADODB.Recordset
Dim rst                 As ADODB.Recordset
Dim rcd                 As ADODB.Recordset

Dim Query               As String
Dim registro            As Integer
Dim objeto
Private sFicDatos      As String         ' Fichero con los datos del grid
Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila
Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)
Dim NoPedido           As String
Dim sumaotrocargo      As Double
Dim sumagrid2          As Double
Dim Descuento          As Double
Dim subtotalinicial    As Double
Dim subtotalfinal      As Double
Dim IVA                As Double
Dim totalfactura       As Double
Dim activod            As Integer
Dim TipoPLocal         As Integer
Dim TipoPForaneo       As Integer
Dim TipoPNuevos        As Integer
Dim TipoPAnteriores    As Integer
Dim Tespecial1         As Integer
Dim Tespecial2         As Integer, valida As Integer
Dim DescPorc           As Integer
Dim DescMont           As Integer
Dim Rowactivo          As Integer, ColActivo As Integer
Dim sd1                As Integer, VBuscar As Integer
Dim sd0                As Integer, a As Integer
Dim Salir              As Integer, i As Integer
Dim q                  As Integer
Private NameConecction As Integer
Dim regresaid          As String
Dim nohay              As Integer, nohay1 As Integer, nohay2 As Integer
Dim Salte              As Integer
Dim rvalor             As String
Dim Impuesto1Id        As Integer

Private Sub Combo5_Click()
    Impuesto1Id = Combo5.ItemData(Combo5.ListIndex)
End Sub

Private Sub Combo5_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Check1_GotFocus()
    VBuscar = 2
End Sub

Private Sub Check1_Validate(Cancel As Boolean)
    VBuscar = 2
End Sub

Private Sub Check2_GotFocus()
    VBuscar = 2
End Sub

Private Sub Check2_Validate(Cancel As Boolean)
    VBuscar = 2
End Sub

Private Sub Check3_Validate(Cancel As Boolean)
    VBuscar = 2
End Sub

Private Sub Check4_Validate(Cancel As Boolean)
    VBuscar = 2
End Sub

Private Sub Check5_GotFocus()
    VBuscar = 2
End Sub

Private Sub Check5_Validate(Cancel As Boolean)
    VBuscar = 2
End Sub

Private Sub Check6_GotFocus()
    VBuscar = 2
End Sub

Private Sub Check6_Validate(Cancel As Boolean)
    VBuscar = 2
End Sub

Private Sub Check7_Click()

    If Salte = 7 Then ' debe de ser 7 unicamente cuando vaya a guardar
        Check9.Enabled = False
    ElseIf Salte = 4 Then
        Salte = 0
        Exit Sub
    ElseIf Salte = 1 Then
        Salte = 0
        Exit Sub
  
    Else
        Salte = 6   'debe de ser 6 cuando se vaya a modificar
    End If
    
    If Check9.value = 1 And Check7.value = 1 Then
       
        Check5.Enabled = False
        Check5.value = 0
        Check6.Enabled = False
        Check6.value = 0
        Check1.Enabled = False
        Check1.value = 0
        Check2.Enabled = False
        Check2.value = 0
        Check9.Enabled = False
        checar
        validacheck9
    ElseIf Check7.value = Checked Then
        Check5.Enabled = False
        Check5.value = 0
        Check6.Enabled = False
        Check6.value = 0
        Check1.Enabled = False
        Check1.value = 0
        Check2.Enabled = False
        Check2.value = 0
        Check9.Enabled = False
        Check9.value = 0
        checar
        CabeceraGrid
     
    ElseIf Check7.value = 0 And Check9 = 1 Then
       
        Check5.Enabled = True
        Check6.Enabled = True
        Check1.Enabled = True
        Check2.Enabled = True
        Check3.Enabled = False
        Check8.Enabled = False
        validacheck

        If cmdModificar.Enabled = True Then
            Check9.Enabled = False
        Else
            Check9.Enabled = True
        End If
     
    ElseIf Check7.value = 0 And Check9 = 0 Then
        Check5.Enabled = True
        Check6.Enabled = True
        Check1.Enabled = True
        Check2.Enabled = True

        If cmdGuardar.Enabled = True Then
            Salte = 7
            checar
            Check9.Enabled = True
            CabeceraGrid
        Else
        End If

        validacheck
      
    Else
       
        OcultarControles
        Check1.Enabled = True
        Check2.Enabled = True
        Check6.Enabled = True
        Check5.Enabled = True
        Check10.Visible = False
        Check11.Visible = False
        Check12.Visible = False
        Check13.Visible = False
        Check14.Visible = False
        Check15.Visible = False
        Check16.Visible = False
        Check17.Visible = False
        Check18.Visible = False
        Check19.Visible = False
        Check20.Visible = False
        Check21.Visible = False
        Check22.Visible = False
        Check23.Visible = False
        Check24.Visible = False
        Check25.Visible = False
        Check26.Visible = False
        Check27.Visible = False
        Check28.Visible = False
        Check29.Visible = False
        Check30.Visible = False
        Check31.Visible = False
        Check32.Visible = False
        Check33.Visible = False
        Check34.Visible = False
        Check35.Visible = False
        Check36.Visible = False
        Check37.Visible = False
        Check38.Visible = False
        Check39.Visible = False
        Check40.Visible = False

        If cmdModificar.Enabled = True Then
            Check9.Enabled = False
        Else
            Check9.Enabled = True
        End If
      
        CabeceraGrid
       
        Grid2.ROW = 1
        Grid2.Col = 1
        Grid2.Col = Grid2.Col
        Grid2.ROW = Grid2.ROW
    End If
   
    If Salte = 1 Then
        Check5.Enabled = False
        Check6.Enabled = False
        Check1.Enabled = False
        Check2.Enabled = False
        Check7.value = 1
    Else
        ' Check9.Enabled = True
    End If

    If Salte = 4 Then
        Check5.Enabled = False
        Check6.Enabled = False
        Check1.Enabled = False
        Check2.Enabled = False
        Check7.value = 1
        Else: Salte = 3
  
    End If
        
End Sub

Private Sub Check7_GotFocus()
    VBuscar = 2
End Sub

Private Sub Check7_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = vbKeyReturn Then
        Check7.value = 1
        ' Si se pulsa ESC, cancelar la edición
    ElseIf KeyAscii = vbKeyEscape Then
        Check7.value = 0
    End If

End Sub

Private Sub Check7_Validate(Cancel As Boolean)
    VBuscar = 2

    If Check7.value = 0 Then
        Text6 = 1
 
        Else: Check7.value = 1
        Check1.value = 0
        Check2.value = 0
        Check5.value = 0
        Check6.value = 0
        Check3.value = 0
        Check8.value = 0
        Check4.value = 0
    End If

End Sub

Public Sub checar()
 
    If Check1.value = 0 And Check2.value = 0 And Check9.value = 0 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
        Grid2.Enabled = False
        OcultarControles
        Exit Sub
    ElseIf Check1.value = 1 And Check2.value = 0 And Check9.value = 0 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
        Grid2.Enabled = False
        OcultarControles
    ElseIf Check2.value = 1 And Check1.value = 0 And Check9.value = 0 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
        Grid2.Enabled = False
        OcultarControles
     
    ElseIf Check5.value = 1 And Check1.value = 0 And Check2.value = 0 And Check9.value = 0 And Check6.value = 0 And Check7.value = 0 Then
        Grid2.Enabled = False
        OcultarControles
      
    ElseIf Check6.value = 1 And Check1.value = 0 And Check2.value = 0 And Check9.value = 0 And Check5.value = 0 And Check7.value = 0 Then
        Grid2.Enabled = False
        OcultarControles
     
    ElseIf Check9.value = 1 And Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
        Grid2.Enabled = False
        MsgBox "¿Antes de escribir seleccione una opción?", vbCritical, "Uniformes Altima "
        OcultarControles
    ElseIf Check9.value = 1 And Check1.value = 1 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
        Grid2.Enabled = False
        MsgBox "¿Antes de escribir seleccione una opción?", vbCritical, "Uniformes Altima "
        OcultarControles

    ElseIf Check9.value = 1 And Check2.value = 1 And Check1.value = 0 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
        Grid2.Enabled = False
        OcultarControles
    ElseIf Check9.value = 1 And Check5.value = 1 And Check1.value = 0 And Check2.value = 0 And Check6.value = 0 And Check7.value = 0 Then
        Grid2.Enabled = False
        OcultarControles
  
    ElseIf Check9.value = 1 And Check6.value = 0 And Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check7.value = 0 Then
        Grid2.Enabled = False
        OcultarControles
    Else
  
        Grid2.Enabled = True
    End If

End Sub

Private Sub Check8_Click()
    
    If Check8.value = Checked Then
        Text8.Enabled = True

        If Len(Text8.Text) <> 0 Then
            Text8.SelLength = Len(Text8.Text)
        Else
            Text3.SetFocus
        End If
            
    End If

    If Check8.value = 0 Then
        activod = 1
        Text8.Enabled = False
        Text8.Text = 0
                
    Else
        Text8.SetFocus
    End If

End Sub

Private Sub Check8_KeyPress(KeyAscii As Integer)

    If KeyAscii = vbKeyReturn Then
        Check8.value = 1
        ' Si se pulsa ESC, cancelar la edición
    ElseIf KeyAscii = vbKeyEscape Then
        Check8.value = 0
    End If

End Sub

Private Sub Check8_Validate(Cancel As Boolean)
    VBuscar = 2
End Sub

Private Sub Check9_Click()
    
    If Check9.value = Checked Then
                
        Check3.Enabled = False
        Check8.Enabled = False
        Check4.Enabled = False
        Text16.Locked = True
        Text17.Locked = True
        Text18.Locked = True
        Label27.Enabled = False
        Label28.Enabled = False
        Label67.Enabled = False
        CmdCalcula.Enabled = False
        OcultarControles
        CabeceraGrid
                
    Else

        If VBuscar = 1 Then
        
        Else
            Check1.Enabled = True
            Check2.Enabled = True
            Check6.Enabled = True
            Check5.Enabled = True
            Check7.Enabled = True
            Check3.Enabled = True
            Check8.Enabled = True
            Check4.Enabled = True
            Check1.Refresh
            CmdCalcula.Enabled = True
            Check1 = 0
            Check2 = 0
            Check6 = 0
            Check5 = 0
            Check7 = 0
            Check10.Visible = False
            Check11.Visible = False
            Check12.Visible = False
            Check13.Visible = False
            Check14.Visible = False
            Check15.Visible = False
            Check16.Visible = False
            Check17.Visible = False
            Check18.Visible = False
            Check19.Visible = False
            Check21.Visible = False
            Check22.Visible = False
            Check23.Visible = False
            Check24.Visible = False
            Check25.Visible = False
            Check26.Visible = False
            Check27.Visible = False
            Check28.Visible = False
            Check29.Visible = False
            Check30.Visible = False
            Check31.Visible = False
            Check32.Visible = False
            Check33.Visible = False
            Check34.Visible = False
            Check35.Visible = False
            Check36.Visible = False
            Check37.Visible = False
            Check38.Visible = False
            Check39.Visible = False
            Check40.Visible = False
            Check10.value = 0
            Check11.value = 0
            Check12.value = 0
            Check13.value = 0
            Check14.value = 0
            Check15.value = 0
            Check16.value = 0
            Check17.value = 0
            Check18.value = 0
            Check19.value = 0
            Check20.value = 0
            Check21.value = 0
            Check22.value = 0
            Check23.value = 0
            Check24.value = 0
            Check25.value = 0
            Check26.value = 0
            Check27.value = 0
            Check28.value = 0
            Check29.value = 0
            Check30.value = 0
            Check31.value = 0
            Check32.value = 0
            Check33.value = 0
            Check34.value = 0
            Check35.value = 0
            Check36.value = 0
            Check37.value = 0
            Check38.value = 0
            Check39.value = 0
            Check40.value = 0
            OcultarControles
            CabeceraGrid
        End If
    End If

End Sub

Private Sub Check9_GotFocus()
    VBuscar = 2
End Sub

Private Sub validacheck9()
    Dim i, z As Integer
    Dim a        As Integer
    Dim MyPrenda As String
 
    If cmdModificar.Enabled = False Or valida = 0 Then
   
        '******* Local y Nuevos
        If Check9.value = 1 And Check7 = 0 Then
    
            If Check1.value = 1 And Check5.value = 1 Then
       
                Check9.Enabled = False
      
                Set rcd = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta54", mi_conexion, rcd, False, False)
        
                z = 1
                While Not rcd.EOF

                    If MyPrenda = rcd("Prenda").value Then
                        rcd.MoveNext
                    Else
                        Grid2.Rows = z + 1
                        MyPrenda = rcd("Prenda").value
                        rcd.MoveNext
                        z = z + 1
                    End If
         
                Wend

                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta55", mi_conexion, mi_recordset, False, False)
           
                i = 1
                a = z - 1
                MyPrenda = ""
                While Not mi_recordset.EOF
           
                    If MyPrenda = mi_recordset("Prenda").value Then
                        MyPrenda = mi_recordset("Prenda").value
                        mi_recordset.MoveNext
                    Else
                        Grid2.Rows = i + 1
                        MyPrenda = mi_recordset("Prenda").value
                        Me.Grid2.TextMatrix(i, 2) = mi_recordset("Prenda").value
                        Grid2.Col = 1
                        Grid2.ROW = i - 1
                        Me.Controls("Check" & a).Top = Grid2.CellTop + Grid2.CellHeight + Grid2.Top
                        Me.Controls("Check" & a).Height = Grid2.CellHeight
                        Me.Controls("Check" & a).Left = Grid2.CellLeft + Grid2.Left
                        Me.Controls("Check" & a).Width = Grid2.CellWidth
                        Me.Controls("Check" & a).BackColor = &HE0D3C5
                        Me.Controls("Check" & a).Visible = True
                        Me.Controls("Check" & a).value = 1
                        mi_recordset.MoveNext
                        i = i + 1
                        a = a + 1
                    End If

                Wend
        
                mi_recordset.Close
                Set mi_recordset = Nothing
       
                rcd.Close
                Set rcd = Nothing
    
                For i = 1 To Grid2.Rows - 1
        
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta56 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, False, False)
             
                    While Not mi_recordset.EOF
              
                        If Mid(mi_recordset("Composicion").value, 1, 1) = "P" Then
                            Grid2.TextMatrix(i, 4) = mi_recordset("PLocalN").value
                        Else
                            Grid2.TextMatrix(i, 3) = mi_recordset("PLocalN").value
                        End If
             
                        mi_recordset.MoveNext
                    Wend
          
                    If Grid2.TextMatrix(i, 3) = "" Then
                        Grid2.TextMatrix(i, 3) = 0
                    End If
            
                    If Grid2.TextMatrix(i, 4) = "" Then
                        Grid2.TextMatrix(i, 4) = 0
                    End If

                Next
    
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next
     
                '*********** Local y Anteriores
            ElseIf Check1.value = 1 And Check6.value = 1 Then
                Check9.Enabled = False
       
                Set rcd = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta57", mi_conexion, rcd, False, False)
        
                z = 1
                While Not rcd.EOF

                    If MyPrenda = rcd("Prenda").value Then
                        rcd.MoveNext
                    Else
                        Grid2.Rows = z + 1
                        MyPrenda = rcd("Prenda").value
                        rcd.MoveNext
                        z = z + 1
                    End If
         
                Wend
       
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta58", mi_conexion, mi_recordset, False, False)
        
                i = 1
                a = z - 1
                MyPrenda = ""
                While Not mi_recordset.EOF

                    If MyPrenda = mi_recordset("Prenda").value Then
                        MyPrenda = mi_recordset("Prenda").value
                        mi_recordset.MoveNext
                    Else
                        Grid2.Rows = i + 1
                        MyPrenda = mi_recordset("Prenda").value
                        Me.Grid2.TextMatrix(i, 2) = mi_recordset("Prenda").value
                        Grid2.Col = 1
                        Grid2.ROW = i - 1
                        Me.Controls("Check" & a).Top = Grid2.CellTop + Grid2.CellHeight + Grid2.Top
                        Me.Controls("Check" & a).Height = Grid2.CellHeight
                        Me.Controls("Check" & a).Left = Grid2.CellLeft + Grid2.Left
                        Me.Controls("Check" & a).Width = Grid2.CellWidth
                        Me.Controls("Check" & a).BackColor = &HE0D3C5
                        Me.Controls("Check" & a).Visible = True
                        Me.Controls("Check" & a).value = 1
                        mi_recordset.MoveNext
                        i = i + 1
                        a = a + 1
                    End If

                Wend
        
                mi_recordset.Close
                Set mi_recordset = Nothing
       
                rcd.Close
                Set rcd = Nothing
    
                For i = 1 To Grid2.Rows - 1
        
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta59 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, False, False)
             
                    While Not mi_recordset.EOF
              
                        If Mid(mi_recordset("Composicion").value, 1, 1) = "P" Then
                            Grid2.TextMatrix(i, 4) = mi_recordset("PLocal").value
                        Else
                            Grid2.TextMatrix(i, 3) = mi_recordset("PLocal").value
                        End If
             
                        mi_recordset.MoveNext
                    Wend
          
                    If Grid2.TextMatrix(i, 3) = "" Then
                        Grid2.TextMatrix(i, 3) = 0
                    End If
            
                    If Grid2.TextMatrix(i, 4) = "" Then
                        Grid2.TextMatrix(i, 4) = 0
                    End If

                Next

                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next

                '**************** Foraneos Y Nuevos
            ElseIf Check2.value = 1 And Check5.value = 1 Then
                Check9.Enabled = False
       
                Set rcd = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta60", mi_conexion, rcd, False, False)
         
                z = 1
                While Not rcd.EOF

                    If MyPrenda = rcd("Prenda").value Then
                        rcd.MoveNext
                    Else
                        Grid2.Rows = z + 1
                        MyPrenda = rcd("Prenda").value
                        rcd.MoveNext
                        z = z + 1
                    End If
         
                Wend
         
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta61", mi_conexion, mi_recordset, False, False)
         
                i = 1
                a = z - 1
                MyPrenda = ""
                While Not mi_recordset.EOF

                    If MyPrenda = mi_recordset("Prenda").value Then
                        MyPrenda = mi_recordset("Prenda").value
                        mi_recordset.MoveNext
                    Else
                        Grid2.Rows = i + 1
                        MyPrenda = mi_recordset("Prenda").value
                        Me.Grid2.TextMatrix(i, 2) = mi_recordset("Prenda").value
                        Grid2.Col = 1
                        Grid2.ROW = i - 1
                        Me.Controls("Check" & a).Top = Grid2.CellTop + Grid2.CellHeight + Grid2.Top
                        Me.Controls("Check" & a).Height = Grid2.CellHeight
                        Me.Controls("Check" & a).Left = Grid2.CellLeft + Grid2.Left
                        Me.Controls("Check" & a).Width = Grid2.CellWidth
                        Me.Controls("Check" & a).BackColor = &HE0D3C5
                        Me.Controls("Check" & a).Visible = True
                        Me.Controls("Check" & a).value = 1
                        mi_recordset.MoveNext
                        i = i + 1
                        a = a + 1
                    End If

                Wend
        
                mi_recordset.Close
                Set mi_recordset = Nothing
       
                rcd.Close
                Set rcd = Nothing
    
                For i = 1 To Grid2.Rows - 1
        
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta62 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, False, False)
             
                    While Not mi_recordset.EOF
              
                        If Mid(mi_recordset("Composicion").value, 1, 1) = "P" Then
                            Grid2.TextMatrix(i, 4) = mi_recordset("PForaneoN").value
                        Else
                            Grid2.TextMatrix(i, 3) = mi_recordset("PForaneoN").value
                        End If
             
                        mi_recordset.MoveNext
                    Wend
          
                    If Grid2.TextMatrix(i, 3) = "" Then
                        Grid2.TextMatrix(i, 3) = 0
                    End If
            
                    If Grid2.TextMatrix(i, 4) = "" Then
                        Grid2.TextMatrix(i, 4) = 0
                    End If

                Next
        
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next

                '****************** Foraneos y Anteriores

            ElseIf Check2.value = 1 And Check6.value = 1 Then
                Check9.Enabled = False
       
                Set rcd = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta63", mi_conexion, rcd, False, False)
        
                z = 1
                While Not rcd.EOF

                    If MyPrenda = rcd("Prenda").value Then
                        rcd.MoveNext
                    Else
                        Grid2.Rows = z + 1
                        MyPrenda = rcd("Prenda").value
                        rcd.MoveNext
                        z = z + 1
                    End If
         
                Wend
       
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta64", mi_conexion, mi_recordset, False, False)
         
                i = 1
                a = z - 1
                MyPrenda = ""
                While Not mi_recordset.EOF

                    If MyPrenda = mi_recordset("Prenda").value Then
                        MyPrenda = mi_recordset("Prenda").value
                        mi_recordset.MoveNext
                    Else
                        Grid2.Rows = i + 1
                        MyPrenda = mi_recordset("Prenda").value
                        Me.Grid2.TextMatrix(i, 2) = mi_recordset("Prenda").value
                        Grid2.Col = 1
                        Grid2.ROW = i - 1
                        Me.Controls("Check" & a).Top = Grid2.CellTop + Grid2.CellHeight + Grid2.Top
                        Me.Controls("Check" & a).Height = Grid2.CellHeight
                        Me.Controls("Check" & a).Left = Grid2.CellLeft + Grid2.Left
                        Me.Controls("Check" & a).Width = Grid2.CellWidth
                        Me.Controls("Check" & a).BackColor = &HE0D3C5
                        Me.Controls("Check" & a).Visible = True
                        Me.Controls("Check" & a).value = 1
                 
                        mi_recordset.MoveNext
                        i = i + 1
                        a = a + 1
                    End If

                Wend
        
                mi_recordset.Close
                Set mi_recordset = Nothing
      
                rcd.Close
                Set rcd = Nothing
    
                For i = 1 To Grid2.Rows - 1
        
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta65 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, False, False)
             
                    While Not mi_recordset.EOF
              
                        If Mid(mi_recordset("Composicion").value, 1, 1) = "P" Then
                            Grid2.TextMatrix(i, 4) = mi_recordset("PForaneo").value
                        Else
                            Grid2.TextMatrix(i, 3) = mi_recordset("PForaneo").value
                        End If
             
                        mi_recordset.MoveNext
                    Wend
          
                    If Grid2.TextMatrix(i, 3) = "" Then
                        Grid2.TextMatrix(i, 3) = 0
                    End If
            
                    If Grid2.TextMatrix(i, 4) = "" Then
                        Grid2.TextMatrix(i, 4) = 0
                    End If

                Next
          
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next
   
            ElseIf Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
                Check7.Enabled = True
                Check6.Enabled = True
                Check5.Enabled = True
                Check1.Enabled = True
                Check2.Enabled = True
            End If
        End If

        '**************
        '**************
        '**************
    
        If Check9.value = 1 And Check7.value = 1 Then
            Check9.Enabled = False
  
            Set rcd = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta66", mi_conexion, rcd, False, False)
        
            z = 1
            While Not rcd.EOF

                If MyPrenda = rcd("Prenda").value Then
                    rcd.MoveNext
                Else
                    Grid2.Rows = z + 1
                    MyPrenda = rcd("Prenda").value
                    rcd.MoveNext
                    z = z + 1
                End If
         
            Wend
  
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta68", mi_conexion, mi_recordset, False, False)
        
            i = 1
            a = z - 1
            MyPrenda = ""
            While Not mi_recordset.EOF

                If MyPrenda = mi_recordset("Prenda").value Then
                    MyPrenda = mi_recordset("Prenda").value
                    mi_recordset.MoveNext
                Else
                    Grid2.Rows = i + 1
                    MyPrenda = mi_recordset("Prenda").value
                    Me.Grid2.TextMatrix(i, 2) = mi_recordset("Prenda").value
                    Me.Grid2.TextMatrix(i, 3) = 0
                    Me.Grid2.TextMatrix(i, 4) = 0
                    Grid2.Col = 1
                    Grid2.ROW = i - 1
                    Me.Controls("Check" & a).Top = Grid2.CellTop + Grid2.CellHeight + Grid2.Top
                    Me.Controls("Check" & a).Height = Grid2.CellHeight
                    Me.Controls("Check" & a).Left = Grid2.CellLeft + Grid2.Left
                    Me.Controls("Check" & a).Width = Grid2.CellWidth
                    Me.Controls("Check" & a).BackColor = &HE0D3C5
                    Me.Controls("Check" & a).Visible = True
                    Me.Controls("Check" & a).value = 1
                    mi_recordset.MoveNext
                    i = i + 1
                    a = a + 1
                End If

            Wend
        
            mi_recordset.Close
            Set mi_recordset = Nothing
       
            rcd.Close
            Set rcd = Nothing
       
            For i = 1 To Grid2.Rows - 1
                Grid2.TextMatrix(i, 0) = i
            Next
    
        ElseIf Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then

            If cmdModificar.Enabled = True Then
                Check9.Enabled = False
            Else
                Check9.Enabled = True
            End If
        End If

        '/////////////////////////////////////////////////////////
        '///////////////////////////////////////////////////////////////////////////////////
        Else: valida = 1
        
        If Check9.value = 1 And Check7 = 0 Then
            If Check1.value = 1 And Check5.value = 1 Then
         
                Set rcd = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta69", mi_conexion, rcd, False, False)
        
                z = 1
                While Not rcd.EOF

                    If MyPrenda = rcd("Prenda").value Then
                        rcd.MoveNext
                    Else
                        Grid2.Rows = z + 1
                        MyPrenda = rcd("Prenda").value
                        rcd.MoveNext
                        z = z + 1
                    End If
         
                Wend
         
                Check9.Enabled = False
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta70", mi_conexion, mi_recordset, False, False)

                i = 1
                a = z - 1
                MyPrenda = ""
                While Not mi_recordset.EOF

                    If MyPrenda = mi_recordset("Prenda").value Then
                        MyPrenda = mi_recordset("Prenda").value
                        mi_recordset.MoveNext
                    Else
                        Grid2.Rows = i + 1
                        MyPrenda = mi_recordset("Prenda").value
                        Me.Grid2.TextMatrix(i, 2) = mi_recordset("Prenda").value
                        Grid2.Col = 1
                        Grid2.ROW = i - 1
                        Me.Controls("Check" & a).Top = Grid2.CellTop + Grid2.CellHeight + Grid2.Top
                        Me.Controls("Check" & a).Height = Grid2.CellHeight
                        Me.Controls("Check" & a).Left = Grid2.CellLeft + Grid2.Left
                        Me.Controls("Check" & a).Width = Grid2.CellWidth
                        Me.Controls("Check" & a).BackColor = &HE0D3C5
                        Me.Controls("Check" & a).Visible = True
                        mi_recordset.MoveNext
                        i = i + 1
                        a = a + 1
                    End If

                Wend

                mi_recordset.Close
                Set mi_recordset = Nothing

                rcd.Close
                Set rcd = Nothing
  
                For i = 1 To Grid2.Rows - 1

                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta71 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, False, False)

                    While Not mi_recordset.EOF

                        If Mid(mi_recordset("Composicion").value, 1, 1) = "P" Then
                            Grid2.TextMatrix(i, 4) = mi_recordset("PLocalN").value
                        Else
                            Grid2.TextMatrix(i, 3) = mi_recordset("PLocalN").value
                        End If

                        mi_recordset.MoveNext
                    Wend

                    If Grid2.TextMatrix(i, 3) = "" Then
                        Grid2.TextMatrix(i, 3) = 0
                    End If

                    If Grid2.TextMatrix(i, 4) = "" Then
                        Grid2.TextMatrix(i, 4) = 0
                    End If

                Next

                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next

                '*********** Local y Anteriores
            ElseIf Check1.value = 1 And Check6.value = 1 Then
                Set rcd = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta72", mi_conexion, rcd, False, False)
        
                z = 1
                While Not rcd.EOF

                    If MyPrenda = rcd("Prenda").value Then
                        rcd.MoveNext
                    Else
                        Grid2.Rows = z + 1
                        MyPrenda = rcd("Prenda").value
                        rcd.MoveNext
                        z = z + 1
                    End If
         
                Wend
      
                Check9.Enabled = False
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta73", mi_conexion, mi_recordset, False, False)

                i = 1
                a = z - 1
                MyPrenda = ""
                While Not mi_recordset.EOF

                    If MyPrenda = mi_recordset("Prenda").value Then
                        MyPrenda = mi_recordset("Prenda").value
                        mi_recordset.MoveNext
                    Else
                        Grid2.Rows = i + 1
                        MyPrenda = mi_recordset("Prenda").value
                        Me.Grid2.TextMatrix(i, 2) = mi_recordset("Prenda").value
                        Grid2.Col = 1
                        Grid2.ROW = i - 1
                        Me.Controls("Check" & a).Top = Grid2.CellTop + Grid2.CellHeight + Grid2.Top
                        Me.Controls("Check" & a).Height = Grid2.CellHeight
                        Me.Controls("Check" & a).Left = Grid2.CellLeft + Grid2.Left
                        Me.Controls("Check" & a).Width = Grid2.CellWidth
                        Me.Controls("Check" & a).BackColor = &HE0D3C5
                        Me.Controls("Check" & a).Visible = True
                        mi_recordset.MoveNext
                        i = i + 1
                        a = a + 1
                    End If

                Wend

                mi_recordset.Close
                Set mi_recordset = Nothing
       
                rcd.Close
                Set rcd = Nothing
      
                For i = 1 To Grid2.Rows - 1

                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta74 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, False, False)

                    While Not mi_recordset.EOF

                        If Mid(mi_recordset("Composicion").value, 1, 1) = "P" Then
                            Grid2.TextMatrix(i, 4) = mi_recordset("PLocal").value
                        Else
                            Grid2.TextMatrix(i, 3) = mi_recordset("PLocal").value
                        End If

                        mi_recordset.MoveNext
                    Wend

                    If Grid2.TextMatrix(i, 3) = "" Then
                        Grid2.TextMatrix(i, 3) = 0
                    End If

                    If Grid2.TextMatrix(i, 4) = "" Then
                        Grid2.TextMatrix(i, 4) = 0
                    End If

                Next

                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next

                '**************** Foraneos Y Nuevos
            ElseIf Check2.value = 1 And Check5.value = 1 Then
       
                Set rcd = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta75", mi_conexion, rcd, False, False)
        
                z = 1
                While Not rcd.EOF

                    If MyPrenda = rcd("Prenda").value Then
                        rcd.MoveNext
                    Else
                        Grid2.Rows = z + 1
                        MyPrenda = rcd("Prenda").value
                        rcd.MoveNext
                        z = z + 1
                    End If
         
                Wend
       
                Check9.Enabled = False
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta76", mi_conexion, mi_recordset, False, False)

                i = 1
                a = z - 1
                MyPrenda = ""
                While Not mi_recordset.EOF

                    If MyPrenda = mi_recordset("Prenda").value Then
                        MyPrenda = mi_recordset("Prenda").value
                        mi_recordset.MoveNext
                    Else
                        Grid2.Rows = i + 1
                        MyPrenda = mi_recordset("Prenda").value
                        Me.Grid2.TextMatrix(i, 2) = mi_recordset("Prenda").value
                        Grid2.Col = 1
                        Grid2.ROW = i - 1
                        Me.Controls("Check" & a).Top = Grid2.CellTop + Grid2.CellHeight + Grid2.Top
                        Me.Controls("Check" & a).Height = Grid2.CellHeight
                        Me.Controls("Check" & a).Left = Grid2.CellLeft + Grid2.Left
                        Me.Controls("Check" & a).Width = Grid2.CellWidth
                        Me.Controls("Check" & a).BackColor = &HE0D3C5
                        Me.Controls("Check" & a).Visible = True
                        mi_recordset.MoveNext
                        i = i + 1
                        a = a + 1
                    End If

                Wend

                mi_recordset.Close
                Set mi_recordset = Nothing

                rcd.Close
                Set rcd = Nothing

                For i = 1 To Grid2.Rows - 1

                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta77 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, False, False)

                    While Not mi_recordset.EOF

                        If Mid(mi_recordset("Composicion").value, 1, 1) = "P" Then
                            Grid2.TextMatrix(i, 4) = mi_recordset("PForaneoN").value
                        Else
                            Grid2.TextMatrix(i, 3) = mi_recordset("PForaneoN").value
                        End If

                        mi_recordset.MoveNext
                    Wend

                    If Grid2.TextMatrix(i, 3) = "" Then
                        Grid2.TextMatrix(i, 3) = 0
                    End If

                    If Grid2.TextMatrix(i, 4) = "" Then
                        Grid2.TextMatrix(i, 4) = 0
                    End If

                Next

                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next

                '****************** Foraneos y Anteriores

            ElseIf Check2.value = 1 And Check6.value = 1 Then
       
                Set rcd = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta78", mi_conexion, rcd, False, False)
        
                z = 1
                While Not rcd.EOF

                    If MyPrenda = rcd("Prenda").value Then
                        rcd.MoveNext
                    Else
                        Grid2.Rows = z + 1
                        MyPrenda = rcd("Prenda").value
                        rcd.MoveNext
                        z = z + 1
                    End If
         
                Wend
       
                Check9.Enabled = False
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta79", mi_conexion, mi_recordset, False, False)

                i = 1
                a = z - 1
                MyPrenda = ""
                While Not mi_recordset.EOF

                    If MyPrenda = mi_recordset("Prenda").value Then
                        MyPrenda = mi_recordset("Prenda").value
                        mi_recordset.MoveNext
                    Else
                        Grid2.Rows = i + 1
                        MyPrenda = mi_recordset("Prenda").value
                        Me.Grid2.TextMatrix(i, 2) = mi_recordset("Prenda").value
                        Grid2.Col = 1
                        Grid2.ROW = i - 1
                        Me.Controls("Check" & a).Top = Grid2.CellTop + Grid2.CellHeight + Grid2.Top
                        Me.Controls("Check" & a).Height = Grid2.CellHeight
                        Me.Controls("Check" & a).Left = Grid2.CellLeft + Grid2.Left
                        Me.Controls("Check" & a).Width = Grid2.CellWidth
                        Me.Controls("Check" & a).BackColor = &HE0D3C5
                        Me.Controls("Check" & a).Visible = True
    
                        mi_recordset.MoveNext
                        i = i + 1
                        a = a + 1
                    End If

                Wend

                mi_recordset.Close
                Set mi_recordset = Nothing
       
                rcd.Close
                Set rcd = Nothing
        
                For i = 1 To Grid2.Rows - 1

                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta80 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, False, False)

                    While Not mi_recordset.EOF

                        If Mid(mi_recordset("Composicion").value, 1, 1) = "P" Then
                            Grid2.TextMatrix(i, 4) = mi_recordset("PForaneo").value
                        Else
                            Grid2.TextMatrix(i, 3) = mi_recordset("PForaneo").value
                        End If

                        mi_recordset.MoveNext
                    Wend

                    If Grid2.TextMatrix(i, 3) = "" Then
                        Grid2.TextMatrix(i, 3) = 0
                    End If

                    If Grid2.TextMatrix(i, 4) = "" Then
                        Grid2.TextMatrix(i, 4) = 0
                    End If

                Next

                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next

            ElseIf Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
                Check7.Enabled = True
                Check6.Enabled = True
                Check5.Enabled = True
                Check1.Enabled = True
                Check2.Enabled = True

            End If
        End If

        '**************
        '**************
        '**************

        If Check9.value = 1 And Check7.value = 1 Then
            Check9.Enabled = False
         
            Set rcd = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta81", mi_conexion, rcd, False, False)
        
            z = 1
            While Not rcd.EOF

                If MyPrenda = rcd("Prenda").value Then
                    rcd.MoveNext
                Else
                    Grid2.Rows = z + 1
                    MyPrenda = rcd("Prenda").value
                    rcd.MoveNext
                    z = z + 1
                End If
         
            Wend
       
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta82", mi_conexion, mi_recordset, False, False)

            i = 1
            a = z - 1
            MyPrenda = ""
            While Not mi_recordset.EOF

                If MyPrenda = mi_recordset("Prenda").value Then
                    MyPrenda = mi_recordset("Prenda").value
                    mi_recordset.MoveNext
                Else
                    Grid2.Rows = i + 1
                    MyPrenda = mi_recordset("Prenda").value
                    Me.Grid2.TextMatrix(i, 2) = mi_recordset("Prenda").value
                    Grid2.Col = 1
                    Grid2.ROW = i - 1
                    Me.Controls("Check" & a).Top = Grid2.CellTop + Grid2.CellHeight + Grid2.Top
                    Me.Controls("Check" & a).Height = Grid2.CellHeight
                    Me.Controls("Check" & a).Left = Grid2.CellLeft + Grid2.Left
                    Me.Controls("Check" & a).Width = Grid2.CellWidth
                    Me.Controls("Check" & a).BackColor = &HE0D3C5
                    Me.Controls("Check" & a).Visible = True
    
                    mi_recordset.MoveNext
                    i = i + 1
                    a = a + 1
                End If

            Wend

            mi_recordset.Close
            Set mi_recordset = Nothing
        
            rcd.Close
            Set rcd = Nothing
       
            For i = 1 To Grid2.Rows - 1
                Grid2.TextMatrix(i, 0) = i
            Next

        ElseIf Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
            Check9.Enabled = True

        End If
    End If

End Sub

Private Sub Check9_Validate(Cancel As Boolean)
    VBuscar = 2
End Sub

Private Sub cmdBusquedaClientes_Click()

    Dim fBCotizacion As Busqueda
    Set fBCotizacion = New Busqueda
    NameConecction = 0
    Call fBCotizacion.Cargar(NameConecction, rvalor)
        
    If NameConecction = 0 Then
            
        text1.Text = ""
        text1.SetFocus
    Else
        text1.Text = NameConecction
        cmdBuscar_Click
    End If
        
End Sub

Public Sub Cargar(ByRef vsconecction As String)
      
    Me.Show 1
    
    vsconecction = regresaid
End Sub

Private Sub Form_Load()
    Ajusta Me
    Aplicar_skin Me
    
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)

    Me.Caption = "Cotizacion a Clientes" & Space(30) & "La Fecha de Hoy es: " & Format(Date, "long Date")
    Llenacombo1
    LlenaCombo5

    Label58.Visible = False
    Text3.Enabled = False
    Text4.Enabled = False
    Text5.Enabled = False
    txtTitulo.Enabled = False
    txtEspe2.Enabled = False
    Text16.Locked = True
    Text17.Locked = True
    Text18.Locked = True
    Grid2.Enabled = False
    Grid2.Visible = False
    dt1.Enabled = False
    combo1.Enabled = False
    Combo5.Enabled = False
    Check1.Enabled = False
    Check2.Enabled = False
    Check3.Enabled = False
    Check8.Enabled = False
    Check4.Enabled = False
    Check5.Enabled = False
    Check6.Enabled = False
    Check7.Enabled = False
    Check7.value = 0
    Check8.Enabled = False
    Text8.Enabled = False
    Text2.Enabled = False
    Check9.Enabled = False
    text1.Text = ""
    Text3.Text = 0
    Text4.Text = 0
    Text8.Text = 0
    Text5.Text = ""
    txtTitulo.Text = ""
    txtEspe2.Text = ""
    Text16 = ""
    Text17 = ""
    Text18 = ""
    dt1 = Date
    Grid4.Enabled = False
    Grid4.Visible = False
    text1.MaxLength = 10
    text1.MaxLength = 15
    Text3.MaxLength = 5
    Text4.MaxLength = 10
    Text6.MaxLength = 5
    
    Llenacombo2
    cmdAgregar.Enabled = True
    cmdBuscar.Enabled = True
    cmdModificar.Enabled = False
    cmdBusquedaClientes.Enabled = True
    CmdCalcula.Enabled = False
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
    Set Cotizaciones1 = Nothing
End Sub

Private Sub CabeceraGrid()
    Dim i       As Long
    Dim TPrenda As String
   
    If Check9.value = 1 Then
  
        With Grid2
            .FixedRows = 1
            .FixedCols = 1
            .ScrollBars = flexScrollBarBoth
            .AllowUserResizing = flexResizeColumns
            .Cols = 5                 ' Número de columnas, contando la cabecera
            .Rows = 2                   ' Número de filas, contando la cabecera
            ' el número de filas se asignará dinámicamente
            .ColWidth(0) = 500          ' El ancho de la columna 0
    
            ' Asignar los nombres de las cabeceras y el ancho de las columnas
            .TextArray(1) = "*"
            .ColWidth(1) = 1000
            .TextArray(2) = Space(8) & "Prenda"
            .ColWidth(2) = 1700
            .TextArray(3) = Space(5) & "T/Plano"
            .ColWidth(3) = 1700
            .TextArray(4) = "Polylana"
            .ColWidth(4) = 1600
    
            .ColAlignment(0) = flexAlignCenterCenter
            .ColAlignment(1) = flexAlignCenterCenter
            .ColAlignment(2) = flexAlignCenterCenter
            .ColAlignment(3) = flexAlignCenterCenter
            .ColAlignment(4) = flexAlignCenterCenter
    
            ' Mostrar los números en las filas
            For i = 1 To .Rows - 1
                .TextMatrix(i, 0) = i
            Next
    
        End With

        '/////////////////////////////////////////////////////////////////////////////////////////////
        '/////////////////////////////////////////////////////////////////////////////////////////////
    Else
   
        If Check7.value = 0 Then
   
            With Grid2
                .FixedRows = 1
                .FixedCols = 1
                .ScrollBars = flexScrollBarBoth
                .AllowUserResizing = flexResizeColumns
                .Cols = 10                ' Número de columnas, contando la cabecera
                .Rows = 2                   ' Número de filas, contando la cabecera
                ' el número de filas se asignará dinámicamente
                .ColWidth(0) = 500          ' El ancho de la columna 0
    
                ' Asignar los nombres de las cabeceras y el ancho de las columnas
                .TextArray(1) = "Cantidad"
                .ColWidth(1) = 900
                .TextArray(2) = "Coordinado"
                .ColWidth(2) = 1000
                .TextArray(3) = Space(5) & "Prenda"
                .ColWidth(3) = 1700
                .TextArray(4) = "Composicion"
                .ColWidth(4) = 1700
                .TextArray(5) = "Especificacion"
                .ColWidth(5) = 1700
                .TextArray(6) = "P.Unitario"
                .ColWidth(6) = 1400
                .TextArray(7) = "Mto.Adicional"
                .ColWidth(7) = 1500
                .TextArray(8) = "Importe"
                .ColWidth(8) = 1500
                .TextArray(9) = "Total"
                .ColWidth(9) = 1500
            
                .ColAlignment(0) = flexAlignCenterCenter
                .ColAlignment(1) = flexAlignCenterCenter
                .ColAlignment(2) = flexAlignCenterCenter
                .ColAlignment(3) = flexAlignLeftCenter
                .ColAlignment(4) = flexAlignCenterCenter
                .ColAlignment(5) = flexAlignCenterCenter
                .ColAlignment(6) = flexAlignCenterCenter
                .ColAlignment(7) = flexAlignCenterCenter
                .ColAlignment(8) = flexAlignCenterCenter
                .ColAlignment(9) = flexAlignCenterCenter
    
                ' Mostrar los números en las filas
                For i = 1 To .Rows - 1
                    .TextMatrix(i, 0) = i
                Next
    
                ' Esto indicará que es una nueva fila
                ' (asignarla a la primera columna de la última fila)
                .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
            End With

            '*************************************************************************************
            '***************************** Precio Especial ***************************************
            '*************************************************************************************

        Else
            Check7.value = 1
          
            With Grid2
                .FixedRows = 1
                .FixedCols = 1
                .ScrollBars = flexScrollBarBoth
                .AllowUserResizing = flexResizeColumns
                .Cols = 8                ' Número de columnas, contando la cabecera
                .Rows = 2                   ' Número de filas, contando la cabecera
                ' el número de filas se asignará dinámicamente
                .ColWidth(0) = 500          ' El ancho de la columna 0
    
                ' Asignar los nombres de las cabeceras y el ancho de las columnas
                .TextArray(1) = "Cantidad"
                .ColWidth(1) = 900
                .TextArray(2) = "Coordinado"
                .ColWidth(2) = 950
                .TextArray(3) = Space(5) & "Prenda"
                .ColWidth(3) = 1700
                .TextArray(4) = "Composicion"
                .ColWidth(4) = 1600
                .TextArray(5) = "Especificacion"
                .ColWidth(5) = 1600
                .TextArray(6) = "Precio Especial"
                .ColWidth(6) = 1600
                .TextArray(7) = "Total"
                .ColWidth(7) = 1600
            
                .ColAlignment(0) = flexAlignCenterCenter
                .ColAlignment(1) = flexAlignCenterCenter
                .ColAlignment(2) = flexAlignCenterCenter
                .ColAlignment(3) = flexAlignLeftCenter
                .ColAlignment(4) = flexAlignCenterCenter
                .ColAlignment(5) = flexAlignCenterCenter
                .ColAlignment(6) = flexAlignCenterCenter
                .ColAlignment(7) = flexAlignCenterCenter
            
                ' Mostrar los números en las filas
                For i = 1 To .Rows - 1
                    .TextMatrix(i, 0) = i
                Next
    
                ' Esto indicará que es una nueva fila
                ' (asignarla a la primera columna de la última fila)
                .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
            End With

        End If
    End If

End Sub

Private Sub CabeceraGrid4()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long

    If Check9.value = 1 And Check7.value = 1 Then

        '///////////////////////////////////////////////////////////////////////////////////
        '///////////////////////////////////////////////////////////////////////////////////
        With Grid4
            .FixedRows = 1
            .FixedCols = 1
            .ScrollBars = flexScrollBarBoth
            .AllowUserResizing = flexResizeColumns
            .Cols = 5                 ' Número de columnas, contando la cabecera
            .Rows = 2                   ' Número de filas, contando la cabecera
            ' el número de filas se asignará dinámicamente
            .ColWidth(0) = 500          ' El ancho de la columna 0

            ' Asignar los nombres de las cabeceras y el ancho de las columnas
            .TextArray(1) = "Cantidad"
            .ColWidth(1) = 750
            .TextArray(2) = Space(8) & "Prenda"
            .ColWidth(2) = 1600
            .TextArray(3) = Space(5) & "TPlano"
            .ColWidth(3) = 1500
            .TextArray(4) = "Polylana"
            .ColWidth(4) = 950

            ' Mostrar los números en las filas
            For i = 1 To .Rows - 1
                .TextMatrix(i, 0) = i
            Next

        End With

        '//////////////////////////////////////////////////
        '////////////////////////////////////////////////
    Else

        If Check7.value = 0 Then

            With Grid4
                .FixedRows = 1
                .FixedCols = 1
                .ScrollBars = flexScrollBarBoth
                .AllowUserResizing = flexResizeColumns
                .Cols = 10                 ' Número de columnas, contando la cabecera
                .Rows = 2                   ' Número de filas, contando la cabecera
                ' el número de filas se asignará dinámicamente
                .ColWidth(0) = 500          ' El ancho de la columna 0

                ' Asignar los nombres de las cabeceras y el ancho de las columnas
                .TextArray(1) = "Cantidad"
                .ColWidth(1) = 1000
                .TextArray(2) = "Coordinado"
                .ColWidth(2) = 1800
                .TextArray(3) = Space(5) & "Prenda"
                .ColWidth(3) = 1700
                .TextArray(4) = "Composicion"
                .ColWidth(4) = 1700
                .TextArray(5) = "Especificacion"
                .ColWidth(5) = 1700
                .TextArray(6) = "P.Unitario"
                .ColWidth(6) = 1400
                .TextArray(7) = "Mto.Adicional"
                .ColWidth(7) = 1500
                .TextArray(8) = "Importe"
                .ColWidth(8) = 1500
                .TextArray(9) = "Total"
                .ColWidth(9) = 1500

                ' Mostrar los números en las filas
                For i = 1 To .Rows - 1
                    .TextMatrix(i, 0) = i
                Next

            End With
    
            '****************************************************************************************
            '********************************* Precio Especial **************************************
            '*********************************cabecera Grid 4************************************

            Else: Check7.value = 1

            With Grid4
                .FixedRows = 1
                .FixedCols = 1
                .ScrollBars = flexScrollBarBoth
                .AllowUserResizing = flexResizeColumns
                .Cols = 8                 ' Número de columnas, contando la cabecera
                .Rows = 2                   ' Número de filas, contando la cabecera
                ' el número de filas se asignará dinámicamente
                .ColWidth(0) = 500          ' El ancho de la columna 0

                ' Asignar los nombres de las cabeceras y el ancho de las columnas
                .TextArray(1) = "Cantidad"
                .ColWidth(1) = 1200
                .TextArray(2) = "Coordinado"
                .ColWidth(2) = 1400
                .TextArray(3) = Space(5) & "Prenda"
                .ColWidth(3) = 1700
                .TextArray(4) = "Composicion"
                .ColWidth(4) = 1600
                .TextArray(5) = "Especificacion"
                .ColWidth(5) = 1600
                .TextArray(6) = "Precio Especial"
                .ColWidth(6) = 1600
                .TextArray(7) = "Total"
                .ColWidth(7) = 1600
     
                ' Mostrar los números en las filas
                For i = 1 To .Rows - 1
                    .TextMatrix(i, 0) = i
                Next

            End With

        End If
    End If

End Sub

Private Sub Grid2_Click()
    
    Grid2.CellBackColor = &HB49A78
    
End Sub

Private Sub Grid2_DblClick()
    ' Si es una nueva celda

    If Grid2.Enabled = False Then
        Exit Sub
    End If

    If Grid2.Enabled = True Then
        checar

        If Grid2.Enabled = False Then
            MsgBox "¿Antes de escribir seleccione un Tipo de Precio o un Precio a usar?", vbCritical, "Uniformes Altima "
            Exit Sub
        End If
    End If

    If Check9.value = 1 Then
        If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
            Grid2.ROW = Grid2.ROW '- 1
            Grid2.Col = Grid2.Col
        
            With Grid2
                .Rows = .Rows + 1
                .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
                .TextMatrix(.Rows - 1, 0) = cNuevaFila
            End With
        
            If Grid2.Col = 1 Then
                MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
            ElseIf Grid2.Col = 3 Then
                MSFlexGridEdit Grid2, Text21, 32 ' Simula un espacio.
            ElseIf Grid2.Col = 4 Then
                MSFlexGridEdit Grid2, Text20, 32 ' Simula un espacio.
            End If

        Else

            If Grid2.Col = 1 Then
                MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
            ElseIf Grid2.Col = 3 Then
                MSFlexGridEdit Grid2, Text21, 32 ' Simula un espacio.
            ElseIf Grid2.Col = 4 Then
                MSFlexGridEdit Grid2, Text20, 32 ' Simula un espacio.
            End If
        End If
 
    Else

        If Check7.value = 0 Then
            If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
                Grid2.ROW = Grid2.ROW '- 1
                Grid2.Col = Grid2.Col
        
                With Grid2
                    .Rows = .Rows + 1
                    .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
                    .TextMatrix(.Rows - 1, 0) = cNuevaFila
                End With
        
                If Grid2.Col = 1 Then
                    MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 2 Then
                    MSFlexGridEdit Grid2, Text7, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 3 Then
                    MSFlexGridEdit Grid2, Combo2, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 4 Then
                    MSFlexGridEdit Grid2, Combo3, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 5 Then
                    MSFlexGridEdit Grid2, Text21, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 7 Then
                    MSFlexGridEdit Grid2, Text20, 32 ' Simula un espacio.
                End If

            Else

                If Grid2.Col = 1 Then
                    MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 2 Then
                    MSFlexGridEdit Grid2, Text7, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 3 Then
                    MSFlexGridEdit Grid2, Combo2, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 4 Then
                    MSFlexGridEdit Grid2, Combo3, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 5 Then
                    MSFlexGridEdit Grid2, Text21, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 7 Then
                    MSFlexGridEdit Grid2, Text20, 32 ' Simula un espacio.
                End If
            End If
 
            Else: Check7.value = 1 ' son especiales con detalle

            If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
                Grid2.ROW = Grid2.ROW '- 1
                Grid2.Col = Grid2.Col
        
                With Grid2
                    .Rows = .Rows + 1
                    .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
                    .TextMatrix(.Rows - 1, 0) = cNuevaFila
                End With
        
                If Grid2.Col = 1 Then
                    MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 2 Then
                    MSFlexGridEdit Grid2, Text7, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 3 Then
                    MSFlexGridEdit Grid2, Combo2, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 4 Then
                    MSFlexGridEdit Grid2, Combo3, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 5 Then
                    MSFlexGridEdit Grid2, Text21, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 6 Then
                    MSFlexGridEdit Grid2, Text20, 32 ' Simula un espacio.
                End If

            Else

                If Grid2.Col = 1 Then
                    MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 2 Then
                    MSFlexGridEdit Grid2, Text7, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 3 Then
                    MSFlexGridEdit Grid2, Combo2, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 4 Then
                    MSFlexGridEdit Grid2, Combo3, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 5 Then
                    MSFlexGridEdit Grid2, Text21, 32 ' Simula un espacio.
                ElseIf Grid2.Col = 6 Then
                    MSFlexGridEdit Grid2, Text20, 32 ' Simula un espacio.
                End If
            End If
        End If
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    If Grid2.Enabled = False Then
        Exit Sub
    End If

    If Grid2.Enabled = True Then
        checar

        If Grid2.Enabled = False Then
            MsgBox "¿Antes de escribir seleccione una opción?", vbCritical, "Uniformes Altima "
            Exit Sub
        End If
    End If

    If Check9.value = 1 Then  'cotizacion general y especial
        If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then

            Grid2.ROW = Grid2.ROW
            Grid2.Col = Grid2.Col

            With Grid2
                .Rows = .Rows + 1
                .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
                .TextMatrix(.Rows - 1, 0) = cNuevaFila
            End With

            If Grid2.Col = 1 Then
                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then

                Else
                    MSFlexGridEdit Grid2, Text6, KeyAscii
                End If

            ElseIf Grid2.Col = 3 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then

                Else
                    MSFlexGridEdit Grid2, Text21, KeyAscii
                End If

            ElseIf Grid2.Col = 4 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then

                Else
                    MSFlexGridEdit Grid2, Text20, KeyAscii
                End If
            End If
    
        Else

            If Grid2.Col = 3 Then
                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then

                Else
                    MSFlexGridEdit Grid2, Text21, KeyAscii
                End If

            ElseIf Grid2.Col = 4 Then

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then

                Else
                    MSFlexGridEdit Grid2, Text20, KeyAscii
                End If
            End If
        End If

    Else
 
        If Check7.value = 0 Then

            ' Si es una nueva celda
            If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
                Grid2.ROW = Grid2.ROW '- 1
                Grid2.Col = Grid2.Col
        
                With Grid2
                    .Rows = .Rows + 1
                    .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
                    .TextMatrix(.Rows - 1, 0) = cNuevaFila
                End With
        
                If Grid2.Col = 1 Then
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text6, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 2 Then
            
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text7, KeyAscii
                    End If
            
                ElseIf Grid2.Col = 3 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Combo2, KeyAscii
                    End If
            
                ElseIf Grid2.Col = 4 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Combo3, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 5 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text21, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 7 Then
            
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text20, KeyAscii
                    End If
                End If
    
            Else
    
                If Grid2.Col = 1 Then
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text6, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 2 Then
            
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text7, KeyAscii
                    End If
            
                ElseIf Grid2.Col = 3 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Combo2, KeyAscii
                    End If
            
                ElseIf Grid2.Col = 4 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Combo3, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 5 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text21, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 7 Then
            
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text20, KeyAscii
                    End If
                End If
            End If
 
            Else: Check7.value = 1 ' cuando van a  ser especial detalle
 
            If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
                Grid2.ROW = Grid2.ROW
                Grid2.Col = Grid2.Col
        
                With Grid2
                    .Rows = .Rows + 1
                    .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
                    .TextMatrix(.Rows - 1, 0) = cNuevaFila
                End With
        
                If Grid2.Col = 1 Then
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text6, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 2 Then
            
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text7, KeyAscii
                    End If
            
                ElseIf Grid2.Col = 3 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Combo2, KeyAscii
                    End If
            
                ElseIf Grid2.Col = 4 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Combo3, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 5 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text21, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 6 Then
            
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text20, KeyAscii
                    End If
                End If

            Else
    
                If Grid2.Col = 1 Then
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text6, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 2 Then
            
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text7, KeyAscii
                    End If
            
                ElseIf Grid2.Col = 3 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Combo2, KeyAscii
                    End If
            
                ElseIf Grid2.Col = 4 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Combo3, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 5 Then

                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text21, KeyAscii
                    End If
        
                ElseIf Grid2.Col = 6 Then
            
                    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
                    Else
                        MSFlexGridEdit Grid2, Text20, KeyAscii
                    End If
                End If
            End If
        End If
    End If

End Sub

Sub grid2_GotFocus()
            
    If Check9.value = 1 Then
        If Text6.Visible = True Then
            Grid2 = Text6
            Text6.Visible = False
        ElseIf Text21.Visible = True Then
            Grid2 = Text21
            Text21.Visible = False
        ElseIf Text20.Visible = True Then
            Grid2 = Text20
            Text20.Visible = False
        Else

            If Text6.Visible = False Then
                Exit Sub
            ElseIf Text21.Visible = False Then
                Exit Sub
            ElseIf Text20.Visible = False Then
                Exit Sub
            End If
        End If
  
    Else
   
        If Text6.Visible = True Then
            Grid2 = Text6
            Text6.Visible = False
        ElseIf Text7.Visible = True Then
            Grid2 = Text7
            Text7.Visible = False
        ElseIf Combo2.Visible = True Then
            Grid2 = Combo2
            Combo2.Visible = False
        ElseIf Combo3.Visible = True Then
            Grid2 = Combo3
            Combo3.Visible = False
        ElseIf Text21.Visible = True Then
            Grid2 = Text21
            Text21.Visible = False
        ElseIf Text20.Visible = True Then
            Grid2 = Text20
            Text20.Visible = False
        Else

            If Text6.Visible = False Then
                Exit Sub
            ElseIf Text7.Visible = False Then
                Exit Sub
            ElseIf Combo2.Visible = False Then
                Exit Sub
            ElseIf Combo2.Visible = False Then
                Exit Sub
            ElseIf Text21.Visible = False Then
                Exit Sub
            ElseIf Text20.Visible = False Then
                Exit Sub
            End If
        End If
    End If

End Sub

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyF2 Then
    ElseIf KeyCode = vbKeyDelete Then

        If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados en blanco?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            BorrarFilas
        End If
    End If

End Sub

Sub grid2_LeaveCell()
     
    Grid2.CellBackColor = &H80000010
    
    If Check9.value = 1 Then
        If Text6.Visible = True Then
            Grid2 = Text6
            Text6.Visible = False
        ElseIf Text21.Visible = True Then
            Grid2 = Text21
            Text21.Visible = False
        ElseIf Text20.Visible = True Then
            Grid2 = Text20
            Text20.Visible = False
        Else

            If Text6.Visible = False Then
                Exit Sub
            ElseIf Text21.Visible = False Then
                Exit Sub
            ElseIf Text20.Visible = False Then
                Exit Sub
            End If
        End If
  
    Else
   
        If Text6.Visible = True Then
            Grid2 = Text6
            Text6.Visible = False
        ElseIf Text7.Visible = True Then
            Grid2 = Text7
            Text7.Visible = False
        ElseIf Combo2.Visible = True Then
            Grid2 = Combo2
            Combo2.Visible = False
        ElseIf Combo3.Visible = True Then
            Grid2 = Combo3
            Combo3.Visible = False
        ElseIf Text21.Visible = True Then
            Grid2 = Text21
            Text21.Visible = False
        ElseIf Text20.Visible = True Then
            Grid2 = Text20
            Text20.Visible = False
        Else

            If Text6.Visible = False Then
                Exit Sub
            ElseIf Text7.Visible = False Then
                Exit Sub
            ElseIf Combo2.Visible = False Then
                Exit Sub
            ElseIf Combo2.Visible = False Then
                Exit Sub
            ElseIf Text21.Visible = False Then
                Exit Sub
            ElseIf Text20.Visible = False Then
                Exit Sub
            End If
        End If
    End If

End Sub

Private Sub Grid2_Scroll()

    If Grid2.ColIsVisible(Grid2.Col) = False Then
        OcultarControles
        Exit Sub
    End If

    If Grid2.RowIsVisible(Grid2.ROW) = False Then
        OcultarControles
        Exit Sub
    End If

    If ControlVisible Then
    End If

End Sub

Sub EditKeyCode(MSFlexGrid As Control, _
                Edt As Control, _
                KeyCode As Integer, _
                Shift As Integer)

    checar
   
    Select Case KeyCode

        Case 27   ' ESC: ocultar, devuelve el enfoque a    'MSFlexGrid.
            Edt.Visible = False
            MSFlexGrid.SetFocus
            MSFlexGrid.CellBackColor = &HB49A78

        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            SiguienteCelda
      
            If Grid2.Enabled = True Then
                MSFlexGrid.SetFocus
                MSFlexGrid.CellBackColor = &HB49A78
            Else
                Exit Sub
            End If
        
        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            MSFlexGrid.CellBackColor = &HB49A78
      
        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            MSFlexGrid.CellBackColor = &HB49A78
      
        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.Col > MSFlexGrid.FixedCols Then
                MSFlexGrid.Col = MSFlexGrid.Col - 1
            End If

            MSFlexGrid.CellBackColor = &HB49A78
      
        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.Col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.Col = MSFlexGrid.Col + 1
            End If

            MSFlexGrid.CellBackColor = &HB49A78
      
    End Select

End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)
   
    If Check9.value = 1 Then

        ' Usar el carácter escrito.
        Select Case KeyAscii

                ' Un espacio significa modificar el texto actual.
            Case 0 To 32
                Edt = MSFlexGrid
                Edt.SelStart = 1000

                ' Otro carácter reemplaza el texto actual.
            Case Else

                If Grid2.Col = 3 Then

                    If KeyAscii <> 39 Then
                        Edt = Chr(KeyAscii)
                        Edt.SelStart = 1000
                    Else
                        KeyAscii = 0
                        Exit Sub
                    End If

                ElseIf Grid2.Col = 4 Then

                    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                        Edt = Chr(KeyAscii)
                        Edt.SelStart = 1000
                    Else
                        KeyAscii = 0
                        Exit Sub
                    End If

                Else
                    KeyAscii = 0
                    Exit Sub
                End If

        End Select
 
        If Check9.value = 1 Then
            Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
        End If

    Else

        ' Usar el carácter escrito.
        Select Case KeyAscii

                ' Un espacio significa modificar el texto actual.
            Case 0 To 32
                Edt = MSFlexGrid
                Edt.SelStart = 1000

                ' Otro carácter reemplaza el texto actual.
            Case Else

                If Grid2.Col = 1 Then
                    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                        Edt = Chr(KeyAscii)
                        Edt.SelStart = 1
                    Else
                        KeyAscii = 0
                        Exit Sub
                    End If

                ElseIf Grid2.Col = 2 Then

                    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                        Edt = Chr(KeyAscii)
                        Edt.SelStart = 1
                    Else
                        KeyAscii = 0
                        Exit Sub
                    End If

                ElseIf Grid2.Col = 3 Then

                    If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                        Exit Sub
                    Else

                        If KeyAscii <> 39 Then
                            Edt = Chr(KeyAscii)
                            Edt.SelStart = 1
                
                        Else
                            KeyAscii = 0
                            Exit Sub
                
                        End If
        
                    End If
            
                ElseIf Grid2.Col = 4 Then

                    If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                        Exit Sub
                    Else

                        If KeyAscii <> 39 Then
                            Edt = Chr(KeyAscii)
                            Edt.SelStart = 1
                
                        Else
                            KeyAscii = 0
                            Exit Sub
                
                        End If
        
                    End If

                ElseIf Grid2.Col = 5 Then

                    If KeyAscii <> 39 Then
                        Edt = Chr(KeyAscii)
                        Edt.SelStart = 1
                    Else
                        KeyAscii = 0
                        Exit Sub
                    End If

                ElseIf Grid2.Col = 6 Then

                    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            
                        Edt = Chr(KeyAscii)
                        Edt.SelStart = 1
                    Else
                        KeyAscii = 0
                        Exit Sub
                    End If

                ElseIf Grid2.Col = 7 Then

                    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                        Edt = Chr(KeyAscii)
                        Edt.SelStart = 1
                    Else
                        KeyAscii = 0
                        Exit Sub
                    End If
                End If

        End Select

        ' Mostrar Edt en la posición correcta.
         
        If Grid2.Col = 1 Or Grid2.Col = 2 Or Grid2.Col = 5 Or Grid2.Col = 7 Or Grid2.Col = 6 Then
            Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
        ElseIf Grid2.Col = 3 Then
            Combo2.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
            Combo2.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
        ElseIf Grid2.Col = 4 Then
            Combo3.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
            Combo3.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
        End If
    End If
  
    If Check9.value = 1 And Check7.value = 0 Then
   
    Else
        Edt.Visible = True
        Edt.SetFocus
    End If

End Sub

Private Sub SiguienteCelda()
    
    '///////////////////////////////////////////////////////////////////////////////////////////
    '///////////////////////////////////////////////////////////////////////////////////////////

    If Check9.value = 1 And Check7.value = 1 Then
  
        If Grid2.Col < Grid2.Cols - 1 Then
            Grid2.Col = Grid2.Col + 1
        Else
            Grid2.Col = 1

            If Grid2.ROW < Grid2.Rows - 1 Then
                Grid2.ROW = Grid2.ROW + 1
                Grid2.Col = Grid2.Col + 2
            End If
        End If
  
    ElseIf Check9.value = 1 And Check7.value = 0 Then
 
        '/////////////////////////////////////////////////////////////////////////////////////////////
        '////////////////////////////////////////////////////////////////////////////////////////////
    Else
  
        If Check7.value = 0 Then
  
            If Grid2.Col < Grid2.Cols - 3 Then
                If Grid2.Col = Grid2.Cols - 5 Then
                    Grid2.Col = Grid2.Col + 2
                Else
                    Grid2.Col = Grid2.Col + 1
                End If

            Else
                Grid2.Col = 1

                If Grid2.ROW < Grid2.Rows - 1 Then
                    Grid2.ROW = Grid2.ROW + 1
                End If
            End If

            Else: Check7.value = 1

            If Grid2.Col < Grid2.Cols - 2 Then
                Grid2.Col = Grid2.Col + 1
            Else
                Grid2.Col = 1

                If Grid2.ROW < Grid2.Rows - 1 Then
                    Grid2.ROW = Grid2.ROW + 1
                End If
            End If
        End If
    End If

End Sub

Private Sub BorrarFilas()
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
        Call usersesion.Consulta("Execute Consulta83 " & text1 & "," & n, mi_conexion, mi_recordset, False, False)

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
            
            Query = "Execute Eliminar5 "
            Query = Query & "" & text1 & ","
            Query = Query & "" & n & ""
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

            Grid2.RemoveItem n

            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta84 " & text1, mi_conexion, mi_recordset, False, False)

            Set Label56.DataSource = mi_recordset
            Label56.DataField = "Consecutivo"

            m = 1

            While Not mi_recordset.EOF

                'Actualiza de nuevo los datos de la Tabla TPedXMod
                Set mi_comando = New ADODB.Command
                Query = "Execute Actualizar20 "
                Query = Query & "" & text1.Text & ","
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
        Grid2.Col = 1
        Grid2.Col = Grid2.Col
        Grid2.ROW = Grid2.ROW
        Grid2.RowSel = Grid2.ROW
        Grid2.ColSel = Grid2.Col
    Next

End Sub

Private Sub OcultarControles()
    
    If Check9.value = 1 And Check7 = 1 Then
        Text7.Visible = False
        Text20.Visible = False
        Text21.Visible = False
    
    ElseIf Check9.value = 1 And Check7 = 0 Then
        Text7.Visible = False
        Text20.Visible = False
        Text21.Visible = False
        Text6.Visible = False
    
    Else
    
        Text6.Visible = False
        Text7.Visible = False
        Text20.Visible = False
        Text21.Visible = False
        Combo2.Visible = False
        Combo3.Visible = False
        Check10.Visible = False
        Check11.Visible = False
        Check12.Visible = False
        Check13.Visible = False
        Check14.Visible = False
        Check15.Visible = False
        Check16.Visible = False
        Check17.Visible = False
        Check18.Visible = False
        Check19.Visible = False
        Check20.Visible = False
        Check21.Visible = False
        Check22.Visible = False
        Check23.Visible = False
        Check24.Visible = False
        Check25.Visible = False
        Check26.Visible = False
        Check27.Visible = False
        Check28.Visible = False
        Check29.Visible = False
        Check30.Visible = False
        Check31.Visible = False
        Check32.Visible = False
        Check33.Visible = False
        Check34.Visible = False
        Check35.Visible = False
        Check36.Visible = False
        Check37.Visible = False
        Check38.Visible = False
        Check39.Visible = False
        Check40.Visible = False
        Check41.Visible = False
        Check42.Visible = False
        Check43.Visible = False
        Check44.Visible = False
        Check45.Visible = False
        Check46.Visible = False
        Check47.Visible = False
        Check48.Visible = False
        Check49.Visible = False
        Check50.Visible = False
        Check51.Visible = False
        Check52.Visible = False
        Check53.Visible = False
        Check54.Visible = False
        Check55.Visible = False
        Check56.Visible = False
        Check57.Visible = False
        Check58.Visible = False
        Check59.Visible = False
        Check60.Visible = False
    
    End If
  
End Sub

Private Sub combo2_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Combo3_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Combo4_KeyPress(KeyAscii As Integer)
End Sub

Private Sub Combo2_Change()
    Dim ret
    ret = SendMessage(Combo2.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo2))

    If ret >= 0 Then
        Combo2.ListIndex = ret
    Else
        Combo2.Text = ""
    End If

End Sub

Private Sub combo2_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Combo2_Validate (False)

        If nohay1 = 0 Then
            EditKeyCode Grid2, Combo2, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Combo2, KeyCode, Shift
    End If

End Sub

Private Sub Combo3_Change()
    Dim ret
    ret = SendMessage(Combo3.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo3))

    If ret >= 0 Then
        Combo3.ListIndex = ret
    Else
        Combo3.Text = ""
    End If

End Sub

Private Sub combo3_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Combo3_Validate (False)

        If nohay1 = 0 Then
            EditKeyCode Grid2, Combo3, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Combo3, KeyCode, Shift
    End If

End Sub

Private Sub Combo2_Validate(KeepFocus As Boolean)
    nohay = 0
    
    '//////////////////////////////////////////////////////////////////
    '//////////////////////////////////////////////////////////////////

    If Check9.value = 1 Then
    
    ElseIf Check9.value = 1 And Check7.value = 1 Then

        '////////////////////////////////////////////////////////////////////
        '////////////////////////////////////////////////////////////////////
    Else

        If Check7.value = 0 Then
   
            If Combo2 <> "" Then
                Grid2.TextMatrix(Grid2.ROW, 3) = Combo2.Text

                If Grid2.TextMatrix(Grid2.ROW, 3) <> "" Then

                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta85 '" & Grid2.TextMatrix(Grid2.ROW, 3) & "'", mi_conexion, mi_recordset, False, False)

                    Set Label61.DataSource = mi_recordset
                    Label61.DataField = "Prenda"
                    Label61 = Label61

                    If Not mi_recordset.EOF Then
                        Combo2.Text = Label61
                        nohay = 0

                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta86 '" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)

                        Combo3.Clear
                
                        Grid2.TextMatrix(Grid2.ROW, 4) = ""
                        Grid2.TextMatrix(Grid2.ROW, 5) = ""
                        Grid2.TextMatrix(Grid2.ROW, 6) = ""
                        Grid2.TextMatrix(Grid2.ROW, 7) = ""
                        Grid2.TextMatrix(Grid2.ROW, 8) = ""
                        Grid2.TextMatrix(Grid2.ROW, 9) = ""
                 
                        While Not mi_recordset.EOF
                            Me.Combo3.AddItem mi_recordset("Composicion").value
                            mi_recordset.MoveNext
                        Wend

                        mi_recordset.Close
                        Set mi_recordset = Nothing

                    Else
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        MsgBox "La prenda que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Uniformes Altima"
                        nohay = 1

                        If Combo2.Visible = True Then
                            KeepFocus = True
                        End If

                        Combo3.Clear
                
                        Grid2.TextMatrix(Grid2.ROW, 4) = ""
                        Grid2.TextMatrix(Grid2.ROW, 5) = ""
                        Grid2.TextMatrix(Grid2.ROW, 6) = ""
                        Grid2.TextMatrix(Grid2.ROW, 7) = ""
                        Grid2.TextMatrix(Grid2.ROW, 8) = ""
                        Grid2.TextMatrix(Grid2.ROW, 9) = ""
                    End If

                Else
                    nohay = 1
                    Combo3.Clear
            
                    Grid2.TextMatrix(Grid2.ROW, 4) = ""
                    Grid2.TextMatrix(Grid2.ROW, 5) = ""
                    Grid2.TextMatrix(Grid2.ROW, 6) = ""
                    Grid2.TextMatrix(Grid2.ROW, 7) = ""
                    Grid2.TextMatrix(Grid2.ROW, 8) = ""
                    Grid2.TextMatrix(Grid2.ROW, 9) = ""
            
                End If

            Else
                nohay = 1
                Combo3.Clear
        
                Grid2.TextMatrix(Grid2.ROW, 4) = ""
                Grid2.TextMatrix(Grid2.ROW, 5) = ""
                Grid2.TextMatrix(Grid2.ROW, 6) = ""
                Grid2.TextMatrix(Grid2.ROW, 7) = ""
                Grid2.TextMatrix(Grid2.ROW, 8) = ""
                Grid2.TextMatrix(Grid2.ROW, 9) = ""
            End If

            '***************************************************************************************
            '******************************** Precio Especial **************************************
            '***************************************************************************************

            Else: Check7.value = 1

            If Trim(Combo2) = "" Then
                nohay = 1

                If Combo2.Visible = True Then
                End If

            ElseIf Trim(Combo2) = "F" Or Trim(Combo2) = "P" Or Trim(Combo2) = "C" Or Trim(Combo2) = "A" Or Trim(Combo2) = "S" Or Trim(Combo2) = "B" Then
                nohay = 0
            Else

                nohay = 1

                If Combo2.Visible = True Then
                End If
            End If
    
            If Combo2 <> "" Then
                Grid2.TextMatrix(Grid2.ROW, 3) = Combo2.Text

                If Grid2.TextMatrix(Grid2.ROW, 3) <> "" Then

                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta87 '" & Grid2.TextMatrix(Grid2.ROW, 3) & "'", mi_conexion, mi_recordset, False, False)

                    Set Label61.DataSource = mi_recordset
                    Label61.DataField = "Prenda"
                    Label61 = Label61

                    If Not mi_recordset.EOF Then
                        Combo2.Text = Label61
                        nohay = 0

                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta88 '" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)

                        Combo3.Clear
                
                        Grid2.TextMatrix(Grid2.ROW, 4) = ""
                        Grid2.TextMatrix(Grid2.ROW, 5) = ""
                        Grid2.TextMatrix(Grid2.ROW, 6) = ""
                        Grid2.TextMatrix(Grid2.ROW, 7) = ""
                        While Not mi_recordset.EOF
                            Me.Combo3.AddItem mi_recordset("Composicion").value
                            mi_recordset.MoveNext
                        Wend

                        mi_recordset.Close
                        Set mi_recordset = Nothing

                    Else
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        MsgBox "La prenda que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Uniformes Altima"
                        nohay = 1

                        If Combo2.Visible = True Then
                            KeepFocus = True
                        End If

                        Combo3.Clear
               
                        Grid2.TextMatrix(Grid2.ROW, 4) = ""
                        Grid2.TextMatrix(Grid2.ROW, 5) = ""
                        Grid2.TextMatrix(Grid2.ROW, 6) = ""
                        Grid2.TextMatrix(Grid2.ROW, 7) = ""

                    End If

                Else
                    nohay = 1
                    Combo3.Clear
            
                    Grid2.TextMatrix(Grid2.ROW, 4) = ""
                    Grid2.TextMatrix(Grid2.ROW, 5) = ""
                    Grid2.TextMatrix(Grid2.ROW, 6) = ""
                    Grid2.TextMatrix(Grid2.ROW, 7) = ""
            
                End If

            Else
                nohay = 1
                Combo3.Clear
        
                Grid2.TextMatrix(Grid2.ROW, 4) = ""
                Grid2.TextMatrix(Grid2.ROW, 5) = ""
                Grid2.TextMatrix(Grid2.ROW, 6) = ""
                Grid2.TextMatrix(Grid2.ROW, 7) = ""
        
            End If
        End If
    End If

End Sub

Private Sub Combo3_Validate(KeepFocus As Boolean)
    Dim cantidad As Double, montoadic As Double
    nohay = 0

    '///////////////////////////////////////////////////////////////////
    '///////////////////////////////////////////////////////////////////

    If Check9.value = 1 And Check7.value = 1 Then
        '////////////////////////////////////////////////////////////////////
        '////////////////////////////////////////////////////////////////////
    Else

        If Check7.value = 0 Then
    
            If Trim(Combo3) = "" Then
                nohay = 1

                If Combo3.Visible = True Then
                End If

            ElseIf Trim(Combo3) = "P" Or Trim(Combo3) = "1" Then
                nohay = 0
            Else
    
                nohay = 1

                If Combo2.Visible = True Then
         
                End If
            End If
    
            If Combo3 <> "" Then

                Grid2.TextMatrix(Grid2.ROW, 4) = Combo3.Text

                If Grid2.TextMatrix(Grid2.ROW, 4) <> "" Then

                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta89 '" & Grid2.TextMatrix(Grid2.ROW, 4) & "'", mi_conexion, mi_recordset, False, False)

                    Set Label62.DataSource = mi_recordset
                    Label62.DataField = "Composicion"
                    Label62 = Label62

                    If Not mi_recordset.EOF Then

                        Combo3.Text = Label62
                        nohay = 0

                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        If Check1.value = 1 Then

                            If Check5.value = 1 Then
                                Set mi_recordset = New ADODB.Recordset
                                Call usersesion.Consulta("Execute Consulta90 '" & Grid2.TextMatrix(Grid2.ROW, 3) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)
 
                                Set Label65.DataSource = mi_recordset
                                Label65.DataField = "PLocalN"

                                mi_recordset.Close
                                Set mi_recordset = Nothing

                                If Label65 = "" Then
                                    Grid2.TextMatrix(Grid2.ROW, 6) = 0

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 7) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 7) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 7)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 8) = 0 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)
                                Else
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label65

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 7) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 7) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 7)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 8) = Label65 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)

                                End If

                            ElseIf Check6.value = 1 Then
                                Set mi_recordset = New ADODB.Recordset
                                Call usersesion.Consulta("Execute Consulta91 '" & Grid2.TextMatrix(Grid2.ROW, 3) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)

                                Set Label20.DataSource = mi_recordset
                                Label20.DataField = "PLocal"

                                mi_recordset.Close
                                Set mi_recordset = Nothing

                                If Label20 = "" Then
                                    Grid2.TextMatrix(Grid2.ROW, 6) = 0

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 7) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 7) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 7)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 8) = 0 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)

                                Else
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label20

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 7) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 7) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 7)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 8) = Label20 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)
                                End If
                            End If

                        ElseIf Check2.value = 1 Then

                            If Check5.value = 1 Then

                                Set mi_recordset = New ADODB.Recordset
                                Call usersesion.Consulta("Execute Consulta92 '" & Grid2.TextMatrix(Grid2.ROW, 3) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)

                                Set Label66.DataSource = mi_recordset
                                Label66.DataField = "PForaneoN"

                                mi_recordset.Close
                                Set mi_recordset = Nothing

                                If Label66 = "" Then
                                    Grid2.TextMatrix(Grid2.ROW, 6) = 0

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 7) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 7) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 7)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 8) = 0 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)
                                Else
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label66

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 7) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 7) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 7)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 8) = Label66 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)
                                End If

                            ElseIf Check6.value = 1 Then
                                Set mi_recordset = New ADODB.Recordset
                                Call usersesion.Consulta("Execute Consulta93 '" & Grid2.TextMatrix(Grid2.ROW, 3) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)

                                Set Label21.DataSource = mi_recordset
                                Label21.DataField = "PForaneo"

                                mi_recordset.Close
                                Set mi_recordset = Nothing

                                If Label21 = "" Then
                                    Grid2.TextMatrix(Grid2.ROW, 6) = 0

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 7) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 7) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 7)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 8) = 0 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)
                                Else
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label21

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 7) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 7) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 7)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 8) = Label21 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)
                                End If
                            End If

                        Else
                   
                            Grid2.TextMatrix(Grid2.ROW, 5) = ""
                            Grid2.TextMatrix(Grid2.ROW, 6) = ""
                            Grid2.TextMatrix(Grid2.ROW, 7) = ""
                            Grid2.TextMatrix(Grid2.ROW, 8) = ""
                            Grid2.TextMatrix(Grid2.ROW, 9) = ""
                    
                        End If

                    Else
                        MsgBox "La composición que escogio no existe", vbCritical, "Uniformes Altima"
             
                        Grid2.TextMatrix(Grid2.ROW, 5) = ""
                        Grid2.TextMatrix(Grid2.ROW, 6) = ""
                        Grid2.TextMatrix(Grid2.ROW, 7) = ""
                        Grid2.TextMatrix(Grid2.ROW, 8) = ""
                        Grid2.TextMatrix(Grid2.ROW, 9) = ""
                
                        If Combo3.Visible = True Then
                            KeepFocus = True
                        End If

                    End If

                End If

            Else
       
                Grid2.TextMatrix(Grid2.ROW, 5) = ""
                Grid2.TextMatrix(Grid2.ROW, 6) = ""
                Grid2.TextMatrix(Grid2.ROW, 7) = ""
                Grid2.TextMatrix(Grid2.ROW, 8) = ""
                Grid2.TextMatrix(Grid2.ROW, 9) = ""
        
            End If
    
            '**********************************************************************************
            '***************** precio especial
            '**********************************************************************************

            Else: Check7.value = 1

            If Trim(Combo3) = "" Then
                nohay = 1

                If Combo3.Visible = True Then
                End If

            ElseIf Trim(Combo3) = "P" Or Trim(Combo3) = "1" Then
                nohay = 0
            Else
    
                nohay = 1

                If Combo2.Visible = True Then
         
                End If
            End If
    
            If Combo3 <> "" Then

                Grid2.TextMatrix(Grid2.ROW, 4) = Combo3.Text

                If Grid2.TextMatrix(Grid2.ROW, 4) <> "" Then

                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta94 '" & Grid2.TextMatrix(Grid2.ROW, 4) & "'", mi_conexion, mi_recordset, False, False)

                    Set Label62.DataSource = mi_recordset
                    Label62.DataField = "Composicion"
                    Label62 = Label62

                    If Not mi_recordset.EOF Then

                        Combo3.Text = Label62
                        nohay = 0

                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        If Check1.value = 1 Then

                            If Check5.value = 1 Then
                                Set mi_recordset = New ADODB.Recordset
                                Call usersesion.Consulta("Execute Consulta95 '" & Grid2.TextMatrix(Grid2.ROW, 3) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)
 
                                Set Label65.DataSource = mi_recordset
                                Label65.DataField = "PLocalN"

                                mi_recordset.Close
                                Set mi_recordset = Nothing

                                If Label65 = "" Then
                                    Grid2.TextMatrix(Grid2.ROW, 6) = 0

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 6) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 6)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 6) = 0 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 6) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
                                Else
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label65

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 6) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 6)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label65 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)

                                End If

                            ElseIf Check6.value = 1 Then
                                Set mi_recordset = New ADODB.Recordset
                                Call usersesion.Consulta("Execute Consulta96 '" & Grid2.TextMatrix(Grid2.ROW, 3) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)

                                Set Label20.DataSource = mi_recordset
                                Label20.DataField = "PLocal"

                                mi_recordset.Close
                                Set mi_recordset = Nothing

                                If Label20 = "" Then
                                    Grid2.TextMatrix(Grid2.ROW, 6) = 0

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 6) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 6)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 6) = 0 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)

                                Else
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label20

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 6) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 6)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label20 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
                                End If
                            End If

                        ElseIf Check2.value = 1 Then

                            If Check5.value = 1 Then

                                Set mi_recordset = New ADODB.Recordset
                                Call usersesion.Consulta("Execute Consulta97 '" & Grid2.TextMatrix(Grid2.ROW, 3) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)

                                Set Label66.DataSource = mi_recordset
                                Label66.DataField = "PForaneoN"

                                mi_recordset.Close
                                Set mi_recordset = Nothing

                                If Label66 = "" Then
                                    Grid2.TextMatrix(Grid2.ROW, 6) = 0

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 6) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 6)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 5) = 0 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
                                Else
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label66

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 6) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 6)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label66 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
                                End If

                            ElseIf Check6.value = 1 Then
                                Set mi_recordset = New ADODB.Recordset
                                Call usersesion.Consulta("Execute Consulta98 '" & Grid2.TextMatrix(Grid2.ROW, 3) & "','" & Combo3.Text & "'", mi_conexion, mi_recordset, False, False)

                                Set Label21.DataSource = mi_recordset
                                Label21.DataField = "PForaneo"

                                mi_recordset.Close
                                Set mi_recordset = Nothing

                                If Label21 = "" Then
                                    Grid2.TextMatrix(Grid2.ROW, 6) = 0

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 6) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 6)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 5) = 0 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
                                Else
                            
                                    Grid2.TextMatrix(Grid2.ROW, 6) = Label21

                                    'Si la celda de cantidad esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                                        cantidad = 0
                                    Else
                                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                                    End If

                                    'Si la celda de Monto Adic. esta vacia
                                    If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                                        Grid2.TextMatrix(Grid2.ROW, 6) = 0
                                        montoadic = 0
                                    Else
                                        montoadic = Grid2.TextMatrix(Grid2.ROW, 6)
                                    End If

                                    'Se suma o resta el costo unitario con la Monto Adic
                                    Grid2.TextMatrix(Grid2.ROW, 5) = Label21 + montoadic

                                    'Se multiplica la cantidad por el costo unitario real
                                    Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
                                End If
                            End If

                        Else
                            Grid2.TextMatrix(Grid2.ROW, 5) = ""
                            Grid2.TextMatrix(Grid2.ROW, 6) = ""
                            Grid2.TextMatrix(Grid2.ROW, 7) = ""
                    
                        End If

                    Else
                        MsgBox "La composición que escogio no existe", vbCritical, "Uniformes Altima"
               
                        Grid2.TextMatrix(Grid2.ROW, 5) = ""
                        Grid2.TextMatrix(Grid2.ROW, 6) = ""
                        Grid2.TextMatrix(Grid2.ROW, 7) = ""
                
                        If Combo3.Visible = True Then
                            KeepFocus = True
                        End If

                    End If

                End If

            Else
       
                Grid2.TextMatrix(Grid2.ROW, 4) = ""
                Grid2.TextMatrix(Grid2.ROW, 5) = ""
                Grid2.TextMatrix(Grid2.ROW, 6) = ""
                Grid2.TextMatrix(Grid2.ROW, 7) = ""
        
            End If
        End If
    End If

End Sub

Private Sub Grid2_SelChange()
    Grid2.CellBackColor = &HB49A78
End Sub

Private Sub Text21_KeyPress(KeyAscii As Integer)
   
    If Text21.Text <> "" Then
     
    Else
   
        Text21.Text = "."
        Grid2.TextMatrix(Grid2.ROW, 5) = "0"
    End If
 
End Sub

Private Sub Text21_Validate(Cancel As Boolean)
    Dim cantidad As Double, preciounitario As Double, montoadic As Double

    '///////////////////////////////////////////////////////////////////
    '///////////////////////////////////////////////////////////////////

    If Check9.value = 1 And Check7.value = 1 Then

        If Text21.Text <> "" Then

            Dim cantidadguiones As Double

            cantidadguiones = InStr(2, Text21.Text, "-")

            If cantidadguiones <> 0 Then
                MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text21 <> "" Then
                    Text21.SelStart = 0
                    Text21.SelLength = Len(Text21.Text)
                Else
                End If

            ElseIf Not IsNumeric(Text21.Text) Then
                MsgBox "lo que introdujiste no es una cantidad valida" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text21 <> "" Then
                    Text21.SelStart = 0
                    Text21.SelLength = Len(Text21.Text)
                Else
                End If
        
            Else
        
            End If
        End If

    ElseIf Check9.value = 1 And Check7.value = 0 Then

        If Text21.Text <> "" Then
       
            cantidadguiones = InStr(2, Text21.Text, "-")

            If cantidadguiones <> 0 Then
                MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text21 <> "" Then
                    Text21.SelStart = 0
                    Text21.SelLength = Len(Text21.Text)
                Else
                End If

            ElseIf Not IsNumeric(Text21.Text) Then
                MsgBox "lo que introdujiste no es una cantidad valida" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text21 <> "" Then
                    Text21.SelStart = 0
                    Text21.SelLength = Len(Text21.Text)
                Else
                End If
        
            Else
        
            End If
        End If

        '///////////////////////////////////////////////////////
        '////////////////////////////////////////////////////////////////////
    Else

        If Check7.value = 0 Then
 
            If Text21.Text <> "" Then
              
                If Text21 <> "" Then
            
                    Text21.SelStart = 0
                    Text21.SelLength = Len(Text21.Text)
                Else
                End If

            Else

                If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 1) = 0
                    cantidad = 0
                Else
                    cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                End If
                       
                If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 6) = 0
                    preciounitario = 0
                Else
                    preciounitario = Grid2.TextMatrix(Grid2.ROW, 6)
                End If

                If Grid2.TextMatrix(Grid2.ROW, 5) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 5) = "."
                    Grid2.TextMatrix(Grid2.ROW, 7) = 0
                Else
           
                    Grid2.TextMatrix(Grid2.ROW, 7) = Text20.Text
                    Text20.Text = 0
                    montoadic = Text20.Text
                End If

                'Se suma o resta el costo unitario con la Monto Adic
                Grid2.TextMatrix(Grid2.ROW, 8) = preciounitario + montoadic

                'Se multiplica la cantidad por el costo unitario real
                Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)

            End If

            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
    
            Else
                Text20.Text = 0

                If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 1) = 0
                    cantidad = 0
                Else
                    cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                End If

                If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 6) = 0
                    preciounitario = 0
                Else
                    preciounitario = Grid2.TextMatrix(Grid2.ROW, 6)
                End If

                Grid2.TextMatrix(Grid2.ROW, 7) = Text20.Text
                montoadic = Text20.Text

                'Se suma o resta el costo unitario con la Monto Adic
                Grid2.TextMatrix(Grid2.ROW, 8) = preciounitario + montoadic

                'Se multiplica la cantidad por el costo unitario real
                Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)
            End If

            '*************************************************************************************
            '************************Precio Especial *********************************************
            '*************************************************************************************
            Else: Check7.value = 1

            If Text21.Text <> "" Then
      
                If Text21 <> "" Then
                    Text21.SelStart = 0
                    Text21.SelLength = Len(Text21.Text)
                Else
                End If

            Else

                If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 1) = 0
                    cantidad = 0
                Else
                    cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                End If

                If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 6) = 0
                    preciounitario = 0
                Else
                    preciounitario = Grid2.TextMatrix(Grid2.ROW, 6)
                End If
            
                If Grid2.TextMatrix(Grid2.ROW, 4) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 6) = 0
                Else
                    Grid2.TextMatrix(Grid2.ROW, 6) = Text20.Text
                    Text20 = 0
                    montoadic = Text20.Text
                End If

                'Se suma o resta el costo unitario con la Monto Adic
                Grid2.TextMatrix(Grid2.ROW, 6) = preciounitario + montoadic

                'Se multiplica la cantidad por el costo unitario real
                Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)

            End If

            If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
    
            Else
                Text20.Text = 0

                If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 1) = 0
                    cantidad = 0
                Else
                    cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                End If

                If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 6) = 0
                    preciounitario = 0
                Else
                    preciounitario = Grid2.TextMatrix(Grid2.ROW, 6)
                End If

                Grid2.TextMatrix(Grid2.ROW, 6) = Text20.Text
                montoadic = Text20.Text

                'Se suma o resta el costo unitario con la Monto Adic
                Grid2.TextMatrix(Grid2.ROW, 6) = preciounitario + montoadic

                'Se multiplica la cantidad por el costo unitario real
                Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            End If
        End If
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 46 Then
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

                If Check9.value = 1 Then
                Else
                    cmdCalcula_Click
                End If
             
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
            
                If Check9.value = 1 Then
                Else
                    cmdCalcula_Click
                End If
            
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

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text6_Validate(Cancel As Boolean)

    '//////////////////////////////////////////////////////////////////
    '///////////////////////////////////////////////////////////////////
    If Check9.value = 1 Then
    ElseIf Check9.value = 1 And Check7.value = 1 Then

        '///////////////////////////////////////////////////////////////////
        '////////////////////////////////////////////////////////////////////
    Else

        If Check7.value = 0 Then

            If Text6.Text <> "" Then
                If Grid2.TextMatrix(Grid2.ROW, 8) <> "" Then
                    Grid2.TextMatrix(Grid2.ROW, 9) = Text6.Text * Grid2.TextMatrix(Grid2.ROW, 8)
                    cmdCalcula_Click
                Else
                    Grid2.TextMatrix(Grid2.ROW, 9) = Text6.Text * 0
                End If

            Else
        
                Grid2.TextMatrix(Grid2.ROW, 9) = 0
            End If

            '************************************************************************************
            '***************** Precio Especial **************************************************
            '************************************************************************************

            Else: Check7.value = 1
    
            If Text6.Text <> "" Then
                If Grid2.TextMatrix(Grid2.ROW, 6) <> "" Then
                    Grid2.TextMatrix(Grid2.ROW, 7) = Text6.Text * Grid2.TextMatrix(Grid2.ROW, 6)
                    cmdCalcula_Click
           
                Else
                    Grid2.TextMatrix(Grid2.ROW, 7) = Text6.Text * 0
                End If

            Else
     
                Grid2.TextMatrix(Grid2.ROW, 7) = 0
            End If
        End If
    End If

End Sub

Private Sub Text20_Validate(KeepFocus As Boolean)
    Dim cantidad        As Double, preciounitario As Double, montoadic As Double, precioespecial As Double
    Dim cantidadguiones As Double

    '////////////////////////////////////////////////////////////////////
    '///////////////////////////////////////////////////////////////////

    If Check9.value = 1 And Check7.value = 1 Then

        If Text20.Text <> "" Then

            cantidadguiones = InStr(2, Text20.Text, "-")

            If cantidadguiones <> 0 Then
                MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text20 <> "" Then
                    KeepFocus = True
                    Text20.SelStart = 0
                    Text20.SelLength = Len(Text20.Text)
                    KeepFocus = True
                Else
                    KeepFocus = True
                End If

            ElseIf Not IsNumeric(Text20.Text) Then
                MsgBox "lo que introdujiste no es una cantidad valida" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text20 <> "" Then
                    KeepFocus = True
                    Text20.SelStart = 0
                    Text20.SelLength = Len(Text20.Text)
                    Exit Sub
                    KeepFocus = True
                Else
                    KeepFocus = True
                End If

            End If
        End If

    ElseIf Check9.value = 1 And Check7.value = 0 Then

        If Text20.Text <> "" Then

            cantidadguiones = InStr(2, Text20.Text, "-")

            If cantidadguiones <> 0 Then
                MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text20 <> "" Then
                    KeepFocus = True
                    Text20.SelStart = 0
                    Text20.SelLength = Len(Text20.Text)
                    KeepFocus = True
                Else
                    KeepFocus = True
                End If

            ElseIf Not IsNumeric(Text20.Text) Then
                MsgBox "lo que introdujiste no es una cantidad valida" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text20 <> "" Then
                    KeepFocus = True
                    Text20.SelStart = 0
                    Text20.SelLength = Len(Text20.Text)
                    Exit Sub
                    KeepFocus = True
                Else
                    KeepFocus = True
                End If

            End If
        End If

        '/////////////////////////////////////////////////////////////////
        '//////////////////////////////////////////////////////////////////
    Else

        If Check7.value = 0 Then

            If Text20.Text <> "" Then
       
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

                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                        cantidad = 0
                    Else
                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                    End If

                    If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                        Grid2.TextMatrix(Grid2.ROW, 6) = 0
                        preciounitario = 0
                    Else
                        preciounitario = Grid2.TextMatrix(Grid2.ROW, 6)
                    End If

                    Grid2.TextMatrix(Grid2.ROW, 7) = Text20.Text
                    montoadic = Text20.Text

                    'Se suma o resta el costo unitario con la Monto Adic
                    Grid2.TextMatrix(Grid2.ROW, 8) = preciounitario + montoadic

                    'Se multiplica la cantidad por el costo unitario real
                    Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)

                End If

            Else
                Text20.Text = 0

                If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 1) = 0
                    cantidad = 0
                Else
                    cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                End If

                If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 6) = 0
                    preciounitario = 0
                Else
                    preciounitario = Grid2.TextMatrix(Grid2.ROW, 6)
                End If

                Grid2.TextMatrix(Grid2.ROW, 7) = Text20.Text
                montoadic = Text20.Text

                'Se suma o resta el costo unitario con la Monto Adic
                Grid2.TextMatrix(Grid2.ROW, 8) = preciounitario + montoadic

                'Se multiplica la cantidad por el costo unitario real
                Grid2.TextMatrix(Grid2.ROW, 9) = cantidad * Grid2.TextMatrix(Grid2.ROW, 8)
            End If

            '***********************************************************************************
            '************************* Precio Especial *****************************************
            '***********************************************************************************

            Else: Check7.value = 1
 
            If Text20.Text <> "" Then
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

                    If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                        Grid2.TextMatrix(Grid2.ROW, 1) = 0
                        cantidad = 0
                    Else
                        cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                    End If

                    If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                        Grid2.TextMatrix(Grid2.ROW, 6) = 0
                        precioespecial = 0
                        Label26 = precioespecial
                
                    ElseIf precioespecial = Grid2.TextMatrix(Grid2.ROW, 6) Then
                
                    Else
              
                        Label26 = precioespecial
                
                    End If

                    Grid2.TextMatrix(Grid2.ROW, 6) = Text20.Text
                    montoadic = Text20.Text

                    'Se suma o resta el costo unitario con la Monto Adic
                    Grid2.TextMatrix(Grid2.ROW, 6) = precioespecial + montoadic

                    'Se multiplica la cantidad por el costo unitario real
                    Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)

                End If

            Else
                Text20.Text = 0

                If Grid2.TextMatrix(Grid2.ROW, 1) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 1) = 0
                    cantidad = 0
                Else
                    cantidad = Grid2.TextMatrix(Grid2.ROW, 1)
                End If

                If Grid2.TextMatrix(Grid2.ROW, 6) = "" Then
                    Grid2.TextMatrix(Grid2.ROW, 6) = 0
                    preciounitario = 0
                Else
                    preciounitario = Grid2.TextMatrix(Grid2.ROW, 6)
                End If

                Grid2.TextMatrix(Grid2.ROW, 6) = Text20.Text
                montoadic = Text20.Text

                'Se suma o resta el costo unitario con la Monto Adic
                Grid2.TextMatrix(Grid2.ROW, 6) = preciounitario + montoadic

                'Se multiplica la cantidad por el costo unitario real
                Grid2.TextMatrix(Grid2.ROW, 7) = cantidad * Grid2.TextMatrix(Grid2.ROW, 6)
            End If
        End If
    End If

End Sub
Sub Text6_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text6_Validate (False)

        If nohay1 = 0 Then
            EditKeyCode Grid2, Text6, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text6, KeyCode, Shift
    End If

End Sub

Sub Text7_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text7, KeyCode, Shift
End Sub

Sub Text21_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text21, KeyCode, Shift
End Sub

Sub Text20_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text20_Validate (False)

        If nohay1 = 0 Then
            EditKeyCode Grid2, Text20, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text20, KeyCode, Shift
    End If

End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)
    
    If Check7.value = 0 Then

        If KeyAscii = Asc(vbCr) Then
            If Text6.Text <> "" Then
                If Grid2.TextMatrix(Grid2.ROW, 8) <> "" Then
                    Grid2.TextMatrix(Grid2.ROW, 9) = Text6.Text * Grid2.TextMatrix(Grid2.ROW, 8)
                Else
                    Grid2.TextMatrix(Grid2.ROW, 9) = Text6.Text * 0
                End If

            Else
                Grid2.TextMatrix(Grid2.ROW, 1) = 0
                Grid2.TextMatrix(Grid2.ROW, 9) = 0
            End If

            KeyAscii = 0

        Else

            If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then

            Else
                KeyAscii = 0
            End If
        End If

        '*************************************************************************************
        '*********************** Precio Especial *********************************************
        '*************************************************************************************
    
        Else: Check7.value = 1
    
        If KeyAscii = Asc(vbCr) Then
            If Text6.Text <> "" Then
                If Grid2.TextMatrix(Grid2.ROW, 6) <> "" Then
                    Grid2.TextMatrix(Grid2.ROW, 7) = Text6.Text * Grid2.TextMatrix(Grid2.ROW, 6)
                Else
                    Grid2.TextMatrix(Grid2.ROW, 7) = Text6.Text * 0
                End If

            Else
                Grid2.TextMatrix(Grid2.ROW, 1) = 0
                Grid2.TextMatrix(Grid2.ROW, 7) = 0
            End If

            KeyAscii = 0
 
            ' Si se pulsa ESC, cancelar la edición
        ElseIf KeyAscii = vbKeyEscape Then
            KeyAscii = 0
            Text6.Visible = False
            ControlVisible = False
        Else

            If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        
            Else
                KeyAscii = 0
            End If
        End If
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

Private Sub Text7_KeyPress(KeyAscii As Integer)
    Dim cantidadguiones As Double
 
    If Check7.value = 0 Then
        If KeyAscii = Asc(vbCr) Then
            If Text7.Text <> "" Then
                If Grid2.TextMatrix(Grid2.ROW, 8) <> "" Then
                    Grid2.TextMatrix(Grid2.ROW, 9) = Text7.Text * Grid2.TextMatrix(Grid2.ROW, 8)
                Else
                    Grid2.TextMatrix(Grid2.ROW, 9) = Text7.Text * 0
                End If

            Else
          
                Grid2.TextMatrix(Grid2.ROW, 9) = 0
                Grid2.TextMatrix(Grid2.ROW, 2) = 0
            End If

            KeyAscii = 0

            ' Si se pulsa ESC, cancelar la edición
        ElseIf KeyAscii = vbKeyEscape Then
            KeyAscii = 0
            Text7.Visible = False
            ControlVisible = False
        Else

            If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            Else
                KeyAscii = 0
            End If
        End If
    
        '***************************************************************************************
        '*********************************** Precio Especial ***********************************
        '***************************************************************************************
        Else:

        If KeyAscii = Asc(vbCr) Then
            If Text7.Text <> "" Then
                If Grid2.TextMatrix(Grid2.ROW, 6) <> "" Then
                    Grid2.TextMatrix(Grid2.ROW, 7) = Text7.Text * Grid2.TextMatrix(Grid2.ROW, 6)
                Else
                    Grid2.TextMatrix(Grid2.ROW, 7) = Text7.Text * 0
                End If

            Else
            
                Grid2.TextMatrix(Grid2.ROW, 7) = 0
                Grid2.TextMatrix(Grid2.ROW, 2) = 0
            End If

            KeyAscii = 0

            ' Si se pulsa ESC, cancelar la edición
        ElseIf KeyAscii = vbKeyEscape Then
            KeyAscii = 0
            Text7.Visible = False
            ControlVisible = False
        Else

            If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            Else
                KeyAscii = 0
            End If
        End If
    End If
 
End Sub

Private Sub cmdAgregar_Click()
  
    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
        Dim i As Integer
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta99", mi_conexion, mi_recordset, False, False)

        If IsNull(mi_recordset("MAXIMO").value) Or mi_recordset("MAXIMO").value = "" Then
            text1.Text = 1
        Else
            text1.Text = mi_recordset("MAXIMO").value
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If text1.Text = "" Then
            MsgBox "Introduce un No. de Cotizacion", vbExclamation, "Uniformes Altima"
          
            Exit Sub
        End If
       
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta100 " & text1.Text, mi_conexion, mi_recordset, False, False)

        Set Label11.DataSource = mi_recordset
        Label11.DataField = "IdCotizacion"
        mi_recordset.Close
        Set mi_recordset = Nothing

        If text1.Text = "" Then
            MsgBox "Introduce el No. de Cotizacion .", vbExclamation + vbOKOnly
            text1.SetFocus
        Else

            If Label11 = "" Then
                cmdAgregar.Caption = "Cancelar"
                cmdAgregar.Picture = Picture3.Picture
                cmdAgregar.ToolTipText = "Cancelar"
                Text5.Enabled = True
                txtTitulo.Enabled = True
                txtEspe2.Enabled = True
                text1.Locked = True
                Grid2.Enabled = True
                Grid2.Visible = True
                dt1.Enabled = True
                Text5.Text = "* El pago será de 50% anticipo, 40% a la entrega, 10% en la entrega de composturas." & vbCrLf & _
                "* El tiempo de Entrega será de 45 días hábiles, a partir del anticipo, toma de tallas, modelos y colores autorizados por uds."
                dt1.ToolTipText = "La Fecha de Cotizacion es: " & Format(dt1, "dddd, d mmmm yyyy")
                
                Llenacombo1
                LlenaCombo5
               
                Check9.Enabled = True
                combo1.Enabled = True
                Combo5.Enabled = True
                Check1.Enabled = True
                Check2.Enabled = True
                Check3.Enabled = True
                Check8.Enabled = True
                Check4.Enabled = True
                Check5.Enabled = True
                Check6.Enabled = True
                Check7.Enabled = True
                cmdBuscar.Enabled = False
                CmdCalcula.Enabled = True
                cmdGuardar.Enabled = True
                cmdBusquedaClientes.Enabled = False
                cmdCerrar.Enabled = False
                CabeceraGrid
                validacheck9

                Grid2.ROW = Grid2.ROW
                Grid2.Col = Grid2.Col

                ' Mostrar los números en las filas
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next

                ' Esto indicará que es una nueva fila
                ' (asignarla a la primera columna de la última fila)
                Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila

            Else
                MsgBox "El No. de Cotizacion ya existe, no se puede agregar", vbCritical, "Error al Agregar la Cotización"
                text1.Text = ""
                text1.SetFocus
                Check9.Enabled = False
            End If
        End If

        'Si se desea Cancelar se cambian las propiedades de los controles
  
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        Salte = 7
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        
        text1.Locked = False
        Text2.Enabled = False
        Text3.Enabled = False
        Text4.Enabled = False
        Text5.Enabled = False
        txtTitulo.Enabled = False
        txtEspe2.Enabled = False
        Text8.Enabled = False
        Grid2.Enabled = False
        Grid2.Visible = False
        dt1.Enabled = False
        combo1.Clear
        Combo5.Clear
        Check9.Enabled = False
        Check9.value = 0
        Llenacombo1
        LlenaCombo5
        
        combo1.Enabled = False
        Combo5.Enabled = False
        Check1.value = 0
        Check2.value = 0
        Check3.value = 0
        Check8.value = 0
        Check4.value = 0
        Check5.value = 0
        Check6.value = 0
        Check7.value = 0
        Check1.Enabled = False
        Check2.Enabled = False
        Check3.Enabled = False
        Check8.Enabled = False
        Check4.Enabled = False
        Check5.Enabled = False
        Check6.Enabled = False
        Check7.Enabled = False
        Check9.Enabled = False
        text1.Text = ""
        Text3.Text = 0
        Text2.Text = 0
        Text4.Text = 0
        Text5.Text = ""
        txtTitulo.Text = ""
        txtEspe2.Text = ""
        Text8.Text = 0
        Text16.Text = 0
        Text17.Text = 0
        Text18.Text = 0
        dt1 = Date
        dt1.ToolTipText = "La Fecha de Cotizacion es: " & Format(dt1, "dddd, d mmmm yyyy")
        Grid4.Enabled = False
        Grid4.Visible = False
        
        OcultarControles
        
        cmdAgregar.Enabled = True
        cmdBuscar.Enabled = True
        cmdBusquedaClientes.Enabled = True
        cmdModificar.Enabled = False
        CmdCalcula.Enabled = False
        cmdGuardar.Enabled = False
        cmdEliminar.Enabled = False
        cmdCerrar.Enabled = True
        text1.SetFocus

        i = 1
       
        On Error Resume Next

        For i = 1 To Grid2.Rows - 1

            If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Or Grid2.TextMatrix(i, 8) <> "" Or Grid2.TextMatrix(i, 9) <> "" Then
                Grid2.Clear
                Grid2.TextMatrix(0, 1) = "Cantidad"
                Grid2.TextMatrix(0, 2) = "Coordinado"
                Grid2.TextMatrix(0, 3) = "Prenda"
                Grid2.TextMatrix(0, 4) = "Composición"
                Grid2.TextMatrix(0, 5) = "Especificacion"
                Grid2.TextMatrix(0, 6) = "Precio Unitario"
                Grid2.TextMatrix(0, 7) = "MAdicional"
                Grid2.TextMatrix(0, 8) = "Importe"
                Grid2.TextMatrix(0, 9) = "Total"
            End If

        Next

        Grid2.Enabled = False
        Grid2.Visible = False
    End If

End Sub

Private Sub cmdBuscar_Click()
    Dim a As Integer
    VBuscar = 1
    valida = 1
       
    If text1.Text = "" Then
        MsgBox "Introduce un numero de Cotizacion  a buscar", vbExclamation + vbOKOnly
        text1.SetFocus
    Else
        'Consulta para saber si el No. Factura existe
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta101 " & text1, mi_conexion, mi_recordset, False, False)

        'Si no existe
        If Not mi_recordset.EOF Then
            mi_recordset.Close
            Set mi_recordset = Nothing

            If Left(cmdBuscar.Caption, 7) = "&Buscar" Then

                'Consulta para traer los registros de la bd
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta102 " & text1, mi_conexion, mi_recordset, False, False)
                   
                'Si no hay registros
                If mi_recordset.BOF Then
                    MsgBox "La Cotizacion No: " & text1 & " que busca no existe", vbCritical, "Error al buscar la Cotización"
                    text1.SetFocus
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                Else
                    'Si hay registros
                    cmdBuscar.Caption = "Cancelar"
                    cmdBuscar.Picture = Picture3.Picture
                    cmdBuscar.ToolTipText = "Cancelar"
                    text1.Locked = True
                    Text5.Enabled = True
                    txtTitulo.Enabled = True
                    txtEspe2.Enabled = True
                    Label58.Visible = True
                    Grid2.Enabled = True
                    Grid2.Visible = True
                    dt1.Enabled = True
                   
                    LlenaCombo5
                    
                    combo1.Enabled = True
                    Combo5.Enabled = True
                    Check1.Enabled = True
                    Check2.Enabled = True
                    Check3.Enabled = True
                    Check8.Enabled = True
                    Check4.Enabled = True
                    Check5.Enabled = True
                    Check6.Enabled = True
                    Check7.Enabled = True
                    Check9.Enabled = True
                    cmdAgregar.Enabled = False
                    cmdModificar.Enabled = True
                    CmdCalcula.Enabled = True
                    cmdGuardar.Enabled = False
                    cmdBusquedaClientes.Enabled = False
                    cmdEliminar.Enabled = True
                    cmdCerrar.Enabled = False
                    CabeceraGrid
            
                    'Llena los datos de la consulta en cada control
                    dt1 = mi_recordset("FCotizacion").value
                    dt1.ToolTipText = "La Fecha de Cotizacion es: " & Format(dt1, "dddd, d mmmm yyyy")
                    Combo5.Text = Trim(mi_recordset("Impuesto1").value)
                    Impuesto1Id = mi_recordset("Impuesto1Id").value
                   
                    Set Label30.DataSource = mi_recordset
                    Label30.DataField = "NumCliente"
                    Set Label60.DataSource = mi_recordset
                    Label60.DataField = "NomCliente"
                    Set Label72.DataSource = mi_recordset
                    Label72.DataField = "Plocall"
                    Set Label78.DataSource = mi_recordset
                    Label78.DataField = "sd1"
                    Set Label15.DataSource = mi_recordset
                    Label15.DataField = "DesPorc"
                    Set Label24.DataSource = mi_recordset
                    Label24.DataField = "especial1"
                    Set Label81.DataSource = mi_recordset
                    Label81.DataField = "FCAnterior"
                    Set Label64.DataSource = mi_recordset
                    Label64.DataField = "PNuevos"
                    Set Label58.DataSource = mi_recordset
                    Label58.DataField = "anticipo"
                    Text3 = mi_recordset("CantPorc").value
                    Text4 = mi_recordset("CantMont").value
                    Text16 = mi_recordset("Subtotal1").value
                    Text17 = mi_recordset("Iva").value
                    Text18 = mi_recordset("Totalcotiza").value
                    Text8 = mi_recordset("anticipo").value
                    Label81 = mi_recordset("FCAnterior").value
                    
                    DTPicker2 = dt1 ' para guardar la fecha anterior
                   
                    If IsNull(mi_recordset("Observaciones").value) Then
                        Text5 = "."
                    Else
                        Text5 = mi_recordset("Observaciones").value
                    End If
                    
                    If IsNull(mi_recordset("Titulo").value) Then
                        txtTitulo = "."
                    Else
                        txtTitulo = mi_recordset("Titulo").value
                    End If
                    
                    If IsNull(mi_recordset("espe2").value) Then
                        txtEspe2 = "."
                    Else
                        txtEspe2 = mi_recordset("espe2").value
                    End If
                    
                    Set Label12.DataSource = mi_recordset
                    Label12.DataField = "NomCliente"
                    combo1.Text = Label12
                    
                    If Label78 = 1 Then
                        Check9.value = 1
                    End If

                    If Label24 = 1 Then
                        Check7.value = 1
                                       
                    Else
                                      
                        If Label15 = 1 Then
                            Check3.value = 1
                        Else
                            Check4.value = 1
                        End If
                    
                        If Label72 = 1 Then
                            Check1.value = 1
                        Else
                            Check2.value = 1
                                      
                        End If
                    
                        If Label64 = 1 Then
                            Check5.value = 1
                        Else
                            Check6.value = 1
                        End If
            
                        If Label58 <> 0 Then
                            Check8.value = 1
                        End If
                                   
                    End If
           
                    If Check9.value = 1 And Check7.value = 0 Then 'sin detalle y sin especial
                        Text3.Enabled = False
                        Text4.Enabled = False
                        
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta103 " & text1, mi_conexion, mi_recordset, False, False)
                    
                        q = Grid2.Rows - 1

                        If Not mi_recordset.EOF Then
                            If mi_recordset("Prenda") = "Todos" Then
                        
                                For i = 1 To Grid2.Rows - 1
                                
                                    Me.Controls("Check" & q).value = 1
                                    q = q + 1
                                
                                Next
                         
                            Else
                            
                                For i = 1 To Grid2.Rows - 1

                                    If mi_recordset("Prenda") <> Grid2.TextMatrix(i, 2) Then
                                        Me.Controls("Check" & q).value = 1
                                    Else
                                        Me.Controls("Check" & q).value = 0
                                        mi_recordset.MoveNext
                                    End If
                                    
                                    If mi_recordset.EOF = False Then
                                        q = q + 1
                                    Else

                                        If q = 19 Then
                                            Exit For
                                        Else
                                            i = i + 1
                                            q = q + 1

                                            For a = i To Grid2.Rows - 1
                                                Me.Controls("Check" & q).value = 1
                                                q = q + 1
                                            Next

                                            Exit For
                                        End If
                                    End If

                                Next

                            End If
                        
                            q = Grid2.Rows - 1
                        End If
                
                    ElseIf Check9.value = 1 And Check7.value = 1 Then 'sin detalle y especial

                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta104 " & text1, mi_conexion, mi_recordset, False, False)

                        q = Grid2.Rows - 1
                        While Not mi_recordset.EOF

                            If mi_recordset("Seleccion") = 1 Then

                                For i = 1 To Grid2.Rows - 1

                                    If mi_recordset("Prenda") = Grid2.TextMatrix(i, 2) Then
                                        Grid2.TextMatrix(i, 3) = mi_recordset("Tplano").value
                                        Grid2.TextMatrix(i, 4) = mi_recordset("Polylana").value
                                        Grid2.TextMatrix(i, 1) = mi_recordset("coordinado").value
                                        Me.Controls("Check" & q).value = 1

                                    End If

                                    q = q + 1
                              
                                Next

                                '
                            End If

                            mi_recordset.MoveNext
                            q = Grid2.Rows - 1
                       
                        Wend
                
                    Else 'con detalle
    
                        If Check7.value = 1 Then 'especial
                            If Label15 = 1 Then
                                Check4.Enabled = False
                                Check3.value = 1
         
                            Else
                                Check3.Enabled = False
                                Check4.value = 1
                            End If
                        End If

                        CargaGrid2
                    End If
                End If

                'Si se desea Cancelar se cambian las propiedades de los controles
            ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                text1.Locked = False
                Text2.Enabled = False
                Text3.Enabled = False
                Text4.Enabled = False
                Text5.Enabled = False
                txtTitulo.Enabled = False
                txtEspe2.Enabled = False
                Text8.Enabled = False
                Grid2.Enabled = False
                Grid2.Visible = False
                dt1.Enabled = False
                CmdCalcula.Enabled = False
                combo1.Clear
                Combo5.Clear
                Llenacombo1
                LlenaCombo5
                combo1.Enabled = False
                Combo5.Enabled = False
                Check1.value = 0
                Check2.value = 0
                Check3.value = 0
                Check8.value = 0
                Check4.value = 0
                Check5.value = 0
                Check6.value = 0
                Check10.value = 0
                Check11.value = 0
                Check12.value = 0
                Check13.value = 0
                Check14.value = 0
                Check15.value = 0
                Check16.value = 0
                Check17.value = 0
                Check18.value = 0
                Check19.value = 0
                Check20.value = 0
                Check21.value = 0
                Check22.value = 0
                Check23.value = 0
                Check24.value = 0
                Check25.value = 0
                Check26.value = 0
                Check27.value = 0
                Check28.value = 0
                Check29.value = 0
                Check30.value = 0
                Check31.value = 0
                Check32.value = 0
                Check33.value = 0
                Check34.value = 0
                Check35.value = 0
                Check36.value = 0
                Check37.value = 0
                Check38.value = 0
                Check39.value = 0
                Check40.value = 0
                Check9 = 0
                Check7.value = 0
                Check1.Enabled = False
                Check2.Enabled = False
                Check3.Enabled = False
                Check8.Enabled = False
                Check4.Enabled = False
                Check5.Enabled = False
                Check6.Enabled = False
                Check7.Enabled = False
                Check7.Enabled = False
                Check10.Visible = False
                Check11.Visible = False
                Check12.Visible = False
                Check13.Visible = False
                Check14.Visible = False
                Check15.Visible = False
                Check16.Visible = False
                Check17.Visible = False
                Check18.Visible = False
                Check19.Visible = False
                Check20.Visible = False
                Check21.Visible = False
                Check22.Visible = False
                Check23.Visible = False
                Check24.Visible = False
                Check25.Visible = False
                Check26.Visible = False
                Check27.Visible = False
                Check28.Visible = False
                Check29.Visible = False
                Check30.Visible = False
                Check31.Visible = False
                Check32.Visible = False
                Check33.Visible = False
                Check34.Visible = False
                Check35.Visible = False
                Check36.Visible = False
                Check37.Visible = False
                Check38.Visible = False
                Check39.Visible = False
                Check40.Visible = False
                Check9.Enabled = False
                text1.Text = ""
                Text16 = ""
                Text17 = ""
                Text18 = ""
                Text3.Text = 0
                Text4.Text = 0
                Text5.Text = ""
                txtTitulo = ""
                txtEspe2 = ""
                Text8.Text = 0
                Label58.Visible = False
                dt1 = Date
                dt1.ToolTipText = "La Fecha de Cotizacion es: " & Format(dt1, "dddd, d mmmm yyyy")
                Grid4.Enabled = False
                Grid4.Visible = False
                OcultarControles
                cmdAgregar.Enabled = True
                cmdBuscar.Enabled = True
                cmdModificar.Enabled = False
                cmdBusquedaClientes.Enabled = True
                CmdCalcula.Enabled = False
                cmdGuardar.Enabled = False
                cmdEliminar.Enabled = False
                cmdCerrar.Enabled = True
                limpia
                text1.SetFocus

                i = 1
                
                On Error Resume Next

                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Or Grid2.TextMatrix(i, 8) <> "" Or Grid2.TextMatrix(i, 9) <> "" Then
                        On Error Resume Next
                        Grid2.Clear
                        Grid2.TextMatrix(0, 1) = "Cantidad"
                        Grid2.TextMatrix(0, 2) = "Coordinado"
                        Grid2.TextMatrix(0, 3) = "Prenda"
                        Grid2.TextMatrix(0, 4) = "Composición"
                        Grid2.TextMatrix(0, 5) = "Especificacion"
                        Grid2.TextMatrix(0, 6) = "PUnitario"
                        Grid2.TextMatrix(0, 7) = "MAdicional"
                        Grid2.TextMatrix(0, 8) = "Importe"
                        Grid2.TextMatrix(0, 9) = "Total"
                    
                    End If

                Next

                Grid2.Enabled = False
                Grid2.Visible = False
        
            End If

        Else
            MsgBox "El No. de Cotizacion no existe, verifique que escribio correctamente el No. de Cotizacion", vbCritical, "Error Grave"
            mi_recordset.Close
            Set mi_recordset = Nothing
            text1.Text = ""
            text1.SetFocus
        End If
    End If

End Sub

Public Sub CargaGrid2()
    Dim temp As Integer
    Dim i    As Integer

    If Check9.value = 1 Then
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta105 " & text1, mi_conexion, mi_recordset, False, False)

        Set Label35.DataSource = mi_recordset
        Label35.DataField = "Prenda"
        Set Label36.DataSource = mi_recordset
        Label36.DataField = "Composicion"
        Set Label39.DataSource = mi_recordset
        Label39.DataField = "Tplano"
        Set Label37.DataSource = mi_recordset
        Label37.DataField = "Polylana"

        i = 1

        While Not mi_recordset.EOF
            Grid2.TextMatrix(i, 1) = Label35  'Prenda
            Grid2.TextMatrix(i, 2) = Label36  'Composicion
            Grid2.TextMatrix(i, 3) = Label39  'Especificacion
            Grid2.TextMatrix(i, 4) = Label37  'Precio Unit
            mi_recordset.MoveNext
            i = i + 1
        Wend

        mi_recordset.Close
        Set mi_recordset = Nothing

        ' Mostrar los números en las filas
        For i = 1 To Grid2.Rows - 1
            Grid2.TextMatrix(i, 0) = i
        Next

        Grid2.ROW = Grid2.Rows
        Grid2.Col = Grid2.Col

        ' Si es una nueva celda
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With

    ElseIf Check9.value = 1 And Check7.value = 1 Then

    Else
 
        If Check7.value = 0 Then
    
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta106 " & text1, mi_conexion, mi_recordset, False, False)

            Set Label80.DataSource = mi_recordset
            Label80.DataField = "Cantidad"
            Set Label34.DataSource = mi_recordset
            Label34.DataField = "Coordinado"
            Set Label35.DataSource = mi_recordset
            Label35.DataField = "Prenda"
            Set Label36.DataSource = mi_recordset
            Label36.DataField = "Composicion"
            Set Label39.DataSource = mi_recordset
            Label39.DataField = "especificacion"
            Set Label37.DataSource = mi_recordset
            Label37.DataField = "PUnitario"
            Set Label38.DataSource = mi_recordset
            Label38.DataField = "MAdicional"
            Set Label68.DataSource = mi_recordset
            Label68.DataField = "Importe"
            Set Label10.DataSource = mi_recordset
            Label10.DataField = "total"
            Grid2.Rows = mi_recordset.RecordCount + 1

            i = 1

            While Not mi_recordset.EOF
                Grid2.TextMatrix(i, 1) = Label80  'Cantidad
                Grid2.TextMatrix(i, 2) = Label34  'Cantidad
                Grid2.TextMatrix(i, 3) = Label35  'Prenda
                Grid2.TextMatrix(i, 4) = Label36  'Composicion
                Grid2.TextMatrix(i, 5) = Label39  'Especificacion
                Grid2.TextMatrix(i, 6) = Label37  'Precio Unit
                Grid2.TextMatrix(i, 7) = Label38  'MontoAdicional
                Grid2.TextMatrix(i, 8) = Label68  'total
                Grid2.TextMatrix(i, 9) = Label10  'ImporteNeto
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
            Grid2.Col = Grid2.Col

            ' Si es una nueva celda
            With Grid2
                .Rows = .Rows + 1
                .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
                .TextMatrix(.Rows - 1, 0) = cNuevaFila
            End With

            Else: Check7.value = 1

            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta107 " & text1, mi_conexion, mi_recordset, False, False)

            Set Label80.DataSource = mi_recordset
            Label80.DataField = "Cantidad"
            Set Label34.DataSource = mi_recordset
            Label34.DataField = "Coordinado"
            Set Label35.DataSource = mi_recordset
            Label35.DataField = "Prenda"
            Set Label36.DataSource = mi_recordset
            Label36.DataField = "Composicion"
            Set Label39.DataSource = mi_recordset
            Label39.DataField = "especificacion"
            Set Label37.DataSource = mi_recordset
            Label37.DataField = "PUnitario"
            Set Label38.DataSource = mi_recordset
            Label38.DataField = "total"
    
            Grid2.Rows = mi_recordset.RecordCount + 1

            i = 1

            While Not mi_recordset.EOF
                Grid2.TextMatrix(i, 1) = Label80  'Cantidad
                Grid2.TextMatrix(i, 2) = Label34  'Cantidad
                Grid2.TextMatrix(i, 3) = Label35  'Prenda
                Grid2.TextMatrix(i, 4) = Label36  'Composicion
                Grid2.TextMatrix(i, 5) = Label39  'Especificacion
                Grid2.TextMatrix(i, 6) = Label37  'Precio Unit
                Grid2.TextMatrix(i, 7) = Label38  'PEspecial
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
            Grid2.Col = Grid2.Col

            ' Si es una nueva celda
            With Grid2
                .Rows = .Rows + 1
                .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
                .TextMatrix(.Rows - 1, 0) = cNuevaFila
            End With

        End If
    End If

End Sub

Private Sub cmdGuardar_Click()
    Dim i, c, x As Long
    Salte = 7 ' se le da valor de siete para que no mande el mensaje de
    ' eliminar los registros al momento en que se le da un clic en Guardar

    If Check9.value = 1 And Check7.value = 0 Then 'sin detalle y sin especial

        If text1.Text = "" Or cmdBuscar.Enabled = True Then
            MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
            text1.SetFocus
        Else

            If cmdGuardar.Enabled = True Then
                'Consulta para saber si la Cotizacion ya esta guardada
        
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta108 " & text1, mi_conexion, mi_recordset, False, False)
         
                Set Label25.DataSource = mi_recordset
                Label25.DataField = "IdCotizacion"
         
                mi_recordset.Close
                Set mi_recordset = Nothing

                'Si ya esta guardada
                If Label25 <> "" Then
                    MsgBox ("El No. de Cotizacion ya existe, no se puede Guardar"), vbCritical, "Error al Guardar la Factura"

                Else   'Si no esta guardada
                    'Consulta para saber si el anticipo no es cancelado
            
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta109 " & text1.Text, mi_conexion, mi_recordset, False, False)

                    'Si no esta canceldo
                    If mi_recordset.EOF Then
                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        'Consulta para saber si el anticipo no ha sido impreso
                
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta110 " & text1.Text, mi_conexion, mi_recordset, False, False)
               
                        'si no ha sido impreso
                        If mi_recordset.EOF Then
                            mi_recordset.Close
                            Set mi_recordset = Nothing

                            rellena

                            If combo1.Text = "" Then
                                MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
                                combo1.SetFocus
                                Salir = 1
                                Exit Sub

                            ElseIf Check1.value = 0 And Check2.value = 0 Then
                                MsgBox "Seleccione el Tipo de Precio", vbInformation + vbOKOnly
                                Check1.SetFocus
                                Salir = 1
                                Exit Sub

                            ElseIf dt1 = "" Then
                                MsgBox "Proporcione la fecha de Cotizacion", vbInformation + vbOKOnly
                                dt1.SetFocus
                                Salir = 1
                                Exit Sub
                            Else

                                If Label30 = "" Then
                                    combo1_Click
                                End If

                                If Text5.Text = "" Then
                                    Text5.Text = "."
                                End If
        
                                If txtTitulo.Text = "" Then
                                    txtTitulo.Text = "."
                                End If
        
                                If txtEspe2.Text = "" Then
                                    txtEspe2.Text = "."
                                End If

                                If Check1.value = 1 Then
                                    TipoPLocal = 1
                                    TipoPForaneo = 0
        
                                ElseIf Check2.value = 1 Then
                                    TipoPLocal = 0
                                    TipoPForaneo = 1
                                End If

                                If Check5.value = 1 Then
                                    TipoPNuevos = 1
                                    TipoPAnteriores = 0
       
                                ElseIf Check6.value = 1 Then
                                    TipoPNuevos = 0
                                    TipoPAnteriores = 1
            
                                End If
       
                                If Check9.value = 1 Then
                                    sd1 = 1
                                Else
                                    sd1 = 0
                                End If
   
                                If Check7.value = 1 Then
                                    Tespecial1 = 1
          
                                Else
                                    Tespecial1 = 0
         
                                End If
        
                                a = 0
                                q = Grid2.Rows - 1
                                q = q
                          
                                For i = 1 To Grid2.Rows
     
                                    If Me.Controls("Check" & q).value = 1 Then
                                        a = 1
                                    End If

                                    q = q + 1
                                Next
      
                                If a = 0 Then
                                    MsgBox "No has seleccionado ninguna opción", vbCritical, "Uniformes ALtima"
                                    Exit Sub
                                End If
   
                            End If
  
                            If Salir = 1 Then
                            End If
                    
                            Set mi_comando = New ADODB.Command
                            'Agrega cotizacion en la tabla tcotizacion
                        
                            Query = "Execute Agregar9 "
                            Query = Query & "" & text1 & ","
                            Query = Query & "" & Label30 & ","
                            Query = Query & "'" & dt1 & "',"
                            Query = Query & "'" & Text5 & "',"
                            Query = Query & "" & TipoPLocal & ","
                            Query = Query & "" & TipoPForaneo & ","
                            Query = Query & "" & TipoPNuevos & ","
                            Query = Query & "" & TipoPAnteriores & ","
                            Query = Query & "" & Tespecial1 & ","
                            Query = Query & "" & sd1 & ","
                            Query = Query & "'" & txtTitulo & "',"
                            Query = Query & "'" & txtEspe2 & "',"
                            Query = Query & "" & Impuesto1Id & ""
                            
                            registro = 0
                            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                       
                            'actualiza la tabla tclientes
                       
                            Query = "Execute Actualizar21 "
                            Query = Query & "" & Label30 & ","
                            Query = Query & "'" & dt1 & "',"
                            Query = Query & "'" & DTPicker2 & "'"
                       
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                               
                            If registro > 0 Then
                                Dim valorcheck As Integer
                                                                 
                                q = Grid2.Rows - 1
                                q = q
                                c = (q + Grid2.Rows - 1)
                        
                                For i = 1 To Grid2.Rows - 1

                                    If Grid2.TextMatrix(i, 0) <> "" And Grid2.TextMatrix(i, 2) <> "" Then
                            
                                        If Grid2.TextMatrix(i, 1) = "" Then
                                            Grid2.TextMatrix(i, 1) = 1
                                        End If

                                        If Grid2.TextMatrix(i, 3) = "" Then
                                            Grid2.TextMatrix(i, 3) = 0
                                        End If

                                        If Grid2.TextMatrix(i, 4) = "" Then
                                            Grid2.TextMatrix(i, 4) = 0
                                        End If

                                        'Comando para insertar un registro
                            
                                        If Me.Controls("Check" & q).value = 0 Then
                             
                                            valorcheck = 0
                                            'agrega regs a la tabla TCotizacionDetalle
                               
                                            Query = "Execute agregar10 "
                                            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                            Query = Query & "" & text1 & ","
                                            Query = Query & "" & valorcheck & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                            Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                                            Query = Query & "" & Grid2.TextMatrix(i, 3) & ","
                                            Query = Query & "'" & Grid2.TextMatrix(i, 4) & "'"
                               
                                            registro = 0
                                            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                               
                                        Else
                                            valorcheck = 1
                                            x = q
                                            x = x + 1
                                        End If
                                    End If

                                    q = q + 1

                                    If x = c Then
                                        Grid2.TextMatrix(i, 2) = "Todos"
                                        Grid2.TextMatrix(i, 3) = 100
                                        Grid2.TextMatrix(i, 4) = 100

                                        'agrega regs a la tabla TCotizacionDetalle
                              
                                        Query = "Execute agregar11 "
                                        Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                        Query = Query & "" & text1 & ","
                                        Query = Query & "" & valorcheck & ","
                                        Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                        Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                                        Query = Query & "" & Grid2.TextMatrix(i, 3) & ","
                                        Query = Query & "'" & Grid2.TextMatrix(i, 4) & "'"
                              
                                        registro = 0
                                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                                    End If
                                 
                                Next

                                Set mi_recordset = Nothing

                                If registro > 0 Then
                                    MsgBox "**** Se han Guardado los datos ****", vbInformation + vbOKOnly
                                    cmdAgregar.Caption = "&Agregar"
                                    cmdAgregar.Picture = Picture1.Picture
                                    cmdAgregar.ToolTipText = "Agrega un Registro"
                                    cmdAgregar.Enabled = True
                                    text1.Locked = False
                                    Text3.Enabled = False
                                    Text4.Enabled = False
                                    Text5.Enabled = False
                                    txtTitulo.Enabled = False
                                    txtEspe2.Enabled = False
                                    Text16.Locked = True
                                    Text17.Locked = True
                                    Text18.Locked = True
                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    dt1.Enabled = False
                                    CmdCalcula.Enabled = False
                                    combo1.Clear
                                    Combo5.Clear
                                    Llenacombo1
                                    LlenaCombo5
                                    combo1.Enabled = False
                                    Combo5.Enabled = False
                                    Check1.value = 0
                                    Check9.value = 0
                                    Check2.value = 0
                                    Check3.value = 0
                                    Check8.value = 0
                                    Check4.value = 0
                                    Check5.value = 0
                                    Check6.value = 0
                                    Check7.value = 0
                                    Check1.Enabled = False
                                    Check2.Enabled = False
                                    Check3.Enabled = False
                                    Check4.Enabled = False
                                    Check5.Enabled = False
                                    Check6.Enabled = False
                                    Check7.Enabled = False
                                    Check8.Enabled = False
                                    Check9.Enabled = False
                                    text1.Text = ""
                                    Text3.Text = 0
                                    Text8.Text = 0
                                    Text2.Text = 0
                                    Text4.Text = 0
                                    Text5.Text = ""
                                    txtTitulo = ""
                                    txtEspe2 = ""
                                    Text16 = 0
                                    Text18 = 0
                                    Text17 = 0
                                    Label58.Visible = False
                                    Check9.Enabled = False
                                    dt1 = Date
                                    dt1.ToolTipText = "La Fecha de Cotizacion es: " & Format(dt1, "dddd, d mmmm yyyy")
                                    Grid4.Enabled = False
                                    Grid4.Visible = False
                                    'OcultarControles

                                    i = 1

                                    For i = 1 To Grid2.Rows - 1

                                        If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Then
                                            Grid2.Clear
                                            Grid2.TextMatrix(0, 1) = "Cantidad"
                                            Grid2.TextMatrix(0, 2) = "Prenda"
                                            Grid2.TextMatrix(0, 3) = "Composición"
                                            Grid2.TextMatrix(0, 4) = "Especificacion"
                                        End If

                                    Next
                    
                                    ' OcultarControles
                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    cmdAgregar.Enabled = True
                                    cmdBuscar.Enabled = True
                                    cmdModificar.Enabled = False
                                    CmdCalcula.Enabled = False
                                    cmdBusquedaClientes.Enabled = True
                                    cmdGuardar.Enabled = False
                                    cmdEliminar.Enabled = False
                                    cmdCerrar.Enabled = True
                                    limpia
                                End If

                            Else
                                MsgBox "Falta datos a cotizar, por favor verifique que haya introducido los datos correctamente.", vbCritical, "Verificar campos"
                            End If

                        Else
                            'La Cotizacion ya se imprimio
                            MsgBox "La cotizacion ya ha sido Impresa" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                            Set mi_recordset = Nothing
                        End If

                    Else
                        'La Cotizacion ya esta cancelada
                        MsgBox "La cotizacion ya ha sido Cancelada" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                
                    End If
                End If
            End If
        End If

    ElseIf Check9.value = 1 And Check7.value = 1 Then 'sin detalle y especial

        If text1.Text = "" Or cmdBuscar.Enabled = True Then
            MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
            text1.SetFocus
        Else

            If cmdGuardar.Enabled = True Then
                '    OcultarControles
                'Consulta para saber si la Cotizacion ya esta guardada
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta111 " & text1.Text, mi_conexion, mi_recordset, False, False)

                Set Label25.DataSource = mi_recordset
                Label25.DataField = "IdCotizacion"
         
                mi_recordset.Close
                Set mi_recordset = Nothing

                'Si ya esta guardada
                If Label25 <> "" Then
                    MsgBox ("El No. de Cotizacion ya existe, no se puede Guardar"), vbCritical, "Error al Guardar la Factura"

                Else   'Si no esta guardada

                    'Consulta para saber si el anticipo no es cancelado
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta112 " & text1.Text, mi_conexion, mi_recordset, False, False)

                    'Si no esta canceldo
                    If mi_recordset.EOF Then
                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        'Consulta para saber si el anticipo no ha sido impreso
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta113 " & text1.Text, mi_conexion, mi_recordset, False, False)
               
                        'si no ha sido impreso
                        If mi_recordset.EOF Then
                            mi_recordset.Close
                            Set mi_recordset = Nothing

                            rellena

                            If combo1.Text = "" Then
                                MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
                                combo1.SetFocus
                                Salir = 1
                                Exit Sub

                            ElseIf dt1 = "" Then
                                MsgBox "Proporcione la fecha de Cotizacion", vbInformation + vbOKOnly
                                dt1.SetFocus
                                Salir = 1
                                Exit Sub
                            Else

                                If Label30 = "" Then
                                    combo1_Click
                                End If

                                If Text5.Text = "" Then
                                    Text5.Text = "."
                                End If

                                If txtTitulo.Text = "" Then
                                    txtTitulo.Text = "."
                                End If
        
                                If txtEspe2.Text = "" Then
                                    txtEspe2.Text = "."
                                End If
        
                                If Check1.value = 1 Then
                                    TipoPLocal = 1
                                    TipoPForaneo = 0
        
                                ElseIf Check2.value = 1 Then
                                    TipoPLocal = 0
                                    TipoPForaneo = 1
                                End If

                                If Check5.value = 1 Then
                                    TipoPNuevos = 1
                                    TipoPAnteriores = 0
       
                                ElseIf Check6.value = 1 Then
                                    TipoPNuevos = 0
                                    TipoPAnteriores = 1
            
                                End If

                                If Check9.value = 1 Then
                                    sd1 = 1
                                Else
                                    sd1 = 0
                                End If
   
                                If Check7.value = 1 Then
                                    Tespecial1 = 1
        
                                Else
                                    Tespecial1 = 0
         
                                End If
        
                                a = 0
                                q = Grid2.Rows - 1
                                q = q

                                For i = 1 To Grid2.Rows
     
                                    If Me.Controls("Check" & q).value = 1 Then
                                        a = 1
                                    End If

                                    q = q + 1
                                Next
          
                                If a = 0 Then
                                    MsgBox "No has seleccionado ninguna opción", vbCritical, "Uniformes ALtima"
                                    Exit Sub
                                End If
  
                            End If
  
                            If Salir = 1 Then
                                Exit Sub
                            End If
            
                            'Si la factura es mayor a 0
                            limpia
                            'Comando para insertar un registro
                            Set mi_comando = New ADODB.Command
                        
                            Query = "Execute Agregar9 "
                            Query = Query & "" & text1 & ","
                            Query = Query & "" & Label30 & ","
                            Query = Query & "'" & dt1 & "',"
                            Query = Query & "'" & Text5 & "',"
                            Query = Query & "" & TipoPLocal & ","
                            Query = Query & "" & TipoPForaneo & ","
                            Query = Query & "" & TipoPNuevos & ","
                            Query = Query & "" & TipoPAnteriores & ","
                            Query = Query & "" & Tespecial1 & ","
                            Query = Query & "" & sd1 & ","
                            Query = Query & "'" & txtTitulo & "',"
                            Query = Query & "'" & txtEspe2 & "',"
                            Query = Query & "" & Impuesto1Id & ""
                        
                            mi_comando.ActiveConnection = mi_conexion
                            mi_comando.CommandText = Query
                            mi_comando.CommandType = adCmdText
                            mi_comando.Execute registro
                       
                            Query = "Execute Actualizar24 "
                            Query = Query & "" & Label30 & ","
                            Query = Query & "'" & dt1 & "',"
                            Query = Query & "'" & DTPicker2 & "'"
                        
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                       
                            If registro > 0 Then
                                                                 
                                q = Grid2.Rows - 1
                                q = q
                                c = (q + Grid2.Rows - 1) - 1

                                For i = 1 To Grid2.Rows - 1

                                    If Grid2.TextMatrix(i, 0) <> "" And Grid2.TextMatrix(i, 2) <> "" Then
                            
                                        If Grid2.TextMatrix(i, 1) = "" Then
                                            Grid2.TextMatrix(i, 1) = 1
                                        End If

                                        If Grid2.TextMatrix(i, 3) = "" Then
                                            Grid2.TextMatrix(i, 3) = 0
                                        End If

                                        If Grid2.TextMatrix(i, 4) = "" Then
                                            Grid2.TextMatrix(i, 4) = 0
                                        End If

                                        'Comando para insertar un registro
                            
                                        If Me.Controls("Check" & q).value = 1 Then
                                            valorcheck = 1
                            
                                            Query = "Execute Agregar12 "
                                            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                            Query = Query & "" & text1 & ","
                                            Query = Query & "" & valorcheck & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                            Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                                            Query = Query & "" & Grid2.TextMatrix(i, 3) & ","
                                            Query = Query & "'" & Grid2.TextMatrix(i, 4) & "'"
                               
                                            registro = 0
                                            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                               
                                        Else
                                            valorcheck = 0
                                        End If
                                    End If

                                    q = q + 1
                                Next

                                Set mi_recordset = Nothing

                                If registro > 0 Then
                                    MsgBox "*** El registro se ha insertado ***", vbInformation + vbOKOnly
                                    cmdAgregar.Caption = "&Agregar"
                                    cmdAgregar.Picture = Picture1.Picture
                                    cmdAgregar.ToolTipText = "Agrega un Registro"
                                    cmdAgregar.Enabled = True
                                    text1.Locked = False
                                    Text3.Enabled = False
                                    Text4.Enabled = False
                                    Text5.Enabled = False
                                    txtTitulo.Enabled = False
                                    txtEspe2.Enabled = False
                                    Text16.Locked = True
                                    Text17.Locked = True
                                    Text18.Locked = True
                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    dt1.Enabled = False
                                    CmdCalcula.Enabled = False
                                    combo1.Clear
                                    Combo5.Clear
                                    Llenacombo1
                                    LlenaCombo5
                                    combo1.Enabled = False
                                    Combo5.Enabled = False
                                    Check1.value = 0
                                    Check9.value = 0
                                    Check2.value = 0
                                    Check3.value = 0
                                    Check8.value = 0
                                    Check4.value = 0
                                    Check5.value = 0
                                    Check6.value = 0
                                    Check7.value = 0
                                    Check1.Enabled = False
                                    Check2.Enabled = False
                                    Check3.Enabled = False
                                    Check4.Enabled = False
                                    Check5.Enabled = False
                                    Check6.Enabled = False
                                    Check7.Enabled = False
                                    Check8.Enabled = False
                                    text1.Text = ""
                                    Text3.Text = 0
                                    Text4.Text = 0
                                    Text5.Text = ""
                                    txtTitulo = ""
                                    txtEspe2 = ""
                                    Text16 = 0
                                    Text18 = 0
                                    Text17 = 0
                                    Label58.Visible = False
                                    Check9.Enabled = False
                                    dt1 = Date
                                    dt1.ToolTipText = "La Fecha de Cotizacion es: " & Format(dt1, "dddd, d mmmm yyyy")
                                    Grid4.Enabled = False
                                    Grid4.Visible = False
                                    OcultarControles

                                    i = 1

                                    For i = 1 To Grid2.Rows - 1

                                        If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Then
                                            Grid2.Clear
                                            Grid2.TextMatrix(0, 1) = "Cantidad"
                                            Grid2.TextMatrix(0, 2) = "Prenda"
                                            Grid2.TextMatrix(0, 3) = "Composición"
                                            Grid2.TextMatrix(0, 4) = "Especificacion"
                                        End If

                                    Next
                  
                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    cmdAgregar.Enabled = True
                                    cmdBuscar.Enabled = True
                                    cmdBusquedaClientes.Enabled = True
                                    cmdModificar.Enabled = False
                                    CmdCalcula.Enabled = False
                                    cmdGuardar.Enabled = False
                                    cmdEliminar.Enabled = False
                                    cmdCerrar.Enabled = True
                                    limpia
                                End If

                            Else
                                MsgBox "Falta datos a cotizar, por favor verifique que haya introducido los datos correctamente.", vbCritical, "No Hay dinero a Facturar"
                            End If

                        Else
                            'La Cotizacion ya se imprimio
                            MsgBox "La cotizacion ya ha sido Impresa" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                            '            mi_recordset.Close
                            Set mi_recordset = Nothing
                        End If

                    Else
                        'La Cotizacion ya esta cancelada
                        MsgBox "La cotizacion ya ha sido Cancelada" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                    End If
                End If
            End If
        End If
 
    Else

        If Check7.value = 0 Then
            If text1.Text = "" Or cmdBuscar.Enabled = True Then
                MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
                text1.SetFocus
            Else
                'Consulta para saber si la Cotizacion ya esta guardada
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta114 " & text1.Text, mi_conexion, mi_recordset, False, False)

                Set Label25.DataSource = mi_recordset
                Label25.DataField = "IdCotizacion"
         
                mi_recordset.Close
                Set mi_recordset = Nothing

                'Si ya esta guardada
                If Label25 <> "" Then
                    MsgBox ("El No. de Cotizacion ya existe, no se puede Guardar"), vbCritical, "Error al Guardar la Factura"

                Else   'Si no esta guardada

                    'Consulta para saber si el anticipo no es cancelado
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta115 " & text1.Text, mi_conexion, mi_recordset, False, False)

                    'Si no esta canceldo
                    If mi_recordset.EOF Then
                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        'Consulta para saber si el anticipo no ha sido impreso
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta116 " & text1.Text, mi_conexion, mi_recordset, False, False)

                        'si no ha sido impreso
                        If mi_recordset.EOF Then
                            mi_recordset.Close
                            Set mi_recordset = Nothing

                            cmdCalcula_Click
                            rellena

                            If Salir = 1 Then
                                Exit Sub
                            End If
                  
                            If totalfactura > 0 Then
                                'Comando para insertar un registro
                                Set mi_comando = New ADODB.Command
                        
                                Query = "Execute Agregar13 "
                                Query = Query & "" & text1 & ","
                                Query = Query & "" & Label30 & ","
                                Query = Query & "'" & dt1 & "',"
                                Query = Query & "" & Text3 & ","
                                Query = Query & "" & Text4 & ","
                                Query = Query & "" & DescPorc & ","
                                Query = Query & "" & DescMont & ","
                                Query = Query & "'" & Text5 & "',"
                                Query = Query & "" & TipoPLocal & ","
                                Query = Query & "" & TipoPForaneo & ","
                                Query = Query & "" & TipoPNuevos & ","
                                Query = Query & "" & TipoPAnteriores & ","
                                Query = Query & "" & Tespecial1 & ","
                                Query = Query & "" & Tespecial2 & ","
                                Query = Query & "" & Text17 & ","
                                Query = Query & "" & Text16 & ","
                                Query = Query & "" & Text18 & ","
                                Query = Query & "" & subtotalinicial & ","
                                Query = Query & "" & sd1 & ","
                                Query = Query & "" & Text8 & ","
                                Query = Query & "'" & txtTitulo & "',"
                                Query = Query & "'" & txtEspe2 & "',"
                                Query = Query & "" & Impuesto1Id & ""
                        
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                       
                                Query = "Execute Actualizar25 "
                                Query = Query & "" & Label30 & ","
                                Query = Query & "'" & dt1 & "',"
                                Query = Query & "'" & DTPicker2 & "'"
                       
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                                'Inicia la inserción de Registros de la tabla
                        
                                For i = 1 To Grid2.Rows - 1

                                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                                        If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" And Grid2.TextMatrix(i, 4) <> "" Then

                                            If Grid2.TextMatrix(i, 5) = "" Then
                                                Grid2.TextMatrix(i, 5) = "."
                                            End If

                                            If Grid2.TextMatrix(i, 6) = "" Then
                                                Grid2.TextMatrix(i, 6) = 0
                                            End If

                                            If Grid2.TextMatrix(i, 7) = "" Then
                                                Grid2.TextMatrix(i, 7) = 0
                                            End If

                                            If Grid2.TextMatrix(i, 9) = "" Then
                                                Grid2.TextMatrix(i, 9) = 0
                                            End If
                                    
                                            'Comando para insertar un registro
                                   
                                            Query = "Execute Agregar14 "
                                            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                            Query = Query & "" & text1 & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                                            Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
                                            Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
                                            Query = Query & "'" & Grid2.TextMatrix(i, 5) & "',"
                                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 8) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 9) & ""
                                   
                                            registro = 0
                                            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                   
                                        End If
                                    End If
                                                    
                                Next

                                Set mi_recordset = Nothing

                                If registro > 0 Then
                                    MsgBox "*** El registro se ha insertado ***", vbInformation + vbOKOnly
                                    cmdAgregar.Caption = "&Agregar"
                                    cmdAgregar.Picture = Picture1.Picture
                                    cmdAgregar.ToolTipText = "Agrega un Registro"
                                    cmdAgregar.Enabled = True
                                    text1.Locked = False
                                    Text2.Enabled = False
                                    Text3.Enabled = False
                                    Text4.Enabled = False
                                    Text5.Enabled = False
                                    txtTitulo.Enabled = False
                                    txtEspe2.Enabled = False
                                    Text16.Locked = True
                                    Text17.Locked = True
                                    Text18.Locked = True
                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    dt1.Enabled = False
                                    CmdCalcula.Enabled = False
                                    combo1.Clear
                                    Combo5.Clear
                                    Llenacombo1
                                    LlenaCombo5
                                    combo1.Enabled = False
                                    Combo5.Enabled = False
                                    Check1.value = 0
                                    Check2.value = 0
                                    Check3.value = 0
                                    Check8.value = 0
                                    Check4.value = 0
                                    Check5.value = 0
                                    Check6.value = 0
                                    Check7.value = 0
                                    Check1.Enabled = False
                                    Check2.Enabled = False
                                    Check3.Enabled = False
                                    Check8.Enabled = False
                                    Check4.Enabled = False
                                    Check5.Enabled = False
                                    Check6.Enabled = False
                                    Check7.Enabled = False
                            
                                    Check9.Enabled = False
                                    text1.Text = ""
                                    text1.SetFocus
                                    Text3.Text = 0
                                    Text8.Text = 0
                                    Text4.Text = 0
                                    Text5.Text = ""
                                    txtTitulo = ""
                                    txtEspe2 = ""
                                    Text16 = 0
                                    Text18 = 0
                                    Text17 = 0
                                    Text2.Text = 0
                                    Label58.Visible = False
                                    dt1 = Date
                                    dt1.ToolTipText = "La Fecha de Cotizacion es: " & Format(dt1, "dddd, d mmmm yyyy")
                                    Grid4.Enabled = False
                                    Grid4.Visible = False
                                    OcultarControles

                                    i = 1

                                    For i = 1 To Grid2.Rows - 1

                                        If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Or Grid2.TextMatrix(i, 8) <> "" Or Grid2.TextMatrix(i, 9) <> "" Then
                                            Grid2.Clear
                                            Grid2.TextMatrix(0, 1) = "Cantidad"
                                            Grid2.TextMatrix(0, 2) = "Coordinado"
                                            Grid2.TextMatrix(0, 3) = "Prenda"
                                            Grid2.TextMatrix(0, 4) = "Composición"
                                            Grid2.TextMatrix(0, 5) = "Especificacion"
                                            Grid2.TextMatrix(0, 6) = "Precio Unitario"
                                            Grid2.TextMatrix(0, 7) = "MAdicioal"
                                            Grid2.TextMatrix(0, 8) = "Importe"
                                            Grid2.TextMatrix(0, 9) = "total"
                                        End If

                                    Next

                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    cmdAgregar.Enabled = True
                                    cmdBuscar.Enabled = True
                                    cmdBusquedaClientes.Enabled = True
                                    cmdModificar.Enabled = False
                                    CmdCalcula.Enabled = False
                                    cmdGuardar.Enabled = False
                                    cmdEliminar.Enabled = False
                                    cmdCerrar.Enabled = True
                                    limpia
                                End If

                            Else
                                MsgBox "Falta datos a cotizar, por favor verifique que haya introducido los datos correctamente.", vbCritical, "No Hay dinero a Facturar"
                            End If

                        Else
                            'La Cotizacion ya se imprimio
                            MsgBox "La cotizacion ya ha sido Impresa" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                            Set mi_recordset = Nothing
                        End If
           
                    Else
                        'La Cotizacion ya esta cancelada
                        MsgBox "La cotizacion ya ha sido Cancelada" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                    End If
                End If
            End If

            '******************************************************************************************
            '******************************* Precio Especial ******************************************
            '******************************************************************************************
        Else
            Check7.value = 1

            If text1.Text = "" Or cmdBuscar.Enabled = True Then
                MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
                text1.SetFocus
            Else
                'Consulta para saber si la Cotizacion ya esta guardada
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta117 " & text1.Text, mi_conexion, mi_recordset, False, False)

                Set Label25.DataSource = mi_recordset
                Label25.DataField = "IdCotizacion"
      
                mi_recordset.Close
                Set mi_recordset = Nothing

                'Si ya esta guardada
                If Label25 <> "" Then
                    MsgBox ("El No. de Cotizacion ya existe, no se puede Guardar"), vbCritical, "Error al Guardar la Cotización"

                Else   'Si no esta guardada

                    'Consulta para saber si el status no es cancelado
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta118 " & text1.Text, mi_conexion, mi_recordset, False, False)

                    'Si no esta canceldo
                    If mi_recordset.EOF Then
                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        'Consulta para saber si el status no ha sido impreso
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta119 " & text1.Text, mi_conexion, mi_recordset, False, False)

                        'si no ha sido impreso
                        If mi_recordset.EOF Then
                            mi_recordset.Close
                            Set mi_recordset = Nothing

                            cmdCalcula_Click
                            rellena
                            limpia

                            If Salir = 1 Then
                                Exit Sub
                            End If
                    
                            If totalfactura > 0 Then
                                'Comando para insertar un registro
                                Set mi_comando = New ADODB.Command
                        
                                Query = "Execute Agregar15 "
                                Query = Query & "" & text1 & ","
                                Query = Query & "" & Label30 & ","
                                Query = Query & "'" & dt1 & "',"
                                Query = Query & "" & Text3 & ","
                                Query = Query & "" & Text4 & ","
                                Query = Query & "" & DescPorc & ","
                                Query = Query & "" & DescMont & ","
                                Query = Query & "'" & Text5 & "',"
                                Query = Query & "" & TipoPLocal & ","
                                Query = Query & "" & TipoPForaneo & ","
                                Query = Query & "" & TipoPNuevos & ","
                                Query = Query & "" & TipoPAnteriores & ","
                                Query = Query & "" & Tespecial1 & ","
                                Query = Query & "" & Tespecial2 & ","
                                Query = Query & "" & Text17 & ","
                                Query = Query & "" & Text16 & ","
                                Query = Query & "" & Text18 & ","
                                Query = Query & "" & subtotalinicial & ","
                                Query = Query & "" & sd1 & ","
                                Query = Query & "" & Text8 & ","
                                Query = Query & "'" & txtTitulo & "',"
                                Query = Query & "'" & txtEspe2 & "',"
                                Query = Query & "" & Impuesto1Id & ""
                        
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                       
                                Query = "Execute Actualizar26 "
                                Query = Query & "" & Label30 & ","
                                Query = Query & "'" & dt1 & "',"
                                Query = Query & "'" & DTPicker2 & "'"
                       
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                                'Inicia la inserción de Registros de la tabla
                        
                                For i = 1 To Grid2.Rows - 1

                                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                                        If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" And Grid2.TextMatrix(i, 4) <> "" Then

                                            If Grid2.TextMatrix(i, 5) = "" Then
                                                Grid2.TextMatrix(i, 5) = "."
                                            End If

                                            If Grid2.TextMatrix(i, 6) = "" Then
                                                Grid2.TextMatrix(i, 6) = 0
                                            End If

                                            If Grid2.TextMatrix(i, 7) = "" Then
                                                Grid2.TextMatrix(i, 7) = 0
                                            End If
                                    
                                            'Comando para insertar un registro
                                   
                                            Query = "Execute Agregar16 "
                                            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                            Query = Query & "" & text1 & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                                            Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
                                            Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
                                            Query = Query & "'" & Grid2.TextMatrix(i, 5) & "',"
                                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ""
                                   
                                            registro = 0
                                            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                   
                                        End If
                                    End If
                                                    
                                Next

                                Set mi_recordset = Nothing

                                If registro > 0 Then
                                    MsgBox "*** El registro se ha insertado ***", vbInformation + vbOKOnly
                                    cmdAgregar.Caption = "&Agregar"
                                    cmdAgregar.Picture = Picture1.Picture
                                    cmdAgregar.ToolTipText = "Agrega un Registro"
                                    cmdAgregar.Enabled = True
                                    text1.Locked = False
                                    Text2.Enabled = False
                                    Text3.Enabled = False
                                    Text4.Enabled = False
                                    Text5.Enabled = False
                                    txtTitulo.Enabled = False
                                    txtEspe2.Enabled = False
                                    Text16.Locked = True
                                    Text17.Locked = True
                                    Text18.Locked = True
                                    Text8.Enabled = False
                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    dt1.Enabled = False
                                    CmdCalcula.Enabled = False
                                    combo1.Clear
                                    Combo5.Clear
                                    Llenacombo1
                                    LlenaCombo5
                                    combo1.Enabled = False
                                    Combo5.Enabled = False
                                    Check1.value = 0
                                    Check2.value = 0
                                    Check3.value = 0
                                    Check8.value = 0
                                    Check4.value = 0
                                    Check5.value = 0
                                    Check6.value = 0
                                    Check7.value = 0
                                    Check1.Enabled = False
                                    Check2.Enabled = False
                                    Check3.Enabled = False
                                    Check8.Enabled = False
                                    Check4.Enabled = False
                                    Check5.Enabled = False
                                    Check6.Enabled = False
                                    Check7.Enabled = False
                                    text1.Text = ""
                                    text1.SetFocus
                                    Text3.Text = 0
                                    Text2.Text = 0
                                    Text4.Text = 0
                                    Text8.Text = 0
                                    Text16.Text = 0
                                    Text17.Text = 0
                                    Text18.Text = 0
                                    Text5.Text = ""
                                    txtTitulo = ""
                                    txtEspe2 = ""
                                    Label58.Visible = False
                                    Check9.Enabled = False
                                    dt1 = Date
                                    dt1.ToolTipText = "La Fecha de Cotizacion es: " & Format(dt1, "dddd, d mmmm yyyy")
                                    Grid4.Enabled = False
                                    Grid4.Visible = False
                                    OcultarControles

                                    i = 1

                                    For i = 1 To Grid2.Rows - 1

                                        If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Then
                                            Grid2.Clear
                                
                                            Grid2.TextMatrix(0, 1) = "Cantidad"
                                            Grid2.TextMatrix(0, 2) = "Coordinado"
                                            Grid2.TextMatrix(0, 3) = "Prenda"
                                            Grid2.TextMatrix(0, 4) = "Composición"
                                            Grid2.TextMatrix(0, 5) = "Especificacion"
                                            Grid2.TextMatrix(0, 6) = "Precio Unitario"
                                            Grid2.TextMatrix(0, 7) = "Total"
                            
                                        End If

                                    Next

                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    cmdAgregar.Enabled = True
                                    cmdBuscar.Enabled = True
                                    cmdModificar.Enabled = False
                                    CmdCalcula.Enabled = False
                                    cmdGuardar.Enabled = False
                                    cmdEliminar.Enabled = False
                                    cmdCerrar.Enabled = True
                                    limpia
                                End If

                            Else
                                MsgBox "Falta datos a cotizar, por favor verifique que haya introducido los datos correctamente.", vbCritical, "No Hay dinero a Cotizar"
                            End If

                        Else
                            'La Cotizacion ya se imprimio
                            MsgBox "La cotizacion ya ha sido Impresa" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                            Set mi_recordset = Nothing
                
                        End If

                    Else
                        'La Cotizacion ya esta cancelada
                        MsgBox "La cotizacion ya ha sido Cancelada" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                
                    End If
                End If
            End If
        End If
    End If

End Sub

Private Sub cmdCalcula_Click()
    Dim i         As Integer
    Dim suma      As Double
    Dim otrocargo As Double
    Dim m         As Integer
    Dim rst       As ADODB.Recordset

    Salir = 0
    'Si el boton de Guarda esta editable

    If Check7.value = 0 Then
        If cmdGuardar.Enabled = True Then
            If Text6.Visible = True Then
                If Text6.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text6.Text
                End If

            ElseIf Combo2.Visible = True Then

                If Combo2.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Combo2.Text
                End If

            ElseIf Combo3.Visible = True Then

                If Combo3.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Combo3.Text
                End If

            ElseIf Text7.Visible = True Then

                If Text7.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text7.Text
                End If
     
            ElseIf Text21.Visible = True Then

                If Text21.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text21.Text
                End If
    
            ElseIf Text20.Visible = True Then

                If Text20.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text20.Text
                End If

                OcultarControles
            End If
    
            If combo1.Text = "" Then
                MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
                combo1.SetFocus
                Salir = 1
                Exit Sub

            ElseIf Combo5.Text = "" Then
                MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
                Combo5.SetFocus
                Salir = 1
                Exit Sub
    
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

            ElseIf Check8.value = 0 Then
                MsgBox "Seleccione un Anticipo", vbInformation + vbOKOnly
                Check8.SetFocus
                Salir = 1
                Exit Sub
    
            ElseIf dt1 = "" Then
                MsgBox "Proporcione la fecha de Cotizacion", vbInformation + vbOKOnly
                dt1.SetFocus
                Salir = 1
                Exit Sub
     
            Else

                If Label30 = "" Then
                    combo1_Click
                End If

                If Text5.Text = "" Then
                    Text5.Text = "."
                End If

                If txtTitulo.Text = "" Then
                    txtTitulo.Text = "."
                End If
        
                If txtEspe2.Text = "" Then
                    txtEspe2.Text = "."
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

                If Check8.value = 1 Then
                    Check8.value = 1
                Else
                    Check8.value = 0
                    Text8 = 0
          
                End If
       
                If Check9.value = 1 Then
                    sd1 = 1
                Else
                    sd1 = 0
                End If
   
                If Check7.value = 1 Then
                    Tespecial1 = 1
          
                Else
                    Tespecial1 = 0
          
                End If

                suma = 0

                otrocargo = 0
                sumaotrocargo = 0

                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Or Grid2.TextMatrix(i, 4) = "" Or Grid2.TextMatrix(i, 6) = "" Or Grid2.TextMatrix(i, 7) = "" Or Grid2.TextMatrix(i, 8) = "" Or Grid2.TextMatrix(i, 9) = "" Then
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
                                Grid2.Col = 1
                                Grid2.Col = Grid2.Col
                                Grid2.ROW = Grid2.ROW
                                Grid2.RowSel = Grid2.ROW
                                Grid2.ColSel = Grid2.Col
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
                subtotalinicial = sumaotrocargo + sumagrid2

                If subtotalinicial <> 0 Then
                    subtotalinicial = Format(subtotalinicial, "##########.##")

                    If subtotalinicial = Format(subtotalinicial, "##########.") Then
                        subtotalinicial = Format(subtotalinicial, "##########")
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
                    Descuento = (Text3.Text / 100) * subtotalinicial

                    If Descuento <> 0 Then
                        Descuento = Format(Descuento, "##########.##")

                        If Descuento = Format(Descuento, "##########.") Then
                            Descuento = Format(Descuento, "##########")
                        End If
                    End If

                    Text4.Text = (Text3.Text / 100) * subtotalinicial

                    If Text4.Text <> 0 Then
                        Text4.Text = Format(Text4.Text, "##########.##")

                        If Text4.Text = Format(Text4.Text, "##########.") Then
                            Text4.Text = Format(Text4.Text, "##########")
                        End If
                    End If

                    'Si el descuento  es mayor al subtotalinicial & _
                     manda un error de mensaje

                    If Descuento > subtotalinicial Then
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
   
                    On Error Resume Next
                    'Calcular el decuento en porcentaje
                    Text3.Text = (Text4.Text / subtotalinicial) * 100

                    If Text3.Text <> 0 Then
                        Text3.Text = Format(Text3.Text, "###.##")

                        If Text3.Text = Format(Text3.Text, "###.") Then
                            Text3.Text = Format(Text3.Text, "###")
                        End If
                    End If

                    'Si descuento es mayor al subtotalinicial & _
                     manda un mensaje de error

                    If Descuento > subtotalinicial Then
                        MsgBox "La cantidad de descuento supera el subtotal de la factura." & vbCrLf & " ¡Por favor verifica el descuento que has introducido.!", vbInformation, "Descuento Elevado"
                        Text4.SetFocus
                        Salir = 1
                        Exit Sub
                    End If
                End If

                'Calcula el subtotal final restando el subtotalinicial & _
                 menos el descuento
                subtotalfinal = subtotalinicial - Descuento

                If subtotalfinal <> 0 Then
                    subtotalfinal = Format(subtotalfinal, "##########.##")

                    If subtotalfinal = Format(subtotalfinal, "##########.") Then
                        subtotalfinal = Format(subtotalfinal, "##########")
                    End If
                End If

                Text16.Text = subtotalfinal

                Set rst = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, rst, False, False)
    
                If Not rst.EOF Then
                    IVA = subtotalfinal * (rst.Fields("Porcentaje") / 100)
                Else
                    IVA = 0
                End If
        
                rst.Close
                Set rst = Nothing
        
                If IVA <> 0 Then
                    IVA = Format(IVA, "##########.##")

                    If IVA = Format(IVA, "##########.") Then
                        IVA = Format(IVA, "##########")
                    End If
                End If

                Text17.Text = IVA

                'Calcula el total de la factura sumando el subtotalfinal & _
                 mas el iva
                totalfactura = subtotalfinal + IVA

                If totalfactura <> 0 Then
                    totalfactura = Format(totalfactura, "##########.##")

                    If totalfactura = Format(totalfactura, "##########.") Then
                        totalfactura = Format(totalfactura, "##########")
                    End If
                End If

                Text18.Text = totalfactura
            End If
        End If
   
        If Text8.Text <> "" Then
            Text2.Text = (Text8.Text * totalfactura) / 100

            If Text2 <> 0 Then
                Text2 = Format(Text2, "#########.##")

                If Text2 = Format(Text2, "##########.") Then
                    Text2 = Format(Text2, "##########")
                End If
            End If
        End If

        'Empieza el calculo de la opciónModificar

        If cmdModificar.Enabled = True Then
            If Text6.Visible = True Then
                If Text6.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text6.Text
                End If

            ElseIf Combo2.Visible = True Then

                If Combo2.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Combo2.Text
                End If

            ElseIf Combo3.Visible = True Then

                If Combo3.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Combo3.Text
                End If

            ElseIf Text21.Visible = True Then

                If Text21.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text21.Text
                End If
    
            ElseIf Text20.Visible = True Then

                If Text20.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text20.Text
                End If

            ElseIf Text7.Visible = True Then

                If Text7.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text7.Text
                End If
            End If

            'Entrar al procedimiento
            OcultarControles
    
            If combo1.Text = "" Then
                MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
                combo1.SetFocus
                Salir = 1
                Exit Sub

            ElseIf Combo5.Text = "" Then
                MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
                Combo5.SetFocus
                Salir = 1
                Exit Sub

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

            ElseIf Check8.value = 0 Then
                MsgBox "Seleccione un Anticipo", vbInformation + vbOKOnly
                Check8.SetFocus
                Salir = 1
                Exit Sub
        
            ElseIf dt1 = "" Then
                MsgBox "Proporcione la fecha de Cotizacion", vbInformation + vbOKOnly
                dt1.SetFocus
                Salir = 1
                Exit Sub

                Salir = 1
                Exit Sub

            Else

                If Label30 = "" Then
                    combo1_Click
                End If

                If Text5.Text = "" Then
                    Text5.Text = "."
                End If

                If txtTitulo.Text = "" Then
                    txtTitulo.Text = "."
                End If
        
                If txtEspe2.Text = "" Then
                    txtEspe2.Text = "."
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
        
                If Check8.value = 1 Then
                    Check8.value = 1
                Else
                    Check8.value = 0
                    Text8 = 0
          
                End If

                If Check9.value = 1 Then
                    sd1 = 1
                Else
                    sd1 = 0
                End If
   
                If Check7.value = 1 Then
                    Tespecial1 = 1
                    Tespecial2 = 0
                Else
                    Tespecial1 = 0
                    Tespecial2 = 0
                End If
        
                If Check5.value = 1 Then
                    TipoPNuevos = 1
                    TipoPAnteriores = 0
                ElseIf Check6.value = 1 Then
                    TipoPNuevos = 0
                    TipoPAnteriores = 1
                End If

                suma = 0

                otrocargo = 0
                sumaotrocargo = 0

                'Variable que va sumando los otros cargos y & _
                 le da formato
                sumaotrocargo = sumaotrocargo + otrocargo

                If sumaotrocargo <> 0 Then
                    sumaotrocargo = Format(sumaotrocargo, "##########.##")

                    If sumaotrocargo = Format(sumaotrocargo, "##########.") Then
                        sumaotrocargo = Format(sumaotrocargo, "##########")
                    End If
                End If

                'Ciclo para que se haya llenado de manera & _
                 consecutiva la tabla o grid2
                On Error Resume Next

                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Or Grid2.TextMatrix(i, 4) = "" Or Grid2.TextMatrix(i, 6) = "" Or Grid2.TextMatrix(i, 7) = "" Or Grid2.TextMatrix(i, 8) = "" Or Grid2.TextMatrix(i, 9) = "" Then
                            If MsgBox("La Fila " & i & " de la tabla no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                Salir = 1
                                Exit Sub
                            Else
                                Eliminafilas (i)
                                Grid2.ROW = Grid2.Rows - 1
                                Grid2.Col = 1
                                Grid2.Col = Grid2.Col
                                Grid2.ROW = Grid2.ROW
                                Grid2.RowSel = Grid2.ROW
                                Grid2.ColSel = Grid2.Col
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
                subtotalinicial = sumaotrocargo + sumagrid2

                If subtotalinicial <> 0 Then
                    subtotalinicial = Format(subtotalinicial, "##########.##")

                    If subtotalinicial = Format(subtotalinicial, "##########.") Then
                        subtotalinicial = Format(subtotalinicial, "##########")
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
                    Descuento = (Text3.Text / 100) * subtotalinicial

                    If Descuento <> 0 Then
                        Descuento = Format(Descuento, "##########.##")

                        If Descuento = Format(Descuento, "##########.") Then
                            Descuento = Format(Descuento, "##########")
                        End If
                    End If

                    'Calcula el descuento en cantidad y se le da formato al text4
                    Text4.Text = (Text3.Text / 100) * subtotalinicial

                    If Text4.Text <> 0 Then
                        Text4.Text = Format(Text4.Text, "##########.##")

                        If Text4.Text = Format(Text4.Text, "##########.") Then
                            Text4.Text = Format(Text4.Text, "##########")
                        End If
                    End If

                    'Si el descuento es mayor al subtotalinicial & _
                     manda un mensaje de error

                    If Descuento > subtotalinicial Then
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
                    Text3.Text = (Text4.Text / subtotalinicial) * 100

                    If Text3.Text <> 0 Then
                        Text3.Text = Format(Text3.Text, "###.##")

                        If Text3.Text = Format(Text3.Text, "###.") Then
                            Text3.Text = Format(Text3.Text, "###")
                        End If
                    End If

                    'Si el descuento es mayor al subtotalinicial & _
                     manda un mensaje de error

                    If Descuento > subtotalinicial Then
                        MsgBox "La cantidad de descuento supera el subtotal de la factura." & vbCrLf & " ¡Por favor verifica el descuento que has introducido.!", vbInformation, "Descuento Elevado"
                        Text4.SetFocus
                        Salir = 1
                        Exit Sub
                    End If
                End If

                'Variable que almacena el subtotalfinal con la & _
                 operacion de el subtotalinicial - el descuento
                subtotalfinal = subtotalinicial - Descuento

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
                    IVA = subtotalfinal * (rst.Fields("Porcentaje") / 100)
                Else
                    IVA = 0
                End If
        
                rst.Close
                Set rst = Nothing
        
                If IVA <> 0 Then
                    IVA = Format(IVA, "##########.##")

                    If IVA = Format(IVA, "##########.") Then
                        IVA = Format(IVA, "##########")
                    End If
                End If

                Text17.Text = IVA

                'Variable que trae el total de la factura con & _
                 la suma del subtotalfinal mas el iva
                totalfactura = subtotalfinal + IVA

                If totalfactura <> 0 Then
                    totalfactura = Format(totalfactura, "##########.##")

                    If totalfactura = Format(totalfactura, "##########.") Then
                        totalfactura = Format(totalfactura, "##########")
                    End If
                End If
      
                Text18.Text = totalfactura
            End If
        End If
     
        If Text8.Text <> "" Then
            Text2.Text = (Text8.Text * totalfactura) / 100

            If Text2 <> 0 Then
                Text2 = Format(Text2, "#########.##")

                If Text2 = Format(Text2, "##########.") Then
                    Text2 = Format(Text2, "##########")
                End If
            End If
        End If
 
        '*****************************************************************************************
        '********************************** Precio Especial **************************************
        '*****************************************************************************************
        '******************************************************************************************

    Else
        Check7.value = 1

        'Si el boton de Guarda esta editable
        If cmdGuardar.Enabled = True Then
            If Text6.Visible = True Then
                If Text6.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text6.Text
                End If

            ElseIf Combo2.Visible = True Then

                If Combo2.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Combo2.Text
                End If

            ElseIf Combo3.Visible = True Then

                If Combo3.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Combo3.Text
                End If

            ElseIf Text21.Visible = True Then

                If Text21.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text21.Text
                End If

            ElseIf Text20.Visible = True Then

                If Text20.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text20.Text
                End If
            End If

            'Entrar Procedimiento
            OcultarControles

            If combo1.Text = "" Then
                MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
                combo1.SetFocus
                Salir = 1
                Exit Sub

            ElseIf Combo5.Text = "" Then
                MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
                Combo5.SetFocus
                Salir = 1
                Exit Sub

            ElseIf Check3.value = 0 And Check4.value = 0 Then
                MsgBox "Seleccione un tipo de Descuento", vbInformation + vbOKOnly
                Check3.SetFocus
                Salir = 1
                Exit Sub

            ElseIf Check8.value = 0 Then
                MsgBox "Seleccione un Anticipo", vbInformation + vbOKOnly
                Check8.SetFocus
                Salir = 1
                Exit Sub

            ElseIf dt1 = "" Then
                MsgBox "Proporcione la fecha de Cotizacion", vbInformation + vbOKOnly
                dt1.SetFocus
                Salir = 1
                Exit Sub

            Else

                If Label30 = "" Then
                    combo1_Click
                End If

                If Text5.Text = "" Then
                    Text5.Text = "."
                End If
        
                If txtTitulo.Text = "" Then
                    txtTitulo.Text = "."
                End If
        
                If txtEspe2.Text = "" Then
                    txtEspe2.Text = "."
                End If
        
                If Check3.value = 1 Then
                    DescPorc = 1
                    DescMont = 0

                ElseIf Check4.value = 1 Then
                    DescPorc = 0
                    DescMont = 1
                End If

                If Check8.value = 1 Then
                    Check8.value = 1
                Else
                    Check8.value = 0
                    Text8 = 0
          
                End If
      
                If Check9.value = 1 Then
                    sd1 = 1
                Else
                    sd1 = 0
                End If
   
                If Check7.value = 1 Then
                    Tespecial1 = 1
          
                Else
                    Tespecial1 = 0
          
                End If

                suma = 0
                otrocargo = 0
                sumaotrocargo = 0

                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Or Grid2.TextMatrix(i, 4) = "" Or Grid2.TextMatrix(i, 5) = "" Or Grid2.TextMatrix(i, 6) = "" Then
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
                                Grid2.Col = 1
                                Grid2.Col = Grid2.Col
                                Grid2.ROW = Grid2.ROW
                                Grid2.RowSel = Grid2.ROW
                                Grid2.ColSel = Grid2.Col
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
                        sumagrid2 = sumagrid2 + Grid2.TextMatrix(i, 7)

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
                subtotalinicial = sumaotrocargo + sumagrid2

                If subtotalinicial <> 0 Then
                    subtotalinicial = Format(subtotalinicial, "##########.##")

                    If subtotalinicial = Format(subtotalinicial, "##########.") Then
                        subtotalinicial = Format(subtotalinicial, "##########")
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
                    Descuento = (Text3.Text / 100) * subtotalinicial

                    If Descuento <> 0 Then
                        Descuento = Format(Descuento, "##########.##")

                        If Descuento = Format(Descuento, "##########.") Then
                            Descuento = Format(Descuento, "##########")
                        End If
                    End If

                    Text4.Text = (Text3.Text / 100) * subtotalinicial

                    If Text4.Text <> 0 Then
                        Text4.Text = Format(Text4.Text, "##########.##")

                        If Text4.Text = Format(Text4.Text, "##########.") Then
                            Text4.Text = Format(Text4.Text, "##########")
                        End If
                    End If

                    'Si el descuento  es mayor al subtotalinicial & _
                     manda un error de mensaje

                    If Descuento > subtotalinicial Then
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

                    On Error Resume Next
                    'Calcular el decuento en porcentaje
                    Text3.Text = (Text4.Text / subtotalinicial) * 100

                    If Text3.Text <> 0 Then
                        Text3.Text = Format(Text3.Text, "###.##")

                        If Text3.Text = Format(Text3.Text, "###.") Then
                            Text3.Text = Format(Text3.Text, "###")
                        End If
                    End If

                    'Si descuento es mayor al subtotalinicial & _
                     manda un mensaje de error

                    If Descuento > subtotalinicial Then
                        MsgBox "La cantidad de descuento supera el subtotal de la factura." & vbCrLf & " ¡Por favor verifica el descuento que has introducido.!", vbInformation, "Descuento Elevado"
                        Text4.SetFocus
                        Salir = 1
                        Exit Sub
                    End If
                End If

                'Calcula el subtotal final restando el subtotalinicial & _
                 menos el descuento
                subtotalfinal = subtotalinicial - Descuento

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
                    IVA = subtotalfinal * (rst.Fields("Porcentaje") / 100)
                Else
                    IVA = 0
                End If
        
                rst.Close
                Set rst = Nothing
        
                If IVA <> 0 Then
                    IVA = Format(IVA, "##########.##")

                    If IVA = Format(IVA, "##########.") Then
                        IVA = Format(IVA, "##########")
                    End If
                End If

                Text17.Text = IVA

                'Calcula el total de la factura sumando el subtotalfinal & _
                 mas el iva
                totalfactura = subtotalfinal + IVA

                If totalfactura <> 0 Then
                    totalfactura = Format(totalfactura, "##########.##")

                    If totalfactura = Format(totalfactura, "##########.") Then
                        totalfactura = Format(totalfactura, "##########")
                    End If
                End If

                Text18.Text = totalfactura
            End If
        End If
      
        If Text8.Text <> "" Then
            Text2.Text = (Text8.Text * totalfactura) / 100

            If Text2 <> 0 Then
                Text2 = Format(Text2, "#########.##")

                If Text2 = Format(Text2, "##########.") Then
                    Text2 = Format(Text2, "##########")
                End If
            End If
        End If
 
        '**********Empieza el calculo de la opciónModificar**************
        If cmdModificar.Enabled = True Then
            sumagrid2 = 0

            If Text6.Visible = True Then
                If Text6.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text6.Text
                End If

            ElseIf Combo2.Visible = True Then

                If Combo2.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Combo2.Text
                End If

            ElseIf Combo3.Visible = True Then

                If Combo3.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Combo3.Text
                End If

            ElseIf Text7.Visible = True Then

                If Text7.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text7.Text
                End If

            ElseIf Text21.Visible = True Then

                If Text21.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text21.Text
                End If

            ElseIf Text20.Visible = True Then

                If Text20.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text20.Text
                End If
            End If

            'Entrar al procedimiento
            OcultarControles

            If combo1.Text = "" Then
                MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
                combo1.SetFocus
                Salir = 1
                Exit Sub
    
            ElseIf Combo5.Text = "" Then
                MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
                Combo5.SetFocus
                Salir = 1
                Exit Sub

            ElseIf Check3.value = 0 And Check4.value = 0 Then
                MsgBox "Seleccione un tipo de Descuento", vbInformation + vbOKOnly
                Check3.SetFocus
                Salir = 1
                Exit Sub

            ElseIf Check8.value = 0 Then
                MsgBox "Seleccione un Anticipo", vbInformation + vbOKOnly
                Check8.SetFocus
                Salir = 1
                Exit Sub

            ElseIf dt1 = "" Then
                MsgBox "Proporcione la fecha de Cotizacion", vbInformation + vbOKOnly
                dt1.SetFocus
                Salir = 1
                Exit Sub

                Salir = 1
                Exit Sub

            Else

                If Label30 = "" Then
                    combo1_Click
                End If

                If Text5.Text = "" Then
                    Text5.Text = "."
                End If
       
                If txtTitulo.Text = "" Then
                    txtTitulo.Text = "."
                End If
        
                If txtEspe2.Text = "" Then
                    txtEspe2.Text = "."
                End If
       
                If Check3.value = 1 Then
                    DescPorc = 1
                    DescMont = 0

                ElseIf Check4.value = 1 Then
                    DescPorc = 0
                    DescMont = 1
                End If

                If Check8.value = 1 Then
                    Check8.value = 1
                Else
                    Check8.value = 0
                    Text8 = 0
          
                End If
            
                If Check9.value = 1 Then
                    sd1 = 1
                Else
                    sd1 = 0
                End If
   
                If Check7.value = 1 Then
                    Tespecial1 = 1
         
                Else
                    Tespecial1 = 0
        
                End If
        
                suma = 0
                otrocargo = 0
                sumaotrocargo = 0

                'Variable que va sumando los otros cargos y & _
                 le da formato
                sumaotrocargo = sumaotrocargo + otrocargo

                If sumaotrocargo <> 0 Then
                    sumaotrocargo = Format(sumaotrocargo, "##########.##")

                    If sumaotrocargo = Format(sumaotrocargo, "##########.") Then
                        sumaotrocargo = Format(sumaotrocargo, "##########")
                    End If
                End If

                'Ciclo para que se haya llenado de manera & _
                 consecutiva la tabla o grid2

                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Or Grid2.TextMatrix(i, 5) = "" Or Grid2.TextMatrix(i, 6) = "" Or Grid2.TextMatrix(i, 7) = "" Then
                            If MsgBox("La Fila " & i & " de la tabla no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                                Salir = 1
                                Exit Sub
                            Else
                                Eliminafilas (i)
                                Grid2.ROW = Grid2.Rows - 1
                                Grid2.Col = 1
                                Grid2.Col = Grid2.Col
                                Grid2.ROW = Grid2.ROW
                                Grid2.RowSel = Grid2.ROW
                                Grid2.ColSel = Grid2.Col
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
                        sumagrid2 = sumagrid2 + Grid2.TextMatrix(i, 7)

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
                subtotalinicial = sumaotrocargo + sumagrid2

                If subtotalinicial <> 0 Then
                    subtotalinicial = Format(subtotalinicial, "##########.##")

                    If subtotalinicial = Format(subtotalinicial, "##########.") Then
                        subtotalinicial = Format(subtotalinicial, "##########")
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
                    Descuento = (Text3.Text / 100) * subtotalinicial

                    If Descuento <> 0 Then
                        Descuento = Format(Descuento, "##########.##")

                        If Descuento = Format(Descuento, "##########.") Then
                            Descuento = Format(Descuento, "##########")
                        End If
                    End If

                    'Calcula el descuento en cantidad y se le da formato al text4
                    Text4.Text = (Text3.Text / 100) * subtotalinicial

                    If Text4.Text <> 0 Then
                        Text4.Text = Format(Text4.Text, "##########.##")

                        If Text4.Text = Format(Text4.Text, "##########.") Then
                            Text4.Text = Format(Text4.Text, "##########")
                        End If
                    End If

                    'Si el descuento es mayor al subtotalinicial & _
                     manda un mensaje de error

                    If Descuento > subtotalinicial Then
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
            
                    On Error Resume Next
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
                    Text3.Text = (Text4.Text / subtotalinicial) * 100

                    If Text3.Text <> 0 Then
                        Text3.Text = Format(Text3.Text, "###.##")

                        If Text3.Text = Format(Text3.Text, "###.") Then
                            Text3.Text = Format(Text3.Text, "###")
                        End If
                    End If

                    'Si el descuento es mayor al subtotalinicial & _
                     manda un mensaje de error

                    If Descuento > subtotalinicial Then
                        MsgBox "La cantidad de descuento supera el subtotal de la factura." & vbCrLf & " ¡Por favor verifica el descuento que has introducido.!", vbInformation, "Descuento Elevado"
                        Text4.SetFocus
                        Salir = 1
                        Exit Sub
                    End If
                End If

                'Variable que almacena el subtotalfinal con la & _
                 operacion de el subtotalinicial - el descuento
                subtotalfinal = subtotalinicial - Descuento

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
                    IVA = subtotalfinal * (rst.Fields("Porcentaje") / 100)
                Else
                    IVA = 0
                End If
        
                rst.Close
                Set rst = Nothing
        
                If IVA <> 0 Then
                    IVA = Format(IVA, "##########.##")

                    If IVA = Format(IVA, "##########.") Then
                        IVA = Format(IVA, "##########")
                    End If
                End If

                Text17.Text = IVA

                'Variable que trae el total de la factura con & _
                 la suma del subtotalfinal mas el iva
                totalfactura = subtotalfinal + IVA

                If totalfactura <> 0 Then
                    totalfactura = Format(totalfactura, "##########.##")

                    If totalfactura = Format(totalfactura, "##########.") Then
                        totalfactura = Format(totalfactura, "##########")
                    End If
                End If

                Text18.Text = totalfactura
            End If
        End If
    End If

End Sub

Public Sub rellena()

    '    Procedimiento que rellena los textbox correspondiente & _
    '    para que no se dejen vacios

    'si es una cotizacion general entra al procedimiento del check9 (es la opcion de cotizacion gral)
    If Check9.value = 1 Then
        Dim a As Integer

        Set Label75.DataSource = mi_recordset
        Label75.DataField = "seleccion"
    
        If Text21.Text = "" Then
            Text21.Text = "."
        End If
   
        Set Label76.DataSource = mi_recordset
        Label76.DataField = "sd1"
    
        If Check9.value = 1 Then
            Label76 = 1
        Else
            Label76 = 0
        End If
    
        If txtTitulo.Text = "" Then
            txtTitulo.Text = "."
        End If
    
        If txtEspe2.Text = "" Then
            txtEspe2.Text = "."
        End If

        ' si no es cotizacion desglozada entra
    Else

        If Text21.Text = "" Then
            Text21.Text = "."
        End If

        If Text5.Text = "" Then
            Text5.Text = "."
        End If
     
        If txtTitulo.Text = "" Then
            txtTitulo.Text = "."
        End If
    
        If txtEspe2.Text = "" Then
            txtEspe2.Text = "."
        End If
   
    End If

End Sub

Public Sub limpia()

    If Check9.value = 0 And Check7.value = 0 And Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 Then

        Check1.value = 0
        Check2.value = 0
        Check5.value = 0
        Check6.value = 0
        Check7.value = 0
        Check4.value = 0
        Check3.value = 0
        Check8.value = 0
        TipoPLocal = 0
        TipoPForaneo = 0
        TipoPNuevos = 0
        TipoPAnteriores = 0
        sd1 = 0
        Tespecial1 = 0
    Else

        If Check9.value = 1 And Check7.value = 1 Then
            TipoPLocal = 0
            TipoPForaneo = 0
            TipoPNuevos = 0
            TipoPAnteriores = 0
            Check3.value = 0
            Check4.value = 0
            Else: Check9.value = 1 And Check7.value = 0
        
            If Check9.value = 0 And Check7.value = 0 Then
    
                Else: Check9.value = 0 And Check7.value = 1
                TipoPLocal = 0
                TipoPForaneo = 0
                TipoPNuevos = 0
                TipoPAnteriores = 0
            End If
        End If
    End If

End Sub

Public Sub Eliminafilas(ByVal i As Integer)
    Dim m   As Integer
    Dim rst As ADODB.Recordset
    'Procedimiento para eliminar una fila del grid2 o tabla

    On Error Resume Next
    
    Query = "Execute Eliminar6 "
    Query = Query & "" & text1 & ","
    Query = Query & "" & Grid2.TextMatrix(i, 0) & ""
    '    mi_conexion.Execute Query, , adCmdText
    Set mi_comando = New ADODB.Command
    registro = 0
    Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

    Grid2.RemoveItem Grid2.TextMatrix(i, 0)

    Set rst = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta120 " & text1, mi_conexion, rst, False, False)

    Set Label45.DataSource = rst
    Label45.DataField = "Consecutivo"

    m = 1

    While Not rst.EOF

        'Actualiza de nuevo los datos de la Tabla TFacturasDetalle
        Set mi_comando = New ADODB.Command
        
        Query = "Execute Actualizar27 "
        Query = Query & "" & text1.Text & ","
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

Private Sub sal()

    Check7.value = 0

End Sub

Private Sub validacheck()
 
    If Salte = 7 Then
        Exit Sub

    Else
 
        If Check9.value = 1 Then
            If VBuscar = 2 Then
                If Check9.value = 1 And Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
                    If MsgBox("¿Esta seguro de eliminar el detalle?", vbExclamation + vbYesNo, "AVISO") = vbYes Then

                        For i = 1 To Grid2.Rows - 1

                            If Grid2.TextMatrix(i, 2) <> "" Then
                                Grid2.TextMatrix(i, 2) = ""
                            End If

                            If Grid2.TextMatrix(i, 3) <> "" Then
                                Grid2.TextMatrix(i, 3) = ""
                            End If

                            If Grid2.TextMatrix(i, 4) <> "" Then
                                Grid2.TextMatrix(i, 4) = ""
                            End If

                        Next

                        Salte = 0
                        valida = 0
     
                        Check10.value = 0
                        Check11.value = 0
                        Check12.value = 0
                        Check13.value = 0
                        Check14.value = 0
                        Check15.value = 0
                        Check16.value = 0
                        Check17.value = 0
                        Check18.value = 0
                        Check19.value = 0
                        Check20.value = 0
                        Check21.value = 0
                        Check22.value = 0
                        Check23.value = 0
                        Check24.value = 0
                        Check25.value = 0
                        Check26.value = 0
                        Check27.value = 0
                        Check28.value = 0
                        Check29.value = 0
                        Check30.value = 0
                        Check31.value = 0
                        Check32.value = 0
                        Check33.value = 0
                        Check34.value = 0
                        Check35.value = 0
                        Check36.value = 0
                        Check37.value = 0
                        Check38.value = 0
                        Check39.value = 0
                        Check40.value = 0
                        Check46.value = 0
                        Check47.value = 0
                        Check48.value = 0
                        Check49.value = 0
                        Check50.value = 0
                        Check51.value = 0
                        Check52.value = 0
                        Check53.value = 0
                        Check54.value = 0
                        Check55.value = 0
                        Check56.value = 0
                        Check57.value = 0
                        Check58.value = 0
                        Check59.value = 0
                        Check60.value = 0
            
                        Check7.Enabled = True
                        Check5.Enabled = True
                        Check6.Enabled = True
        
                    Else
                        Salte = 1
                        Grid2.Enabled = True
                    End If
     
                ElseIf Check9.value = 1 And Check2.value = 0 And Check1.value = 0 Then

                    If MsgBox("¿Esta seguro de eliminar el detalle?", vbExclamation + vbYesNo, "AVISO") = vbYes Then

                        For i = 1 To Grid2.Rows - 1

                            If Grid2.TextMatrix(i, 2) <> "" Then
                                Grid2.TextMatrix(i, 2) = ""
                            End If

                            If Grid2.TextMatrix(i, 3) <> "" Then
                                Grid2.TextMatrix(i, 3) = ""
                            End If

                            If Grid2.TextMatrix(i, 4) <> "" Then
                                Grid2.TextMatrix(i, 4) = ""
                            End If

                        Next

                        Salte = 0
                        valida = 0
                        Check10.value = 0
                        Check11.value = 0
                        Check12.value = 0
                        Check13.value = 0
                        Check14.value = 0
                        Check15.value = 0
                        Check16.value = 0
                        Check17.value = 0
                        Check18.value = 0
                        Check19.value = 0
                        Check20.value = 0
                        Check21.value = 0
                        Check22.value = 0
                        Check23.value = 0
                        Check24.value = 0
                        Check25.value = 0
                        Check26.value = 0
                        Check27.value = 0
                        Check28.value = 0
                        Check29.value = 0
                        Check30.value = 0
                        Check31.value = 0
                        Check32.value = 0
                        Check33.value = 0
                        Check34.value = 0
                        Check35.value = 0
                        Check36.value = 0
                        Check37.value = 0
                        Check38.value = 0
                        Check39.value = 0
                        Check40.value = 0
                        Check46.value = 0
                        Check47.value = 0
                        Check48.value = 0
                        Check49.value = 0
                        Check50.value = 0
                        Check51.value = 0
                        Check52.value = 0
                        Check53.value = 0
                        Check54.value = 0
                        Check55.value = 0
                        Check56.value = 0
                        Check57.value = 0
                        Check58.value = 0
                        Check59.value = 0
                        Check60.value = 0
                        Check1.Enabled = True
                        Check2.Enabled = True
                    Else
                        Salte = 1
                        Grid2.Enabled = True
                    End If
    
                    If Check9.value = 1 And Check5.value = 0 And Check6.value = 0 And Check7.value = 1 Then
                        If MsgBox("¿Esta seguro de eliminar el detalle?", vbExclamation + vbYesNo, "AVISO") = vbYes Then

                            For i = 1 To Grid2.Rows - 1

                                If Grid2.TextMatrix(i, 2) <> "" Then
                                    Grid2.TextMatrix(i, 2) = ""
                                End If

                                If Grid2.TextMatrix(i, 3) <> "" Then
                                    Grid2.TextMatrix(i, 3) = ""
                                End If

                                If Grid2.TextMatrix(i, 4) <> "" Then
                                    Grid2.TextMatrix(i, 4) = ""
                                End If

                            Next

                            Salte = 0
                            valida = 0
                            Check10.value = 0
                            Check11.value = 0
                            Check12.value = 0
                            Check13.value = 0
                            Check14.value = 0
                            Check15.value = 0
                            Check16.value = 0
                            Check17.value = 0
                            Check18.value = 0
                            Check19.value = 0
                            Check20.value = 0
                            Check21.value = 0
                            Check22.value = 0
                            Check23.value = 0
                            Check24.value = 0
                            Check25.value = 0
                            Check26.value = 0
                            Check27.value = 0
                            Check28.value = 0
                            Check29.value = 0
                            Check30.value = 0
                            Check31.value = 0
                            Check32.value = 0
                            Check33.value = 0
                            Check34.value = 0
                            Check35.value = 0
                            Check36.value = 0
                            Check37.value = 0
                            Check38.value = 0
                            Check39.value = 0
                            Check40.value = 0
                            Check46.value = 0
                            Check47.value = 0
                            Check48.value = 0
                            Check49.value = 0
                            Check50.value = 0
                            Check51.value = 0
                            Check52.value = 0
                            Check53.value = 0
                            Check54.value = 0
                            Check55.value = 0
                            Check56.value = 0
                            Check57.value = 0
                            Check58.value = 0
                            Check59.value = 0
                            Check60.value = 0
                            Check5.Enabled = True
                            Check6.Enabled = True
    
                        Else
                            Salte = 1
                            Grid2.Enabled = True
                        End If
                    End If
                End If

                Exit Sub
            End If
        End If

        If Check7.value = 0 Then
   
            If VBuscar = 2 Then
                If Check5.value = 0 And Check6.value = 0 And Check7.value = 0 Then
                    If MsgBox("¿Esta seguro de eliminar el detalle?", vbExclamation + vbYesNo, "AVISO") = vbYes Then
            
                        Grid2.Clear
                        Grid2.TextMatrix(1, 1) = 1
                        Grid2.Col = 1
                        Grid2.ROW = 1
                        Grid2.ROW = Grid2.ROW
                        Grid2.Col = Grid2.Col
                        Check7.Enabled = True
                        Check5.Enabled = True
                        Check6.Enabled = True
                        Check3.value = 0
                        Text3 = 0
                        Check4.value = 0
                        Text4 = 0
                        Salte = 3
                        valida = 0
                        CabeceraGrid
                    Else
                        Salte = 4
                        Grid2.Enabled = True
                    End If

                ElseIf Check2.value = 0 And Check1.value = 0 Then

                    If MsgBox("¿Esta seguro de eliminar el detalle?", vbExclamation + vbYesNo, "AVISO") = vbYes Then
        
                        Grid2.Clear
                        Grid2.TextMatrix(1, 1) = 1
                        Grid2.Col = 1
                        Grid2.ROW = 1
                        Grid2.ROW = Grid2.ROW
                        Grid2.Col = Grid2.Col
                        Salte = 3
                        CabeceraGrid
                        Check3.value = 0
                        Text3 = 0
                        Check4.value = 0
                        Text4 = 0
                        valida = 0
                 
                    Else
                        Salte = 4
                        Grid2.Enabled = True
                    End If
                End If
            End If
        End If
    End If

End Sub

Private Sub cmdModificar_Click()
    Dim c, x As Integer
    Salte = 7

    If Check9.value = 1 Then

        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta121 " & text1.Text, mi_conexion, mi_recordset, False, False)

        'Si existe la Cotizacion
        If Not mi_recordset.EOF Then

            mi_recordset.Close
            Set mi_recordset = Nothing

            If text1.Text = "" Or cmdAgregar.Enabled = True Then
                MsgBox "Verifique que exista el No. de Cotizacion y que contenga datos", vbExclamation, "Aviso"
            Else

                'Consulta para saber si el anticipo no es cancelado
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta122 " & text1.Text, mi_conexion, mi_recordset, False, False)

                'Si no esta canceldo
                If mi_recordset.EOF Then
                    mi_recordset.Close
                    Set mi_recordset = Nothing

                    'Consulta para saber si el anticipo no ha sido impreso
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta123 " & text1.Text, mi_conexion, mi_recordset, False, False)

                    'si no ha sido impreso
                    If mi_recordset.EOF Then
                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        Dim a As Integer

                        a = 0
                        q = Grid2.Rows - 1
                        q = q

                        For i = 1 To Grid2.Rows - 1
     
                            If Me.Controls("Check" & q).value = 1 Then
                                a = 1
                            End If

                            q = q + 1
                        Next
                                  
                        If a = 0 Then
                            MsgBox "No has seleccionado ninguna opción", vbCritical, "Uniformes ALtima"
                            Exit Sub
                        End If
                      
                        If Check1.value = 1 Then
                            TipoPLocal = 1
                            TipoPForaneo = 0
        
                        ElseIf Check2.value = 1 Then
                            TipoPLocal = 0
                            TipoPForaneo = 1
                        End If

                        If Check5.value = 1 Then
                            TipoPNuevos = 1
                            TipoPAnteriores = 0
                        End If
  
                        If Check6.value = 1 Then
                            TipoPNuevos = 0
                            TipoPAnteriores = 1
                        End If
     
                        If Check9.value = 1 Then
                            sd1 = 1
                        Else
                            sd1 = 0
                        End If

                        If Check7.value = 1 Then
                            Tespecial1 = 1
      
                        Else
                            Tespecial1 = 0
      
                        End If
          
                        'Entra al procedimiento
                        rellena

                        'Si el total de la factura es mayor a 0
                        ' Comando para actualizar un registro
                        Set mi_comando = New ADODB.Command
     
                        Query = "Execute Actualizar28 "
                        Query = Query & "" & text1.Text & ","
                        Query = Query & "'" & dt1 & "',"
                        Query = Query & "" & Label30 & ","
                        Query = Query & "'" & Text5 & "',"
                        Query = Query & "" & TipoPLocal & ","
                        Query = Query & "" & TipoPForaneo & ","
                        Query = Query & "" & TipoPNuevos & ","
                        Query = Query & "" & TipoPAnteriores & ","
                        Query = Query & "" & Tespecial1 & ","
                        Query = Query & "" & subtotalinicial & ","
                        Query = Query & "" & Text16.Text & ","
                        Query = Query & "" & Text17.Text & ","
                        Query = Query & "" & Text18.Text & ","
                        Query = Query & "" & Text3.Text & ","
                        Query = Query & "" & Text4.Text & ","
                        Query = Query & "" & DescPorc & ","
                        Query = Query & "" & DescMont & ","
                        Query = Query & "" & sd1 & ","
                        Query = Query & "'" & txtTitulo & "',"
                        Query = Query & "'" & txtEspe2 & "',"
                        Query = Query & "" & Impuesto1Id & ""
     
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
    
                        Query = "Execute Actualizar29 "
                        Query = Query & "" & Label30 & ","
                        Query = Query & "'" & dt1 & "',"
                        Query = Query & "'" & DTPicker2 & "'"
    
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
         
                        'Se insertan los registros en TDetalle
                        Set mi_recordset = New ADODB.Recordset
                        Set mi_comando = New ADODB.Command
                        registro = 0
                        Call usersesion.EliminarDatos("Execute Eliminar7 " & text1, mi_conexion, mi_comando, registro, False)

                        q = Grid2.Rows - 1
                        q = q
                        c = (q + Grid2.Rows - 1)
                       
                        Dim valorcheck As Integer
                        Dim todo       As String
             
                        If Check9.value = 1 And Check7.value = 0 Then
                            todo = 0

                            For i = 1 To Grid2.Rows - 1

                                If Grid2.TextMatrix(i, 0) <> "" And Grid2.TextMatrix(i, 2) <> "" Then
                 
                                    If Grid2.TextMatrix(i, 1) = "" Then
                                        Grid2.TextMatrix(i, 1) = 1
                                    End If

                                    If Grid2.TextMatrix(i, 3) = "" Then
                                        Grid2.TextMatrix(i, 3) = 0
                                    End If

                                    If Grid2.TextMatrix(i, 4) = "" Then
                                        Grid2.TextMatrix(i, 4) = 0
                                    End If

                                    'Comando para insertar un registro
                 
                                    If Me.Controls("Check" & q).value = 0 Then
                                        valorcheck = 0
                 
                                        Query = "Execute Agregar17 "
                                        Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                        Query = Query & "" & text1 & ","
                                        Query = Query & "" & valorcheck & ","
                                        Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                        Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                                        Query = Query & "" & Grid2.TextMatrix(i, 3) & ","
                                        Query = Query & "'" & Grid2.TextMatrix(i, 4) & "'"
                        
                                        registro = 0
                                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                          
                                        todo = 1
                                    Else
                                        valorcheck = 1
                                        x = q
                                        x = x + 1
                           
                                    End If
                                End If

                                q = q + 1
                  
                                If x = c Then
                                    Grid2.TextMatrix(i, 2) = "Todos"
                                    Grid2.TextMatrix(i, 3) = 100
                                    Grid2.TextMatrix(i, 4) = 100
    
                                    Query = "Execute Agregar18 "
                                    Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                    Query = Query & "" & text1 & ","
                                    Query = Query & "" & valorcheck & ","
                                    Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                    Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                                    Query = Query & "" & Grid2.TextMatrix(i, 3) & ","
                                    Query = Query & "'" & Grid2.TextMatrix(i, 4) & "'"
                     
                                    registro = 0
                                    Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                                End If

                            Next
        
                            Else: Check9.value = 1 And Check7.value = 1
                            q = Grid2.Rows - 1
                            q = q

                            For i = 1 To Grid2.Rows - 1

                                If Grid2.TextMatrix(i, 0) <> "" And Grid2.TextMatrix(i, 2) <> "" Then
            
                                    If Grid2.TextMatrix(i, 1) = "" Then
                                        Grid2.TextMatrix(i, 1) = 1
                                    End If
                
                                    If Grid2.TextMatrix(i, 3) = "" Then
                                        Grid2.TextMatrix(i, 3) = 0
                                    End If
                
                                    If Grid2.TextMatrix(i, 4) = "" Then
                                        Grid2.TextMatrix(i, 4) = 0
                                    End If

                                    'Comando para insertar un registro
                
                                    If Me.Controls("Check" & q).value = 1 Then
                                        valorcheck = 1
                            
                                        Query = "Execute Agregar19 "
                                        Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                        Query = Query & "" & text1 & ","
                                        Query = Query & "" & valorcheck & ","
                                        Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                        Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                                        Query = Query & "" & Grid2.TextMatrix(i, 3) & ","
                                        Query = Query & "'" & Grid2.TextMatrix(i, 4) & "'"
                         
                                        registro = 0
                                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                   
                                    Else
                                        valorcheck = 0
                                    End If
                                End If
            
                                q = q + 1
                            Next
            
                        End If

                        Set mi_recordset = Nothing

                        If registro > 0 Then
                            MsgBox "El registro se ha Actualizado Correctamente", vbInformation + vbOKOnly
                            Grid4.Clear
                            cmdBuscar.Caption = "&Buscar"
                            cmdBuscar.Picture = Picture2.Picture
                            cmdBuscar.ToolTipText = "Buscar un Registro"
                            text1.Locked = False
                            Text2.Enabled = False
                            Text3.Enabled = False
                            Text4.Enabled = False
                            Text5.Enabled = False
                            txtTitulo.Enabled = False
                            txtEspe2.Enabled = False
                            Grid2.Enabled = False
                            Grid2.Visible = False
                            dt1.Enabled = False
                            CmdCalcula.Enabled = False
                           
                            combo1.Clear
                            Combo5.Clear
                            Llenacombo1
                            LlenaCombo5
                            combo1.Enabled = False
                            Combo5.Enabled = False
                            Salte = 7
                            Check1.value = 0
                            Salte = 7
                            Check2.value = 0
                            Salte = 7
                            Check3.value = 0
                            Check8.value = 0
                            Check4.value = 0
                            Salte = 7
                            Check5.value = 0
                            Salte = 7
                            Check6.value = 0
                            Salte = 7
                            Check7.value = 0
                            Salte = 7
                            Check9.Enabled = False
                            text1.Text = ""
                            Text3.Text = 0
                            Text4.Text = 0
                            Text5.Text = ""
                            txtTitulo = ""
                            txtEspe2 = ""
                            Text16.Text = 0
                            Text17.Text = 0
                            Text18.Text = 0
                            Check9.value = 0
                            Check1.Enabled = False
                            Check2.Enabled = False
                            Check3.Enabled = False
                            Check8.Enabled = False
                            Check4.Enabled = False
                            Check5.Enabled = False
                            Check6.Enabled = False
                            Check7.Enabled = False
                            Label58.Visible = False
                            dt1 = Date
                            dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
                            Grid4.Enabled = False
                            Grid4.Visible = False
                            OcultarControles

                            i = 1

                            For i = 1 To Grid2.Rows - 1

                                If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Then
                                    Grid2.Clear
                                    Grid2.TextMatrix(0, 1) = "Cantidad"
                                    Grid2.TextMatrix(0, 2) = "Prenda"
                                    Grid2.TextMatrix(0, 3) = "Composición"
                                    Grid2.TextMatrix(0, 4) = "Costo Unitario"
                                
                                End If

                            Next

                            Grid2.Enabled = False
                          
                            Grid2.Visible = False
                            cmdAgregar.Enabled = True
                            cmdBuscar.Enabled = True
                            cmdModificar.Enabled = False
                            CmdCalcula.Enabled = False
                            cmdGuardar.Enabled = False
                            cmdBusquedaClientes.Enabled = True
                            cmdEliminar.Enabled = False
                            cmdCerrar.Enabled = True
                            text1.SetFocus
                        End If

                    Else
                        MsgBox "No hay cantidad a , por favor verifique que haya introducido algun monto.", vbCritical, "No Hay dinero a Facturar"
                    End If

                Else
                    '
                    MsgBox "La Cotizacion ya ha sido Impresa" & vbCrLf & "   ¡No tienes acceso a ella!", vbCritical, "Acceso Denegado"
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                End If
            End If
        End If

    Else

        If Check7.value = 0 Then
    
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta124 " & text1.Text, mi_conexion, mi_recordset, False, False)

            'Si existe la Cotizacion
            If Not mi_recordset.EOF Then

                mi_recordset.Close
                Set mi_recordset = Nothing

                If text1.Text = "" Or cmdAgregar.Enabled = True Then
                    MsgBox "Verifique que exista el No. de Cotizacion y que contenga datos", vbExclamation, "Aviso"
                Else

                    'Consulta para saber si el anticipo no es cancelado
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta125 " & text1.Text, mi_conexion, mi_recordset, False, False)

                    'Si no esta canceldo
                    If mi_recordset.EOF Then
                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        'Consulta para saber si el anticipo no ha sido impreso
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta126 " & text1.Text, mi_conexion, mi_recordset, False, False)

                        'si no ha sido impreso
                        If mi_recordset.EOF Then
                            mi_recordset.Close
                            Set mi_recordset = Nothing

                            'valida la conbinacion de checks
                            validacheck
                    
                            'Entra al evento del Comando Calcula
                            cmdCalcula_Click

                            If Salir = 1 Then
                                Exit Sub
                            End If
                   
                            rellena
                    
                            If totalfactura > 0 Then

                                ' Comando para actualizar un registro
                                Set mi_comando = New ADODB.Command
                        
                                Query = "Execute Actualizar30 "
                                Query = Query & "" & text1.Text & ","
                                Query = Query & "'" & dt1 & "',"
                                Query = Query & "" & Label30 & ","
                                Query = Query & "'" & Text5 & "',"
                                Query = Query & "" & TipoPLocal & ","
                                Query = Query & "" & TipoPForaneo & ","
                                Query = Query & "" & TipoPNuevos & ","
                                Query = Query & "" & TipoPAnteriores & ","
                                Query = Query & "" & Tespecial1 & ","
                                Query = Query & "" & subtotalinicial & ","
                                Query = Query & "" & Text16.Text & ","
                                Query = Query & "" & Text17.Text & ","
                                Query = Query & "" & Text18.Text & ","
                                Query = Query & "" & Text3.Text & ","
                                Query = Query & "" & Text4.Text & ","
                                Query = Query & "" & DescPorc & ","
                                Query = Query & "" & DescMont & ","
                                Query = Query & "" & Text8 & ","
                                Query = Query & "'" & txtTitulo & "',"
                                Query = Query & "'" & txtEspe2 & "',"
                                Query = Query & "" & Impuesto1Id & ""
                        
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                       
                                Query = "Execute Actualizar31 "
                                Query = Query & "" & Label30 & ","
                                Query = Query & "'" & dt1 & "',"
                                Query = Query & "'" & DTPicker2 & "'"
                       
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                                Set mi_recordset = New ADODB.Recordset
                                Set mi_comando = New ADODB.Command
                                registro = 0
                                Call usersesion.EliminarDatos("Execute Eliminar8 " & text1, mi_conexion, mi_comando, registro, False)

                                'Ciclo para actualizar registros
                                For i = 1 To Grid2.Rows - 1
                                    'Comando para insertar un registro
                                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                                        If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" And Grid2.TextMatrix(i, 4) <> "" Then
                                         
                                            If Grid2.TextMatrix(i, 5) = "" Then
                                                Grid2.TextMatrix(i, 5) = "."
                                            End If
                                         
                                            If Grid2.TextMatrix(i, 7) = "" Then
                                                Grid2.TextMatrix(i, 7) = 0
                                            End If
                                        
                                            If Grid2.TextMatrix(i, 9) = "" Then
                                                Grid2.TextMatrix(i, 9) = "."
                                            End If

                                            'Comando para insertar un registro
                                        
                                            Query = "Execute Agregar20 "
                                            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                            Query = Query & "" & text1.Text & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                                            Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
                                            Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
                                            Query = Query & "'" & Grid2.TextMatrix(i, 5) & "',"
                                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 8) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 9) & ""
                                        
                                            registro = 0
                                            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                        
                                        End If
                                    End If

                                Next i
              
                                If registro > 0 Then
                                    Grid4.Clear
                                    MsgBox "El registro ha sido modificado", vbInformation + vbOKOnly
                                    cmdBuscar.Caption = "&Buscar"
                                    cmdBuscar.Picture = Picture2.Picture
                                    cmdBuscar.ToolTipText = "Buscar un Registro"
                                    text1.Locked = False
                                    Text2.Enabled = False
                                    Text3.Enabled = False
                                    Text8.Enabled = False
                                    Text4.Enabled = False
                                    Text5.Enabled = False
                                    txtTitulo.Enabled = False
                                    txtEspe2.Enabled = False
                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    dt1.Enabled = False
                                    CmdCalcula.Enabled = False
                                    combo1.Clear
                                    Combo5.Clear
                                    Llenacombo1
                                    LlenaCombo5
                                    combo1.Enabled = False
                                    Combo5.Enabled = False
                                    Check1.value = 0
                                    Check2.value = 0
                                    Check3.value = 0
                                    Check8.value = 0
                                    Check4.value = 0
                                    Check5.value = 0
                                    Check6.value = 0
                                    Check7.value = 0
                                    Check1.Enabled = False
                                    Check2.Enabled = False
                                    Check3.Enabled = False
                                    Check8.Enabled = False
                                    Check4.Enabled = False
                                    Check5.Enabled = False
                                    Check6.Enabled = False
                                    Check7.Enabled = False
                                    text1.Text = ""
                   
                                    Text3.Text = 0
                                    Text2.Text = 0
                                    Text4.Text = 0
                                    Text8.Text = 0
                                    Text5.Text = ""
                                    txtTitulo = ""
                                    txtEspe2 = ""
                                    Text16.Text = 0
                                    Text17.Text = 0
                                    Text18.Text = 0
                                    Label58.Visible = False
                                    dt1 = Date
                                    dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
                                    Grid4.Enabled = False
                                    Grid4.Visible = False
                                    OcultarControles

                                    i = 1

                                    For i = 1 To Grid2.Rows - 1

                                        If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Or Grid2.TextMatrix(i, 8) <> "" Or Grid2.TextMatrix(i, 9) <> "" Then
                                            Grid2.Clear
                                            Grid2.TextMatrix(0, 1) = "Cantidad"
                                            Grid2.TextMatrix(0, 2) = "Prenda"
                                            Grid2.TextMatrix(0, 3) = "Composición"
                                            Grid2.TextMatrix(0, 4) = "Costo Unitario"
                                            Grid2.TextMatrix(0, 5) = "Importe"
                                            Grid2.TextMatrix(0, 6) = "Observación"
                                            Grid2.TextMatrix(0, 7) = "Observación"
                                            Grid2.TextMatrix(0, 8) = "Observación"
                                            Grid2.TextMatrix(0, 9) = "Observación"
                                
                                        End If

                                    Next

                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    cmdAgregar.Enabled = True
                                    cmdBuscar.Enabled = True
                                    cmdModificar.Enabled = False
                                    CmdCalcula.Enabled = False
                                    cmdGuardar.Enabled = False
                                    cmdBusquedaClientes.Enabled = True
                                    cmdEliminar.Enabled = False
                                    cmdCerrar.Enabled = True
                                    text1.SetFocus
                                End If

                            Else
                                MsgBox "No hay cantidad a , por favor verifique que haya introducido algun monto.", vbCritical, "No Hay dinero a Facturar"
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

            '*****************************************************************************************
            '********************************** Precio Especial **************************************
            '*****************************************************************************************

            Else: Check7.value = 1

            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta127 " & text1.Text, mi_conexion, mi_recordset, False, False)

            'Si existe la Cotizacion
            If Not mi_recordset.EOF Then

                mi_recordset.Close
                Set mi_recordset = Nothing

                If text1.Text = "" Or cmdAgregar.Enabled = True Then
                    MsgBox "Verifique que exista el No. de Cotizacion y que contenga datos", vbExclamation, "Aviso"
                Else

                    'Consulta para saber si el anticipo no es cancelado
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta128 " & text1.Text, mi_conexion, mi_recordset, False, False)

                    'Si no esta canceldo
                    If mi_recordset.EOF Then
                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        'Consulta para saber si el anticipo no ha sido impreso
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta129 " & text1.Text, mi_conexion, mi_recordset, False, False)

                        'si no ha sido impreso
                        If mi_recordset.EOF Then
                            mi_recordset.Close
                            Set mi_recordset = Nothing

                            cmdCalcula_Click

                            If Salir = 1 Then
                                Exit Sub
                            End If

                            rellena

                            If totalfactura > 0 Then

                                ' Comando para actualizar un registro
                                Set mi_comando = New ADODB.Command
                        
                                Query = "Execute Actualizar32 "
                                Query = Query & "" & text1.Text & ","
                                Query = Query & "'" & dt1 & "',"
                                Query = Query & "" & Label30 & ","
                                Query = Query & "'" & Text5 & "',"
                                Query = Query & "" & TipoPLocal & ","
                                Query = Query & "" & TipoPForaneo & ","
                                Query = Query & "" & TipoPNuevos & ","
                                Query = Query & "" & TipoPAnteriores & ","
                                Query = Query & "" & Tespecial1 & ","
                                Query = Query & "" & subtotalinicial & ","
                                Query = Query & "" & Text16.Text & ","
                                Query = Query & "" & Text17.Text & ","
                                Query = Query & "" & Text18.Text & ","
                                Query = Query & "" & Text8 & ","
                                Query = Query & "" & Text3.Text & ","
                                Query = Query & "" & Text4.Text & ","
                                Query = Query & "'" & txtTitulo & "',"
                                Query = Query & "'" & txtEspe2 & "',"
                                Query = Query & "" & Impuesto1Id & ""
                        
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                       
                                Query = "Execute Actualizar33 "
                                Query = Query & "" & Label30 & ","
                                Query = Query & "'" & dt1 & "',"
                                Query = Query & "'" & DTPicker2 & "'"
                       
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                      
                                Set mi_recordset = New ADODB.Recordset
                                Set mi_comando = New ADODB.Command
                                registro = 0
                                Call usersesion.EliminarDatos("Execute Eliminar9 " & text1, mi_conexion, mi_comando, registro, False)

                                'Ciclo para actualizar registros
                                For i = 1 To Grid2.Rows - 1

                                    'Comando para insertar un registro
                                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                                        If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" And Grid2.TextMatrix(i, 4) <> "" Then

                                            If Grid2.TextMatrix(i, 5) = "" Then
                                                Grid2.TextMatrix(i, 5) = "."
                                            End If

                                            If Grid2.TextMatrix(i, 6) = "" Then
                                                Grid2.TextMatrix(i, 6) = 0
                                            End If

                                            'Comando para insertar un registro
                                        
                                            Query = "Execute Agregar21 "
                                            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                                            Query = Query & "" & text1.Text & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                                            Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
                                            Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
                                            Query = Query & "'" & Grid2.TextMatrix(i, 5) & "',"
                                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ""
                                        
                                            registro = 0
                                            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                        
                                        End If
                                    End If

                                Next i
              
                                If registro > 0 Then
                                    Grid4.Clear
                                    MsgBox "El registro ha sido modificado", vbInformation + vbOKOnly
                                    cmdBuscar.Caption = "&Buscar"
                                    cmdBuscar.Picture = Picture2.Picture
                                    cmdBuscar.ToolTipText = "Buscar un Registro"
                                    text1.Locked = False
                                    Text2.Enabled = False
                                    Text3.Enabled = False
                                    Text4.Enabled = False
                                    Text5.Enabled = False
                                    txtTitulo.Enabled = False
                                    txtEspe2.Enabled = False
                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    dt1.Enabled = False
                                    CmdCalcula.Enabled = False
                                    combo1.Clear
                                    Combo5.Clear
                                    Llenacombo1
                                    LlenaCombo5
                                    combo1.Enabled = False
                                    Combo5.Enabled = False
                                    Check1.value = 0
                                    Check2.value = 0
                                    Check3.value = 0
                                    Check8.value = 0
                                    Check4.value = 0
                                    Check5.value = 0
                                    Check6.value = 0
                                    Check7.value = 0
                                    Check1.Enabled = False
                                    Check2.Enabled = False
                                    Check3.Enabled = False
                                    Check8.Enabled = False
                                    Check4.Enabled = False
                                    Check5.Enabled = False
                                    Check6.Enabled = False
                                    Check7.Enabled = False
                                    text1.Text = ""
                   
                                    Text3.Text = 0
                                    Text2.Text = 0
                                    Text4.Text = 0
                                    Text5.Text = ""
                                    txtTitulo = ""
                                    txtEspe2 = ""
                                    Text8.Text = 0
                                    Text16.Text = 0
                                    Text17.Text = 0
                                    Text18.Text = 0
                                    Label58.Visible = False
                                    dt1 = Date
                                    dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
                                    Grid4.Enabled = False
                                    Grid4.Visible = False
                                    OcultarControles

                                    i = 1

                                    For i = 1 To Grid2.Rows - 1

                                        If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Then
                                            Grid2.Clear
                                            Grid2.TextMatrix(0, 1) = "Cantidad"
                                            Grid2.TextMatrix(0, 2) = "Prenda"
                                            Grid2.TextMatrix(0, 3) = "Composición"
                                            Grid2.TextMatrix(0, 4) = "Especificacion"
                                            Grid2.TextMatrix(0, 5) = "PRecio Especial"
                                            Grid2.TextMatrix(0, 6) = "Total"
                                            Grid2.TextMatrix(0, 7) = "Total"
                                        End If

                                    Next

                                    Grid2.Enabled = False
                                    Grid2.Visible = False
                                    cmdAgregar.Enabled = True
                                    cmdBuscar.Enabled = True
                                    cmdModificar.Enabled = False
                                    cmdBusquedaClientes.Enabled = True
                                    CmdCalcula.Enabled = False
                                    cmdGuardar.Enabled = False
                                    cmdEliminar.Enabled = False
                                    cmdCerrar.Enabled = True
                                    text1.SetFocus
                                End If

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
        End If
    End If

End Sub

Public Sub llenaGrid4()
    Dim i As Integer
    
    If Check9.value = 1 Then
    
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta130 " & text1, mi_conexion, mi_recordset, False, False)
    
        Set Label49.DataSource = mi_recordset
        Label49.DataField = "seleccion"
        Set Label50.DataSource = mi_recordset
        Label50.DataField = "Prenda"
        Set Label51.DataSource = mi_recordset
        Label51.DataField = "Composicion"
        Set Label52.DataSource = mi_recordset
        Label52.DataField = "Tplano"
        Set Label53.DataSource = mi_recordset
        Label53.DataField = "Polylana"
        
        Grid4.Rows = mi_recordset.RecordCount + 1
    
        i = 1
    
        While Not mi_recordset.EOF
            Grid4.TextMatrix(i, 1) = Label49  'Cantidad
            Grid4.TextMatrix(i, 2) = Label50  'Prenda
            Grid4.TextMatrix(i, 3) = Label51  'Composicion
            Grid4.TextMatrix(i, 4) = Label52  'Especificacion
            Grid4.TextMatrix(i, 5) = Label53  'PUnitario
            mi_recordset.MoveNext
            i = i + 1
        Wend
    
        mi_recordset.Close
        Set mi_recordset = Nothing
     
        Grid4.Rows = 11
     
    Else
    
        If Check7.value = 0 Then
    
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta131 " & text1, mi_conexion, mi_recordset, False, False)
    
            Set Label80.DataSource = mi_recordset
            Label80.DataField = "coordinado"
            Set Label49.DataSource = mi_recordset
            Label49.DataField = "coordinado"
            Set Label50.DataSource = mi_recordset
            Label50.DataField = "Prenda"
            Set Label51.DataSource = mi_recordset
            Label51.DataField = "Composicion"
            Set Label52.DataSource = mi_recordset
            Label52.DataField = "Especificacion"
            Set Label53.DataSource = mi_recordset
            Label53.DataField = "PUnitario"
            Set Label54.DataSource = mi_recordset
            Label54.DataField = "MAdicional"
            Set Label2.DataSource = mi_recordset
            Label2.DataField = "Importe"
            Set Label23.DataSource = mi_recordset
            Label23.DataField = "Total"
    
            Grid4.Rows = mi_recordset.RecordCount + 1
    
            i = 1
    
            While Not mi_recordset.EOF
                Grid4.TextMatrix(i, 1) = Label49  'Cantidad
                Grid4.TextMatrix(i, 2) = Label49  'Cantidad
                Grid4.TextMatrix(i, 3) = Label50  'Prenda
                Grid4.TextMatrix(i, 4) = Label51  'Composicion
                Grid4.TextMatrix(i, 5) = Label52  'Especificacion
                Grid4.TextMatrix(i, 6) = Label53  'PUnitario
                Grid4.TextMatrix(i, 7) = Label54  'MAdicional
                Grid4.TextMatrix(i, 8) = Label2   'total
                Grid4.TextMatrix(i, 9) = Label23   'total
                mi_recordset.MoveNext
                i = i + 1
            Wend
    
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            Else: Check7.value = 1
    
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta132 " & text1, mi_conexion, mi_recordset, False, False)

            Set Label80.DataSource = mi_recordset
            Label80.DataField = "coordinado"
            Set Label49.DataSource = mi_recordset
            Label49.DataField = "coordinado"
            Set Label50.DataSource = mi_recordset
            Label50.DataField = "Prenda"
            Set Label51.DataSource = mi_recordset
            Label51.DataField = "Composicion"
            Set Label52.DataSource = mi_recordset
            Label52.DataField = "Especificacion"
            Set Label2.DataSource = mi_recordset
            Label2.DataField = "PUnitario"
            Set Label23.DataSource = mi_recordset
            Label23.DataField = "Total"

            Grid4.Rows = mi_recordset.RecordCount + 1

            i = 1

            While Not mi_recordset.EOF
                Grid4.TextMatrix(i, 1) = Label80  'Cantidad
                Grid4.TextMatrix(i, 2) = Label49  'Cantidad
                Grid4.TextMatrix(i, 3) = Label50  'Prenda
                Grid4.TextMatrix(i, 4) = Label51  'Composicion
                Grid4.TextMatrix(i, 5) = Label52  'Especificacion
                Grid4.TextMatrix(i, 6) = Label2  'PUnitario
                Grid4.TextMatrix(i, 7) = Label23  'MAdicional
            
                mi_recordset.MoveNext
                i = i + 1
            Wend

            mi_recordset.Close
            Set mi_recordset = Nothing
        
        End If
    
    End If

End Sub

Private Sub cmdEliminar_Click()

    If text1.Text = "" Then
        MsgBox "Introduce un numero de Cotización a Anular", vbExclamation + vbOKOnly
        text1.SetFocus
    Else
        'Consulta para saber si la factura no esta cancelada
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta133 " & text1.Text, mi_conexion, mi_recordset, False, False)

        'Si no esta cancelada
        If Not mi_recordset.EOF Then

            mi_recordset.Close
            Set mi_recordset = Nothing

            If MsgBox("¿Esta seguro que desea Anular o Cancelar la Cotización?" & vbCrLf & "Despues de esto no podra cambiar el anticipo de la Cotización.", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                'Contraseña para poder Cancelar una factura
                Dim Borra  As String, comentario As String
                Dim existe As Integer

                Do
                    Borra = Trim(UCase(InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  Anular o Cancelar.", Space(22) & "¡Uniformes Altima ! ")))

                    'Consulta para saber si el No. Factura existe
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta134 '" & Borra & "'", mi_conexion, mi_recordset, False, False)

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
                    comentario = mi_recordset("IdUsuario").value

                    mi_recordset.Close
                    Set mi_recordset = Nothing

                    comentario = "Esta Cotizacion fue Cancelada por: " & comentario & " en fecha y hora: " & Date & " " & Time

                    Set mi_recordset = New ADODB.Recordset

                    If MsgBox("¿Esta seguro de eliminar el registro?", vbExclamation + vbYesNo, "AVISO") = vbYes Then
                        Set mi_recordset = New ADODB.Recordset
                        Set mi_comando = New ADODB.Command
                        registro = 0
                        Call usersesion.EliminarDatos("Execute Eliminar10 " & text1, mi_conexion, mi_comando, registro, False)
                        Set mi_comando = New ADODB.Command
                        registro = 0
                        Call usersesion.EliminarDatos("Execute Eliminar11 " & text1, mi_conexion, mi_comando, registro, False)
                    
                        If registro > 0 Then
                            MsgBox "El registro ha sido Cancelado", vbInformation + vbOKOnly
                            Grid4.Clear
                            cmdBuscar.Caption = "&Buscar"
                            cmdBuscar.Picture = Picture2.Picture
                            cmdBuscar.ToolTipText = "Buscar un Registro"
                            text1.Locked = False
                            Text3.Enabled = False
                            Text4.Enabled = False
                            Text5.Enabled = False
                            txtTitulo.Enabled = False
                            txtEspe2.Enabled = False
                            Text16.Locked = True
                            Text17.Locked = True
                            Text18.Locked = True
                            Grid2.Enabled = False
                            Grid2.Visible = False
                            dt1.Enabled = False
                            CmdCalcula.Enabled = False
                            combo1.Clear
                            Combo5.Clear
                            Llenacombo1
                            LlenaCombo5
                            combo1.Enabled = False
                            Combo5.Enabled = False
                            Check1.value = 0
                            Check2.value = 0
                            Check3.value = 0
                            Check8.value = 0
                            Check4.value = 0
                            Check5.value = 0
                            Check6.value = 0
                            Check7.value = 0
                            Check1.Enabled = False
                            Check2.Enabled = False
                            Check3.Enabled = False
                            Check8.Enabled = False
                            Check4.Enabled = False
                            Check5.Enabled = False
                            Check6.Enabled = False
                            Check7.Enabled = False
                            text1.Text = ""
                            Text3.Text = 0
                            Text4.Text = 0
                            Text5.Text = ""
                            txtTitulo = ""
                            txtEspe2 = ""
                            Text16.Text = 0
                            Text17.Text = 0
                            Text18.Text = 0
                            Label58.Visible = False
                            dt1 = Date
                            dt1.ToolTipText = "La Fecha de Factura es: " & Format(dt1, "dddd, d mmmm yyyy")
                            Grid4.Enabled = False
                            Grid4.Visible = False
                            OcultarControles

                            i = 1

                            For i = 1 To Grid2.Rows - 1

                                If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Or Grid2.TextMatrix(i, 7) <> "" Or Grid2.TextMatrix(i, 8) <> "" Or Grid2.TextMatrix(i, 9) <> "" Then
                                    Grid2.Clear
                                    Grid2.TextMatrix(0, 1) = "Cantidad"
                                    Grid2.TextMatrix(0, 2) = "Prenda"
                                    Grid2.TextMatrix(0, 3) = "Composición"
                                    Grid2.TextMatrix(0, 4) = "Costo Unitario"
                                    Grid2.TextMatrix(0, 5) = "Importe"
                                    Grid2.TextMatrix(0, 6) = "Observación"
                                    Grid2.TextMatrix(0, 7) = "Observación"
                                    Grid2.TextMatrix(0, 8) = "Observación"
                                    Grid2.TextMatrix(0, 9) = "Observación"
                            
                                End If

                            Next

                            Grid2.Enabled = False
                            Grid2.Visible = False
                            cmdAgregar.Enabled = True
                            cmdBuscar.Enabled = True
                            cmdModificar.Enabled = False
                            CmdCalcula.Enabled = False
                            cmdGuardar.Enabled = False
                            cmdEliminar.Enabled = False
                            cmdCerrar.Enabled = True
                            text1.SetFocus
                        End If

                    Else
                        MsgBox "El registro no se Eliminó", vbCritical, "AVISO"
                    End If
                End If
            End If

        Else
            MsgBox "  No puede eliminar la cotizacion " & vbCrLf & "Posiblemente no tenga permisos", vbInformation + vbOKOnly
        End If
    End If

End Sub

Private Sub combo1_Click()
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta135 '" & combo1.Text & "'", mi_conexion, mi_recordset, False, False)

    Set Label30.DataSource = mi_recordset
    Label30.DataField = "NumCliente"
    Label30 = Label30
        
    Set Label60.DataSource = rst
    Label60.DataField = "NomCliente"
    Label60 = Label60

    Set Label24.DataSource = rst
    Label24.DataField = "especial1"
    Label24 = Label24
    Salir = 0
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Private Sub combo1_Validate(KeepFocus As Boolean)
    'Procedimiento que valida si el registro & _
     que selecciono existe
    Set rst = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta136 '" & combo1.Text & "'", mi_conexion, rst, False, False)

    Set Label30.DataSource = rst
    Label30.DataField = "NumCliente"
    Label30 = Label30

    rst.Close
    Set rst = Nothing
    
    If Label30 = "" Then
        Exit Sub
        MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        KeepFocus = True
    Else
        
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

Private Sub combo1_Change()
    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long
    Dim strPartial As String, strTotal As String

    'Prevent processing as a result of changes from code
    If m_bEditFromCode Then
        m_bEditFromCode = False
        Exit Sub
    End If
    
    With combo1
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

Public Sub Llenacombo1()

    With combo1
        .Clear
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta137", mi_conexion, rst, False, False)

        While Not rst.EOF
            Me.combo1.AddItem rst("NomCliente").value
            rst.MoveNext
        Wend
        rst.Close
        Set rst = Nothing
    End With

End Sub

Public Sub Llenacombo2()

    With Combo2
        .Clear
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta138", mi_conexion, mi_recordset, False, False)
        
        Me.Combo2.AddItem ""
        While Not mi_recordset.EOF
            Me.Combo2.AddItem mi_recordset("Prenda").value
            mi_recordset.MoveNext
        Wend
        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub LlenaCombo5()
    Impuesto1Id = 0

    With Combo5
        .Clear
        Set rst = New ADODB.Recordset
    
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

Private Sub Check1_Click()

    If Salte = 7 Then ' debe de ser 7 unicamente cuando vaya a guardar
        Check9.Enabled = False
    ElseIf Salte = 4 Then
        Salte = 8
        Exit Sub
    ElseIf Salte = 1 Then
        Salte = 8
        Exit Sub
    Else
        Salte = 6   'debe de ser 6 cuando se vaya a modificar
    End If

    If Check9.value = 1 And Check7 = 0 Then
        If Check1.value = Checked Then
            Check2.Enabled = False
            Check2.value = 0
       
        ElseIf Check9.value = 1 And Check7 = 1 Then
            Check2.Enabled = True
        
        ElseIf Check9.value = 1 Then
            validacheck
             
            If Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 Then
                CabeceraGrid
                Check10.Visible = False
                Check11.Visible = False
                Check12.Visible = False
                Check13.Visible = False
                Check14.Visible = False
                Check15.Visible = False
                Check16.Visible = False
                Check17.Visible = False
                Check18.Visible = False
                Check19.Visible = False
                Check20.Visible = False
                Check21.Visible = False
                Check22.Visible = False
                Check23.Visible = False
                Check24.Visible = False
                Check25.Visible = False
                Check26.Visible = False
                Check27.Visible = False
                Check28.Visible = False
                Check29.Visible = False
                Check30.Visible = False
                Check31.Visible = False
                Check32.Visible = False
                Check33.Visible = False
                Check34.Visible = False
                Check35.Visible = False
                Check36.Visible = False
                Check37.Visible = False
                Check38.Visible = False
                Check39.Visible = False
                Check40.Visible = False
                Check46.Visible = False
                Check47.Visible = False
                Check48.Visible = False
                Check49.Visible = False
                Check50.Visible = False
                Check51.Visible = False
                Check52.Visible = False
                Check53.Visible = False
                Check54.Visible = False
                Check55.Visible = False
                Check56.Visible = False
                Check57.Visible = False
                Check58.Visible = False
                Check59.Visible = False
                Check60.Visible = False
    
                If cmdModificar.Enabled = True Then
                    Check9.Enabled = False
                Else
                    Check9.Enabled = True
                End If
            End If
  
            If Salte = 1 Then
                Check2.Enabled = False
                Check1.value = 1
            Else
            End If
        End If

        validacheck9
    Else
   
        If Check1.value = Checked Then
            Check2.Enabled = False
            Check2.value = 0
            Check9.Enabled = False
            Check9.value = 0
            checar
        ElseIf Check1.value = 0 And Check6.value = 1 Then
            Check9.Enabled = False
            Check9.value = 0
            Check2.Enabled = True
            validacheck
        ElseIf Check1.value = 0 And Check5.value = 1 Then
            Check2.Enabled = True
            validacheck
            Check9.Enabled = False
            Check9.value = 0
    
        Else
            Check2.Enabled = True

            If cmdModificar.Enabled = True Then
                Check9.Enabled = False
            Else
                Check9.Enabled = True
            End If
        End If
    End If

    If Salte = 4 Then
        Check2.Enabled = False
        Check1.value = 1
        Else: Salte = 3
    End If

End Sub

Private Sub Check1_KeyPress(KeyAscii As Integer)

    If KeyAscii = vbKeyReturn Then
        Check1.value = 1
        ' Si se pulsa ESC, cancelar la edición
    ElseIf KeyAscii = vbKeyEscape Then
        Check1.value = 0
    End If

End Sub

Private Sub Check2_Click()

    If Salte = 7 Then ' debe de ser 7 unicamente cuando vaya a guardar
        Check9.Enabled = False
    ElseIf Salte = 4 Then
        Salte = 8
        Exit Sub
    ElseIf Salte = 1 Then
        Salte = 8
        Exit Sub
    Else
        Salte = 6   'debe de ser 6 cuando se vaya a modificar
    End If

    If Check9.value = 1 And Check7.value = 0 Then
    
        If Check2.value = Checked Then
            Check1.Enabled = False
            Check1.value = 0
    
        Else
         
            validacheck

            If Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 Then
                CabeceraGrid
                Check10.Visible = False
                Check11.Visible = False
                Check12.Visible = False
                Check13.Visible = False
                Check14.Visible = False
                Check15.Visible = False
                Check16.Visible = False
                Check17.Visible = False
                Check18.Visible = False
                Check19.Visible = False
                Check20.Visible = False
                Check21.Visible = False
                Check22.Visible = False
                Check23.Visible = False
                Check24.Visible = False
                Check25.Visible = False
                Check26.Visible = False
                Check27.Visible = False
                Check28.Visible = False
                Check29.Visible = False
                Check30.Visible = False
                Check31.Visible = False
                Check32.Visible = False
                Check33.Visible = False
                Check34.Visible = False
                Check35.Visible = False
                Check36.Visible = False
                Check37.Visible = False
                Check38.Visible = False
                Check39.Visible = False
                Check40.Visible = False
                Check46.Visible = False
                Check47.Visible = False
                Check48.Visible = False
                Check49.Visible = False
                Check50.Visible = False
                Check51.Visible = False
                Check52.Visible = False
                Check53.Visible = False
                Check54.Visible = False
                Check55.Visible = False
                Check56.Visible = False
                Check57.Visible = False
                Check58.Visible = False
                Check59.Visible = False
                Check60.Visible = False
    
                If cmdModificar.Enabled = True Then
                    Check9.Enabled = False
                Else
                    Check9.Enabled = True
                End If
            End If
        
        End If

        validacheck9
  
    ElseIf Check9.value = 1 And Check7.value = 1 Then
        Check2.Enabled = False

    Else

        If Check7.value = 0 Then

            If Check2.value = Checked Then
                Check1.Enabled = False
                Check1.value = 0
                Check9.Enabled = False
                Check9.value = 0
                checar
     
            ElseIf Check2.value = 0 And Check6.value = 1 Then
                Check1.Enabled = True
                validacheck
                Check9.Enabled = False
                Check9.value = 0
       
            ElseIf Check2.value = 0 And Check5.value = 1 Then
                Check9.Enabled = False
                Check9.value = 0
                Check1.Enabled = True
                validacheck
            Else
                Check1.Enabled = True

                If cmdModificar.Enabled = True Then
                    Check9.Enabled = False
                Else
                    Check9.Enabled = True
                End If
            End If
        End If
  
    End If

    If Salte = 1 Then
        Check2.Enabled = True
        Check2.value = 1
    Else
  
    End If

    If Salte = 4 Then
        Check1.Enabled = False
        Check2.value = 1
        Else: Salte = 3
    End If

End Sub

Private Sub Check2_KeyPress(KeyAscii As Integer)

    If KeyAscii = vbKeyReturn Then
        Check2.value = 1
        ' Si se pulsa ESC, cancelar la edición
    ElseIf KeyAscii = vbKeyEscape Then
        Check2.value = 0
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    'CONVERTIR A MAYUSCULAS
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
    mi_conexion.Close
    Unload Me
End Sub

Private Sub Check3_Click()
    
    If Check3.value = Checked Then
        Text3.Enabled = True

        If Len(Text3.Text) <> 0 Then
            Text3.SelLength = Len(Text3.Text)
            Check8.value = 1
            Text3.SetFocus
        Else
            Text3.SetFocus
        End If

        If Check4.Enabled = True Then
            activod = 1
            Check4.Enabled = False
            Check4.value = 0
            Check8.value = 1
            Text4.Enabled = False
            Text3.SetFocus
        Else
            activod = 0
        End If

    Else
        Text3.Enabled = False
        Text3.Text = 0
        Check8.value = 0
        Check4.Enabled = True

        If activod = 0 Then
            Check4.Enabled = True
            Check4.value = 0
            Text4.Text = 0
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

    If Check4.value = Checked Then
        Text4.Enabled = True

        If Len(Text4.Text) <> 0 Then
            Text4.SelLength = Len(Text4.Text)
            Check8.value = 1
            Text4.SetFocus
        Else
            Text4.SetFocus
        End If

        If Check3.Enabled = True Then
            activod = 1
            Check3.Enabled = False
            Check3.value = 0
            Check8.value = 1
            Text3.Enabled = False
            Text4.SetFocus
        Else
            activod = 0
        End If

    Else
        Text4.Enabled = False
        Text4.Text = 0
        Text3.Text = 0
        Check8.value = 0
        Check3.Enabled = True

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

    If Salte = 7 Then ' debe de ser 7 unicamente cuando vaya a guardar
        Check9.Enabled = False
    ElseIf Salte = 4 Then
        Salte = 8
        Exit Sub
    ElseIf Salte = 1 Then
        Salte = 8
        Exit Sub
    Else
        Salte = 6   'debe de ser 6 cuando se vaya a modificar
    End If

    If Check9.value = 1 And Check7.value = 0 Then
        If Check5.value = Checked Then
            Check6.Enabled = False
            Check6.value = 0
            Check7.Enabled = False
            Check7.value = 0
       
        ElseIf Check9.value = 1 And Check7.value = 1 Then
            Check6.Enabled = True
            Check7.Enabled = True
    
        ElseIf Check9.value = 1 And Check7.value = 0 Then
            validacheck

            If Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 Then
                CabeceraGrid
                Check10.Visible = False
                Check11.Visible = False
                Check12.Visible = False
                Check13.Visible = False
                Check14.Visible = False
                Check15.Visible = False
                Check16.Visible = False
                Check17.Visible = False
                Check18.Visible = False
                Check19.Visible = False
                Check20.Visible = False
                Check21.Visible = False
                Check22.Visible = False
                Check23.Visible = False
                Check24.Visible = False
                Check25.Visible = False
                Check26.Visible = False
                Check27.Visible = False
                Check28.Visible = False
                Check29.Visible = False
                Check30.Visible = False
                Check31.Visible = False
                Check32.Visible = False
                Check33.Visible = False
                Check34.Visible = False
                Check35.Visible = False
                Check36.Visible = False
                Check37.Visible = False
                Check38.Visible = False
                Check39.Visible = False
                Check40.Visible = False
                Check46.Visible = False
                Check47.Visible = False
                Check48.Visible = False
                Check49.Visible = False
                Check50.Visible = False
                Check51.Visible = False
                Check52.Visible = False
                Check53.Visible = False
                Check54.Visible = False
                Check55.Visible = False
                Check56.Visible = False
                Check57.Visible = False
                Check58.Visible = False
                Check59.Visible = False
                Check60.Visible = False
    
                If cmdModificar.Enabled = True Then
                    Check9.Enabled = False
                Else
                    Check9.Enabled = True
                End If
            End If
   
            If Salte = 1 Then
                Check6.Enabled = False
                Check7.Enabled = False
                Check5.value = 1
            Else
   
            End If

        End If

        validacheck9
  
    Else
  
        If Check7.value = 0 Then
  
            If Check5.value = Checked Then
                Check6.Enabled = False
                Check6.value = 0
                Check7.Enabled = False
                Check7.value = 0
                Check9.Enabled = False
                Check9.value = 0
                checar
            ElseIf Check5.value = 0 And Check1.value = 1 Then
                Check5.Enabled = True
                Check7.Enabled = True
                Check6.Enabled = True
                validacheck
                Check9.Enabled = False
                Check9.value = 0
    
            ElseIf Check5.value = 0 And Check2.value = 1 Then
                Check9.Enabled = False
                Check9.value = 0
                Check5.Enabled = True
                Check7.Enabled = True
                Check6.Enabled = True
                checar
                validacheck
    
            Else
                Check6.Enabled = True
                Check7.Enabled = True

                If cmdModificar.Enabled = True Then
                    Check9.Enabled = False
                Else
                    Check9.Enabled = True
                End If

            End If
    
            Else: Check7.value = 1
            Check5.value = 0
        End If
    End If

    If Salte = 4 Then
        Check6.Enabled = False
        Check7.Enabled = False
        Check5.value = 1
        Else: Salte = 3
    End If

    '
End Sub

Private Sub Check5_KeyPress(KeyAscii As Integer)

    If KeyAscii = vbKeyReturn Then
        Check5.value = 1
        ' Si se pulsa ESC, cancelar la edición
    ElseIf KeyAscii = vbKeyEscape Then
        Check5.value = 0
        VBuscar = 2
    End If

End Sub

Private Sub Check6_Click()

    If Salte = 7 Then ' debe de ser 7 unicamente cuando vaya a guardar
        Check9.Enabled = False
    ElseIf Salte = 4 Then
        Salte = 8
        Exit Sub
    ElseIf Salte = 1 Then
        Salte = 8
        Exit Sub
    Else
        Salte = 6   'debe de ser 6 cuando se vaya a modificar
    End If

    If Check9.value = 1 Then
        If Check6.value = Checked Then
            Check5.Enabled = False
            Check5.value = 0
            Check7.Enabled = False
            Check7.value = 0
            Check9.Enabled = False
       
        Else
            validacheck
        
            If Check1.value = 0 And Check2.value = 0 And Check5.value = 0 And Check6.value = 0 Then
                CabeceraGrid
                Check10.Visible = False
                Check11.Visible = False
                Check12.Visible = False
                Check13.Visible = False
                Check14.Visible = False
                Check15.Visible = False
                Check16.Visible = False
                Check17.Visible = False
                Check18.Visible = False
                Check19.Visible = False
                Check20.Visible = False
                Check21.Visible = False
                Check22.Visible = False
                Check23.Visible = False
                Check24.Visible = False
                Check25.Visible = False
                Check26.Visible = False
                Check27.Visible = False
                Check28.Visible = False
                Check29.Visible = False
                Check30.Visible = False
                Check31.Visible = False
                Check32.Visible = False
                Check33.Visible = False
                Check34.Visible = False
                Check35.Visible = False
                Check36.Visible = False
                Check37.Visible = False
                Check38.Visible = False
                Check39.Visible = False
                Check40.Visible = False
                Check46.Visible = False
                Check47.Visible = False
                Check48.Visible = False
                Check49.Visible = False
                Check50.Visible = False
                Check51.Visible = False
                Check52.Visible = False
                Check53.Visible = False
                Check54.Visible = False
                Check55.Visible = False
                Check56.Visible = False
                Check57.Visible = False
                Check58.Visible = False
                Check59.Visible = False
                Check60.Visible = False
    
                If cmdModificar.Enabled = True Then
                    Check9.Enabled = False
                Else
                    Check9.Enabled = True
                End If
            End If
      
        End If

        validacheck9

    Else

        If Check7.value = 0 Then

            If Check6.value = Checked Then
                Check5.Enabled = False
                Check5.value = 0
                Check7.Enabled = False
                Check7.value = 0
                Check9.Enabled = False
                Check9.value = 0
                checar
            ElseIf Check6.value = 0 And Check1.value = 1 Then
                Check9.Enabled = False
                Check9.value = 0
                Check5.Enabled = True
                Check7.Enabled = True
                validacheck
            ElseIf Check6.value = 0 And Check2.value = 1 Then
                Check5.Enabled = True
                Check7.Enabled = True
                validacheck
                Check9.Enabled = False
                Check9.value = 0
                Check5.Enabled = True
                Check7.Enabled = True
                checar
    
            Else
                Check5.Enabled = True
                Check7.Enabled = True

                If cmdModificar.Enabled = True Then
                    Check9.Enabled = False
                Else
                    Check9.Enabled = True
                End If
 
            End If
 
            Else: Check7.value = 1
            Check6.value = 0
        End If
    
    End If

    If Salte = 1 Then
        Check5.Enabled = False
        Check7.Enabled = False
        Check6.value = 1
    Else
  
    End If

    If Salte = 4 Then
        Check5.Enabled = False
        Check7.Enabled = False
        Check6.value = 1
        Else: Salte = 3
    End If

End Sub

Private Sub Text7_Validate(Cancel As Boolean)
    Dim cantidadguiones As Double

    If Check7.value = 0 Then

        If Text7.Text <> "" Then

            cantidadguiones = InStr(2, Text7.Text, "-")

            If cantidadguiones <> 0 Then
                MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text7 <> "" Then
                    Text7.SelStart = 0
                    Text7.SelLength = Len(Text7.Text)
                Else
                End If

            ElseIf Not IsNumeric(Text7.Text) Then
                MsgBox "lo que introdujiste no es una cantidad valida" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text7 <> "" Then
                    Text7.SelStart = 0
                    Text7.SelLength = Len(Text7.Text)
                Else
                End If
            End If
        End If

        '***********************************************************************************
        '************************* Precio Especial *****************************************
        '***********************************************************************************

        Else:

        cantidadguiones = InStr(2, Text7.Text, "-")

        If Text7.Text <> "" Then

            cantidadguiones = InStr(2, Text7.Text, "-")

            If cantidadguiones <> 0 Then
                MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text7 <> "" Then
                    Text7.SelStart = 0
                    Text7.SelLength = Len(Text7.Text)
                Else
                End If

            ElseIf Not IsNumeric(Text7.Text) Then
                MsgBox "lo que introdujiste no es una cantidad valida" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                If Text7 <> "" Then
                    Text20.SelStart = 0
                    Text20.SelLength = Len(Text7.Text)
                Else
                End If
            End If
        End If
    End If
 
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text8_Validate(Cancel As Boolean)
    
    If Text8.Text <> "" Then
        Text2.Text = (Text8.Text * totalfactura) / 100

        If Text2 <> 0 Then
            Text2 = Format(Text2, "#########.##")

            If Text2 = Format(Text2, "##########.") Then
                Text2 = Format(Text2, "##########")
            End If
        End If
    End If
   
End Sub
