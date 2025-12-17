VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form VisorCFDs 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Visor de Comprobantes Fiscales Digitales (CFDs)"
   ClientHeight    =   8460
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   13920
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   8460
   ScaleWidth      =   13920
   StartUpPosition =   2  'CenterScreen
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   12720
      Top             =   60
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   13920
      DesignHeight    =   8460
   End
   Begin VB.TextBox T2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000004&
      Height          =   285
      Index           =   16
      Left            =   12060
      TabIndex        =   42
      Top             =   8100
      Width           =   1700
   End
   Begin VB.TextBox T2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000004&
      Height          =   285
      Index           =   15
      Left            =   12060
      TabIndex        =   41
      Top             =   7800
      Width           =   1700
   End
   Begin VB.TextBox T2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000004&
      Height          =   285
      Index           =   14
      Left            =   12060
      TabIndex        =   40
      Top             =   7500
      Width           =   1700
   End
   Begin VB.TextBox T2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000004&
      Height          =   285
      Index           =   13
      Left            =   12060
      TabIndex        =   39
      Top             =   7200
      Width           =   1700
   End
   Begin VB.TextBox T2 
      Alignment       =   1  'Right Justify
      BackColor       =   &H80000004&
      Height          =   285
      Index           =   12
      Left            =   12060
      TabIndex        =   38
      Top             =   6900
      Width           =   1700
   End
   Begin VB.Frame Frame4 
      Caption         =   " Comprobante "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3015
      Left            =   11100
      TabIndex        =   24
      Top             =   660
      Width           =   2655
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   1245
         Index           =   11
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   32
         Top             =   1680
         Width           =   2415
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   10
         Left            =   780
         TabIndex        =   30
         Top             =   960
         Width           =   1755
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   9
         Left            =   780
         TabIndex        =   29
         Top             =   660
         Width           =   1755
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   8
         Left            =   780
         TabIndex        =   28
         Top             =   360
         Width           =   1755
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   195
         Index           =   7
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":0000
         TabIndex        =   25
         Top             =   420
         Width           =   615
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   195
         Index           =   8
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":0068
         TabIndex        =   26
         Top             =   720
         Width           =   615
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   195
         Index           =   9
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":00D0
         TabIndex        =   27
         Top             =   1020
         Width           =   615
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   195
         Index           =   10
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":0138
         TabIndex        =   31
         Top             =   1380
         Width           =   1215
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "  Sello Digital "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1455
      Left            =   180
      TabIndex        =   22
      Top             =   6900
      Width           =   8475
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   1095
         Index           =   7
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   23
         Top             =   240
         Width           =   8205
      End
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Height          =   3000
      Index           =   0
      Left            =   4020
      TabIndex        =   21
      Top             =   3780
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   5292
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
      Columns.Count   =   4
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   688
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   14933984
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=4"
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
      DeadAreaBackColor=   14933984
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
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=132,.bold=0,.fontsize=825,.italic=0"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=54,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=51,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=52,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=53,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=50,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=47,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=48,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=49,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=46,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=43,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=44,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=45,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=28,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=25,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=26,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=27,.parent=17"
      _StyleDefs(52)  =   "Named:id=33:Normal"
      _StyleDefs(53)  =   ":id=33,.parent=0"
      _StyleDefs(54)  =   "Named:id=34:Heading"
      _StyleDefs(55)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(56)  =   ":id=34,.wraptext=-1"
      _StyleDefs(57)  =   "Named:id=35:Footing"
      _StyleDefs(58)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(59)  =   "Named:id=36:Selected"
      _StyleDefs(60)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(61)  =   "Named:id=37:Caption"
      _StyleDefs(62)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(63)  =   "Named:id=38:HighlightRow"
      _StyleDefs(64)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(65)  =   "Named:id=39:EvenRow"
      _StyleDefs(66)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(67)  =   "Named:id=40:OddRow"
      _StyleDefs(68)  =   ":id=40,.parent=33"
      _StyleDefs(69)  =   "Named:id=41:RecordSelector"
      _StyleDefs(70)  =   ":id=41,.parent=34"
      _StyleDefs(71)  =   "Named:id=42:FilterBar"
      _StyleDefs(72)  =   ":id=42,.parent=33"
   End
   Begin MSComctlLib.TreeView TreeView1 
      Height          =   6075
      Left            =   180
      TabIndex        =   20
      Top             =   720
      Width           =   3735
      _ExtentX        =   6588
      _ExtentY        =   10716
      _Version        =   393217
      Style           =   7
      Appearance      =   1
   End
   Begin VB.Frame Frame1 
      Caption         =   " Datos del Cliente "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   4020
      TabIndex        =   5
      Top             =   2340
      Width           =   6975
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   6
         Left            =   1440
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   18
         Top             =   960
         Width           =   5385
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   5
         Left            =   1440
         TabIndex        =   16
         Top             =   660
         Width           =   2175
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   4
         Left            =   1440
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   14
         Top             =   360
         Width           =   5385
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   390
         Index           =   4
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":01B0
         TabIndex        =   15
         Top             =   300
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   195
         Index           =   5
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":0238
         TabIndex        =   17
         Top             =   720
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   210
         Index           =   6
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":02A2
         TabIndex        =   19
         Top             =   1020
         Width           =   1215
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   " Datos del Emisor "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1635
      Left            =   4020
      TabIndex        =   4
      Top             =   660
      Width           =   6975
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   1
         Left            =   1440
         TabIndex        =   9
         Top             =   660
         Width           =   2175
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   0
         Left            =   1440
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   8
         Top             =   360
         Width           =   5385
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   2
         Left            =   1440
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   7
         Top             =   960
         Width           =   5385
      End
      Begin VB.TextBox T2 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   3
         Left            =   1440
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   1260
         Width           =   5385
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   390
         Index           =   0
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":0320
         TabIndex        =   10
         Top             =   300
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   195
         Index           =   1
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":03A8
         TabIndex        =   11
         Top             =   720
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   210
         Index           =   2
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":0412
         TabIndex        =   12
         Top             =   1020
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   210
         Index           =   3
         Left            =   120
         OleObjectBlob   =   "VisorCFDs.frx":0490
         TabIndex        =   13
         Top             =   1320
         Width           =   1215
      End
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   0
      Left            =   9120
      MouseIcon       =   "VisorCFDs.frx":0504
      MousePointer    =   99  'Custom
      Picture         =   "VisorCFDs.frx":080E
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Cerrar la ventana"
      Top             =   7440
      Width           =   855
   End
   Begin VB.TextBox T1 
      BackColor       =   &H80000004&
      Height          =   285
      Index           =   0
      Left            =   2580
      TabIndex        =   0
      Top             =   180
      Width           =   7935
   End
   Begin VB.CommandButton Boton1 
      Height          =   300
      Index           =   0
      Left            =   10560
      Picture         =   "VisorCFDs.frx":14D8
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Buscar XMLa consultar"
      Top             =   180
      Width           =   300
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   11580
      OleObjectBlob   =   "VisorCFDs.frx":1862
      Top             =   60
   End
   Begin MSComDlg.CommonDialog Imagen 
      Left            =   12180
      Top             =   60
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label5 
      Caption         =   "TOTAL"
      Height          =   195
      Left            =   10380
      TabIndex        =   37
      Top             =   8160
      Width           =   1755
   End
   Begin VB.Label Label4 
      Caption         =   "Impuestos trasladados"
      Height          =   195
      Left            =   10380
      TabIndex        =   36
      Top             =   7860
      Width           =   1755
   End
   Begin VB.Label Label3 
      Caption         =   "Impuestos retenidos"
      Height          =   195
      Left            =   10380
      TabIndex        =   35
      Top             =   7560
      Width           =   1755
   End
   Begin VB.Label Label2 
      Caption         =   "Descuento"
      Height          =   195
      Left            =   10380
      TabIndex        =   34
      Top             =   7260
      Width           =   1755
   End
   Begin VB.Label Label 
      Caption         =   "SubTotal"
      Height          =   195
      Left            =   10380
      TabIndex        =   33
      Top             =   6960
      Width           =   1755
   End
   Begin VB.Label Label1 
      BackColor       =   &H00E0E0E0&
      Caption         =   "Comprobante Fiscal Digital"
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
      Left            =   180
      TabIndex        =   2
      Top             =   240
      Width           =   2355
   End
End
Attribute VB_Name = "VisorCFDs"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'***************************************************************************************************************************
' Modulo ------------- : VisorCFDs
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 17/01/2011
' Fechas Actualización :
' Proposito ---------- : Mostrar el contenido del archivo .xml que corresponde a un comprobante fiscal digital.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            :
'     Stored Procedures :
'
'***************************************************************************************************************************

Dim usersesion         As New Procesos

Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Dim Query              As String

Dim mi_comando         As Command

Dim Error              As Boolean

Dim registro           As Integer

Dim TituloMensajeError As String

Dim xConta             As Integer

Dim XEmpresaId         As Integer

Dim vRutaArchivo       As String

Dim vNombreArchivo     As String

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
End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0
                    Boton1(0).SetFocus
            End Select

        Case Else
            KeyAscii = 0
    End Select

End Sub

Private Sub Boton_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index

        Case 0 'Salir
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

    Select Case Index

        Case 0 'Abre una ventana de dialogo para buscar el comprobante fiscal digital .xml
            TituloMensajeError = "Búsqueda del comprobante fiscal digital"

            With Imagen
                .Filter = "Comprobante Fiscal Digital ( *.xml )|*.xml|"
                .FilterIndex = 1
                .Flags = cdlOFNHideReadOnly
                .ShowOpen

                If Len(Trim(.FileName)) > 0 Then
                    If buscar_archivo(.FileName) Then
                        T1(0).Text = .FileName
                        vRutaArchivo = ExtraerDelPath(.FileName, Ruta)
                        vNombreArchivo = ExtraerDelPath(.FileName, Archivo)
                        CargarInfoXml Trim(T1(0).Text), vRutaArchivo, vNombreArchivo
                    End If
                End If

            End With

    End Select

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    ValoresIniciales 'Inicialización de variables
    ConfigGrid 0 'grid partidas del comprobante fiscal digital
    Controles1 True 'Controles Principales
    CargarInformacionInicial
    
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
  
    Set VisorCFDs = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    TituloMensajeError = ""
    XEmpresaId = 0
    vRutaArchivo = ""
    vNombreArchivo = ""
End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    'Controles Principales
  
    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = ""
        T2(xConta).Locked = Activar
    Next

End Sub

Private Sub CargarInformacionInicial()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    XEmpresaId = 1
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga Información Inicial"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub CargarInfoXml(pArchivo As String, _
                          pRutaArchivo As String, _
                          pNombreArchivo As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim xmlDocument As ChilkatXml

    Set xmlDocument = New ChilkatXml
    
    If Not buscar_archivo(pArchivo) Then
        MsgBox "No se encuentra el archivo " & pNombreArchivo & " en la ruta: " & Chr(10) & Chr(10) & pRutaArchivo, Box_Exclamacion, "Verificación de existencia de archivo XML"

        Exit Sub

    End If
            
    If xmlDocument.LoadXmlFile(pArchivo) <> 1 Then
        MsgBox "No es cargar en memoria el archivo " & pNombreArchivo & " en la ruta: " & Chr(10) & Chr(10) & pRutaArchivo, Box_Error, "Al Cargar en memoria el archivo XML"

        Exit Sub

    End If
    
    CargarXMLTreeView pArchivo, pRutaArchivo, pNombreArchivo
    CargarXMLGrid xmlDocument
    CargarXMLTextboxs xmlDocument
    
    Set xmlDocument = Nothing

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Cargando archivo .XML"
    Err.Clear
End Sub

Private Sub CargarXMLTextboxs(pxmlDocument As ChilkatXml)

    Dim xcont         As Long

    Dim bfound        As Long

    Dim aDomicilio(9) As String
    
    pxmlDocument.GetRoot2
    
    For xcont = 0 To ((pxmlDocument.NumAttributes) - 1)

        Select Case LCase(pxmlDocument.GetAttributeName(xcont))

            Case "sello": T2(7).Text = pxmlDocument.GetAttributeValue(xcont)

            Case "serie": T2(8).Text = pxmlDocument.GetAttributeValue(xcont)

            Case "folio": T2(9).Text = pxmlDocument.GetAttributeValue(xcont)

            Case "fecha": T2(10).Text = pxmlDocument.GetAttributeValue(xcont)

            Case "formadepago": T2(11).Text = pxmlDocument.GetAttributeValue(xcont)

            Case "subtotal": T2(12).Text = Format(pxmlDocument.GetAttributeValue(xcont), "###,###,###,##0.00")

            Case "descuento": T2(13).Text = Format(pxmlDocument.GetAttributeValue(xcont), "###,###,###,##0.00")

            Case "total": T2(16).Text = Format(pxmlDocument.GetAttributeValue(xcont), "###,###,###,##0.00")
        End Select

    Next

    T2(14).Text = Format(0, "###,###,###,##0.00")
    
    pxmlDocument.GetRoot2
    bfound = pxmlDocument.FindChild2("Emisor")

    If bfound <> 0 Then

        For xcont = 0 To ((pxmlDocument.NumAttributes) - 1)

            Select Case LCase(pxmlDocument.GetAttributeName(xcont))

                Case "nombre": T2(0).Text = pxmlDocument.GetAttributeValue(xcont)

                Case "rfc": T2(1).Text = pxmlDocument.GetAttributeValue(xcont)
            End Select

        Next
        
        bfound = pxmlDocument.FindChild2("DomicilioFiscal")

        If bfound <> 0 Then

            For xcont = 0 To ((pxmlDocument.NumAttributes) - 1)

                Select Case LCase(pxmlDocument.GetAttributeName(xcont))

                    Case "calle": aDomicilio(0) = pxmlDocument.GetAttributeValue(xcont)

                    Case "noexterior": aDomicilio(1) = pxmlDocument.GetAttributeValue(xcont)

                    Case "nointerior": aDomicilio(2) = pxmlDocument.GetAttributeValue(xcont)

                    Case "colonia": aDomicilio(3) = pxmlDocument.GetAttributeValue(xcont)

                    Case "localidad": aDomicilio(4) = pxmlDocument.GetAttributeValue(xcont)

                    Case "referencia": aDomicilio(5) = pxmlDocument.GetAttributeValue(xcont)

                    Case "municipio": aDomicilio(6) = pxmlDocument.GetAttributeValue(xcont)

                    Case "estado": aDomicilio(7) = pxmlDocument.GetAttributeValue(xcont)

                    Case "pais": aDomicilio(8) = pxmlDocument.GetAttributeValue(xcont)

                    Case "codigopostal": aDomicilio(9) = pxmlDocument.GetAttributeValue(xcont)
                End Select

            Next

            T2(2).Text = ConcatenarDomicilioCFD(aDomicilio())
        End If
        
        pxmlDocument.GetParent2
        bfound = pxmlDocument.FindChild2("ExpedidoEn")
        
        If bfound <> 0 Then

            For xcont = 0 To ((pxmlDocument.NumAttributes) - 1)

                Select Case LCase(pxmlDocument.GetAttributeName(xcont))

                    Case "calle": aDomicilio(0) = pxmlDocument.GetAttributeValue(xcont)

                    Case "noexterior": aDomicilio(1) = pxmlDocument.GetAttributeValue(xcont)

                    Case "nointerior": aDomicilio(2) = pxmlDocument.GetAttributeValue(xcont)

                    Case "colonia": aDomicilio(3) = pxmlDocument.GetAttributeValue(xcont)

                    Case "localidad": aDomicilio(4) = pxmlDocument.GetAttributeValue(xcont)

                    Case "referencia": aDomicilio(5) = pxmlDocument.GetAttributeValue(xcont)

                    Case "municipio": aDomicilio(6) = pxmlDocument.GetAttributeValue(xcont)

                    Case "estado": aDomicilio(7) = pxmlDocument.GetAttributeValue(xcont)

                    Case "pais": aDomicilio(8) = pxmlDocument.GetAttributeValue(xcont)

                    Case "codigopostal": aDomicilio(9) = pxmlDocument.GetAttributeValue(xcont)
                End Select

            Next

            T2(3).Text = ConcatenarDomicilioCFD(aDomicilio())
        End If
    End If

    pxmlDocument.GetRoot2
    bfound = pxmlDocument.FindChild2("Receptor")

    If bfound <> 0 Then

        For xcont = 0 To ((pxmlDocument.NumAttributes) - 1)

            Select Case LCase(pxmlDocument.GetAttributeName(xcont))

                Case "nombre": T2(4).Text = pxmlDocument.GetAttributeValue(xcont)

                Case "rfc": T2(5).Text = pxmlDocument.GetAttributeValue(xcont)
            End Select

        Next
        
        bfound = pxmlDocument.FindChild2("Domicilio")

        If bfound <> 0 Then

            For xcont = 0 To ((pxmlDocument.NumAttributes) - 1)

                Select Case LCase(pxmlDocument.GetAttributeName(xcont))

                    Case "calle": aDomicilio(0) = pxmlDocument.GetAttributeValue(xcont)

                    Case "noexterior": aDomicilio(1) = pxmlDocument.GetAttributeValue(xcont)

                    Case "nointerior": aDomicilio(2) = pxmlDocument.GetAttributeValue(xcont)

                    Case "colonia": aDomicilio(3) = pxmlDocument.GetAttributeValue(xcont)

                    Case "localidad": aDomicilio(4) = pxmlDocument.GetAttributeValue(xcont)

                    Case "referencia": aDomicilio(5) = pxmlDocument.GetAttributeValue(xcont)

                    Case "municipio": aDomicilio(6) = pxmlDocument.GetAttributeValue(xcont)

                    Case "estado": aDomicilio(7) = pxmlDocument.GetAttributeValue(xcont)

                    Case "pais": aDomicilio(8) = pxmlDocument.GetAttributeValue(xcont)

                    Case "codigopostal": aDomicilio(9) = pxmlDocument.GetAttributeValue(xcont)
                End Select

            Next

            T2(6).Text = ConcatenarDomicilioCFD(aDomicilio())
        End If
    End If

    pxmlDocument.GetRoot2
    bfound = pxmlDocument.FindChild2("Impuestos")

    If bfound <> 0 Then

        For xcont = 0 To ((pxmlDocument.NumAttributes) - 1)

            Select Case LCase(pxmlDocument.GetAttributeName(xcont))

                Case "totalimpuestostrasladados": T2(15).Text = pxmlDocument.GetAttributeValue(xcont)
            End Select

        Next

    End If

End Sub

Private Sub CargarXMLTreeView(PArchivoXml As String, _
                              pRutaArchivo As String, _
                              pNombreArchivo As String)

    Dim vIXMLDOMNode As IXMLDOMNode

    Dim vNode        As Node

    Dim vXmlDocument As DOMDocument

    Set vXmlDocument = New DOMDocument
    
    'Indicamos que se ejecute de forma sincrona; es decir que se ejecute y cargue inmediatamente

    vXmlDocument.async = False
    
    If Not vXmlDocument.Load(PArchivoXml) Then
        MsgBox "No es cargar en memoria el archivo " & pNombreArchivo & " en la ruta: " & Chr(10) & Chr(10) & pRutaArchivo, Box_Error, "Al Cargar en memoria el archivo XML"

        Exit Sub

    End If

    TreeView1.Nodes.Clear

    ' Nodo Raíz
    
    Set vNode = TreeView1.Nodes.Add(, , , pNombreArchivo)

    'Expande el nodo principal
    
    vNode.Expanded = True

    ' REcorre los nodos del Xml
    
    For Each vIXMLDOMNode In vXmlDocument.childNodes

        ' Los agrega los nodos al TReeView
        AgregarNodosTreeview vIXMLDOMNode, vNode
    Next

    If Not vIXMLDOMNode Is Nothing Then
        Set vIXMLDOMNode = Nothing
    End If

    If Not vNode Is Nothing Then
        Set vNode = Nothing
    End If
    
    Set vXmlDocument = Nothing
End Sub

Private Sub AgregarNodosTreeview(pNode As IXMLDOMNode, pPNode As Node)
                
    Dim IXMLDOMNode As IXMLDOMNode

    Dim atributo    As IXMLDOMAttribute

    Dim Node        As Node

    Dim Nodo        As Node
    
    Select Case pNode.nodeType
    
            ' texto del nodo
        Case NODE_ELEMENT
        
            Set Node = TreeView1.Nodes.Add(pPNode, tvwChild, , pNode.baseName)
            Node.ForeColor = &HC0&: Node.Expanded = True

            ' Comentario
        Case NODE_COMMENT
            Set Node = TreeView1.Nodes.Add(pPNode, tvwChild, , "* " & pNode.Text & " *")
            Node.ForeColor = vbGreen: Node.Expanded = True
   
            ' Texto del elemento
        Case NODE_TEXT
            Set Node = TreeView1.Nodes.Add(pPNode, tvwChild, , pNode.Text)
            Node.ForeColor = vbBlack: Node.Expanded = True

        Case Else

            If Not pPNode Is Nothing Then
                Set Node = pPNode
                Node.ForeColor = vbBlue
            End If

    End Select
                   
    If Not pNode.Attributes Is Nothing Then

        For Each atributo In pNode.Attributes

            Select Case atributo.nodeType

                Case NODE_ATTRIBUTE
                    Set Nodo = TreeView1.Nodes.Add(Node, tvwChild, , "[" & atributo.baseName & "=" & atributo.value & "]")
                    Nodo.ForeColor = &H808080 'color gris
                    'Nodo.ForeColor = &H0& 'color negro
                
                Case NODE_PROCESSING_INSTRUCTION
                    Set Nodo = TreeView1.Nodes.Add(Node, tvwChild, , "{{" & atributo.baseName & "=" & atributo.value & "}}")
                    Nodo.ForeColor = &H80FF
            End Select

        Next

    End If
    
    If pNode.childNodes.Length > 0 Then

        For Each IXMLDOMNode In pNode.childNodes

            AgregarNodosTreeview IXMLDOMNode, Node
        Next

    End If

End Sub

Private Sub CargarXMLGrid(pxmlDocument As ChilkatXml)

    Dim xcont1      As Long

    Dim xcont2      As Long

    Dim bfound      As Long

    Dim vValores(3) As String
    
    'Establecer un recordset desconectado
    
    Set mi_recordset = New ADODB.Recordset
    
    'Define los campos utilizado en el recordset desconectado
    
    With mi_recordset.Fields
        .Append "cantidad", adBSTR, 250
        .Append "descripcion", adBSTR, 250
        .Append "valorunitario", adBSTR, 250
        .Append "importe", adBSTR, 250
    End With
    
    'Abre el recordset desconectado
    
    mi_recordset.Open
    
    'Obtiene la partidas del comprobante fiscal digital
    
    pxmlDocument.GetRoot2
    bfound = pxmlDocument.FindChild2("Conceptos")

    If bfound <> 0 Then

        For xcont1 = 0 To ((pxmlDocument.NumChildren) - 1)
            bfound = pxmlDocument.GetChild2(xcont1)

            For xcont2 = 0 To ((pxmlDocument.NumAttributes) - 1)

                Select Case LCase(pxmlDocument.GetAttributeName(xcont2))

                    Case "cantidad":      vValores(0) = Format(pxmlDocument.GetAttributeValue(xcont2), "###,###,###,##0.00")

                    Case "descripcion":   vValores(1) = pxmlDocument.GetAttributeValue(xcont2)

                    Case "valorunitario": vValores(2) = Format(pxmlDocument.GetAttributeValue(xcont2), "###,###,###,##0.00")

                    Case "importe":       vValores(3) = Format(pxmlDocument.GetAttributeValue(xcont2), "###,###,###,##0.00")
                End Select

            Next

            mi_recordset.AddNew Array("cantidad", "descripcion", "valorunitario", "importe"), Array(vValores(0), vValores(1), vValores(2), vValores(3))

            pxmlDocument.GetParent2
        Next

    End If
    
    'Establece la conexion de recordset desconectado con el truedbgrid
    
    Set TDBGrid1(0).DataSource = mi_recordset
End Sub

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
        
        'Esta dos líneas sirven para cambiar el pautado en el grid
        
        .AlternatingRowStyle = False
        .EvenRowStyle.BackColor = &HFFC0C0 'Azul Claro
        .EvenRowStyle.ForeColor = &H0& 'Negro
        
        'Configura la linea horizontal que aparece para el registro activo
        
        .Splits(0).MarqueeStyle = dbgHighlightRow
        .HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        .HighlightRowStyle.ForeColor = &H0& 'Negro
        
        'Configura el tipo y color de la líneas horizontales de separacion de registros
        
        .RowDividerColor = &HDAC5AD 'azul fuerte
        .RowDividerStyle = dbgLightGrayLine
        
        'activa un split dinamico
        
        .Splits(0).AllowSizing = False
        
        'Permite ampliar a 2 lineas por registro
        
        'TDBGrid1(xIndice).RowHeight = TDBGrid1(xIndice).RowHeight * 2
        TDBGrid1(xIndice).RowHeight = 0 'Pone a una sola línea por registro
        
        .Splits(0).RecordSelectors = True
        .Splits(0).RecordSelectorStyle.BackColor = &HDAC5AD 'rojo
        .Splits(0).RecordSelectorStyle.ForeColor = &HFF& 'negro
        .Splits(0).RecordSelectorWidth = 300
    End With

    '**********************************************************************************************************
    
    If xIndice = 0 Then 'Partidas del comprobante fiscal digital

        With TDBGrid1(xIndice)

            For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
                .Columns(xConta).AllowSizing = False
            Next

        End With

        '------------------------------------------------------------------------------------------------------
        'Split 0

        With TDBGrid1(xIndice).Splits(0).Columns(0) 'Campo ""
            .Caption = "Cantidad": .HeadAlignment = dbgCenter
            .DataField = "cantidad": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1200: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(1) 'Campo ""
            .Caption = "Descripción": .HeadAlignment = dbgCenter
            .DataField = "descripcion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 5000: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(2) 'Campo ""
            .Caption = "Valor unitario": .HeadAlignment = dbgCenter
            .DataField = "valorunitario": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(3) 'Campo ""
            .Caption = "Importe": .HeadAlignment = dbgCenter
            .DataField = "importe": .Alignment = dbgRight: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        '------------------------------------------------------------------------------------------------------

    End If
    
    '**********************************************************************************************************
    
End Sub

